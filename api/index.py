import io
import os
import re
import traceback
from typing import Dict, List, Any
import pandas as pd
import pdfplumber
from fastapi import FastAPI, HTTPException, Response, status
from fastapi.responses import JSONResponse
from fastapi.middleware.cors import CORSMiddleware
from supabase import create_client, Client

# Load dotenv for local development
try:
    # pyrefly: ignore [missing-import]
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

app = FastAPI(
    title="Attendance Manager Backend",
    description="Backend to retrieve, parse, merge, and filter student attendance data.",
    version="1.0.0"
)

# Enable CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

def get_env_var(name: str) -> str:
    """Helper to retrieve environment variable or raise HTTPException if missing."""
    val = os.environ.get(name)
    if not val:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Configuration error: Environment variable '{name}' is not set."
        )
    return val

def download_files_from_supabase() -> tuple[bytes, bytes]:
    """
    Downloads Excel and PDF files from Supabase storage bucket using environment variables.
    Returns:
        tuple[bytes, bytes]: (excel_bytes, pdf_bytes)
    """
    try:
        supabase_url = get_env_var("SUPABASE_URL")
        supabase_key = get_env_var("SUPABASE_KEY")
        bucket_name = get_env_var("SUPABASE_BUCKET_NAME")
        excel_path = get_env_var("EXCEL_FILE_PATH")
        pdf_path = get_env_var("PDF_FILE_PATH")
    except HTTPException as he:
        raise he

    try:
        supabase: Client = create_client(supabase_url, supabase_key)
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to initialize Supabase client: {str(e)}"
        )

    # Download Excel file
    try:
        excel_data = supabase.storage.from_(bucket_name).download(excel_path)
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Failed to download Excel file '{excel_path}' from bucket '{bucket_name}': {str(e)}"
        )

    # Download PDF file
    try:
        pdf_data = supabase.storage.from_(bucket_name).download(pdf_path)
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Failed to download PDF file '{pdf_path}' from bucket '{bucket_name}': {str(e)}"
        )

    return excel_data, pdf_data

def parse_excel(bytes_data: bytes) -> pd.DataFrame:
    """
    Parses Excel data into a pandas DataFrame.
    Matches columns case-insensitively and maps to:
    PRN, Student Name, Student Mobile Number, Father Mobile Number, Student Email ID
    """
    try:
        df = pd.read_excel(io.BytesIO(bytes_data))
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Failed to parse Excel file. The file may be corrupt or invalid: {str(e)}"
        )

    # Target columns with alias lists (all matched case-insensitively with cleaned spaces)
    aliases = {
        "PRN": ["prn"],
        "Student Name": ["student name"],
        "Student Mobile Number": ["student mobile number", "student mobile no.", "student mobile no", "student mobile", "student mob"],
        "Father Mobile Number": ["father mobile number", "father mobile no.", "father mobile no", "father mobile", "father mob"],
        "Student Email ID": ["student email id", "student email", "student emailid", "e-mail id", "email id", "email", "emailid"]
    }

    # Normalize Excel headers for matching (lowercase and single spaces)
    def clean_header(h: Any) -> str:
        return re.sub(r'\s+', ' ', str(h).strip().lower())

    cleaned_cols = {clean_header(c): c for c in df.columns}
    missing_cols = []
    mapped_cols = {}

    for final_name, alias_list in aliases.items():
        found = False
        for alias in alias_list:
            cleaned_alias = clean_header(alias)
            if cleaned_alias in cleaned_cols:
                mapped_cols[cleaned_cols[cleaned_alias]] = final_name
                found = True
                break
        if not found:
            missing_cols.append(final_name)

    if missing_cols:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Excel file is missing required columns: {', '.join(missing_cols)}"
        )

    # Filter and rename
    df = df[list(mapped_cols.keys())].rename(columns=mapped_cols)
    return df

def parse_pdf(bytes_data: bytes) -> pd.DataFrame:
    """
    Parses PDF tables using pdfplumber.
    Finds columns for PRN and Attendance (case-insensitive).
    Returns DataFrame with columns: PRN, Attendance
    """
    all_rows = []
    try:
        with pdfplumber.open(io.BytesIO(bytes_data)) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                if not tables:
                    # Attempt single extract_table if extract_tables returned empty
                    table = page.extract_table()
                    if table:
                        tables = [table]
                
                for table in tables:
                    if table:
                        for row in table:
                            # Filter out completely empty/None rows
                            if row and any(cell is not None for cell in row):
                                all_rows.append(row)
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Failed to parse PDF file. The file may be corrupt or invalid: {str(e)}"
        )

    if not all_rows:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="No tables or data rows found in the PDF file."
        )

    # Find the header row
    prn_idx = -1
    attendance_idx = -1
    start_data_idx = -1

    for i, row in enumerate(all_rows):
        cleaned_row = [re.sub(r'\s+', ' ', str(cell).strip().lower()) if cell is not None else "" for cell in row]
        
        # 1. Look for 'prn'
        if 'prn' in cleaned_row:
            prn_idx = cleaned_row.index('prn')
            
            # Check if this is a double-header table (next row contains '%', 'total', or 'attended')
            is_double_header = False
            if i + 1 < len(all_rows):
                next_row_cleaned = [re.sub(r'\s+', ' ', str(cell).strip().lower()) if cell is not None else "" for cell in all_rows[i+1]]
                if 'total' in next_row_cleaned or 'attended' in next_row_cleaned or '%' in next_row_cleaned:
                    is_double_header = True
            
            if is_double_header:
                # Double header case!
                # Search for 'overall' or 'attendance' in the current row
                overall_idx = -1
                for idx, cell_str in enumerate(cleaned_row):
                    if 'overall' in cell_str or 'attendance' in cell_str:
                        overall_idx = idx
                        break
                
                if overall_idx != -1:
                    # Look in the next row starting from overall_idx to find '%'
                    next_row_cleaned = [re.sub(r'\s+', ' ', str(cell).strip().lower()) if cell is not None else "" for cell in all_rows[i+1]]
                    for idx in range(overall_idx, len(next_row_cleaned)):
                        if '%' in next_row_cleaned[idx] or 'attendance' in next_row_cleaned[idx] or 'percent' in next_row_cleaned[idx]:
                            attendance_idx = idx
                            break
                
                if attendance_idx == -1:
                    # Fallback: search all of the next row for '%' or 'attendance'
                    next_row_cleaned = [re.sub(r'\s+', ' ', str(cell).strip().lower()) if cell is not None else "" for cell in all_rows[i+1]]
                    for idx, cell_str in enumerate(next_row_cleaned):
                        if '%' in cell_str or 'attendance' in cell_str:
                            attendance_idx = idx
                            break
                            
                start_data_idx = i + 2
            else:
                # Single header case!
                # Search for 'attendance' or '%' in the current row
                for idx, cell_str in enumerate(cleaned_row):
                    if 'attendance' in cell_str or '%' in cell_str:
                        attendance_idx = idx
                        break
                start_data_idx = i + 1
                
            if prn_idx != -1 and attendance_idx != -1:
                break

    if prn_idx == -1 or attendance_idx == -1:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Could not locate standard table headers containing 'PRN' and 'Attendance / %' in the PDF."
        )

    # Process data rows
    parsed_data = []
    for row in all_rows[start_data_idx:]:
        if len(row) < max(prn_idx, attendance_idx) + 1:
            continue
        
        # Skip repeated header rows or labels
        cell_prn = str(row[prn_idx]).strip().lower() if row[prn_idx] is not None else ""
        if cell_prn == 'prn' or 'student name' in cell_prn or not cell_prn or cell_prn == 'none':
            continue
            
        cell_att_str = str(row[attendance_idx]).strip().lower() if row[attendance_idx] is not None else ""
        if cell_att_str == '%' or 'attendance' in cell_att_str or 'total' in cell_att_str or 'attended' in cell_att_str:
            continue
        
        raw_prn = row[prn_idx]
        raw_att = row[attendance_idx]
        if raw_prn is None or raw_att is None:
            continue

        # Normalize PRN
        prn_str = str(raw_prn).strip()
        if prn_str.endswith('.0'):
            prn_str = prn_str[:-2]
        
        if not prn_str or prn_str.lower() == 'none':
            continue

        # Clean and parse Attendance
        att_str = str(raw_att).strip().replace('%', '')
        try:
            attendance_val = float(att_str)
        except ValueError:
            # Skip invalid/blank/dash attendance rows instead of crashing
            continue
        
        parsed_data.append({
            "PRN": prn_str,
            "Attendance": attendance_val
        })

    df_attendance = pd.DataFrame(parsed_data)
    if df_attendance.empty:
        df_attendance = pd.DataFrame(columns=["PRN", "Attendance"])
        
    return df_attendance

def merge_and_filter(df_details: pd.DataFrame, df_attendance: pd.DataFrame, session_id: str = "") -> Dict[str, Any]:
    """
    Normalizes PRN columns, joins on PRN, filters Attendance < 75%,
    and formats output as the required JSON structure.
    """
    def normalize_prn(val: Any) -> str:
        if pd.isna(val):
            return ""
        s = str(val).strip()
        if s.endswith('.0'):
            s = s[:-2]
        return s

    df_details = df_details.copy()
    df_attendance = df_attendance.copy()

    df_details['PRN_norm'] = df_details['PRN'].apply(normalize_prn)
    df_attendance['PRN_norm'] = df_attendance['PRN'].apply(normalize_prn)

    # Filter empty normalized PRNs
    df_details = df_details[df_details['PRN_norm'] != ""]
    df_attendance = df_attendance[df_attendance['PRN_norm'] != ""]

    try:
        # Inner join on normalized PRN
        merged = pd.merge(df_details, df_attendance, on='PRN_norm', how='inner')
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Error occurred during merging datasets: {str(e)}"
        )

    # Filter attendance < 75
    filtered = merged[merged['Attendance'] < 75.0]

    # Format fields
    def clean_mobile(val: Any) -> str:
        if pd.isna(val):
            return ""
        s = str(val).strip()
        if s.endswith('.0'):
            s = s[:-2]
        return s

    def clean_string(val: Any) -> str:
        if pd.isna(val):
            return ""
        return str(val).strip()

    students = []
    for _, row in filtered.iterrows():
        students.append({
            "prn": row['PRN_norm'],
            "student_name": clean_string(row['Student Name']),
            "student_mobile_number": clean_mobile(row['Student Mobile Number']),
            "father_mobile_number": clean_mobile(row['Father Mobile Number']),
            "student_email_id": clean_string(row['Student Email ID']),
            "attendance_percentage": float(row['Attendance'])
        })

    return {
        "metadata": {
            "session_id": session_id,
            "success": True,
            "total_students_in_excel": int(df_details['PRN_norm'].nunique()),
            "total_students_in_pdf": int(df_attendance['PRN_norm'].nunique()),
            "total_students_matched": int(merged['PRN_norm'].nunique()),
            "total_low_attendance_students": len(students)
        },
        "total_low_attendance_students": len(students),
        "students": students
    }

@app.get("/")
@app.get("/api/health")
def health_check():
    """Simple health check endpoint."""
    return {"status": "ok"}

@app.get("/api/low-attendance")
def get_low_attendance():
    """
    Main endpoint: Downloads, parses, merges, filters student attendance data
    and returns low attendance students (< 75%).
    """
    import uuid
    session_id = str(uuid.uuid4())
    
    try:
        # 1. Download
        excel_bytes, pdf_bytes = download_files_from_supabase()
        
        # 2. Parse Excel
        df_details = parse_excel(excel_bytes)
        
        # 3. Parse PDF
        df_attendance = parse_pdf(pdf_bytes)
        
        # 4. Merge and filter
        result = merge_and_filter(df_details, df_attendance, session_id=session_id)
        
        return result
    except HTTPException as he:
        return JSONResponse(
            status_code=he.status_code,
            content={
                "metadata": {
                    "session_id": session_id,
                    "success": False
                },
                "error": he.detail
            }
        )
    except Exception as e:
        tb = traceback.format_exc()
        return JSONResponse(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            content={
                "metadata": {
                    "session_id": session_id,
                    "success": False
                },
                "error": f"An unexpected internal error occurred: {str(e)}"
            },
            headers={"X-Traceback": tb.replace("\n", " | ")}
        )
