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
from pydantic import BaseModel, Field

# Load dotenv for local development
try:
    # pyrefly: ignore [missing-import]
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

app = FastAPI(
    title="Attendance Manager Backend",
    description="Backend to retrieve, parse, merge, and filter student attendance data using Supabase.",
    version="2.1.0"
)

# Enable CORS
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Request Models
class ParseDetailsRequest(BaseModel):
    batch_id: str
    storage_path: str
    classroom_id: str

class ParseAttendanceRequest(BaseModel):
    session_id: str
    batch_id: str
    storage_path: str
    classroom_id: str
    threshold: float = Field(default=75.0)

def get_supabase_client():
    """Helper to initialize the Supabase client using Service Role key."""
    url = os.environ.get("SUPABASE_URL")
    key = os.environ.get("SUPABASE_SERVICE_ROLE_KEY")
    if not url or not key:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="Configuration error: SUPABASE_URL or SUPABASE_SERVICE_ROLE_KEY is not configured in the environment."
        )
    try:
        from supabase import create_client
        return create_client(url, key)
    except Exception as e:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail=f"Failed to initialize Supabase client: {str(e)}"
        )

def parse_excel(bytes_data: bytes) -> pd.DataFrame:
    """
    Parses Excel data into a pandas DataFrame.
    Matches columns case-insensitively and maps to standard target columns.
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
    """
    all_rows = []
    try:
        with pdfplumber.open(io.BytesIO(bytes_data)) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables()
                if not tables:
                    table = page.extract_table()
                    if table:
                        tables = [table]
                
                for table in tables:
                    if table:
                        for row in table:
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
    overall_idx = -1
    start_data_idx = -1
    subjects = []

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
                # Double header case
                for idx, cell_str in enumerate(cleaned_row):
                    if 'overall' in cell_str:
                        overall_idx = idx
                        break
                
                if overall_idx != -1:
                    next_row_cleaned = [re.sub(r'\s+', ' ', str(cell).strip().lower()) if cell is not None else "" for cell in all_rows[i+1]]
                    for idx in range(overall_idx, len(next_row_cleaned)):
                        if '%' in next_row_cleaned[idx] or 'attendance' in next_row_cleaned[idx]:
                            attendance_idx = idx
                            break
                
                if attendance_idx == -1:
                    next_row_cleaned = [re.sub(r'\s+', ' ', str(cell).strip().lower()) if cell is not None else "" for cell in all_rows[i+1]]
                    for idx, cell_str in enumerate(next_row_cleaned):
                        if '%' in cell_str or 'attendance' in cell_str:
                            attendance_idx = idx
                            break
                            
                # Collect subjects from Row 0
                for idx, cell in enumerate(row):
                    if cell is not None:
                        cell_cleaned = re.sub(r'\s+', ' ', str(cell).strip())
                        cell_lower = cell_cleaned.lower()
                        if cell_lower not in ['', 'prn', 'student name', 'overall']:
                            subjects.append({
                                "name": cell_cleaned,
                                "start_idx": idx
                            })
                            
                start_data_idx = i + 2
            else:
                # Single header case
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

    # Map column offsets
    if overall_idx != -1:
        overall_total_idx = overall_idx
        overall_attended_idx = overall_idx + 1
        overall_percent_idx = overall_idx + 2
    else:
        overall_total_idx = -1
        overall_attended_idx = -1
        overall_percent_idx = attendance_idx

    # Process data rows
    parsed_data = []
    for row in all_rows[start_data_idx:]:
        if len(row) < max(prn_idx, overall_percent_idx) + 1:
            continue
        
        # Skip repeated header rows or labels
        cell_prn = str(row[prn_idx]).strip().lower() if row[prn_idx] is not None else ""
        if cell_prn == 'prn' or 'student name' in cell_prn or not cell_prn or cell_prn == 'none':
            continue
            
        cell_att_str = str(row[overall_percent_idx]).strip().lower() if row[overall_percent_idx] is not None else ""
        if cell_att_str == '%' or 'attendance' in cell_att_str or 'total' in cell_att_str or 'attended' in cell_att_str:
            continue
        
        raw_prn = row[prn_idx]
        if raw_prn is None:
            continue

        # Normalize PRN
        prn_str = str(raw_prn).strip()
        if prn_str.endswith('.0'):
            prn_str = prn_str[:-2]
        
        if not prn_str or prn_str.lower() == 'none':
            continue

        # Clean and parse overall metrics
        try:
            overall_total = int(float(str(row[overall_total_idx]).strip())) if overall_total_idx != -1 and row[overall_total_idx] is not None else None
        except (ValueError, TypeError):
            overall_total = None
            
        try:
            overall_attended = int(float(str(row[overall_attended_idx]).strip())) if overall_attended_idx != -1 and row[overall_attended_idx] is not None else None
        except (ValueError, TypeError):
            overall_attended = None
            
        try:
            overall_percent = float(str(row[overall_percent_idx]).strip().replace('%', '')) if row[overall_percent_idx] is not None else None
        except (ValueError, TypeError):
            continue

        if overall_percent is None:
            continue
        
        # Parse subject breakdown
        subject_breakdown = {}
        for sub in subjects:
            s_idx = sub["start_idx"]
            if len(row) > s_idx + 2:
                raw_tot = row[s_idx]
                raw_att = row[s_idx+1]
                raw_pct = row[s_idx+2]
                
                try:
                    sub_tot = int(float(str(raw_tot).strip())) if raw_tot is not None else None
                except (ValueError, TypeError):
                    sub_tot = None
                    
                try:
                    sub_att = int(float(str(raw_att).strip())) if raw_att is not None else None
                except (ValueError, TypeError):
                    sub_att = None
                    
                try:
                    sub_pct = float(str(raw_pct).strip().replace('%', '')) if raw_pct is not None else None
                except (ValueError, TypeError):
                    sub_pct = None
                    
                subject_breakdown[sub["name"]] = {
                    "total": sub_tot,
                    "attended": sub_att,
                    "percent": sub_pct
                }
        
        parsed_data.append({
            "PRN": prn_str,
            "overall_total": overall_total,
            "overall_attended": overall_attended,
            "overall_percent": overall_percent,
            "subject_breakdown": subject_breakdown
        })

    df_attendance = pd.DataFrame(parsed_data)
    if df_attendance.empty:
        df_attendance = pd.DataFrame(columns=["PRN", "overall_total", "overall_attended", "overall_percent", "subject_breakdown"])
        
    return df_attendance

def normalize_prn(val: Any) -> str:
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s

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

@app.post("/api/parse-details")
def parse_details(req: ParseDetailsRequest):
    """
    Downloads Excel details from Storage path, parses columns, 
    and upserts rows into 'students_master' database table.
    """
    try:
        client = get_supabase_client()
    except HTTPException as he:
        return JSONResponse(
            status_code=he.status_code,
            content={"success": False, "error_code": "CONFIG_ERROR", "message": he.detail}
        )

    # 1. Download
    try:
        excel_bytes = client.storage.from_("app-data").download(req.storage_path)
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_400_BAD_REQUEST,
            content={
                "success": False,
                "error_code": "STORAGE_DOWNLOAD_FAILED",
                "message": f"Failed to download Excel file from storage path '{req.storage_path}': {str(e)}"
            }
        )

    # 2. Parse Excel
    try:
        df = parse_excel(excel_bytes)
    except HTTPException as he:
        return JSONResponse(
            status_code=he.status_code,
            content={"success": False, "error_code": "EXCEL_PARSING_FAILED", "message": he.detail}
        )
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_400_BAD_REQUEST,
            content={"success": False, "error_code": "EXCEL_PARSING_FAILED", "message": f"Unexpected parsing error: {str(e)}"}
        )

    # 3. Format rows and Upsert
    rows = []
    response_students = []
    for _, row in df.iterrows():
        prn_norm = normalize_prn(row["PRN"])
        if not prn_norm:
            continue
        
        name = clean_string(row["Student Name"])
        student_phone = clean_mobile(row["Student Mobile Number"])
        father_phone = clean_mobile(row["Father Mobile Number"])
        email = clean_string(row["Student Email ID"])

        rows.append({
            "prn": prn_norm,
            "name": name,
            "student_phone": student_phone,
            "father_phone": father_phone,
            "email": email,
            "classroom_id": req.classroom_id
        })
        
        response_students.append({
            "prn": prn_norm,
            "name": name,
            "student_phone": student_phone,
            "father_phone": father_phone,
            "email": email
        })

    if rows:
        try:
            client.table("students_master").upsert(rows).execute()
        except Exception as e:
            return JSONResponse(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                content={
                    "success": False,
                    "error_code": "DATABASE_INSERT_FAILED",
                    "message": f"Failed to upsert records into 'students_master' table: {str(e)}"
                }
            )

    return {
        "success": True,
        "batch_id": req.batch_id,
        "total_students_parsed": len(rows),
        "rows_inserted": len(rows),
        "students": response_students
    }

@app.post("/api/parse-attendance")
def parse_attendance(req: ParseAttendanceRequest):
    """
    Downloads attendance PDF, parses metrics, retrieves student metadata from DB,
    joins, filters for low attendance (< threshold), inserts session mappings,
    and removes temporary PDF file.
    """
    try:
        client = get_supabase_client()
    except HTTPException as he:
        return JSONResponse(
            status_code=he.status_code,
            content={"success": False, "error_code": "CONFIG_ERROR", "message": he.detail}
        )

    # Validate session exists in DB
    try:
        session_check = client.table("sessions").select("id").eq("id", req.session_id).execute()
        if not session_check.data:
            return JSONResponse(
                status_code=status.HTTP_404_NOT_FOUND,
                content={
                    "success": False,
                    "error_code": "SESSION_NOT_FOUND",
                    "message": "No session exists with this ID. Create a session row first before uploading attendance."
                }
            )
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            content={
                "success": False,
                "error_code": "DATABASE_QUERY_FAILED",
                "message": f"Failed to validate session in 'sessions' table: {str(e)}"
            }
        )

    # 1. Download
    try:
        pdf_bytes = client.storage.from_("app-data").download(req.storage_path)
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_400_BAD_REQUEST,
            content={
                "success": False,
                "error_code": "STORAGE_DOWNLOAD_FAILED",
                "message": f"Failed to download PDF file from storage path '{req.storage_path}': {str(e)}"
            }
        )

    # 2. Parse PDF
    try:
        df_attendance = parse_pdf(pdf_bytes)
    except HTTPException as he:
        return JSONResponse(
            status_code=he.status_code,
            content={"success": False, "error_code": "PDF_PARSING_FAILED", "message": he.detail}
        )
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_400_BAD_REQUEST,
            content={"success": False, "error_code": "PDF_PARSING_FAILED", "message": f"Unexpected parsing error: {str(e)}"}
        )

    if df_attendance.empty:
        return {
            "success": True,
            "session_id": req.session_id,
            "total_students_in_pdf": 0,
            "total_below_75": 0,
            "rows_inserted": 0,
            "unmatched_prns": [],
            "students": []
        }

    # 3. Retrieve student metadata from database
    pdf_prns = [normalize_prn(p) for p in df_attendance['PRN'].tolist() if normalize_prn(p)]
    pdf_prns = list(set(pdf_prns))

    try:
        db_response = client.table("students_master").select("*").eq("classroom_id", req.classroom_id).in_("prn", pdf_prns).execute()
        students_master_rows = db_response.data
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            content={
                "success": False,
                "error_code": "DATABASE_QUERY_FAILED",
                "message": f"Failed to query 'students_master' table: {str(e)}"
            }
        )

    # 4. Merge, Filter, and Insert
    df_details = pd.DataFrame(students_master_rows)
    
    if not df_details.empty:
        df_details['PRN_norm'] = df_details['prn'].apply(normalize_prn)
        df_attendance['PRN_norm'] = df_attendance['PRN'].apply(normalize_prn)
        
        # Merge
        merged = pd.merge(df_details, df_attendance, on='PRN_norm', how='inner')
    else:
        merged = pd.DataFrame(columns=["prn", "name", "student_phone", "father_phone", "email", "overall_total", "overall_attended", "overall_percent", "subject_breakdown", "PRN_norm"])

    # Unmatched PRNs
    pdf_prn_set = set(pdf_prns)
    matched_prn_set = set(merged['PRN_norm'].tolist()) if not merged.empty else set()
    unmatched_prns = list(pdf_prn_set - matched_prn_set)

    # Filter below threshold
    if not merged.empty:
        filtered = merged[merged['overall_percent'] < req.threshold]
    else:
        filtered = pd.DataFrame(columns=merged.columns)

    session_rows = []
    response_students = []
    for _, row in filtered.iterrows():
        prn_norm = row['prn']
        name = row['name']
        student_phone = clean_mobile(row.get('student_phone'))
        father_phone = clean_mobile(row.get('father_phone'))
        email = clean_string(row.get('email'))
        
        overall_total = row.get('overall_total')
        overall_attended = row.get('overall_attended')
        overall_percent = float(row['overall_percent'])
        subject_breakdown = row.get('subject_breakdown')

        # Convert NaN values to None for clean database insertion
        overall_total_val = int(overall_total) if pd.notna(overall_total) else None
        overall_attended_val = int(overall_attended) if pd.notna(overall_attended) else None

        session_rows.append({
            "session_id": req.session_id,
            "prn": prn_norm,
            "overall_total": overall_total_val,
            "overall_attended": overall_attended_val,
            "overall_percent": overall_percent,
            "subject_breakdown": subject_breakdown,
            "status": "pending",
            "remark": None
        })

        response_students.append({
            "prn": prn_norm,
            "name": name,
            "student_phone": student_phone,
            "father_phone": father_phone,
            "email": email,
            "overall_total": overall_total_val,
            "overall_attended": overall_attended_val,
            "overall_percent": overall_percent,
            "subject_breakdown": subject_breakdown
        })

    if session_rows:
        try:
            client.table("session_students").insert(session_rows).execute()
        except Exception as e:
            return JSONResponse(
                status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
                content={
                    "success": False,
                    "error_code": "DATABASE_INSERT_FAILED",
                    "message": f"Failed to insert records into 'session_students' table: {str(e)}"
                }
            )

    # 5. Delete temp file from Storage
    try:
        client.storage.from_("app-data").remove([req.storage_path])
    except Exception as e:
        return JSONResponse(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            content={
                "success": False,
                "error_code": "STORAGE_DELETE_FAILED",
                "message": f"Session entries successfully saved, but failed to delete temp file '{req.storage_path}': {str(e)}"
            }
        )

    return {
        "success": True,
        "session_id": req.session_id,
        "total_students_in_pdf": int(df_attendance['PRN'].nunique()),
        "total_below_75": len(session_rows),
        "rows_inserted": len(session_rows),
        "unmatched_prns": unmatched_prns,
        "students": response_students
    }
