import streamlit as st
import sqlite3
import pandas as pd
import datetime
import io
import openpyxl
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils import get_column_letter
import zipfile
import os
import uuid
import re
import altair as alt

# --- Page Configuration ---
st.set_page_config(
    page_title="Form Ide Kaizen",
    layout="wide",
    page_icon="💡"
)

# --- Custom CSS untuk UI yang lebih modern ---
st.markdown("""
<style>
    /* Main styling */
    .stApp {
        background-color: #f8f9fa;saat 
    }
    
    /* Metric cards styling */
    [data-testid="stMetricValue"] {
        font-size: 28px;
        font-weight: bold;
    }
    
    /* Dataframe styling */
    .stDataFrame {
        border-radius: 10px;
        overflow: hidden;
    }
    
    /* Button styling */
    .stButton > button {
        border-radius: 8px;
        font-weight: 600;
        transition: all 0.3s ease;
    }
    
    .stButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    }
    
    /* Info boxes */
    .stAlert {
        border-radius: 10px;
        border-left: 5px solid;
    }
    
    /* Tabs styling */
    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
    }
    
    .stTabs [data-baseweb="tab"] {
        border-radius: 8px 8px 0 0;
        padding: 10px 20px;
        font-weight: 600;
    }
    
    /* Progress bar */
    .stProgress > div > div > div {
        border-radius: 10px;
    }
    
    /* Expander */
    .streamlit-expanderHeader {
        border-radius: 8px;
        font-weight: 600;
    }
    
    /* Input fields */
    .stTextInput > div > div > input,
    .stTextArea > div > div > textarea,
    .stSelectbox > div > div > select {
        border-radius: 8px;
    }
    
    /* Container styling */
    .element-container {
        margin-bottom: 1rem;
    }
    
    /* Custom card styling */
    .custom-card {
        background: white;
        padding: 20px;
        border-radius: 12px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        margin-bottom: 20px;
    }
    
    /* Header styling */
    h1, h2, h3 {
        font-weight: 700;
    }
    
    h1 {
        color: #1e3a8a;
    }
    
    h2 {
        color: #2563eb;
    }
    
    h3 {
        color: #3b82f6;
    }
</style>
""", unsafe_allow_html=True)

# --- Helper Functions ---

# Create a directory to store uploaded images if it doesn't exist
IMAGES_DIR = "kaizen_images"
if not os.path.exists(IMAGES_DIR):
    os.makedirs(IMAGES_DIR)

# Create a directory to store generated Excel files
EXCEL_DIR = "excel_kaizen"
if not os.path.exists(EXCEL_DIR):
    os.makedirs(EXCEL_DIR)

def clean_filename(filename):
    """Clean up filename to be filesystem-safe."""
    # Replace any character that is not a letter, number, dot, or underscore with an underscore
    sanitized_filename = re.sub(r'[^\w\.-]', '_', filename)
    # Remove consecutive underscores
    sanitized_filename = re.sub(r'__+', '_', sanitized_filename)
    return sanitized_filename.strip('_')

def get_table_columns(cursor, table_name):
    """Get list of existing columns in a table."""
    try:
        cursor.execute(f"PRAGMA table_info({table_name})")
        columns = [row[1] for row in cursor.fetchall()]
        return columns
    except sqlite3.OperationalError:
        return []

def add_column_if_not_exists(cursor, table_name, column_name, column_type):
    """Add a column to a table if it doesn't exist."""
    try:
        existing_columns = get_table_columns(cursor, table_name)
        if column_name not in existing_columns:
            cursor.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {column_type}")
            return True
        return False
    except sqlite3.OperationalError as e:
        st.warning(f"⚠️ Could not add column {column_name}: {str(e)}")
        return False

def migrate_numeric_columns():
    """Migrate and fix numeric columns in existing database."""
    try:
        conn = sqlite3.connect('kaizen_db.sqlite')
        cursor = conn.cursor()
        
        # Get all records
        cursor.execute("SELECT id, tc_score_originality, tc_score_realization, tc_score_implementation, tc_score_benefit, tc_total_score FROM kaizen_ideas")
        rows = cursor.fetchall()
        
        updated = 0
        for row in rows:
            row_id = row[0]
            # Convert each score to integer, handling None and invalid values
            scores = []
            for i in range(1, 6):  # indices 1-5 are score columns
                try:
                    if row[i] is not None and str(row[i]).strip() != '':
                        scores.append(int(float(row[i])))
                    else:
                        scores.append(None)
                except (ValueError, TypeError):
                    scores.append(None)
            
            # Update only if needed
            if any(s is not None for s in scores):
                cursor.execute('''
                    UPDATE kaizen_ideas 
                    SET tc_score_originality = ?, 
                        tc_score_realization = ?, 
                        tc_score_implementation = ?, 
                        tc_score_benefit = ?,
                        tc_total_score = ?
                    WHERE id = ?
                ''', (*scores, row_id))
                updated += 1
        
        conn.commit()
        conn.close()
        
        if updated > 0:
            st.success(f"✅ Berhasil memigrasi {updated} record dengan data numerik yang diperbaiki")
        
        return True
        
    except Exception as e:
        st.warning(f"⚠️ Migration warning: {str(e)}")
        return False

def init_db():
    """Initialize database with flexible schema migration."""
    try:
        conn = sqlite3.connect('kaizen_db.sqlite')
        cursor = conn.cursor()
        
        # ============ TABLE 1: kaizen_ideas ============
        # Create table with minimal required columns
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS kaizen_ideas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                submission_date TEXT,
                status TEXT,
                work_location TEXT,
                title TEXT,
                classification TEXT,
                proposer1_name TEXT,
                proposer2_name TEXT,
                proposer1_position TEXT,
                proposer2_position TEXT,
                proposer1_reg_no TEXT,
                proposer2_reg_no TEXT,
                proposer1_dept TEXT,
                proposer2_dept TEXT,
                background TEXT,
                current_condition TEXT,
                kaizen_idea TEXT,
                estimated_cost TEXT,
                estimated_benefit TEXT,
                image_paths TEXT,
                excel_path TEXT
            )
        ''')
        
        # Define all additional columns needed
        additional_columns = [
            ('tc_score_originality', 'INTEGER'),
            ('tc_score_realization', 'INTEGER'),
            ('tc_score_implementation', 'INTEGER'),
            ('tc_score_benefit', 'INTEGER'),
            ('tc_total_score', 'INTEGER'),
            ('tc_level', 'TEXT'),
            ('tc_comment', 'TEXT'),
            ('tc_reviewed_date', 'TEXT'),
            ('qa_comment', 'TEXT'),
            ('qa_reviewed_date', 'TEXT'),
            ('presdir_comment', 'TEXT'),
            ('presdir_reviewed_date', 'TEXT')
        ]
        
        # Add columns if they don't exist
        for col_name, col_type in additional_columns:
            add_column_if_not_exists(cursor, 'kaizen_ideas', col_name, col_type)
        
        # ============ TABLE 2: users ============
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS users (
                username TEXT PRIMARY KEY,
                password TEXT,
                role TEXT
            )
        ''')
        
        # Add role column if missing (for old databases)
        add_column_if_not_exists(cursor, 'users', 'role', 'TEXT')
        
        # Insert/Update default users
        default_users = [
            ('TC', 'tece', 'TC'),
            ('QA', 'qa123', 'QA'),
            ('PRESDIR', 'presdir123', 'PRESDIR')
        ]
        
        for username, password, role in default_users:
            cursor.execute("SELECT * FROM users WHERE username = ?", (username,))
            if not cursor.fetchone():
                cursor.execute("INSERT INTO users (username, password, role) VALUES (?, ?, ?)", 
                             (username, password, role))
            else:
                # Update role if user exists but role is missing
                cursor.execute("UPDATE users SET role = ? WHERE username = ? AND (role IS NULL OR role = '')", 
                             (role, username))
        
        # ============ TABLE 3: monthly_approvals ============
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS monthly_approvals (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                month TEXT UNIQUE,
                tc_approved BOOLEAN DEFAULT 0,
                tc_approved_date TEXT,
                qa_approved BOOLEAN DEFAULT 0,
                qa_approved_date TEXT,
                presdir_approved BOOLEAN DEFAULT 0,
                presdir_approved_date TEXT
            )
        ''')
        
        # Commit all changes
        conn.commit()
        conn.close()
        
        # Run migration for numeric columns (for old databases)
        migrate_numeric_columns()
        
        return True
        
    except sqlite3.Error as e:
        st.error(f"❌ Database initialization error: {str(e)}")
        if 'conn' in locals():
            conn.close()
        return False
    except Exception as e:
        st.error(f"❌ Unexpected error during database initialization: {str(e)}")
        if 'conn' in locals():
            conn.close()
        return False

def generate_excel_from_template(data_dict, image_data_list, save_path=None):
    try:
        workbook = openpyxl.load_workbook("FORM IDE KAIZEN.xlsx")
        
        form_sheet = workbook['01 FORM']
        lampiran_sheet = workbook['03 LAMPIRAN']
        
        form_sheet['B3'] = data_dict.get('submission_date', '')
        form_sheet['B5'] = data_dict.get('work_location', '')
        form_sheet['B7'] = data_dict.get('title', '')
        
        form_sheet['B9'] = data_dict.get('proposer1_name', '')
        form_sheet['B10'] = data_dict.get('proposer2_name', '')
        
        form_sheet['B12'] = data_dict.get('proposer1_position', '')
        form_sheet['B13'] = data_dict.get('proposer2_position', '')
        
        form_sheet['B15'] = data_dict.get('proposer1_reg_no', '')
        form_sheet['B16'] = data_dict.get('proposer2_reg_no', '')
        
        form_sheet['B18'] = data_dict.get('proposer1_dept', '')
        form_sheet['B19'] = data_dict.get('proposer2_dept', '')
        
        form_sheet['B21'] = data_dict.get('background', '')
        form_sheet['B23'] = data_dict.get('current_condition', '')
        form_sheet['B25'] = data_dict.get('kaizen_idea', '')
        form_sheet['B27'] = data_dict.get('estimated_cost', '')
        form_sheet['B29'] = data_dict.get('estimated_benefit', '')
        
        form_sheet['B31'] = data_dict.get('status', '')
        form_sheet['B32'] = data_dict.get('classification', '')
        
        lampiran_sheet.column_dimensions['A'].width = 40
        row_offset = 1
        for img_data in image_data_list:
            img = OpenpyxlImage(img_data)
            img.width = 250
            img.height = 150
            lampiran_sheet.add_image(img, f'A{row_offset}')
            row_offset += 10
            
        if save_path:
            workbook.save(save_path)
            return True, None
        else:
            virtual_workbook = io.BytesIO()
            workbook.save(virtual_workbook)
            virtual_workbook.seek(0)
            return None, virtual_workbook
            
    except FileNotFoundError:
        st.error("File template 'FORM IDE KAIZEN.xlsx' tidak ditemukan. Pastikan file berada di direktori yang sama dengan aplikasi.")
        return None, None
    except PermissionError:
        st.error("❌ **File template 'FORM IDE KAIZEN.xlsx' sedang dibuka di program lain!**")
        st.warning("⚠️ Silakan tutup file Excel tersebut terlebih dahulu, kemudian coba lagi.")
        return None, None
    except KeyError as e:
        st.error(f"Terjadi kesalahan: {e}. Pastikan worksheet '01 FORM' dan '03 LAMPIRAN' ada di file template Excel.")
        return None, None

def save_kaizen_idea(data_dict, uploaded_files):
    # Construct the desired filename
    proposer_name = clean_filename(data_dict.get('proposer1_name', 'Tanpa_Nama'))
    reg_no = clean_filename(data_dict.get('proposer1_reg_no', 'Tanpa_Reg'))
    title = clean_filename(data_dict.get('title', 'Tanpa_Judul'))
    
    excel_filename = f"{proposer_name}_{reg_no}_{title}.xlsx"
    excel_path = os.path.join(EXCEL_DIR, excel_filename)
    
    # Check if the file already exists
    if os.path.exists(excel_path):
        return None, None, "File dengan nama ini sudah ada. Mohon periksa kembali data pengaju atau judul Kaizen."
    
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    
    # Save images to a local directory
    image_paths_list = []
    image_data_list = []
    for uploaded_file in uploaded_files:
        file_extension = os.path.splitext(uploaded_file.name)[1]
        unique_filename = f"{uuid.uuid4()}{file_extension}"
        file_path = os.path.join(IMAGES_DIR, unique_filename)
        with open(file_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        image_paths_list.append(file_path)
        image_data_list.append(io.BytesIO(uploaded_file.getvalue()))
    image_paths_str = ",".join(image_paths_list)
    
    # Generate and save Excel file
    result = generate_excel_from_template(data_dict, image_data_list, save_path=excel_path)
    
    # Check if Excel generation failed
    if result is not None and result == (None, None):
        # Clean up uploaded images if Excel generation failed
        for img_path in image_paths_list:
            try:
                if os.path.exists(img_path):
                    os.remove(img_path)
            except:
                pass
        return None, None, "Gagal membuat file Excel. Pastikan file template 'FORM IDE KAIZEN.xlsx' tersedia dan tidak sedang dibuka."
    
    # Now save to the database with the Excel file path
    data = (
        data_dict['submission_date'],
        data_dict['status'],
        data_dict['work_location'],
        data_dict['title'],
        data_dict['classification'],
        data_dict['proposer1_name'],
        data_dict['proposer2_name'],
        data_dict['proposer1_position'],
        data_dict['proposer2_position'],
        data_dict['proposer1_reg_no'],
        data_dict['proposer2_reg_no'],
        data_dict['proposer1_dept'],
        data_dict['proposer2_dept'],
        data_dict['background'],
        data_dict['current_condition'],
        data_dict['kaizen_idea'],
        data_dict['estimated_cost'],
        data_dict['estimated_benefit'],
        image_paths_str,
        excel_path
    )
    
    cursor.execute('''
        INSERT INTO kaizen_ideas (
            submission_date, status, work_location, title, classification, 
            proposer1_name, proposer2_name, proposer1_position, proposer2_position,
            proposer1_reg_no, proposer2_reg_no, proposer1_dept, proposer2_dept,
            background, current_condition, kaizen_idea, estimated_cost, estimated_benefit, image_paths, excel_path
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', data)
    conn.commit()
    conn.close()

    # Read the newly created Excel file for the download button
    with open(excel_path, "rb") as f:
        excel_data = io.BytesIO(f.read())
    
    return excel_data, excel_filename, None

def save_kaizen_idea_with_replace(data_dict, uploaded_files, allow_replace=False):
    """Save kaizen idea with option to replace existing data."""
    # Construct the desired filename
    proposer_name = clean_filename(data_dict.get('proposer1_name', 'Tanpa_Nama'))
    reg_no = clean_filename(data_dict.get('proposer1_reg_no', 'Tanpa_Reg'))
    title = clean_filename(data_dict.get('title', 'Tanpa_Judul'))
    
    excel_filename = f"{proposer_name}_{reg_no}_{title}.xlsx"
    excel_path = os.path.join(EXCEL_DIR, excel_filename)
    
    # Check if the file already exists
    file_exists = os.path.exists(excel_path)
    
    if file_exists and not allow_replace:
        # Return special flag to indicate file exists
        return None, None, "FILE_EXISTS"
    
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    
    # If replacing, delete old data first
    if file_exists and allow_replace:
        # Find existing record by excel_path
        cursor.execute("SELECT id, image_paths FROM kaizen_ideas WHERE excel_path = ?", (excel_path,))
        existing = cursor.fetchone()
        
        if existing:
            # Delete old images
            old_image_paths = existing[1]
            if old_image_paths:
                for img_path in old_image_paths.split(','):
                    try:
                        if os.path.exists(img_path):
                            os.remove(img_path)
                    except:
                        pass
            
            # Delete old Excel file
            try:
                if os.path.exists(excel_path):
                    os.remove(excel_path)
            except:
                pass
            
            # Delete database record
            cursor.execute("DELETE FROM kaizen_ideas WHERE id = ?", (existing[0],))
    
    # Save images to a local directory
    image_paths_list = []
    image_data_list = []
    for uploaded_file in uploaded_files:
        file_extension = os.path.splitext(uploaded_file.name)[1]
        unique_filename = f"{uuid.uuid4()}{file_extension}"
        file_path = os.path.join(IMAGES_DIR, unique_filename)
        with open(file_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
        image_paths_list.append(file_path)
        image_data_list.append(io.BytesIO(uploaded_file.getvalue()))
    image_paths_str = ",".join(image_paths_list)
    
    # Generate and save Excel file
    result = generate_excel_from_template(data_dict, image_data_list, save_path=excel_path)
    
    # Check if Excel generation failed
    if result is not None and result == (None, None):
        # Clean up uploaded images if Excel generation failed
        for img_path in image_paths_list:
            try:
                if os.path.exists(img_path):
                    os.remove(img_path)
            except:
                pass
        conn.close()
        return None, None, "Gagal membuat file Excel. Pastikan file template 'FORM IDE KAIZEN.xlsx' tersedia dan tidak sedang dibuka."
    
    # Now save to the database with the Excel file path
    data = (
        data_dict['submission_date'],
        data_dict['status'],
        data_dict['work_location'],
        data_dict['title'],
        data_dict['classification'],
        data_dict['proposer1_name'],
        data_dict['proposer2_name'],
        data_dict['proposer1_position'],
        data_dict['proposer2_position'],
        data_dict['proposer1_reg_no'],
        data_dict['proposer2_reg_no'],
        data_dict['proposer1_dept'],
        data_dict['proposer2_dept'],
        data_dict['background'],
        data_dict['current_condition'],
        data_dict['kaizen_idea'],
        data_dict['estimated_cost'],
        data_dict['estimated_benefit'],
        image_paths_str,
        excel_path
    )
    
    cursor.execute('''
        INSERT INTO kaizen_ideas (
            submission_date, status, work_location, title, classification, 
            proposer1_name, proposer2_name, proposer1_position, proposer2_position,
            proposer1_reg_no, proposer2_reg_no, proposer1_dept, proposer2_dept,
            background, current_condition, kaizen_idea, estimated_cost, estimated_benefit, image_paths, excel_path
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', data)
    conn.commit()
    conn.close()

    # Read the newly created Excel file for the download button
    with open(excel_path, "rb") as f:
        excel_data = io.BytesIO(f.read())
    
    return excel_data, excel_filename, None

def get_kaizen_ideas():
    """Get all kaizen ideas with error handling."""
    try:
        conn = sqlite3.connect('kaizen_db.sqlite')
        df = pd.read_sql_query("SELECT * FROM kaizen_ideas", conn)
        conn.close()
        return df
    except sqlite3.Error as e:
        st.error(f"❌ Database error: {str(e)}")
        return pd.DataFrame()
    except Exception as e:
        st.error(f"❌ Error fetching data: {str(e)}")
        return pd.DataFrame()

def generate_zip_from_selection(selected_df):
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
        for index, row in selected_df.iterrows():
            image_paths_str = row['image_paths']
            if not image_paths_str:
                image_data_list = []
            else:
                image_paths_list = image_paths_str.split(',')
                image_data_list = []
                for img_path in image_paths_list:
                    if os.path.exists(img_path):
                        with open(img_path, "rb") as f:
                            image_data_list.append(io.BytesIO(f.read()))
                    else:
                        st.warning(f"File gambar tidak ditemukan: {os.path.basename(img_path)}")
                        
            data_dict = row.to_dict()
            _, excel_data = generate_excel_from_template(data_dict, image_data_list)
            
            if excel_data:
                excel_filename = os.path.basename(row['excel_path'])
                zip_file.writestr(excel_filename, excel_data.getvalue())
            else:
                st.warning(f"Gagal membuat file Excel untuk Kaizen: {row['title']}")
    
    zip_buffer.seek(0)
    return zip_buffer

def delete_kaizen_ideas(selected_df):
    """Menghapus ide yang dipilih dari DB dan menghapus file terkait."""
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    
    deleted_count = 0
    errors = []
    
    for index, row in selected_df.iterrows():
        try:
            idea_id = row['id']
            
            # 1. Hapus file Excel terkait
            excel_path = row.get('excel_path')
            if excel_path and os.path.exists(excel_path):
                try:
                    os.remove(excel_path)
                except OSError as e:
                    errors.append(f"Gagal menghapus Excel {os.path.basename(excel_path)}: {e}")
                    
            # 2. Hapus file gambar terkait
            image_paths_str = row.get('image_paths')
            if image_paths_str:
                image_paths_list = image_paths_str.split(',')
                for img_path in image_paths_list:
                    if img_path and os.path.exists(img_path):
                        try:
                            os.remove(img_path)
                        except OSError as e:
                            errors.append(f"Gagal menghapus gambar {os.path.basename(img_path)}: {e}")

            # 3. Hapus data dari database
            cursor.execute("DELETE FROM kaizen_ideas WHERE id = ?", (idea_id,))
            deleted_count += 1
            
        except Exception as e:
            errors.append(f"Gagal memproses penghapusan untuk ID {row.get('id', 'N/A')}: {e}")

    conn.commit()
    conn.close()
    return deleted_count, errors

def calculate_level(total_score):
    """Menghitung level berdasarkan total skor."""
    if total_score < 50:
        return "Motivasi"
    elif total_score >= 50 and total_score < 80:
        return "Level 2"
    else:
        return "Level 1"

def get_user_data_by_regno(reg_no):
    """Mengambil data user berdasarkan No Reg dari database dengan error handling."""
    if not reg_no or reg_no.strip() == "":
        return None
    
    try:
        conn = sqlite3.connect('kaizen_db.sqlite')
        cursor = conn.cursor()
        
        # Get the most recent submission with this reg_no
        cursor.execute("""
            SELECT proposer1_name, proposer1_position, proposer1_dept, work_location
            FROM kaizen_ideas 
            WHERE proposer1_reg_no = ? 
            ORDER BY submission_date DESC 
            LIMIT 1
        """, (reg_no,))
        
        result = cursor.fetchone()
        conn.close()
        
        if result:
            return {
                'name': result[0],
                'position': result[1],
                'dept': result[2],
                'work_location': result[3]
            }
        return None
        
    except sqlite3.Error as e:
        st.warning(f"⚠️ Database error: {str(e)}")
        return None
    except Exception as e:
        st.warning(f"⚠️ Error fetching user data: {str(e)}")
        return None

def get_dashboard_statistics():
    """Mengambil statistik untuk dashboard dengan error handling."""
    try:
        conn = sqlite3.connect('kaizen_db.sqlite')
        df = pd.read_sql_query("SELECT * FROM kaizen_ideas", conn)
        conn.close()
        
        if df.empty:
            return None
        
        # Convert data types safely
        df['submission_date'] = pd.to_datetime(df['submission_date'], errors='coerce')
        df['year'] = df['submission_date'].dt.year
        df['month'] = df['submission_date'].dt.month
        df['year_month'] = df['submission_date'].dt.strftime('%Y-%m')
        
        # Convert score columns to numeric, handling any non-numeric values
        numeric_columns = ['tc_score_originality', 'tc_score_realization', 
                          'tc_score_implementation', 'tc_score_benefit', 'tc_total_score']
        for col in numeric_columns:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
        
        # Safely filter scored ideas
        scored_df = df[df['tc_total_score'].notna() & (df['tc_total_score'] > 0)].copy()
        
        stats = {
            'total_ideas': len(df),
            'total_scored': len(scored_df),
            'total_unscored': len(df[df['tc_total_score'].isna() | (df['tc_total_score'] == 0)]),
            'avg_score': scored_df['tc_total_score'].mean() if len(scored_df) > 0 else 0,
            'level_1_count': len(df[df['tc_level'] == 'Level 1']),
            'level_2_count': len(df[df['tc_level'] == 'Level 2']),
            'motivasi_count': len(df[df['tc_level'] == 'Motivasi']),
            'ideas_by_month': df.groupby('year_month').size().to_dict(),
            'ideas_by_classification': df['classification'].str.split(',').explode().str.strip().value_counts().to_dict() if df['classification'].notna().any() else {},
            'ideas_by_dept': df['proposer1_dept'].value_counts().head(10).to_dict() if df['proposer1_dept'].notna().any() else {},
            'top_scorers': scored_df.nlargest(10, 'tc_total_score')[['title', 'proposer1_name', 'tc_total_score', 'submission_date']] if len(scored_df) > 0 else pd.DataFrame(),
            'ideas_above_80': df[df['tc_total_score'] >= 80],
            'monthly_above_80': df[df['tc_total_score'] >= 80].groupby('year_month').size().to_dict() if (df['tc_total_score'] >= 80).any() else {}
        }
        
        return stats
        
    except sqlite3.Error as e:
        st.error(f"❌ Database error: {str(e)}")
        return None
    except Exception as e:
        st.error(f"❌ Error calculating statistics: {str(e)}")
        import traceback
        st.error(f"Debug info: {traceback.format_exc()}")
        return None

def show_dashboard():
    """Menampilkan dashboard monitoring dan statistik."""
    st.title("📊 Dashboard Monitoring Ide Kaizen")
    
    stats = get_dashboard_statistics()
    
    if not stats:
        st.info("Belum ada data untuk ditampilkan.")
        return

    # === SECTION 1: KPI Cards dengan styling modern ===
    st.markdown("### 📈 Ringkasan Utama")
    
    col1, col2, col3, col4, col5 = st.columns(5)
    
    # KPI Card 1: Total Ide
    with col1:
        st.markdown("""
        <div style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); 
            padding: 20px; border-radius: 15px; box-shadow: 0 4px 15px rgba(102, 126, 234, 0.4);">
            <div style="color: white; font-size: 14px; font-weight: 600; margin-bottom: 8px;">📊 TOTAL IDE</div>
            <div style="color: white; font-size: 36px; font-weight: 800;">{}</div>
            <div style="color: rgba(255,255,255,0.8); font-size: 12px; margin-top: 8px;">Ide Terdaftar</div>
        </div>
        """.format(stats['total_ideas']), unsafe_allow_html=True)
    
    # KPI Card 2: Sudah Dinilai
    with col2:
        pct_scored = (stats['total_scored']/stats['total_ideas']*100) if stats['total_ideas'] > 0 else 0
        st.markdown("""
        <div style="background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%); 
            padding: 20px; border-radius: 15px; box-shadow: 0 4px 15px rgba(240, 147, 251, 0.4);">
            <div style="color: white; font-size: 14px; font-weight: 600; margin-bottom: 8px;">✅ SUDAH DINILAI</div>
            <div style="color: white; font-size: 36px; font-weight: 800;">{}</div>
            <div style="color: rgba(255,255,255,0.8); font-size: 12px; margin-top: 8px;">{}% dari Total</div>
        </div>
        """.format(stats['total_scored'], f"{pct_scored:.0f}"), unsafe_allow_html=True)
    
    # KPI Card 3: Rata-rata Skor
    with col3:
        avg_display = f"{stats['avg_score']:.1f}" if stats['avg_score'] > 0 else "0"
        st.markdown("""
        <div style="background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%); 
            padding: 20px; border-radius: 15px; box-shadow: 0 4px 15px rgba(79, 172, 254, 0.4);">
            <div style="color: white; font-size: 14px; font-weight: 600; margin-bottom: 8px;">⭐ RATA-RATA SKOR</div>
            <div style="color: white; font-size: 36px; font-weight: 800;">{}</div>
            <div style="color: rgba(255,255,255,0.8); font-size: 12px; margin-top: 8px;">dari 100</div>
        </div>
        """.format(avg_display), unsafe_allow_html=True)
    
    # KPI Card 4: Level 1
    with col4:
        st.markdown("""
        <div style="background: linear-gradient(135deg, #43e97b 0%, #38f9d7 100%); 
            padding: 20px; border-radius: 15px; box-shadow: 0 4px 15px rgba(67, 233, 123, 0.4);">
            <div style="color: white; font-size: 14px; font-weight: 600; margin-bottom: 8px;">🏆 LEVEL 1</div>
            <div style="color: white; font-size: 36px; font-weight: 800;">{}</div>
            <div style="color: rgba(255,255,255,0.8); font-size: 12px; margin-top: 8px;">Skor ≥ 80</div>
        </div>
        """.format(stats['level_1_count']), unsafe_allow_html=True)
    
    # KPI Card 5: Level 2
    with col5:
        st.markdown("""
        <div style="background: linear-gradient(135deg, #fa709a 0%, #fee140 100%); 
            padding: 20px; border-radius: 15px; box-shadow: 0 4px 15px rgba(250, 112, 154, 0.4);">
            <div style="color: white; font-size: 14px; font-weight: 600; margin-bottom: 8px;">⭐ LEVEL 2</div>
            <div style="color: white; font-size: 36px; font-weight: 800;">{}</div>
            <div style="color: rgba(255,255,255,0.8); font-size: 12px; margin-top: 8px;">Skor 50-79</div>
        </div>
        """.format(stats['level_2_count']), unsafe_allow_html=True)
    
    st.markdown("---")
    
    # === SECTION 1.5: Top Contributor Cards (2 kolom) ===
    col_top_left, col_top_right = st.columns(2)
    
    with col_top_left:
        # Get top contributor
        conn = sqlite3.connect('kaizen_db.sqlite')
        top_contributor = pd.read_sql_query("""
            SELECT proposer1_name, COUNT(*) as total_ide
            FROM kaizen_ideas
            GROUP BY proposer1_name
            ORDER BY total_ide DESC
            LIMIT 1
        """, conn)
        conn.close()
        
        if not top_contributor.empty:
            top_name = top_contributor.iloc[0]['proposer1_name']
            top_count = top_contributor.iloc[0]['total_ide']
            
            st.markdown(f"""
            <div style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); 
                padding: 25px; border-radius: 15px; box-shadow: 0 4px 15px rgba(102, 126, 234, 0.4); min-height: 160px;">
                <div style="color: white; font-size: 16px; font-weight: 600; margin-bottom: 12px;">🏆 TOP PENGAJU IDE</div>
                <div style="color: white; font-size: 28px; font-weight: 800; margin-bottom: 8px;">{top_name}</div>
                <div style="color: rgba(255,255,255,0.9); font-size: 18px; font-weight: 600;">{top_count} Ide Diajukan</div>
                <div style="color: rgba(255,255,255,0.8); font-size: 13px; margin-top: 8px;">&nbsp;</div>
                <div style="color: rgba(255,255,255,0.7); font-size: 11px; margin-top: 4px; font-style: italic;">&nbsp;</div>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.info("Belum ada data pengaju.")
    
    with col_top_right:
        # Get highest accumulated scorer based on level achievements
        conn = sqlite3.connect('kaizen_db.sqlite')
        accumulated_scores = pd.read_sql_query("""
            SELECT 
                proposer1_name,
                SUM(CASE 
                    WHEN tc_level = 'Level 1' THEN 4
                    WHEN tc_level = 'Level 2' THEN 2
                    WHEN tc_level = 'Motivasi' THEN 1
                    ELSE 0
                END) as accumulated_score,
                COUNT(*) as total_ideas
            FROM kaizen_ideas
            WHERE tc_level IS NOT NULL
            GROUP BY proposer1_name
            ORDER BY accumulated_score DESC
            LIMIT 1
        """, conn)
        conn.close()
        
        if not accumulated_scores.empty:
            top_scorer = accumulated_scores.iloc[0]
            scorer_name = top_scorer['proposer1_name']
            accumulated_score = int(top_scorer['accumulated_score'])
            total_ideas = int(top_scorer['total_ideas'])
            
            st.markdown(f"""
            <div style="background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%); 
                padding: 25px; border-radius: 15px; box-shadow: 0 4px 15px rgba(240, 147, 251, 0.4); min-height: 160px;">
                <div style="color: white; font-size: 16px; font-weight: 600; margin-bottom: 12px;">⭐ SKOR TERTINGGI (AKUMULASI)</div>
                <div style="color: white; font-size: 28px; font-weight: 800; margin-bottom: 8px;">{scorer_name}</div>
                <div style="color: rgba(255,255,255,0.9); font-size: 18px; font-weight: 600;">Skor Akumulasi: {accumulated_score} Poin</div>
                <div style="color: rgba(255,255,255,0.8); font-size: 13px; margin-top: 8px;">dari {total_ideas} ide dinilai</div>
                <div style="color: rgba(255,255,255,0.7); font-size: 11px; margin-top: 4px; font-style: italic;">Level 1=4 poin | Level 2=2 poin | Motivasi=1 poin</div>
            </div>
            """, unsafe_allow_html=True)
        else:
            st.info("Belum ada ide yang dinilai.")
    
    st.markdown("---")
    
    # === SECTION 2: Charts dengan Altair (2 kolom) ===
    col_left, col_right = st.columns(2)
    
    with col_left:
        with st.expander("📅 Trend Pengajuan Ide Per Bulan", expanded=True):
            if stats['ideas_by_month']:
                # Prepare data for line chart
                chart_data = pd.DataFrame(list(stats['ideas_by_month'].items()), columns=['Bulan', 'Jumlah Ide'])
                chart_data = chart_data.sort_values('Bulan')
                
                # Create Altair line chart
                line_chart = alt.Chart(chart_data).mark_line(
                    point=alt.OverlayMarkDef(filled=False, fill='white', size=80),
                    color='#667eea',
                    strokeWidth=3
                ).encode(
                    x=alt.X('Bulan:N', title='Bulan', axis=alt.Axis(labelAngle=-45)),
                    y=alt.Y('Jumlah Ide:Q', title='Jumlah Ide'),
                    tooltip=['Bulan:N', 'Jumlah Ide:Q']
                ).properties(
                    height=300
                ).configure_axis(
                    labelFontSize=11,
                    titleFontSize=13
                ).configure_view(
                    strokeWidth=0
                )
                
                st.altair_chart(line_chart, use_container_width=True)
            else:
                st.info("Belum ada data bulan.")
    
    with col_right:
        with st.expander("🏷️ Distribusi Klasifikasi", expanded=True):
            if stats['ideas_by_classification']:
                # Prepare data
                chart_data = pd.DataFrame(list(stats['ideas_by_classification'].items()), columns=['Klasifikasi', 'Jumlah'])
                
                # Create Altair bar chart
                bar_chart = alt.Chart(chart_data).mark_bar(
                    cornerRadiusTopLeft=8,
                    cornerRadiusTopRight=8
                ).encode(
                    x=alt.X('Klasifikasi:N', title='Klasifikasi', sort='-y'),
                    y=alt.Y('Jumlah:Q', title='Jumlah Ide'),
                    color=alt.Color('Klasifikasi:N', 
                        scale=alt.Scale(scheme='tableau10'),
                        legend=None
                    ),
                    tooltip=['Klasifikasi:N', 'Jumlah:Q']
                ).properties(
                    height=300
                ).configure_axis(
                    labelFontSize=11,
                    titleFontSize=13
                ).configure_view(
                    strokeWidth=0
                )
                
                st.altair_chart(bar_chart, use_container_width=True)
            else:
                st.info("Belum ada data klasifikasi.")
    
    
    # === SECTION 3: Top Departments (3 kolom) ===
    with st.expander("🏢 Top 10 Departemen/Seksi Teraktif", expanded=True):
        if stats['ideas_by_dept']:
            dept_df = pd.DataFrame(list(stats['ideas_by_dept'].items()), columns=['Departemen', 'Jumlah Ide'])
            
            col1, col2, col3 = st.columns([2, 1, 1])
            
            with col1:
                # Create horizontal bar chart
                bar_chart = alt.Chart(dept_df).mark_bar(
                    cornerRadiusTopRight=8,
                    cornerRadiusBottomRight=8,
                    color='#4ECDC4'
                ).encode(
                    y=alt.Y('Departemen:N', title='Departemen', sort='-x'),
                    x=alt.X('Jumlah Ide:Q', title='Jumlah Ide'),
                    tooltip=['Departemen:N', 'Jumlah Ide:Q']
                ).properties(
                    height=400
                ).configure_axis(
                    labelFontSize=11,
                    titleFontSize=13
                ).configure_view(
                    strokeWidth=0
                )
                
                st.altair_chart(bar_chart, use_container_width=True)
            
            with col2:
                st.markdown("**📊 Top 5:**")
                st.dataframe(dept_df.head(5), hide_index=True, use_container_width=True, height=350)
            
            with col3:
                st.markdown("**📊 Lainnya:**")
                st.dataframe(dept_df.tail(5), hide_index=True, use_container_width=True, height=350)
        else:
            st.info("Belum ada data departemen.")

    
    # === SECTION 4: Top 10 Ide dengan Skor Tertinggi ===
    with st.expander("🏆 Top 10 Ide dengan Skor Tertinggi", expanded=True):
        if not stats['top_scorers'].empty:
            top_df = stats['top_scorers'].copy()
            top_df['submission_date'] = pd.to_datetime(top_df['submission_date']).dt.strftime('%Y-%m-%d')
            top_df.columns = ['Judul Ide', 'Pengusul', 'Skor', 'Tanggal']
            
            col1, col2 = st.columns([2, 1])
            
            with col1:
                st.dataframe(
                    top_df,
                    hide_index=True,
                    use_container_width=True,
                    height=400,
                    column_config={
                        "Skor": st.column_config.ProgressColumn(
                            "Skor",
                            help="Skor penilaian TC",
                            format="%d",
                            min_value=0,
                            max_value=100,
                        ),
                    }
                )
            
            with col2:
                st.markdown("**📊 Visualisasi Skor:**")
                # Create bar chart for top scorers
                bar_chart = alt.Chart(top_df).mark_bar(
                    cornerRadiusTopRight=8,
                    cornerRadiusBottomRight=8
                ).encode(
                    y=alt.Y('Pengusul:N', title='Pengusul', sort='-x'),
                    x=alt.X('Skor:Q', title='Skor', scale=alt.Scale(domain=[0, 100])),
                    color=alt.Color('Skor:Q', 
                        scale=alt.Scale(scheme='goldred', domain=[0, 100]),
                        legend=None
                    ),
                    tooltip=['Pengusul:N', 'Skor:Q']
                ).properties(
                    height=350
                ).configure_axis(
                    labelFontSize=10,
                    titleFontSize=12
                ).configure_view(
                    strokeWidth=0
                )
                
                st.altair_chart(bar_chart, use_container_width=True)
        else:
            st.info("Belum ada ide yang dinilai.")
    
    
    # === SECTION 5: Distribusi Level Kaizen (2 kolom) ===
    with st.expander("📊 Distribusi Level Kaizen", expanded=True):
        col1, col2 = st.columns(2)
        
        with col1:
            level_data = {
                'Level': ['Level 1 (≥80)', 'Level 2 (50-79)', 'Motivasi (<50)'],
                'Jumlah': [stats['level_1_count'], stats['level_2_count'], stats['motivasi_count']],
                'Warna': ['🟢', '🟡', '🔴']
            }
            level_df = pd.DataFrame(level_data)
            
            st.markdown("**📋 Data Level:**")
            st.dataframe(level_df, hide_index=True, use_container_width=True, height=180)
            
            # Create donut chart
            if stats['total_scored'] > 0:
                st.markdown("**📊 Donut Chart:**")
                donut_data = pd.DataFrame({
                    'Level': ['Level 1', 'Level 2', 'Motivasi'],
                    'Jumlah': [stats['level_1_count'], stats['level_2_count'], stats['motivasi_count']]
                })
                
                donut_chart = alt.Chart(donut_data).mark_arc(innerRadius=60, outerRadius=100).encode(
                    theta=alt.Theta('Jumlah:Q'),
                    color=alt.Color('Level:N', 
                        scale=alt.Scale(
                            domain=['Level 1', 'Level 2', 'Motivasi'],
                            range=['#28a745', '#ffc107', '#dc3545']
                        ),
                        legend=alt.Legend(title="Level")
                    ),
                    tooltip=['Level:N', 'Jumlah:Q']
                ).properties(
                    height=250
                )
                
                st.altair_chart(donut_chart, use_container_width=True)
        
        with col2:
            if stats['total_scored'] > 0:
                st.markdown("**📈 Persentase Distribusi:**")
                
                # Calculate percentages
                pct_l1 = stats['level_1_count'] / stats['total_scored'] * 100
                pct_l2 = stats['level_2_count'] / stats['total_scored'] * 100
                pct_m = stats['motivasi_count'] / stats['total_scored'] * 100
                
                # Level 1 Progress
                st.markdown("**🟢 Level 1 (≥80)**")
                st.progress(pct_l1 / 100)
                st.markdown(f"**{pct_l1:.1f}%** ({stats['level_1_count']} ide)")
                
                st.markdown("---")
                
                # Level 2 Progress
                st.markdown("**🟡 Level 2 (50-79)**")
                st.progress(pct_l2 / 100)
                st.markdown(f"**{pct_l2:.1f}%** ({stats['level_2_count']} ide)")
                
                st.markdown("---")
                
                # Motivasi Progress
                st.markdown("**🔴 Motivasi (<50)**")
                st.progress(pct_m / 100)
                st.markdown(f"**{pct_m:.1f}%** ({stats['motivasi_count']} ide)")

def get_monthly_approval_status(month):
    """Mendapatkan status approval untuk bulan tertentu."""
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM monthly_approvals WHERE month = ?", (month,))
    result = cursor.fetchone()
    conn.close()
    return result

def update_monthly_approval(month, role, approved=True):
    """Update status approval bulanan."""
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    
    today = datetime.date.today().strftime("%Y-%m-%d")
    
    # Check if month exists
    cursor.execute("SELECT * FROM monthly_approvals WHERE month = ?", (month,))
    if not cursor.fetchone():
        cursor.execute("INSERT INTO monthly_approvals (month) VALUES (?)", (month,))
    
    if role == 'TC':
        cursor.execute("UPDATE monthly_approvals SET tc_approved = ?, tc_approved_date = ? WHERE month = ?", 
                      (1 if approved else 0, today if approved else None, month))
    elif role == 'QA':
        cursor.execute("UPDATE monthly_approvals SET qa_approved = ?, qa_approved_date = ? WHERE month = ?", 
                      (1 if approved else 0, today if approved else None, month))
    elif role == 'PRESDIR':
        cursor.execute("UPDATE monthly_approvals SET presdir_approved = ?, presdir_approved_date = ? WHERE month = ?", 
                      (1 if approved else 0, today if approved else None, month))
    
    conn.commit()
    conn.close()

def initialize_tc_scoring_state(row):
    """Sinkronkan nilai widget penilaian TC dengan data dari database."""
    if row is None or 'id' not in row or pd.isna(row['id']):
        return

    idea_id = int(row['id'])
    active_key = "tc_active_row"
    selection_changed = st.session_state.get(active_key) != idea_id

    if selection_changed:
        st.session_state[active_key] = idea_id

    score_configs = [
        ("tc_score_originality", [0, 5, 20, 35], 0, f"tc_orig_{idea_id}"),
        ("tc_score_realization", [5, 10, 15], 0, f"tc_real_{idea_id}"),
        ("tc_score_implementation", [5, 10, 15], 0, f"tc_impl_{idea_id}"),
        ("tc_score_benefit", [0, 15, 35], 1, f"tc_benefit_{idea_id}")
    ]

    for column, options, fallback_idx, key in score_configs:
        if selection_changed or key not in st.session_state:
            raw_value = row.get(column, None)
            try:
                parsed_value = int(raw_value) if pd.notna(raw_value) else None
            except (TypeError, ValueError):
                parsed_value = None
            default_value = parsed_value if parsed_value in options else options[fallback_idx]
            st.session_state[key] = default_value

    comment_key = f"tc_comment_{idea_id}"
    if selection_changed or comment_key not in st.session_state:
        existing_comment = row.get('tc_comment', "")
        st.session_state[comment_key] = existing_comment if pd.notna(existing_comment) else ""

def show_tc_review():
    st.title("📋 Review & Penilaian Ide Kaizen (TC)")
    
    df = get_kaizen_ideas()
    
    if df.empty:
        st.info("Belum ada ide kaizen yang perlu direview.")
        return
    
    # Get current date for default values
    current_date = datetime.date.today()
    current_year = current_date.year
    current_month = current_date.month
    
    # Filter by month
    st.subheader("Pilih Bulan Review")
    col1, col2 = st.columns(2)
    with col1:
        # Set default year to current year
        year_list = list(range(2023, 2031))
        default_year_index = year_list.index(current_year) if current_year in year_list else len(year_list) - 1
        year = st.selectbox("Tahun", year_list, index=default_year_index)
    with col2:
        # Set default month to current month
        month = st.selectbox("Bulan", range(1, 13), index=current_month - 1, format_func=lambda x: datetime.date(2000, x, 1).strftime('%B'))
    
    selected_month = f"{year}-{month:02d}"
    
    # Filter ideas by selected month with error handling
    df['submission_date'] = pd.to_datetime(df['submission_date'], errors='coerce')
    df['month'] = df['submission_date'].dt.strftime('%Y-%m')
    monthly_df = df[df['month'] == selected_month].copy()
    
    # Reset index untuk mendapatkan urutan 0, 1, 2, ... tapi simpan semua kolom asli
    monthly_df = monthly_df.reset_index(drop=True)
    
    if monthly_df.empty:
        st.warning(f"Tidak ada ide kaizen yang diajukan pada {datetime.date(year, month, 1).strftime('%B %Y')}.")
        return
    
    # Check monthly approval status
    approval_status = get_monthly_approval_status(selected_month)
    if approval_status and approval_status[2]:  # tc_approved
        st.success(f"✅ Batch bulan {datetime.date(year, month, 1).strftime('%B %Y')} sudah di-approve oleh TC pada {approval_status[3]}")
    
    st.markdown("---")
    
    # Display selectable list of ideas with Batch Approval on the right
    col_table, col_approval = st.columns([3, 1])
    
    with col_table:
        st.subheader("Pilih Ide untuk Direview")
        
        # Prepare display dataframe
        display_df = monthly_df[['title', 'proposer1_name', 'submission_date', 'tc_total_score', 'tc_level']].copy()
        display_df['submission_date'] = display_df['submission_date'].dt.strftime('%Y-%m-%d')
        display_df.columns = ['Judul', 'Pengusul', 'Tanggal', 'Skor TC', 'Level']
        
        # Display selectable dataframe
        selected_ideas = st.dataframe(
            display_df,
            hide_index=True,
            on_select='rerun',
            selection_mode='single-row',
            use_container_width=True
        )
    
    with col_approval:
        st.subheader("Batch Approval")
        
        # Check if all ideas have been scored
        unscored = monthly_df[monthly_df['tc_total_score'].isna()]
        
        if not unscored.empty:
            st.warning(f"⚠️ {len(unscored)} ide belum dinilai")
            with st.expander("Lihat Detail"):
                for idx, row in unscored.iterrows():
                    st.write(f"• {row['title']}")
        else:
            st.success("✅ Semua dinilai")
            
            if st.button("🎯 Approve Batch", type="primary", use_container_width=True):
                update_monthly_approval(selected_month, 'TC', approved=True)
                st.success(f"✅ Batch {datetime.date(year, month, 1).strftime('%B %Y')} di-approve!")
                st.rerun()
        
    
    # Process selected idea
    if selected_ideas['selection']['rows']:
        selected_idx = selected_ideas['selection']['rows'][0]
        row = monthly_df.iloc[selected_idx]
        
        # Debug: Check if 'id' column exists
        if 'id' not in row or pd.isna(row['id']):
            st.error(f"❌ Error: Kolom 'id' tidak ditemukan atau kosong dalam data. Kolom yang tersedia: {list(row.index)}")
            st.stop()
        
        initialize_tc_scoring_state(row)
        idea_id = int(row['id'])

        st.markdown("---")
        # Show selected idea detail
        st.subheader(f"📄 Detail Ide: {row['title']}")
        
        # Detail Ide Section - Wider Description Area (Expandable)
        with st.expander("📋 Informasi Detail", expanded=True):
            detail_col1, detail_col2 = st.columns([1, 2])  # Ratio 1:2 untuk area deskripsi lebih lebar
            
            with detail_col1:
                st.write("**Informasi Umum:**")
                st.write(f"**Lokasi Kerja:** {row['work_location']}")
                st.write(f"**Klasifikasi:** {row['classification']}")
                st.write(f"**Status:** {row['status']}")
                st.write(f"**Tanggal Pengajuan:** {row['submission_date'].strftime('%Y-%m-%d')}")
                
                st.write("\n**Pengusul:**")
                st.write(f"**1. {row['proposer1_name']}**")
                st.write(f"   - Jabatan: {row['proposer1_position']}")
                st.write(f"   - No Reg: {row['proposer1_reg_no']}")
                st.write(f"   - Dept/Seksi: {row['proposer1_dept']}")
                
                if row['proposer2_name']:
                    st.write(f"\n**2. {row['proposer2_name']}**")
                    st.write(f"   - Jabatan: {row['proposer2_position']}")
                    st.write(f"   - No Reg: {row['proposer2_reg_no']}")
                    st.write(f"   - Dept/Seksi: {row['proposer2_dept']}")
                
            with detail_col2:
                st.write("**Deskripsi Ide:**")
                st.write(f"**Latar Belakang/Tujuan:**")
                st.info(row['background'])
                
                st.write(f"**Kondisi Saat Ini:**")
                st.info(row['current_condition'])
                
                st.write(f"**Ide Kaizen:**")
                st.info(row['kaizen_idea'])
                
                st.write(f"**Estimasi Biaya:**")
                st.write(row['estimated_cost'] if row['estimated_cost'] else "-")
                
                st.write(f"**Estimasi Keuntungan:**")
                st.info(row['estimated_benefit'])
        
        # Lampiran Gambar/Video (Expandable)
        with st.expander("🖼️ Lampiran Gambar/Video", expanded=False):
            image_paths_str = row.get('image_paths')
            if image_paths_str and image_paths_str.strip():
                image_paths_list = image_paths_str.split(',')
                
                # Display images in columns (max 5 per row)
                num_images = len(image_paths_list)
                if num_images > 0:
                    cols_per_row = 5
                    
                    for i in range(0, num_images, cols_per_row):
                        cols = st.columns(cols_per_row)
                        for j, col in enumerate(cols):
                            img_idx = i + j
                            if img_idx < num_images:
                                img_path = image_paths_list[img_idx].strip()
                                if img_path and os.path.exists(img_path):
                                    with col:
                                        try:
                                            st.image(img_path, caption=f"#{img_idx + 1}", width=200)
                                        except Exception as e:
                                            st.error(f"Gagal memuat gambar {img_idx + 1}: {str(e)}")
                                else:
                                    with col:
                                        st.warning(f"File tidak ditemukan: {os.path.basename(img_path)}")
                else:
                    st.info("Tidak ada lampiran gambar/video.")
            else:
                st.info("Tidak ada lampiran gambar/video.")
        

        # Scoring form - Compact layout (Expandable)
        with st.expander("📊 Penilaian TC", expanded=True):
            st.markdown("### Standar Evaluasi")

            originality_labels = {
                35: "a. Asli, belum pernah diterapkan di Parin (35)",
                20: "b. Modifikasi ide yang sudah ada (20)",
                5: "c. Meniru ide yang sudah ada tetapi reaktif (5)",
                0: "d. Ide asli tetapi tidak rasional (0)"
            }
            realization_labels = {
                15: "a. Dapat segera direalisasikan (15)",
                10: "b. Sebagian dapat dijalankan (10)",
                5: "c. Kemungkinan dapat dilaksanakan (5)"
            }
            implementation_labels = {
                15: "a. Dapat diterapkan di Dept lain / Seluruh area (15)",
                10: "b. Hanya dapat diterapkan di beberapa Dept (10)",
                5: "c. Hanya dapat diterapkan di lokasi kerja sendiri (5)"
            }
            benefit_labels = {
                35: "a. ≥ Rp 5.000.000 (35)",
                15: "b. < Rp 5.000.000 (15)",
                0: "c. Tidak dapat dimasukkan (0)"
            }
            
            # Score inputs based on new evaluation standards
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("**1️⃣ Keaslian Ide (max 35 poin)**")
                originality = st.selectbox(
                    "Pilih kategori:",
                    options=[0, 5, 20, 35],
                    format_func=lambda x: originality_labels[x],
                    key=f"tc_orig_{idea_id}"
                )
                
                st.markdown("**3️⃣ Dapat Diterapkan (max 15 poin)**")
                implementation = st.selectbox(
                    "Pilih kategori:",
                    options=[5, 10, 15],
                    format_func=lambda x: implementation_labels[x],
                    key=f"tc_impl_{idea_id}"
                )
            
            with col2:
                st.markdown("**2️⃣ Keuntungan Dapat Direalisasikan (max 15 poin)**")
                realization = st.selectbox(
                    "Pilih kategori:",
                    options=[5, 10, 15],
                    format_func=lambda x: realization_labels[x],
                    key=f"tc_real_{idea_id}"
                )
                
                st.markdown("**4️⃣ Estimasi Keuntungan per Bulan (max 35 poin)**")
                benefit = st.selectbox(
                    "Pilih kategori:",
                    options=[0, 15, 35],
                    format_func=lambda x: benefit_labels[x],
                    key=f"tc_benefit_{idea_id}"
                )
            
            st.markdown("---")
            
            # Progress bars in 2 rows
            st.markdown("**📊 Visualisasi Skor:**")
            pcol1, pcol2 = st.columns(2)
            with pcol1:
                st.write(f"Keaslian: {originality}/35")
                st.progress(originality / 35)
                st.write(f"Dapat Diterapkan: {implementation}/15")
                st.progress(implementation / 15)
            with pcol2:
                st.write(f"Direalisasikan: {realization}/15")
                st.progress(realization / 15)
                st.write(f"Estimasi Keuntungan: {benefit}/35")
                st.progress(benefit / 35)
        
        # Calculate total score (outside expander)
        total_score = originality + realization + implementation + benefit
        level = calculate_level(total_score)
        
        # Determine color
        if total_score >= 80:
            score_color = "#28a745"
            icon = "🏆"
        elif total_score >= 50:
            score_color = "#ffc107"
            icon = "⭐"
        else:
            score_color = "#dc3545"
            icon = "💡"
        
        st.markdown("---")
        st.markdown("### 📋 Hasil Penilaian & Komentar")
        
        # Compact result display
        rcol1, rcol2, rcol3 = st.columns([1, 1, 2])
        
        with rcol1:
            st.markdown(f"""
            <div style="background: linear-gradient(135deg, {score_color}20 0%, {score_color}10 100%);
                padding: 15px; border-radius: 12px; border-left: 4px solid {score_color}; text-align: center;">
                <div style="font-size: 32px;">{icon}</div>
                <div style="color: {score_color}; font-size: 32px; font-weight: 800;">{total_score}</div>
                <div style="color: #64748b; font-size: 12px; font-weight: 600;">Total Skor (dari 100)</div>
            </div>
            """, unsafe_allow_html=True)
        
        with rcol2:
            st.markdown(f"""
            <div style="background: linear-gradient(135deg, {score_color}15 0%, {score_color}05 100%);
                padding: 15px; border-radius: 12px; border: 2px solid {score_color}40; text-align: center;">
                <div style="color: #64748b; font-size: 12px; font-weight: 600; margin-bottom: 8px;">LEVEL</div>
                <div style="color: {score_color}; font-size: 24px; font-weight: 800;">{level}</div>
            </div>
            """, unsafe_allow_html=True)
        
        with rcol3:
            tc_comment = st.text_area(
                "💬 Komentar TC:", 
                key=f"tc_comment_{idea_id}",
                height=100,
                placeholder="Masukkan komentar atau catatan review..."
            )
        
        # Save button (outside expander)
        if st.button(f"💾 Simpan Penilaian", key=f"tc_save_{idea_id}", type="primary", use_container_width=True):
            try:
                originality_val = int(st.session_state.get(f"tc_orig_{idea_id}", 0))
                realization_val = int(st.session_state.get(f"tc_real_{idea_id}", 0))
                implementation_val = int(st.session_state.get(f"tc_impl_{idea_id}", 0))
                benefit_val = int(st.session_state.get(f"tc_benefit_{idea_id}", 0))
                tc_comment_val = st.session_state.get(f"tc_comment_{idea_id}", "")

                total_score_val = originality_val + realization_val + implementation_val + benefit_val
                level_val = calculate_level(total_score_val)

                conn = sqlite3.connect('kaizen_db.sqlite')
                cursor = conn.cursor()
                today = datetime.date.today().strftime("%Y-%m-%d")
                
                # Execute UPDATE query
                cursor.execute('''
                    UPDATE kaizen_ideas 
                    SET tc_score_originality = ?, 
                        tc_score_realization = ?, 
                        tc_score_implementation = ?, 
                        tc_score_benefit = ?,
                        tc_total_score = ?,
                        tc_level = ?,
                        tc_comment = ?,
                        tc_reviewed_date = ?
                    WHERE id = ?
                ''', (originality_val, realization_val, implementation_val, benefit_val, total_score_val, level_val, tc_comment_val, today, idea_id))
                
                # Check if update was successful
                rows_affected = cursor.rowcount
                
                # Commit the transaction
                conn.commit()
                conn.close()
                
                if rows_affected > 0:
                    st.success(f"✅ Penilaian untuk '{row['title']}' berhasil disimpan!")
                    st.balloons()
                    # Add small delay before rerun
                    import time
                    time.sleep(0.5)
                    st.session_state['tc_active_row'] = None
                    st.rerun()
                else:
                    st.info("ℹ️ Tidak ada perubahan yang disimpan karena nilai penilaian tidak berubah.")
                    
            except sqlite3.Error as e:
                st.error(f"❌ Database error: {str(e)}")
                if 'conn' in locals():
                    conn.close()
            except Exception as e:
                st.error(f"❌ Error saat menyimpan: {str(e)}")
                if 'conn' in locals():
                    conn.close()
    else:
        st.info("👆 Pilih salah satu ide dari tabel di atas untuk melihat detail dan memberikan penilaian.")

def show_qa_review():
    st.title("📋 Review Ide Kaizen (QA - Kadiv)")
    
    # Get all approved batches by TC
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    cursor.execute("""
        SELECT month, tc_approved_date, qa_approved, qa_approved_date 
        FROM monthly_approvals 
        WHERE tc_approved = 1
        ORDER BY month DESC
    """)
    approved_batches = cursor.fetchall()
    conn.close()
    
    if not approved_batches:
        st.info("Belum ada batch yang di-approve oleh TC.")
        return
    
    # Separate approved and pending batches
    pending_batches = [b for b in approved_batches if not b[2]]  # qa_approved = False
    completed_batches = [b for b in approved_batches if b[2]]  # qa_approved = True
    
    # Create tabs for pending and approved
    tab1, tab2 = st.tabs(["⏳ Menunggu Approval QA", "✅ Sudah Di-Approve QA"])
    
    with tab1:
        if not pending_batches:
            st.info("Tidak ada batch yang menunggu approval QA.")
        else:
            st.subheader(f"📋 Batch Menunggu Approval ({len(pending_batches)})")
            for batch in pending_batches:
                _render_qa_batch_content(batch, is_approved=False)
    
    with tab2:
        if not completed_batches:
            st.info("Belum ada batch yang di-approve QA.")
        else:
            st.subheader(f"✅ Batch Sudah Di-Approve ({len(completed_batches)})")
            for batch in completed_batches:
                _render_qa_batch_content(batch, is_approved=True)

def _render_qa_batch_content(batch, is_approved=False):
    """Helper function to render QA batch content"""
    batch_month = batch[0]
    tc_approved_date = batch[1]
    qa_approved = batch[2]
    qa_approved_date = batch[3]
    
    # Parse month for display
    year, month = batch_month.split('-')
    month_name = datetime.date(int(year), int(month), 1).strftime('%B %Y')
    
    status_icon = "✅" if qa_approved else "⏳"
    status_text = f"Sudah di-approve QA pada {qa_approved_date}" if qa_approved else "Menunggu approval QA"
    
    with st.expander(f"{status_icon} {month_name} - {status_text}"):
        st.info(f"Batch ini di-approve TC pada: {tc_approved_date}")
        
        # Get ideas for this month
        df = get_kaizen_ideas()
        df['submission_date'] = pd.to_datetime(df['submission_date'], errors='coerce')
        df['month'] = df['submission_date'].dt.strftime('%Y-%m')
        monthly_df = df[df['month'] == batch_month].copy()
        
        # Reset index untuk mendapatkan urutan 0, 1, 2, ... tapi simpan semua kolom asli (QA)
        monthly_df = monthly_df.reset_index(drop=True)
        
        if monthly_df.empty:
            st.warning(f"Tidak ada ide kaizen pada bulan ini.")
            return
        
        st.markdown("---")
        
        # Display selectable list of ideas for this month
        st.subheader("Pilih Ide untuk Direview")
        
        # Prepare display dataframe
        display_df = monthly_df[['title', 'proposer1_name', 'submission_date', 'tc_total_score', 'tc_level']].copy()
        display_df['submission_date'] = display_df['submission_date'].dt.strftime('%Y-%m-%d')
        display_df.columns = ['Judul', 'Pengusul', 'Tanggal', 'Skor TC', 'Level']
        
        # Display selectable dataframe
        selected_ideas = st.dataframe(
            display_df,
            hide_index=True,
            on_select='rerun',
            selection_mode='single-row',
            use_container_width=True,
            key=f"qa_select_{batch_month}"
        )
        
        # Display ideas for review
        if selected_ideas['selection']['rows']:
            selected_idx = selected_ideas['selection']['rows'][0]
            row = monthly_df.iloc[selected_idx]
            
            st.markdown("---")
            st.subheader(f"📄 Detail Ide: {row['title']}")
            
            # Detail Ide Section (Expandable)
            with st.expander("📋 Informasi Detail", expanded=True):
                col1, col2 = st.columns([1, 2])  # Ratio 1:2 untuk area deskripsi lebih lebar
                
                with col1:
                    st.write("**Informasi Umum:**")
                    st.write(f"**Lokasi Kerja:** {row['work_location']}")
                    st.write(f"**Klasifikasi:** {row['classification']}")
                    st.write(f"**Status:** {row['status']}")
                    st.write(f"**Tanggal Pengajuan:** {row['submission_date'].strftime('%Y-%m-%d')}")
                    
                    st.write("\n**Pengusul:**")
                    st.write(f"**1. {row['proposer1_name']}**")
                    st.write(f"   - Jabatan: {row['proposer1_position']}")
                    st.write(f"   - No Reg: {row['proposer1_reg_no']}")
                    st.write(f"   - Dept/Seksi: {row['proposer1_dept']}")
                    
                    if row['proposer2_name']:
                        st.write(f"\n**2. {row['proposer2_name']}**")
                        st.write(f"   - Jabatan: {row['proposer2_position']}")
                        st.write(f"   - No Reg: {row['proposer2_reg_no']}")
                        st.write(f"   - Dept/Seksi: {row['proposer2_dept']}")
                
                with col2:
                    st.write("**Deskripsi Ide:**")
                    st.write(f"**Latar Belakang/Tujuan:**")
                    st.info(row['background'])
                    
                    st.write(f"**Kondisi Saat Ini:**")
                    st.info(row['current_condition'])
                    
                    st.write(f"**Ide Kaizen:**")
                    st.info(row['kaizen_idea'])
                    
                    st.write(f"**Estimasi Biaya:**")
                    st.write(row['estimated_cost'] if row['estimated_cost'] else "-")
                    
                    st.write(f"**Estimasi Keuntungan:**")
                    st.info(row['estimated_benefit'])
            
            # Lampiran Gambar/Video (Expandable)
            with st.expander("🖼️ Lampiran Gambar/Video", expanded=False):
                image_paths_str = row.get('image_paths')
                if image_paths_str and image_paths_str.strip():
                    image_paths_list = image_paths_str.split(',')
                    
                    # Display images in columns (max 5 per row)
                    num_images = len(image_paths_list)
                    if num_images > 0:
                        cols_per_row = 5
                        
                        for i in range(0, num_images, cols_per_row):
                            cols = st.columns(cols_per_row)
                            for j, col in enumerate(cols):
                                img_idx = i + j
                                if img_idx < num_images:
                                    img_path = image_paths_list[img_idx].strip()
                                    if img_path and os.path.exists(img_path):
                                        with col:
                                            try:
                                                st.image(img_path, caption=f"#{img_idx + 1}", width=200)
                                            except Exception as e:
                                                st.error(f"Gagal memuat gambar {img_idx + 1}: {str(e)}")
                                    else:
                                        with col:
                                            st.warning(f"File tidak ditemukan: {os.path.basename(img_path)}")
                    else:
                        st.info("Tidak ada lampiran gambar/video.")
                else:
                    st.info("Tidak ada lampiran gambar/video.")
            
            # Penilaian TC (Expandable)
            with st.expander("📊 Penilaian TC", expanded=True):
                penilaian_col1, penilaian_col2 = st.columns(2)
                with penilaian_col1:
                    st.write(f"**Keaslian Ide:** {row['tc_score_originality']}/25")
                    st.write(f"**Realisasi:** {row['tc_score_realization']}/25")
                with penilaian_col2:
                    st.write(f"**Penerapan:** {row['tc_score_implementation']}/25")
                    st.write(f"**Estimasi Keuntungan:** {row['tc_score_benefit']}/25")
                
                st.success(f"**Total Skor: {row['tc_total_score']}/100 - Level: {row['tc_level']}**")
                st.write(f"**Komentar TC:** {row['tc_comment']}")
            
            st.markdown("---")
            
            qa_comment = st.text_area(
                "Komentar QA:", 
                value=row['qa_comment'] if pd.notna(row['qa_comment']) else "",
                key=f"qa_comment_{row['id']}"
            )
            
            if st.button(f"💾 Simpan Komentar", key=f"qa_save_{row['id']}"):
                try:
                    conn = sqlite3.connect('kaizen_db.sqlite')
                    cursor = conn.cursor()
                    today = datetime.date.today().strftime("%Y-%m-%d")
                    
                    cursor.execute('''
                        UPDATE kaizen_ideas 
                        SET qa_comment = ?,
                            qa_reviewed_date = ?
                        WHERE id = ?
                    ''', (qa_comment, today, row['id']))
                    
                    # Check if update was successful
                    rows_affected = cursor.rowcount
                    
                    conn.commit()
                    conn.close()
                    
                    if rows_affected > 0:
                        st.success(f"✅ Komentar QA untuk '{row['title']}' berhasil disimpan!")
                        import time
                        time.sleep(0.5)
                        st.rerun()
                    else:
                        st.error(f"❌ Gagal menyimpan komentar. ID tidak ditemukan: {row['id']}")
                        
                except sqlite3.Error as e:
                    st.error(f"❌ Database error: {str(e)}")
                    if 'conn' in locals():
                        conn.close()
                except Exception as e:
                    st.error(f"❌ Error saat menyimpan: {str(e)}")
                    if 'conn' in locals():
                        conn.close()
        else:
            st.info("👆 Pilih salah satu ide dari tabel di atas untuk melihat detail dan memberikan komentar.")
        
        st.markdown("---")
        # Batch Approval for this month
        if not qa_approved:
            st.subheader(f"Approve Batch {month_name}")
            
            if st.button(f"🎯 Approve Batch {month_name}", type="primary", key=f"qa_approve_{batch_month}"):
                update_monthly_approval(batch_month, 'QA', approved=True)
                st.success(f"✅ Batch bulan {month_name} berhasil di-approve oleh QA!")
                st.rerun()
        else:
            st.success(f"✅ Batch {month_name} sudah di-approve")

def show_presdir_review():
    st.title("📋 Review Ide Kaizen (Presdir)")
    
    # Get all approved batches by QA
    conn = sqlite3.connect('kaizen_db.sqlite')
    cursor = conn.cursor()
    cursor.execute("""
        SELECT month, qa_approved_date, presdir_approved, presdir_approved_date 
        FROM monthly_approvals 
        WHERE qa_approved = 1
        ORDER BY month DESC
    """)
    approved_batches = cursor.fetchall()
    conn.close()
    
    if not approved_batches:
        st.info("Belum ada batch yang di-approve oleh QA.")
        return
    
    # Separate approved and pending batches
    pending_batches = [b for b in approved_batches if not b[2]]  # presdir_approved = False
    completed_batches = [b for b in approved_batches if b[2]]  # presdir_approved = True
    
    # Create tabs for pending and approved
    tab1, tab2 = st.tabs(["⏳ Menunggu Approval Presdir", "✅ Sudah Di-Approve Presdir"])
    
    with tab1:
        if not pending_batches:
            st.info("Tidak ada batch yang menunggu approval Presdir.")
        else:
            st.subheader(f"📋 Batch Menunggu Approval ({len(pending_batches)})")
            for batch in pending_batches:
                _render_presdir_batch_content(batch, is_approved=False)
    
    with tab2:
        if not completed_batches:
            st.info("Belum ada batch yang di-approve Presdir.")
        else:
            st.subheader(f"✅ Batch Sudah Di-Approve ({len(completed_batches)})")
            for batch in completed_batches:
                _render_presdir_batch_content(batch, is_approved=True)

def _render_presdir_batch_content(batch, is_approved=False):
    """Helper function to render Presdir batch content"""
    batch_month = batch[0]
    qa_approved_date = batch[1]
    presdir_approved = batch[2]
    presdir_approved_date = batch[3]
    
    # Parse month for display
    year, month = batch_month.split('-')
    month_name = datetime.date(int(year), int(month), 1).strftime('%B %Y')
    
    status_icon = "✅" if presdir_approved else "⏳"
    status_text = f"Sudah di-approve Presdir pada {presdir_approved_date}" if presdir_approved else "Menunggu approval Presdir"
    
    with st.expander(f"{status_icon} {month_name} - {status_text}"):
        st.info(f"Batch ini di-approve QA pada: {qa_approved_date}")
        
        # Get ideas for this month
        df = get_kaizen_ideas()
        df['submission_date'] = pd.to_datetime(df['submission_date'], errors='coerce')
        df['month'] = df['submission_date'].dt.strftime('%Y-%m')
        monthly_df = df[df['month'] == batch_month].copy()
        
        # Reset index untuk mendapatkan urutan 0, 1, 2, ... tapi simpan semua kolom asli (Presdir)
        monthly_df = monthly_df.reset_index(drop=True)
        
        if monthly_df.empty:
            st.warning(f"Tidak ada ide kaizen pada bulan ini.")
            return
        
        st.markdown("---")
        
        # Display selectable list of ideas for this month
        st.subheader("Pilih Ide untuk Direview")
        
        # Prepare display dataframe
        display_df = monthly_df[['title', 'proposer1_name', 'submission_date', 'tc_total_score', 'tc_level']].copy()
        display_df['submission_date'] = display_df['submission_date'].dt.strftime('%Y-%m-%d')
        display_df.columns = ['Judul', 'Pengusul', 'Tanggal', 'Skor TC', 'Level']
        
        # Display selectable dataframe
        selected_ideas = st.dataframe(
            display_df,
            hide_index=True,
            on_select='rerun',
            selection_mode='single-row',
            use_container_width=True,
            key=f"presdir_select_{batch_month}"
        )
        
        # Display ideas for review
        if selected_ideas['selection']['rows']:
            selected_idx = selected_ideas['selection']['rows'][0]
            row = monthly_df.iloc[selected_idx]
            
            st.markdown("---")
            # Show selected idea detail
            st.subheader(f"📄 Detail Ide: {row['title']}")
            
            # Detail Ide Section (Expandable)
            with st.expander("📋 Informasi Detail", expanded=True):
                col1, col2 = st.columns([1, 2])  # Ratio 1:2 untuk area deskripsi lebih lebar
                
                with col1:
                    st.write("**Informasi Umum:**")
                    st.write(f"**Lokasi Kerja:** {row['work_location']}")
                    st.write(f"**Klasifikasi:** {row['classification']}")
                    st.write(f"**Status:** {row['status']}")
                    st.write(f"**Tanggal Pengajuan:** {row['submission_date'].strftime('%Y-%m-%d')}")
                    
                    st.write("\n**Pengusul:**")
                    st.write(f"**1. {row['proposer1_name']}**")
                    st.write(f"   - Jabatan: {row['proposer1_position']}")
                    st.write(f"   - No Reg: {row['proposer1_reg_no']}")
                    st.write(f"   - Dept/Seksi: {row['proposer1_dept']}")
                    
                    if row['proposer2_name']:
                        st.write(f"\n**2. {row['proposer2_name']}**")
                        st.write(f"   - Jabatan: {row['proposer2_position']}")
                        st.write(f"   - No Reg: {row['proposer2_reg_no']}")
                        st.write(f"   - Dept/Seksi: {row['proposer2_dept']}")
                    
                with col2:
                    st.write("**Deskripsi Ide:**")
                    st.write(f"**Latar Belakang/Tujuan:**")
                    st.info(row['background'])
                    
                    st.write(f"**Kondisi Saat Ini:**")
                    st.info(row['current_condition'])
                    
                    st.write(f"**Ide Kaizen:**")
                    st.info(row['kaizen_idea'])
                    
                    st.write(f"**Estimasi Biaya:**")
                    st.write(row['estimated_cost'] if row['estimated_cost'] else "-")
                    
                    st.write(f"**Estimasi Keuntungan:**")
                    st.info(row['estimated_benefit'])
            
            # Lampiran Gambar/Video (Expandable)
            with st.expander("🖼️ Lampiran Gambar/Video", expanded=False):
                image_paths_str = row.get('image_paths')
                if image_paths_str and image_paths_str.strip():
                    image_paths_list = image_paths_str.split(',')
                    
                    # Display images in columns (max 5 per row)
                    num_images = len(image_paths_list)
                    if num_images > 0:
                        cols_per_row = 5
                        
                        for i in range(0, num_images, cols_per_row):
                            cols = st.columns(cols_per_row)
                            for j, col in enumerate(cols):
                                img_idx = i + j
                                if img_idx < num_images:
                                    img_path = image_paths_list[img_idx].strip()
                                    if img_path and os.path.exists(img_path):
                                        with col:
                                            try:
                                                st.image(img_path, caption=f"#{img_idx + 1}", width=200)
                                            except Exception as e:
                                                st.error(f"Gagal memuat gambar {img_idx + 1}: {str(e)}")
                                    else:
                                        with col:
                                            st.warning(f"File tidak ditemukan: {os.path.basename(img_path)}")
                    else:
                        st.info("Tidak ada lampiran gambar/video.")
                else:
                    st.info("Tidak ada lampiran gambar/video.")
            
            # Penilaian & Review (Expandable)
            with st.expander("📊 Penilaian TC", expanded=True):
                # TC Review
                st.write("**Penilaian TC:**")
                penilaian_col1, penilaian_col2 = st.columns(2)
                with penilaian_col1:
                    st.write(f"**Keaslian Ide:** {row['tc_score_originality']}/25")
                    st.write(f"**Realisasi:** {row['tc_score_realization']}/25")
                with penilaian_col2:
                    st.write(f"**Penerapan:** {row['tc_score_implementation']}/25")
                    st.write(f"**Estimasi Keuntungan:** {row['tc_score_benefit']}/25")
                
                st.success(f"**Total Skor: {row['tc_total_score']}/100 - Level: {row['tc_level']}**")
                st.write(f"**Komentar TC:** {row['tc_comment']}")
                
                # QA Review
                st.markdown("---")
                st.write("**Review QA:**")
                st.write(f"{row['qa_comment'] if pd.notna(row['qa_comment']) and row['qa_comment'] else '_(Belum ada komentar dari QA)_'}")
            
            st.markdown("---")
            
            presdir_comment = st.text_area(
                "Komentar Presdir:", 
                value=row['presdir_comment'] if pd.notna(row['presdir_comment']) else "",
                key=f"presdir_comment_{row['id']}"
            )
            
            if st.button(f"💾 Simpan Komentar", key=f"presdir_save_{row['id']}"):
                try:
                    conn = sqlite3.connect('kaizen_db.sqlite')
                    cursor = conn.cursor()
                    today = datetime.date.today().strftime("%Y-%m-%d")
                    
                    cursor.execute('''
                        UPDATE kaizen_ideas 
                        SET presdir_comment = ?,
                            presdir_reviewed_date = ?
                        WHERE id = ?
                    ''', (presdir_comment, today, row['id']))
                    
                    # Check if update was successful
                    rows_affected = cursor.rowcount
                    
                    conn.commit()
                    conn.close()
                    
                    if rows_affected > 0:
                        st.success(f"✅ Komentar Presdir untuk '{row['title']}' berhasil disimpan!")
                        import time
                        time.sleep(0.5)
                        st.rerun()
                    else:
                        st.error(f"❌ Gagal menyimpan komentar. ID tidak ditemukan: {row['id']}")
                        
                except sqlite3.Error as e:
                    st.error(f"❌ Database error: {str(e)}")
                    if 'conn' in locals():
                        conn.close()
                except Exception as e:
                    st.error(f"❌ Error saat menyimpan: {str(e)}")
                    if 'conn' in locals():
                        conn.close()
        else:
            st.info("👆 Pilih salah satu ide dari tabel di atas untuk melihat detail dan memberikan komentar.")
        
        st.markdown("---")
        # Batch Approval for this month
        if not presdir_approved:
            st.subheader(f"Approve Batch {month_name}")
            
            if st.button(f"🎯 Approve Batch {month_name}", type="primary", key=f"presdir_approve_{batch_month}"):
                update_monthly_approval(batch_month, 'PRESDIR', approved=True)
                st.success(f"✅ Batch bulan {month_name} berhasil di-approve oleh Presdir!")
                st.rerun()
        else:
            st.success(f"✅ Batch {month_name} sudah di-approve")


def parse_excel_upload(uploaded_excel):
    """Parse uploaded Excel file and extract data."""
    try:
        # Load workbook with data_only=True to get calculated values instead of formulas
        workbook = openpyxl.load_workbook(uploaded_excel, data_only=True)
        form_sheet = workbook['01 FORM']
        lampiran_sheet = workbook['03 LAMPIRAN']
        
        # Helper function to safely extract date value
        def get_date_value(cell_value):
            if cell_value is None:
                return datetime.date.today().strftime("%Y-%m-%d")
            
            # If it's already a datetime object
            if isinstance(cell_value, datetime.datetime):
                return cell_value.strftime("%Y-%m-%d")
            
            # If it's a date object
            if isinstance(cell_value, datetime.date):
                return cell_value.strftime("%Y-%m-%d")
            
            # Convert to string and check if it's a formula or valid date
            str_value = str(cell_value).strip()
            
            # If it's a formula (starts with =), use today's date
            if str_value.startswith('='):
                return datetime.date.today().strftime("%Y-%m-%d")
            
            # Try to parse as date
            try:
                parsed_date = pd.to_datetime(str_value, errors='coerce')
                if pd.notna(parsed_date):
                    return parsed_date.strftime("%Y-%m-%d")
            except:
                pass
            
            # If all else fails, use today's date
            return datetime.date.today().strftime("%Y-%m-%d")
        
        data_dict = {
            'submission_date': get_date_value(form_sheet['B3'].value),
            'work_location': str(form_sheet['B5'].value) if form_sheet['B5'].value else '',
            'title': str(form_sheet['B7'].value) if form_sheet['B7'].value else '',
            'proposer1_name': str(form_sheet['B9'].value) if form_sheet['B9'].value else '',
            'proposer2_name': str(form_sheet['B10'].value) if form_sheet['B10'].value else '',
            'proposer1_position': str(form_sheet['B12'].value) if form_sheet['B12'].value else '',
            'proposer2_position': str(form_sheet['B13'].value) if form_sheet['B13'].value else '',
            'proposer1_reg_no': str(form_sheet['B15'].value) if form_sheet['B15'].value else '',
            'proposer2_reg_no': str(form_sheet['B16'].value) if form_sheet['B16'].value else '',
            'proposer1_dept': str(form_sheet['B18'].value) if form_sheet['B18'].value else '',
            'proposer2_dept': str(form_sheet['B19'].value) if form_sheet['B19'].value else '',
            'background': str(form_sheet['B21'].value) if form_sheet['B21'].value else '',
            'current_condition': str(form_sheet['B23'].value) if form_sheet['B23'].value else '',
            'kaizen_idea': str(form_sheet['B25'].value) if form_sheet['B25'].value else '',
            'estimated_cost': str(form_sheet['B27'].value) if form_sheet['B27'].value else '',
            'estimated_benefit': str(form_sheet['B29'].value) if form_sheet['B29'].value else '',
            'status': str(form_sheet['B31'].value) if form_sheet['B31'].value else 'Hanya Ide',
            'classification': str(form_sheet['B32'].value) if form_sheet['B32'].value else ''
        }
        
        # Extract images from lampiran sheet
        image_list = []
        for image in lampiran_sheet._images:
            image_data = io.BytesIO(image._data())
            image_data.seek(0)
            image_list.append(image_data)
        
        return data_dict, image_list, None
    except KeyError as e:
        return None, None, f"Error: Sheet yang diperlukan tidak ditemukan - {e}"
    except Exception as e:
        return None, None, f"Error parsing Excel: {str(e)}"

def show_form():
    st.title("📝 Form Pengajuan Ide Kaizen")
    # Create tabs for manual and excel upload
    tab1, tab2 = st.tabs(["✍️ Input Manual", "📤 Upload Excel"])
    
    with tab1:
        show_manual_form()
    
    with tab2:
        show_excel_upload_form()

def show_manual_form():
    # Initialize session state for auto-fill data
    if 'auto_fill_data' not in st.session_state:
        st.session_state.auto_fill_data = None
    if 'last_reg_no' not in st.session_state:
        st.session_state.last_reg_no = ""
    
    data_dict = {}
    
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        st.subheader("Input Manual - Form Pengajuan")
    
    # Create row with aligned elements
    row_col1, row_col2, row_col3 = st.columns([1, 2, 1])
    
    # Create a container for the No Reg input in column 1 (collapsed by default)
    with row_col1:
        with st.expander("🔍 Cek Data Pengusul", expanded=False):
            st.markdown("Masukkan **No Reg** untuk auto-fill data jika sudah pernah mengajukan ide sebelumnya")
            reg_no_input = st.text_input(
                "No Reg 1 *", 
                key="reg_no_checker",
                help="Data akan otomatis terisi berdasarkan pengajuan terakhir"
            )
            
            # Check if reg_no changed and fetch data
            if reg_no_input != st.session_state.last_reg_no:
                st.session_state.last_reg_no = reg_no_input
                if reg_no_input.strip():
                    user_data = get_user_data_by_regno(reg_no_input)
                    if user_data:
                        st.session_state.auto_fill_data = user_data
                        st.success(f"✅ Data ditemukan: **{user_data['name']}** - {user_data['position']}")
                        st.info(f"📍 Dept/Seksi: {user_data['dept']} | Lokasi: {user_data['work_location']}")
                    else:
                        st.session_state.auto_fill_data = None
                        st.info("ℹ️ No Reg belum pernah terdaftar, silakan isi manual")
                else:
                    st.session_state.auto_fill_data = None
    
    # Get auto-fill values or empty strings (after checking)
    auto_fill = st.session_state.auto_fill_data if st.session_state.auto_fill_data else {}
    reg_no_input = st.session_state.last_reg_no
    
    with row_col2:
        with st.form("kaizen_form"):
            today = datetime.date.today()
            data_dict['submission_date'] = st.date_input("Tanggal Pengajuan", today).strftime("%Y-%m-%d")
            data_dict['status'] = st.selectbox("Status Ide Kaizen", ["Hanya Ide","On Progress", "Sudah Dijalankan"])
            
            st.subheader("Detail Pengusul")
            st.info("💡 Tip: Masukkan No Reg di expander 🔍 Cek Data Pengusul di atas untuk auto-fill data")
            col1, col2 = st.columns(2)
            with col1:
                data_dict['proposer1_reg_no'] = st.text_input(
                    "No Reg 1 *",
                    value=reg_no_input,
                    help="Bisa diubah jika berbeda dengan yang dicek di atas"
                )
                data_dict['proposer1_name'] = st.text_input(
                    "Nama Pengusul 1 *", 
                    value=auto_fill.get('name', ''),
                    help="Auto-fill dari database, bisa diubah"
                )
                data_dict['proposer1_position'] = st.text_input(
                    "Jabatan 1 *", 
                    value=auto_fill.get('position', ''),
                    help="Auto-fill dari database, bisa diubah"
                )
                data_dict['proposer1_dept'] = st.text_input(
                    "Dept / Seksi 1 *", 
                    value=auto_fill.get('dept', ''),
                    help="Auto-fill dari database, bisa diubah"
                )
            with col2:
                data_dict['proposer2_reg_no'] = st.text_input("No Reg 2 (Opsional)")
                data_dict['proposer2_name'] = st.text_input("Nama Pengusul 2 (Opsional)")
                data_dict['proposer2_position'] = st.text_input("Jabatan 2 (Opsional)")
                data_dict['proposer2_dept'] = st.text_input("Dept / Seksi 2 (Opsional)")

            st.subheader("Detail Ide")
            data_dict['work_location'] = st.text_input(
                "Lokasi Kerja",
                value=auto_fill.get('work_location', ''),
                help="Auto-fill dari database, bisa diubah"
            )
            data_dict['title'] = st.text_input("Judul Kaizen")
            
            classification_options = ["Safety", "Quality", "Productivity", "Cost", "Delivery"]
            classification = st.multiselect("Klasifikasi", classification_options)
            data_dict['classification'] = ",".join(classification)
                        
            st.subheader("Deskripsi Kaizen")
            data_dict['background'] = st.text_area("Latar Belakang / Tujuan")
            data_dict['current_condition'] = st.text_area("1. Kondisi saat ini")
            data_dict['kaizen_idea'] = st.text_area("2. Ide kaizen yang akan dilaksanakan")
            data_dict['estimated_cost'] = st.text_input("3. Estimasi biaya perbaikan / pengadaan alat (jika ada)")
            data_dict['estimated_benefit'] = st.text_area("4. Estimasi keuntungan / manfaat yang akan diperoleh")
            
            st.subheader("Lampiran Gambar")
            uploaded_files = st.file_uploader("Unggah gambar (PNG, JPG, JPEG)", type=['png', 'jpg', 'jpeg'], accept_multiple_files=True)
            
            submitted = st.form_submit_button("Simpan Ide ke Database")

        if submitted:
            required_fields = [
                'work_location', 'title', 'classification', 'proposer1_name', 
                'proposer1_position', 'proposer1_reg_no', 'proposer1_dept', 
                'background', 'current_condition', 'kaizen_idea'
            ]
            
            is_valid = True
            for field in required_fields:
                if field == 'classification' and not data_dict.get(field):
                    st.warning("Mohon pilih setidaknya satu Klasifikasi.", icon="⚠️")
                    is_valid = False
                elif not data_dict.get(field):
                    st.warning(f"Mohon lengkapi field '{field.replace('_', ' ').title()}' sebelum menyimpan.", icon="⚠️")
                    is_valid = False

            if is_valid:
                excel_data, excel_filename, error_message = save_kaizen_idea(data_dict, uploaded_files)
                
                if error_message:
                    st.session_state.download_ready = False
                    st.warning(error_message, icon="⚠️")
                else:
                    st.session_state.download_ready = True
                    st.session_state.download_file_data = excel_data
                    st.session_state.download_file_name = excel_filename
                    st.success("🎉 Ide Kaizen berhasil disimpan ke database!")

        # Logic to show the download button after submission
        if 'download_ready' in st.session_state and st.session_state.download_ready:
            st.download_button(
                label="⬇️ Unduh Formulir (Excel)",
                data=st.session_state.download_file_data,
                file_name=st.session_state.download_file_name,
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                key="download_manual_form"
            )
            st.info("Setelah diunduh, print formulir dan lanjutkan proses tanda tangan ke Kadept masing-masing.")

def show_excel_upload_form():
    """Form untuk upload Excel file."""
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.subheader("Upload File Excel")
        st.info("📋 Upload file Excel dengan format yang sama dengan FORM IDE KAIZEN.xlsx")
        
        # Initialize session state for file conflict
        if 'excel_upload_conflict' not in st.session_state:
            st.session_state.excel_upload_conflict = False
        if 'excel_upload_data' not in st.session_state:
            st.session_state.excel_upload_data = None
        if 'excel_upload_images' not in st.session_state:
            st.session_state.excel_upload_images = None
        
        uploaded_excel = st.file_uploader(
            "Pilih file Excel (.xlsx atau .xlsm)", 
            type=['xlsx', 'xlsm'],
            key="excel_uploader",
            help="File harus menggunakan template FORM IDE KAIZEN.xlsx dengan sheet '01 FORM' dan '03 LAMPIRAN'"
        )
        
        if uploaded_excel is not None:
            with st.spinner("Memproses file Excel..."):
                data_dict, image_list, error = parse_excel_upload(uploaded_excel)
            
            if error:
                st.error(error)
                return
            
            if data_dict:
                # Display preview of extracted data
                with st.expander("👁️ Preview Data yang Terdeteksi", expanded=True):
                    col_a, col_b = st.columns(2)
                    
                    with col_a:
                        st.write("**Informasi Umum:**")
                        st.write(f"- Tanggal: {data_dict['submission_date']}")
                        st.write(f"- Status: {data_dict['status']}")
                        st.write(f"- Lokasi: {data_dict['work_location']}")
                        st.write(f"- Judul: {data_dict['title']}")
                        st.write(f"- Klasifikasi: {data_dict['classification']}")
                        
                        st.write("\n**Pengusul 1:**")
                        st.write(f"- Nama: {data_dict['proposer1_name']}")
                        st.write(f"- Jabatan: {data_dict['proposer1_position']}")
                        st.write(f"- No Reg: {data_dict['proposer1_reg_no']}")
                        st.write(f"- Dept/Seksi: {data_dict['proposer1_dept']}")
                        
                        if data_dict['proposer2_name']:
                            st.write("\n**Pengusul 2:**")
                            st.write(f"- Nama: {data_dict['proposer2_name']}")
                            st.write(f"- Jabatan: {data_dict['proposer2_position']}")
                            st.write(f"- No Reg: {data_dict['proposer2_reg_no']}")
                            st.write(f"- Dept/Seksi: {data_dict['proposer2_dept']}")
                    
                    with col_b:
                        st.write("**Deskripsi:**")
                        st.write(f"**Latar Belakang:** {data_dict['background'][:100]}..." if len(data_dict['background']) > 100 else data_dict['background'])
                        st.write(f"**Kondisi Saat Ini:** {data_dict['current_condition'][:100]}..." if len(data_dict['current_condition']) > 100 else data_dict['current_condition'])
                        st.write(f"**Ide Kaizen:** {data_dict['kaizen_idea'][:100]}..." if len(data_dict['kaizen_idea']) > 100 else data_dict['kaizen_idea'])
                        st.write(f"**Estimasi Biaya:** {data_dict['estimated_cost']}")
                        st.write(f"**Estimasi Keuntungan:** {data_dict['estimated_benefit'][:100]}..." if len(data_dict['estimated_benefit']) > 100 else data_dict['estimated_benefit'])
                    
                    if image_list:
                        st.write(f"\n**📷 Jumlah Gambar Terdeteksi:** {len(image_list)}")
                
                # Validation (classification is optional)
                required_fields = [
                    'work_location', 'title', 'proposer1_name', 
                    'proposer1_position', 'proposer1_reg_no', 'proposer1_dept', 
                    'background', 'current_condition', 'kaizen_idea'
                ]
                
                missing_fields = []
                for field in required_fields:
                    if not data_dict.get(field):
                        field_names = {
                            'work_location': 'Lokasi Kerja',
                            'title': 'Judul Kaizen',
                            'proposer1_name': 'Nama Pengusul 1',
                            'proposer1_position': 'Jabatan Pengusul 1',
                            'proposer1_reg_no': 'No Reg Pengusul 1',
                            'proposer1_dept': 'Dept/Seksi Pengusul 1',
                            'background': 'Latar Belakang',
                            'current_condition': 'Kondisi Saat Ini',
                            'kaizen_idea': 'Ide Kaizen'
                        }
                        missing_fields.append(field_names[field])
                
                if missing_fields:
                    st.warning(f"⚠️ Field berikut masih kosong: {', '.join(missing_fields)}")
                    st.info("Pastikan semua field wajib sudah terisi di file Excel.")
                else:
                    st.success("✅ Semua field wajib sudah terisi!")
                
                # Confirm and save button
                st.markdown("---")
                col_btn1, col_btn2, col_btn3 = st.columns([1, 1, 1])
                
                with col_btn2:
                    if st.button("💾 Simpan ke Database", type="primary", use_container_width=True, disabled=bool(missing_fields)):
                        with st.spinner("Menyimpan data..."):
                            # Convert image_list to format expected by save_kaizen_idea
                            # Create temporary uploaded file objects
                            temp_files = []
                            for idx, img_data in enumerate(image_list):
                                # Create a temporary file-like object
                                class TempFile:
                                    def __init__(self, data, name):
                                        self.data = data
                                        self.name = name
                                    
                                    def getbuffer(self):
                                        return self.data.getvalue()
                                    
                                    def getvalue(self):
                                        return self.data.getvalue()
                                
                                temp_file = TempFile(img_data, f"image_{idx}.png")
                                temp_files.append(temp_file)
                            
                            # Try to save without replace first
                            excel_data, filename, error = save_kaizen_idea_with_replace(data_dict, temp_files, allow_replace=False)
                            
                            if error == "FILE_EXISTS":
                                # Store data for potential replace
                                st.session_state.excel_upload_conflict = True
                                st.session_state.excel_upload_data = data_dict
                                st.session_state.excel_upload_images = temp_files
                                st.rerun()
                            elif error:
                                st.error(error)
                            else:
                                st.success("✅ Data berhasil disimpan!")
                                st.session_state.download_ready = True
                                st.session_state.download_file_data = excel_data
                                st.session_state.download_file_name = filename
                                # Clear conflict state
                                st.session_state.excel_upload_conflict = False
                                st.session_state.excel_upload_data = None
                                st.session_state.excel_upload_images = None
                                st.rerun()
                
                # Show replace confirmation if file exists
                if st.session_state.excel_upload_conflict:
                    st.markdown("---")
                    st.warning("⚠️ **File dengan nama ini sudah ada!**")
                    st.info("Data dengan kombinasi nama pengusul, no reg, dan judul yang sama sudah terdaftar dalam sistem.")
                    
                    col_replace1, col_replace2, col_replace3 = st.columns([1, 1, 1])
                    
                    with col_replace1:
                        if st.button("🔄 Replace Data Lama", type="primary", use_container_width=True):
                            with st.spinner("Mengganti data lama..."):
                                excel_data, filename, error = save_kaizen_idea_with_replace(
                                    st.session_state.excel_upload_data, 
                                    st.session_state.excel_upload_images, 
                                    allow_replace=True
                                )
                                
                                if error:
                                    st.error(error)
                                else:
                                    st.success("✅ Data berhasil diganti!")
                                    st.session_state.download_ready = True
                                    st.session_state.download_file_data = excel_data
                                    st.session_state.download_file_name = filename
                                    # Clear conflict state
                                    st.session_state.excel_upload_conflict = False
                                    st.session_state.excel_upload_data = None
                                    st.session_state.excel_upload_images = None
                                    st.rerun()
                    
                    with col_replace3:
                        if st.button("❌ Batal", use_container_width=True):
                            # Clear conflict state
                            st.session_state.excel_upload_conflict = False
                            st.session_state.excel_upload_data = None
                            st.session_state.excel_upload_images = None
                            st.rerun()
        
        # Logic to show the download button after submission
        if 'download_ready' in st.session_state and st.session_state.download_ready:
            st.download_button(
                label="⬇️ Unduh Formulir (Excel)",
                data=st.session_state.download_file_data,
                file_name=st.session_state.download_file_name,
                mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                key="download_excel_upload_form"
            )
            st.info("Setelah diunduh, print formulir dan lanjutkan proses tanda tangan ke Kadept masing-masing.")
            
            # Reset button
            if st.button("🔄 Upload File Baru"):
                st.session_state.download_ready = False
                st.session_state.download_file_data = None
                st.session_state.download_file_name = None
                st.rerun()

def show_list_all_data():
    st.title("📊 Daftar Ide Kaizen")
    df = get_kaizen_ideas()
    
    if not df.empty:
        filtered_df = df.copy()
        
        st.subheader("Filter Data")
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            all_depts = ["All"] + list(df['proposer1_dept'].unique()) + list(df['proposer2_dept'].unique())
            all_depts = sorted(list(set([d for d in all_depts if d])))
            dept_filter = st.selectbox("Filter Dept / Seksi", all_depts)
        with col2:
            start_date = st.date_input("Dari Tanggal", datetime.date(2023, 1, 1), key="all_data_start_date")
            end_date = st.date_input("Sampai Tanggal", datetime.date.today(), key="all_data_end_date")
        with col3:
            classification_filter = st.selectbox("Filter Klasifikasi", ["All", "Safety", "Quality", "Productivity", "Cost", "Delivery"])
        with col4:
            keyword_search = st.text_input("Cari Kata Kunci", key="all_data_keyword_search")
        
        if dept_filter != "All":
            filtered_df = filtered_df[(filtered_df['proposer1_dept'] == dept_filter) | (filtered_df['proposer2_dept'] == dept_filter)]
        
        # Convert submission_date with error handling
        filtered_df['submission_date'] = pd.to_datetime(filtered_df['submission_date'], errors='coerce').dt.date
        # Filter out invalid dates
        filtered_df = filtered_df[filtered_df['submission_date'].notna()]
        filtered_df = filtered_df[(filtered_df['submission_date'] >= start_date) & (filtered_df['submission_date'] <= end_date)]
        
        if classification_filter != "All":
            filtered_df = filtered_df[filtered_df['classification'].str.contains(classification_filter, case=False, na=False)]
        
        if keyword_search:
            filtered_df = filtered_df[filtered_df.apply(lambda row: any(row.astype(str).str.contains(keyword_search, case=False, na=False)), axis=1)]
        
        st.write("Pilih satu atau lebih baris untuk diunduh atau dihapus.")
        
        # Penting: 'id' tidak di-drop di sini, agar bisa diambil oleh selected_df
        # Kita drop 'id' hanya saat menampilkannya di st.dataframe
        st.session_state.df_selected_row = st.dataframe(
            filtered_df.drop('id', axis=1), # Drop 'id' hanya untuk tampilan
            hide_index=True,
            on_select='rerun',
            selection_mode='multi-row'
        )
        
        if st.session_state.df_selected_row['selection']['rows']:
            st.markdown("---")
            selected_indices = st.session_state.df_selected_row['selection']['rows']
            
            # selected_df akan berisi 'id' karena diambil dari filtered_df (bukan hasil st.dataframe)
            selected_df = filtered_df.iloc[selected_indices] 
            
            # --- Fitur Unduh (Sudah Ada) ---
            st.subheader("Unduh Form")
            zip_data = generate_zip_from_selection(selected_df)
            st.download_button(
                label="⬇️ Unduh Semua Form (ZIP)",
                data=zip_data,
                file_name="Forms_Ide_Kaizen_Terpilih.zip",
                mime="application/zip"
            )

            st.markdown("---")
            
            # --- Fitur Hapus (Baru) ---
            st.subheader("Hapus Data")
            st.warning("PERINGATAN: Tindakan ini akan menghapus data dari database dan file terkait (Excel & Gambar) secara permanen.", icon="⚠️")
            
            if st.button("Hapus Ide Terpilih", type="primary"):
                deleted_count, errors = delete_kaizen_ideas(selected_df)
                
                if deleted_count > 0:
                    st.success(f"Berhasil menghapus {deleted_count} ide kaizen.")
                
                if errors:
                    st.error("Terjadi beberapa kesalahan saat menghapus file:")
                    for error in errors:
                        st.error(error)
                
                # Bersihkan pilihan dan jalankan ulang untuk refresh
                st.session_state.df_selected_row['selection'] = {'rows': []}
                st.rerun()

def show_list_simple():
    st.title("📋 List Ide Kaizen Masuk")
    
    df = get_kaizen_ideas()
    
    if not df.empty:
        # Add summary metrics
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Total Ide", len(df))
        
        with col2:
            scored = len(df[df['tc_total_score'].notna()])
            st.metric("Sudah Dinilai", scored)
        
        with col3:
            try:
                this_month = datetime.date.today().strftime('%Y-%m')
                # Convert with error handling for invalid date formats
                df['submission_date_parsed'] = pd.to_datetime(df['submission_date'], errors='coerce')
                df['month'] = df['submission_date_parsed'].dt.strftime('%Y-%m')
                this_month_count = len(df[df['month'] == this_month])
                st.metric("Bulan Ini", this_month_count)
            except Exception as e:
                st.metric("Bulan Ini", "Error")
                st.caption(f"⚠️ Error parsing dates: {str(e)[:50]}")
        
        with col4:
            avg_score = df['tc_total_score'].mean()
            st.metric("Rata-rata Skor", f"{avg_score:.1f}" if not pd.isna(avg_score) else "N/A")
        
        st.markdown("---")
        
        # Search and filter
        col1, col2 = st.columns(2)
        with col1:
            keyword_search = st.text_input("🔍 Cari judul atau pengusul...", key="simple_search")
        with col2:
            col_a, col_b = st.columns(2)
            with col_a:
                start_date = st.date_input("Dari Tanggal", datetime.date(2023, 1, 1), key="simple_list_start_date")
            with col_b:
                end_date = st.date_input("Sampai Tanggal", datetime.date.today(), key="simple_list_end_date")

        filtered_df = df.copy()
        
        # Convert submission_date with error handling
        try:
            filtered_df['submission_date'] = pd.to_datetime(filtered_df['submission_date'], errors='coerce').dt.date
            # Filter out invalid dates
            filtered_df = filtered_df[filtered_df['submission_date'].notna()]
            filtered_df = filtered_df[(filtered_df['submission_date'] >= start_date) & (filtered_df['submission_date'] <= end_date)]
        except Exception as e:
            st.error(f"⚠️ Error saat memfilter tanggal: {str(e)}")
            st.info("Menampilkan semua data tanpa filter tanggal")

        if keyword_search:
            search_cols = ['title', 'proposer1_name', 'proposer2_name']
            filtered_df = filtered_df[filtered_df[search_cols].apply(
                lambda row: row.astype(str).str.contains(keyword_search, case=False, na=False).any(), axis=1
            )]

        display_df = filtered_df[['submission_date', 'title', 'proposer1_name', 'proposer2_name', 'tc_total_score', 'tc_level']]
        display_df.columns = ['Tanggal', 'Judul', 'Pengusul 1', 'Pengusul 2', 'Skor', 'Level']
        
        st.dataframe(
            display_df, 
            hide_index=True,
            use_container_width=True,
            column_config={
                "Skor": st.column_config.ProgressColumn(
                    "Skor",
                    help="Skor penilaian TC",
                    format="%d",
                    min_value=0,
                    max_value=100,
                ),
            }
        )
        
        st.info(f"📊 Menampilkan {len(filtered_df)} dari {len(df)} ide kaizen")
    else:
        st.info("Belum ada ide kaizen yang masuk.")

def show_user_guide():
    st.title("Panduan Pengisian Formulir Ide Kaizen")
    st.markdown("""
    ---
    ### Alur Pengisian
    1.  **Isi Formulir Ide Kaizen** 📝
        -   Lengkapi semua kolom yang ada di formulir dengan informasi yang akurat dan lengkap.
        -   Pastikan kolom **Nama Pengusul 1**, **Jabatan 1**, dan **No Reg 1** terisi.
        -   Lampirkan gambar (jika ada) yang relevan dengan ide kaizen Anda.
    
    2.  **Simpan dan Unduh Formulir Excel** 💾
        -   Setelah selesai mengisi, klik tombol **"Simpan Ide ke Database"** untuk menyimpan data secara digital.
        -   Selanjutnya, klik tombol **"Unduh Formulir (Excel)"** yang muncul di bawahnya.

    3.  **Proses Tanda Tangan** ✍️
        -   **Print** file Excel yang sudah diunduh.
        -   Lanjutkan proses permohonan **tanda tangan ke Kadept/Kasie** masing-masing untuk mendapatkan persetujuan resmi.

    ---
    ### Detail Pengisian
    - **Tanggal Pengajuan:** Tanggal otomatis hari ini, bisa disesuaikan jika diperlukan.
    - **Status Ide Kaizen:** Pilih status ide (Ide, On Progress, atau Sudah Dijalankan).
    - **Lokasi Kerja:** Masukkan lokasi atau area kerja di mana ide kaizen akan diterapkan.
    - **Judul Kaizen:** Berikan judul singkat dan jelas untuk ide Anda.
    - **Klasifikasi:** Pilih klasifikasi yang paling sesuai dengan ide Anda (misalnya, Safety, Quality, Productivity, Cost, Delivery). Anda bisa memilih lebih dari satu.

    - **Latar Belakang / Tujuan:** Jelaskan mengapa ide kaizen ini penting dan apa yang ingin dicapai.
    - **Kondisi saat ini:** Deskripsikan kondisi atau masalah yang ada sebelum ide ini diterapkan.
    - **Ide kaizen yang akan dilaksanakan:** Jelaskan secara rinci langkah-langkah atau perubahan yang akan Anda lakukan.
    - **Estimasi biaya:** Masukkan perkiraan biaya jika ide Anda memerlukan alat atau material baru.
    - **Estimasi keuntungan:** Jelaskan manfaat yang akan diperoleh, baik secara kualitatif maupun kuantitatif (misalnya: pengurangan waktu, peningkatan kualitas, penghematan biaya).

    ---
    ### Proses Approval & Penilaian
    
    Setelah ide diajukan, akan melalui proses review dan approval bertingkat:
    
    #### 1. Review & Penilaian oleh TC (Technical Committee)
    
    TC akan menilai ide berdasarkan **STANDAR EVALUASI** dengan 4 kriteria:
    
    **1️⃣ Keaslian Ide (max 35 poin):**
    - a. Asli, belum pernah diterapkan di Parin: **35 poin**
    - b. Modifikasi ide yang sudah ada: **20 poin**
    - c. Meniru ide yang sudah ada tetapi reaktif: **5 poin**
    - d. Ide asli tetapi tidak rasional dilakukan: **0 poin** (tidak perlu dilanjutkan ke evaluasi berikutnya)
    
    **2️⃣ Keuntungan Dapat Direalisasikan (max 15 poin):**
    - a. Dapat segera direalisasikan: **15 poin**
    - b. Sebagian dapat dijalankan: **10 poin**
    - c. Kemungkinan dapat dilaksanakan: **5 poin**
    
    **3️⃣ Dapat Diterapkan (max 15 poin):**
    - a. Dapat diterapkan di Dept lain / Seluruh area Perusahaan: **15 poin**
    - b. Hanya dapat diterapkan di beberapa Dept: **10 poin**
    - c. Hanya dapat diterapkan di lokasi kerja sendiri: **5 poin**
    
    **4️⃣ Estimasi Keuntungan per Bulan (max 35 poin):**
    - a. ≥ Rp 5.000.000: **35 poin**
    - b. < Rp 5.000.000: **15 poin**
    - c. Tidak dapat dimasukkan: **0 poin**
    
    **Total skor maksimal: 100 poin**
    
    **Klasifikasi Level berdasarkan Total Skor:**
    - **Level 1**: Skor ≥ 80 (Excellent) 🏆
    - **Level 2**: Skor 50-79 (Good) ⭐
    - **Motivasi**: Skor < 50 (Need Improvement) 💡
    
    TC memberikan komentar dan approve batch bulanan.
    
    #### 2. Review oleh QA (Kadiv Quality Assurance)
    - QA mereview ide yang sudah dinilai TC
    - Memberikan komentar tambahan
    - Approve batch bulanan
    
    #### 3. Review oleh Presdir (Presiden Direktur)
    - Presdir mereview semua ide dan komentar
    - Memberikan komentar final
    - Approve batch bulanan (approval akhir)
    
    **Catatan:** Approval dilakukan per batch bulanan, bukan per ide individual.
    
    ---
    """)
    

# --- Main Application Logic ---
def main():
    # Initialize database with error handling
    if not init_db():
        st.error("❌ **Gagal menginisialisasi database!**")
        st.warning("Aplikasi tidak dapat berjalan tanpa database. Silakan hubungi administrator.")
        st.stop()
    
    if "logged_in" not in st.session_state:
        st.session_state.logged_in = False
    
    if "user_role" not in st.session_state:
        st.session_state.user_role = None
    
    if "df_selected_row" not in st.session_state:
        st.session_state.df_selected_row = {'selection': {'rows': []}}
        
    # Initialize the download state
    if "download_ready" not in st.session_state:
        st.session_state.download_ready = False
    if "download_file_data" not in st.session_state:
        st.session_state.download_file_data = None
    if "download_file_name" not in st.session_state:
        st.session_state.download_file_name = None

    # Configure tabs based on login status
    if st.session_state.logged_in:
        # Logged in users only see Dashboard and role-specific tabs
        tab_config = {
            "Dashboard": {"icon": "📊"}
        }
        
        user_role = st.session_state.get('user_role', None)
        
        if user_role == 'TC':
            tab_config["Review & Penilaian (TC)"] = {"icon": "⚖️"}
            tab_config["Daftar Ide Kaizen"] = {"icon": "📁"}
        elif user_role == 'QA':
            tab_config["Review QA"] = {"icon": "✅"}
            tab_config["Daftar Ide Kaizen"] = {"icon": "📁"}
        elif user_role == 'PRESDIR':
            tab_config["Review Presdir"] = {"icon": "👔"}
            tab_config["Daftar Ide Kaizen"] = {"icon": "📁"}
    else:
        # Not logged in - show public tabs only
        tab_config = {
            "Form Pengajuan": {"icon": "📝"},
            "List Ide Kaizen Masuk": {"icon": "📋"},
            "Panduan Pengguna": {"icon": "📖"}
        }
    
    tabs = st.tabs([f"{tab_config[t]['icon']} {t}" for t in tab_config.keys()])
    
    with st.sidebar:
        try:
            st.image("logo.png")
        except FileNotFoundError:
            st.warning("File 'logo.png' tidak ditemukan.")

        st.markdown("---")
        
        if not st.session_state.logged_in:
            st.markdown("### � Login")
            
            username = st.text_input("👤 Username", key="login_username")
            password = st.text_input("🔑 Password", type="password", key="login_password")
            
            if st.button("🚀 Login", use_container_width=True, type="primary"):
                conn = sqlite3.connect('kaizen_db.sqlite')
                cursor = conn.cursor()
                cursor.execute("SELECT * FROM users WHERE username = ? AND password = ?", (username, password))
                user = cursor.fetchone()
                conn.close()
                
                if user:
                    st.session_state.logged_in = True
                    st.session_state.username = username
                    # Get user role
                    conn = sqlite3.connect('kaizen_db.sqlite')
                    cursor = conn.cursor()
                    cursor.execute("SELECT role FROM users WHERE username = ?", (username,))
                    role_result = cursor.fetchone()
                    st.session_state.user_role = role_result[0] if role_result else None
                    conn.close()
                    st.success("✅ Login berhasil!")
                    st.rerun()
                else:
                    st.error("❌ Username atau password salah.")
        else:
            st.markdown("### 👋 Selamat datang!")
            st.success(f"**{st.session_state.username}**")
            if st.session_state.get('user_role'):
                role_icons = {
                    'TC': '⚖️',
                    'QA': '✅',
                    'PRESDIR': '👔'
                }
                icon = role_icons.get(st.session_state.user_role, '👤')
                st.info(f"{icon} Role: **{st.session_state.user_role}**")
            
            st.markdown("---")
            
            if st.button("🚪 Logout", use_container_width=True, type="secondary"):
                st.session_state.logged_in = False 
                if 'username' in st.session_state:
                    del st.session_state.username
                if 'user_role' in st.session_state:
                    del st.session_state.user_role
                st.rerun()
        
        st.markdown("---")


    tab_order = list(tab_config.keys())
    
    # Show Dashboard only when logged in
    if st.session_state.logged_in and "Dashboard" in tab_order:
        with tabs[tab_order.index("Dashboard")]:
            show_dashboard()
    
    # Show public tabs only when NOT logged in
    if not st.session_state.logged_in:
        with tabs[tab_order.index("Form Pengajuan")]:
            show_form()
        
        with tabs[tab_order.index("List Ide Kaizen Masuk")]:
            show_list_simple()
            
        with tabs[tab_order.index("Panduan Pengguna")]:
            show_user_guide()
    
    # Show role-specific tabs when logged in
    if st.session_state.logged_in:
        user_role = st.session_state.get('user_role', None)
        
        if user_role == 'TC':
            with tabs[tab_order.index("Review & Penilaian (TC)")]:
                show_tc_review()
            with tabs[tab_order.index("Daftar Ide Kaizen")]:
                show_list_all_data()
        elif user_role == 'QA':
            with tabs[tab_order.index("Review QA")]:
                show_qa_review()
            with tabs[tab_order.index("Daftar Ide Kaizen")]:
                show_list_all_data()
        elif user_role == 'PRESDIR':
            with tabs[tab_order.index("Review Presdir")]:
                show_presdir_review()
            with tabs[tab_order.index("Daftar Ide Kaizen")]:
                show_list_all_data()

    st.markdown("""
        <style>
            .footer {
                position: fixed;
                left: 0;
                bottom: 0;
                width: 100%;
                background-color: #f0f2f6;
                color: #333;
                text-align: center;
                padding: 5px;
                font-size: 14px;
                border-top: 1px solid #ddd;
            }
            .footer p {
                margin-bottom: 2px;
                line-height: 1.2;
            }
            .footer a {
                color: #4b89ff;
                text-decoration: none;
                font-weight: bold;
            }
            .footer a:hover {
                text-decoration: underline;
            }
        </style>
        <div class="footer">
            <p>Developed by <b>Galih Primananda</b></p>
            <p>
                <a href="https://instagram.com/glh_prima/" target="_blank">Instagram</a> |
                <a href="https://linkedin.com/in/galihprime/" target="_blank">LinkedIn</a> |
                <a href="https://github.com/PrimeFox59" target="_blank">GitHub</a> |
                <a href="https://drive.google.com/drive/folders/11ov7TpvOZ3m7k5GLRAbE2WZFbGVK2t7i?usp=sharing" target="_blank">Portfolio</a> |
                <a href="https://fastwork.id/user/glh_prima" target="_blank">Fastwork for Services & Collaboration</a>
            </p>
        </div>
    """, unsafe_allow_html=True)

if __name__ == "__main__":
    main()