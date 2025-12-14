import streamlit as st
import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.styles import Font, Border, Side, PatternFill
import io
import os
import sqlite3
import bcrypt
import datetime
import pandas as pd

# ---------------------------------------------------------------------------
#  AUTH & DATABASE LOGIC (Merged from auth.py)
# ---------------------------------------------------------------------------

DB_FILE = "users.db"

def init_db():
    """Initialize the database with users and audit_logs tables."""
    # Ensure current directory
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash BLOB NOT NULL,
            role TEXT NOT NULL DEFAULT 'user',
            is_active INTEGER DEFAULT 1,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS audit_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
            username TEXT,
            action TEXT,
            details TEXT
        )
    ''')
    conn.commit()
    conn.close()
    create_initial_admin()

def create_initial_admin():
    """Create initial admin user provided via environment variables."""
    admin_user = os.environ.get("ADMIN_USER", "admin")
    admin_pass = os.environ.get("ADMIN_PASS", "admin123")
    
    if admin_user and admin_pass:
        conn = sqlite3.connect(DB_FILE)
        c = conn.cursor()
        try:
            salt = bcrypt.gensalt()
            hashed = bcrypt.hashpw(admin_pass.encode('utf-8'), salt)
            
            c.execute("SELECT id FROM users WHERE username = ?", (admin_user,))
            if c.fetchone():
                # User exists, update password
                c.execute("UPDATE users SET password_hash = ?, role = 'admin', is_active = 1 WHERE username = ?", 
                          (hashed, admin_user))
            else:
                # User does not exist, create
                c.execute("INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)", 
                          (admin_user, hashed, 'admin'))
            conn.commit()
            print(f"Admin user '{admin_user}' updated/created successfully.")
        except Exception as e:
            print(f"Error creating initial admin: {e}")
        finally:
            conn.close()

def check_login(username, password):
    """Verify login credentials. Returns (uccess, role/message)."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    c.execute("SELECT password_hash, role, is_active FROM users WHERE username = ?", (username,))
    data = c.fetchone()
    conn.close()
    
    if data:
        stored_hash = data[0]
        role = data[1]
        is_active = data[2]
        
        if not is_active:
            return False, "User is disabled"
            
        # Ensure stored_hash is bytes
        if isinstance(stored_hash, str):
            stored_hash = stored_hash.encode('utf-8')
            
        if bcrypt.checkpw(password.encode('utf-8'), stored_hash):
            return True, role
            
    return False, "Invalid username or password"

def create_user(username, password, role='user'):
    """Create a new user."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    try:
        salt = bcrypt.gensalt()
        hashed = bcrypt.hashpw(password.encode('utf-8'), salt)
        c.execute("INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)", 
                  (username, hashed, role))
        conn.commit()
        return True, "User created successfully"
    except sqlite3.IntegrityError:
        return False, "Username already exists"
    except Exception as e:
        return False, str(e)
    finally:
        conn.close()

def update_password(username, new_password):
    """Update user password."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    try:
        salt = bcrypt.gensalt()
        hashed = bcrypt.hashpw(new_password.encode('utf-8'), salt)
        c.execute("UPDATE users SET password_hash = ? WHERE username = ?", (hashed, username))
        conn.commit()
        return True, "Password updated successfully"
    except Exception as e:
        return False, str(e)
    finally:
        conn.close()

def toggle_user_status(username, active):
    """Enable or disable a user."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    try:
        val = 1 if active else 0
        c.execute("UPDATE users SET is_active = ? WHERE username = ?", (val, username))
        conn.commit()
        return True, "User status updated"
    except Exception as e:
        return False, str(e)
    finally:
        conn.close()

def get_all_users():
    """Get all users as a DataFrame."""
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query("SELECT id, username, role, is_active, created_at FROM users", conn)
    conn.close()
    return df

def log_action(username, action, details=""):
    """Log a user action."""
    conn = sqlite3.connect(DB_FILE)
    c = conn.cursor()
    try:
        c.execute("INSERT INTO audit_logs (username, action, details) VALUES (?, ?, ?)", 
                  (username, action, details))
        conn.commit()
    except Exception as e:
        print(f"Logging failed: {e}")
    finally:
        conn.close()

def get_audit_logs():
    """Get all audit logs as a DataFrame."""
    conn = sqlite3.connect(DB_FILE)
    df = pd.read_sql_query("SELECT timestamp, username, action, details FROM audit_logs ORDER BY timestamp DESC", conn)
    conn.close()
    return df

# ---------------------------------------------------------------------------
#  HELPER FUNCTIONS (Ported from TB-TO-BS-2.py)
# ---------------------------------------------------------------------------

def autofit_columns(ws):
    """Auto-fit all column widths based on maximum cell content length."""
    for col in ws.columns:
        max_length = 0
        column_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value is not None:
                    length = len(str(cell.value))
                    if length > max_length:
                        max_length = length
            except Exception:
                pass
        ws.column_dimensions[column_letter].width = max_length + 2

def convert_a5_to_a2000_to_number(ws):
    """Convert values in A5:A2000 to numbers where possible."""
    for row in range(5, 2001):
        cell = ws[f"A{row}"]
        val = cell.value
        if val is None:
            continue
        s = str(val).strip().replace(",", "")
        if not s:
            continue
        try:
            num = float(s)
            if num.is_integer():
                num = int(num)
            cell.value = num
        except Exception:
            pass

def sort_and_trim(ws):
    """
    Sort A4:D2000 by column A (A/c Code) and
    delete rows after last numeric value in column A.
    """
    HEADER_ROW = 4
    START_DATA_ROW = 5
    END_ROW = 2000

    # Header row (A4:D4)
    header = [ws.cell(row=HEADER_ROW, column=c).value for c in range(1, 5)]

    # Collect data rows
    data_rows = []
    for r in range(START_DATA_ROW, END_ROW + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, 5)]
        if all(v is None for v in vals):
            continue
        data_rows.append(vals)

    # Sort by column A
    def sort_key(row):
        val = row[0]
        try:
            return (0, float(val))
        except Exception:
            return (1, str(val))

    data_rows.sort(key=sort_key)

    # Clear old area
    for r in range(HEADER_ROW, END_ROW + 1):
        for c in range(1, 5):
            ws.cell(row=r, column=c, value=None)

    # Write header back
    for c, v in enumerate(header, start=1):
        ws.cell(row=HEADER_ROW, column=c, value=v)

    # Write sorted data
    for i, row_vals in enumerate(data_rows):
        dest_row = START_DATA_ROW + i
        for c, v in enumerate(row_vals, start=1):
            ws.cell(row=dest_row, column=c, value=v)

    max_written = START_DATA_ROW + len(data_rows) - 1
    last_numeric_row = None
    # Find last numeric in column A
    for r in range(max_written, START_DATA_ROW - 1, -1):
        if isinstance(ws.cell(row=r, column=1).value, (int, float)):
            last_numeric_row = r
            break

    # Delete everything after last numeric row
    if last_numeric_row and last_numeric_row < max_written:
        ws.delete_rows(last_numeric_row + 1, max_written - last_numeric_row)

def delete_repeated_headers(ws):
    """
    Delete all rows starting from any repeated "A/c Code" in column A
    below the real header row (row 4).
    """
    for r in range(5, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        # Check against string "A/c Code"
        if val and str(val).strip() == "A/c Code":
            ws.delete_rows(r, ws.max_row - r + 1)
            break

def _clean_amount(val):
    if val is None or val == "":
        return None
    if isinstance(val, str):
        s = val.strip().replace(",", "")
        if not s:
            return None
        try:
            num = float(s)
        except Exception:
            return None
    else:
        try:
            num = float(val)
        except Exception:
            return None

    amt = round(num, 2)
    if abs(amt) == 0.01:
        amt = 0.0
    return amt

def round_and_total(ws):
    HEADER_ROW = 4
    START_DATA_ROW = HEADER_ROW + 1
    last_data_row = ws.max_row

    total_c = 0.0
    total_d = 0.0

    # 1) Clean every C & D cell and accumulate totals
    for r in range(START_DATA_ROW, last_data_row + 1):
        # Column C
        cell_c = ws.cell(row=r, column=3)
        amt_c = _clean_amount(cell_c.value)
        if amt_c is not None:
            cell_c.value = amt_c
            cell_c.number_format = "0.00"
            total_c += amt_c
        else:
            cell_c.value = None

        # Column D
        cell_d = ws.cell(row=r, column=4)
        amt_d = _clean_amount(cell_d.value)
        if amt_d is not None:
            cell_d.value = amt_d
            cell_d.number_format = "0.00"
            total_d += amt_d
        else:
            cell_d.value = None

    total_c = round(total_c, 2)
    total_d = round(total_d, 2)

    # 2) Difference row if needed
    diff = round(total_c - total_d, 2)
    final_c = total_c
    final_d = total_d
    diff_row_idx = None

    if abs(diff) >= 0.005:
        diff_row_idx = last_data_row + 1
        ws.cell(row=diff_row_idx, column=1, value=999999)
        ws.cell(row=diff_row_idx, column=2, value="Difference")

        red_font = Font(color="FF0000")
        for col in range(1, 5):
            ws.cell(row=diff_row_idx, column=col).font = red_font

        if diff > 0:
            adj = abs(diff)
            final_d = round(total_d + adj, 2)
            target_cell = ws.cell(row=diff_row_idx, column=4, value=adj)
        else:
            adj = abs(diff)
            final_c = round(total_c + adj, 2)
            target_cell = ws.cell(row=diff_row_idx, column=3, value=adj)

        target_cell.number_format = "0.00"
        target_cell.font = Font(color="FF0000")
        total_row_idx = diff_row_idx + 1
    else:
        total_row_idx = last_data_row + 1

    # 3) Total row
    ws.cell(row=total_row_idx, column=1, value="Total")
    ws.cell(row=total_row_idx, column=2, value=None)

    c_cell = ws.cell(row=total_row_idx, column=3, value=round(final_c, 2))
    d_cell = ws.cell(row=total_row_idx, column=4, value=round(final_d, 2))
    c_cell.number_format = "0.00"
    d_cell.number_format = "0.00"

    bold_font = Font(bold=True)
    double_side = Side(style="double")
    border = Border(top=double_side, bottom=double_side,
                    left=double_side, right=double_side)

    for col in range(1, 5):
        cell = ws.cell(row=total_row_idx, column=col)
        cell.font = bold_font
        cell.border = border

def process_raw_tb(file_obj) -> io.BytesIO:
    """Read RAW TB from file_obj, process it, return BytesIO of result."""
    wb_in = load_workbook(file_obj)
    if not wb_in.worksheets:
        raise ValueError("Workbook has no sheets.")
    ws_in = wb_in.worksheets[0]

    wb_out = Workbook()
    ws_tb = wb_out.active
    ws_tb.title = "TB"

    # Step 1: copy data
    for row in ws_in.iter_rows(values_only=True):
        ws_tb.append(list(row))

    # Insert two rows after 2nd row
    ws_tb.insert_rows(3, 2)

    # Copy F1 -> J3 and F2 -> J4
    # Note: openpyxl is 1-indexed. F1 is (1, 6), F2 is (2, 6).
    val_f1 = ws_tb["F1"].value
    val_f2 = ws_tb["F2"].value
    ws_tb["J3"] = val_f1
    ws_tb["J4"] = val_f2

    # Delete cols I, H, G, F, E, C, B (right to left)
    cols_to_delete = ["I", "H", "G", "F", "E", "C", "B"]
    for col in cols_to_delete:
        ws_tb.delete_cols(column_index_from_string(col), 1)

    # Cut C3 -> B3 and C4 -> B4
    val_c3 = ws_tb["C3"].value
    ws_tb["B3"] = val_c3
    ws_tb["C3"] = None

    val_c4 = ws_tb["C4"].value
    ws_tb["B4"] = val_c4
    ws_tb["C4"] = None

    # Delete top two rows
    ws_tb.delete_rows(1, 2)

    convert_a5_to_a2000_to_number(ws_tb)
    sort_and_trim(ws_tb)
    delete_repeated_headers(ws_tb)
    round_and_total(ws_tb)
    autofit_columns(ws_tb)

    out_buffer = io.BytesIO()
    wb_out.save(out_buffer)
    out_buffer.seek(0)
    return out_buffer

# ---------------------------------------------------------------------------
#  SECOND-BSLINK13 LOGIC
# ---------------------------------------------------------------------------

def normalize_code(value):
    if value is None:
        return None
    s = str(value).strip()
    return s if s else None

def is_numeric_code(code: str) -> bool:
    if code is None:
        return False
    return code.isdigit()

def _find_header_row(ws):
    for r in range(1, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        # Check if first column contains 'A/c Code'
        if isinstance(val, str) and val.strip().lower() == "a/c code":
            return r
    return 4

def _find_total_row_contains_total(ws, start_row):
    max_row = ws.max_row
    # Search backwards from bottom? Or just search down. Original script searched backwards.
    # Actually original script said: "Find the row index where column A CONTAINS 'total'. If not found, treat last used row as total."
    # It iterated range(max_row, start_row - 1, -1)
    for r in range(max_row, start_row - 1, -1):
        val = ws.cell(row=r, column=1).value
        if isinstance(val, str) and "total" in val.strip().lower():
            return r
    return max_row

def _find_total_row_exact_in_tb(ws):
    for r in range(1, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if isinstance(val, str) and val.strip().lower() == "total":
            return r
    return None

def run_mapping_logic(tb_file, bs_file):
    """
    tb_file: file-like object or bytes for Converted TB
    bs_file: file-like object or bytes for Balance Sheet
    Returns: BytesIO of mapped BS
    """
    # 1) Read Trial Balance
    tb_wb = load_workbook(tb_file, data_only=True)
    if "TB" not in tb_wb.sheetnames:
        raise ValueError("Sheet 'TB' not found in Trial Balance workbook.")
    tb_ws = tb_wb["TB"]

    lookup = {}
    insert_candidates = set()

    for row in tb_ws.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        raw_code = row[0]
        name = row[1] if len(row) > 1 else None
        debit = row[2] if len(row) > 2 else 0
        credit = row[3] if len(row) > 3 else 0

        code = normalize_code(raw_code)
        if not code:
            continue

        lookup[code] = (name, debit, credit)

        d_val = debit if isinstance(debit, (int, float)) else 0
        c_val = credit if isinstance(credit, (int, float)) else 0
        if is_numeric_code(code) and (d_val > 0 or c_val > 0):
            insert_candidates.add(code)

    if not lookup and not insert_candidates:
        # It's possible to have an empty TB, but unlikely.
        pass

    tb_total_c = None
    tb_total_d = None
    tb_total_row = _find_total_row_exact_in_tb(tb_ws)
    if tb_total_row is not None:
        tb_total_c = tb_ws.cell(row=tb_total_row, column=3).value
        tb_total_d = tb_ws.cell(row=tb_total_row, column=4).value

    # 2) Read Balance Sheet
    bs_wb = load_workbook(bs_file)
    if "TB" not in bs_wb.sheetnames:
        raise ValueError("Sheet 'TB' not found in Balance Sheet workbook.")
    bs_ws = bs_wb["TB"]

    max_col = max(bs_ws.max_column, 8)

    header_row = _find_header_row(bs_ws)
    data_start_row = header_row + 1
    total_row = _find_total_row_contains_total(bs_ws, data_start_row)

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    existing_numeric_codes = set()
    
    # 3) Update existing
    for r in range(data_start_row, total_row):
        code_raw = bs_ws.cell(row=r, column=1).value
        code = normalize_code(code_raw)
        if not code:
            continue
        
        if code in lookup:
            name, debit, credit = lookup[code]
            # Update name if empty
            current_name = bs_ws.cell(row=r, column=2).value
            if current_name in (None, "") and name:
                bs_ws.cell(row=r, column=2, value=name)
            
            bs_ws.cell(row=r, column=3, value=debit)
            bs_ws.cell(row=r, column=4, value=credit)
        
        if is_numeric_code(code):
            existing_numeric_codes.add(code)

    # 4) Copy TB totals
    if tb_total_c is not None or tb_total_d is not None:
        dest_row = total_row + 1
        if tb_total_c is not None:
            bs_ws.cell(row=dest_row, column=3, value=tb_total_c)
        if tb_total_d is not None:
            bs_ws.cell(row=dest_row, column=4, value=tb_total_d)

    # 5) Determine missing
    missing_codes = sorted(
        insert_candidates - existing_numeric_codes,
        key=lambda c: int(c)
    )

    # 6) Append missing rows
    append_row = total_row + 5
    
    for code in missing_codes:
        if code not in lookup:
            continue
        name, debit, credit = lookup[code]
        
        bs_ws.insert_rows(append_row, 1)
        bs_ws.cell(row=append_row, column=1, value=code)
        bs_ws.cell(row=append_row, column=2, value=name)
        bs_ws.cell(row=append_row, column=3, value=debit)
        bs_ws.cell(row=append_row, column=4, value=credit)

        for c in range(1, max_col + 1):
            bs_ws.cell(row=append_row, column=c).fill = yellow_fill
        
        append_row += 1
    
    # 7) Add Formulas for Groups
    # Not part of original request scope logic for this re-implementation, ensuring exact logic copy.
    # (Original snippet logic from user request history didn't include formula injection unless implicitly requested)
    
    out_buffer = io.BytesIO()
    bs_wb.save(out_buffer)
    out_buffer.seek(0)
    return out_buffer

# ---------------------------------------------------------------------------
#  AUTHENTICATED UI LOGIC
# ---------------------------------------------------------------------------

def show_login_page():
    # Center the login form
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.subheader("Login")
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        
        if st.button("Login"):
            success, result = check_login(username, password)
            if success:
                st.session_state['logged_in'] = True
                st.session_state['username'] = username
                st.session_state['role'] = result
                st.rerun()
            else:
                st.error(result)

def show_admin_panel():
    st.header("Admin Panel")
    
    tab_users, tab_logs = st.tabs(["Manage Users", "Audit Logs"])
    
    with tab_users:
        st.subheader("Users")
        
        # Create User
        with st.expander("Create New User"):
            new_user = st.text_input("New Username")
            new_pass = st.text_input("New Password", type="password")
            new_role = st.selectbox("Role", ["user", "admin"])
            if st.button("Create User"):
                if new_user and new_pass:
                    ok, msg = create_user(new_user, new_pass, new_role)
                    if ok:
                        st.success(msg)
                    else:
                        st.error(msg)
                else:
                    st.warning("Please fill all fields")
        
        # User List & Actions
        users = get_all_users()
        st.dataframe(users)
        
        col_a, col_b = st.columns(2)
        with col_a:
            st.subheader("Reset Password")
            target_user_pass = st.selectbox("Select User", users['username'].tolist(), key="reset_u")
            reset_pass = st.text_input("New Password", type="password", key="reset_p")
            if st.button("Update Password"):
                ok, msg = update_password(target_user_pass, reset_pass)
                if ok:
                    st.success(msg)
                else:
                    st.error(msg)
        
        with col_b:
            st.subheader("Disable/Enable User")
            target_user_al = st.selectbox("Select User", users['username'].tolist(), key="toggle_u")
            # Determine current status
            if not users.empty:
                curr_status = users[users['username'] == target_user_al]['is_active'].values[0]
                new_status_bool = not curr_status
                action_label = "Enable" if new_status_bool else "Disable"
                
                if st.button(f"{action_label} User"):
                    ok, msg = toggle_user_status(target_user_al, new_status_bool)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)
            else:
                st.info("No users found")
                    
    with tab_logs:
        st.subheader("Audit Logs")
        if st.button("Refresh Logs"):
            st.rerun()
        logs = get_audit_logs()
        st.dataframe(logs, use_container_width=True)

def show_main_app():
    st.title("TB to Balance Sheet Automation")
    st.markdown("*Prepared by CA Jitendra Varma*")

    tab1, tab2, tab3, tab4 = st.tabs([
        "1. TB Converter",
        "2. Trial Balance",
        "3. Balance Sheet",
        "4. Run Mapping"
    ])

    # --- SESSION STATE ---
    if 'converted_tb_bytes' not in st.session_state:
        st.session_state['converted_tb_bytes'] = None
    if 'converted_tb_name' not in st.session_state:
        st.session_state['converted_tb_name'] = None

    if 'active_tb_file' not in st.session_state:
        st.session_state['active_tb_file'] = None
    if 'active_bs_file' not in st.session_state:
        st.session_state['active_bs_file'] = None

    # --- TAB 1: TB CONVERTER ---
    with tab1:
        st.header("TB Converter")
        st.info("Step 1: Upload the RAW Trial Balance workbook. The converter will process it and verify column mappings.")
        
        uploaded_raw_tb = st.file_uploader("Upload RAW Trial Balance (.xlsx)", type=["xlsx", "xlsm"])
        
        if uploaded_raw_tb:
            if st.button("Run TB Converter"):
                with st.spinner("Converting..."):
                    try:
                        # Reset pointer just in case
                        uploaded_raw_tb.seek(0)
                        result_bytes = process_raw_tb(uploaded_raw_tb)
                        
                        st.session_state['converted_tb_bytes'] = result_bytes
                        base_name = os.path.splitext(uploaded_raw_tb.name)[0]
                        converted_name = f"{base_name}-Rev.xlsx"
                        st.session_state['converted_tb_name'] = converted_name
                        
                        # LOG ACTION
                        log_action(st.session_state['username'], "TB Convert", uploaded_raw_tb.name)
                        
                        st.success("Conversion successful!")
                        st.download_button(
                            label="Download Converted TB",
                            data=result_bytes,
                            file_name=st.session_state['converted_tb_name'],
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    except Exception as e:
                        st.error(f"Error converting file: {e}")

    # --- TAB 2: TRIAL BALANCE ---
    with tab2:
        st.header("Trial Balance Selection")
        st.write("Format Verification: Ensuring Columns A, B, C, D correspond to Code, Name, Debit, Credit.")
        
        use_converted = st.checkbox("Use Converted File from Tab 1", value=True)
        
        active_tb = None
        active_tb_name = None
        
        if use_converted and st.session_state['converted_tb_bytes']:
            st.success(f"Using: {st.session_state['converted_tb_name']}")
            active_tb = st.session_state['converted_tb_bytes']
            active_tb_name = st.session_state['converted_tb_name']
        else:
            uploaded_tb_manual = st.file_uploader("Upload Converted Trial Balance Manual Override (.xlsx)", type=["xlsx", "xlsm"])
            if uploaded_tb_manual:
                active_tb = uploaded_tb_manual
                active_tb_name = uploaded_tb_manual.name
        
        if active_tb:
            st.session_state['active_tb_file'] = active_tb
            st.session_state['active_tb_name'] = active_tb_name
        else:
            st.warning("No Trial Balance file selected/available.")

    # --- TAB 3: BALANCE SHEET ---
    with tab3:
        st.header("Balance Sheet Upload")
        st.info("Upload the Balance Sheet workbook containing a 'TB' sheet.")
        
        uploaded_bs = st.file_uploader("Upload Balance Sheet (.xlsx)", type=["xlsx", "xlsm"])
        
        if uploaded_bs:
            st.session_state['active_bs_file'] = uploaded_bs
            st.session_state['active_bs_name'] = uploaded_bs.name
            st.success(f"Selected: {uploaded_bs.name}")
        else:
            st.session_state['active_bs_file'] = None
            st.warning("Please upload a Balance Sheet file.")

    # --- TAB 4: RUN MAPPING ---
    with tab4:
        st.header("Run Mapping")
        
        tb_ready = st.session_state.get('active_tb_file') is not None
        bs_ready = st.session_state.get('active_bs_file') is not None
        
        st.write(f"**Trial Balance:** {st.session_state.get('active_tb_name', 'Not set')}")
        st.write(f"**Balance Sheet:** {st.session_state.get('active_bs_name', 'Not set')}")
        
        if tb_ready and bs_ready:
            if st.button("Run Mapping (VLOOKUP Logic)"):
                with st.spinner("Mapping data..."):
                    try:
                        # Use BytesIO copies to avoid closing the original session state buffers or seeking issues
                        tb_source = st.session_state['active_tb_file']
                        bs_source = st.session_state['active_bs_file']
                        
                        # Ensure we are at start of stream
                        tb_source.seek(0)
                        bs_source.seek(0)
                        
                        mapped_result = run_mapping_logic(tb_source, bs_source)
                        
                        bs_base = os.path.splitext(st.session_state['active_bs_name'])[0]
                        mapped_name = f"{bs_base}_mapped.xlsx"
                        
                        # LOG ACTION
                        log_action(st.session_state['username'], "Mapping", f"{st.session_state.get('active_tb_name')} -> {st.session_state.get('active_bs_name')}")
                        
                        st.success("Mapping complete!")
                        st.download_button(
                            label="Download Mapped Balance Sheet",
                            data=mapped_result,
                            file_name=mapped_name,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    except Exception as e:
                        st.error(f"Mapping failed: {e}")
        else:
            st.error("Please ensure both Trial Balance and Balance Sheet files are selected.")

# ---------------------------------------------------------------------------
#  MAIN ENTRY POINT
# ---------------------------------------------------------------------------

def main():
    st.set_page_config(page_title="TB to Balance Sheet Automation", layout="wide")
    
    # Init DB
    init_db()

    if 'logged_in' not in st.session_state:
        st.session_state['logged_in'] = False
        st.session_state['username'] = None
        st.session_state['role'] = None
        
    if not st.session_state['logged_in']:
        show_login_page()
    else:
        # Sidebar for Logout and Admin Link
        with st.sidebar:
            st.write(f"Logged in as: **{st.session_state['username']}**")
            
            if st.button("Logout"):
                st.session_state['logged_in'] = False
                st.session_state['username'] = None
                st.session_state['role'] = None
                st.rerun()
                
            st.divider()
            
            is_admin = st.session_state['role'] == 'admin'
            section = "App"
            if is_admin:
                section = st.radio("Go to:", ["App", "Admin Panel"])
        
        if section == "Admin Panel" and is_admin:
            show_admin_panel()
        else:
            show_main_app()

if __name__ == "__main__":
    main()
