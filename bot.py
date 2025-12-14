import telebot
import pandas as pd
import json
import os
import shutil
import uuid
import requests
import asyncio
import aiohttp
import threading
import time
from datetime import datetime
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import warnings
warnings.filterwarnings('ignore')

# Initialize bot
TOKEN = "8360833535:AAFAk8vp2ODvSJbj1rztN2BmFanmiTvkozs"
bot = telebot.TeleBot(TOKEN, parse_mode=None)  # Set parse_mode to None by default

# File paths
EXCEL_FILE = 'results.xlsx'
ALL_RESULTS_FOLDER = 'all_results'
EXCEL_LOCK_FILE = 'results.xlsx.lock'
USERS_FILE = 'users.json'
ADMIN_FILE = 'admin.json'
SUBADMINS_FILE = 'subadmins.json'
PROCESSED_ACCOUNTS_FILE = 'processed_accounts.json'
FILES_FOLDER = 'uploaded_files'
WORK_FOLDER = 'work_files'
RULES_FILE = 'rules.json'
PENDING_FILE = 'pending.json'
UID_CHECK_FILE = 'uid_check_results.json'
COOLDOWN_FILE = 'cooldown.json'

# Admin credentials
ADMIN_PASSWORD = "n"  # Default password
ADMIN_USERNAME = "@nhossain123"  # Admin contact

# User counter
USER_COUNTER_FILE = 'user_counter.json'

# Excel styling
HEADER_FILL = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
CONFIRMED_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
SUSPENDED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
C_SUSPENDED_FILL = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")  # Yellow for c.suspended
ISSUE_FILL = PatternFill(start_color="7030A0", end_color="7030A0", fill_type="solid")  # Purple for issue
CELL_FONT = Font(name="Calibri", size=11)
BORDER = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)

# Store user states
user_states = {}
admin_sessions = {}
work_sessions = {}
username_to_id = {}  # Store username to ID mapping
account_data_store = {}  # Store account data for callback
subadmin_sessions = {}  # Store sub-admin sessions
uid_check_queue = []  # Queue for UID checking in background
uid_check_results = {}  # Store UID check results
cooldown_timers = {}  # Store cooldown timers for users

# Default cooldown time (5 seconds)
DEFAULT_COOLDOWN = 5

# Initialize data files and folders
def init_files():
    # Create folders
    os.makedirs(FILES_FOLDER, exist_ok=True)
    os.makedirs(WORK_FOLDER, exist_ok=True)
    os.makedirs(ALL_RESULTS_FOLDER, exist_ok=True)
    
    # Create Excel file if not exists
    if not os.path.exists(EXCEL_FILE):
        create_excel_with_styling()
    
    # Create users file if not exists
    if not os.path.exists(USERS_FILE):
        with open(USERS_FILE, 'w') as f:
            json.dump({"users": {}, "username_mapping": {}, "banned": []}, f)
    
    # Create admin file if not exists
    if not os.path.exists(ADMIN_FILE):
        with open(ADMIN_FILE, 'w') as f:
            json.dump({"password": ADMIN_PASSWORD}, f)
    
    # Create subadmins file if not exists
    if not os.path.exists(SUBADMINS_FILE):
        with open(SUBADMINS_FILE, 'w') as f:
            json.dump({"subadmins": {}}, f)
    
    # Create processed accounts file if not exists
    if not os.path.exists(PROCESSED_ACCOUNTS_FILE):
        with open(PROCESSED_ACCOUNTS_FILE, 'w') as f:
            json.dump({"processed": []}, f, indent=4)
    
    # Create rules file if not exists
    if not os.path.exists(RULES_FILE):
        with open(RULES_FILE, 'w') as f:
            json.dump({"rules": "Default Rules:\n1. Process accounts in order\n2. Don't skip accounts\n3. Click Cancel to stop anytime"}, f, indent=4)
    
    # Create pending approvals file if not exists
    if not os.path.exists(PENDING_FILE):
        with open(PENDING_FILE, 'w') as f:
            json.dump({"pending": []}, f, indent=4)
    
    # Create user counter file if not exists
    if not os.path.exists(USER_COUNTER_FILE):
        with open(USER_COUNTER_FILE, 'w') as f:
            json.dump({"counter": 0}, f, indent=4)
    
    # Create UID check results file if not exists
    if not os.path.exists(UID_CHECK_FILE):
        with open(UID_CHECK_FILE, 'w') as f:
            json.dump({}, f, indent=4)
    
    # Create cooldown file if not exists
    if not os.path.exists(COOLDOWN_FILE):
        with open(COOLDOWN_FILE, 'w') as f:
            json.dump({"cooldown_seconds": DEFAULT_COOLDOWN}, f, indent=4)
    
    # Load username mapping
    load_username_mapping()
    
    # Load UID check results
    load_uid_check_results()
    
    # Start background UID check thread
    start_background_uid_checker()

# Get cooldown time
def get_cooldown_time():
    try:
        cooldown_data = load_json(COOLDOWN_FILE)
        return cooldown_data.get("cooldown_seconds", DEFAULT_COOLDOWN)
    except:
        return DEFAULT_COOLDOWN

# Set cooldown time
def set_cooldown_time(seconds):
    try:
        if seconds < 0:
            seconds = 0
        cooldown_data = {"cooldown_seconds": seconds}
        save_json(COOLDOWN_FILE, cooldown_data)
        return True
    except:
        return False

# Check if user is in cooldown
def is_user_in_cooldown(user_id):
    if user_id in cooldown_timers:
        remaining = cooldown_timers[user_id] - time.time()
        if remaining > 0:
            return True, remaining
    return False, 0

# Start cooldown for user
def start_cooldown(user_id):
    cooldown_time = get_cooldown_time()
    if cooldown_time > 0:
        cooldown_timers[user_id] = time.time() + cooldown_time
        return True
    return False

# Create Excel file with styling
def create_excel_with_styling():
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Results"
        
        # Define headers with new User Code column
        headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp']
        
        # Write headers with styling
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = ALIGN_CENTER
            cell.border = BORDER
        
        # Set column widths
        column_widths = {
            'A': 50,  # Input (contains cookie)
            'B': 20,  # Username
            'C': 20,  # Password
            'D': 20,  # Processor
            'E': 15,  # User Code
            'F': 15,  # Status
            'G': 25   # Timestamp
        }
        
        for col, width in column_widths.items():
            ws.column_dimensions[col].width = width
        
        # Save directly
        wb.save(EXCEL_FILE)
        print("✅ Excel file created/cleared successfully")
        return True
    except Exception as e:
        print(f"❌ Error creating Excel: {e}")
        return False

# Save Excel with file lock mechanism
def save_excel_with_lock(wb, max_retries=5, retry_delay=0.1):
    for attempt in range(max_retries):
        try:
            # Remove lock file if exists
            if os.path.exists(EXCEL_LOCK_FILE):
                try:
                    os.remove(EXCEL_LOCK_FILE)
                except:
                    pass
            
            # Save Excel file
            wb.save(EXCEL_FILE)
            return True
            
        except PermissionError as e:
            print(f"Excel save attempt {attempt + 1} failed: PermissionError - {e}")
            if attempt < max_retries - 1:
                time.sleep(retry_delay * (attempt + 1))  # Exponential backoff
            else:
                # Try to save with a different method
                try:
                    temp_file = EXCEL_FILE + '.temp'
                    wb.save(temp_file)
                    if os.path.exists(EXCEL_FILE):
                        os.remove(EXCEL_FILE)
                    os.rename(temp_file, EXCEL_FILE)
                    return True
                except Exception as e2:
                    print(f"Failed to save with temp file: {e2}")
                    return False
        except Exception as e:
            print(f"Excel save attempt {attempt + 1} failed: {e}")
            time.sleep(retry_delay)
    
    return False

# Save data to Excel
def save_to_excel(full_input, username, password, processor, user_code, status):
    try:
        # Wait a moment for any file locks
        time.sleep(0.1)
        
        # Try to load existing workbook
        wb = None
        if os.path.exists(EXCEL_FILE) and os.path.getsize(EXCEL_FILE) > 0:
            try:
                from openpyxl import load_workbook
                wb = load_workbook(EXCEL_FILE)
                ws = wb.active
                
                # Check if headers exist
                if ws.max_row == 0 or ws.cell(row=1, column=1).value is None:
                    # File exists but is empty or corrupted, recreate it
                    wb = Workbook()
                    ws = wb.active
                    ws.title = "Results"
                    
                    # Write headers
                    headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp']
                    for col_num, header in enumerate(headers, 1):
                        cell = ws.cell(row=1, column=col_num, value=header)
                        cell.fill = HEADER_FILL
                        cell.font = HEADER_FONT
                        cell.alignment = ALIGN_CENTER
                        cell.border = BORDER
            except Exception as e:
                print(f"Error loading workbook, creating new: {e}")
                wb = Workbook()
                ws = wb.active
                ws.title = "Results"
                
                # Write headers
                headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp']
                for col_num, header in enumerate(headers, 1):
                    cell = ws.cell(row=1, column=col_num, value=header)
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
                    cell.alignment = ALIGN_CENTER
                    cell.border = BORDER
        else:
            # Create new workbook
            wb = Workbook()
            ws = wb.active
            ws.title = "Results"
            
            # Write headers
            headers = ['Input', 'Username', 'Password', 'Processor', 'User Code', 'Status', 'Timestamp']
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num, value=header)
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = ALIGN_CENTER
                cell.border = BORDER
        
        # Find next empty row
        next_row = ws.max_row + 1
        
        # Prepare data
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        # Write data to cells
        data = [
            str(full_input),  # Full input with cookie
            str(username),
            str(password),
            str(processor),
            str(user_code),
            str(status),
            str(timestamp)
        ]
        
        for col_num, value in enumerate(data, 1):
            cell = ws.cell(row=next_row, column=col_num, value=value)
            cell.font = CELL_FONT
            cell.border = BORDER
            cell.alignment = ALIGN_LEFT if col_num in [1, 7] else ALIGN_CENTER
            
            # Apply status-specific styling
            if col_num == 6:  # Status column
                status_lower = str(status).lower()
                if status_lower == "confirmed":
                    cell.fill = CONFIRMED_FILL
                    cell.font = Font(color="006100", bold=True)
                elif status_lower == "suspended":
                    cell.fill = SUSPENDED_FILL
                    cell.font = Font(color="9C0006", bold=True)
                elif "c.suspended" in status_lower or "c_suspended" in status_lower:
                    cell.fill = C_SUSPENDED_FILL
                    cell.font = Font(color="7F6000", bold=True)
                elif "issue" in status_lower:
                    cell.fill = ISSUE_FILL
                    cell.font = Font(color="FFFFFF", bold=True)
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if cell.value and len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 100)  # Max width 100
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save with lock mechanism
        if save_excel_with_lock(wb):
            print(f"✅ Excel saved successfully: {username} - {status}")
            return True
        else:
            print("❌ Failed to save Excel with lock, trying fallback...")
            return save_to_excel_fallback(full_input, username, password, processor, user_code, status)
            
    except Exception as e:
        print(f"❌ Error in save_to_excel: {e}")
        return save_to_excel_fallback(full_input, username, password, processor, user_code, status)

# Fallback Excel saving method using pandas
def save_to_excel_fallback(full_input, username, password, processor, user_code, status):
    try:
        # Create DataFrame with new data
        new_data = {
            'Input': full_input,
            'Username': username,
            'Password': password,
            'Processor': processor,
            'User Code': user_code,
            'Status': status,
            'Timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
        # Try to read existing data
        existing_data = []
        if os.path.exists(EXCEL_FILE):
            try:
                df_existing = pd.read_excel(EXCEL_FILE)
                existing_data = df_existing.to_dict('records')
            except:
                pass
        
        # Add new data
        existing_data.append(new_data)
        
        # Create DataFrame
        df = pd.DataFrame(existing_data)
        
        # Save to temporary file first
        temp_file = EXCEL_FILE + '.temp'
        
        # Save with pandas to_excel
        df.to_excel(temp_file, index=False, engine='openpyxl')
        
        # Replace original file
        if os.path.exists(EXCEL_FILE):
            try:
                os.remove(EXCEL_FILE)
            except:
                pass
        
        os.rename(temp_file, EXCEL_FILE)
        
        print(f"✅ Excel saved via fallback: {username} - {status}")
        return True
        
    except Exception as e:
        print(f"❌ Error in fallback Excel save: {e}")
        return False

# Save permanent results to all_results folder
def save_permanent_results():
    try:
        if not os.path.exists(EXCEL_FILE) or os.path.getsize(EXCEL_FILE) < 1024:
            return False, "No data available to save"
        
        # Create timestamp for filename
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"all_results_{timestamp}.xlsx"
        filepath = os.path.join(ALL_RESULTS_FOLDER, filename)
        
        # Copy current results to permanent location
        shutil.copy2(EXCEL_FILE, filepath)
        
        # Count records in the file
        try:
            df = pd.read_excel(EXCEL_FILE)
            record_count = len(df)
        except:
            record_count = 0
        
        return True, {
            "filename": filename,
            "filepath": filepath,
            "records": record_count,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
    except Exception as e:
        print(f"❌ Error saving permanent results: {e}")
        return False, str(e)

# List all permanent result files
def list_permanent_results():
    try:
        files = [f for f in os.listdir(ALL_RESULTS_FOLDER) if f.endswith('.xlsx')]
        files.sort(reverse=True)  # Sort by newest first
        
        result_files = []
        for filename in files:
            filepath = os.path.join(ALL_RESULTS_FOLDER, filename)
            file_size = os.path.getsize(filepath)
            created_time = datetime.fromtimestamp(os.path.getctime(filepath)).strftime("%Y-%m-%d %H:%M:%S")
            
            # Extract timestamp from filename
            timestamp_str = filename.replace("all_results_", "").replace(".xlsx", "")
            
            result_files.append({
                "filename": filename,
                "filepath": filepath,
                "size": file_size,
                "created": created_time,
                "timestamp": timestamp_str
            })
        
        return result_files
    except Exception as e:
        print(f"❌ Error listing permanent results: {e}")
        return []

# Load/save data functions
def load_json(file_path):
    try:
        with open(file_path, 'r') as f:
            return json.load(f)
    except:
        return {}

def save_json(file_path, data):
    try:
        with open(file_path, 'w') as f:
            json.dump(data, f, indent=4)
        return True
    except:
        return False

# Load and save username mapping
def load_username_mapping():
    global username_to_id
    users_data = load_json(USERS_FILE)
    username_to_id = users_data.get("username_mapping", {})
    return username_to_id

def save_username_mapping():
    users_data = load_json(USERS_FILE)
    users_data["username_mapping"] = username_to_id
    save_json(USERS_FILE, users_data)

# Load UID check results
def load_uid_check_results():
    global uid_check_results
    try:
        uid_check_results = load_json(UID_CHECK_FILE)
    except:
        uid_check_results = {}

# Save UID check results
def save_uid_check_results():
    save_json(UID_CHECK_FILE, uid_check_results)

# Update username mapping
def update_username_mapping(user_id, username):
    global username_to_id
    if username and username not in ['', 'None', None]:
        username_to_id[username.lower()] = user_id
        save_username_mapping()

# Get user ID from username
def get_user_id_from_username(username):
    return username_to_id.get(username.lower())

# Check if user is banned
def is_user_banned(user_id):
    users_data = load_json(USERS_FILE)
    return user_id in users_data.get("banned", [])

# Check if user is approved
def is_user_approved(user_id):
    users_data = load_json(USERS_FILE)
    return user_id in users_data.get("users", {})

# Check if user has pending approval
def has_pending_approval(user_id):
    pending_data = load_json(PENDING_FILE)
    return any(pending["user_id"] == user_id for pending in pending_data.get("pending", []))

# Add user to pending approvals
def add_pending_approval(user_id, username):
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    
    # Check if already pending
    if not any(pending["user_id"] == user_id for pending in pending_list):
        pending_list.append({
            "user_id": user_id,
            "username": username,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        })
        pending_data["pending"] = pending_list
        save_json(PENDING_FILE, pending_data)
        return True
    return False

# Get pending approvals
def get_pending_approvals():
    pending_data = load_json(PENDING_FILE)
    return pending_data.get("pending", [])

# Approve user
def approve_user(user_id):
    # Remove from pending
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    pending_list = [p for p in pending_list if p["user_id"] != user_id]
    pending_data["pending"] = pending_list
    save_json(PENDING_FILE, pending_data)
    
    return True

# Approve all pending users
def approve_all_pending():
    pending_data = load_json(PENDING_FILE)
    pending_list = pending_data.get("pending", [])
    pending_data["pending"] = []
    save_json(PENDING_FILE, pending_data)
    return [p["user_id"] for p in pending_list]

# Ban user by username
def ban_user(username):
    user_id = get_user_id_from_username(username.lower())
    if user_id:
        users_data = load_json(USERS_FILE)
        if "banned" not in users_data:
            users_data["banned"] = []
        if user_id not in users_data["banned"]:
            users_data["banned"].append(user_id)
            save_json(USERS_FILE, users_data)
            return True, user_id
    return False, None

# Unban user by username
def unban_user(username):
    user_id = get_user_id_from_username(username.lower())
    if user_id:
        users_data = load_json(USERS_FILE)
        if "banned" in users_data and user_id in users_data["banned"]:
            users_data["banned"].remove(user_id)
            save_json(USERS_FILE, users_data)
            return True, user_id
    return False, None

# Get next user code
def get_next_user_code():
    counter_data = load_json(USER_COUNTER_FILE)
    counter = counter_data.get("counter", 0) + 1
    counter_data["counter"] = counter
    save_json(USER_COUNTER_FILE, counter_data)
    return f"u-{counter}"

# Get user code for a user
def get_user_code(user_id):
    users_data = load_json(USERS_FILE)
    if user_id in users_data.get("users", {}):
        return users_data["users"][user_id].get("user_code")
    return None

# Remove user from database
def remove_user(username):
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    users_data = load_json(USERS_FILE)
    
    # Remove from users
    if user_id in users_data.get("users", {}):
        del users_data["users"][user_id]
    
    # Remove from username mapping
    if username.lower() in users_data.get("username_mapping", {}):
        del users_data["username_mapping"][username.lower()]
    
    # Remove from banned list if present
    if user_id in users_data.get("banned", []):
        users_data["banned"].remove(user_id)
    
    save_json(USERS_FILE, users_data)
    return True, user_id

# Load admin password
def get_admin_password():
    try:
        admin_data = load_json(ADMIN_FILE)
        return admin_data.get("password", ADMIN_PASSWORD)
    except:
        return ADMIN_PASSWORD

# Update admin password
def update_admin_password(new_password):
    admin_data = {"password": new_password}
    save_json(ADMIN_FILE, admin_data)
    return True

# Check if user is admin
def is_admin(user_id):
    return admin_sessions.get(str(user_id), False)

# Check if user is subadmin
def is_subadmin(user_id):
    # Check if in subadmin sessions
    if subadmin_sessions.get(str(user_id)):
        return True
    
    # Check if in subadmins file
    subadmins_data = load_json(SUBADMINS_FILE)
    return str(user_id) in subadmins_data.get("subadmins", {})

# Add subadmin
def add_subadmin(username, password):
    # Find user ID from username
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    subadmins_data = load_json(SUBADMINS_FILE)
    
    # Check if already a subadmin
    if user_id in subadmins_data.get("subadmins", {}):
        return False, "User is already a subadmin"
    
    # Add subadmin
    subadmins_data.setdefault("subadmins", {})[user_id] = {
        "username": username,
        "password": password,
        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    }
    save_json(SUBADMINS_FILE, subadmins_data)
    return True, user_id

# Remove subadmin
def remove_subadmin(username):
    # Find user ID from username
    user_id = get_user_id_from_username(username.lower())
    if not user_id:
        return False, "User not found"
    
    subadmins_data = load_json(SUBADMINS_FILE)
    
    # Check if is a subadmin
    if user_id not in subadmins_data.get("subadmins", {}):
        return False, "User is not a subadmin"
    
    # Remove subadmin
    del subadmins_data["subadmins"][user_id]
    save_json(SUBADMINS_FILE, subadmins_data)
    
    # Remove from subadmin sessions if logged in
    if user_id in subadmin_sessions:
        del subadmin_sessions[user_id]
    
    return True, user_id

# Get all admins list
def get_all_admins():
    result = {
        "main_admin": [],
        "sub_admins": []
    }
    
    # Get main admin sessions
    for user_id, is_logged_in in admin_sessions.items():
        if is_logged_in:
            users_data = load_json(USERS_FILE)
            username = users_data.get("users", {}).get(user_id, {}).get("username", "Unknown")
            result["main_admin"].append({
                "user_id": user_id,
                "username": username
            })
    
    # Get subadmins from file
    subadmins_data = load_json(SUBADMINS_FILE)
    for user_id, info in subadmins_data.get("subadmins", {}).items():
        result["sub_admins"].append({
            "user_id": user_id,
            "username": info.get("username", "Unknown"),
            "created_at": info.get("created_at", "Unknown"),
            "is_logged_in": user_id in subadmin_sessions
        })
    
    return result

# Check if account is already processed
def is_account_processed(username):
    try:
        processed_data = load_json(PROCESSED_ACCOUNTS_FILE)
        return username in processed_data["processed"]
    except:
        return False

def mark_account_processed(username):
    try:
        processed_data = load_json(PROCESSED_ACCOUNTS_FILE)
        if username not in processed_data["processed"]:
            processed_data["processed"].append(username)
            save_json(PROCESSED_ACCOUNTS_FILE, processed_data)
        return True
    except:
        return False

# Update user stats
def update_user_stats(user_id, username, user_code, action):
    users_data = load_json(USERS_FILE)
    
    # Initialize users if not exists
    if "users" not in users_data:
        users_data["users"] = {}
    
    if user_id not in users_data["users"]:
        users_data["users"][user_id] = {
            "username": username,
            "user_code": user_code,
            "confirmed": 0,
            "suspended": 0,
            "c_suspended": 0,
            "issue": 0,
            "total": 0
        }
    
    if action == "confirm":
        users_data["users"][user_id]["confirmed"] = users_data["users"][user_id].get("confirmed", 0) + 1
    elif action == "suspend":
        users_data["users"][user_id]["suspended"] = users_data["users"][user_id].get("suspended", 0) + 1
    elif action == "c_suspend":
        users_data["users"][user_id]["c_suspended"] = users_data["users"][user_id].get("c_suspended", 0) + 1
    elif action == "issue":
        users_data["users"][user_id]["issue"] = users_data["users"][user_id].get("issue", 0) + 1
    
    users_data["users"][user_id]["total"] = users_data["users"][user_id].get("total", 0) + 1
    
    # Update username and user code
    if username:
        users_data["users"][user_id]["username"] = username
    if user_code:
        users_data["users"][user_id]["user_code"] = user_code
    
    save_json(USERS_FILE, users_data)
    return users_data["users"][user_id]

# Get user stats
def get_user_stats(user_id):
    users_data = load_json(USERS_FILE)
    if "users" in users_data and user_id in users_data["users"]:
        return users_data["users"][user_id]
    return None

# Reset all user stats AND clear Excel file
def reset_all_stats():
    # Clear user stats
    users_data = load_json(USERS_FILE)
    if "users" in users_data:
        for user_id in users_data["users"]:
            users_data["users"][user_id]["confirmed"] = 0
            users_data["users"][user_id]["suspended"] = 0
            users_data["users"][user_id]["c_suspended"] = 0
            users_data["users"][user_id]["issue"] = 0
            users_data["users"][user_id]["total"] = 0
        save_json(USERS_FILE, users_data)
    
    # Clear Excel file
    try:
        create_excel_with_styling()
        print("✅ Excel file cleared during stats reset")
        return True
    except Exception as e:
        print(f"❌ Error clearing Excel during stats reset: {e}")
        return False

# Check if UID is live (using Facebook Graph API)
async def check_uid_live_async(uid):
    try:
        # Extract first part of UID (before |)
        uid_first_part = uid.split("|")[0].strip()
        
        # Facebook Graph API URL to check profile picture
        url = f"https://graph.facebook.com/{uid_first_part}/picture?redirect=false"
        
        async with aiohttp.ClientSession() as session:
            async with session.get(url, timeout=10) as response:
                if response.status == 200:
                    data = await response.json()
                    # If the profile has a valid picture, the account is live
                    return data.get("data", {}).get("height") is not None
                else:
                    return False
    except:
        return False

# Check UID live (sync version for background thread)
def check_uid_live_sync(uid):
    try:
        # Extract first part of UID (before |)
        uid_first_part = uid.split("|")[0].strip()
        
        # Facebook Graph API URL to check profile picture
        url = f"https://graph.facebook.com/{uid_first_part}/picture?redirect=false"
        
        response = requests.get(url, timeout=10)
        if response.status_code == 200:
            data = response.json()
            # If the profile has a valid picture, the account is live
            return data.get("data", {}).get("height") is not None
        else:
            return False
    except:
        return False

# Background UID checker thread
def background_uid_checker():
    while True:
        try:
            if uid_check_queue:
                uid, account_id, callback_data = uid_check_queue.pop(0)
                
                # Check if UID is live
                is_live = check_uid_live_sync(uid)
                
                # Store result
                uid_check_results[account_id] = {
                    'is_live': is_live,
                    'checked_at': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    'uid': uid
                }
                
                # Save results
                save_uid_check_results()
            
            time.sleep(0.5)  # Small delay to prevent CPU overload
            
        except Exception as e:
            print(f"Error in background UID checker: {e}")
            time.sleep(1)

# Start background UID checker thread
def start_background_uid_checker():
    thread = threading.Thread(target=background_uid_checker, daemon=True)
    thread.start()

# Add UID to check queue
def add_uid_to_check_queue(uid, account_id, callback_data=None):
    uid_check_queue.append((uid, account_id, callback_data))

# Get UID check result
def get_uid_check_result(account_id):
    return uid_check_results.get(account_id)

# Get rules
def get_rules():
    try:
        rules_data = load_json(RULES_FILE)
        return rules_data.get("rules", "No rules set yet.")
    except:
        return "No rules set yet."

# Set rules
def set_rules(new_rules):
    rules_data = {"rules": new_rules}
    save_json(RULES_FILE, rules_data)
    return True

# Count unprocessed accounts in stock
def count_unprocessed_stock():
    try:
        # Check all files in uploaded_files folder
        files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')]
        total_unprocessed = 0
        
        for filename in files:
            filepath = os.path.join(FILES_FOLDER, filename)
            with open(filepath, 'r', encoding='utf-8') as f:
                lines = [line.strip() for line in f if line.strip()]
            
            # Count unprocessed lines
            for line in lines:
                parts = line.split('|')
                if len(parts) >= 2:
                    username = parts[0].strip()
                    if not is_account_processed(username):
                        total_unprocessed += 1
        
        return total_unprocessed, len(files)
    except Exception as e:
        print(f"Error counting stock: {e}")
        return 0, 0

# Set cooldown command (Admin only)
@bot.message_handler(commands=['set_cooldown'])
def set_cooldown_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    try:
        seconds = int(message.text.replace('/set_cooldown', '').strip())
        if seconds < 0:
            seconds = 0
        
        if set_cooldown_time(seconds):
            current_cooldown = get_cooldown_time()
            if seconds == 0:
                bot.send_message(message.chat.id, f"✅ Cooldown has been disabled (0 seconds)")
            else:
                bot.send_message(message.chat.id, f"✅ Cooldown set to {seconds} seconds")
    
    except ValueError:
        current_cooldown = get_cooldown_time()
        bot.send_message(message.chat.id, 
                        f"Current Cooldown: {current_cooldown} seconds\n\n"
                        "Usage:\n"
                        "/set_cooldown seconds\n\n"
                        "Examples:\n"
                        "/set_cooldown 5  (5 seconds cooldown)\n"
                        "/set_cooldown 0  (disable cooldown)\n"
                        "/set_cooldown 10 (10 seconds cooldown)")

# Cancel command - cancel all user states
@bot.message_handler(commands=['cancel'])
def cancel_command(message):
    user_id = str(message.from_user.id)
    
    # Clear all user states
    if user_id in user_states:
        del user_states[user_id]
    
    # Clear work session if any
    if user_id in work_sessions:
        del work_sessions[user_id]
    
    # Clear any account data for this user
    account_ids_to_remove = []
    for account_id, data in account_data_store.items():
        if data['user_id'] == user_id:
            account_ids_to_remove.append(account_id)
    
    for account_id in account_ids_to_remove:
        del account_data_store[account_id]
    
    # Clear cooldown timer
    if user_id in cooldown_timers:
        del cooldown_timers[user_id]
    
    bot.send_message(message.chat.id,
                    "✅ All operations cancelled!\n\n"
                    "You have been returned to the main menu.\n"
                    "Use /start to begin again.")

# Start command
@bot.message_handler(commands=['start'])
def start(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    # Clear any existing states
    if user_id in user_states:
        del user_states[user_id]
    
    # Update username mapping
    if username != "Unknown":
        update_username_mapping(user_id, username)
    
    # Check if user is banned
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    # Check if user is approved
    if not is_user_approved(user_id):
        # Check if already pending
        if has_pending_approval(user_id):
            bot.send_message(message.chat.id, 
                           "⏳ Your approval request is pending.\n"
                           "Please wait for admin approval.")
            return
        
        # Show approval request
        keyboard = InlineKeyboardMarkup()
        keyboard.row(InlineKeyboardButton("✅ Apply for Approval", callback_data="apply_approval"))
        
        bot.send_message(message.chat.id,
                        "🔒 Approval Required\n\n"
                        "You need admin approval to use this bot.\n"
                        "Click the button below to apply for approval:",
                        reply_markup=keyboard)
        return
    
    # Welcome message
    welcome_msg = """
ACCOUNT MANAGER BOT

👋 Welcome to the ultimate account processing system!

📋 Use /help to see available commands

💼 Use /work to start processing accounts

🔒 Secure | Efficient | Reliable
    """
    
    bot.send_message(message.chat.id, welcome_msg)

# Handle approval request
@bot.callback_query_handler(func=lambda call: call.data == 'apply_approval')
def handle_approval_request(call):
    user_id = str(call.from_user.id)
    username = call.from_user.username or "Unknown"
    
    # Check if already approved
    if is_user_approved(user_id):
        bot.answer_callback_query(call.id, "✅ You are already approved!")
        return
    
    # Check if already pending
    if has_pending_approval(user_id):
        bot.answer_callback_query(call.id, "⏳ Your request is already pending")
        return
    
    # Add to pending approvals
    if add_pending_approval(user_id, username):
        bot.answer_callback_query(call.id, "✅ Approval request sent!")
        
        # Notify admin
        admin_msg = f"📝 New Approval Request\n\n👤 User: @{username}\n🆔 ID: {user_id}"
        
        # Find admin users
        users_data = load_json(USERS_FILE)
        for uid in users_data.get("users", {}):
            if is_admin(uid) or is_subadmin(uid):
                try:
                    bot.send_message(uid, admin_msg)
                except:
                    pass
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text="✅ Approval Request Sent!\n\nAdmin will review your request soon."
        )
    else:
        bot.answer_callback_query(call.id, "❌ Error sending request")

# Pending approvals command (Admin/Subadmin only)
@bot.message_handler(commands=['pending'])
def pending_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    pending_list = get_pending_approvals()
    
    if not pending_list:
        bot.send_message(message.chat.id, "✅ No pending approvals.")
        return
    
    # Create message with pending list
    pending_text = "Pending Approvals:\n\n"
    for i, pending in enumerate(pending_list, 1):
        pending_text += f"{i}. 👤 @{pending['username']}\n   🆔 {pending['user_id']}\n   ⏰ {pending['timestamp']}\n\n"
    
    # Create buttons
    keyboard = InlineKeyboardMarkup()
    keyboard.row(InlineKeyboardButton("✅ Approve All", callback_data="approve_all"))
    
    for i, pending in enumerate(pending_list, 1):
        keyboard.row(InlineKeyboardButton(f"✅ Approve @{pending['username']}", callback_data=f"approve_{pending['user_id']}"))
    
    bot.send_message(message.chat.id, pending_text, reply_markup=keyboard)

# Approve command (Admin/Subadmin only)
@bot.message_handler(commands=['approve'])
def approve_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    username = message.text.replace('/approve', '').strip().replace('@', '').strip()
    if not username:
        bot.send_message(message.chat.id, 
                        "Usage:\n"
                        "/approve @username\n\n"
                        "Example:\n"
                        "/approve nhossain123")
        return
    
    # Find user ID
    target_user_id = get_user_id_from_username(username.lower())
    if not target_user_id:
        bot.send_message(message.chat.id, f"❌ User @{username} not found.")
        return
    
    # Check if already approved
    if is_user_approved(target_user_id):
        bot.send_message(message.chat.id, f"✅ User @{username} is already approved.")
        return
    
    # Approve user
    if approve_user(target_user_id):
        # Assign user code
        user_code = get_next_user_code()
        
        # Add to users
        users_data = load_json(USERS_FILE)
        users_data.setdefault("users", {})[target_user_id] = {
            "username": username,
            "user_code": user_code,
            "confirmed": 0,
            "suspended": 0,
            "c_suspended": 0,
            "issue": 0,
            "total": 0
        }
        save_json(USERS_FILE, users_data)
        
        bot.send_message(message.chat.id, f"✅ User @{username} approved with code: {user_code}")
        
        # Notify the user
        try:
            bot.send_message(target_user_id, 
                           f"🎉 Your approval has been granted!\n\n"
                           f"Your user code: {user_code}\n"
                           f"You can now use /work to start processing accounts.")
        except:
            pass
    else:
        bot.send_message(message.chat.id, f"❌ User @{username} not found in pending list.")

# Handle approval callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('approve_'))
def handle_approval_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    action = call.data.split('_')[1]
    
    if action == "all":
        # Approve all pending users
        approved_user_ids = approve_all_pending()
        
        if not approved_user_ids:
            bot.answer_callback_query(call.id, "No pending approvals")
            return
        
        approved_count = 0
        for target_user_id in approved_user_ids:
            # Find username
            pending_list = get_pending_approvals()
            username = "Unknown"
            for pending in pending_list:
                if pending["user_id"] == target_user_id:
                    username = pending["username"]
                    break
            
            # Assign user code
            user_code = get_next_user_code()
            
            # Add to users
            users_data = load_json(USERS_FILE)
            users_data.setdefault("users", {})[target_user_id] = {
                "username": username,
                "user_code": user_code,
                "confirmed": 0,
                "suspended": 0,
                "c_suspended": 0,
                "issue": 0,
                "total": 0
            }
            save_json(USERS_FILE, users_data)
            
            # Notify the user
            try:
                bot.send_message(target_user_id, 
                               f"🎉 Your approval has been granted!\n\n"
                               f"Your user code: {user_code}\n"
                               f"You can now use /work to start processing accounts.")
            except:
                pass
            
            approved_count += 1
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text=f"✅ {approved_count} users approved successfully!"
        )
        bot.answer_callback_query(call.id, f"Approved {approved_count} users")
    
    else:
        # Approve specific user
        target_user_id = action
        
        # Find username
        pending_list = get_pending_approvals()
        username = "Unknown"
        for pending in pending_list:
            if pending["user_id"] == target_user_id:
                username = pending["username"]
                break
        
        # Approve user
        if approve_user(target_user_id):
            # Assign user code
            user_code = get_next_user_code()
            
            # Add to users
            users_data = load_json(USERS_FILE)
            users_data.setdefault("users", {})[target_user_id] = {
                "username": username,
                "user_code": user_code,
                "confirmed": 0,
                "suspended": 0,
                "c_suspended": 0,
                "issue": 0,
                "total": 0
            }
            save_json(USERS_FILE, users_data)
            
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text=f"✅ User @{username} approved with code: {user_code}"
            )
            bot.answer_callback_query(call.id, f"Approved @{username}")
            
            # Notify the user
            try:
                bot.send_message(target_user_id, 
                               f"🎉 Your approval has been granted!\n\n"
                               f"Your user code: {user_code}\n"
                               f"You can now use /work to start processing accounts.")
            except:
                pass
        else:
            bot.answer_callback_query(call.id, "User not found in pending list")

# List admins command
@bot.message_handler(commands=['listadmin'])
def listadmin_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    admins = get_all_admins()
    
    admin_text = "Administrators List:\n\n"
    
    # Main admin
    admin_text += "Main Admin:\n"
    if admins["main_admin"]:
        for admin in admins["main_admin"]:
            status = "✅ Online" if admin_sessions.get(admin["user_id"]) else "❌ Offline"
            admin_text += f"👤 @{admin['username']} ({status})\n   🆔 {admin['user_id']}\n"
    else:
        admin_text += "No main admin currently logged in.\n"
    
    # Sub admins
    admin_text += "\nSub-Admins:\n"
    if admins["sub_admins"]:
        for subadmin in admins["sub_admins"]:
            status = "✅ Online" if subadmin["is_logged_in"] else "❌ Offline"
            admin_text += f"👤 @{subadmin['username']} ({status})\n   🆔 {subadmin['user_id']}\n   📅 Added: {subadmin['created_at']}\n"
    else:
        admin_text += "No sub-admins added yet.\n"
    
    admin_text += f"\nTotal: {len(admins['main_admin'])} main admin(s), {len(admins['sub_admins'])} sub-admin(s)"
    
    bot.send_message(message.chat.id, admin_text)

# Remove subadmin command
@bot.message_handler(commands=['rmvadmin'])
def rmvadmin_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    username = message.text.replace('/rmvadmin', '').strip().replace('@', '').strip()
    if not username:
        bot.send_message(message.chat.id, 
                        "Usage:\n"
                        "/rmvadmin @username\n\n"
                        "Example:\n"
                        "/rmvadmin nhossain123")
        return
    
    success, result = remove_subadmin(username)
    
    if success:
        bot.send_message(message.chat.id, f"✅ Sub-admin @{username} removed successfully.")
        
        # Notify the removed subadmin
        try:
            bot.send_message(result, 
                           "⚠️ Your sub-admin privileges have been removed.\n\n"
                           "You can no longer access admin commands.")
        except:
            pass
    else:
        bot.send_message(message.chat.id, f"❌ {result}")

# Remove user command
@bot.message_handler(commands=['rmvuser'])
def rmvuser_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    username = message.text.replace('/rmvuser', '').strip().replace('@', '').strip()
    if not username:
        bot.send_message(message.chat.id, 
                        "Usage:\n"
                        "/rmvuser @username\n\n"
                        "Example:\n"
                        "/rmvuser nhossain123")
        return
    
    success, result = remove_user(username)
    
    if success:
        bot.send_message(message.chat.id, f"✅ User @{username} removed from database.")
        
        # Notify the removed user
        try:
            bot.send_message(result, 
                           "⚠️ Your account has been removed from the system.\n\n"
                           "You will need to apply for approval again to use the bot.")
        except:
            pass
    else:
        bot.send_message(message.chat.id, f"❌ {result}")

# Add subadmin command (Admin only)
@bot.message_handler(commands=['addsubadmin'])
def addsubadmin_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    # Clear any existing state for this user
    if user_id in user_states:
        del user_states[user_id]
    
    bot.send_message(message.chat.id,
                     "👥 Add Sub-Admin\n\n"
                     "Format:\n"
                     "@username password\n\n"
                     "Example:\n"
                     "@nhossain123 mypassword123\n\n"
                     "Or send /cancel to cancel this operation.")
    
    user_states[user_id] = {'step': 'awaiting_subadmin'}

# Handle subadmin input
@bot.message_handler(func=lambda message: str(message.from_user.id) in user_states and 
                     user_states[str(message.from_user.id)]['step'] == 'awaiting_subadmin')
def handle_subadmin_input(message):
    user_id = str(message.from_user.id)
    text = message.text.strip()
    
    # Check for cancel command
    if text.lower() == '/cancel':
        del user_states[user_id]
        bot.send_message(message.chat.id, "❌ Sub-admin addition cancelled.")
        return
    
    if not text.startswith('@'):
        bot.send_message(message.chat.id, "❌ Username must start with @. Please try again or /cancel to cancel.")
        return
    
    # Parse username and password
    parts = text.split()
    if len(parts) < 2:
        bot.send_message(message.chat.id, "❌ Format: @username password\nUse /cancel to cancel.")
        return
    
    username = parts[0].replace('@', '').strip()
    password = parts[1].strip()
    
    # Add subadmin
    success, result = add_subadmin(username, password)
    
    if success:
        bot.send_message(message.chat.id, 
                        f"✅ Sub-admin added successfully!\n\n"
                        f"👤 Username: @{username}\n"
                        f"🔐 Password: {password}\n"
                        f"🆔 User ID: {result}")
        
        # Notify the new subadmin
        try:
            bot.send_message(result,
                           f"🎉 You have been promoted to Sub-Admin!\n\n"
                           f"Login with: /slogin {password}")
        except:
            pass
    else:
        bot.send_message(message.chat.id, f"❌ {result}")
    
    # Clear state
    if user_id in user_states:
        del user_states[user_id]

# Subadmin login command
@bot.message_handler(commands=['slogin'])
def slogin_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    # Check if user is banned
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    # Check if already logged in as subadmin
    if subadmin_sessions.get(user_id):
        bot.send_message(message.chat.id, "✅ You are already logged in as sub-admin!")
        return
    
    password = message.text.replace('/slogin', '').strip()
    if not password:
        bot.send_message(message.chat.id, 
                        "🔐 Sub-Admin Login\n\n"
                        "Usage:\n"
                        "/slogin password")
        return
    
    # Check subadmin credentials
    subadmins_data = load_json(SUBADMINS_FILE)
    subadmin_info = subadmins_data.get("subadmins", {}).get(user_id)
    
    if subadmin_info and subadmin_info.get("password") == password:
        subadmin_sessions[user_id] = True
        bot.send_message(message.chat.id,
                        "✅ Sub-Admin Login Successful!\n\n"
                        "You now have admin privileges (except changing main settings).")
    else:
        bot.send_message(message.chat.id, "❌ Invalid sub-admin credentials.")

# Updated login command for main admin
@bot.message_handler(commands=['login'])
def login_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    # Update username mapping
    if username != "Unknown":
        update_username_mapping(user_id, username)
    
    # Check if user is banned
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    if is_admin(user_id) or subadmin_sessions.get(user_id):
        bot.send_message(message.chat.id, "✅ You are already logged in!")
        return
    
    # Check if this is main admin login
    password = message.text.replace('/login', '').strip()
    admin_password = get_admin_password()
    
    if password == admin_password:
        admin_sessions[user_id] = True
        bot.send_message(message.chat.id, 
                        "✅ Admin Login Successful!\n\n"
                        "You are now logged in as main admin.")
        return
    
    # If not main admin, check if it's subadmin login attempt
    if password:
        bot.send_message(message.chat.id, "❌ Invalid password. Use /slogin for sub-admin login.")
    else:
        bot.send_message(message.chat.id, 
                        "🔐 Login Options:\n\n"
                        "👑 Main Admin:\n"
                        "/login password\n\n"
                        "👥 Sub-Admin:\n"
                        "/slogin password")

# Help command
@bot.message_handler(commands=['help'])
def help_command(message):
    user_id = str(message.from_user.id)
    
    if is_admin(user_id):
        help_text = """
Main Admin Menu

📁 File Management:
/upload - Upload accounts file
/result - Download results Excel
/deleteall - Delete all uploaded files

📊 Statistics:
/allstats - Show all user statistics
/stock - Check unprocessed accounts
/resetstats - Reset all user statistics

👥 User Management:
/pending - Show pending approvals
/approve @username - Approve user
/ban @username - Ban user
/unban @username - Unban user
/rmvuser @username - Remove user

🔧 Admin Management:
/addsubadmin - Add new sub-admin
/rmvadmin @username - Remove sub-admin
/listadmin - List all admins
/changepassword newpass - Change password
/set_cooldown seconds - Set processing cooldown

📢 Broadcast:
/broadcast message - Broadcast to users

⚙️ Settings:
/setrules - Set work rules

🔄 System:
/cancel - Cancel current operation
/logout - Logout from admin
/help - Show this menu

Tip: Commands with @username need parameters
Example: /approve @username
        """
    elif is_subadmin(user_id) or subadmin_sessions.get(user_id):
        help_text = """
Sub-Admin Menu

📁 File Management:
/upload - Upload accounts file
/result - Download results Excel

📊 Statistics:
/allstats - Show all user statistics
/stock - Check unprocessed accounts

👥 User Management:
/pending - Show pending approvals
/approve @username - Approve user
/ban @username - Ban user
/unban @username - Unban user
/rmvuser @username - Remove user
/set_cooldown seconds - Set processing cooldown

📢 Broadcast:
/broadcast message - Broadcast to users

🔄 System:
/cancel - Cancel current operation
/slogout - Logout from sub-admin
/help - Show this menu

Tip: Commands with @username need parameters
Example: /approve @username
        """
    else:
        help_text = """
User Commands

💼 Work Commands:
/work - Start processing accounts
/stats - Check your statistics

🆘 Support:
/admin - Contact admin for help
/cancel - Cancel current operation
/help - Show this menu

Note: You need approval to use /work
        """
    
    bot.send_message(message.chat.id, help_text)

# Admin contact command
@bot.message_handler(commands=['admin'])
def admin_command(message):
    admin_info = f"""
Admin Contact

📧 Main Admin: {ADMIN_USERNAME}
👥 Sub-Admins: Contact main admin

📞 Need Help? 
Contact the admin directly for:
- Account issues
- Technical problems
- Approval requests
- General inquiries

💼 Bot Features:
✅ Facebook account processing
📊 Detailed statistics tracking
🔒 Secure and reliable system
👥 Multi-user support
📁 Excel export capabilities
    """
    
    bot.send_message(message.chat.id, admin_info)

# Stock command (Admin/Subadmin only)
@bot.message_handler(commands=['stock'])
def stock_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    unprocessed_count, file_count = count_unprocessed_stock()
    
    stock_info = f"""
Account Stock

📊 Statistics:
📁 Total Files: {file_count}
🔢 Unprocessed Accounts: {unprocessed_count}

📈 Breakdown:
✅ Ready for work: {unprocessed_count} accounts
📂 In uploaded files: {file_count} files

Note: 
These are accounts that haven't been 
processed yet. Use /work to start 
processing these accounts.
    """
    
    bot.send_message(message.chat.id, stock_info)

# Ban command (Admin/Subadmin only)
@bot.message_handler(commands=['ban'])
def ban_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    username = message.text.replace('/ban', '').strip().replace('@', '').strip()
    if not username:
        bot.send_message(message.chat.id, 
                        "🚫 Ban User\n\n"
                        "Usage:\n"
                        "/ban @username\n\n"
                        "Example:\n"
                        "/ban nhossain123")
        return
    
    success, target_user_id = ban_user(username)
    
    if success:
        bot.send_message(message.chat.id, f"✅ User @{username} has been banned.")
        
        # Notify the banned user
        try:
            bot.send_message(target_user_id, "❌ You have been banned from using this bot.")
        except:
            pass
    else:
        bot.send_message(message.chat.id, f"❌ User @{username} not found or already banned.")

# Unban command (Admin/Subadmin only)
@bot.message_handler(commands=['unban'])
def unban_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    username = message.text.replace('/unban', '').strip().replace('@', '').strip()
    if not username:
        bot.send_message(message.chat.id, 
                        "🔓 Unban User\n\n"
                        "Usage:\n"
                        "/unban @username\n\n"
                        "Example:\n"
                        "/unban nhossain123")
        return
    
    success, target_user_id = unban_user(username)
    
    if success:
        bot.send_message(message.chat.id, f"✅ User @{username} has been unbanned.")
        
        # Notify the unbanned user
        try:
            bot.send_message(target_user_id, "✅ You have been unbanned. You can now use the bot again.")
        except:
            pass
    else:
        bot.send_message(message.chat.id, f"❌ User @{username} not found or not banned.")

# Set rules command (Admin only)
@bot.message_handler(commands=['setrules'])
def setrules_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    # Clear any existing state
    if user_id in user_states:
        del user_states[user_id]
    
    current_rules = get_rules()
    
    bot.send_message(message.chat.id,
                     f"📋 Current Rules:\n\n{current_rules}\n\n"
                     "Please send the new rules (you can use multiple lines):\n"
                     "Or send /cancel to cancel.")
    
    user_states[user_id] = {'step': 'awaiting_rules'}

# Handle rules input
@bot.message_handler(func=lambda message: str(message.from_user.id) in user_states and 
                     user_states[str(message.from_user.id)]['step'] == 'awaiting_rules')
def handle_rules_input(message):
    user_id = str(message.from_user.id)
    new_rules = message.text.strip()
    
    # Check for cancel
    if new_rules.lower() == '/cancel':
        del user_states[user_id]
        bot.send_message(message.chat.id, "❌ Rules update cancelled.")
        return
    
    if not new_rules:
        bot.send_message(message.chat.id, "❌ Rules cannot be empty. Please try /setrules again or /cancel to cancel.")
        return
    
    if set_rules(new_rules):
        bot.send_message(message.chat.id, "✅ Rules have been updated successfully!")
    else:
        bot.send_message(message.chat.id, "❌ Error saving rules.")
    
    # Clear state
    if user_id in user_states:
        del user_states[user_id]

# Logout commands
@bot.message_handler(commands=['logout'])
def logout_command(message):
    user_id = str(message.from_user.id)
    
    if is_admin(user_id):
        admin_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from admin session.")
    elif subadmin_sessions.get(user_id):
        subadmin_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from sub-admin session.")
    else:
        bot.send_message(message.chat.id, "ℹ️ You are not logged in.")

@bot.message_handler(commands=['slogout'])
def slogout_command(message):
    user_id = str(message.from_user.id)
    
    if subadmin_sessions.get(user_id):
        subadmin_sessions.pop(user_id, None)
        bot.send_message(message.chat.id, "✅ Successfully logged out from sub-admin session.")
    else:
        bot.send_message(message.chat.id, "ℹ️ You are not logged in as sub-admin.")

# Upload command (Admin/Subadmin only)
@bot.message_handler(commands=['upload'])
def upload_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    bot.send_message(message.chat.id, 
                     "📁 Upload Accounts File\n\n"
                     "Please send me a .txt file with accounts.\n"
                     "Format:\n"
                     "username|password|cookie_data\n\n"
                     "(One account per line)\n\n"
                     "Each line will be processed individually.")

# Handle file uploads
@bot.message_handler(content_types=['document'])
def handle_file(message):
    user_id = str(message.from_user.id)
    
    if message.document and message.document.mime_type == 'text/plain':
        # Download the file
        file_info = bot.get_file(message.document.file_id)
        downloaded_file = bot.download_file(file_info.file_path)
        
        # Save file with timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"accounts_{timestamp}.txt"
        filepath = os.path.join(FILES_FOLDER, filename)
        
        with open(filepath, 'wb') as f:
            f.write(downloaded_file)
        
        # Count lines
        with open(filepath, 'r', encoding='utf-8') as f:
            lines = [line.strip() for line in f if line.strip()]
        
        bot.send_message(message.chat.id, 
                         f"✅ File uploaded successfully!\n"
                         f"📊 Found {len(lines)} accounts to process.\n\n"
                         f"Use /work command to start processing.")
    else:
        bot.send_message(message.chat.id, "❌ Please send a .txt file")

# Allresult command - save permanent results
@bot.message_handler(commands=['allresult'])
def allresult_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    # Save permanent results
    success, result = save_permanent_results()
    
    if success:
        filename = result["filename"]
        records = result["records"]
        timestamp = result["timestamp"]
        
        # Create keyboard with download button
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton("📥 Download Permanent File", callback_data=f"download_allresult_{filename}"),
            InlineKeyboardButton("📋 List All Files", callback_data="list_allresults")
        )
        
        response = f"""
✅ Successfully saved permanent results!

📁 File Details:
📄 Filename: {filename}
📊 Records: {records} accounts
⏰ Timestamp: {timestamp}

💾 Storage:
📍 Folder: all_results/
🔒 Status: Permanent (won't be deleted)

📋 Total Files: {len(list_permanent_results())}

Note: 
This file contains ALL processed accounts
and will NOT be deleted by /resetstats
        """
        
        bot.send_message(message.chat.id, response, reply_markup=keyboard)
    else:
        bot.send_message(message.chat.id, f"❌ Error saving permanent results: {result}")

# Handle allresult callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('download_allresult_') or call.data == 'list_allresults')
def handle_allresult_callback(call):
    user_id = str(call.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.answer_callback_query(call.id, "❌ Permission denied")
        return
    
    if call.data.startswith('download_allresult_'):
        # Download specific file
        filename = call.data.replace('download_allresult_', '')
        filepath = os.path.join(ALL_RESULTS_FOLDER, filename)
        
        if os.path.exists(filepath):
            try:
                with open(filepath, 'rb') as f:
                    bot.send_document(call.message.chat.id, f, 
                                    caption=f"📊 Permanent Results File\n📄 {filename}\n🔒 Permanent storage")
                bot.answer_callback_query(call.id, "✅ File sent!")
            except Exception as e:
                bot.answer_callback_query(call.id, f"❌ Error: {str(e)}")
        else:
            bot.answer_callback_query(call.id, "❌ File not found")
    
    elif call.data == 'list_allresults':
        # List all permanent result files
        files = list_permanent_results()
        
        if not files:
            bot.answer_callback_query(call.id, "No permanent files found")
            bot.send_message(call.message.chat.id, "📭 No permanent result files found.")
            return
        
        response = "📋 Permanent Result Files:\n\n"
        keyboard = InlineKeyboardMarkup()
        
        for i, file_info in enumerate(files[:10]):  # Show first 10 files
            filename = file_info["filename"]
            size_kb = file_info["size"] / 1024
            created = file_info["created"]
            
            response += f"{i+1}. {filename}\n"
            response += f"   📏 Size: {size_kb:.1f} KB\n"
            response += f"   📅 Created: {created}\n\n"
            
            # Add download button for each file
            keyboard.row(InlineKeyboardButton(f"📥 {filename}", callback_data=f"download_allresult_{filename}"))
        
        if len(files) > 10:
            response += f"\n📁 ... and {len(files) - 10} more files"
        
        response += f"\n💾 Total: {len(files)} permanent files"
        
        bot.send_message(call.message.chat.id, response, reply_markup=keyboard)
        bot.answer_callback_query(call.id, f"Found {len(files)} files")

# Work command (Public command - for approved users only)
@bot.message_handler(commands=['work'])
def work_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "User"
    
    # Update username mapping
    if username != "User":
        update_username_mapping(user_id, username)
    
    # Check if user is banned
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    # Check if user is approved
    if not is_user_approved(user_id):
        # Check if pending
        if has_pending_approval(user_id):
            bot.send_message(message.chat.id, 
                           "⏳ Your approval request is pending.\n"
                           "Please wait for admin approval.")
            return
        
        # Show approval request
        keyboard = InlineKeyboardMarkup()
        keyboard.row(InlineKeyboardButton("✅ Apply for Approval", callback_data="apply_approval"))
        
        bot.send_message(message.chat.id,
                        "🔒 Approval Required\n\n"
                        "You need admin approval to use this bot.\n"
                        "Click the button below to apply for approval:",
                        reply_markup=keyboard)
        return
    
    # Check if there are any uploaded files
    files = [f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')]
    if not files:
        bot.send_message(message.chat.id, 
                         "❌ No accounts file found. Please contact admin to upload files.")
        return
    
    # Get the most recent file
    latest_file = max(files, key=lambda f: os.path.getctime(os.path.join(FILES_FOLDER, f)))
    filepath = os.path.join(FILES_FOLDER, latest_file)
    
    # Read all lines
    with open(filepath, 'r', encoding='utf-8') as f:
        all_lines = [line.strip() for line in f if line.strip()]
    
    # Filter out already processed accounts
    unprocessed_lines = []
    for line in all_lines:
        parts = line.split('|')
        if len(parts) >= 2:
            account_username = parts[0].strip()
            if not is_account_processed(account_username):
                unprocessed_lines.append(line)
    
    if not unprocessed_lines:
        bot.send_message(message.chat.id, 
                         "📭 No unprocessed accounts found.\n"
                         "All accounts in the file have been processed.")
        return
    
    # Get user code
    user_code = get_user_code(user_id) or "Unknown"
    
    # Store work session
    work_sessions[user_id] = {
        'filepath': filepath,
        'lines': unprocessed_lines,
        'current_index': 0,
        'processed_count': 0,
        'username': username,
        'user_code': user_code
    }
    
    # Get rules
    rules = get_rules()
    
    # Get current cooldown
    cooldown_time = get_cooldown_time()
    
    # Show instructions with buttons
    instructions = f"""
💼 WORK MODE

👤 Worker: @{username}
🔢 User Code: {user_code}

📋 Rules:
{rules}

📊 Available: {len(unprocessed_lines)} accounts

⏰ Cooldown: {cooldown_time} seconds per account

Ready to start processing?
    """
    
    keyboard = InlineKeyboardMarkup()
    keyboard.row(
        InlineKeyboardButton("🚀 Start Working", callback_data="work_start"),
        InlineKeyboardButton("❌ Cancel", callback_data="work_cancel")
    )
    
    bot.send_message(message.chat.id, instructions, reply_markup=keyboard)

# Handle work callback buttons
@bot.callback_query_handler(func=lambda call: call.data.startswith('work_'))
def handle_work_callback(call):
    user_id = str(call.from_user.id)
    action = call.data.split('_')[1]
    
    if action == "start":
        # Start working - show first account
        if user_id in work_sessions:
            show_next_account(call.message.chat.id, user_id)
            bot.answer_callback_query(call.id, "Starting work...")
        else:
            bot.answer_callback_query(call.id, "❌ Work session not found")
    
    elif action == "cancel":
        # Cancel work session
        if user_id in work_sessions:
            del work_sessions[user_id]
        
        # Clear cooldown timer
        if user_id in cooldown_timers:
            del cooldown_timers[user_id]
        
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text="❌ Work session cancelled."
        )
        bot.answer_callback_query(call.id, "Work cancelled")

# Show next account to process
def show_next_account(chat_id, user_id):
    if user_id not in work_sessions:
        return
    
    session = work_sessions[user_id]
    current_index = session['current_index']
    
    if current_index >= len(session['lines']):
        # All accounts processed
        bot.send_message(chat_id,
                        f"✅ All Accounts Processed!\n\n"
                        f"📊 Statistics:\n"
                        f"- Total processed: {session['processed_count']}\n"
                        f"- Remaining in file: 0")
        
        # Clear work session
        del work_sessions[user_id]
        return
    
    # Get current line
    line = session['lines'][current_index]
    parts = line.split('|')
    
    if len(parts) >= 2:
        username = parts[0].strip()
        password = parts[1].strip()
        full_input = line
        
        # Create a unique ID for this account data
        account_id = str(uuid.uuid4())[:8]  # Short unique ID
        
        # Store the full data in account_data_store
        account_data_store[account_id] = {
            'username': username,
            'password': password,
            'full_input': full_input,
            'user_id': user_id,
            'line_index': current_index,
            'user_code': session['user_code'],
            'start_time': time.time()  # Store when account was shown
        }
        
        # Add UID to background check queue
        add_uid_to_check_queue(username, account_id)
        
        # Create message with copyable format
        message_text = f"""
🔢 Account {current_index + 1} of {len(session['lines'])}

👤 Username:
{username}

🔑 Password:
{password}

Choose an action:
        """
        
        # Get cooldown time
        cooldown_time = get_cooldown_time()
        
        # If cooldown is enabled, show countdown
        if cooldown_time > 0:
            message_text += f"\n⏰ Cooldown: {cooldown_time} seconds (please verify account before submitting)"
        
        # Create buttons with only the account_id in callback_data
        keyboard = InlineKeyboardMarkup()
        keyboard.row(
            InlineKeyboardButton("✅ Confirm", callback_data=f"confirm_{account_id}"),
            InlineKeyboardButton("❌ Suspend", callback_data=f"suspend_{account_id}")
        )
        keyboard.row(
            InlineKeyboardButton("⚠️ Issue", callback_data=f"issue_{account_id}"),
            InlineKeyboardButton("🚫 Cancel Session", callback_data="work_cancel_current")
        )
        
        # Start cooldown for this user
        start_cooldown(user_id)
        
        bot.send_message(chat_id, message_text, reply_markup=keyboard)

# Handle account processing callbacks
@bot.callback_query_handler(func=lambda call: call.data.startswith('confirm_') or 
                     call.data.startswith('suspend_') or call.data.startswith('issue_'))
def handle_account_callback(call):
    user_id = str(call.from_user.id)
    
    if not call.data:
        bot.answer_callback_query(call.id, "❌ Invalid callback data")
        return
    
    parts = call.data.split('_')
    if len(parts) < 2:
        bot.answer_callback_query(call.id, "❌ Invalid callback data")
        return
    
    action = parts[0]  # 'confirm', 'suspend', or 'issue'
    account_id = parts[1]  # The unique identifier
    
    # Check if user is in cooldown
    in_cooldown, remaining = is_user_in_cooldown(user_id)
    if in_cooldown:
        bot.answer_callback_query(call.id, f"⏰ Please wait {int(remaining)} more seconds to submit")
        return
    
    # Process account immediately
    process_account_now(call, account_id, action)

# Process account immediately (without waiting for UID check)
def process_account_now(call, account_id, action):
    user_id = str(call.from_user.id)
    
    # Retrieve the data from account_data_store
    data = account_data_store.get(account_id)
    if not data:
        bot.answer_callback_query(call.id, "❌ Account data not found")
        return
    
    if data['user_id'] != user_id:
        bot.answer_callback_query(call.id, "❌ This account is not assigned to you")
        return
    
    username = data['username']
    password = data['password']
    full_input = data['full_input']
    line_index = data['line_index']
    user_code = data['user_code']
    
    if user_id not in work_sessions:
        bot.answer_callback_query(call.id, "❌ Work session not found")
        return
    
    # Check if account is still available (not processed by someone else)
    if is_account_processed(username):
        bot.answer_callback_query(call.id, "❌ This account was already processed by someone else!")
        
        # Try to send next account
        work_sessions[user_id]['current_index'] += 1
        show_next_account(call.message.chat.id, user_id)
        return
    
    # Check if UID check result is available
    uid_check_result = get_uid_check_result(account_id)
    
    if action == "confirm" and uid_check_result:
        # Check if UID is live
        if uid_check_result.get('is_live'):
            status = "Confirmed"
            final_action = "confirm"
        else:
            status = "c.suspended"
            final_action = "c_suspend"
    else:
        # No UID check result or user clicked suspend/issue
        if action == "suspend":
            status = "Suspended"
            final_action = "suspend"
        elif action == "issue":
            status = "Issue"
            final_action = "issue"
        else:
            status = "Confirmed"
            final_action = "confirm"
    
    # Mark as processed
    mark_account_processed(username)
    
    # Get processor info from session
    session = work_sessions[user_id]
    processor_name = session.get('username', 'User')
    
    # Update user stats
    user_stats = update_user_stats(user_id, processor_name, user_code, final_action)
    
    # Save to Excel with full input (including cookie)
    excel_saved = save_to_excel(full_input, username, password, processor_name, user_code, status)
    
    if not excel_saved:
        print(f"❌ WARNING: Failed to save {username} to Excel")
    
    # Update work session
    work_sessions[user_id]['current_index'] = line_index + 1
    work_sessions[user_id]['processed_count'] += 1
    
    # Update message to show status
    if uid_check_result and action == "confirm":
        live_status = "✅ LIVE" if uid_check_result.get('is_live') else "❌ DEAD"
        new_text = call.message.text + f"\n\n🔍 UID Check: {live_status}\n✅ Status: {status}"
    else:
        new_text = call.message.text + f"\n\n✅ Status: {status}"
    
    try:
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text=new_text
        )
    except:
        pass
    
    # Clean up the stored data
    if account_id in account_data_store:
        del account_data_store[account_id]
    
    bot.answer_callback_query(call.id, f"Marked as {status}")
    
    # Show next account after a short delay
    time.sleep(0.5)
    show_next_account(call.message.chat.id, user_id)

# Handle cancel current session
@bot.callback_query_handler(func=lambda call: call.data == 'work_cancel_current')
def handle_cancel_current(call):
    user_id = str(call.from_user.id)
    
    if user_id in work_sessions:
        del work_sessions[user_id]
    
    # Clean up any account data for this user
    account_ids_to_remove = []
    for account_id, data in account_data_store.items():
        if data['user_id'] == user_id:
            account_ids_to_remove.append(account_id)
    
    for account_id in account_ids_to_remove:
        del account_data_store[account_id]
    
    # Clear cooldown timer
    if user_id in cooldown_timers:
        del cooldown_timers[user_id]
    
    bot.edit_message_text(
        chat_id=call.message.chat.id,
        message_id=call.message.message_id,
        text="❌ Work session cancelled."
    )
    bot.answer_callback_query(call.id, "Session cancelled")

# Stats command (Public command - for approved users only)
@bot.message_handler(commands=['stats'])
def stats_command(message):
    user_id = str(message.from_user.id)
    username = message.from_user.username or "Unknown"
    
    # Update username mapping
    if username != "Unknown":
        update_username_mapping(user_id, username)
    
    # Check if user is banned
    if is_user_banned(user_id):
        bot.send_message(message.chat.id, "❌ You have been banned from using this bot.")
        return
    
    # Check if user is approved
    if not is_user_approved(user_id):
        bot.send_message(message.chat.id, "❌ You need approval to use this bot.")
        return
    
    user_stats = get_user_stats(user_id)
    
    if user_stats:
        total = user_stats.get('total', 0)
        confirmed = user_stats.get('confirmed', 0)
        suspended = user_stats.get('suspended', 0)
        c_suspended = user_stats.get('c_suspended', 0)
        issue = user_stats.get('issue', 0)
        user_code = user_stats.get('user_code', 'Unknown')
        
        # Calculate success rate
        success_rate = 0
        if total > 0:
            success_rate = (confirmed / total) * 100
        
        stats_text = f"""
📊 YOUR STATS

👤 User Info:
🔢 User Code: {user_code}
📛 Username: @{user_stats.get('username', username)}
🆔 User ID: {user_id}

📈 Performance:
✅ Confirmed: {confirmed}
❌ Suspended: {suspended}
🟡 C.Suspended: {c_suspended}
⚠️ Issue: {issue}
📊 Total Processed: {total}

📊 Success Rate: {success_rate:.1f}%
        """
    else:
        stats_text = f"""
📊 YOUR STATS

👤 User Info:
📛 Username: @{username}
🆔 User ID: {user_id}

📈 Performance:
✅ Confirmed: 0
❌ Suspended: 0
🟡 C.Suspended: 0
⚠️ Issue: 0
📊 Total Processed: 0

Note: 
You haven't processed any accounts yet.
Use /work to start processing.
        """
    
    bot.send_message(message.chat.id, stats_text)

# Allstats command (Admin/Subadmin only)
@bot.message_handler(commands=['allstats'])
def allstats_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    users_data = load_json(USERS_FILE)
    users_dict = users_data.get("users", {})
    
    if not users_dict:
        bot.send_message(message.chat.id, "❌ No users found.")
        return
    
    users_list = []
    total_confirmed = 0
    total_suspended = 0
    total_c_suspended = 0
    total_issue = 0
    total_all = 0
    banned_users = []
    pending_count = len(get_pending_approvals())
    
    for uid, stats in users_dict.items():
        username = stats.get('username', 'Unknown')
        user_code = stats.get('user_code', 'Unknown')
        confirmed = stats.get('confirmed', 0)
        suspended = stats.get('suspended', 0)
        c_suspended = stats.get('c_suspended', 0)
        issue = stats.get('issue', 0)
        total = stats.get('total', 0)
        
        is_banned = uid in users_data.get("banned", [])
        status_symbol = "🚫" if is_banned else "✅"
        
        users_list.append(f"{status_symbol} {user_code} (@{username})\n   ✅ {confirmed} | ❌ {suspended} | 🟡 {c_suspended} | ⚠️ {issue} | 📊 {total}")
        
        if is_banned:
            banned_users.append(f"@{username}")
        
        total_confirmed += confirmed
        total_suspended += suspended
        total_c_suspended += c_suspended
        total_issue += issue
        total_all += total
    
    # Get stock information
    unprocessed_count, file_count = count_unprocessed_stock()
    
    # Get current cooldown
    cooldown_time = get_cooldown_time()
    
    summary = f"""
📊 ALL USER STATS

👥 User Overview:
✅ Approved Users: {len(users_dict)}
⏳ Pending Approvals: {pending_count}
✅ Active Users: {len(users_dict) - len(banned_users)}
🚫 Banned Users: {len(banned_users)}

📈 Total Performance:
✅ Total Confirmed: {total_confirmed}
❌ Total Suspended: {total_suspended}
🟡 Total C.Suspended: {total_c_suspended}
⚠️ Total Issue: {total_issue}
📊 Total Processed: {total_all}

📦 Stock Information:
📁 Files: {file_count}
🔢 Unprocessed: {unprocessed_count}

⏰ System Settings:
Cooldown: {cooldown_time} seconds
    """
    
    if banned_users:
        summary += f"\n\n🚫 Banned Users:\n" + "\n".join(banned_users)
    
    # Send summary first
    bot.send_message(message.chat.id, summary)
    
    # Then send individual user stats (split if too long)
    user_stats_text = "📋 Individual User Stats:\n\n"
    for i, user_stat in enumerate(users_list):
        if len(user_stats_text + user_stat + "\n\n") > 4000:  # Telegram message limit
            bot.send_message(message.chat.id, user_stats_text)
            user_stats_text = ""
        user_stats_text += user_stat + "\n\n"
    
    if user_stats_text:
        bot.send_message(message.chat.id, user_stats_text)

# Reset stats command (Admin only)
@bot.message_handler(commands=['resetstats'])
def resetstats_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    # Create confirmation keyboard
    keyboard = InlineKeyboardMarkup()
    keyboard.row(
        InlineKeyboardButton("✅ Yes, Reset All Stats", callback_data="reset_confirm"),
        InlineKeyboardButton("❌ No, Cancel", callback_data="reset_cancel")
    )
    
    bot.send_message(message.chat.id,
                     "⚠️ Reset All User Statistics\n\n"
                     "This will reset ALL user statistics to zero:\n"
                     "- ✅ Confirmed counts\n"
                     "- ❌ Suspended counts\n"
                     "- 🟡 C.Suspended counts\n"
                     "- ⚠️ Issue counts\n"
                     "- 📈 Total processed\n"
                     "- 📊 Excel file will be cleared\n\n"
                     "This action cannot be undone!\n\n"
                     "Are you sure you want to reset all statistics?",
                     reply_markup=keyboard)

# Handle reset callback
@bot.callback_query_handler(func=lambda call: call.data.startswith('reset_'))
def handle_reset_callback(call):
    action = call.data.split('_')[1]
    
    if action == "confirm":
        if reset_all_stats():
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text="✅ All user statistics have been reset to zero AND Excel file has been cleared!"
            )
        else:
            bot.edit_message_text(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                text="❌ Error resetting statistics."
            )
    else:
        bot.edit_message_text(
            chat_id=call.message.chat.id,
            message_id=call.message.message_id,
            text="❌ Statistics reset cancelled."
        )
    
    bot.answer_callback_query(call.id)

# Result command - send Excel file (Admin/Subadmin only)
@bot.message_handler(commands=['result'])
def result_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    if not os.path.exists(EXCEL_FILE):
        bot.send_message(message.chat.id, "❌ No results file found yet.")
        return
    
    try:
        # Check if file is empty or has data
        file_size = os.path.getsize(EXCEL_FILE)
        if file_size < 1024:  # Less than 1KB
            bot.send_message(message.chat.id, "📭 Excel file is empty. No data to show.")
            return
            
        # Count records
        try:
            df = pd.read_excel(EXCEL_FILE)
            record_count = len(df)
        except:
            record_count = 0
        
        # Send the Excel file
        with open(EXCEL_FILE, 'rb') as f:
            bot.send_document(message.chat.id, f, 
                            caption=f"📊 Results Excel File\n\n"
                                   f"📄 Current working file\n"
                                   f"📊 Records: {record_count} accounts\n"
                                   f"✅ Confirmed: Green background\n"
                                   f"❌ Suspended: Red background\n"
                                   f"🟡 C.Suspended: Yellow background\n"
                                   f"⚠️ Issue: Purple background\n"
                                   f"📋 Full cookies in Input column\n"
                                   f"👤 User Code column added")
    except Exception as e:
        bot.send_message(message.chat.id, f"❌ Error sending file: {str(e)}")

# Broadcast command (Admin/Subadmin only)
@bot.message_handler(commands=['broadcast'])
def broadcast_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    text = message.text.replace('/broadcast', '').strip()
    if not text:
        bot.send_message(message.chat.id, 
                        "📢 Broadcast Message\n\n"
                        "Usage:\n"
                        "/broadcast your message here\n\n"
                        "Example:\n"
                        "/broadcast Server maintenance at 10 PM")
        return
    
    users_data = load_json(USERS_FILE)
    user_ids = list(users_data.get("users", {}).keys())
    
    success = 0
    failed = 0
    
    bot.send_message(message.chat.id, f"📢 Broadcasting to {len(user_ids)} users...")
    
    for uid in user_ids:
        try:
            bot.send_message(uid, f"📢 Announcement:\n\n{text}")
            success += 1
        except:
            failed += 1
    
    bot.send_message(message.chat.id, 
                     f"✅ Broadcast complete!\n"
                     f"✓ Sent to: {success} users\n"
                     f"✗ Failed: {failed}")

# Change password command (Admin only)
@bot.message_handler(commands=['changepassword'])
def changepassword_command(message):
    user_id = str(message.from_user.id)
    
    if not is_admin(user_id):
        bot.send_message(message.chat.id, "❌ This command is for main admin only.")
        return
    
    new_password = message.text.replace('/changepassword', '').strip()
    if not new_password:
        bot.send_message(message.chat.id, 
                        "🔐 Change Admin Password\n\n"
                        "Usage:\n"
                        "/changepassword new_password\n\n"
                        "Example:\n"
                        "/changepassword MyNewPass123")
        return
    
    if len(new_password) < 1:
        bot.send_message(message.chat.id, "❌ Password must be at least 1 character long.")
        return
    
    if update_admin_password(new_password):
        bot.send_message(message.chat.id, f"✅ Admin password has been changed to: {new_password}")
    else:
        bot.send_message(message.chat.id, "❌ Error changing password.")

# Delete all files command (Admin/Subadmin only)
@bot.message_handler(commands=['deleteall'])
def deleteall_command(message):
    user_id = str(message.from_user.id)
    
    if not (is_admin(user_id) or is_subadmin(user_id) or subadmin_sessions.get(user_id)):
        bot.send_message(message.chat.id, "❌ This command is for admins only.")
        return
    
    try:
        # Count files before deletion
        file_count = 0
        if os.path.exists(FILES_FOLDER):
            file_count = len([f for f in os.listdir(FILES_FOLDER) if f.endswith('.txt')])
        
        # Delete all files in uploaded_files folder
        if os.path.exists(FILES_FOLDER):
            shutil.rmtree(FILES_FOLDER)
            os.makedirs(FILES_FOLDER, exist_ok=True)
        
        # Clear processed accounts
        with open(PROCESSED_ACCOUNTS_FILE, 'w') as f:
            json.dump({"processed": []}, f, indent=4)
        
        # Clear work sessions
        work_sessions.clear()
        account_data_store.clear()
        
        # Clear cooldown timers
        cooldown_timers.clear()
        
        bot.send_message(message.chat.id, f"✅ Successfully deleted {file_count} uploaded files and cleared processed accounts list.")
        
    except Exception as e:
        bot.send_message(message.chat.id, f"❌ Error deleting files: {str(e)}")

# Main function with webhook fix
if __name__ == "__main__":
    print("🚀 Bot is starting...")
    print(f"🔐 Default admin password: {get_admin_password()}")
    print(f"👑 Admin username: {ADMIN_USERNAME}")
    init_files()
    print("📁 Data files initialized")
    print("📂 Folders created")
    print(f"📊 Loaded {len(username_to_id)} username mappings")
    print("🎨 Excel styling initialized")
    print("📋 Rules system initialized")
    print("👥 Approval system initialized")
    print("🔍 Background UID checker started")
    print("👨‍💼 Sub-admin system initialized")
    print("💾 All results folder created")
    print(f"⏰ Cooldown system initialized: {get_cooldown_time()} seconds")
    
    # Test Excel file
    if os.path.exists(EXCEL_FILE):
        print(f"📊 Excel file exists: {EXCEL_FILE} ({os.path.getsize(EXCEL_FILE)} bytes)")
    else:
        print("❌ Excel file not created!")
    
    # FIX: Delete webhook before starting polling
    print("🔄 Deleting any existing webhook...")
    try:
        bot.delete_webhook()
        print("✅ Webhook deleted successfully")
        time.sleep(1)  # Wait a bit
    except Exception as e:
        print(f"⚠️ Could not delete webhook: {e}")
    
    print("🤖 Bot is running...")
    
    # Start bot polling with error handling
    while True:
        try:
            bot.polling(none_stop=True, interval=2, timeout=30)
        except Exception as e:
            print(f"❌ Bot error: {e}")
            print("🔄 Restarting bot in 10 seconds...")
            time.sleep(10)
