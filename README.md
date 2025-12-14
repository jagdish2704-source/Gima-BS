# TB to Balance Sheet Automation App

## Overview
This is a Streamlit application that automates the conversion of Trial Balances and maps them to Balance Sheets. It includes a user authentication system, an admin panel for user management, and audit logging.

## Prerequisites
- Python 3.8+
- pip

## Installation

1. Install the required dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Setup (First Run)
To create the initial **Admin** user, you must set environment variables before running the app for the first time.

**Windows (PowerShell):**
```powershell
$env:ADMIN_USER="admin"
$env:ADMIN_PASS="your_secure_password"
streamlit run app.py
```

**Windows (CMD):**
```cmd
set ADMIN_USER=admin
set ADMIN_PASS=your_secure_password
streamlit run app.py
```

Once the admin is created in the database (`users.db`), you do not need to set these variables again.

## Running the App
```bash
streamlit run app.py
```

## Deployment Notes (Streamlit Cloud)
If deploying to Streamlit Cloud:
1. Push this repository to GitHub.
2. Connect your GitHub repository to Streamlit Cloud.
3. **Important**: The SQLite database (`users.db`) will be reset every time the app restarts or redeploys on Streamlit Cloud. For persistent data in production, reliable external storage (like AWS RDS, Google Firestore, or Streamlit Secrets for simple credentials) is recommended instead of a local file-based DB.

