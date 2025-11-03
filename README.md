# KAMPALA UNIVERSITY TRANSPORT MANAGEMENT SYSTEM
## MASAKA CAMPUS

A comprehensive web application to manage transport allowance/payments for lecturers with detailed lecturer profiles, department tracking, and financial reporting.

## ✨ Key Features

✅ **Login System** - Secure authentication to prevent unauthorized access  
✅ **PDF Reports** - Generate professional PDF reports with preview option  
✅ **Button-Style Menu** - Easy navigation with clear button menu (not dropdown!)  
✅ **Detailed Lecturer Management** - Store Name, Contact, and Department for each lecturer  
✅ **Four Departments Supported** - Computer Science, Education, SWASA, Business  
✅ **Quick Lecturer Selection** - Select from saved lecturers when creating payments  
✅ **Payment Tracking** - Record transport payments with amount, date, method, and status  
✅ **Individual Reports** - Generate detailed financial reports for each lecturer  
✅ **Statistics Dashboard** - View payment summaries, totals, and visual charts  
✅ **Excel & PDF Export** - Download payment records as Excel or professional PDF reports  
✅ **Auto-save** - All data automatically saved to Excel files  
✅ **Configurable** - Set default payment amounts for each transport type  

## 📋 Installation

### Step 1: Install Python
Make sure you have Python 3.7 or higher installed. Download from [python.org](https://www.python.org/downloads/).

### Step 2: Install Required Packages
Open Command Prompt or PowerShell, navigate to the `transport` folder, and run:

```bash
cd C:\Users\k\transport
pip install -r requirements.txt
```

This installs:
- **Streamlit** - Web application framework
- **Pandas** - Data management
- **OpenPyXL** - Excel file handling

## 🚀 How to Run

1. Open Command Prompt or PowerShell
2. Navigate to the transport folder:
```bash
cd C:\Users\k\transport
```

3. Run the application:
```bash
streamlit run transport_manager.py
```

4. Your web browser will automatically open with the application
5. If it doesn't open automatically, copy the URL from terminal (usually `http://localhost:8501`)

## 📖 How to Use

### 0. Login (REQUIRED)

**First Time Login:**
- Username: `admin`
- Password: `admin123`

**Steps:**
1. Open the application
2. Enter username and password
3. Click "Login"
4. You're in!

**Logout:**
- Scroll to bottom of sidebar
- Click "🚪 Logout" button

**Important:** Change the default password after first login! See LOGIN_GUIDE.txt for details.

### 1. Manage Lecturers (START HERE!)

**First Time Setup:**
1. Click **"👥 Manage Lecturers"** button in the sidebar
2. Add each lecturer with their details:
   - **Name** (e.g., Dr. John Smith)
   - **Contact** (phone or email)
   - **Department** (Computer Science / Education / SWASA / Business)
3. Click **"Add Lecturer"**

**Bulk Add Multiple Lecturers:**
1. Expand the "Bulk Add Multiple Lecturers" section
2. Enter one lecturer per line in format: `Name | Contact | Department`
3. Example:
```
Dr. Jane Smith | +254 712 345 678 | Computer Science
Prof. John Doe | john@university.edu | Education
Dr. Mary Johnson | +254 722 111 222 | SWASA
```
4. Click "Add All Lecturers"

**Edit or Delete Lecturers:**
- Filter by department to view specific lecturers
- Select a lecturer to edit their contact or department
- Select a lecturer to delete them from the system
- Download the complete lecturers list as Excel

### 2. Record New Payment

1. Click **"📝 New Payment"** button
2. Choose option:
   - **Select Existing Lecturer** - Pick from your saved list (shows department and contact)
   - **Enter New Lecturer** - Type a new name
3. Fill in payment details:
   - Payment Date
   - Transport Type (Weekend / Regular / In-Service)
   - Amount (auto-filled from settings)
   - Payment Method (Cash / Bank Transfer / Cheque / Mobile Money)
   - Payment Status (Pending / Paid / Approved / Processing)
4. Add optional notes
5. Click **"Submit Payment"**

### 3. View All Payments

1. Click **"📋 View All Payments"** button
2. See summary metrics: Total Payments, Total Amount, Average, Paid Count
3. Use filters:
   - Filter by Transport Type
   - Filter by Lecturer
   - Filter by Payment Status
   - Search any field
4. Download filtered data as Excel
5. Update payment status or delete payments

### 4. Individual Reports

1. Click **"👤 Individual Reports"** button
2. Select a lecturer from dropdown
3. View their complete profile:
   - Department and contact information
   - Total payments and amount
   - Breakdown by transport type
   - Payment status breakdown
   - Complete payment history
4. Download reports in multiple formats:
   - **📥 Download Excel** - Spreadsheet format for data analysis
   - **📄 Download PDF** - Professional report for printing/sharing
   - **👁️ Preview PDF** - See what the PDF will contain before downloading

**PDF Report Features:**
- University-branded header
- Professional formatting
- Summary statistics table
- Complete payment details
- Ready for printing or email

### 5. Statistics

1. Click **"📊 Statistics"** button
2. View comprehensive analytics:
   - Total payments and amounts
   - Charts by transport type
   - Charts by payment status
   - Top 10 lecturers by amount
   - Top 10 lecturers by payment count
   - Recent payment activity (last 10)

### 6. Settings

1. Click **"⚙️ Settings"** button
2. Set default amounts for:
   - Weekend Transport
   - Regular Transport
   - In-Service Transport
3. Set currency code (USD, KSH, EUR, GBP, etc.)
4. Click "Save Settings"

## 💾 Data Storage

All data is stored in Excel files in the `C:\Users\k\transport` folder:

- **`transport_payments.xlsx`** - All payment records
- **`lecturers.xlsx`** - Lecturer details (Name, Contact, Department)
- **`transport_settings.xlsx`** - Your configured defaults

All files:
- Created automatically on first use
- Updated in real-time
- Can be opened directly in Excel
- **Backup regularly** to prevent data loss

## 🎯 Typical Workflow

1. **Initial Setup:**
   - Add all your lecturers in "Manage Lecturers" with their departments
   - Set default payment amounts in "Settings"

2. **Daily Use:**
   - Click "New Payment"
   - Select lecturer from dropdown (see their dept & contact)
   - Amount auto-fills based on transport type
   - Submit payment

3. **Monitoring:**
   - Use "View All Payments" to see pending payments
   - Update status to "Paid" when processed
   - Filter by department or lecturer as needed

4. **Reporting:**
   - Generate individual reports for specific lecturers
   - View statistics for overall summaries
   - Download Excel files for accounting/audits

## 📊 Departments Supported

- **Computer Science**
- **Education**
- **SWASA**
- **Business**

## 💡 Tips

- **Add all lecturers first** in "Manage Lecturers" for fastest data entry
- Use bulk add feature to quickly import multiple lecturers
- Filter lecturers by department to manage each department separately
- Set default amounts in Settings to avoid retyping amounts
- Use payment status to track which payments are pending
- Download regular backups of the Excel files
- Keep contact information updated in lecturer profiles
- Use the search feature to quickly find specific payments

## 🔧 Troubleshooting

**Problem:** Application won't start  
**Solution:** Make sure you installed requirements: `pip install -r requirements.txt`

**Problem:** Can't see my data  
**Solution:** Make sure you're in the correct folder: `C:\Users\k\transport`

**Problem:** Excel file error  
**Solution:** Close any Excel files that are open (files may be locked)

**Problem:** Lecturers not showing in dropdown  
**Solution:** Go to "Manage Lecturers" and add lecturers first

**Problem:** Menu buttons not working  
**Solution:** Click directly on the button text, refresh the page (F5)

## 📱 System Requirements

- Windows 10/11 (or Mac/Linux)
- Python 3.7 or higher
- 100 MB free disk space
- Web browser (Chrome, Firefox, Edge, etc.)

## 🔐 Data Security

- All data stored locally on your computer
- No internet connection required (works offline)
- No data sent to external servers
- Backup Excel files regularly to prevent data loss

## 📞 Support

For issues or questions, check the error messages in the terminal/command prompt window where you ran the streamlit command.

---

**Version:** 2.0  
**Last Updated:** 2025
