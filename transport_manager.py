import streamlit as st
import pandas as pd
from datetime import datetime
import os
from io import BytesIO
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
import hashlib

# File to store data
DATA_FILE = "transport_payments.xlsx"
LECTURERS_FILE = "lecturers.xlsx"
USERS_FILE = "users.xlsx"

# Authentication Functions
def hash_password(password):
    """Hash password using SHA256"""
    return hashlib.sha256(password.encode()).hexdigest()

def initialize_users_file():
    """Initialize users file with default admin account"""
    if not os.path.exists(USERS_FILE):
        # Default admin credentials: username=admin, password=admin123
        df = pd.DataFrame({
            'Username': ['admin'],
            'Password': [hash_password('admin123')],
            'Full Name': ['Administrator'],
            'Role': ['Admin']
        })
        df.to_excel(USERS_FILE, index=False)

def verify_user(username, password):
    """Verify user credentials"""
    if not os.path.exists(USERS_FILE):
        initialize_users_file()
    
    df = pd.read_excel(USERS_FILE)
    user = df[df['Username'] == username]
    
    if not user.empty:
        stored_password = user.iloc[0]['Password']
        if stored_password == hash_password(password):
            return {
                'username': username,
                'full_name': user.iloc[0]['Full Name'],
                'role': user.iloc[0]['Role']
            }
    return None

def add_user(username, password, full_name, role='User'):
    """Add a new user"""
    df = pd.read_excel(USERS_FILE) if os.path.exists(USERS_FILE) else pd.DataFrame(columns=['Username', 'Password', 'Full Name', 'Role'])
    
    if username in df['Username'].values:
        return False
    
    new_user = pd.DataFrame({
        'Username': [username],
        'Password': [hash_password(password)],
        'Full Name': [full_name],
        'Role': [role]
    })
    
    df = pd.concat([df, new_user], ignore_index=True)
    df.to_excel(USERS_FILE, index=False)
    return True

def show_login_page():
    """Display login page"""
    st.markdown("<h1 style='text-align: center;'>🎓 KAMPALA UNIVERSITY</h1>", unsafe_allow_html=True)
    st.markdown("<h2 style='text-align: center;'>TRANSPORT MANAGEMENT SYSTEM</h2>", unsafe_allow_html=True)
    st.markdown("<h3 style='text-align: center;'>MASAKA CAMPUS</h3>", unsafe_allow_html=True)
    st.markdown("---")
    
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        st.subheader("🔐 Login")
        
        with st.form("login_form"):
            username = st.text_input("Username", placeholder="Enter your username")
            password = st.text_input("Password", type="password", placeholder="Enter your password")
            submit = st.form_submit_button("Login", use_container_width=True, type="primary")
            
            if submit:
                if username and password:
                    user = verify_user(username, password)
                    if user:
                        st.session_state.logged_in = True
                        st.session_state.user = user
                        st.success(f"Welcome, {user['full_name']}!")
                        st.rerun()
                    else:
                        st.error("❌ Invalid username or password")
                else:
                    st.warning("Please enter both username and password")
        
        st.info("**Default Login:**\n\nUsername: `admin`\n\nPassword: `admin123`")

# Initialize the Excel file if it doesn't exist
def initialize_data_file():
    if not os.path.exists(DATA_FILE):
        df = pd.DataFrame(columns=[
            'Payment ID', 'Lecturer Name', 'Date', 'Transport Type', 
            'Course Units', 'Amount', 'Payment Method', 'Payment Status', 'Notes'
        ])
        df.to_excel(DATA_FILE, index=False)
    else:
        # Migrate existing data to include Course Units column if missing
        df = pd.read_excel(DATA_FILE)
        if 'Course Units' not in df.columns:
            df['Course Units'] = ''
            df.to_excel(DATA_FILE, index=False)

# Initialize lecturers file with new structure
def initialize_lecturers_file():
    if not os.path.exists(LECTURERS_FILE):
        df = pd.DataFrame(columns=['Lecturer Name', 'Contact', 'Department'])
        df.to_excel(LECTURERS_FILE, index=False)
    else:
        # Migrate old file format if needed
        df = pd.read_excel(LECTURERS_FILE)
        # Check if Contact and Department columns exist
        if 'Contact' not in df.columns:
            df['Contact'] = ''
        if 'Department' not in df.columns:
            df['Department'] = 'Computer Science'
        # Save updated structure
        df.to_excel(LECTURERS_FILE, index=False)

# Load lecturer data
def load_lecturers():
    if os.path.exists(LECTURERS_FILE):
        df = pd.read_excel(LECTURERS_FILE)
        # Ensure required columns exist
        if 'Contact' not in df.columns:
            df['Contact'] = ''
        if 'Department' not in df.columns:
            df['Department'] = 'Computer Science'
        return df
    return pd.DataFrame(columns=['Lecturer Name', 'Contact', 'Department'])

# Get lecturer names only
def get_lecturer_names():
    df = load_lecturers()
    return sorted(df['Lecturer Name'].dropna().unique().tolist())

# Save lecturer
def save_lecturer(name, contact, department):
    df = load_lecturers()
    # Check if lecturer already exists
    if name in df['Lecturer Name'].values:
        # Update existing lecturer
        df.loc[df['Lecturer Name'] == name, 'Contact'] = contact
        df.loc[df['Lecturer Name'] == name, 'Department'] = department
    else:
        # Add new lecturer
        new_row = pd.DataFrame({
            'Lecturer Name': [name],
            'Contact': [contact],
            'Department': [department]
        })
        df = pd.concat([df, new_row], ignore_index=True)
    df.to_excel(LECTURERS_FILE, index=False)

# Delete lecturer
def delete_lecturer(name):
    df = load_lecturers()
    df = df[df['Lecturer Name'] != name]
    df.to_excel(LECTURERS_FILE, index=False)

# Get lecturer details
def get_lecturer_details(name):
    df = load_lecturers()
    lecturer = df[df['Lecturer Name'] == name]
    if not lecturer.empty:
        # Safely get contact and department with defaults
        contact = lecturer.iloc[0].get('Contact', '') if 'Contact' in lecturer.columns else ''
        department = lecturer.iloc[0].get('Department', 'Not Set') if 'Department' in lecturer.columns else 'Not Set'
        return {
            'contact': contact if pd.notna(contact) else 'Not Set',
            'department': department if pd.notna(department) else 'Not Set'
        }
    return None

# Load data from Excel
def load_data():
    if os.path.exists(DATA_FILE):
        df = pd.read_excel(DATA_FILE)
        # Ensure Amount column is numeric
        if 'Amount' in df.columns:
            df['Amount'] = pd.to_numeric(df['Amount'], errors='coerce')
        return df
    return pd.DataFrame(columns=[
        'Payment ID', 'Lecturer Name', 'Date', 'Transport Type', 
        'Course Units', 'Amount', 'Payment Method', 'Payment Status', 'Notes'
    ])

# Save data to Excel
def save_data(df):
    df.to_excel(DATA_FILE, index=False)

# Generate payment ID
def generate_payment_id():
    df = load_data()
    if len(df) == 0:
        return "TP001"
    else:
        last_id = df['Payment ID'].iloc[-1]
        num = int(last_id[2:]) + 1
        return f"TP{num:03d}"

# Main app
def main():
    st.set_page_config(page_title="Kampala University Transport - Masaka Campus", layout="wide", initial_sidebar_state="expanded")
    
    # Initialize users file
    initialize_users_file()
    
    # Check if user is logged in
    if 'logged_in' not in st.session_state:
        st.session_state.logged_in = False
    
    if not st.session_state.logged_in:
        show_login_page()
        return
    
    # Add custom CSS for uniform sizing
    st.markdown("""
        <style>
        /* Make all buttons uniform size */
        .stButton button {
            height: 3em;
            font-size: 0.95rem;
            padding: 0.5rem 1rem;
        }
        
        /* Make form submit buttons more prominent but not too big */
        .stForm button[type="submit"] {
            height: 3em;
            font-size: 1rem;
            font-weight: 600;
        }
        
        /* Uniform text input height */
        .stTextInput input, .stSelectbox select, .stNumberInput input {
            height: 2.8em;
            font-size: 0.95rem;
        }
        
        /* Uniform text area */
        .stTextArea textarea {
            font-size: 0.95rem;
        }
        
        /* Make metrics more compact and uniform */
        [data-testid="stMetricValue"] {
            font-size: 1.1rem !important;
            font-weight: 600;
        }
        
        [data-testid="stMetricLabel"] {
            font-size: 0.85rem !important;
            font-weight: 500;
        }
        
        /* Ensure metric container is compact */
        [data-testid="stMetric"] {
            padding: 0.5rem 1rem;
        }
        
        /* Uniform dataframe size */
        .stDataFrame {
            font-size: 0.9rem;
        }
        
        /* Compact headers */
        h1 {
            font-size: 1.8rem;
            padding-bottom: 0rem;
            margin-bottom: 0rem;
            margin-top: 0rem;
        }
        
        h2 {
            font-size: 1.5rem;
            padding-bottom: 0.5rem;
        }
        
        h3 {
            font-size: 1.1rem;
            padding-top: 0rem;
            margin-top: 0rem;
        }
        
        /* Sidebar styling - align with title */
        [data-testid="stSidebar"] {
            padding-top: 0rem !important;
        }
        
        [data-testid="stSidebar"] > div:first-child {
            padding-top: 0rem !important;
            margin-top: 0rem !important;
        }
        
        /* Remove space from sidebar menu title */
        [data-testid="stSidebar"] h2 {
            margin-top: 0rem !important;
            padding-top: 0.5rem !important;
        }
        
        /* Compact sidebar metrics - minimal spacing */
        [data-testid="stSidebar"] [data-testid="stMetric"] {
            padding: 0.1rem 0.5rem !important;
            margin-bottom: 0rem !important;
            gap: 0rem !important;
        }
        
        [data-testid="stSidebar"] [data-testid="stMetricValue"] {
            font-size: 0.95rem !important;
            line-height: 1.0 !important;
            margin-top: 0rem !important;
            padding-top: 0rem !important;
        }
        
        [data-testid="stSidebar"] [data-testid="stMetricLabel"] {
            font-size: 0.75rem !important;
            line-height: 1.0 !important;
            margin-bottom: 0.1rem !important;
            padding-bottom: 0rem !important;
        }
        
        /* Reduce spacing between sidebar elements */
        [data-testid="stSidebar"] .element-container {
            margin-bottom: 0.1rem !important;
        }
        
        /* Compact sidebar subheader */
        [data-testid="stSidebar"] h3 {
            margin-top: 0.5rem !important;
            margin-bottom: 0.25rem !important;
            padding: 0rem !important;
        }
        
        /* Compact spacing - remove extra top space */
        .block-container {
            padding-top: 1rem !important;
            padding-bottom: 1rem;
            max-width: 100%;
        }
        
        /* Remove Streamlit default header space */
        header[data-testid="stHeader"] {
            height: 0rem;
        }
        
        /* Reduce top margin */
        .main .block-container {
            padding-top: 0.5rem !important;
        }
        
        /* Uniform radio buttons */
        .stRadio > div {
            font-size: 0.95rem;
        }
        
        /* Info boxes more compact */
        .stAlert {
            font-size: 0.9rem;
            padding: 0.75rem 1rem;
        }
        </style>
    """, unsafe_allow_html=True)
    
    # Initialize data files
    initialize_data_file()
    initialize_lecturers_file()
    
    st.title("🎓 KAMPALA UNIVERSITY TRANSPORT MANAGEMENT SYSTEM")
    st.markdown("### MASAKA CAMPUS")
    st.markdown("---")
    
    # Sidebar with button-style menu
    st.sidebar.markdown("## 📋 Menu")
    st.sidebar.markdown("---")
    
    # Initialize session state for menu selection
    if 'menu' not in st.session_state:
        st.session_state.menu = "New Payment"
    
    # Create button-style menu
    if st.sidebar.button("📝 New Payment", use_container_width=True, type="primary" if st.session_state.menu == "New Payment" else "secondary"):
        st.session_state.menu = "New Payment"
    
    if st.sidebar.button("📋 View All Payments", use_container_width=True, type="primary" if st.session_state.menu == "View All Payments" else "secondary"):
        st.session_state.menu = "View All Payments"
    
    if st.sidebar.button("👤 Individual Reports", use_container_width=True, type="primary" if st.session_state.menu == "Individual Reports" else "secondary"):
        st.session_state.menu = "Individual Reports"
    
    if st.sidebar.button("📊 Statistics", use_container_width=True, type="primary" if st.session_state.menu == "Statistics" else "secondary"):
        st.session_state.menu = "Statistics"
    
    if st.sidebar.button("👥 Manage Lecturers", use_container_width=True, type="primary" if st.session_state.menu == "Manage Lecturers" else "secondary"):
        st.session_state.menu = "Manage Lecturers"
    
    if st.sidebar.button("⚙️ Settings", use_container_width=True, type="primary" if st.session_state.menu == "Settings" else "secondary"):
        st.session_state.menu = "Settings"
    
    st.sidebar.markdown("---")
    
    # Display quick stats in sidebar
    df = load_data()
    lecturers_df = load_lecturers()
    settings = load_settings()
    currency = settings.get('Currency', 'USD')
    
    st.sidebar.subheader("📈 Quick Stats")
    st.sidebar.metric("Total Lecturers", len(lecturers_df))
    st.sidebar.metric("Total Payments", len(df))
    if len(df) > 0:
        st.sidebar.metric("Total Amount", f"{currency} {df['Amount'].sum():,.2f}")
    
    st.sidebar.markdown("---")
    
    # User info and logout
    st.sidebar.write(f"👤 **{st.session_state.user['full_name']}**")
    st.sidebar.caption(f"Role: {st.session_state.user['role']}")
    
    if st.sidebar.button("🚪 Logout", use_container_width=True, type="secondary"):
        st.session_state.logged_in = False
        st.session_state.user = None
        st.rerun()
    
    # Route to selected page
    if st.session_state.menu == "New Payment":
        new_payment_page()
    elif st.session_state.menu == "View All Payments":
        view_payments_page()
    elif st.session_state.menu == "Individual Reports":
        individual_reports_page()
    elif st.session_state.menu == "Statistics":
        statistics_page()
    elif st.session_state.menu == "Manage Lecturers":
        manage_lecturers_page()
    elif st.session_state.menu == "Settings":
        settings_page()

def new_payment_page():
    st.header("📝 New Transport Payment")
    
    # Load settings
    settings = load_settings()
    lecturer_names = get_lecturer_names()
    rate_per_unit = settings.get('Rate Per Course Unit', 100.0)
    
    with st.form("payment_form"):
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("Lecturer Information")
            
            # Choose between existing or new lecturer
            lecturer_option = st.radio(
                "Select Option",
                ["Select Existing Lecturer", "Enter New Lecturer"],
                horizontal=True
            )
            
            if lecturer_option == "Select Existing Lecturer":
                if lecturer_names:
                    lecturer_name = st.selectbox("Lecturer Name *", lecturer_names)
                    
                    # Show lecturer details
                    details = get_lecturer_details(lecturer_name)
                    if details:
                        st.info(f"**Department:** {details['department']}  \n**Contact:** {details['contact']}")
                else:
                    st.warning("No lecturers saved yet. Please select 'Enter New Lecturer' or go to 'Manage Lecturers' menu.")
                    lecturer_name = st.text_input("Lecturer Name *", placeholder="e.g., Dr. John Smith")
            else:
                lecturer_name = st.text_input("Lecturer Name *", placeholder="e.g., Dr. John Smith")
                st.info("💡 Tip: Add lecturer details in 'Manage Lecturers' menu for future reference")
            
            date = st.date_input("Payment Date *")
            transport_type = st.selectbox(
                "Transport Type *",
                ["Weekend", "Regular", "In-Service"]
            )
            
            st.divider()
            st.subheader("💼 Course Units & Payment Calculation")
            
            # Course units input
            use_course_units = st.checkbox("Calculate Amount from Course Units", value=False)
            
            course_units = None
            calculated_amount = 0.0
            units_breakdown = ""
            
            if use_course_units:
                course_units = st.number_input(
                    "Number of Course Units *", 
                    min_value=0.0, 
                    value=0.0,
                    step=0.5,
                    format="%.1f",
                    help="Enter total units taught by the lecturer"
                )
                if course_units > 0:
                    first_unit_price = float(settings.get('First Unit Price', 350000.0))
                    additional_unit_price = float(settings.get('Additional Unit Price', 150000.0))
                    transport_amount = float(settings.get(transport_type, 0.0))
                    
                    # Calculate: 1st unit at first_unit_price, remaining units at additional_unit_price
                    if course_units >= 1:
                        first_unit_total = 1 * first_unit_price
                        remaining_units = max(0, course_units - 1)
                        remaining_units_total = remaining_units * additional_unit_price
                        gross_total = first_unit_total + remaining_units_total
                        
                        # Deduct transport from total
                        net_amount = gross_total - transport_amount
                        
                        # Create breakdown
                        units_breakdown = f"**Calculation Breakdown:**\n"
                        units_breakdown += f"- 1st unit: {settings.get('Currency', 'USD')} {first_unit_price:,.0f}\n"
                        if remaining_units > 0:
                            units_breakdown += f"- {remaining_units:.1f} additional unit(s) × {settings.get('Currency', 'USD')} {additional_unit_price:,.0f} = {settings.get('Currency', 'USD')} {remaining_units_total:,.0f}\n"
                        units_breakdown += f"- **Gross Total:** {settings.get('Currency', 'USD')} {gross_total:,.0f}\n"
                        units_breakdown += f"- Transport ({transport_type}): -{settings.get('Currency', 'USD')} {transport_amount:,.0f}\n"
                        units_breakdown += f"- **Net Amount (Payment):** {settings.get('Currency', 'USD')} {net_amount:,.0f}"
                        
                        calculated_amount = max(0, net_amount)  # Ensure non-negative
                        st.success(units_breakdown.replace('\n', '  \n'))
            
            # Amount input (pre-filled if calculated from units, otherwise default)
            if use_course_units and course_units and course_units > 0:
                default_amount = calculated_amount
            else:
                default_amount = settings.get(transport_type, 0.0)
            
            amount = st.number_input(
                "Amount *", 
                min_value=0.0, 
                value=float(default_amount),
                step=10.0,
                format="%.2f",
                disabled=(use_course_units and course_units and course_units > 0),
                help="Auto-calculated if course units are provided (Total units money - Transport)"
            )
        
        with col2:
            st.subheader("Payment Details")
            payment_method = st.selectbox(
                "Payment Method *",
                ["Cash", "Bank Transfer", "Cheque", "Mobile Money"]
            )
            payment_status = st.selectbox(
                "Payment Status *",
                ["Pending", "Paid", "Approved", "Processing"]
            )
            currency = st.text_input("Currency", value=settings.get('Currency', 'USD'))
            notes = st.text_area("Additional Notes", placeholder="Any special notes or comments")
        
        submitted = st.form_submit_button("💾 Submit Payment", type="primary", use_container_width=True)
        
        if submitted:
            if lecturer_name and amount > 0:
                # Validate course units if enabled
                if use_course_units and (not course_units or course_units <= 0):
                    st.error("Please enter a valid number of course units (greater than 0)")
                else:
                    df = load_data()
                    payment_id = generate_payment_id()
                    
                    new_payment = {
                        'Payment ID': payment_id,
                        'Lecturer Name': lecturer_name,
                        'Date': date.strftime('%Y-%m-%d'),
                        'Transport Type': transport_type,
                        'Course Units': course_units if use_course_units and course_units else '',
                        'Amount': amount,
                        'Payment Method': payment_method,
                        'Payment Status': payment_status,
                        'Notes': notes
                    }
                    
                    df = pd.concat([df, pd.DataFrame([new_payment])], ignore_index=True)
                    save_data(df)
                    
                    st.success(f"✅ Payment recorded successfully! Payment ID: {payment_id}")
                    payment_info = f"**Payment Amount:** {currency} {amount:,.2f}"
                    if use_course_units and course_units:
                        first_unit_price = float(settings.get('First Unit Price', 350000.0))
                        additional_unit_price = float(settings.get('Additional Unit Price', 150000.0))
                        transport_amount = float(settings.get(transport_type, 0.0))
                        remaining_units = max(0, course_units - 1)
                        gross_total = first_unit_price + (remaining_units * additional_unit_price)
                        payment_info += f"\n\n**Breakdown:**\n"
                        payment_info += f"- {course_units} units: {currency} {gross_total:,.0f}\n"
                        payment_info += f"- Transport ({transport_type}): -{currency} {transport_amount:,.0f}\n"
                        payment_info += f"- **Net Payment:** {currency} {amount:,.0f}"
                    st.info(payment_info)
            else:
                st.error("Please fill in all required fields marked with *")

def view_payments_page():
    st.header("📋 All Transport Payments")
    
    df = load_data()
    settings = load_settings()
    currency = settings.get('Currency', 'USD')
    
    if len(df) == 0:
        st.info("No payments recorded yet. Create your first payment!")
    else:
        # Filter options
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            transport_filter = st.multiselect(
                "Filter by Transport Type",
                options=["Weekend", "Regular", "In-Service"],
                default=["Weekend", "Regular", "In-Service"]
            )
        
        with col2:
            lecturer_filter = st.multiselect(
                "Filter by Lecturer",
                options=sorted(df['Lecturer Name'].unique().tolist())
            )
        
        with col3:
            status_filter = st.multiselect(
                "Filter by Status",
                options=df['Payment Status'].unique().tolist()
            )
        
        with col4:
            search = st.text_input("Search", placeholder="Search any field...")
        
        # Apply filters
        filtered_df = df.copy()
        
        if transport_filter:
            filtered_df = filtered_df[filtered_df['Transport Type'].isin(transport_filter)]
        
        if lecturer_filter:
            filtered_df = filtered_df[filtered_df['Lecturer Name'].isin(lecturer_filter)]
        
        if status_filter:
            filtered_df = filtered_df[filtered_df['Payment Status'].isin(status_filter)]
        
        if search:
            mask = filtered_df.astype(str).apply(lambda x: x.str.contains(search, case=False)).any(axis=1)
            filtered_df = filtered_df[mask]
        
        # Display summary metrics
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("Total Payments", len(filtered_df))
        with col2:
            total_amount = filtered_df['Amount'].sum()
            st.metric("Total Amount", f"{currency} {total_amount:,.2f}")
        with col3:
            avg_amount = filtered_df['Amount'].mean() if len(filtered_df) > 0 else 0
            st.metric("Average Payment", f"{currency} {avg_amount:,.2f}")
        with col4:
            paid_count = len(filtered_df[filtered_df['Payment Status'] == 'Paid'])
            st.metric("Paid Count", paid_count)
        
        st.divider()
        
        # Display data
        st.dataframe(filtered_df, use_container_width=True, hide_index=True)
        
        # Download button
        if len(filtered_df) > 0:
            col1, col2 = st.columns(2)
            with col1:
                st.download_button(
                    label="📥 Download as Excel",
                    data=convert_df_to_excel(filtered_df),
                    file_name=f"transport_payments_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.ms-excel"
                )
        
        # Edit/Delete section
        st.divider()
        st.subheader("Manage Payments")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.write("**Update Payment Status**")
            payment_ids = df['Payment ID'].tolist()
            payment_to_update = st.selectbox("Select Payment ID", [""] + payment_ids, key="update_payment")
            new_status = st.selectbox("New Status", ["Pending", "Paid", "Approved", "Processing"])
            
            if st.button("Update Status", use_container_width=True) and payment_to_update:
                df.loc[df['Payment ID'] == payment_to_update, 'Payment Status'] = new_status
                save_data(df)
                st.success(f"Payment {payment_to_update} status updated to {new_status}!")
                st.rerun()
        
        with col2:
            st.write("**Delete Payment**")
            payment_to_delete = st.selectbox("Select Payment ID to Delete", [""] + payment_ids, key="delete_payment")
            
            if st.button("Delete Payment", type="secondary", use_container_width=True) and payment_to_delete:
                df = df[df['Payment ID'] != payment_to_delete]
                save_data(df)
                st.success(f"Payment {payment_to_delete} deleted successfully!")
                st.rerun()

def individual_reports_page():
    st.header("👤 Individual Lecturer Reports")
    
    df = load_data()
    settings = load_settings()
    currency = settings.get('Currency', 'USD')
    
    if len(df) == 0:
        st.info("No payments recorded yet. Create your first payment!")
    else:
        lecturers = sorted(df['Lecturer Name'].unique().tolist())
        selected_lecturer = st.selectbox("Select Lecturer", lecturers)
        
        if selected_lecturer:
            # Show lecturer details if available
            details = get_lecturer_details(selected_lecturer)
            if details:
                col1, col2 = st.columns(2)
                with col1:
                    st.info(f"**Department:** {details['department']}")
                with col2:
                    st.info(f"**Contact:** {details['contact']}")
            
            lecturer_data = df[df['Lecturer Name'] == selected_lecturer].copy()
            
            st.subheader(f"Transport Payment Report for {selected_lecturer}")
            
            # Check if course units column exists
            has_course_units = 'Course Units' in lecturer_data.columns
            
            # Summary statistics
            if has_course_units:
                col1, col2, col3, col4, col5 = st.columns(5)
            else:
                col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                st.metric("Total Payments", len(lecturer_data))
            
            with col2:
                total_amount = lecturer_data['Amount'].sum()
                st.metric("Total Amount", f"{currency} {total_amount:,.2f}")
            
            with col3:
                weekend_count = len(lecturer_data[lecturer_data['Transport Type'] == 'Weekend'])
                weekend_amount = lecturer_data[lecturer_data['Transport Type'] == 'Weekend']['Amount'].sum()
                st.metric("Weekend", f"{weekend_count} ({currency} {weekend_amount:,.2f})")
            
            with col4:
                paid_amount = lecturer_data[lecturer_data['Payment Status'] == 'Paid']['Amount'].sum()
                st.metric("Paid Amount", f"{currency} {paid_amount:,.2f}")
            
            # Add course units summary if available
            if has_course_units:
                with col5:
                    # Calculate total course units (handle empty/nan values)
                    total_units = 0.0
                    for units in lecturer_data['Course Units']:
                        if pd.notna(units) and str(units).strip() and str(units) != '':
                            try:
                                total_units += float(units)
                            except (ValueError, TypeError):
                                pass
                    st.metric("Total Course Units", f"{total_units:.1f}")
            
            st.divider()
            
            # Detailed payments
            st.subheader("Payment Details")
            st.dataframe(lecturer_data, use_container_width=True, hide_index=True)
            
            st.divider()
            
            # Download options
            st.subheader("📄 Download Report")
            
            col1, col2, col3 = st.columns(3)
            
            with col1:
                # Excel download
                st.download_button(
                    label="📥 Download Excel",
                    data=convert_df_to_excel(lecturer_data),
                    file_name=f"{selected_lecturer.replace(' ', '_')}_report_{datetime.now().strftime('%Y%m%d')}.xlsx",
                    mime="application/vnd.ms-excel",
                    use_container_width=True
                )
            
            with col2:
                # Generate and download PDF
                pdf_data = generate_pdf_report(selected_lecturer, lecturer_data, details)
                st.download_button(
                    label="📄 Download PDF",
                    data=pdf_data,
                    file_name=f"{selected_lecturer.replace(' ', '_')}_report_{datetime.now().strftime('%Y%m%d')}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary"
                )
            
            with col3:
                if st.button("👁️ Preview PDF", use_container_width=True):
                    st.session_state.show_pdf_preview = True
            
            # PDF Preview
            if 'show_pdf_preview' in st.session_state and st.session_state.show_pdf_preview:
                st.divider()
                st.subheader("📄 PDF Report Preview")
                
                # Show preview info
                st.info("**PDF Report Summary:**\n\n"
                       f"- Lecturer: {selected_lecturer}\n"
                       f"- Department: {details.get('department', 'N/A') if details else 'N/A'}\n"
                       f"- Contact: {details.get('contact', 'N/A') if details else 'N/A'}\n"
                       f"- Total Payments: {len(lecturer_data)}\n"
                       f"- Total Amount: {currency} {lecturer_data['Amount'].sum():,.2f}\n"
                       f"- Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}\n\n"
                       "The PDF includes:\n"
                       "✓ University header and branding\n"
                       "✓ Lecturer information\n"
                       "✓ Summary statistics table\n"
                       "✓ Complete payment details table\n"
                       "✓ Professional formatting")
                
                st.success("✅ PDF is ready for download! Click the 'Download PDF' button above.")
                
                if st.button("Close Preview"):
                    st.session_state.show_pdf_preview = False
                    st.rerun()

def statistics_page():
    st.header("📊 Transport Payment Statistics")
    
    df = load_data()
    settings = load_settings()
    currency = settings.get('Currency', 'USD')
    
    if len(df) == 0:
        st.info("No payments recorded yet. Create your first payment!")
    else:
        # Overall metrics
        col1, col2, col3, col4 = st.columns(4)
        
        with col1:
            st.metric("Total Payments", len(df))
        
        with col2:
            total_amount = df['Amount'].sum()
            st.metric("Total Amount", f"{currency} {total_amount:,.2f}")
        
        with col3:
            st.metric("Total Lecturers", df['Lecturer Name'].nunique())
        
        with col4:
            avg_per_lecturer = total_amount / df['Lecturer Name'].nunique()
            st.metric("Avg per Lecturer", f"{currency} {avg_per_lecturer:,.2f}")
        
        st.divider()
        
        # Charts
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("Amount by Transport Type")
            type_amounts = df.groupby('Transport Type')['Amount'].sum().sort_values(ascending=False)
            st.bar_chart(type_amounts)
            
            # Show data table
            st.dataframe(type_amounts.reset_index().rename(columns={'Amount': f'Total ({currency})'}))
        
        with col2:
            st.subheader("Payments by Status")
            status_amounts = df.groupby('Payment Status')['Amount'].sum().sort_values(ascending=False)
            st.bar_chart(status_amounts)
            
            # Show data table
            st.dataframe(status_amounts.reset_index().rename(columns={'Amount': f'Total ({currency})'}))
        
        st.divider()
        
        # Top lecturers
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("Top 10 Lecturers by Total Amount")
            top_lecturers = df.groupby('Lecturer Name')['Amount'].sum().sort_values(ascending=False).head(10)
            st.bar_chart(top_lecturers)
        
        with col2:
            st.subheader("Top 10 Lecturers by Payment Count")
            top_by_count = df.groupby('Lecturer Name').size().sort_values(ascending=False).head(10)
            st.bar_chart(top_by_count)
        
        st.divider()
        
        # Recent activity
        st.subheader("Recent Payments (Last 10)")
        recent = df.sort_values('Date', ascending=False).head(10)
        # Include Course Units if column exists
        display_columns = ['Payment ID', 'Lecturer Name', 'Date', 'Transport Type', 'Amount', 'Payment Status']
        if 'Course Units' in recent.columns:
            display_columns.insert(4, 'Course Units')
        st.dataframe(recent[display_columns], 
                     use_container_width=True, hide_index=True)

def manage_lecturers_page():
    st.header("👥 Manage Lecturers")
    
    st.info("Add lecturer details including name, contact, and department. This information will be available when creating payments.")
    
    lecturers_df = load_lecturers()
    
    # Check for lecturers with missing contact or department info
    missing_info = lecturers_df[
        (lecturers_df['Contact'].isna() | (lecturers_df['Contact'] == '')) |
        (lecturers_df['Department'].isna() | (lecturers_df['Department'] == ''))
    ]
    
    if len(missing_info) > 0:
        st.warning(f"⚠️ {len(missing_info)} lecturer(s) have missing contact or department information. Please update them below using the Edit section.")
    
    # Add New Lecturer Section
    st.subheader("➕ Add New Lecturer")
    
    with st.form("add_lecturer_form"):
        col1, col2, col3 = st.columns(3)
        
        with col1:
            new_name = st.text_input("Lecturer Name *", placeholder="e.g., Dr. John Smith")
        
        with col2:
            new_contact = st.text_input("Contact *", placeholder="e.g., +254 712 345 678")
        
        with col3:
            new_department = st.selectbox(
                "Department *",
                ["Computer Science", "Education", "SWASA", "Business"]
            )
        
        submit_new = st.form_submit_button("➕ Add Lecturer", type="primary", use_container_width=True)
        
        if submit_new:
            if new_name and new_contact and new_department:
                # Check if lecturer exists
                if new_name in lecturers_df['Lecturer Name'].values:
                    st.warning(f"'{new_name}' already exists! Updating their information...")
                save_lecturer(new_name, new_contact, new_department)
                st.success(f"✅ Lecturer '{new_name}' saved successfully!")
                st.rerun()
            else:
                st.error("Please fill in all fields marked with *")
    
    st.divider()
    
    # Bulk Add Section
    with st.expander("📋 Bulk Add Multiple Lecturers"):
        st.write("Add multiple lecturers at once. Enter one lecturer per line in format: **Name | Contact | Department**")
        st.write("Example:")
        st.code("Dr. Jane Smith | +254 712 345 678 | Computer Science\nProf. John Doe | john@university.edu | Education")
        
        with st.form("bulk_add_form"):
            bulk_input = st.text_area(
                "Enter Lecturer Details (one per line)",
                height=150,
                placeholder="Dr. Jane Smith | +254 712 345 678 | Computer Science\nProf. John Doe | john@university.edu | Education"
            )
            
            submit_bulk = st.form_submit_button("Add All Lecturers", type="primary")
            
            if submit_bulk and bulk_input:
                lines = [line.strip() for line in bulk_input.split('\n') if line.strip()]
                added_count = 0
                errors = []
                
                for line in lines:
                    parts = [p.strip() for p in line.split('|')]
                    if len(parts) == 3:
                        name, contact, dept = parts
                        if dept in ["Computer Science", "Education", "SWASA", "Business"]:
                            save_lecturer(name, contact, dept)
                            added_count += 1
                        else:
                            errors.append(f"Invalid department for '{name}': {dept}")
                    else:
                        errors.append(f"Invalid format: {line}")
                
                if added_count > 0:
                    st.success(f"✅ Added/Updated {added_count} lecturer(s) successfully!")
                if errors:
                    st.warning("Some entries had errors:\n" + "\n".join(errors))
                if added_count > 0:
                    st.rerun()
    
    st.divider()
    
    # Display current lecturers
    st.subheader(f"📚 All Lecturers ({len(lecturers_df)})")
    
    if len(lecturers_df) > 0:
        # Add department filter
        departments = ["All"] + sorted(lecturers_df['Department'].unique().tolist())
        dept_filter = st.selectbox("Filter by Department", departments)
        
        # Filter data
        if dept_filter != "All":
            display_df = lecturers_df[lecturers_df['Department'] == dept_filter]
        else:
            display_df = lecturers_df
        
        # Display lecturers table
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=400)
        
        st.divider()
        
        # Edit and Delete Section - Compact Layout
        st.subheader("Edit or Delete Lecturer")
        col1, col2 = st.columns(2)
        
        with col1:
            st.write("**✏️ Edit Lecturer**")
            lecturer_to_edit = st.selectbox("Select Lecturer", [""] + lecturers_df['Lecturer Name'].tolist(), key="edit_select")
            
            if lecturer_to_edit:
                current_details = get_lecturer_details(lecturer_to_edit)
                if current_details:
                    with st.form("edit_form"):
                        edit_contact = st.text_input("Contact", value=current_details['contact'])
                        edit_dept = st.selectbox(
                            "Department",
                            ["Computer Science", "Education", "SWASA", "Business"],
                            index=["Computer Science", "Education", "SWASA", "Business"].index(current_details['department'])
                        )
                        
                        if st.form_submit_button("✅ Update", use_container_width=True, type="primary"):
                            save_lecturer(lecturer_to_edit, edit_contact, edit_dept)
                            st.success(f"Updated '{lecturer_to_edit}'!")
                            st.rerun()
        
        with col2:
            st.write("**🗑️ Delete Lecturer**")
            lecturer_to_delete = st.selectbox("Select Lecturer", [""] + lecturers_df['Lecturer Name'].tolist(), key="delete_lec")
            
            if lecturer_to_delete:
                details = get_lecturer_details(lecturer_to_delete)
                if details:
                    st.caption(f"Dept: {details['department']} | {details['contact']}")
                
                if st.button("🗑️ Delete", type="secondary", use_container_width=True):
                    delete_lecturer(lecturer_to_delete)
                    st.success(f"Deleted '{lecturer_to_delete}'!")
                    st.rerun()
        
        # Download lecturers list
        st.divider()
        st.download_button(
            label="📥 Download Complete Lecturers List",
            data=convert_df_to_excel(display_df),
            file_name=f"lecturers_list_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.ms-excel"
        )
    else:
        st.info("No lecturers saved yet. Add your first lecturer above!")

def settings_page():
    st.header("⚙️ Settings")
    
    st.subheader("Default Payment Amounts by Transport Type")
    st.info("Set default amounts for each transport type. These will be pre-filled when creating new payments.")
    
    settings = load_settings()
    
    with st.form("settings_form"):
        col1, col2 = st.columns(2)
        
        with col1:
            weekend_amount = st.number_input(
                "Weekend Transport Amount", 
                min_value=0.0, 
                value=float(settings.get('Weekend', 0.0)),
                step=10.0,
                format="%.2f"
            )
            
            regular_amount = st.number_input(
                "Regular Transport Amount", 
                min_value=0.0, 
                value=float(settings.get('Regular', 0.0)),
                step=10.0,
                format="%.2f"
            )
            
            inservice_amount = st.number_input(
                "In-Service Transport Amount", 
                min_value=0.0, 
                value=float(settings.get('In-Service', 0.0)),
                step=10.0,
                format="%.2f"
            )
            
            st.divider()
            
            st.subheader("Course Units Pricing Structure")
            st.info("**Tiered Pricing:** First unit is charged at a higher rate, remaining units at a lower rate. Transport is deducted from total.")
            
            first_unit_price = st.number_input(
                "First Unit Price", 
                min_value=0.0, 
                value=float(settings.get('First Unit Price', 350000.0)),
                step=1000.0,
                format="%.0f",
                help="Amount charged for the first course unit"
            )
            
            additional_unit_price = st.number_input(
                "Additional Unit Price (Per Unit)", 
                min_value=0.0, 
                value=float(settings.get('Additional Unit Price', 150000.0)),
                step=1000.0,
                format="%.0f",
                help="Amount charged per unit for units 2 and above"
            )
            
            st.divider()
            
            rate_per_unit = st.number_input(
                "Rate Per Course Unit (Legacy - Optional)", 
                min_value=0.0, 
                value=float(settings.get('Rate Per Course Unit', 100.0)),
                step=10.0,
                format="%.2f",
                help="Legacy flat rate per unit (if needed for backward compatibility)"
            )
        
        with col2:
            currency = st.text_input("Currency Code", value=settings.get('Currency', 'USD'))
            
            st.write("**Current Settings:**")
            st.write(f"- Weekend Transport: {settings.get('Currency', 'USD')} {settings.get('Weekend', 0.0):,.0f}")
            st.write(f"- Regular Transport: {settings.get('Currency', 'USD')} {settings.get('Regular', 0.0):,.0f}")
            st.write(f"- In-Service Transport: {settings.get('Currency', 'USD')} {settings.get('In-Service', 0.0):,.0f}")
            st.write(f"- First Unit Price: {settings.get('Currency', 'USD')} {settings.get('First Unit Price', 350000.0):,.0f}")
            st.write(f"- Additional Unit Price: {settings.get('Currency', 'USD')} {settings.get('Additional Unit Price', 150000.0):,.0f}")
            
            st.divider()
            st.info("**💡 Course Units Feature:**\n\n**Tiered Pricing Calculation:**\n- 1st unit: Charged at First Unit Price\n- Units 2+: Charged at Additional Unit Price each\n- Transport amount is deducted from total\n\n**Example:** 8 units = 1 × 350,000 + 7 × 150,000 = 1,400,000\nTransport (e.g., 50,000) is deducted = Net Payment: 1,350,000")
        
        submitted = st.form_submit_button("💾 Save Settings", type="primary", use_container_width=True)
        
        if submitted:
            new_settings = {
                'Weekend': weekend_amount,
                'Regular': regular_amount,
                'In-Service': inservice_amount,
                'Currency': currency,
                'Rate Per Course Unit': rate_per_unit,
                'First Unit Price': first_unit_price,
                'Additional Unit Price': additional_unit_price
            }
            save_settings(new_settings)
            st.success("✅ Settings saved successfully!")
            st.rerun()

def load_settings():
    """Load settings from file or return defaults"""
    settings_file = "transport_settings.xlsx"
    if os.path.exists(settings_file):
        df = pd.read_excel(settings_file)
        settings_dict = df.set_index('Setting')['Value'].to_dict()
        # Ensure all default settings exist
        defaults = {
            'Weekend': 50.0,
            'Regular': 30.0,
            'In-Service': 40.0,
            'Currency': 'USD',
            'Rate Per Course Unit': 100.0,
            'First Unit Price': 350000.0,
            'Additional Unit Price': 150000.0
        }
        for key, value in defaults.items():
            if key not in settings_dict:
                settings_dict[key] = value
        return settings_dict
    return {
        'Weekend': 50.0,
        'Regular': 30.0,
        'In-Service': 40.0,
        'Currency': 'USD',
        'Rate Per Course Unit': 100.0,
        'First Unit Price': 350000.0,
        'Additional Unit Price': 150000.0
    }

def save_settings(settings):
    """Save settings to file"""
    settings_file = "transport_settings.xlsx"
    df = pd.DataFrame(list(settings.items()), columns=['Setting', 'Value'])
    df.to_excel(settings_file, index=False)

def convert_df_to_excel(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    return output.getvalue()

def generate_pdf_report(lecturer_name, lecturer_data, details=None):
    """Generate PDF report for individual lecturer"""
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=18)
    
    # Container for the 'Flowable' objects
    elements = []
    
    # Define styles
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#1f4788'),
        spaceAfter=6,
        alignment=TA_CENTER,
        fontName='Helvetica-Bold'
    )
    
    subtitle_style = ParagraphStyle(
        'Subtitle',
        parent=styles['Normal'],
        fontSize=12,
        textColor=colors.HexColor('#666666'),
        spaceAfter=12,
        alignment=TA_CENTER
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#1f4788'),
        spaceAfter=10,
        spaceBefore=10
    )
    
    # Header
    elements.append(Paragraph("KAMPALA UNIVERSITY", title_style))
    elements.append(Paragraph("TRANSPORT MANAGEMENT SYSTEM - MASAKA CAMPUS", subtitle_style))
    elements.append(Spacer(1, 12))
    
    # Report title
    elements.append(Paragraph(f"TRANSPORT PAYMENT REPORT", heading_style))
    elements.append(Paragraph(f"Lecturer: <b>{lecturer_name}</b>", styles['Normal']))
    
    # Lecturer details if available
    if details:
        elements.append(Paragraph(f"Department: <b>{details.get('department', 'N/A')}</b>", styles['Normal']))
        elements.append(Paragraph(f"Contact: <b>{details.get('contact', 'N/A')}</b>", styles['Normal']))
    
    elements.append(Paragraph(f"Generated: <b>{datetime.now().strftime('%Y-%m-%d %H:%M')}</b>", styles['Normal']))
    elements.append(Spacer(1, 12))
    
    # Summary statistics
    settings = load_settings()
    currency = settings.get('Currency', 'UGX')
    
    total_payments = len(lecturer_data)
    total_amount = lecturer_data['Amount'].sum()
    paid_amount = lecturer_data[lecturer_data['Payment Status'] == 'Paid']['Amount'].sum()
    pending_amount = total_amount - paid_amount
    
    elements.append(Paragraph("SUMMARY", heading_style))
    
    summary_data = [
        ['Metric', 'Value'],
        ['Total Payments', str(total_payments)],
        ['Total Amount', f"{currency} {total_amount:,.2f}"],
        ['Paid Amount', f"{currency} {paid_amount:,.2f}"],
        ['Pending Amount', f"{currency} {pending_amount:,.2f}"]
    ]
    
    summary_table = Table(summary_data, colWidths=[3*inch, 3*inch])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f4788')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 11),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTSIZE', (0, 1), (-1, -1), 10),
        ('TOPPADDING', (0, 1), (-1, -1), 8),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 8),
    ]))
    
    elements.append(summary_table)
    elements.append(Spacer(1, 20))
    
    # Payment details table
    elements.append(Paragraph("PAYMENT DETAILS", heading_style))
    
    # Prepare data for table
    # Check if Course Units column exists
    has_course_units = 'Course Units' in lecturer_data.columns
    if has_course_units:
        table_data = [['Date', 'Type', 'Units', 'Amount', 'Method', 'Status']]
    else:
        table_data = [['Date', 'Type', 'Amount', 'Method', 'Status']]
    
    for idx, row in lecturer_data.iterrows():
        if has_course_units:
            course_units = row.get('Course Units', '')
            course_units_str = f"{course_units}" if course_units and str(course_units).strip() and str(course_units) != 'nan' else 'N/A'
            table_data.append([
                row['Date'],
                row['Transport Type'],
                course_units_str,
                f"{currency} {row['Amount']:,.2f}",
                row['Payment Method'],
                row['Payment Status']
            ])
        else:
            table_data.append([
                row['Date'],
                row['Transport Type'],
                f"{currency} {row['Amount']:,.2f}",
                row['Payment Method'],
                row['Payment Status']
            ])
    
    # Create table
    if has_course_units:
        col_widths = [1.1*inch, 1.1*inch, 0.8*inch, 1.2*inch, 1.2*inch, 1*inch]
    else:
        col_widths = [1.2*inch, 1.3*inch, 1.3*inch, 1.3*inch, 1*inch]
    payments_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    payments_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f4788')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 10),
        ('BACKGROUND', (0, 1), (-1, -1), colors.white),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.grey),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('TOPPADDING', (0, 1), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 6),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
    ]))
    
    elements.append(payments_table)
    elements.append(Spacer(1, 20))
    
    # Footer
    footer_style = ParagraphStyle(
        'Footer',
        parent=styles['Normal'],
        fontSize=8,
        textColor=colors.grey,
        alignment=TA_CENTER
    )
    elements.append(Spacer(1, 30))
    elements.append(Paragraph("This is a computer-generated report from Kampala University Transport Management System", footer_style))
    elements.append(Paragraph("Masaka Campus", footer_style))
    
    # Build PDF
    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()

if __name__ == "__main__":
    main()
