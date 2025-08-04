import whois
import socket
import ssl
import openpyxl  # Import openpyxl for handling Excel files
from datetime import datetime
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
import threading
import requests

# List of domains to check (your provided websites)
domains = [
    ("jpremit.com", "https://jpremit.com"),
    ("blog.jpremit.com", "https://blog.jpremit.com"),
    ("jrfpay.jp", "https://jrfpay.jp"),
    ("jrfintel.com", "https://jrfintel.com"),
    ("jrfintel.com.bd", "https://jrfintel.com.bd"),
    ("jrfglobalmy.com", "https://jrfglobalmy.com"),
    ("jrfgcapital.com", "https://jrfgcapital.com"),
    ("jrfsmartjob.com", "https://jrfsmartjob.com"),
    ("digikoein.com", "https://digikoein.com"),
    ("jpremitcanada.com", "https://jpremitcanada.com"),
    ("duediligence.jrfremit.com", "https://duediligence.jrfremit.com"),
    ("jrfloan.com", "https://jrfloan.com"),
    ("shibatech.com", "https://shibatech.com"),
    ("jrfjobbank.com", "https://jrfjobbank.com"),
    ("admin.jrfjobbank.com", "https://admin.jrfjobbank.com"),
    ("jrfumart.com", "https://jrfumart.com"),
]

excel_filename = "domain_report.xlsx"  # Excel file name

# API URL for ipinfo.io
IPINFO_API_URL = "http://ipinfo.io/{}/json"

# Check domain expiry and get registrar
def check_domain_expiry(domain):
    try:
        w = whois.whois(domain)
        expiry_date = w.expiration_date
        registrar = w.registrar  # Get the registrar info from WHOIS
        if isinstance(expiry_date, list):
            expiry_date = expiry_date[0]
        if expiry_date:
            days_left = (expiry_date - datetime.now()).days
            status = "Expired" if days_left < 0 else "Active"
            return str(expiry_date), days_left, status, registrar
        else:
            return "Unknown", "Unknown", "Unknown", "Unknown"
    except Exception as e:
        return "Error", "Error", f"WHOIS Error: {e}", "Unknown"


# Check SSL expiry
def check_ssl_expiry(domain):
    try:
        # Remove the 'https://' part from the domain URL
        domain_name = domain.replace("https://", "").replace("http://", "")

        context = ssl.create_default_context()
        context.verify_mode = ssl.CERT_OPTIONAL  # Allow optional certificate verification
        context.check_hostname = True  # Ensure the hostname matches in the certificate

        # Connect to the server and get the certificate
        with context.wrap_socket(socket.socket(), server_hostname=domain_name) as s:
            s.settimeout(10)  # Increased timeout to 10 seconds
            s.connect((domain_name, 443))
            ssl_info = s.getpeercert()

            # Extract and return the expiry date
            ssl_expiry = ssl_info['notAfter']
            return ssl_expiry

    except ssl.SSLError as e:
        print(f"SSL Error for {domain}: {e}")
        return "SSL Error"
    except socket.timeout:
        print(f"Timeout occurred while checking SSL for {domain}")
        return "Timeout"
    except Exception as e:
        print(f"Failed to retrieve SSL for {domain}: {e}")
        return "Error"


# Check hosting status and get hostname using ipinfo.io API
def check_hosting(domain):
    try:
        domain_name = domain.replace("https://", "").replace("http://", "")
        ip = socket.gethostbyname(domain_name)
        response = requests.get(IPINFO_API_URL.format(ip))

        if response.status_code == 200:
            data = response.json()
            hosting_provider = data.get('org', 'Unknown')

            if "Amazon" in hosting_provider:
                hosting_provider = "Amazon Web Services (AWS)"
            elif "GoDaddy" in hosting_provider:
                hosting_provider = "GoDaddy"
            elif "Namecheap" in hosting_provider:
                hosting_provider = "Namecheap"
            else:
                hosting_provider = "Other"
        else:
            hosting_provider = "Unknown"

        return hosting_provider, "Active"
    except socket.gaierror:
        return "N/A", "Inactive"
    except socket.herror:
        return "Unknown", "Inactive"
    except Exception as e:
        print(f"Failed to retrieve hosting info for {domain}: {e}")
        return "Unknown", "Inactive"


# Generate Excel file
def generate_excel():
    # Create a new workbook and sheet
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Domain Report"

    # Create the header row without "Auto renewal" column
    sheet.append(["Website Name", "Website Address", "Checking Date", "Checked by", "SSL Expiry Date",
                  "Domain Expiry Date", "Domain Expiry Days Left", "Domain Purchase from", "Hosting Server"])

    # Add domain data to the sheet
    for website_name, domain in domains:
        print(f"🔍 Checking {domain}...")

        # Get domain and SSL details
        ssl_expiry = check_ssl_expiry(domain)
        domain_expiry, days_left, domain_status, registrar = check_domain_expiry(domain)
        hosting_provider, hosting_status = check_hosting(domain)

        # Adding a row of data without "Auto renewal" column
        sheet.append([website_name, domain, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "Tanvir", ssl_expiry,
                      domain_expiry, days_left, registrar, hosting_provider])

    # Save the workbook to the project folder
    wb.save(excel_filename)
    print(f"Excel file '{excel_filename}' generated.")


# Send Email with Attachment (Excel Report)
def send_email():
    sender_email = "tanvirjrfintel@gmail.com"
    receiver_email = "tanvir@jrfintel.com"
    password = "zgkx szgv hryq udgb"  # Your App Password

    subject = "Domain and Hosting Status Report"
    body = "Please find the attached domain and hosting status report Excel file."

    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = receiver_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    # Attach Excel file
    with open(excel_filename, "rb") as f:
        part = MIMEApplication(f.read(), Name=excel_filename)
        part['Content-Disposition'] = f'attachment; filename="{excel_filename}"'
        msg.attach(part)

    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=10) as server:  # Timeout set to 10 seconds
            server.login(sender_email, password)
            server.send_message(msg)
        print("📤 Email sent successfully with attachment.")
    except Exception as e:
        print(f"❌ Failed to send email: {e}")


# Run email-sending in a separate thread to avoid blocking
def send_email_in_background():
    email_thread = threading.Thread(target=send_email)
    email_thread.start()


# Run the process
generate_excel()
send_email_in_background()  # Send the email in the background so the main script doesn't wait
