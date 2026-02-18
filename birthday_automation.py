#!/usr/bin/env python3
"""
Birthday Automation System for Ranvik Exports & Lifestyle 360 Degree
Automatically sends birthday wishes to employees on their birthday
Runs daily at 9 AM
"""

import pandas as pd
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
from datetime import datetime
import os
from pathlib import Path

# Configuration
EXCEL_FILE = "employee_data.xlsx"
GIF_FILE = "birthday_animation.gif"
SENDER_NAME = "Ranvik Exports & Lifestyle 360 Degree Family"

# Email configuration (to be filled by user)
SMTP_SERVER = "smtp.gmail.com"  # For Gmail
SMTP_PORT = 587
SENDER_EMAIL = "mis@ranvikexports.com"  # Replace with your email
SENDER_PASSWORD = "kiay yvbm dxpz ifet"  # Replace with app password

# Email template - Note: {{}} are used for CSS, single {{}} for Python formatting
EMAIL_BODY = """
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        body {{
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 40px 20px;
            line-height: 1.8;
        }}
        
        .email-wrapper {{
            max-width: 800px;
            margin: 0 auto;
            background-color: #ffffff;
            border-radius: 20px;
            overflow: hidden;
            box-shadow: 0 20px 60px rgba(0, 0, 0, 0.3);
        }}
        
        .header {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 50px 40px;
            text-align: center;
            position: relative;
        }}
        
        .header h1 {{
            font-size: 36px;
            font-weight: 700;
            margin-bottom: 10px;
            text-shadow: 2px 2px 4px rgba(0, 0, 0, 0.2);
            letter-spacing: 1px;
        }}
        
        .header .celebration {{
            font-size: 48px;
            margin: 15px 0;
            animation: bounce 1s infinite;
        }}
        
        .content {{
            padding: 50px 60px;
            background-color: #ffffff;
        }}
        
        .greeting {{
            font-size: 28px;
            font-weight: 600;
            color: #667eea;
            margin-bottom: 30px;
            text-align: center;
        }}
        
        .message {{
            font-size: 18px;
            line-height: 2;
            color: #444;
            text-align: center;
            margin-bottom: 40px;
        }}
        
        .message p {{
            margin-bottom: 20px;
        }}
        
        .highlight {{
            color: #764ba2;
            font-weight: 600;
        }}
        
        .gif-container {{
            text-align: center;
            margin: 50px 0;
            padding: 20px;
            background: linear-gradient(135deg, #f5f7fa 0%, #c3cfe2 100%);
            border-radius: 15px;
        }}
        
        .gif-container img {{
            width: 100%;
            max-width: 700px;
            height: auto;
            border-radius: 12px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.2);
        }}
        
        .wishes {{
            text-align: center;
            font-size: 20px;
            color: #667eea;
            font-weight: 600;
            margin: 40px 0 30px 0;
            font-style: italic;
        }}
        
        .signature {{
            margin-top: 50px;
            padding-top: 30px;
            border-top: 3px solid #667eea;
            text-align: center;
            color: #666;
        }}
        
        .signature p {{
            margin: 10px 0;
            font-size: 17px;
        }}
        
        .signature .team-name {{
            font-size: 20px;
            font-weight: 700;
            color: #667eea;
            margin-top: 15px;
        }}
        
        .footer {{
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 30px;
            text-align: center;
            font-size: 14px;
        }}
        
        .divider {{
            width: 80px;
            height: 4px;
            background: linear-gradient(90deg, #667eea 0%, #764ba2 100%);
            margin: 30px auto;
            border-radius: 2px;
        }}
    </style>
</head>
<body>
    <div class="email-wrapper">
        <div class="header">
           
            <h1>🎁 🎂Happy Birthday🎂 🎁</h1>
            
        </div>
        
        <div class="content">
            <div class="greeting">
                Dear {name},
            </div>
            
            <div class="divider"></div>
            
            <div class="message">
                <p>Today is a <span class="highlight">special day</span> because it celebrates YOU!</p>
                
                <p>We want to take a moment to wish you a birthday filled with <span class="highlight">joy, laughter, and wonderful memories</span>. May this year bring you countless reasons to smile and endless opportunities to shine.</p>
                
                <p>Your presence in our team makes every day brighter. Your dedication, creativity, and positive energy inspire us all. We're truly <span class="highlight">grateful</span> to have you as part of our Ranvik family.</p>
                
                <p>May this special day be as <span class="highlight">amazing</span> as you are! Here's to health, happiness, and success in the year ahead.</p>
            </div>
            
            <div class="gif-container">
                <img src="cid:birthday_animation" alt="Birthday Celebration Animation">
            </div>
            
            <div class="wishes">
                "May your every step be blessed with peace, happiness, and success!" 🌟
            </div>
            
            <div class="signature">
                <p><strong>With warmest wishes and heartfelt celebrations,</strong></p>
                <p>Your Team at</p>
                <p class="team-name">Ranvik Exports & Lifestyle 360 Degree Family</p>
            </div>
        </div>
        
        <div class="footer">
            <p>🎉 Celebrating Special Moments Together 🎉</p>
        </div>
    </div>
</body>
</html>
"""


def load_employee_data(excel_path):
    """Load employee data from Excel file"""
    try:
        df = pd.read_excel(excel_path)
        # Ensure D.O.B. is datetime
        df['D.O.B.'] = pd.to_datetime(df['D.O.B.'])
        return df
    except Exception as e:
        print(f"Error loading employee data: {e}")
        return None


def get_birthday_employees(df, check_date=None):
    """Get employees who have birthday today"""
    if check_date is None:
        check_date = datetime.now()
    
    # Filter employees with birthday today (matching month and day)
    birthday_employees = df[
        (df['D.O.B.'].dt.month == check_date.month) & 
        (df['D.O.B.'].dt.day == check_date.day)
    ]
    
    return birthday_employees


def create_email_message(recipient_name, recipient_email, cc_emails, gif_path):
    """Create email message with HTML content and embedded GIF"""
    msg = MIMEMultipart('related')
    
    # Personalized subject line with emojis
    msg['Subject'] = f"🎉 Happy Birthday {recipient_name}! 🎂✨"
    msg['From'] = f"{SENDER_NAME} <{SENDER_EMAIL}>"
    msg['To'] = recipient_email
    
    if cc_emails:
        msg['Cc'] = ', '.join(cc_emails)
    
    # Create HTML content
    html_content = EMAIL_BODY.format(name=recipient_name)
    
    # Attach HTML content
    msg_alternative = MIMEMultipart('alternative')
    msg.attach(msg_alternative)
    
    html_part = MIMEText(html_content, 'html', 'utf-8')
    msg_alternative.attach(html_part)
    
    # Attach GIF image
    try:
        with open(gif_path, 'rb') as f:
            gif_data = f.read()
            gif_image = MIMEImage(gif_data, 'gif')
            gif_image.add_header('Content-ID', '<birthday_animation>')
            gif_image.add_header('Content-Disposition', 'inline', filename='birthday_animation.gif')
            msg.attach(gif_image)
    except Exception as e:
        print(f"Error attaching GIF: {e}")
    
    return msg


def send_email(msg, recipients):
    """Send email via SMTP"""
    try:
        # Connect to SMTP server
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        
        # Login
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        
        # Send email
        server.send_message(msg)
        server.quit()
        
        print(f"✓ Email sent successfully to {msg['To']}")
        return True
        
    except Exception as e:
        print(f"✗ Error sending email: {e}")
        return False


def send_birthday_wishes():
    """Main function to send birthday wishes"""
    print("=" * 60)
    print("Birthday Automation System - Ranvik Exports")
    print("=" * 60)
    print(f"Running at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print()
    
    # Get current directory
    script_dir = Path(__file__).parent.absolute()
    excel_path = script_dir / EXCEL_FILE
    gif_path = script_dir / GIF_FILE
    
    # Check if files exist
    if not excel_path.exists():
        print(f"✗ Error: Employee data file not found: {excel_path}")
        return
    
    if not gif_path.exists():
        print(f"✗ Error: GIF file not found: {gif_path}")
        return
    
    # Load employee data
    print("Loading employee data...")
    df = load_employee_data(excel_path)
    
    if df is None:
        return
    
    print(f"Total employees: {len(df)}")
    
    # Get birthday employees
    birthday_employees = get_birthday_employees(df)
    
    if birthday_employees.empty:
        print("No birthdays today. No emails to send.")
        print()
        return
    
    print(f"\n🎂 Found {len(birthday_employees)} birthday(s) today!")
    print("-" * 60)
    
    # Send emails to each birthday person
    for idx, employee in birthday_employees.iterrows():
        name = employee['Name']
        email = employee['E-mail']
        
        print(f"\nProcessing: {name} ({email})")
        
        # Get CC list (all employees except the birthday person)
        cc_list = df[df['E-mail'] != email]['E-mail'].tolist()
        
        # Remove any empty or invalid emails
        cc_list = [e for e in cc_list if pd.notna(e) and '@' in str(e)]
        
        print(f"CC recipients: {len(cc_list)} employees")
        
        # Create email
        msg = create_email_message(name, email, cc_list, gif_path)
        
        # Prepare all recipients (To + CC)
        all_recipients = [email] + cc_list
        
        # Send email
        success = send_email(msg, all_recipients)
        
        if success:
            print(f"✓ Birthday email sent to {name}")
        else:
            print(f"✗ Failed to send email to {name}")
    
    print()
    print("=" * 60)
    print("Birthday automation completed!")
    print("=" * 60)


if __name__ == "__main__":
    send_birthday_wishes()
