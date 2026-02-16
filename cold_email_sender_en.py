#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Cold Email Automation with Gmail API
Automates cold email outreach using Google Sheets and Gmail
"""

import os
import pickle
import random
import time
from datetime import datetime, timedelta
from pathlib import Path

from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
import gspread
from oauth2client.service_account import ServiceAccountCredentials
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import base64

# Gmail API scopes
SCOPES = [
    'https://www.googleapis.com/auth/gmail.send',
    'https://www.googleapis.com/auth/gmail.compose',
    'https://www.googleapis.com/auth/spreadsheets'
]


class ColdEmailSender:
    def __init__(self, spreadsheet_id, min_interval=16, max_interval=45):
        """
        Initialize cold email sender
        
        Args:
            spreadsheet_id: Google Sheets spreadsheet ID
            min_interval: minimum interval between sends (minutes)
            max_interval: maximum interval between sends (minutes)
        """
        self.spreadsheet_id = spreadsheet_id
        self.min_interval = min_interval
        self.max_interval = max_interval
        self.gmail_service = None
        self.sheets_service = None
        self.running = True
        
    def authenticate_gmail(self):
        """Authenticate Gmail API"""
        print("🔐 Connecting to Gmail API...")
        creds = None
        
        if os.path.exists('token.pickle'):
            with open('token.pickle', 'rb') as token:
                creds = pickle.load(token)
        
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(
                    'credentials.json', SCOPES)
                creds = flow.run_local_server(port=0)
            
            with open('token.pickle', 'wb') as token:
                pickle.dump(creds, token)
        
        self.gmail_service = build('gmail', 'v1', credentials=creds)
        print("✅ Gmail API connected successfully\n")
        
    def authenticate_sheets(self):
        """Authenticate Google Sheets API"""
        print("📊 Connecting to Google Sheets API...")
        creds = None
        
        if os.path.exists('token.pickle'):
            with open('token.pickle', 'rb') as token:
                creds = pickle.load(token)
        
        if not creds or not creds.valid:
            if creds and creds.expired and creds.refresh_token:
                creds.refresh(Request())
            else:
                flow = InstalledAppFlow.from_client_secrets_file(
                    'credentials.json', SCOPES)
                creds = flow.run_local_server(port=0)
            
            with open('token.pickle', 'wb') as token:
                pickle.dump(creds, token)
        
        self.sheets_service = build('sheets', 'v4', credentials=creds)
        print("✅ Google Sheets API connected successfully\n")
        
    def get_spreadsheet_data(self, start_row=2):
        """
        Get data from spreadsheet
        
        Args:
            start_row: starting row (default 2, row 1 is headers)
        
        Returns:
            list: list of contact dictionaries
        """
        try:
            range_name = f'Sheet1!A{start_row}:E1000'
            result = self.sheets_service.spreadsheets().values().get(
                spreadsheetId=self.spreadsheet_id,
                range=range_name
            ).execute()
            
            values = result.get('values', [])
            
            if not values:
                print("⚠️  No data in spreadsheet")
                return []
            
            contacts = []
            for idx, row in enumerate(values, start=start_row):
                if len(row) >= 4:
                    contact = {
                        'row_number': idx,
                        'email': row[0] if len(row) > 0 else '',
                        'name': row[1] if len(row) > 1 else '',
                        'company': row[2] if len(row) > 2 else '',
                        'personal_note': row[3] if len(row) > 3 else '',
                        'status': row[4] if len(row) > 4 else 'Not sent'
                    }
                    contacts.append(contact)
            
            return contacts
            
        except HttpError as error:
            print(f"❌ Error reading spreadsheet: {error}")
            return []
    
    def update_status(self, row_number, status, scheduled_time=None):
        """
        Update send status in spreadsheet
        
        Args:
            row_number: row number
            status: new status
            scheduled_time: scheduled send time
        """
        try:
            range_name = f'Sheet1!E{row_number}'
            value = status
            if scheduled_time:
                value = f"{status} | {scheduled_time}"
            
            body = {
                'values': [[value]]
            }
            
            self.sheets_service.spreadsheets().values().update(
                spreadsheetId=self.spreadsheet_id,
                range=range_name,
                valueInputOption='RAW',
                body=body
            ).execute()
            
        except HttpError as error:
            print(f"❌ Error updating status: {error}")
    
    def create_email_body(self, name, company, personal_note):
        """
        Create email body from template
        
        Args:
            name: recipient name
            company: company name
            personal_note: personalized message
        
        Returns:
            str: formatted email body
        """
        template = f"""Hi {name},

{personal_note}

I'll be direct: I lead AVI Collective. We aren't a typical agency with account managers and layers of red tape. We are a decentralized group of specialists obsessed with high-velocity solutions and killing manual friction.

Right now, we are looking to build a few high-impact case studies. We want to find ambitious companies where we can automate core processes or solve problems quickly and effectively.

The Win-Win:
For you: You get a custom solution that solves a real bottleneck, delivered fast and at a significantly lower cost than a traditional firm would charge.
For us: We get a powerful, real-world case study to add to our portfolio.

We don't do "corporate fluff." We focus on pure logic and shipping fast. You can get a feel for our team and how we work here: https://avic.netlify.app/

What's currently eating up your team's time? If you have a task or workflow that feels like it should be fixed, I'd love to hop on a 15-minute chat. No formal pitch just tell me what's bothering you, and I'll tell you if we can fix it.

Roman
Co-Founder, AVI Collective"""
        
        return template
    
    def create_draft_email(self, to_email, subject, body):
        """
        Create draft email in Gmail
        
        Args:
            to_email: recipient email
            subject: email subject
            body: email body
        
        Returns:
            str: draft ID or None
        """
        try:
            message = MIMEMultipart()
            message['To'] = to_email
            message['Subject'] = subject
            
            msg = MIMEText(body, 'plain')
            message.attach(msg)
            
            raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode('utf-8')
            
            draft = self.gmail_service.users().drafts().create(
                userId='me',
                body={'message': {'raw': raw_message}}
            ).execute()
            
            return draft['id']
            
        except HttpError as error:
            print(f"❌ Error creating draft: {error}")
            return None
    
    def schedule_email(self, to_email, subject, body, send_time):
        """
        Schedule email send via Gmail API
        
        Args:
            to_email: recipient email
            subject: email subject
            body: email body
            send_time: send time (datetime)
        
        Returns:
            bool: success status
        """
        try:
            import time
            
            message = MIMEMultipart()
            message['To'] = to_email
            message['Subject'] = subject
            
            msg = MIMEText(body, 'plain')
            message.attach(msg)
            
            raw_message = base64.urlsafe_b64encode(message.as_bytes()).decode('utf-8')
            
            # Convert time to Unix timestamp (milliseconds)
            scheduled_timestamp = int(send_time.timestamp() * 1000)
            
            # Send with scheduled time
            send_result = self.gmail_service.users().messages().send(
                userId='me',
                body={
                    'raw': raw_message,
                    'scheduledTime': scheduled_timestamp
                }
            ).execute()
            
            print(f"   📝 Email scheduled in Gmail (ID: {send_result['id']})")
            return True
            
        except HttpError as error:
            # If scheduledTime not supported, create draft
            if 'scheduledTime' in str(error):
                print(f"   ⚠️  Scheduled send unavailable, creating draft...")
                draft_id = self.create_draft_email(to_email, subject, body)
                if draft_id:
                    print(f"   📝 Draft created (ID: {draft_id})")
                    return True
            print(f"❌ Error scheduling: {error}")
            return False
    
    def send_test_email(self, test_email="your_email@gmail.com"):
        """
        Send test email to yourself
        
        Args:
            test_email: test email address
        """
        print("\n📧 TEST EMAIL")
        print("=" * 50)
        
        subject = "Partnership Proposal: Test Company x AVI Collective"
        body = self.create_email_body(
            "Test User",
            "Test Company",
            "This is a test personal message to verify email formatting and content."
        )
        
        print(f"\n📬 Subject: {subject}")
        print(f"📬 Recipient: {test_email}")
        print(f"\n📝 Email body:\n{'-' * 50}\n{body}\n{'-' * 50}\n")
        
        confirm = input("Send test email? (y/n): ").lower()
        if confirm == 'y':
            draft_id = self.create_draft_email(test_email, subject, body)
            if draft_id:
                print("✅ Test draft created! Check Gmail.")
            else:
                print("❌ Error creating test draft")
    
    def calculate_next_send_time(self, current_time):
        """
        Calculate next send time with random interval
        
        Args:
            current_time: current time
        
        Returns:
            datetime: next send time
        """
        interval_minutes = random.randint(self.min_interval, self.max_interval)
        next_time = current_time + timedelta(minutes=interval_minutes)
        return next_time, interval_minutes
    
    def process_emails(self, start_row=2, stop_row=None):
        """
        Process and schedule email sends
        
        Args:
            start_row: starting row
            stop_row: ending row (None = until end)
        """
        print("\n🚀 STARTING EMAIL CAMPAIGN")
        print("=" * 50)
        print(f"⏰ Start time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"📍 Start row: {start_row}")
        print(f"⏸️  End row: {stop_row if stop_row else 'Until end of spreadsheet'}")
        print(f"⏱️  Interval between sends: {self.min_interval}-{self.max_interval} minutes")
        print("=" * 50)
        print("\n💡 Press Ctrl+C to stop\n")
        
        contacts = self.get_spreadsheet_data(start_row)
        
        if not contacts:
            print("❌ No contacts to process")
            return
        
        pending_contacts = [
            c for c in contacts 
            if c['status'].startswith('Not sent') or c['status'] == ''
        ]
        
        if stop_row:
            pending_contacts = [
                c for c in pending_contacts 
                if c['row_number'] <= stop_row
            ]
        
        print(f"📊 Contacts to process: {len(pending_contacts)}\n")
        
        current_send_time = datetime.now() + timedelta(minutes=2)
        
        for idx, contact in enumerate(pending_contacts, 1):
            try:
                row_num = contact['row_number']
                
                print(f"{'='*50}")
                print(f"📧 [{idx}/{len(pending_contacts)}] Processing row {row_num}")
                print(f"{'='*50}")
                print(f"   👤 Name: {contact['name']}")
                print(f"   🏢 Company: {contact['company']}")
                print(f"   📧 Email: {contact['email']}")
                print(f"   📝 Note: {contact['personal_note'][:50]}...")
                
                subject = f"Partnership Proposal: {contact['company']} x AVI Collective"
                body = self.create_email_body(
                    contact['name'],
                    contact['company'],
                    contact['personal_note']
                )
                
                scheduled_time_str = current_send_time.strftime('%Y-%m-%d %H:%M:%S')
                print(f"   ⏰ Scheduled for: {scheduled_time_str}")
                
                success = self.schedule_email(
                    contact['email'],
                    subject,
                    body,
                    current_send_time
                )
                
                if success:
                    self.update_status(
                        row_num,
                        "Scheduled",
                        scheduled_time_str
                    )
                    print(f"   ✅ Successfully scheduled")
                    
                    next_time, interval = self.calculate_next_send_time(current_send_time)
                    print(f"   ⏭️  Next send in {interval} min")
                    current_send_time = next_time
                else:
                    self.update_status(row_num, "Error")
                    print(f"   ❌ Scheduling error")
                
                print()
                time.sleep(1)
                
            except KeyboardInterrupt:
                print("\n\n⚠️  Stopped by user...")
                print(f"✅ Processed: {idx-1} of {len(pending_contacts)}")
                print(f"📍 Last processed row: {contact['row_number']}")
                break
            except Exception as e:
                print(f"   ❌ Unexpected error: {e}")
                self.update_status(contact['row_number'], "Error")
                continue
        
        print("\n" + "="*50)
        print("🏁 CAMPAIGN COMPLETE")
        print("="*50)
        print(f"⏰ End time: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"✅ Successfully processed: {idx if 'idx' in locals() else 0}")
        print("\n💡 Check Gmail Scheduled folder for scheduled emails")


def main():
    """Main function"""
    print("\n" + "="*50)
    print("📧 COLD EMAIL AUTOMATION")
    print("="*50 + "\n")
    
    print("📊 Enter Google Sheets spreadsheet ID:")
    print("   (Example: 1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms)")
    spreadsheet_id = input("ID: ").strip()
    
    if not spreadsheet_id:
        print("❌ Spreadsheet ID not provided!")
        return
    
    sender = ColdEmailSender(spreadsheet_id)
    
    sender.authenticate_gmail()
    sender.authenticate_sheets()
    
    while True:
        print("\n" + "="*50)
        print("MENU")
        print("="*50)
        print("1. 📧 Send test email")
        print("2. 🚀 Start campaign (from beginning)")
        print("3. ▶️  Continue campaign (from specific row)")
        print("4. ⚙️  Change send intervals")
        print("5. 🚪 Exit")
        print("="*50)
        
        choice = input("\nSelect action (1-5): ").strip()
        
        if choice == '1':
            test_email = input("Enter test email (Enter = your main): ").strip()
            if not test_email:
                test_email = "me"
            sender.send_test_email(test_email)
            
        elif choice == '2':
            confirm = input("\n⚠️  Start campaign from beginning? (y/n): ").lower()
            if confirm == 'y':
                stop = input("Specify end row? (Enter = until end): ").strip()
                stop_row = int(stop) if stop else None
                sender.process_emails(start_row=2, stop_row=stop_row)
            
        elif choice == '3':
            start = input("From which row to start? ").strip()
            if start.isdigit():
                stop = input("Specify end row? (Enter = until end): ").strip()
                stop_row = int(stop) if stop else None
                sender.process_emails(start_row=int(start), stop_row=stop_row)
            else:
                print("❌ Invalid row number")
        
        elif choice == '4':
            min_int = input(f"Minimum interval (current: {sender.min_interval} min): ").strip()
            max_int = input(f"Maximum interval (current: {sender.max_interval} min): ").strip()
            if min_int.isdigit() and max_int.isdigit():
                sender.min_interval = int(min_int)
                sender.max_interval = int(max_int)
                print(f"✅ Intervals updated: {sender.min_interval}-{sender.max_interval} minutes")
            else:
                print("❌ Invalid values")
        
        elif choice == '5':
            print("\n👋 Goodbye!")
            break
        
        else:
            print("❌ Invalid choice, try again")


if __name__ == "__main__":
    main()
