#!/usr/bin/env python3
"""
Jenkins Release Data Extractor for Outlook
This script connects to local Outlook application and extracts Jenkins release notification data to CSV.

Requirements:
- Windows machine with Outlook installed and logged in
- pywin32 package: pip install pywin32
- Outlook application running (or will be started automatically)

Author: AI Assistant
Date: 2024
"""

import win32com.client
import csv
import re
import os
from datetime import datetime, timedelta


class OutlookJenkinsExtractor:
    """
    Extracts Jenkins release notification data from Outlook emails
    """
    
    def __init__(self):
        """Initialize the Outlook connection"""
        self.outlook = None
        self.namespace = None
        self.inbox = None
        
    def connect_to_outlook(self):
        """
        Connect to local Outlook application via COM interface
        
        Returns:
            bool: True if connection successful, False otherwise
        """
        try:
            print("🔗 Connecting to Outlook...")
            
            # Create Outlook application object
            self.outlook = win32com.client.Dispatch("Outlook.Application")
            
            # Get the MAPI namespace
            self.namespace = self.outlook.GetNamespace("MAPI")
            
            # Get the Inbox folder (folder index 6 is typically Inbox)
            self.inbox = self.namespace.GetDefaultFolder(6)
            
            print(f"✅ Connected to Outlook successfully")
            print(f"📧 Inbox folder: {self.inbox.Name}")
            print(f"📊 Total emails in inbox: {self.inbox.Items.Count}")
            
            return True
            
        except Exception as e:
            print(f"❌ Failed to connect to Outlook: {str(e)}")
            print("💡 Make sure Outlook is installed and you're logged in")
            return False
    
    def get_jenkins_emails(self, days_back=30, sender_filter=None, subject_filter=None):
        """
        Get Jenkins emails from Outlook inbox
        
        Args:
            days_back (int): Number of days to look back for emails
            sender_filter (str): Filter by sender email (e.g., 'svjenkins@seutsvtstbt01.int.tele2.com')
            subject_filter (str): Filter by subject keywords (e.g., 'Jenkins', 'Build', 'Release')
            
        Returns:
            list: List of Outlook mail items matching the criteria
        """
        try:
            print(f"\n🔍 Searching for Jenkins emails...")
            print(f"📅 Looking back {days_back} days")
            
            # Calculate date range
            end_date = datetime.now()
            start_date = end_date - timedelta(days=days_back)
            
            # Get all emails from inbox
            emails = self.inbox.Items
            
            # Sort by received time (newest first)
            emails.Sort("[ReceivedTime]", True)
            
            jenkins_emails = []
            
            # Filter emails
            for email in emails:
                try:
                    # Check if email has required attributes
                    if not hasattr(email, 'ReceivedTime') or not hasattr(email, 'Subject'):
                        continue
                    
                    # Check date range
                    if email.ReceivedTime < start_date:
                        break  # Since emails are sorted by date, we can break here
                    
                    # Apply sender filter if specified
                    if sender_filter:
                        sender_email = getattr(email, 'SenderEmailAddress', '').lower()
                        if sender_filter.lower() not in sender_email:
                            continue
                    
                    # Apply subject filter if specified
                    if subject_filter:
                        subject = getattr(email, 'Subject', '').lower()
                        if subject_filter.lower() not in subject:
                            continue
                    
                    # If we get here, email matches our criteria
                    jenkins_emails.append(email)
                    
                except Exception as e:
                    # Skip emails that cause errors (might be corrupted or special items)
                    continue
            
            print(f"✅ Found {len(jenkins_emails)} Jenkins emails")
            
            # Show sample of found emails
            if jenkins_emails:
                print(f"\n📋 Sample of found emails:")
                for i, email in enumerate(jenkins_emails[:5]):
                    try:
                        subject = getattr(email, 'Subject', 'No Subject')[:50]
                        received_time = getattr(email, 'ReceivedTime', 'Unknown')
                        print(f"   {i+1}. {subject}... ({received_time.strftime('%Y-%m-%d %H:%M') if hasattr(received_time, 'strftime') else received_time})")
                    except:
                        print(f"   {i+1}. [Email details unavailable]")
                
                if len(jenkins_emails) > 5:
                    print(f"   ... and {len(jenkins_emails) - 5} more")
            
            return jenkins_emails
            
        except Exception as e:
            print(f"❌ Error searching for emails: {str(e)}")
            return []
    
    def extract_release_data(self, email):
        """
        Extract release data from a single email
        
        Args:
            email: Outlook mail item
            
        Returns:
            dict: Extracted data with keys 'ReleaseCode', 'JiraID', 'Description'
        """
        # Initialize result with empty values
        result = {
            'ReleaseCode': '',
            'JiraID': '',
            'Description': '',
            'Subject': '',
            'ReceivedTime': '',
            'Sender': ''
        }
        
        try:
            # Get basic email information
            result['Subject'] = getattr(email, 'Subject', '')
            result['Sender'] = getattr(email, 'SenderEmailAddress', '')
            
            received_time = getattr(email, 'ReceivedTime', None)
            if received_time and hasattr(received_time, 'strftime'):
                result['ReceivedTime'] = received_time.strftime('%Y-%m-%d %H:%M:%S')
            
            # Get email body
            body = getattr(email, 'Body', '')
            
            if not body:
                print(f"⚠️  No body content found in email: {result['Subject'][:30]}...")
                return result
            
            # Extract Release Code
            release_code_match = re.search(r'Release Code:\s*([^\r\n]+)', body, re.IGNORECASE)
            if release_code_match:
                result['ReleaseCode'] = release_code_match.group(1).strip()
            
            # Extract Jira Ticket ID
            jira_match = re.search(r'Jira:\s*([^\r\n]+)', body, re.IGNORECASE)
            if jira_match:
                result['JiraID'] = jira_match.group(1).strip()
            
            # Extract Description
            description_match = re.search(r'Description:\s*([^\r\n]+)', body, re.IGNORECASE)
            if description_match:
                result['Description'] = description_match.group(1).strip()
            
            # Alternative patterns if the primary ones don't match
            if not result['ReleaseCode']:
                # Try to find version patterns like v1.2.3, version 1.2.3, etc.
                version_match = re.search(r'(?:version|release|build)[\s:]*v?(\d+\.\d+(?:\.\d+)?)', body, re.IGNORECASE)
                if version_match:
                    result['ReleaseCode'] = version_match.group(1)
            
            if not result['JiraID']:
                # Try to find Jira ticket patterns like ABC-123, PROJ-456, etc.
                jira_ticket_match = re.search(r'([A-Z]{2,10}-\d+)', body)
                if jira_ticket_match:
                    result['JiraID'] = jira_ticket_match.group(1)
            
            if not result['Description']:
                # Try to extract from subject if description not found in body
                result['Description'] = result['Subject']
            
        except Exception as e:
            print(f"⚠️  Error extracting data from email: {str(e)}")
        
        return result
    
    def process_jenkins_emails(self, days_back=30, sender_filter="svjenkins@seutsvtstbt01.int.tele2.com", subject_filter=None):
        """
        Process all Jenkins emails and extract release data
        
        Args:
            days_back (int): Number of days to look back
            sender_filter (str): Sender email to filter by
            subject_filter (str): Subject keywords to filter by
            
        Returns:
            list: List of extracted release data dictionaries
        """
        # Get Jenkins emails
        jenkins_emails = self.get_jenkins_emails(days_back, sender_filter, subject_filter)
        
        if not jenkins_emails:
            print("❌ No Jenkins emails found matching the criteria")
            return []
        
        print(f"\n📝 Extracting release data from {len(jenkins_emails)} emails...")
        
        extracted_data = []
        
        for i, email in enumerate(jenkins_emails, 1):
            print(f"   Processing email {i}/{len(jenkins_emails)}...", end=" ")
            
            try:
                data = self.extract_release_data(email)
                extracted_data.append(data)
                
                # Show what we extracted
                release_code = data['ReleaseCode'] or 'N/A'
                jira_id = data['JiraID'] or 'N/A'
                print(f"✅ Release: {release_code}, Jira: {jira_id}")
                
            except Exception as e:
                print(f"❌ Error: {str(e)}")
                continue
        
        print(f"\n✅ Successfully processed {len(extracted_data)} emails")
        return extracted_data
    
    def save_to_csv(self, data, filename="jenkins_release_data.csv"):
        """
        Save extracted data to CSV file
        
        Args:
            data (list): List of release data dictionaries
            filename (str): Output CSV filename
        """
        if not data:
            print("❌ No data to save")
            return
        
        try:
            print(f"\n💾 Saving data to {filename}...")
            
            # Define CSV headers
            headers = ['ReleaseCode', 'JiraID', 'Description', 'Subject', 'ReceivedTime', 'Sender']
            
            with open(filename, 'w', newline='', encoding='utf-8') as csvfile:
                writer = csv.DictWriter(csvfile, fieldnames=headers)
                
                # Write headers
                writer.writeheader()
                
                # Write data
                for row in data:
                    writer.writerow(row)
            
            print(f"✅ Data saved successfully to {filename}")
            print(f"📊 Saved {len(data)} records")
            
            # Show file location
            full_path = os.path.abspath(filename)
            print(f"📁 File location: {full_path}")
            
        except Exception as e:
            print(f"❌ Error saving to CSV: {str(e)}")


def main():
    """
    Main function to run the Jenkins email extraction
    """
    print("🚀 Jenkins Release Data Extractor for Outlook")
    print("=" * 60)
    print("Target sender: svjenkins@seutsvtstbt01.int.tele2.com")
    print("Target mailbox: Local Outlook application")
    print()
    
    # Create extractor instance
    extractor = OutlookJenkinsExtractor()
    
    # Connect to Outlook
    if not extractor.connect_to_outlook():
        print("\n❌ Failed to connect to Outlook. Exiting...")
        return
    
    # Configuration
    days_back = 30  # Look back 30 days
    sender_filter = "svjenkins@seutsvtstbt01.int.tele2.com"  # Jenkins sender email
    subject_filter = None  # No subject filter (optional: use "jenkins" or "build")
    
    print(f"\n⚙️ Configuration:")
    print(f"   📅 Days to look back: {days_back}")
    print(f"   📧 Sender filter: {sender_filter}")
    print(f"   📝 Subject filter: {subject_filter or 'None'}")
    
    # Process emails
    try:
        extracted_data = extractor.process_jenkins_emails(days_back, sender_filter, subject_filter)
        
        if extracted_data:
            # Save to CSV
            extractor.save_to_csv(extracted_data)
            
            # Show summary
            print(f"\n📈 Summary:")
            print(f"   📧 Total emails processed: {len(extracted_data)}")
            
            # Count non-empty fields
            release_codes = sum(1 for item in extracted_data if item['ReleaseCode'])
            jira_ids = sum(1 for item in extracted_data if item['JiraID'])
            descriptions = sum(1 for item in extracted_data if item['Description'])
            
            print(f"   🔢 Release codes found: {release_codes}")
            print(f"   🎫 Jira IDs found: {jira_ids}")
            print(f"   📝 Descriptions found: {descriptions}")
            
            print(f"\n✅ Extraction completed successfully!")
            print(f"📄 Check jenkins_release_data.csv for results")
            
        else:
            print(f"\n⚠️  No data extracted. Check if:")
            print(f"   • Jenkins emails exist in your inbox")
            print(f"   • Sender email is correct: {sender_filter}")
            print(f"   • Email format contains 'Release Code:', 'Jira:', 'Description:' fields")
            
    except Exception as e:
        print(f"\n❌ Unexpected error: {str(e)}")
        print("💡 Make sure Outlook is running and accessible")


if __name__ == "__main__":
    main() 