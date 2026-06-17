import os
import json
import random
import datetime
import pandas as pd
from time import sleep
from playwright.sync_api import sync_playwright, TimeoutError

def get_random_delay():
    # Add random delays (2-5 seconds) between actions to avoid bans 
    return random.uniform(2.0, 5.0)

def main():
    # File paths
    contacts_file = 'contact.xlsx'
    screenshot_dir = 'screenshots'
    
    # Generate dated report filenames 
    today_str = datetime.date.today().strftime("%Y-%m-%d")
    report_excel = f'whatsapp_report_{today_str}.xlsx'
    report_json = f'whatsapp_report_{today_str}.json'

    # Create screenshot directory if it doesn't exist
    if not os.path.exists(screenshot_dir):
        os.makedirs(screenshot_dir)

    # 1. Read contacts from Excel [cite: 12]
    try:
        df = pd.read_excel(contacts_file)
    except Exception as e:
        print(f"Error reading {contacts_file}. Make sure the file exists in this folder.")
        return

    results = []

    with sync_playwright() as p:
        # Launch browser with persistent context to save the login session
        user_data_dir = "./whatsapp_session"
        browser = p.chromium.launch_persistent_context(
            user_data_dir=user_data_dir,
            headless=False, # Must be False to interact with WhatsApp Web [cite: 6]
            viewport={'width': 1280, 'height': 720}
        )
        
        page = browser.new_page()
        page.goto('https://web.whatsapp.com/')
        
        print("Waiting for WhatsApp Web to load...")
        print("If this is your first run, please scan the QR code. [cite: 11]")
        
        try:
            # Wait for the main chat pane to appear to confirm login is successful
            page.wait_for_selector('div[id="pane-side"]', timeout=60000)
            print("Logged in successfully!")
        except TimeoutError:
            print("Login timed out. Please run the script again and scan the QR code.")
            return

        # Loop through each contact [cite: 13]
        for index, row in df.iterrows():
            name = str(row['Name'])
            raw_phone = str(row['Phone']).strip().replace('+', '').replace(' ', '')
            
            # Handle empty messages by providing a fallback
            raw_msg = str(row.get('Message', 'Hello {name}'))
            if pd.isna(row.get('Message')):
                raw_msg = 'Hello {name}'
                
            # Personalize the message [cite: 13]
            message = raw_msg.replace('{name}', name)
            
            print(f"\nProcessing contact: {name} ({raw_phone})")
            
            # Navigate directly to the chat
            page.goto(f'https://web.whatsapp.com/send?phone={raw_phone}')
            
            try:
                # Wait for the chat text box to become available [cite: 20, 22]
                chat_box = page.wait_for_selector('div[contenteditable="true"][data-tab="10"], div[title="Type a message"]', timeout=30000)
                sleep(get_random_delay()) 
                
                # Type and send the personalized message [cite: 22]
                chat_box.fill(message)
                sleep(1)
                page.keyboard.press('Enter')
                print(f"Message sent to {name}.")
                
                # Wait for the message to be sent (Look for the single or double ticks) [cite: 13]
                page.wait_for_selector('span[data-icon="msg-check"], span[data-icon="msg-dblcheck"]', timeout=15000)
                sleep(get_random_delay()) 
                
                # Take a screenshot of the sent message [cite: 13]
                screenshot_path = os.path.join(screenshot_dir, f"sent_{name}.png")
                page.screenshot(path=screenshot_path)
                print(f"Screenshot saved: {screenshot_path}")
                
                # Smart Data Extraction: Extract the last 3 messages from the chat 
                # 'message-in' targets received messages, 'message-out' targets sent messages. 
                message_elements = page.locator('div.message-in span.selectable-text, div.message-out span.selectable-text').all_inner_texts()
                
                valid_messages = [msg for msg in message_elements if msg.strip()]
                last_3_messages = valid_messages[-3:] if len(valid_messages) >= 3 else valid_messages
                
                status = "Success"
                
            except Exception as e:
                # Error handling so the run does not crash [cite: 24]
                print(f"Failed to process {name}: {e}")
                status = "Failed"
                last_3_messages = []
                screenshot_path = "N/A"
                
            # Save the sent status for each contact in the report [cite: 25]
            results.append({
                "Name": name,
                "Phone": raw_phone,
                "Sent_Message": message,
                "Status": status,
                "Screenshot_Path": screenshot_path,
                "Extracted_Messages": " | ".join(last_3_messages)
            })
            
            sleep(get_random_delay())
            
        browser.close()

    # Save everything in a report as both JSON and Excel [cite: 15]
    report_df = pd.DataFrame(results)
    
    report_df.to_excel(report_excel, index=False)
    print(f"\nExcel summary saved to {report_excel} ")
    
    with open(report_json, 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=4)
    print(f"JSON details saved to {report_json} ")

if __name__ == "__main__":
    main()