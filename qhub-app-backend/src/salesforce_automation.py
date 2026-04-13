import os
import json
import time
import sys
from playwright.sync_api import sync_playwright

def mask_value(value, show_start=2, show_end=2):
    raw = "" if value is None else str(value)
    if len(raw) <= show_start + show_end:
        return "*" * len(raw)
    return f"{raw[:show_start]}{'*' * (len(raw) - show_start - show_end)}{raw[-show_end:]}"

def get_last_used_chrome_profile_path():
    """Get Chrome profile path for fallback"""
    user = os.environ.get("USERNAME")
    local_state_path = os.path.join(
        "C:\\Users", user, "AppData", "Local", "Google", "Chrome", "User Data", "Local State"
    )
 
    if not os.path.exists(local_state_path):
        return None
 
    try:
        with open(local_state_path, "r", encoding="utf-8") as f:
            data = json.load(f)
 
        profile_name = data.get("profile", {}).get("last_used", "Default")
        profile_path = os.path.join(
            "C:\\Users", user, "AppData", "Local", "Google", "Chrome", "User Data"
        )
        
        return profile_path if os.path.exists(profile_path) else None
    except:
        return None

def get_edge_profile_path():
    """Get Microsoft Edge profile path"""
    user = os.environ.get("USERNAME")
    edge_profile_path = os.path.join(
        "C:\\Users", user, "AppData", "Local", "Microsoft", "Edge", "User Data"
    )
    
    print("Edge profile path detected")
    return edge_profile_path if os.path.exists(edge_profile_path) else None

def get_browser_profile_path():
    """Try to get Edge profile first, fallback to Chrome"""
    # Try Edge first
    edge_path = get_edge_profile_path()
    if edge_path:
        return edge_path, "msedge"
    
    # Fallback to Chrome
    chrome_path = get_last_used_chrome_profile_path()
    if chrome_path:
        return chrome_path, "chrome"
    
    # No profile found
    return None, None

def upload_to_salesforce(csv_file_path, quote_number):
    """
    Upload CSV file to Salesforce using Playwright automation with Edge/Chrome
    """
    try:
        print(f"Starting Salesforce upload for quote: {mask_value(quote_number)}")
        print(f"File name: {os.path.basename(csv_file_path)}")
        
        # Check if file exists
        if not os.path.exists(csv_file_path):
            print("CSV file not found")
            return {"success": False, "error": f"CSV file not found: {csv_file_path}"}
        
        # Get browser profile and channel
        profile_path, browser_channel = get_browser_profile_path()
        
        if not profile_path:
            print("No browser profile found. Please ensure Edge or Chrome is installed.")
            return {"success": False, "error": "No browser profile found"}
        
        print(f"Using browser: {browser_channel}")
        print("Browser profile loaded")
        
        # Start Playwright
        playwright = sync_playwright().start()
        
        try:
            # Launch browser with persistent context
            browser = playwright.chromium.launch_persistent_context(
                user_data_dir=profile_path,
                headless=False,  # Keep visible for debugging
                channel=browser_channel,  # "msedge" or "chrome"
                timeout=60000,
                slow_mo=500,  # Add slight delay to see actions
                args=[
                    "--disable-blink-features=AutomationControlled",
                    "--disable-web-security",
                    "--disable-features=VizDisplayCompositor"
                ]
            )
            
            # Get or create page
            page = browser.pages[0] if browser.pages else browser.new_page()
            
            # Set viewport and user agent
            page.set_viewport_size({"width": 1920, "height": 1080})
            
            # Navigate to Salesforce
            print("Navigating to Salesforce...")
            page.goto("https://danfossonecrm.lightning.force.com/lightning/page/home", 
                     wait_until="networkidle", timeout=30000)
            
            # Wait for page to load completely
            time.sleep(3)
            
            # Search for the quote
            print(f"Searching for quote: {mask_value(quote_number)}")
            
            # Wait for search element and click
            search_label = page.get_by_label("Search", exact=True)
            search_label.wait_for(timeout=15000)
            search_label.click()
            
            # Fill search input
            search_input = page.get_by_placeholder("Search...")
            search_input.wait_for(timeout=10000)
            search_input.click()
            search_input.fill(quote_number)
            search_input.press("Enter")
            
            # Wait for search results
            print("Waiting for search results...")
            time.sleep(3)
            
            # Click on the quote
            print("Opening quote...")
            quote_link = page.get_by_role("link", name="Danfoss Quotes 1")
            quote_link.wait_for(timeout=15000)
            quote_link.click()
            
            # Wait for quote page to load
            time.sleep(3)
            
            # Click on the quote record
            quote_record = page.locator('[data-ownerid^="203:"]')
            quote_record.wait_for(timeout=15000)
            quote_record.click()
            
            # Wait for record to open
            time.sleep(2)
            
            # Add or Edit Lines
            print("Adding/Editing lines...")
            add_edit_button = page.get_by_role("button", name="Add or Edit Lines")
            add_edit_button.wait_for(timeout=15000)
            add_edit_button.click()
            
            # Wait for modal to load
            time.sleep(2)
            
            # Import Lines
            import_button = page.get_by_role("button", name="Import Lines")
            import_button.wait_for(timeout=15000)
            import_button.click()
            
            # Wait for file upload modal
            time.sleep(3)
            
            # Upload the CSV file
            print("Uploading CSV file...")
            file_input = page.locator("input[type='file']")
            file_input.wait_for(timeout=15000)
            file_input.set_input_files(csv_file_path)
            
            # Wait for upload to process
            print("Processing upload...")
            time.sleep(10)  # Allow time for processing
            
            # Close the import modal
            print("Saving changes...")
            close_button = page.get_by_role("button", name="Close", exact=True)
            close_button.wait_for(timeout=15000)
            close_button.click()
            
            # Wait before saving
            time.sleep(3)
            
            # Save the changes
            save_button = page.get_by_role("button", name="Save")
            save_button.wait_for(timeout=15000)
            save_button.click()
            
            # Wait for save to complete
            time.sleep(5)
            
            print("Salesforce upload completed successfully")
            
        finally:
            # Clean up
            if 'browser' in locals():
                browser.close()
            playwright.stop()
        
        return {"success": True, "message": "Upload completed successfully"}
        
    except Exception as e:
        print(f"Error during Salesforce upload: {str(e)}")
        
        # Clean up on error
        try:
            if 'browser' in locals():
                browser.close()
            if 'playwright' in locals():
                playwright.stop()
        except:
            pass
        
        return {"success": False, "error": str(e)}

def main():
    """Main function for testing the script standalone"""
    if len(sys.argv) != 3:
        print("Usage: python salesforce_automation.py <csv_file_path> <quote_number>")
        print("Example: python salesforce_automation.py 'C:\\temp\\Q123_ABC_CASE456.csv' 'Q-0186551'")
        sys.exit(1)
    
    csv_file_path = sys.argv[1]
    quote_number = sys.argv[2]
    
    print("Starting Salesforce automation")
    print(f"CSV File: {os.path.basename(csv_file_path)}")
    print(f"Quote Number: {mask_value(quote_number)}")
    
    result = upload_to_salesforce(csv_file_path, quote_number)
    
    if result["success"]:
        print(f"Success: {result['message']}")
    else:
        print(f"Error: {result['error']}")
    
    # Output JSON for Node.js to parse
    print(json.dumps(result))

if __name__ == "__main__":
    main()
