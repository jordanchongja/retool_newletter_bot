import requests
import msal
import json
import atexit
import os
import pathlib
from datetime import datetime, timedelta

# --- CONFIGURATION ---
# 1. Get this from your Azure App Registration (must be for a personal account)
CLIENT_ID = "cb1d08a1-cb60-4648-af28-5919c724dd7b" 
SCOPES = ["Mail.Read", "User.Read"] # The permissions your app needs

# 2. Get this from your Retool Workflow's Webhook Trigger
RETOOL_WEBHOOK_URL = "https://api.retool.com/v1/workflows/60b5777c-5336-4363-9b70-761a7e40fb97/startTrigger"

# 3. How far back to look for emails
TIME_WINDOW_HOURS = 24 
EMAIL_LIMIT = 100
# --- END CONFIGURATION ---


# --- MSAL TOKEN CACHE SETUP ---
SCRIPT_DIR = pathlib.Path("/Users/jordanchong/00)Quant_Scripts/")
CACHE_FILE = SCRIPT_DIR / "token_cache.bin"

cache = msal.SerializableTokenCache()

# Attempt to load the cache from the file at the start
try:
    with open(CACHE_FILE, "r") as f:
        cache.deserialize(f.read())
except FileNotFoundError:
    pass

def save_cache():
    if cache.has_state_changed:
        with open(CACHE_FILE, "w") as f:
            f.write(cache.serialize())

atexit.register(save_cache)
# --- END CACHE SETUP ---


# --- MAIN SCRIPT LOGIC ---
app = msal.PublicClientApplication(
    CLIENT_ID,
    authority="https://login.microsoftonline.com/consumers", # Use 'consumers' for personal accounts
    token_cache=cache
)

# Try to get the token silently; if it fails, it will prompt for interactive login
accounts = app.get_accounts()
result = None
if accounts:
    result = app.acquire_token_silent(SCOPES, account=accounts[0])

if not result:
    print("No suitable token in cache. A browser window will open for you to log in.")
    result = app.acquire_token_interactive(scopes=SCOPES)

if "access_token" in result:
    access_token = result["access_token"]
    print("✅ Successfully authenticated with Microsoft Graph.")
    
    # 1. FETCH EMAILS
    headers = {'Authorization': 'Bearer ' + access_token}
    
    # Calculate the time window for the filter
    time_filter = (datetime.utcnow() - timedelta(hours=TIME_WINDOW_HOURS)).strftime('%Y-%m-%dT%H:%M:%SZ')
    
    # Microsoft Graph API endpoint to get messages
    graph_url = f"https://graph.microsoft.com/v1.0/me/mailFolders/Inbox/messages?$filter=receivedDateTime ge {time_filter}&$select=subject,body&$top={EMAIL_LIMIT}"    
    response = requests.get(graph_url, headers=headers)
    emails = response.json().get('value', [])
    
    if not emails:
        print("ℹ️ No new emails found in the last 24 hours. Exiting.")
        exit()
        
    print(f"📧 Found {len(emails)} new email(s).")
    

    # 2. TRIGGER RETOOL WORKFLOW
    print("🚀 Triggering Retool workflow...")
    emails_payload = emails
    
    try:
        retool_response = requests.post(
            RETOOL_WEBHOOK_URL,
            json=emails_payload,
            headers={
                'Content-Type': 'application/json',
                'X-Workflow-Api-Key': 'retool_wk_c9d444925b304624be65c8c025fe44c3'
                }
            
        )
        retool_response.raise_for_status() # This will raise an error for bad status codes (4xx or 5xx)
        print("✅ Retool workflow triggered successfully!")
        
    except requests.exceptions.HTTPError as err:
        print(f"❌ Error triggering Retool workflow: {err}")
        print(f"Response Body: {retool_response.text}")

else:
    print("❌ Authentication failed. Could not get access token.")
    print(result.get("error"))
    print(result.get("error_description"))