from fastapi import FastAPI
from appscript import app, k

# Initialize the FastAPI app
api = FastAPI()

# This is your API endpoint that Retool will call
@api.get("/emails")
def get_outlook_emails():
    emails_list = []
    
    try:
        # Connect to the Outlook application on your Mac
        outlook = app("Microsoft Outlook")
        
        # --- IMPORTANT: CHANGE THIS TO YOUR FOLDER NAME ---
        # Find a specific folder, e.g., "Newsletters" or "Inbox"
        target_folder = outlook.mail_folders["Daily Reading"]
        
        # Get the last 10 messages from that folder
        messages = target_folder.messages.get()
        
        # Loop through the most recent 10 emails
        for message in messages[:10]:
            emails_list.append({
                "subject": message.subject(),
                "sender": message.sender.get().name(),
                "content": message.content()
            })
            
        return {"feed": emails_list}

    except Exception as e:
        # Return an error if something goes wrong (e.g., folder not found)
        return {"error": str(e)}

# To run this script, save it and type 'uvicorn outlook_api:api --reload' in your terminal.