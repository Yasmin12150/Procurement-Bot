import requests
import os
from config import DefaultConfig

CONFIG = DefaultConfig()

def upload_to_sharepoint(file_path, request_id):
    # 1. Get Access Token
    token_url = f"https://login.microsoftonline.com/{CONFIG.APP_TENANTID}/oauth2/v2.0/token"
    token_data = {
        "grant_type": "client_credentials",
        "client_id": CONFIG.APP_ID,
        "client_secret": CONFIG.APP_PASSWORD,
        "scope": "https://graph.microsoft.com/.default",
    }
    token_res = requests.post(token_url, data=token_data).json()
    access_token = token_res.get("access_token")

    # 2. Prepare Upload URL
    filename = os.path.basename(file_path)
    site_id = "chandrudemo.sharepoint.com,17a464a6-8024-44d4-98d8-f4966b89d8c0,54ef3fc3-9dd1-4cbb-9254-c309c7800b13"
    
    # Matches your folder: Documents > ComparisonReports
    upload_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive/root:/ComparisonReports/{filename}:/content"

    # 3. Upload the File
    headers = {"Authorization": f"Bearer {access_token}", "Content-Type": "application/octet-stream"}
    with open(file_path, "rb") as f:
        upload_res = requests.put(upload_url, headers=headers, data=f).json()

    # 4. Get the ID (needed for sharing)
    item_id = upload_res.get("id") 
    
    # 5. Create a link for the organization (Samy T)
    share_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive/items/{item_id}/createLink"
    share_payload = {
        "type": "view", 
        "scope": "organization" 
    }
    
    # Use the same headers (with the token) to create the link
    share_response = requests.post(share_url, headers={"Authorization": f"Bearer {access_token}"}, json=share_payload).json()
    
    # 6. Return the SHARING link (This is the only return you need!)
    return share_response.get("link", {}).get("webUrl", upload_res.get("webUrl"))