
import datetime
import ssl
from venv import logger
import aiohttp
import requests
from config import DefaultConfig
from azure.identity import ClientSecretCredential
from datetime import datetime
import json

cfg = DefaultConfig()

APP_TENANTID = cfg.APP_TENANTID

CLIENT_ID = cfg.APP_ID

CLIENT_SECRET = cfg.APP_PASSWORD

SHAREPOINT_SITE_URL = f"https://{cfg.SHAREPOINT_SITE_HOST}/{cfg.SHAREPOINT_SITE_PATH}"

PROCUREMENT_LIST_NAME = "Procurement Requests"

PO_LIST_NAME = "PurchaseOrder"

#! get access token

async def get_access_token():

    try:

        credential = ClientSecretCredential(tenant_id=APP_TENANTID,client_id=CLIENT_ID, client_secret=CLIENT_SECRET )

        token_data = credential.get_token("https://graph.microsoft.com/.default")

        return token_data.token

    except Exception as e:

        print("❌ Failed to get token:", e)

        return None

#! request id

async def get_next_request_id():
    
    token = await get_access_token()
    
    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)
    
    if not site_id:
        
        print("❌ Site ID not found")
        
        return "PR-2025-1"
    
    ssl_context = ssl.create_default_context()
    
    ssl_context.check_hostname = False
    
    ssl_context.verify_mode = ssl.CERT_NONE
    
    connector = aiohttp.TCPConnector(ssl=ssl_context)
    
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    
    # ! Get list ID
    
    list_id = None

    list_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

    async with aiohttp.ClientSession(connector=connector) as session:

        async with session.get(list_url, headers=headers) as resp:

            data = await resp.json()

            for lst in data.get("value", []):

                if lst.get("name") == PROCUREMENT_LIST_NAME:

                    list_id = lst.get("id")

                    break

        if not list_id:

            print("❌ List ID not found")

            return "PR-2025-1"

        #! Get all items (up to 5000) to find max RequestID

        items_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items?expand=fields&$top=5000"

        async with session.get(items_url, headers=headers) as resp:

            items_data = await resp.json()

            items = items_data.get("value", [])
            
            max_num = 0

            for item in items:

                rid = item["fields"].get("RequestID", "")

                # if rid.startswith("PR-2025-"):

                year = datetime.now().year

                if rid.startswith(f"PR-{year}-"):

                    try:

                        num = int(rid.split("-")[-1])

                        if num > max_num:

                            max_num = num

                    except:

                        continue

            year = datetime.now().year   # get current year

            next_id = max_num + 1

            return f"PR-{year}-{next_id:04d}"

#! get site id

async def get_site_id(host_name: str, site_path: str) -> str:

    token = await get_access_token()

    url = f"https://graph.microsoft.com/v1.0/sites/{host_name}:/{site_path}"

    headers = {"Authorization": f"Bearer {token}"}
    
    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    async with aiohttp.ClientSession(connector=connector) as session:

        async with session.get(url, headers=headers) as resp:

            if resp.status == 200:

                data = await resp.json()

                return data.get("id")

            return None

#! get user email

async def retrieve_user_email(user_id: str) -> str:

    token = await get_access_token()

    if not token:

        return None

    url = f"https://graph.microsoft.com/v1.0/users/{user_id}"

    headers = {"Authorization": f"Bearer {token}"}

    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    async with aiohttp.ClientSession(connector=connector) as session:

        async with session.get(url, headers=headers) as resp:

            if resp.status == 200:

                data = await resp.json()

                return data.get("mail") or data.get("userPrincipalName")

            return None

async def get_po_details(po_number):

    token = await get_access_token()
    
    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)

    ssl_context = ssl.create_default_context()
    
    ssl_context.check_hostname = False
    
    ssl_context.verify_mode = ssl.CERT_NONE
    
    connector = aiohttp.TCPConnector(ssl=ssl_context)

    headers = {"Authorization": f"Bearer {token}"}

    async with aiohttp.ClientSession(connector=connector) as session:

        list_id=None
        
        list_url=f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

        async with session.get(list_url,headers=headers) as resp:
            
            data=await resp.json()
            
            for lst in data.get("value",[]):
                
                if lst.get("name")==PO_LIST_NAME:
                    
                    list_id=lst.get("id")
                    
                    break

        items_url=f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items?expand=fields"

        async with session.get(items_url,headers=headers) as resp:
            
            data=await resp.json()

            for item in data.get("value",[]):
                
                f=item.get("fields",{})

                if str(f.get("POID","")).strip().lower() == po_number.strip().lower():
                    
                    return {
                        "RequestID":f.get("requestID"),
                        "ItemName":f.get("Title"),
                        "Quantity":f.get("quantity"),
                        "Category":f.get("Category")
                    }

    return None

#! getting procurement request details and vendor request details for storing in po list

async def get_request_details(request_id: str):

    token = await get_access_token()
    
    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)

    ssl_context = ssl.create_default_context()
    
    ssl_context.check_hostname = False
    
    ssl_context.verify_mode = ssl.CERT_NONE
    
    connector = aiohttp.TCPConnector(ssl=ssl_context)

    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}

    async with aiohttp.ClientSession(connector=connector) as session:

        list_id = None
        
        list_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

        async with session.get(list_url, headers=headers) as resp:
            data = await resp.json()
            for lst in data.get("value", []):
                if lst.get("name") == PROCUREMENT_LIST_NAME:
                    list_id = lst.get("id")
                    break

        items_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items?expand=fields"

        async with session.get(items_url, headers=headers) as resp:
            
            data = await resp.json()

            for item in data.get("value", []):
                f = item.get("fields", {})

                if f.get("RequestID") == request_id:
                    return {
                        "ItemName": f.get("Title"),
                        "Quantity": f.get("quantity"),
                        "Category": f.get("Category")
                    }

    return {}

#! insert procurement request

async def insert_procurement_request(payloads, requester_id="", requester_email="",status="Draft"):

    token = await get_access_token()

    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)

    if not site_id:

        print("❌ Site ID not found")

        return None

    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}



    async with aiohttp.ClientSession(connector=connector) as session:

        #! get list id dynamically

        list_id = None

        list_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

        async with session.get(list_url, headers=headers) as resp:

            data = await resp.json()

            for lst in data.get("value", []):

                if lst.get("name") == PROCUREMENT_LIST_NAME:

                    list_id = lst.get("id")

                    break

        if not list_id:

            print("❌ List ID not found")

            return None

        useremail = await retrieve_user_email(requester_email)

        create_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items"

        payload = {

            "fields": {

                "Title":payloads["item_name"],

                "Requester": useremail or "",

                "Category": payloads["department"],

                "Status": status,

                "RequestID": payloads["request_id"],

                "RequesterEmail": useremail or "",

                "Quantity":payloads["quantity"]

            }

        }

        async with session.post(create_url, headers=headers, json=payload) as resp:

            if resp.status in [200, 201]:

                data = await resp.json()

                print("✅ Request inserted:", data)

                return data

            else:

                error_text = await resp.text()

                print("❌ Failed to insert request:", resp.status, error_text)

                return None

async def update_request_status(request_id: str, status: str):

    token = await get_access_token()

    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)

    if not site_id:

        print("❌ Site ID not found")

        return None

    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    headers = { "Authorization": f"Bearer {token}", "Content-Type": "application/json" }



    async with aiohttp.ClientSession(connector=connector) as session:

        #!Get list ID using exact list name

        list_id = None

        list_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

        async with session.get(list_url, headers=headers) as resp:

            data = await resp.json()

            for lst in data.get("value", []):

                if lst.get("name") == "Procurement Requests":  # exact list name

                    list_id = lst.get("id")

                    break

        if not list_id:

            print("❌ List ID not found")

            return None



        #!Get all items with fields

        items_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items?expand=fields"

        async with session.get(items_url, headers=headers) as resp:

            items_data = await resp.json()

            items = items_data.get("value", [])



            #!Find the item with matching RequestID

            item_to_update = None

            for item in items:

                fields = item.get("fields", {})

                if fields.get("RequestID") == request_id:

                    item_to_update = item

                    break

            if not item_to_update:

                print(f"❌ No item found with RequestID {request_id}")

                return None

            item_id = item_to_update["id"]

            print(f"✅ Found Item ID: {item_id}, updating Status to '{status}'")

            #! Update Status

            update_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items/{item_id}/fields"

            payload = {"Status": status}

            async with session.patch(update_url, headers=headers, json=payload) as patch_resp:

                if patch_resp.status in [200, 201]:

                    data = await patch_resp.json()

                    print("✅ Status updated successfully:", data)

                    return data

                else:

                    text = await patch_resp.text()

                    print(f"❌ Failed to update Status. Status code: {patch_resp.status}, Response: {text}")

                    return None

#! create purchase order

async def create_purchase_order(po_data):

    token = await get_access_token()

    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)

    if not site_id:

        print("❌ Site ID not found")

        return None

    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    headers = {"Authorization": f"Bearer {token}","Content-Type": "application/json"}


    async with aiohttp.ClientSession(connector=connector) as session:

        # get list id dynamically

        list_id = None

        list_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

        async with session.get(list_url, headers=headers) as resp:

            print("STATUS:", resp.status)

            print("RESPONSE:", await resp.text())

            data_json = await resp.json()

            for lst in data_json.get("value", []):

                if lst.get("name") == PO_LIST_NAME or lst.get("displayName") == PO_LIST_NAME:

                    list_id = lst.get("id")

                    break

        if not list_id:

            print("❌ PO List not found")

            return None

        create_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items"

        payload = {

        "fields": {

        "Title": po_data.get("item_name",""),

        "POID": po_data["po_number"],

        "requestID": po_data["request_id"],

        "VendorName": po_data["vendor"],

        "Amount": po_data.get("amount",0),

        "quantity": po_data.get("quantity",0),

        "validity": po_data.get("validity",0),

        "PODate": datetime.now().strftime("%Y-%m-%d"),

        "Status": "Issued",

        "Category": po_data.get("category","")

        }

    }

        async with session.post(create_url, headers=headers, json=payload) as resp:

            if resp.status in [200, 201]:

                result = await resp.json()

                print("✅ Purchase Order Created:", result)

                return result

            else:

                error = await resp.text()

                print("❌ Failed to create PO:", error)

                return None
            
import ssl
import aiohttp
from datetime import datetime
from config import DefaultConfig
from azure.identity import ClientSecretCredential

cfg = DefaultConfig()

APP_TENANTID = cfg.APP_TENANTID

CLIENT_ID = cfg.APP_ID

CLIENT_SECRET = cfg.APP_PASSWORD

SHAREPOINT_SITE_URL = f"https://{cfg.SHAREPOINT_SITE_HOST}/{cfg.SHAREPOINT_SITE_PATH}"

# List Names

PROCUREMENT_LIST_NAME = "Procurement Requests"

PO_LIST_NAME = "PurchaseOrder"

VENDOR_LIST_NAME = "RequestVendors"

#! get access token

async def get_access_token():

    try:

        credential = ClientSecretCredential(

            tenant_id=APP_TENANTID,

            client_id=CLIENT_ID,

            client_secret=CLIENT_SECRET

        )

        token_data = credential.get_token("https://graph.microsoft.com/.default")

        return token_data.token

    except Exception as e:

        print("❌ Failed to get token:", e)

        return None


#! get site id

async def get_site_id(host_name: str, site_path: str) -> str:

    token = await get_access_token()

    url = f"https://graph.microsoft.com/v1.0/sites/{host_name}:/{site_path}"

    headers = {"Authorization": f"Bearer {token}"}

    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)



    async with aiohttp.ClientSession(connector=connector) as session:

        async with session.get(url, headers=headers) as resp:

            if resp.status == 200:

                data = await resp.json()

                return data.get("id")

            return None


async def get_all_vendor_quotes(request_id: str):

    token = await get_access_token()

    site_id = await get_site_id(cfg.SHAREPOINT_SITE_HOST, cfg.SHAREPOINT_SITE_PATH)

    if not site_id:

        return []

    ssl_context = ssl.create_default_context()

    ssl_context.check_hostname = False

    ssl_context.verify_mode = ssl.CERT_NONE

    connector = aiohttp.TCPConnector(ssl=ssl_context)

    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}

   

    async with aiohttp.ClientSession(connector=connector) as session:

        # 1. Find the list_id

        list_id = None

        list_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists"

        async with session.get(list_url, headers=headers) as resp:

            data = await resp.json()

            for lst in data.get("value", []):

                if lst.get("name") == VENDOR_LIST_NAME or lst.get("displayName") == VENDOR_LIST_NAME:

                    list_id = lst.get("id")

                    break

       

        if not list_id:

            print(f"❌ List '{VENDOR_LIST_NAME}' not found")

            return []

        # 2. Get all items

        items_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/lists/{list_id}/items?expand=fields"

        async with session.get(items_url, headers=headers) as resp:

            if resp.status != 200:

                return []

            data = await resp.json()

            all_quotes = []

            target_rid = str(request_id).strip().lower()

            for item in data.get("value", []):

                f = item.get("fields", {})

                # --- NEW LOGIC: PARSE NOTES JSON ---

                notes_raw = f.get("Notes", "")

                vendor_json = {}

                if notes_raw:

                    try:

                        vendor_json = json.loads(notes_raw)

                    except:

                        vendor_json = {}

                # Check RequestID in Column OR inside the Notes JSON

                sp_rid = str(f.get("RequestID") or vendor_json.get("RequestID") or "").strip().lower()

                if sp_rid == target_rid:

                   actual_name = vendor_json.get("VendorName") or f.get("VendorName") or f.get("Title")

                   item_name = f.get("Title") or vendor_json.get("ItemName")

                   quantity = int(f.get("Quantity") or vendor_json.get("Quantity") or 0)

                   category = f.get("Category") or vendor_json.get("Category")

                   all_quotes.append({
                       
                       "VendorName": actual_name,
                       "QuoteAmount": int(vendor_json.get("TotalPrice") or 0),
                       "Validity": int(vendor_json.get("ValidityDays") or 0),
                       "Delivery": int(vendor_json.get("DeliveryDays") or 0),
                       "ItemName": item_name,
                       "Quantity": quantity,
                       "Category": category,
                       "Status": f.get("ComparisonStatus"),
                       "Notes": notes_raw })
                   
            print(f"✅ Found {len(all_quotes)} quotes for {request_id}")

            return all_quotes



    