
from botbuilder.core import ActivityHandler, TurnContext
from botbuilder.schema import Activity
from config import DefaultConfig
from cards.employeecard import get_welcome_card, get_procurement_form
from cards.managercard import get_approval_card, get_manual_selection_card
from services.graphservice import (
    get_all_vendor_quotes,
    get_next_request_id,
    get_po_details,
    get_request_details,
    insert_procurement_request,
    update_request_status,
    create_purchase_order
)
import shared
import datetime

cfg = DefaultConfig()

class Procurement(ActivityHandler):

    def __init__(self, adapter):
        self.adapter = adapter

    async def on_message_activity(self, turn_context: TurnContext):
        
        text = (turn_context.activity.text or "").lower().strip()

        # ---------------- CARD SUBMISSIONS ----------------

        if turn_context.activity.value:
            
            data = turn_context.activity.value
            
            if data.get("action") == "ExistingRequest":
                
                await turn_context.send_activity("Enter PO Number")
                
                return

            # ---------------- MANUAL VENDOR SELECTION ----------------

            if data.get("action") == "approve_selection":
                
                final_vendor = data.get("selected_vendor")
                
                request_id = data.get("request_id")
                
                await turn_context.send_activity(f"⏳ Processing PO for **{final_vendor}** (Request {request_id})...")
                
                all_quotes = await get_all_vendor_quotes(request_id)
                
                selected_quote = next((q for q in all_quotes 
                                           
                            if str(q.get("VendorName")).strip().lower() == str(final_vendor).strip().lower()),None,)
                
                request_details = await get_request_details(request_id)

                if selected_quote:
                    
                    generated_po = f"PO-{request_id}-{datetime.datetime.now().strftime('%S')}"
                    
                    po_payload = {
                        "po_number": generated_po,
                        "request_id": request_id,
                        "vendor": final_vendor,
                        "amount": selected_quote.get("QuoteAmount",0),
                        "item_name": request_details.get("ItemName",""),
                        "quantity": request_details.get("Quantity",0),
                        "category": request_details.get("Category",""),
                        "validity": selected_quote.get("Validity",0),
                        "status": "Issued"
                    }
                    success = await create_purchase_order(po_payload)
                    if success:

                        await update_request_status(request_id, "Issued")
                        
                        await turn_context.send_activity(f"✅ Purchase Order {generated_po} Created!")

                    else:

                        await turn_context.send_activity("❌ Failed to create PO record.")

                else:

                    await turn_context.send_activity(f"❌ Could not find quote details for {final_vendor}")
                return

            # ---------------- AI FINAL DECISION ----------------

            if data.get("type") == "vendor_final_decision":

                decision = data.get("decision")
                request_id = data.get("request_id")

                if decision == "approved":

                    generated_po = f"PO-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"
                    po_payload = {
                        "po_number": generated_po,
                        "request_id": request_id,
                        "vendor": data.get("vendor",""),
                        "amount": data.get("amount",0),
                        "item_name": data.get("item_name","Procured Item"),
                        "quantity": data.get("quantity",0),
                        "validity": data.get("validity",0)
                    }
                    success = await create_purchase_order(po_payload)
                    if success:

                       await update_request_status(request_id, "Issued")
                       await turn_context.send_activity(f"✅ AI Selection Confirmed. PO Created: {generated_po} and Status Updated.")
                return

            # ---------------- MANAGER APPROVE / REJECT ----------------

            if "status" in data:

                request_id = data["request_id"]
                status = data["status"]
                existing = data.get("existing_request", False)

                if existing:

                    request_details = await get_request_details(request_id)
                    
                    await update_request_status(request_id, "Issued")
                    
                    new_id = await get_next_request_id()
                    
                    await insert_procurement_request({
                        "request_id": new_id,
                        "item_name": request_details["ItemName"],
                        "department": request_details.get("Category",""),
                        "description": request_details.get("Description",""),
                        "quantity": request_details["Quantity"]
                    },status=status)
                    
                    await turn_context.send_activity(f"✅ New Cycle Started: {new_id} is {status}")
                    request_id = new_id
                    
                    return
                
                else:
                    
                    await update_request_status(request_id, status)

                # --- NEW REJECTION LOGIC ---
                if status == "Rejected":
                    if hasattr(shared, 'requester_refs') and request_id in shared.requester_refs:
                        async def notify_rejection(tc: TurnContext):
                            await tc.send_activity(f"🚫 Your procurement request **{request_id}** has been rejected by the manager.")
                        
                        await self.adapter.continue_conversation(shared.requester_refs[request_id], notify_rejection, cfg.APP_ID)
                # ---------------------------

                if status == "Approved":
                    
                    vendors = await get_all_vendor_quotes(request_id)
                    
                    if vendors:
                        
                        vendor_names = [v["VendorName"] for v in vendors]
                        selection_card = get_manual_selection_card(request_id,vendor_names)

                        await turn_context.send_activity(Activity(type="message",attachments=[selection_card]))

                await turn_context.send_activity(f"✅ Request {request_id} {status}")

                return

            # ---------------- NEW REQUEST SUBMIT ----------------

            if "item_name" in data and "status" not in data:

                v = data

                rid = await get_next_request_id()

                # --- NEW: STORE REQUESTER REF ---
                if not hasattr(shared, 'requester_refs'):
                    
                    shared.requester_refs = {}
                shared.requester_refs[rid] = TurnContext.get_conversation_reference(turn_context.activity)
                # -------------------------------

                view_card = {
                    "contentType":"application/vnd.microsoft.card.adaptive",
                    "content":{
                        "type":"AdaptiveCard",
                        "version":"1.4",
                        "body":[
                            {"type":"TextBlock","text":"Procurement Request Submitted","weight":"Bolder"},
                            {"type":"TextBlock","text":f"Request ID: {rid}"},
                            {"type":"TextBlock","text":f"Item Name: {v['item_name']}"},
                            {"type":"TextBlock","text":f"Department: {v['department']}"},
                            {"type":"TextBlock","text":f"Description: {v['description']}"},
                            {"type":"TextBlock","text":f"Quantity: {v['quantity']}"}
                        ]
                    }
                }
                
                await insert_procurement_request(
                    {
                        "request_id":rid,
                        "item_name":v["item_name"],
                        "department":v["department"],
                        "description":v["description"],
                        "quantity":v["quantity"]
                    },
                    turn_context.activity.from_property.id,
                    turn_context.activity.from_property.aad_object_id
                )

                await turn_context.send_activity(Activity(type="message",attachments=[view_card]))

                if shared.manager_ref:

                    approval_card = get_approval_card(
                        rid,
                        v["item_name"],
                        v["department"],
                        v["description"],
                        v["quantity"]
                    )

                    async def send_card(tc:TurnContext):

                        await tc.send_activity(
                            Activity(type="message",attachments=[approval_card]))
                        
                    await self.adapter.continue_conversation(shared.manager_ref,send_card,cfg.APP_ID )

                else:

                    await turn_context.send_activity("⚠ Manager not registered.")
                return

        # ---------------- PO SEARCH ----------------

        if text.startswith("po"):

            po_number = text.strip()

            po_details = await get_po_details(po_number)

            if not po_details:

                await turn_context.send_activity("PO not found")

                return

            request_id = po_details["RequestID"]

            item_name = po_details["ItemName"]

            quantity = po_details["Quantity"]

            category = po_details["Category"]

            approval_card = get_approval_card(request_id,item_name,category,"",quantity,True )

            async def send_card(tc):

                await tc.send_activity(Activity(type="message",attachments=[approval_card]))

            await self.adapter.continue_conversation(shared.manager_ref,send_card,cfg.APP_ID)

            return

        # ---------------- GREETING ----------------

        if text in ["hi","hello","start"]:

            if turn_context.activity.from_property.aad_object_id == cfg.HR_MANAGER_AAD_ID:

                # shared.manager_ref = TurnContext.get_conversation_reference(turn_context.activity)
                ref = TurnContext.get_conversation_reference(turn_context.activity)
                shared.save_manager_ref(ref)
                await turn_context.send_activity("Hello Manager")
                
            else:

                await turn_context.send_activity(Activity(type="message",attachments=[get_welcome_card()]) )

            return

        if "searching for an existing" in text or text == "existingrequest":

            await turn_context.send_activity("Enter PO Number")

            return

        if "initiating a new procurement" in text or text == "new_request":

            await turn_context.send_activity(Activity(type="message",attachments=[get_procurement_form()]))

            return








# from botbuilder.core import ActivityHandler, TurnContext
# from botbuilder.schema import Activity
# from config import DefaultConfig
# from cards.employeecard import get_welcome_card, get_procurement_form
# from cards.managercard import get_approval_card, get_manual_selection_card
# from services.graphservice import (
#     get_all_vendor_quotes,
#     get_next_request_id,
#     get_po_details,
#     get_request_details,
#     insert_procurement_request,
#     update_request_status,
#     create_purchase_order
# )
# import shared
# import datetime

# cfg = DefaultConfig()

# class Procurement(ActivityHandler):

#     def __init__(self, adapter):
#         self.adapter = adapter
        
    
#     async def send_to_manager(self, activity):

#         if shared.manager_ref is None:
#             shared.load_manager_ref()

#         if shared.manager_ref:

#             async def callback(tc: TurnContext):
#                 await tc.send_activity(activity)

#             await self.adapter.continue_conversation(
#             shared.manager_ref,
#             callback,
#             cfg.APP_ID
#            )

#     async def on_message_activity(self, turn_context: TurnContext):
        
#         text = (turn_context.activity.text or "").lower().strip()

#         # ---------------- CARD SUBMISSIONS ----------------

#         if turn_context.activity.value:
            
#             data = turn_context.activity.value
            
#             if data.get("action") == "ExistingRequest":
                
#                 await turn_context.send_activity("Enter PO Number")
                
#                 return

#             # ---------------- MANUAL VENDOR SELECTION ----------------

#             if data.get("action") == "approve_selection":
                
#                 final_vendor = data.get("selected_vendor")
                
#                 request_id = data.get("request_id")
                
#                 #await turn_context.send_activity(f"⏳ Processing PO for **{final_vendor}** (Request {request_id})...")
#                 await self.send_to_manager(f"⏳ Processing PO for {final_vendor} (Request {request_id})...")
#                 all_quotes = await get_all_vendor_quotes(request_id)
                
#                 selected_quote = next((q for q in all_quotes 
                                           
#                             if str(q.get("VendorName")).strip().lower() == str(final_vendor).strip().lower()),None,)
                
#                 request_details = await get_request_details(request_id)

#                 if selected_quote:
                    
#                     generated_po = f"PO-{request_id}-{datetime.datetime.now().strftime('%S')}"
                    
#                     po_payload = {
#                         "po_number": generated_po,
#                         "request_id": request_id,
#                         "vendor": final_vendor,
#                         "amount": selected_quote.get("QuoteAmount",0),
#                         "item_name": request_details.get("ItemName",""),
#                         "quantity": request_details.get("Quantity",0),
#                         "category": request_details.get("Category",""),
#                         "validity": selected_quote.get("Validity",0),
#                         "status": "Issued"
#                     }
#                     success = await create_purchase_order(po_payload)
#                     if success:

#                         await update_request_status(request_id, "Issued")
                        
#                         #await turn_context.send_activity(f"✅ Purchase Order {generated_po} Created!")
#                         await self.send_to_manager(f"✅ Purchase Order {generated_po} Created!")

#                     else:

#                         await turn_context.send_activity("❌ Failed to create PO record.")

#                 else:

#                     await turn_context.send_activity(f"❌ Could not find quote details for {final_vendor}")
#                 return

#             # ---------------- AI FINAL DECISION ----------------

#             # if data.get("type") == "vendor_final_decision":

#             #     decision = data.get("decision")
#             #     request_id = data.get("request_id")

#             #     if decision == "approved":

#             #         generated_po = f"PO-{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}"
#             #         po_payload = {
#             #             "po_number": generated_po,
#             #             "request_id": request_id,
#             #             "vendor": data.get("vendor",""),
#             #             "amount": data.get("amount",0),
#             #             "item_name": data.get("item_name","Procured Item"),
#             #             "quantity": data.get("quantity",0),
#             #             "validity": data.get("validity",0)
#             #         }
#             #         success = await create_purchase_order(po_payload)
#             #         if success:

#             #            await update_request_status(request_id, "Issued")
#             #            await turn_context.send_activity(f"✅ AI Selection Confirmed. PO Created: {generated_po} and Status Updated.")
#             #     return

#             # # ---------------- MANAGER APPROVE / REJECT ----------------

#             # if "status" in data:

#             #     request_id = data["request_id"]
#             #     status = data["status"]
#             #     existing = data.get("existing_request", False)

#             #     if existing:

#             #         request_details = await get_request_details(request_id)
                    
#             #         await update_request_status(request_id, "Issued")
                    
#             #         new_id = await get_next_request_id()
                    
#             #         await insert_procurement_request({
#             #             "request_id": new_id,
#             #             "item_name": request_details["ItemName"],
#             #             "department": request_details.get("Category",""),
#             #             "description": request_details.get("Description",""),
#             #             "quantity": request_details["Quantity"]
#             #         },status=status)
                    
#             #         await turn_context.send_activity(f"✅ New Cycle Started: {new_id} is {status}")
#             #         request_id = new_id
                    
#             #         return
                
#             #     else:
                    
#             #         await update_request_status(request_id, status)

#             #     # --- NEW REJECTION LOGIC ---
#             #     if status == "Rejected":
#             #         if hasattr(shared, 'requester_refs') and request_id in shared.requester_refs:
#             #             async def notify_rejection(tc: TurnContext):
#             #                 await tc.send_activity(f"🚫 Your procurement request **{request_id}** has been rejected by the manager.")
                        
#             #             await self.adapter.continue_conversation(shared.requester_refs[request_id], notify_rejection, cfg.APP_ID)
#             #     # ---------------------------

#             #     if status == "Approved":
                    
#             #         vendors = await get_all_vendor_quotes(request_id)
                    
#             #         if vendors:
                        
#             #             vendor_names = [v["VendorName"] for v in vendors]
#             #             selection_card = get_manual_selection_card(request_id,vendor_names)

#             #             await turn_context.send_activity(Activity(type="message",attachments=[selection_card]))

#             #     await turn_context.send_activity(f"✅ Request {request_id} {status}")

#             #     return

#             # # ---------------- NEW REQUEST SUBMIT ----------------

#             # if "item_name" in data and "status" not in data:

#             #     v = data

#             #     rid = await get_next_request_id()

#             #     # --- NEW: STORE REQUESTER REF ---
#             #     if not hasattr(shared, 'requester_refs'):
                    
#             #         shared.requester_refs = {}
#             #     shared.requester_refs[rid] = TurnContext.get_conversation_reference(turn_context.activity)
#             #     # -------------------------------

#             #     view_card = {
#             #         "contentType":"application/vnd.microsoft.card.adaptive",
#             #         "content":{
#             #             "type":"AdaptiveCard",
#             #             "version":"1.4",
#             #             "body":[
#             #                 {"type":"TextBlock","text":"Procurement Request Submitted","weight":"Bolder"},
#             #                 {"type":"TextBlock","text":f"Request ID: {rid}"},
#             #                 {"type":"TextBlock","text":f"Item Name: {v['item_name']}"},
#             #                 {"type":"TextBlock","text":f"Department: {v['department']}"},
#             #                 {"type":"TextBlock","text":f"Description: {v['description']}"},
#             #                 {"type":"TextBlock","text":f"Quantity: {v['quantity']}"}
#             #             ]
#             #         }
#             #     }
                
#             #     await insert_procurement_request(
#             #         {
#             #             "request_id":rid,
#             #             "item_name":v["item_name"],
#             #             "department":v["department"],
#             #             "description":v["description"],
#             #             "quantity":v["quantity"]
#             #         },
#             #         turn_context.activity.from_property.id,
#             #         turn_context.activity.from_property.aad_object_id
#             #     )

#             #     await turn_context.send_activity(Activity(type="message",attachments=[view_card]))

#             #     if shared.manager_ref:

#             #         approval_card = get_approval_card(
#             #             rid,
#             #             v["item_name"],
#             #             v["department"],
#             #             v["description"],
#             #             v["quantity"]
#             #         )

#             #         async def send_card(tc:TurnContext):

#             #             await tc.send_activity(
#             #                 Activity(type="message",attachments=[approval_card]))
                        
#             #         await self.adapter.continue_conversation(shared.manager_ref,send_card,cfg.APP_ID )

#             #     else:

#             #         await turn_context.send_activity("⚠ Manager not registered.")
#             #     return
#             # ---------------- NEW REQUEST SUBMIT ----------------
#             if "item_name" in data and "status" not in data:
#                 v = data
#                 rid = await get_next_request_id()

#                 # Store requester reference
#                 if not hasattr(shared, 'requester_refs'):
#                     shared.requester_refs = {}
#                 shared.requester_refs[rid] = TurnContext.get_conversation_reference(turn_context.activity)

#                 # Insert to SharePoint
#                 await insert_procurement_request(
#                     {
#                         "request_id": rid,
#                         "item_name": v["item_name"],
#                         "department": v["department"],
#                         "description": v["description"],
#                         "quantity": v["quantity"]
#                     },
#                     turn_context.activity.from_property.id,
#                     turn_context.activity.from_property.aad_object_id
#                 )

#                 # Send confirmation card to User
#                 view_card = {
#                     "contentType": "application/vnd.microsoft.card.adaptive",
#                     "content": {
#                         "type": "AdaptiveCard",
#                         "version": "1.4",
#                         "body": [
#                             {"type": "TextBlock", "text": "Procurement Request Submitted", "weight": "Bolder"},
#                             {"type": "TextBlock", "text": f"Request ID: {rid}"},
#                             {"type": "TextBlock", "text": f"Item Name: {v['item_name']}"},
#                             {"type": "TextBlock", "text": f"Department: {v['department']}"},
#                             {"type": "TextBlock", "text": f"Description: {v['description']}"},
#                             {"type": "TextBlock", "text": f"Quantity: {v['quantity']}"}
#                         ]
#                     }
#                 }
#                 await turn_context.send_activity(Activity(type="message", attachments=[view_card]))

#                 # --- PERSISTENT MANAGER LOGIC ---
#                 # If memory is empty, try to reload from the JSON file
#                 if shared.manager_ref is None:
#                     shared.load_manager_ref()

#                 if shared.manager_ref:
#                     approval_card = get_approval_card(
#                         rid,
#                         v["item_name"],
#                         v["department"],
#                         v["description"],
#                         v["quantity"]
#                     )
#                     await self.send_to_manager(Activity(type="message", attachments=[approval_card]))
#                     # async def send_card(tc: TurnContext):
#                     #     await tc.send_activity(Activity(type="message", attachments=[approval_card]))
                    
#                     # try:
#                     #     await self.adapter.continue_conversation(shared.manager_ref, send_card, cfg.APP_ID)
#                     # except Exception as e:
#                     #     print(f"❌ Failed to send to manager: {e}")
#                     #     await turn_context.send_activity("⚠ Could not reach manager. They may need to refresh their chat.")
#                 else:
#                     await turn_context.send_activity("⚠ Manager not registered. Please ask the manager to type 'Hi' once.")
                
#                 return
#         # ---------------- PO SEARCH ----------------

#         if text.startswith("po"):

#             po_number = text.strip()

#             po_details = await get_po_details(po_number)

#             if not po_details:

#                 await turn_context.send_activity("PO not found")

#                 return

#             request_id = po_details["RequestID"]

#             item_name = po_details["ItemName"]

#             quantity = po_details["Quantity"]

#             category = po_details["Category"]

#             approval_card = get_approval_card(request_id,item_name,category,"",quantity,True )

#             async def send_card(tc):

#                 await tc.send_activity(Activity(type="message",attachments=[approval_card]))

#             #await self.adapter.continue_conversation(shared.manager_ref,send_card,cfg.APP_ID)
#             await self.send_to_manager(Activity(type="message", attachments=[approval_card]))

#             return

#         # ---------------- GREETING ----------------

#         # if text in ["hi","hello","start"]:

#         #     if turn_context.activity.from_property.aad_object_id == cfg.HR_MANAGER_AAD_ID:

#         #         shared.manager_ref = TurnContext.get_conversation_reference(turn_context.activity)

#         #         await turn_context.send_activity("Hello Manager")
                
#         #     else:

#         #         await turn_context.send_activity(Activity(type="message",attachments=[get_welcome_card()]) )

#         #     return
#         # ---------------- GREETING SECTION ----------------
#         if text in ["hi", "hello", "start"]:
#             if turn_context.activity.from_property.aad_object_id == cfg.HR_MANAGER_AAD_ID:
#                 # Get the reference
#                 ref = TurnContext.get_conversation_reference(turn_context.activity)
#                 # Save to memory AND disk
#                 shared.save_manager_ref(ref) 
        
#                 await turn_context.send_activity("Hello Manager! You are registered and saved. I will remember you even if I restart.")
#             else:
#                 await turn_context.send_activity(Activity(type="message", attachments=[get_welcome_card()]))
#             return

#         if "searching for an existing" in text or text == "existingrequest":

#             await turn_context.send_activity("Enter PO Number")

#             return

#         if "initiating a new procurement" in text or text == "new_request":

#             await turn_context.send_activity(Activity(type="message",attachments=[get_procurement_form()]))

#             return

