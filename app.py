from http import HTTPStatus
import os
import base64
from venv import logger
from aiohttp import web 
from botbuilder.core import CardFactory, TurnContext
from botbuilder.core.integration import aiohttp_error_middleware 
from botbuilder.integration.aiohttp import CloudAdapter, ConfigurationBotFrameworkAuthentication
from bot import Procurement
from config import DefaultConfig
import traceback 
from services import graphservice
from services.openai import compare_multiple_vendors, compare_vendor_quotes
import json
import shared
from botbuilder.schema import Activity, ActivityTypes, Attachment, ChannelAccount, ConversationAccount, ConversationReference
from services.excel import generate_comparison_excel
from services.sharepointupload import upload_to_sharepoint


CONFIG = DefaultConfig()
ADAPTER = CloudAdapter(ConfigurationBotFrameworkAuthentication(CONFIG))
BOT = Procurement(ADAPTER)
# graph_service_instance = graphservice.GraphService(CONFIG)

async def messages(req: web.Request):

    try:
        response = await ADAPTER.process(req, BOT)
        if response:
            return web.json_response(data=response.body, status=response.status)
        return web.Response(status=HTTPStatus.OK)
    except Exception as e:
        logger.error(f"Error in message: {e}")
        return web.Response(status=HTTPStatus.INTERNAL_SERVER_ERROR)

async def test(req: web.Request):
    return web.Response(text="test ok")



#! single vendor
async def comparesingle(req: web.Request):
    try:
        print("STEP 1 - API HIT")
        data = await req.json()
        EmailbodyText = data.get("EmailbodyText","")
        EmailAttachText=data.get("EmailAttachText","")
        request_id = data.get("RequestID", "")
        print("STEP 2 - Before AI")
        result = await compare_vendor_quotes(EmailbodyText,EmailAttachText,request_id)
        print("STEP 3 - Before AI")
        
        return web.json_response({
            "status": "success",
            "result": result
        })

    except Exception as e:
        return web.json_response({"error": str(e)}, status=500)

async def compare_multiple(req: web.Request):
    try:
        data = await req.json()
        vendor_list = data.get("vendor_list", [])
        print(vendor_list,"fghjk")
        card_vendor_list = []

        for q in vendor_list:
            data_notes = json.loads(q["Notes"])
            card_vendor_list.append({
                "VendorName": data_notes.get("VendorName"),
                "Price": data_notes.get("TotalPrice"),
                "RequestID": q.get("RequestID")
            })

        if not vendor_list:
            return web.json_response({"error": "vendor_list is empty"}, status=400)

        # Get request_id safely from various possible keys
        request_id = vendor_list[0].get("RequestID") or vendor_list[0].get("request_id")
        if not request_id:
            return web.json_response({"error": "request_id required"}, status=400)

        # 1. AI Analysis
        result = await compare_multiple_vendors(vendor_list,request_id)
        best_v_name = result.get('BestVendor', '')
        
        # 2. Generate Excel (Saves file locally)
        excel_file = generate_comparison_excel(vendor_list, best_v_name, request_id)
        try:
            print(f"Uploading {excel_file} to SharePoint...")
            sharepoint_file_url = upload_to_sharepoint(excel_file, request_id)
            print(f"File uploaded! Link: {sharepoint_file_url}")
        except Exception as e:
            print(f"Upload failed: {e}")
            sharepoint_file_url = "#" # Fallback if upload fails
        # 3. Proactive Notification to Manager
        if shared.manager_ref:
            if request_id not in shared.sent_requests:
                shared.sent_requests.add(request_id)

                async def send_card(turn_context: TurnContext):
                    try:
                        print("VENDOR LIST---->",vendor_list)
                        decision_card_content = {
                            "type": "AdaptiveCard",
                            "version": "1.4",
                            "body": [
                                {"type": "TextBlock", "text": f"Manual Decision: {request_id}", "weight": "Bolder", "size": "Medium"},
                                {"type": "TextBlock", "text": "Review the attached Excel. The AI recommended choice is highlighted in yellow.", "wrap": True},
                                {
                                    "type": "Input.ChoiceSet",
                                    "id": "selected_vendor",
                                    "label": "Select Winning Vendor",
                                    "value": best_v_name, 
                                    "choices": [{"title": v.get("VendorName", "Vendor"), "value": v.get("VendorName", "Vendor")} for v in card_vendor_list]
                                }
                            ],
                            "actions": [
                                {
                                    "type": "Action.Submit",
                                    "title": "Confirm Selection",
                                    "data": {"action": "approve_selection", "request_id": request_id}
                                },
                                {
                                    "type":"Action.OpenUrl",
                                    "title":"Veiw Excel Report",
                                    "url":sharepoint_file_url
                                }
                            ]
                        }

                        decision_card = Attachment(
                            content_type="application/vnd.microsoft.card.adaptive",
                            content=decision_card_content
                        )

                        # Send the combined activity (Card + File)
                        activity = Activity(
                            type=ActivityTypes.message,
                            attachments=[decision_card])
            
                        await turn_context.send_activity(activity)
                        
                    except Exception as e:
                        print(f"Error sending file to manager:{e}")
                        traceback.print_exc()

                # Trigger the proactive message
                await ADAPTER.continue_conversation(
                    shared.manager_ref, 
                    send_card, 
                    CONFIG.APP_ID
                )
        
        return web.json_response({
            "status": "success", 
            "message": "Comparison processed and card sent to manager",
            "excel_url": sharepoint_file_url
        }, status=200)

    except Exception as e:
        print("Error in compare_multiple:", e)
        traceback.print_exc()
        return web.json_response({"error": str(e)}, status=500)
    except Exception as e:
        print("Error in compare_multiple:", e)
        traceback.print_exc()
        return web.json_response({"error": str(e)}, status=500)
    
    
app = web.Application(middlewares=[aiohttp_error_middleware])
app.router.add_post("/api/messages", messages)
app.router.add_get("/api/test", test)
app.router.add_post("/api/single", comparesingle)
app.router.add_post("/api/multiple",compare_multiple)


if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 3978))
    web.run_app(app, host="0.0.0.0", port=port)
  