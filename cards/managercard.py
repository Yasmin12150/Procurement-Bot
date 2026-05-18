from botbuilder.schema import Attachment

#def get_approval_card(request_id, item_name,department,description,quantity):
def get_approval_card(request_id, item_name, department, description, quantity, existing=False):
    return Attachment(
        content_type="application/vnd.microsoft.card.adaptive",
        content={
            "type": "AdaptiveCard",
            "version": "1.4",
            "body": [
                {
                    "type": "TextBlock", 
                    "text": f"Approval Request: {item_name}", 
                    "weight": "Bolder"
                },
                
                {
                    "type": "TextBlock", 
                    "text": f"Request ID: {request_id}"
                },
                {
                    "type": "TextBlock", 
                    "text": f"Department: {department}"
                },
                {
                    "type": "TextBlock", 
                    "text": f"Description: {description}"
                },
                {
                    "type": "TextBlock", 
                    "text": f"Quantity: {quantity}"
                },
                
            ],
            "actions": [
                {
                    "type": "Action.Submit",
                    "title": "Approve",
                    "style": "positive",
                    "data": {
                        "request_id": request_id, 
                        "status": "Approved",
                        "existing_request": existing
                    }
                },
                
                {
                    "type": "Action.Submit",
                    "title": "Reject",
                    "style": "destructive",
                    "data": {"request_id": request_id, 
                             "status": "Rejected",
                             "existing_request": existing
                            }
                }
            ]
        }
    )
    
from botbuilder.schema import Attachment

def get_manual_selection_card(request_id, vendor_names):

    choices = [
        {
            "title": name,
            "value": name
        }
        for name in vendor_names
    ]

    return Attachment(
        content_type="application/vnd.microsoft.card.adaptive",
        content={
            "type": "AdaptiveCard",
            "version": "1.4",
            "body": [
                {
                    "type": "TextBlock",
                    "text": f"Manual Vendor Selection (Request: {request_id})",
                    "weight": "Bolder",
                    "size": "Medium"
                },
                {
                    "type": "Input.ChoiceSet",
                    "id": "selected_vendor",   # ✅ MUST MATCH BOT CODE
                    "label": "Select Final Vendor",
                    "choices": choices,
                    "isRequired": True
                }
            ],
            "actions": [
                {
                    "type": "Action.Submit",
                    "title": "Approve & Create PO",
                    "data": {
                        "action": "approve_selection",  # ✅ MUST MATCH BOT CODE
                        "request_id": request_id,
                        "selected_vendor": "${selected_vendor}"
                    }
                }
            ]
        }
    )
