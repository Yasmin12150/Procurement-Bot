from botbuilder.schema import (
    HeroCard,
    CardAction,
    ActionTypes,
    Attachment
)

def get_welcome_card():
    card = HeroCard(
        title="👋 Welcome",
        text="Create Procurement Request",
        buttons=[
            CardAction(
                type=ActionTypes.message_back,
                title="New Request",
                text="new_request", # This appears in the chat bubble
                display_text="Initiating a new procurement Request...", 
                value={"action": "new_request"} # This goes to turn_context.activity.value
            ),
            CardAction(
                type=ActionTypes.message_back,
                title="Existing Request",
                text="ExistingRequest",
                display_text="Searching for an existing procurement record...",
                value={"action": "ExistingRequest"}
            )
    
         ]
     )

    return Attachment(content_type="application/vnd.microsoft.card.hero",content=card)


def get_procurement_form():
    return Attachment(
        content_type="application/vnd.microsoft.card.adaptive",
        content={
            "type": "AdaptiveCard",
            "version": "1.4",
            "body": [
                {"type": "TextBlock", "text": "New Request", "weight": "Bolder"},
                {"type": "Input.Text", "id": "requester_email", "placeholder": "Email"}, 
                {"type": "Input.Text", "id": "item_name", "placeholder": "Item"},
                {
                    "type": "Input.ChoiceSet",
                    "id": "department",
                    "style": "compact",
                    "placeholder": "Select Department",
                    "choices": [
                        {"title": "Software", "value": "Software"},
                        {"title": "Hardware", "value": "Hardware"},
                        {"title": "Finance", "value": "finance"},
                        {"title": "Other", "value": "others"}
                    ]
                },

                {"type": "Input.Text", "id": "description", "placeholder": "Description"},
                {"type": "Input.Number", "id": "quantity", "placeholder": "Quantity"}
            ],
            "actions": [
                {"type": "Action.Submit", "title": "Submit"}
            ]
        }
    )

