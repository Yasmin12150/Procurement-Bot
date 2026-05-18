# manager_ref=None
# # already_sent = False
# sent_requests = set()
# requester_refs = {}
import json
import os
from botbuilder.schema import ConversationReference

manager_ref = None
requester_refs = {}

REF_FILE = "manager_ref.json"

def save_manager_ref(ref: ConversationReference):
    global manager_ref
    manager_ref = ref
    # Convert object to dictionary to save as JSON
    ref_dict = ConversationReference.serialize(ref)
    with open(REF_FILE, "w") as f:
        json.dump(ref_dict, f)

def load_manager_ref():
    global manager_ref
    if os.path.exists(REF_FILE):
        try:
            with open(REF_FILE, "r") as f:
                ref_dict = json.load(f)
                manager_ref = ConversationReference.deserialize(ref_dict)
                print("✅ Manager reference loaded from file.")
        except Exception as e:
            print(f"❌ Error loading manager ref: {e}")
            manager_ref = None

# Initialize on startup
load_manager_ref()