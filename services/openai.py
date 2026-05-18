import os
import json
from openai import AzureOpenAI
from config import DefaultConfig


cfg = DefaultConfig()

# create Azure OpenAI client
client = AzureOpenAI(
    api_key=cfg.AZURE_OPENAI_API_KEY,
    api_version="2024-02-15-preview",
    azure_endpoint=cfg.AZURE_OPENAI_ENDPOINT
)



async def compare_vendor_quotes(EmailbodyText, EmailAttachText,request_id):
    prompt = f"""
    Compare vendor quotes and find best option.

    Vendor Data:
    {EmailbodyText}
    {EmailAttachText}

    IMPORTANT RULES:
    - Extract values from vendor data.
    - reason MUST explain why this vendor is best.
    - compliance_status MUST be either "Compliant" or "Non-Compliant".
    - Return ALL keys always.
    - If any value missing use "".
    - Do NOT remove any field.

    Return ONLY valid JSON in this exact format:

    {{
        "VendorName": "",
        "RequestID": "",
        "TotalPrice": "",
        "Currency": "",
        "DeliveryDays": "",
        "ValidityDays": "",
        "PaymentTerms": "",
        "Warranty": "",
        "TaxIncluded": "",
        "reason": "",
        "compliance_status": ""
    }}
    """

    try:
        # call Azure OpenAI
        response = client.chat.completions.create(
            model=cfg.AZURE_OPENAI_DEPLOYMENT_NAME,
            messages=[{"role": "user", "content": prompt}],
            temperature=0,
            response_format={"type": "json_object"}
        )

        # get raw response
        raw = response.choices[0].message.content
        print("AI RESPONSE:", raw)   # debug (remove later)

        # convert to dictionary
        result = json.loads(raw)
        result["RequestID"] = request_id
        # FORCE the RequestID into the result so it's not empty
        return result

    except Exception as e:
        print("Error:", e)
        return {
        "VendorName": "",
        "RequestID": "",
        "TotalPrice": "",
        "Currency": "",
        "DeliveryDays": "",
        "ValidityDays": "",
        "PaymentTerms": "",
        "Warranty": "",
        "TaxIncluded": "",
        "reason": "",
        "compliance_status": ""
    } 

async def compare_multiple_vendors(vendor_list,request_id):
    # Calculate count to enforce the IMS rule (minimum 2 quotes for now) [cite: 85]
    vendor_count = len(vendor_list) if isinstance(vendor_list, list) else 0
    
    prompt = f"""
Compare multiple vendor quotes and pick the best vendor recommendation.
Extract vendor quote details from the provided data.

IMS POLICY RULES:
1. Minimum 2 quotes required for validation. [cite: 85]
2. Quote validity must be >= 30 days. [cite: 85]

Vendor Data:
{vendor_list}

Return result ONLY in JSON format:

{{
  "QuoteAmount": "",
  "Validity": "",
  "ComparisonStatus": "",
  "Notes": "",
  "BestVendor": "",
  "Reason": "",
  "IsCompliant": true/false,
  "ValidationErrors": ""
}}

Rules for Extraction & Comparison:
- Fill values if available; if missing return empty string.
- Extract delivery time, warranty, payment terms into Notes. [cite: 81, 87]
- Extract total price into QuoteAmount. [cite: 35, 81]
- Extract validity period into Validity. [cite: 35, 81]
- ComparisonStatus Logic: [cite: 35]
    * "Best Quote" if price and validity exist.
    * "Missing Info" if price or validity is missing.
    * "Non-compliant" if validity < 30 days.
- IsCompliant: Set to true ONLY if there are at least 2 vendors AND validity >= 30 days. [cite: 85, 86]
- ValidationErrors: If IsCompliant is false, specify the reason (e.g., "Insufficient quotes" or "Validity rule failed"). [cite: 93]

No explanation. Only JSON output.
"""

    try:
        response = client.chat.completions.create(
            model=cfg.AZURE_OPENAI_DEPLOYMENT_NAME,
            messages=[{"role": "user", "content": prompt}],
            temperature=0,
            # Ensuring the response is valid JSON for our backend [cite: 19]
            response_format={"type": "json_object"}
        )

        result = json.loads(response.choices[0].message.content)
        
        # Final safety check: Manual override if list is too short [cite: 85, 93]
        if vendor_count < 2:
            result["IsCompliant"] = False
            result["ValidationErrors"] = f"Rule criteria not met: Minimum 2 quotes required. Found: {vendor_count}."
        
        return result

    except Exception as e:
        print(f"Error during AI comparison: {e}")
        return {
            "RequestID": request_id,
            "QuoteAmount": "",
            "Validity": "",
            "ComparisonStatus": "Error",
            "Notes": "",
            "BestVendor": "",
            "Reason": "AI Processing Error",
            "IsCompliant": False,
            "ValidationErrors": "Internal system error during validation."
        }