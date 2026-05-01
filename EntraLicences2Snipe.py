import requests
from msal import ConfidentialClientApplication

# --- CONFIGURATION ---
# Microsoft Entra ID (Azure) Details
MS_TENANT_ID = 'your-tenant-id'
MS_CLIENT_ID = 'your-client-id'
MS_CLIENT_SECRET = 'your-client-secret'

# Snipe-IT Details
SNIPE_URL = 'https://your-snipeit-url.com/api/v1'
SNIPE_TOKEN = 'your-api-token'
SNIPE_CATEGORY_ID = 1      # The ID of your 'Software' category
SNIPE_MANUFACTURER_ID = 1  # The ID of 'Microsoft' in your Manufacturers list

headers_snipe = {
    'Authorization': f'Bearer {SNIPE_TOKEN}',
    'Accept': 'application/json',
    'Content-Type': 'application/json'
}

# --- 1. AUTHENTICATION (Microsoft Graph) ---
app = ConfidentialClientApplication(
    MS_CLIENT_ID, 
    authority=f"https://login.microsoftonline.com/{MS_TENANT_ID}", 
    client_credential=MS_CLIENT_SECRET
)
token_res = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
if "access_token" not in token_res:
    raise Exception("Could not authenticate with Microsoft Graph. Check your credentials.")

graph_headers = {'Authorization': f'Bearer {token_res.get("access_token")}'}

# --- 2. HELPER FUNCTIONS ---

def get_or_create_license_by_sku(sku_name, sku_id, total_seats):
    """
    Finds license by SKU ID (stored in Product Key). 
    If not found, creates it and maps the SKU ID automatically.
    """
    # Search Snipe-IT for the SKU ID in the product_key field
    r = requests.get(f"{SNIPE_URL}/licenses?search={sku_id}", headers=headers_snipe).json()
    match = next((l for l in r.get('rows', []) if l.get('product_key') == sku_id), None)
    
    if match:
        # Update seat count
        requests.patch(f"{SNIPE_URL}/licenses/{match['id']}", headers=headers_snipe, json={"seats": total_seats})
        return match['id']
    else:
        print(f"   🆕 Creating new license entry for {sku_name}...")
        payload = {
            "name": sku_name, 
            "seats": total_seats, 
            "category_id": SNIPE_CATEGORY_ID, 
            "manufacturer_id": SNIPE_MANUFACTURER_ID,
            "product_key": sku_id
        }
        res = requests.post(f"{SNIPE_URL}/licenses", headers=headers_snipe, json=payload).json()
        if res.get('status') == 'success':
            return res['payload']['id']
        else:
            print(f"   ❌ Error creating {sku_name}: {res.get('messages')}")
            return None

def get_snipe_user_id(username):
    """Finds Snipe-IT user ID where username matches M365 UPN (SCIM standard)."""
    r = requests.get(f"{SNIPE_URL}/users?username={username}", headers=headers_snipe).json()
    user = next((u for u in r.get('rows', []) if u['username'] == username), None)
    return user['id'] if user else None

def is_already_assigned(license_id, user_id):
    """Checks if this user already holds a seat for this license."""
    r = requests.get(f"{SNIPE_URL}/licenses/{license_id}/seats", headers=headers_snipe).json()
    for seat in r.get('rows', []):
        assigned_user = seat.get('assigned_user')
        if assigned_user and str(assigned_user.get('id')) == str(user_id):
            return True
    return False

# --- 3. MAIN SYNC ENGINE ---

def main():
    print("🚀 Starting M365 to Snipe-IT License Sync...")
    
    # Fetch enabled SKUs from Microsoft
    skus_res = requests.get('https://graph.microsoft.com/v1.0/subscribedSkus', headers=graph_headers).json()
    skus = skus_res.get('value', [])
    
    for sku in skus:
        sku_name = sku['skuPartNumber']
        sku_id = str(sku['skuId'])
        total_seats = sku['prepaidUnits'].get('enabled', 0)
        
        # Skip expired or empty licenses
        if sku.get('capabilityStatus') != 'Enabled' or total_seats < 1:
            continue

        print(f"\n📦 Processing {sku_name}...")
        snipe_lic_id = get_or_create_license_by_sku(sku_name, sku_id, total_seats)
        
        if not snipe_lic_id:
            continue

        # Fetch Users assigned to this SKU in Microsoft
        user_url = f"https://graph.microsoft.com/v1.0/users?$filter=assignedLicenses/any(x:x/skuId eq {sku_id})&$select=userPrincipalName"
        ms_users = requests.get(user_url, headers=graph_headers).json().get('value', [])

        for ms_user in ms_users:
            upn = ms_user['userPrincipalName']
            snipe_user_id = get_snipe_user_id(upn)
            
            if snipe_user_id:
                if not is_already_assigned(snipe_lic_id, snipe_user_id):
                    checkout_url = f"{SNIPE_URL}/licenses/{snipe_lic_id}/checkout"
                    payload = {"assigned_to": snipe_user_id, "checkout_to_type": "user", "note": "Entra Auto-Sync"}
                    res = requests.post(checkout_url, headers=headers_snipe, json=payload)
                    if res.status_code == 200:
                        print(f"   ✅ Assigned: {upn}")
            else:
                # User exists in Entra but hasn't synced to Snipe via SCIM yet
                print(f"   ❓ User {upn} not found in Snipe-IT. Skipping.")

    print("\n✨ Sync completed.")

if __name__ == "__main__":
    main()
