import base64
import json
import msal
import os
import requests
import sys

# Azure Entra ID app registration configuration.
TENANT_ID = ""
CLIENT_ID = ""
CLIENT_SECRET = os.getenv("AZURE_CLIENT_SECRET")

# SharePoint file location and local output file configuration.
SITE_HOSTNAME = "name.sharepoint.com"
SITE_PATH = "/sites/site-name"
FILE_PATH = "Shared Documents/file.txt"
OUTPUT_FILE = r"output/file.txt"

# Microsoft Graph authority URL and permission scope.
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPE = ["https://graph.microsoft.com/.default"]

# Keep the client secret in an environment variable instead of hardcoding it.
print("[1/6] Checking configuration...")
if not CLIENT_SECRET:
    print("Missing AZURE_CLIENT_SECRET environment variable.")
    sys.exit(1)
print("[OK] Basic configuration looks valid.")

# Create the MSAL client used to authenticate the application.
print("[2/6] Preparing MSAL authentication client...")
app = msal.ConfidentialClientApplication(
    CLIENT_ID,
    authority=AUTHORITY,
    client_credential=CLIENT_SECRET
)

# Request an application token for Microsoft Graph.
print("[3/6] Authenticating to Microsoft Graph...")
token_result = app.acquire_token_for_client(scopes=SCOPE)

# If the token request fails, print the Azure response and stop.
if "access_token" not in token_result:
    print("Failed to acquire token:")
    print(token_result)
    sys.exit(1)
print("[OK] Token acquired.")


def decode_jwt_payload(token):
    # Decode the JWT payload to inspect basic token claims.
    payload = token.split(".")[1]
    payload += "=" * (-len(payload) % 4)
    return json.loads(base64.urlsafe_b64decode(payload))


# Print token diagnostics without exposing the token or client secret.
print("[INFO] Token diagnostics:")
token_claims = decode_jwt_payload(token_result["access_token"])
print("Token audience:", token_claims.get("aud"))
print("Token app id:", token_claims.get("appid") or token_claims.get("azp"))
print("Token tenant:", token_claims.get("tid"))
print("Token application roles:", token_claims.get("roles", []))
print("Token delegated scopes:", token_claims.get("scp", ""))

# Authorization header required by Microsoft Graph.
headers = {
    "Authorization": f"Bearer {token_result['access_token']}"
}


def raise_for_graph_error(response, action):
    # Shared Microsoft Graph error handling with response details.
    if response.ok:
        return

    print(f"{action} failed: HTTP {response.status_code}")
    print(response.text)
    if response.status_code in (401, 403):
        print("[HINT] This looks like a permissions issue.")
        print("[HINT] Check that the Azure app has Microsoft Graph application permissions, for example Sites.Read.All.")
        print("[HINT] Also check that admin consent has been granted for those permissions.")
        print("[HINT] If you use Sites.Selected, an admin must grant this app access to the specific site.")
    response.raise_for_status()


# Get the SharePoint site ID from the site host and path.
print(f"[4/6] Resolving SharePoint site: {SITE_HOSTNAME}{SITE_PATH}")
site_url = f"https://graph.microsoft.com/v1.0/sites/{SITE_HOSTNAME}:{SITE_PATH}"
site_resp = requests.get(site_url, headers=headers, timeout=30)
raise_for_graph_error(site_resp, "Resolving SharePoint site")
site_id = site_resp.json()["id"]
print(f"[OK] Site ID resolved: {site_id}")

# Build the file download URL for the site's default document library.
graph_file_path = FILE_PATH.lstrip("/")
download_url = (
    f"https://graph.microsoft.com/v1.0/sites/{site_id}"
    f"/drive/root:/{graph_file_path}:/content"
)

# Stream the file download to avoid loading the full file into memory.
print(f"[5/6] Downloading file from SharePoint: {graph_file_path}")
download_resp = requests.get(download_url, headers=headers, stream=True, timeout=60)
raise_for_graph_error(download_resp, "Downloading file")
print("[OK] File response received.")

# Save the downloaded file locally.
print(f"[6/6] Saving file locally as: {OUTPUT_FILE}")
output_dir = os.path.dirname(OUTPUT_FILE)
if output_dir:
    os.makedirs(output_dir, exist_ok=True)

with open(OUTPUT_FILE, "wb") as f:
    for chunk in download_resp.iter_content(chunk_size=8192):
        if chunk:
            f.write(chunk)

print(f"[OK] Downloaded and saved: {OUTPUT_FILE}")
