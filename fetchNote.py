import subprocess
import webbrowser
import http.server
import socketserver
import threading
import urllib.parse
import base64
import hashlib
import secrets
import os
from dotenv import load_dotenv
from msal import PublicClientApplication

# Load environment variables
load_dotenv()

# ---------------------------
# 1️⃣ CONFIGURATION FROM ENVIRONMENT VARIABLES
# ---------------------------
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")           # Azure App Registration client ID
TENANT = os.getenv("AZURE_TENANT", "common")       # 'common' supports both personal and organizational accounts
PAGE_ID = os.getenv("ONENOTE_PAGE_ID")             # OneNote page ID

# Validate required environment variables
if not CLIENT_ID:
    print("❌ Error: AZURE_CLIENT_ID not found in .env file")
    print("Please create a .env file with your Azure App Registration details")
    exit(1)

if not PAGE_ID:
    print("❌ Error: ONENOTE_PAGE_ID not found in .env file")
    print("Please add your OneNote page ID to the .env file")
    exit(1)

# You can find PAGE_ID by checking the OneNote page URL or via Graph Explorer.
# Example OneNote page URL: 
#   https://www.onenote.com/notebooks/....?pageId=1-15b46ac...
# PAGE_ID is the "1-15b46ac..." part

# Scopes for OneNote access - works with personal Outlook accounts
SCOPES = ["Notes.Read", "User.Read"]        # Notes.Read for OneNote, User.Read for basic profile
AUTHORITY = f"https://login.microsoftonline.com/{TENANT}"
REDIRECT_URI = os.getenv("REDIRECT_URI", "http://localhost:8080")

# Global variable to store the authorization code
auth_code = None

# ---------------------------
# 2️⃣ AUTHENTICATION (Public Client Authorization Code Flow)
# --------------------------
class AuthHandler(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        global auth_code
        query_components = urllib.parse.parse_qs(urllib.parse.urlparse(self.path).query)
        
        if 'code' in query_components:
            auth_code = query_components['code'][0]
            self.send_response(200)
            self.send_header('Content-type', 'text/html')
            self.end_headers()
            self.wfile.write(b"Authentication successful! You can close this window.")
        else:
            self.send_response(400)
            self.send_header('Content-type', 'text/html')
            self.end_headers()
            self.wfile.write(b"Authentication failed!")
        
        # Stop the server after handling the request
        threading.Thread(target=self.server.shutdown).start()

def start_auth_server():
    try:
        with socketserver.TCPServer(("", 8080), AuthHandler) as httpd:
            httpd.serve_forever()
    except OSError as e:
        if e.errno == 98:  # Address already in use
            print(f"⚠️  Port 8080 is in use. Trying port 8081...")
            global REDIRECT_URI
            REDIRECT_URI = "http://localhost:8081"
            with socketserver.TCPServer(("", 8081), AuthHandler) as httpd:
                httpd.serve_forever()
        else:
            raise e

def generate_pkce_pair():
    """Generate PKCE code verifier and challenge"""
    code_verifier = base64.urlsafe_b64encode(secrets.token_bytes(32)).decode('utf-8').rstrip('=')
    code_challenge = base64.urlsafe_b64encode(hashlib.sha256(code_verifier.encode('utf-8')).digest()).decode('utf-8').rstrip('=')
    return code_verifier, code_challenge

app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

print("Logging in with Public Client Authorization Code Flow...")
print(f"Using Client ID: {CLIENT_ID}")
print(f"Using Authority: {AUTHORITY}")
print(f"Using Scopes: {SCOPES}")
print(f"Redirect URI: {REDIRECT_URI}")
print("✅ Configured for personal Outlook accounts and organizational accounts")

try:
    # Generate PKCE values
    code_verifier, code_challenge = generate_pkce_pair()
    
    # Start local server to receive the authorization code
    server_thread = threading.Thread(target=start_auth_server)
    server_thread.daemon = True
    server_thread.start()
    
    # Generate authorization URL with PKCE
    auth_url = app.get_authorization_request_url(
        scopes=SCOPES,
        redirect_uri=REDIRECT_URI,
        state="state123",
        code_challenge=code_challenge,
        code_challenge_method="S256"
    )
    
    print(f"\n🌐 Open this URL in your browser:")
    print(f"{auth_url}")
    print("\nWaiting for authentication...")
    
    # Wait for the authorization code
    while auth_code is None:
        import time
        time.sleep(1)
    
    print("✅ Authorization code received!")
    
    # Exchange authorization code for access token
    result = app.acquire_token_by_authorization_code(
        auth_code,
        scopes=SCOPES,
        redirect_uri=REDIRECT_URI
    )
    
    if "access_token" not in result:
        print("Error acquiring token:", result.get("error_description"))
        print("Full result:", result)
        exit(1)
        
except Exception as e:
    print(f"Authentication failed: {e}")
    print("\n🔧 TROUBLESHOOTING:")
    print("1. Make sure your Azure App Registration has 'http://localhost:8080' as a redirect URI")
    print("2. Check that the CLIENT_ID is correct")
    print("3. Verify you have internet connectivity")
    print("4. Try running: pip install --upgrade msal")
    print("5. Ensure your app is configured as a 'Public client' application")
    exit(1)

access_token = result["access_token"]
print("✅ Access Token Acquired!")

# ---------------------------
# 3️⃣ REQUEST PAGE CONTENT WITH INKML
# ---------------------------
# Use beta endpoint with ?includeInkML=true
url = f"https://graph.microsoft.com/beta/me/onenote/pages/{PAGE_ID}/content?includeInkML=true"

curl_cmd = [
    "curl", "-s",
    "-H", f"Authorization: Bearer {access_token}",
    "-H", "Accept: text/html",
    url
]

print("📡 Fetching OneNote page content with InkML...")
result = subprocess.run(curl_cmd, capture_output=True, text=True)

html_inkml_content = result.stdout

# ---------------------------
# 4️⃣ SAVE OUTPUT
# ---------------------------
output_file = "onenote_page_with_inkml.html"
with open(output_file, "w", encoding="utf-8") as f:
    f.write(html_inkml_content)

print(f"✅ Saved OneNote page (HTML + InkML) to {output_file}")
print("Check inside for <inkml:trace> elements representing your drawings.")

