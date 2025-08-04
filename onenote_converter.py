#!/usr/bin/env python3
"""
OneNote InkML Converter with Interactive Selection
Allows users to choose notebook, section, and page, then converts to PDF
"""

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
import json
import re
import xml.etree.ElementTree as ET
from dotenv import load_dotenv
from msal import PublicClientApplication
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import Color
import math

# Load environment variables
load_dotenv()

# Configuration
CLIENT_ID = os.getenv("AZURE_CLIENT_ID")
TENANT = os.getenv("AZURE_TENANT", "common")
REDIRECT_URI = os.getenv("REDIRECT_URI", "http://localhost:8080")
SCOPES = ["Notes.Read", "User.Read"]
AUTHORITY = f"https://login.microsoftonline.com/{TENANT}"

# Global variables
auth_code = None
access_token = None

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
        
        threading.Thread(target=self.server.shutdown).start()

def start_auth_server():
    try:
        with socketserver.TCPServer(("", 8080), AuthHandler) as httpd:
            httpd.serve_forever()
    except OSError as e:
        if e.errno == 98:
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

def authenticate():
    """Authenticate with Microsoft Graph API"""
    global access_token
    
    if not CLIENT_ID:
        print("❌ Error: AZURE_CLIENT_ID not found in .env file")
        print("Please create a .env file with your Azure App Registration details")
        exit(1)

    app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY)
    
    print("🔐 Logging in with Microsoft Graph API...")
    print(f"Using Client ID: {CLIENT_ID}")
    print(f"Using Authority: {AUTHORITY}")
    print(f"Using Scopes: {SCOPES}")
    print(f"Redirect URI: {REDIRECT_URI}")

    try:
        code_verifier, code_challenge = generate_pkce_pair()
        
        server_thread = threading.Thread(target=start_auth_server)
        server_thread.daemon = True
        server_thread.start()
        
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
        
        while auth_code is None:
            import time
            time.sleep(1)
        
        print("✅ Authorization code received!")
        
        result = app.acquire_token_by_authorization_code(
            auth_code,
            scopes=SCOPES,
            redirect_uri=REDIRECT_URI
        )
        
        if "access_token" not in result:
            print("Error acquiring token:", result.get("error_description"))
            exit(1)
            
        access_token = result["access_token"]
        print("✅ Access Token Acquired!")
        return True
        
    except Exception as e:
        print(f"Authentication failed: {e}")
        print("\n🔧 TROUBLESHOOTING:")
        print("1. Make sure your Azure App Registration has 'http://localhost:8080' as a redirect URI")
        print("2. Check that the CLIENT_ID is correct")
        print("3. Verify you have internet connectivity")
        print("4. Try running: pip install --upgrade msal")
        print("5. Ensure your app is configured as a 'Public client' application")
        return False

def make_graph_request(endpoint, access_token):
    """Make a request to Microsoft Graph API"""
    curl_cmd = [
        "curl", "-s",
        "-H", f"Authorization: Bearer {access_token}",
        "-H", "Accept: application/json",
        f"https://graph.microsoft.com/v1.0{endpoint}"
    ]
    
    result = subprocess.run(curl_cmd, capture_output=True, text=True)
    
    if result.returncode != 0:
        print(f"❌ API request failed: {result.stderr}")
        return None
    
    try:
        return json.loads(result.stdout)
    except json.JSONDecodeError:
        print(f"❌ Failed to parse JSON response: {result.stdout}")
        return None

def get_notebooks():
    """Get list of user's notebooks"""
    print("📚 Fetching notebooks...")
    response = make_graph_request("/me/onenote/notebooks", access_token)
    
    if not response or 'value' not in response:
        print("❌ Failed to fetch notebooks")
        return []
    
    notebooks = response['value']
    print(f"✅ Found {len(notebooks)} notebooks")
    return notebooks

def get_sections(notebook_id):
    """Get list of sections in a notebook"""
    print("📑 Fetching sections...")
    response = make_graph_request(f"/me/onenote/notebooks/{notebook_id}/sections", access_token)
    
    if not response or 'value' not in response:
        print("❌ Failed to fetch sections")
        return []
    
    sections = response['value']
    print(f"✅ Found {len(sections)} sections")
    return sections

def get_pages(section_id):
    """Get list of pages in a section"""
    print("📄 Fetching pages...")
    response = make_graph_request(f"/me/onenote/sections/{section_id}/pages", access_token)
    
    if not response or 'value' not in response:
        print("❌ Failed to fetch pages")
        return []
    
    pages = response['value']
    print(f"✅ Found {len(pages)} pages")
    return pages

def check_page_has_ink(page_id):
    """Check if a page contains any handwritten content"""
    print("🔍 Checking for handwritten content...")
    
    # First, try to get page content without InkML to check if page exists
    url = f"https://graph.microsoft.com/v1.0/me/onenote/pages/{page_id}/content"
    
    curl_cmd = [
        "curl", "-s",
        "-H", f"Authorization: Bearer {access_token}",
        "-H", "Accept: text/html",
        url
    ]
    
    result = subprocess.run(curl_cmd, capture_output=True, text=True)
    
    if result.returncode != 0:
        print("❌ Failed to access page")
        return False
    
    # Check if the page content contains any ink-related elements
    content = result.stdout.lower()
    has_ink_indicators = any(indicator in content for indicator in [
        'inkml', 'trace', 'stroke', 'handwriting', 'pen'
    ])
    
    if has_ink_indicators:
        print("✅ Page appears to contain handwritten content")
        return True
    else:
        print("⚠️  Page may not contain handwritten content")
        return True  # Still allow conversion attempt

def interactive_selection():
    """Interactive selection of notebook, section, and page"""
    print("\n" + "="*50)
    print("🎯 OneNote InkML Converter - Interactive Selection")
    print("="*50)
    
    # Get notebooks
    notebooks = get_notebooks()
    if not notebooks:
        print("❌ No notebooks found")
        return None, None, None
    
    # Display notebooks
    print("\n📚 Available Notebooks:")
    for i, notebook in enumerate(notebooks, 1):
        name = notebook.get('displayName', 'Unnamed Notebook')
        print(f"  {i}. {name}")
    
    # Select notebook
    while True:
        try:
            choice = int(input(f"\nSelect notebook (1-{len(notebooks)}): ")) - 1
            if 0 <= choice < len(notebooks):
                selected_notebook = notebooks[choice]
                break
            else:
                print("❌ Invalid selection. Please try again.")
        except ValueError:
            print("❌ Please enter a valid number.")
    
    print(f"✅ Selected: {selected_notebook.get('displayName', 'Unnamed Notebook')}")
    
    # Get sections
    sections = get_sections(selected_notebook['id'])
    if not sections:
        print("❌ No sections found in this notebook")
        return selected_notebook, None, None
    
    # Display sections
    print("\n📑 Available Sections:")
    for i, section in enumerate(sections, 1):
        name = section.get('displayName', 'Unnamed Section')
        print(f"  {i}. {name}")
    
    # Select section
    while True:
        try:
            choice = int(input(f"\nSelect section (1-{len(sections)}): ")) - 1
            if 0 <= choice < len(sections):
                selected_section = sections[choice]
                break
            else:
                print("❌ Invalid selection. Please try again.")
        except ValueError:
            print("❌ Please enter a valid number.")
    
    print(f"✅ Selected: {selected_section.get('displayName', 'Unnamed Section')}")
    
    # Get pages
    pages = get_pages(selected_section['id'])
    if not pages:
        print("❌ No pages found in this section")
        return selected_notebook, selected_section, None
    
    # Display pages
    print("\n📄 Available Pages:")
    for i, page in enumerate(pages, 1):
        title = page.get('title', 'Untitled Page')
        # Truncate long titles
        if len(title) > 50:
            title = title[:47] + "..."
        print(f"  {i}. {title}")
    
    # Select page
    while True:
        try:
            choice = int(input(f"\nSelect page (1-{len(pages)}): ")) - 1
            if 0 <= choice < len(pages):
                selected_page = pages[choice]
                break
            else:
                print("❌ Invalid selection. Please try again.")
        except ValueError:
            print("❌ Please enter a valid number.")
    
    print(f"✅ Selected: {selected_page.get('title', 'Untitled Page')}")
    
    return selected_notebook, selected_section, selected_page

def fetch_page_content(page_id):
    """Fetch OneNote page content with InkML"""
    print(f"📡 Fetching page content with InkML...")
    
    url = f"https://graph.microsoft.com/beta/me/onenote/pages/{page_id}/content?includeInkML=true"
    
    curl_cmd = [
        "curl", "-s",
        "-H", f"Authorization: Bearer {access_token}",
        "-H", "Accept: text/html",
        url
    ]
    
    result = subprocess.run(curl_cmd, capture_output=True, text=True)
    
    if result.returncode != 0:
        print(f"❌ Failed to fetch page content: {result.stderr}")
        return None
    
    return result.stdout

def extract_inkml_data(html_content):
    """Extract InkML data from OneNote HTML content"""
    inkml_pattern = r'Content-Type: application/inkml\+xml; charset=utf-8\s*\n\s*\n(.*?)(?=\n--[a-f0-9-]+--)'
    match = re.search(inkml_pattern, html_content, re.DOTALL)
    
    if not match:
        print("❌ No InkML content found in the page")
        return None
    
    inkml_xml = match.group(1).strip()
    
    try:
        root = ET.fromstring(inkml_xml)
        
        # Debug: Print InkML structure
        print(f"📋 InkML structure found:")
        print(f"   - Root tag: {root.tag}")
        
        # Check for traceGroup
        namespaces = {
            'inkml': 'http://www.w3.org/2003/InkML',
            'msink': 'http://schemas.microsoft.com/ink/2010/main'
        }
        
        trace_groups = root.findall('.//inkml:traceGroup', namespaces)
        print(f"   - Trace groups found: {len(trace_groups)}")
        
        traces = root.findall('.//inkml:trace', namespaces)
        print(f"   - Traces found: {len(traces)}")
        
        if len(traces) == 0:
            print("   - ⚠️  No ink traces found in the InkML data")
        
        return root
    except ET.ParseError as e:
        print(f"❌ Error parsing XML: {e}")
        return None

def parse_coordinates(trace_text):
    """Parse coordinate string into list of (x, y, pressure) tuples"""
    if not trace_text:
        return []
    
    coordinates = []
    points = trace_text.strip().split(',')
    
    for point in points:
        point = point.strip()
        if point:
            parts = point.split()
            if len(parts) >= 2:
                try:
                    x = float(parts[0])
                    y = float(parts[1])
                    pressure = float(parts[2]) if len(parts) > 2 else 24575
                    coordinates.append((x, y, pressure))
                except ValueError:
                    continue
    
    return coordinates

def normalize_coordinates(coordinates, page_width=800, page_height=600):
    """Normalize coordinates to fit on page"""
    if not coordinates:
        return []
    
    x_coords = [coord[0] for coord in coordinates]
    y_coords = [coord[1] for coord in coordinates]
    
    min_x, max_x = min(x_coords), max(x_coords)
    min_y, max_y = min(y_coords), max(y_coords)
    
    margin = 50
    scale_x = (page_width - 2 * margin) / (max_x - min_x) if max_x > min_x else 1
    scale_y = (page_height - 2 * margin) / (max_y - min_y) if max_y > min_y else 1
    scale = min(scale_x, scale_y)
    
    normalized = []
    for x, y, pressure in coordinates:
        norm_x = (x - min_x) * scale + margin
        norm_y = page_height - ((y - min_y) * scale + margin)
        normalized.append((norm_x, norm_y, pressure))
    
    return normalized

def hex_to_rgb(hex_color):
    """Convert hex color to RGB tuple"""
    hex_color = hex_color.lstrip('#')
    return tuple(int(hex_color[i:i+2], 16) / 255.0 for i in (0, 2, 4))

def create_ink_pdf(inkml_root, page_title, output_filename="ink_strokes.pdf"):
    """Create PDF with rendered ink strokes"""
    namespaces = {
        'inkml': 'http://www.w3.org/2003/InkML',
        'msink': 'http://schemas.microsoft.com/ink/2010/main'
    }
    
    # Get brush properties
    brushes = {}
    for brush in inkml_root.findall('.//inkml:brush', namespaces):
        brush_id = brush.get('xml:id', 'default')
        color = '#000000'
        width = 2.0
        
        for prop in brush.findall('.//inkml:brushProperty', namespaces):
            name = prop.get('name')
            value = prop.get('value')
            
            if name == 'color':
                color = value
            elif name == 'width':
                try:
                    width = float(value) / 100.0
                except ValueError:
                    width = 2.0
        
        brushes[brush_id] = {'color': color, 'width': width}
    
    # Get all traces
    traces = inkml_root.findall('.//inkml:trace', namespaces)
    
    if len(traces) == 0:
        print("❌ No traces found in InkML")
        print("💡 This page might not contain any handwritten content")
        print("   The InkML structure shows an empty traceGroup")
        return False
    
    # Create PDF
    c = canvas.Canvas(output_filename, pagesize=A4)
    page_width, page_height = A4
    
    # Title
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, page_height - 50, "OneNote Ink Strokes")
    
    c.setFont("Helvetica", 12)
    c.drawString(50, page_height - 80, f"Page: {page_title}")
    c.drawString(50, page_height - 100, f"Total strokes: {len(traces)}")
    
    # Process each trace
    all_coordinates = []
    for trace in traces:
        trace_data = trace.text.strip() if trace.text else ""
        coordinates = parse_coordinates(trace_data)
        all_coordinates.extend(coordinates)
    
    if all_coordinates:
        normalized_coords = normalize_coordinates(all_coordinates, page_width - 100, page_height - 150)
        
        trace_start = 0
        for i, trace in enumerate(traces):
            trace_data = trace.text.strip() if trace.text else ""
            coordinates = parse_coordinates(trace_data)
            trace_end = trace_start + len(coordinates)
            
            if trace_start < len(normalized_coords):
                trace_coords = normalized_coords[trace_start:trace_end]
                
                brush_ref = trace.get('brushRef', 'default')
                brush_props = brushes.get(brush_ref, {'color': '#000000', 'width': 2.0})
                
                rgb_color = hex_to_rgb(brush_props['color'])
                c.setStrokeColorRGB(*rgb_color)
                c.setLineWidth(brush_props['width'])
                
                if len(trace_coords) > 1:
                    path = c.beginPath()
                    path.moveTo(trace_coords[0][0], trace_coords[0][1])
                    for x, y, _ in trace_coords[1:]:
                        path.lineTo(x, y)
                    c.drawPath(path)
            
            trace_start = trace_end
    
    c.save()
    print(f"✅ PDF created: {output_filename}")
    return True

def main():
    """Main function"""
    print("🚀 OneNote InkML Converter")
    print("Interactive notebook, section, and page selection with PDF conversion")
    
    # Authenticate
    if not authenticate():
        return
    
    # Interactive selection
    notebook, section, page = interactive_selection()
    
    if not page:
        print("❌ No page selected. Exiting.")
        return
    
    # Check if page has handwritten content
    if not check_page_has_ink(page['id']):
        print("❌ Cannot access page content")
        return
    
    # Fetch page content
    html_content = fetch_page_content(page['id'])
    if not html_content:
        print("❌ Failed to fetch page content")
        return
    
    # Save HTML content
    output_file = "onenote_page_with_inkml.html"
    with open(output_file, "w", encoding="utf-8") as f:
        f.write(html_content)
    
    print(f"✅ Saved OneNote page to {output_file}")
    
    # Extract InkML and convert to PDF
    print("\n🎨 Converting to PDF...")
    inkml_root = extract_inkml_data(html_content)
    
    if inkml_root is not None:
        page_title = page.get('title', 'Untitled Page')
        success = create_ink_pdf(inkml_root, page_title, "ink_strokes.pdf")
        
        if success:
            print("\n🎉 Conversion completed successfully!")
            print("📁 Files created:")
            print(f"  - {output_file} (HTML with InkML)")
            print(f"  - ink_strokes.pdf (PDF with rendered ink)")
            print("\n📄 You can now open ink_strokes.pdf to view your ink strokes")
        else:
            print("❌ Failed to create PDF")
            print("\n💡 Tips:")
            print("   - Try selecting a different page that contains handwritten notes")
            print("   - Make sure the page has actual pen/digital ink content")
            print("   - Some pages may only contain text or images")
    else:
        print("❌ No InkML data found in the page")
        print("💡 This page might not contain any handwritten content")
        print("   Try selecting a different page with handwritten notes")

if __name__ == "__main__":
    main() 