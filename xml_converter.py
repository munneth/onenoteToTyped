#!/usr/bin/env python3
"""
Convert OneNote InkML to formatted XML
"""

import re
import xml.etree.ElementTree as ET
from xml.dom import minidom

def extract_inkml_from_onenote(filename):
    """Extract InkML from OneNote page file"""
    
    with open(filename, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Find the InkML section
    inkml_pattern = r'Content-Type: application/inkml\+xml; charset=utf-8\s*\n\s*\n(.*?)(?=\n--[a-f0-9-]+--)'
    match = re.search(inkml_pattern, content, re.DOTALL)
    
    if not match:
        print("❌ No InkML content found")
        return None
    
    return match.group(1).strip()

def format_xml(xml_string):
    """Format XML with proper indentation"""
    try:
        root = ET.fromstring(xml_string)
        rough_string = ET.tostring(root, 'unicode')
        reparsed = minidom.parseString(rough_string)
        return reparsed.toprettyxml(indent="  ")
    except ET.ParseError as e:
        print(f"❌ Error parsing XML: {e}")
        return None

def convert_onenote_to_xml(input_file, output_file="inkml_formatted.xml"):
    """Convert OneNote file to formatted InkML XML"""
    
    print(f"📄 Converting {input_file} to XML...")
    
    # Extract InkML
    inkml_content = extract_inkml_from_onenote(input_file)
    
    if not inkml_content:
        return False
    
    # Format XML
    formatted_xml = format_xml(inkml_content)
    
    if not formatted_xml:
        return False
    
    # Save to file
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(formatted_xml)
    
    print(f"✅ XML saved to: {output_file}")
    
    # Count traces
    try:
        root = ET.fromstring(inkml_content)
        traces = root.findall('.//{http://www.w3.org/2003/InkML}trace')
        print(f"📊 Found {len(traces)} ink traces")
    except:
        pass
    
    return True

if __name__ == "__main__":
    import sys
    
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
    else:
        input_file = "onenote_page_with_inkml.html"
    
    success = convert_onenote_to_xml(input_file)
    
    if not success:
        print("❌ Conversion failed")
        exit(1) 