#!/usr/bin/env python3
"""
Convert InkML data to PDF with rendered ink strokes
"""

import re
import xml.etree.ElementTree as ET
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.colors import Color
import math

def extract_inkml_data(filename):
    """Extract InkML data from OneNote file"""
    
    with open(filename, 'r', encoding='utf-8') as f:
        content = f.read()
    
    # Find the InkML section
    inkml_pattern = r'Content-Type: application/inkml\+xml; charset=utf-8\s*\n\s*\n(.*?)(?=\n--[a-f0-9-]+--)'
    match = re.search(inkml_pattern, content, re.DOTALL)
    
    if not match:
        print("❌ No InkML content found")
        return None
    
    inkml_xml = match.group(1).strip()
    
    try:
        root = ET.fromstring(inkml_xml)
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
    
    # Find bounds
    x_coords = [coord[0] for coord in coordinates]
    y_coords = [coord[1] for coord in coordinates]
    
    min_x, max_x = min(x_coords), max(x_coords)
    min_y, max_y = min(y_coords), max(y_coords)
    
    # Calculate scale to fit on page with margin
    margin = 50
    scale_x = (page_width - 2 * margin) / (max_x - min_x) if max_x > min_x else 1
    scale_y = (page_height - 2 * margin) / (max_y - min_y) if max_y > min_y else 1
    scale = min(scale_x, scale_y)
    
    # Normalize coordinates
    normalized = []
    for x, y, pressure in coordinates:
        norm_x = (x - min_x) * scale + margin
        norm_y = page_height - ((y - min_y) * scale + margin)  # Flip Y axis
        normalized.append((norm_x, norm_y, pressure))
    
    return normalized

def hex_to_rgb(hex_color):
    """Convert hex color to RGB tuple"""
    hex_color = hex_color.lstrip('#')
    return tuple(int(hex_color[i:i+2], 16) / 255.0 for i in (0, 2, 4))

def create_ink_pdf(inkml_root, output_filename="ink_strokes.pdf"):
    """Create PDF with rendered ink strokes"""
    
    # Define namespaces
    namespaces = {
        'inkml': 'http://www.w3.org/2003/InkML',
        'msink': 'http://schemas.microsoft.com/ink/2010/main'
    }
    
    # Get brush properties
    brushes = {}
    for brush in inkml_root.findall('.//inkml:brush', namespaces):
        brush_id = brush.get('xml:id', 'default')
        color = '#000000'  # Default black
        width = 2.0  # Default width
        
        for prop in brush.findall('.//inkml:brushProperty', namespaces):
            name = prop.get('name')
            value = prop.get('value')
            
            if name == 'color':
                color = value
            elif name == 'width':
                try:
                    width = float(value) / 100.0  # Convert from himetric
                except ValueError:
                    width = 2.0
        
        brushes[brush_id] = {'color': color, 'width': width}
    
    # Get all traces
    traces = inkml_root.findall('.//inkml:trace', namespaces)
    
    if not traces:
        print("❌ No traces found in InkML")
        return False
    
    # Create PDF
    c = canvas.Canvas(output_filename, pagesize=A4)
    page_width, page_height = A4
    
    # Title
    c.setFont("Helvetica-Bold", 16)
    c.drawString(50, page_height - 50, "OneNote Ink Strokes")
    
    c.setFont("Helvetica", 12)
    c.drawString(50, page_height - 80, f"Total strokes: {len(traces)}")
    
    # Process each trace
    all_coordinates = []
    for trace in traces:
        trace_data = trace.text.strip() if trace.text else ""
        coordinates = parse_coordinates(trace_data)
        all_coordinates.extend(coordinates)
    
    if all_coordinates:
        # Normalize all coordinates together
        normalized_coords = normalize_coordinates(all_coordinates, page_width - 100, page_height - 150)
        
        # Group coordinates back by trace
        trace_start = 0
        for i, trace in enumerate(traces):
            trace_data = trace.text.strip() if trace.text else ""
            coordinates = parse_coordinates(trace_data)
            trace_end = trace_start + len(coordinates)
            
            if trace_start < len(normalized_coords):
                trace_coords = normalized_coords[trace_start:trace_end]
                
                # Get brush properties
                brush_ref = trace.get('brushRef', 'default')
                brush_props = brushes.get(brush_ref, {'color': '#000000', 'width': 2.0})
                
                # Set color and width
                rgb_color = hex_to_rgb(brush_props['color'])
                c.setStrokeColorRGB(*rgb_color)
                c.setLineWidth(brush_props['width'])
                
                # Draw the stroke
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
    print("🎨 Converting InkML to PDF...")
    
    # Extract and parse InkML
    inkml_root = extract_inkml_data("onenote_page_with_inkml.html")
    
    if inkml_root:
        # Create PDF
        success = create_ink_pdf(inkml_root, "ink_strokes.pdf")
        
        if success:
            print("\n📄 PDF created successfully!")
            print("📁 File: ink_strokes.pdf")
            print("🎯 You can now open this PDF to view your ink strokes")
        else:
            print("❌ Failed to create PDF")
    else:
        print("❌ Failed to extract InkML data")

if __name__ == "__main__":
    main() 