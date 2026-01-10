import os
import sys
import argparse
from pathlib import Path
import clr
import xml.etree.ElementTree as ET

# Add reference to Microsoft.Office.Interop.OneNote (if available)
# Otherwise we'll use numeric enum values
try:
    clr.AddReference("Microsoft.Office.Interop.OneNote")
    from Microsoft.Office.Interop.OneNote import HierarchyScope, PublishFormat
    hsNotebooks = HierarchyScope.hsNotebooks
    hsSections = HierarchyScope.hsSections  
    hsPages = HierarchyScope.hsPages
    pfPDF = PublishFormat.pfPDF
except:
    # Fallback: create enum values manually
    from System import Enum, Type, Activator
    # Get the type from OneNote application itself
    onenote_type = Type.GetTypeFromProgID("OneNote.Application")
    onenote_assembly = onenote_type.Assembly
    HierarchyScope = onenote_assembly.GetType("Microsoft.Office.Interop.OneNote.HierarchyScope")
    PublishFormat = onenote_assembly.GetType("Microsoft.Office.Interop.OneNote.PublishFormat")
    hsNotebooks = Enum.Parse(HierarchyScope, "hsNotebooks")
    hsSections = Enum.Parse(HierarchyScope, "hsSections")
    hsPages = Enum.Parse(HierarchyScope, "hsPages")
    pfPDF = Enum.Parse(PublishFormat, "pfPDF")

def get_onenote_app():
    """Connects to the OneNote application."""
    try:
        # Use .NET COM interop to connect to OneNote
        from System import Type, Activator
        onenote_type = Type.GetTypeFromProgID("OneNote.Application")
        onenote = Activator.CreateInstance(onenote_type)
        return onenote
    except Exception as e:
        print("Error connecting to OneNote. Make sure the desktop app is installed.")
        print(f"Details: {e}")
        sys.exit(1)

def find_section_by_path(onenote, section_file_path):
    """
    Find a section ID by matching the file path in the notebook hierarchy.
    This is more reliable than trying to open the .one file directly.
    """
    # Get all notebooks and their sections
    # GetHierarchy uses an out parameter in .NET
    # In pythonnet, out parameters are returned as tuple elements
    hierarchy_xml = onenote.GetHierarchy("", hsSections)
    
    ns = {'one': 'http://schemas.microsoft.com/office/onenote/2013/onenote'}
    root = ET.fromstring(hierarchy_xml)
    
    # Normalize the target path for comparison
    target_path = os.path.normpath(section_file_path).lower()
    
    # Search through all sections to find matching path
    sections = root.findall(".//one:Section", ns)
    for section in sections:
        section_path = section.get('path', '')
        if section_path and os.path.normpath(section_path).lower() == target_path:
            return section.get('ID')
    
    return None

def convert_section_to_pdfs(onenote, section_file_path, output_dir):
    """
    Finds a section in the OneNote hierarchy and exports all pages to PDF.
    """
    # Check if file exists
    if not os.path.exists(section_file_path):
        print(f"File not found: {section_file_path}")
        return
    
    # 1. Find the section ID from the hierarchy
    print(f"  Looking up section in OneNote hierarchy...")
    section_id = find_section_by_path(onenote, section_file_path)
    
    if not section_id:
        print(f"Failed to find section in OneNote hierarchy: {section_file_path}")
        print(f"  Make sure the section is part of an open notebook in OneNote.")
        return

    # 2. Get the Hierarchy (XML of pages)
    # GetHierarchy uses an out parameter in .NET
    # In pythonnet, out parameters are returned as tuple elements
    pages_xml = onenote.GetHierarchy(section_id, hsPages)
    
    # 3. Parse XML to find Page IDs
    # The namespace is usually required for parsing OneNote XML
    ns = {'one': 'http://schemas.microsoft.com/office/onenote/2013/onenote'}
    root = ET.fromstring(pages_xml)
    
    # Debug: Save XML to file for inspection
    debug_xml_path = os.path.join(output_dir, "_debug_hierarchy.xml")
    with open(debug_xml_path, 'w', encoding='utf-8') as f:
        f.write(pages_xml)
    print(f"  Debug: Saved hierarchy XML to {debug_xml_path}")
    
    # Depending on OneNote version, root might be the Section or a Notebook
    # We search specifically for 'Page' tags within this hierarchy
    # This should find all pages including subpages
    pages = root.findall(".//one:Page", ns)
    
    # Filter out pages in the recycle bin (isInRecycleBin="true")
    valid_pages = []
    for page in pages:
        if page.get('isInRecycleBin', 'false').lower() != 'true':
            valid_pages.append(page)
        else:
            print(f"  Skipping deleted page: {page.get('name', 'Unknown')}")
    
    pages = valid_pages
    
    if not pages:
        print(f"No pages found in {os.path.basename(section_file_path)}")
        return

    print(f"Found {len(pages)} pages in '{os.path.basename(section_file_path)}' (including subpages)...")

    # 4. Loop through pages and Publish to PDF
    for page in pages:
        page_name = page.get('name')
        page_id = page.get('ID')
        page_level = page.get('pageLevel', '1')
        
        # Indicate subpages with indentation in output
        indent = "  " * int(page_level)
        
        # Clean filename (remove illegal chars)
        safe_name = "".join([c for c in page_name if c.isalpha() or c.isdigit() or c==' ']).strip()
        pdf_filename = f"{safe_name}.pdf"
        pdf_path = os.path.join(output_dir, pdf_filename)
        
        # Handle duplicate filenames by appending page level or counter
        counter = 1
        while os.path.exists(pdf_path):
            pdf_filename = f"{safe_name}_{counter}.pdf"
            pdf_path = os.path.join(output_dir, pdf_filename)
            counter += 1
        
        print(f"  {indent}Exporting: {page_name} -> {pdf_filename}")
        
        try:
            # Publish(NodeID, FilePath, Format, PublishPages)
            # Format 3 = PDF
            onenote.Publish(page_id, pdf_path, pfPDF, "")
        except Exception as e:
            print(f"  {indent}Error exporting page {page_name}: {e}")

def main():
    # Parse command line arguments
    parser = argparse.ArgumentParser(
        description='Export OneNote sections (.one files) to PDFs',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
Examples:
  %(prog)s --input "C:\\Users\\you\\Documents\\OneNote\\My Notebook" --output "C:\\Users\\you\\Documents\\OneNote\\Exports"
  %(prog)s -i /path/to/sections -o /path/to/pdfs
        '''
    )
    parser.add_argument(
        '--input', '-i',
        type=Path,
        required=True,
        help='Path to the folder containing .one section files to export'
    )
    parser.add_argument(
        '--output', '-o',
        type=Path,
        required=True,
        help='Path to the output folder where PDFs will be written (a subfolder per section is created)'
    )
    
    args = parser.parse_args()
    
    input_folder = args.input
    output_base_folder = args.output

    if not os.path.exists(input_folder):
        print(f"Input folder not found: {input_folder}")
        return

    print("Connecting to OneNote...")
    onenote = get_onenote_app()
    print("Connected successfully!")
    print("Note: Sections must be part of an open notebook in OneNote to be processed.\n")

    # Loop through all .one files in the directory
    for file_name in os.listdir(input_folder):
        if file_name.endswith(".one"):
            file_path = os.path.join(input_folder, file_name)
            
            # Create a subfolder for this section's PDFs
            section_name = os.path.splitext(file_name)[0]
            section_output_dir = os.path.join(output_base_folder, section_name)
            
            if not os.path.exists(section_output_dir):
                os.makedirs(section_output_dir)
            
            print(f"Processing Section: {section_name}")
            convert_section_to_pdfs(onenote, file_path, section_output_dir)
            print("-" * 30)

    print("Conversion Complete!")

if __name__ == "__main__":
    main()