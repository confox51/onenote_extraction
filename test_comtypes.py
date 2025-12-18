from comtypes.client import CreateObject

try:
    onenote = CreateObject("OneNote.Application.15")
    print(f"Connected via comtypes: {type(onenote)}")
    
    # Try GetHierarchy with comtypes
    xml_out = ""
    result = onenote.GetHierarchy("", 2, xml_out)
    print(f"GetHierarchy returned: {type(result)}")
    print(f"Result length: {len(result) if result else 0}")
    if result:
        print("Success! First 500 chars:")
        print(result[:500])
except Exception as e:
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
