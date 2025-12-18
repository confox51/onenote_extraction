import win32com.client
import pythoncom

# Initialize COM
pythoncom.CoInitialize()

try:
    onenote = win32com.client.Dispatch("OneNote.Application.15")
    print("Connected to OneNote")
    print(f"Object type: {type(onenote)}")
    
    # Try using _ApplyTypes_ directly via dynamic module
    # Or use the makepy-style attribute setting
    onenote._FlagAsMethod("GetHierarchy")
    
    # Try to call GetHierarchy
    xml_out = ""
    result = onenote.GetHierarchy("", 2, xml_out)
    print(f"GetHierarchy returned: {type(result)}")
    print(f"XML length: {len(result) if isinstance(result, str) else 'Not a string'}")
    if isinstance(result, str) and len(result) > 0:
        print("Success!")
        print(result[:500])
except Exception as e:
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
finally:
    pythoncom.CoUninitialize()
