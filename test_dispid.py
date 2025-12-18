import win32com.client
import pythoncom

# Try using Invoke with method name directly  
on = win32com.client.Dispatch("OneNote.Application.15")
print("Connected")

# Try using pythoncom constants and Invoke
DISPATCH_METHOD = 1
try:
    # Get the IDispatch interface
    idisp = on._oleobj_
    
    # Try to get the DISPID for GetHierarchy
    try:
        dispid = idisp.GetIDsOfNames("GetHierarchy")
        print(f"Found DISPID: {dispid}")
    except Exception as e:
        print(f"Cannot get DISPID: {e}")
        print("Trying known DISPIDs...")
        
        # Try common method IDs (GetHierarchy is often DISPID 1)
        for test_id in [1, 2, 3, 4, 5]:
            try:
                result = idisp.Invoke(test_id, 0, DISPATCH_METHOD, True, "", 2, "")
                print(f"DISPID {test_id} worked! Result type: {type(result)}")
                if isinstance(result, str) and len(result) > 100:
                    print(f"This might be GetHierarchy! Length: {len(result)}")
                    print(result[:200])
                    break
            except Exception as e:
                print(f"DISPID {test_id} failed: {type(e).__name__}")
                
except Exception as e:
    print(f"Error: {e}")
    import traceback
    traceback.print_exc()
