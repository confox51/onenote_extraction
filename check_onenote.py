import winreg

# Check OneNote ProgIDs in registry
prog_ids = [
    "OneNote.Application",
    "OneNote.Application.15",  # OneNote 2013
    "OneNote.Application.16",  # OneNote 2016
]

for prog_id in prog_ids:
    try:
        key = winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id)
        print(f"✓ Found: {prog_id}")
        winreg.CloseKey(key)
    except FileNotFoundError:
        print(f"✗ Not found: {prog_id}")

print("\nTrying to connect and check methods...")
import win32com.client

for prog_id in ["OneNote.Application", "OneNote.Application.15", "OneNote.Application.16"]:
    try:
        on = win32com.client.Dispatch(prog_id)
        print(f"\n✓ Connected to {prog_id}")
        print(f"   Type: {type(on)}")
        
        # Try to check if methods exist
        try:
            # Try calling with different signatures
            result = on.GetHierarchy("", 2, "")
            print(f"   GetHierarchy works! XML length: {len(result)}")
            break
        except TypeError as e:
            print(f"   GetHierarchy exists but wrong signature: {e}")
        except AttributeError as e:
            print(f"   GetHierarchy not found: {e}")
        except Exception as e:
            print(f"   GetHierarchy error: {type(e).__name__}: {e}")
            
    except Exception as e:
        print(f"✗ Could not connect to {prog_id}: {e}")
