import win32com.client

# Test different calling patterns for GetHierarchy
on = win32com.client.Dispatch("OneNote.Application")
print("Connected to OneNote")

# According to MSDN, GetHierarchy signature is:
# void GetHierarchy(
#   [in] BSTR bstrStartNodeID,
#   [in] HierarchyScope hsScope,
#   [out] BSTR *pbstrHierarchyXmlOut,
#   [in] XMLSchema xsSchema
# );

# In Python win32com, [out] parameters become return values
# Let's try different ways:

print("\n1. Try: GetHierarchy('', 2)")
try:
    result = on.GetHierarchy('', 2)
    print(f"   Success! Type: {type(result)}, Length: {len(result) if isinstance(result, str) else 'N/A'}")
    if isinstance(result, str):
        print(f"   First 200 chars: {result[:200]}")
except Exception as e:
    print(f"   Failed: {e}")

print("\n2. Try: GetHierarchy('', 2, '')")
try:
    result = on.GetHierarchy('', 2, '')
    print(f"   Success! Type: {type(result)}, Length: {len(result) if isinstance(result, str) else 'N/A'}")
except Exception as e:
    print(f"   Failed: {e}")

print("\n3. Try with schema param: GetHierarchy('', 2, '', 0)")
try:
    result = on.GetHierarchy('', 2, '', 0)
    print(f"   Success! Type: {type(result)}, Length: {len(result) if isinstance(result, str) else 'N/A'}")
except Exception as e:
    print(f"   Failed: {e}")
