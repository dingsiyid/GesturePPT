import win32com.client

print("Testing PowerPoint COM...")
try:
    app = win32com.client.Dispatch('PowerPoint.Application')
    print("OK - PowerPoint COM is available")
    app.Quit()
except Exception as e:
    print(f"FAIL - PowerPoint COM not available: {e}")

print("\nTesting WPS COM...")
try:
    app = win32com.client.Dispatch('WPS.Application')
    print("OK - WPS COM is available")
    app.Quit()
except Exception as e:
    print(f"FAIL - WPS COM not available: {e}")

print("\nTesting Kingsoft Presentation COM...")
try:
    app = win32com.client.Dispatch('Kingsoft.Presentation.Application')
    print("OK - Kingsoft Presentation COM is available")
    app.Quit()
except Exception as e:
    print(f"FAIL - Kingsoft Presentation COM not available: {e}")