# PyInstaller runtime hook for win32com
import sys
import os

# Add win32com to the path
try:
    import win32com.client
    import pythoncom
    # Initialize COM
    pythoncom.CoInitialize()
except ImportError:
    pass
