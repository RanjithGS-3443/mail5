# Nokia RR Mailer - Executable Build Guide

## 🚀 Building the Executable

### Option 1: Using Batch File (Recommended)
1. **Double-click** `build_exe.bat`
2. **Wait for build to complete**
3. **Find your executable** in the `dist` folder

### Option 2: Manual Build
```bash
pyinstaller --onefile --windowed --name "Nokia_RR_Mailer" --add-data "templates;templates" --add-data "static;static" --add-data "uploads;uploads" --add-data "app.py;." --hidden-import flask --hidden-import flask_cors --hidden-import pandas --hidden-import numpy --hidden-import openpyxl --hidden-import werkzeug --hidden-import email --hidden-import smtplib --hidden-import ssl --hidden-import logging --hidden-import datetime --hidden-import os --hidden-import tempfile --hidden-import json --hidden-import pathlib --hidden-import threading --hidden-import webbrowser --hidden-import subprocess --hidden-import time --hidden-import sys launcher.py
```

## 📁 What Gets Included
- ✅ **Flask Application** (app.py)
- ✅ **HTML Templates** (templates folder)
- ✅ **Static Files** (CSS, JS, images)
- ✅ **Uploads Folder** (for Excel files)
- ✅ **All Dependencies** (pandas, numpy, etc.)

## 🎯 Features of the Executable
- **Single .exe file** - No installation needed
- **Automatic browser opening** - App opens in browser automatically
- **Portable** - Can be shared and run on any Windows machine
- **Self-contained** - All dependencies included
- **Professional branding** - Nokia company information

## 📱 How to Use the Executable

### For End Users:
1. **Double-click** `Nokia_RR_Mailer.exe`
2. **Wait for startup** (console window will show progress)
3. **Browser opens automatically** with the application
4. **Use the app** as normal
5. **Close the console window** to stop the application

### For Sharing:
1. **Copy** `dist\Nokia_RR_Mailer.exe` to any location
2. **Share the .exe file** with others
3. **No installation required** - just run the file

## 🔧 Troubleshooting

### Common Issues:
- **Port 5000 already in use**: Close other applications using port 5000
- **Browser doesn't open**: Manually go to `http://localhost:5000`
- **Missing dependencies**: The exe includes everything needed

### System Requirements:
- **Windows 10/11** (64-bit recommended)
- **4GB RAM** minimum
- **100MB free space** for the executable
- **Internet connection** for email functionality

## 📋 What the Executable Does
1. **Starts Flask server** on localhost:5000
2. **Opens browser automatically** to the application
3. **Runs the full Nokia RR Mailer** application
4. **Handles Excel processing** and email sending
5. **Manages all functionality** without external dependencies

## 🎉 Benefits
- **Professional distribution** - Single file to share
- **No Python installation** required on target machines
- **Consistent experience** across different computers
- **Easy deployment** - Just copy and run
- **Branded application** with Nokia information

## 📞 Support
If you encounter issues:
1. Check the console output for error messages
2. Ensure port 5000 is not in use
3. Try running as administrator if needed
4. Check Windows Firewall settings

---
**Built with PyInstaller** - Professional Python packaging solution
