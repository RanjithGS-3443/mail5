@echo off
echo ========================================
echo Building Nokia RR Mailer Executable
echo ========================================
echo.

echo Cleaning previous builds...
if exist "dist" rmdir /s /q "dist"
if exist "build" rmdir /s /q "build"
rem Keep spec if you want to reuse custom bundling
rem if exist "*.spec" del "*.spec"

echo.
echo Installing required packages...
pip install pyinstaller pandas numpy openpyxl flask flask-cors requests msal

echo.
echo Building executable...
pyinstaller --clean --noconfirm ^
  --onefile --console ^
  --name "Nokia_RR_Mailer" ^
  --add-data "templates;templates" ^
  --add-data "static;static" ^
  --add-data "uploads;uploads" ^
  --add-data "app.py;." ^
  --hidden-import pandas --hidden-import numpy --hidden-import openpyxl --hidden-import flask_cors --hidden-import requests --hidden-import msal ^
  --hidden-import smtplib --hidden-import email --hidden-import email.mime --hidden-import email.mime.text --hidden-import email.mime.multipart ^
  --hidden-import ssl --hidden-import logging --hidden-import datetime --hidden-import os --hidden-import tempfile --hidden-import json ^
  --hidden-import pathlib --hidden-import threading --hidden-import webbrowser --hidden-import shutil --hidden-import importlib.util ^
  --hidden-import subprocess --hidden-import time --hidden-import sys --hidden-import importlib ^
  launcher.py

echo.
echo Build completed!
echo.
echo Executable location: dist\Nokia_RR_Mailer.exe
echo.
echo You can now share this .exe file with others!
echo.
pause
