import subprocess
import time
import webbrowser
import os
import sys
import threading
from pathlib import Path
import shutil
import importlib.util

def open_browser():
    """Open browser after a short delay"""
    time.sleep(3)  # Wait for Flask to start
    try:
        webbrowser.open('http://localhost:5000')
        print("✅ Browser opened automatically!")
    except Exception as e:
        print(f"❌ Could not open browser automatically: {e}")
        print("🌐 Please open your browser and go to: http://localhost:5000")

def main():
    print("🚀 Starting Nokia RR Mailer Application...")
    print("=" * 50)
    
    # Set Graph API environment variables if not already set
    # NOTE: These are placeholder values. Contact Nokia IT to get proper Azure AD credentials
    if not os.environ.get('GRAPH_CLIENT_ID'):
        # Disabled until proper Nokia Azure AD credentials are provided
        os.environ['GRAPH_CLIENT_ID'] = ''
    if not os.environ.get('GRAPH_TENANT_ID'):
        # Disabled until proper Nokia Azure AD credentials are provided  
        os.environ['GRAPH_TENANT_ID'] = ''
    
    print(f"🔑 Graph Client ID: {os.environ.get('GRAPH_CLIENT_ID', 'Not set')}")
    print(f"🔑 Graph Tenant ID: {os.environ.get('GRAPH_TENANT_ID', 'Not set')}")
    
    # Determine source (bundled) and persistent target directories
    if getattr(sys, 'frozen', False):
        source_dir = Path(sys._MEIPASS)
        # Use a persistent data dir so files exist even after temp cleanup
        target_dir = Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'Nokia_RR_Mailer'
    else:
        source_dir = Path(__file__).parent
        target_dir = source_dir

    # Ensure target directory has all required resources
    try:
        target_dir.mkdir(parents=True, exist_ok=True)
        for name in ['templates', 'static', 'uploads']:
            src = source_dir / name
            dst = target_dir / name
            if src.exists():
                if dst.exists():
                    # Merge/overwrite updated files
                    for root, dirs, files in os.walk(src):
                        rel = Path(root).relative_to(src)
                        (dst / rel).mkdir(parents=True, exist_ok=True)
                        for f in files:
                            shutil.copy2(Path(root) / f, (dst / rel) / f)
                else:
                    shutil.copytree(src, dst)
        # Copy app.py so we can import from persistent dir
        if (source_dir / 'app.py').exists():
            shutil.copy2(source_dir / 'app.py', target_dir / 'app.py')
    except Exception as e:
        print(f"❌ Failed to prepare runtime files: {e}")
        input("Press Enter to exit...")
        return

    # Change working directory to target
    os.chdir(target_dir)
    print(f"📁 Working directory: {os.getcwd()}")
    
    try:
        # Import and run the Flask app from the persistent directory
        app_path = Path(os.getcwd()) / 'app.py'
        if not app_path.exists():
            raise FileNotFoundError(f"app.py not found at {app_path}")

        spec = importlib.util.spec_from_file_location('app', str(app_path))
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)  # May raise ImportError if deps missing
        app = module.app
        print("✅ Flask application loaded successfully!")
        print("🌐 Starting server on http://localhost:5000")
        print("📱 Application will open in your browser automatically")
        print("=" * 50)
        print("💡 To stop the application, close this window or press Ctrl+C")
        print("=" * 50)
        
        # Start browser opening in a separate thread only after successful import
        browser_thread = threading.Thread(target=open_browser)
        browser_thread.daemon = True
        browser_thread.start()

        # Run the Flask app
        app.run(debug=False, host='0.0.0.0', port=5000)
        
    except ImportError as e:
         print(f"❌ Error importing Flask app: {e}")
         print("🔧 Please ensure all dependencies are installed")
         print("❌ Browser will not open due to import failure")
         input("Press Enter to exit...")
         return
    except Exception as e:
        print(f"❌ Error starting application: {e}")
        input("Press Enter to exit...")

if __name__ == '__main__':
    main()
