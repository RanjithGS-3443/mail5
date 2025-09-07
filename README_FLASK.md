# RR Summary - Flask Excel Data Grouping Tool

A robust Flask web application that processes Excel files server-side and groups RR (Requisition Request) data by Recruiter Name and Email. This application solves the loading issues of client-side processing by handling all Excel operations on the server.

## 🚀 **Features**

- **Server-side Processing**: Fast and reliable Excel file processing using Flask and Pandas
- **Excel Support**: Handles .xlsx and .xls files up to 16MB
- **Smart Column Detection**: Automatically identifies RR-related columns
- **Recruiter Grouping**: Groups data by Recruiter Name and Email
- **Real-time Statistics**: Shows total recruiters, RRs, and positions
- **Modern UI**: Beautiful Bootstrap 5 interface with drag & drop
- **Sample Data**: Download sample Excel file for testing
- **Error Handling**: Comprehensive error handling and user feedback

## 🛠️ **Technology Stack**

- **Backend**: Flask (Python web framework)
- **Data Processing**: Pandas (Excel file handling)
- **Frontend**: HTML5, CSS3, JavaScript (ES6+)
- **UI Framework**: Bootstrap 5
- **Icons**: Font Awesome 6
- **File Support**: openpyxl, xlrd

## 📋 **Prerequisites**

- Python 3.8 or higher
- pip (Python package installer)
- Modern web browser

## 🚀 **Installation & Setup**

### 1. **Clone/Download Files**
Ensure you have these files in your project directory:
- `app.py` - Main Flask application
- `templates/index.html` - HTML template
- `requirements.txt` - Python dependencies
- `README_FLASK.md` - This file

### 2. **Create Virtual Environment (Recommended)**
```bash
# Windows
python -m venv venv
venv\Scripts\activate

# macOS/Linux
python3 -m venv venv
source venv/bin/activate
```

### 3. **Install Dependencies**
```bash
pip install -r requirements.txt
```

### 4. **Run the Application**
```bash
python app.py
```

### 5. **Access the Application**
Open your web browser and go to: `http://localhost:5000`

## 📖 **How to Use**

### **Step 1: Upload Excel File**
- Drag & drop your Excel file onto the upload area, or
- Click "Browse Files" to select a file
- Supported formats: .xlsx, .xls (Max: 16MB)

### **Step 2: Select Sheet**
- After upload, all sheets in the file will be displayed
- Choose the sheet containing your RR data
- Each sheet shows row count and column information

### **Step 3: Generate Groups**
- Click "Generate Recruiter Groups"
- The server will process the data and group by recruiter
- View real-time statistics and grouped results

### **Step 4: View Results**
- **Statistics Cards**: Total recruiters, RRs, and positions
- **Grouped Table**: Data organized by recruiter with clear headers
- **Visual Separation**: Clear boundaries between recruiter groups

## 📊 **Expected Data Structure**

Your Excel file should have columns similar to:
- **SI. No**: Serial number
- **RR No**: Requisition request number
- **RR Title**: Job title/position name
- **No of Positions**: Number of available positions
- **RR Aging**: Age of the requisition request (in days)
- **Recruiter Name**: Name of the recruiter
- **Recruiter Email**: Email address of the recruiter

## 🔧 **API Endpoints**

- **GET /** - Main application page
- **POST /upload** - Upload Excel file
- **POST /process_sheet** - Process specific sheet and group data
- **GET /download_sample** - Download sample Excel file

## 📁 **Project Structure**

```
emailerr/
├── app.py                 # Main Flask application
├── templates/
│   └── index.html        # HTML template
├── uploads/              # Temporary upload folder (auto-created)
├── requirements.txt       # Python dependencies
├── README_FLASK.md       # This file
└── Nokia Requisition Report_Sample data base.xlsx  # Your Excel file
```

## 🎯 **Grouping Logic**

The application groups data using this hierarchy:
1. **Primary Group**: Recruiter Name
2. **Secondary Group**: Recruiter Email (for cases with same name, different email)
3. **Sorting**: Alphabetically by recruiter name, then by email

## 📈 **Benefits Over Client-side Processing**

- ✅ **No Loading Issues**: Server handles all heavy processing
- ✅ **Better Performance**: Faster processing of large files
- ✅ **Reliable**: No browser compatibility issues
- ✅ **Scalable**: Can handle larger files and more complex operations
- ✅ **Secure**: File processing happens on server, not in user's browser

## 🐛 **Troubleshooting**

### **Common Issues:**

1. **"Module not found" errors**
   - Ensure virtual environment is activated
   - Run `pip install -r requirements.txt`

2. **Port already in use**
   - Change port in `app.py`: `app.run(port=5001)`
   - Or kill process using port 5000

3. **File upload fails**
   - Check file size (max 16MB)
   - Ensure file is .xlsx or .xls format
   - Check console for error messages

4. **Processing errors**
   - Verify Excel file structure matches expected format
   - Check that sheet contains valid data
   - Look for error messages in the application

### **Debug Mode:**
The application runs in debug mode by default. For production:
```python
# In app.py, change:
app.run(debug=False, host='0.0.0.0', port=5000)
```

## 🔒 **Security Features**

- File size limits (16MB max)
- File type validation (.xlsx, .xls only)
- Secure filename handling
- Temporary file cleanup
- Input validation and sanitization

## 🚀 **Deployment**

### **Local Development:**
```bash
python app.py
```

### **Production Deployment:**
```bash
# Using Gunicorn (recommended)
pip install gunicorn
gunicorn -w 4 -b 0.0.0.0:5000 app:app

# Using Waitress (Windows)
pip install waitress
waitress-serve --host=0.0.0.0 --port=5000 app:app
```

## 📝 **Customization**

### **Change File Size Limit:**
```python
# In app.py
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024  # 32MB
```

### **Add More File Types:**
```python
# In app.py
ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'csv'}
```

### **Modify Grouping Logic:**
Edit the `group_data_by_recruiter()` function in `app.py`

## 🤝 **Support**

If you encounter issues:
1. Check the console/terminal for error messages
2. Verify your Excel file structure
3. Ensure all dependencies are installed
4. Check that the Flask server is running

## 📄 **License**

This application is provided as-is for educational and business use.

---

**Happy Excel Processing! 🎉**
