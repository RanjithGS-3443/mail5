# RR Summary - Excel Data Grouping Tool

A web-based application that allows you to upload Excel files, select sheets, and group data by Recruiter Name and Email, organizing RR data by the person responsible for each position.

## Features

- **Excel File Upload**: Support for .xlsx and .xls files
- **Drag & Drop**: Easy file upload with drag and drop functionality
- **Sheet Selection**: View and select from all sheets in the uploaded Excel file
- **Smart Data Detection**: Automatically detects RR-related columns in your data
- **Data Grouping**: Groups data by Recruiter Name and Email
- **Modern UI**: Beautiful, responsive interface with Bootstrap 5
- **Real-time Processing**: Process Excel files directly in the browser

## How to Use

### 1. Upload Excel File
- Drag and drop your Excel file onto the upload area, or
- Click "Browse Files" to select a file from your computer
- Supported formats: .xlsx, .xls

### 2. Select Sheet
- After uploading, all sheets in the file will be displayed
- Choose the sheet containing your RR data from the dropdown

### 3. Generate Groups
- Click the "Generate Recruiter Groups" button
- The application will automatically:
  - Detect column headers (RR Title, RR No, Positions, Aging, Recruiter Name, Email)
  - Process the data
  - Group by Recruiter Name and Email
  - Display results in a formatted table

### 4. View Results
- Data is displayed in a table format organized by recruiter
- Each recruiter group has a header showing total RRs and positions
- Groups are visually separated with styling
- Data is sorted by Recruiter Name and then by Email

## Data Structure Expected

The application expects Excel data with columns similar to:
- **RR Title**: Job title/position name
- **RR No**: Requisition request number
- **No of Positions**: Number of available positions
- **RR Aging**: Age of the requisition request (in days)
- **Recruiter Name**: Name of the recruiter (used for grouping)
- **Recruiter Email**: Email address of the recruiter (used for grouping)

## Technical Details

- **Frontend**: HTML5, CSS3, JavaScript (ES6+)
- **Libraries**: Bootstrap 5, Font Awesome, SheetJS (XLSX)
- **Browser Support**: Modern browsers with ES6 support
- **File Processing**: Client-side processing (no server required)

## Getting Started

1. **Download Files**: Save `index.html`, `script.js`, and `README.md` to a folder
2. **Open Application**: Double-click `index.html` or open it in a web browser
3. **Upload Excel File**: Use the upload area to select your Excel file
4. **Process Data**: Follow the steps above to group and view your data

## Browser Compatibility

- Chrome 60+
- Firefox 55+
- Safari 12+
- Edge 79+

## Notes

- All processing is done in your browser - no data is sent to external servers
- Large Excel files may take a moment to process
- The application automatically detects column headers, but works best with standard RR data formats
- You can refresh the page to start over with a new file

## Troubleshooting

**"No valid data found" error**: Ensure your Excel sheet contains data with recognizable column headers related to RR information.

**File upload issues**: Make sure you're using a supported Excel format (.xlsx or .xls) and that the file isn't corrupted.

**Slow performance**: Large Excel files may take longer to process. Consider breaking very large files into smaller sheets.

## License

This application is provided as-is for educational and business use.
