# Excel Comparator

A powerful Streamlit application for comparing two Excel files based on a primary identifier column. This tool helps identify differences, additions, and deletions between Excel files with an intuitive web interface.

## Features

- 📊 **Excel File Comparison**: Compare two Excel files side by side
- 🔍 **Sheet Selection**: Choose specific sheets from each Excel file
- 🔑 **Primary Key Based**: Compare based on a user-selected primary identifier column
- 📈 **Visual Analytics**: Interactive charts and visualizations of comparison results
- 📁 **Multiple Export Formats**: Export results as Excel or JSON reports
- 🎯 **Detailed Analysis**: View differences, additions, and deletions with detailed breakdowns
- 🔍 **Search and Filter**: Search through comparison results easily
- 💻 **User-Friendly Interface**: Clean, modern Streamlit web interface

## Installation

1. Clone the repository:
```bash
git clone <repository-url>
cd comparator
```

2. Install the required dependencies:
```bash
pip install -r requirements.txt
```

## Usage

1. **Start the application**:
```bash
streamlit run streamlit_app.py
```

2. **Upload Excel files**:
   - Use the sidebar to upload two Excel files (.xlsx or .xls format)
   - The application supports multiple sheets within each file

3. **Configure comparison**:
   - Select the sheets you want to compare from each file
   - Choose a primary identifier column (must exist in both sheets)
   - This column will be used to match records between the files

4. **Run comparison**:
   - Click the "Compare Files" button to start the analysis
   - The application will process the files and generate comprehensive results

5. **View results**:
   - **Summary**: Overview metrics and statistics
   - **Differences**: Records that exist in both files but have different values
   - **Only in File 1**: Records that exist only in the first file
   - **Only in File 2**: Records that exist only in the second file
   - **Visualizations**: Interactive charts showing comparison overview

6. **Export results**:
   - Download detailed Excel reports with multiple sheets
   - Export results as JSON for further processing

## File Structure

```
comparator/
├── streamlit_app.py          # Main Streamlit application
├── excel_comparator.py       # Core comparison logic
├── requirements.txt          # Python dependencies
├── README.md                # This file
└── .git/                    # Git repository
```

## Core Components

### ExcelComparator Class

The `ExcelComparator` class provides the core functionality:

- `load_excel_file()`: Load Excel files and specific sheets
- `get_sheet_names()`: Retrieve all sheet names from an Excel file
- `prepare_data()`: Prepare data for comparison with primary key indexing
- `compare_files()`: Main comparison logic
- `export_differences_to_excel()`: Export results to Excel format

### Streamlit Interface

The Streamlit application provides:

- File upload interface
- Sheet and column selection
- Real-time comparison results
- Interactive visualizations
- Export functionality

## Comparison Logic

The application performs the following analysis:

1. **Data Loading**: Loads specified sheets from both Excel files
2. **Data Preparation**: Sets the primary identifier as index and handles duplicates
3. **Record Matching**: Identifies common records based on the primary key
4. **Difference Detection**: Compares values for each column in common records
5. **Unique Record Identification**: Finds records that exist only in one file
6. **Result Compilation**: Organizes all findings into a comprehensive report

## Example Use Cases

- **Data Migration Validation**: Compare data before and after migration
- **Version Control**: Compare different versions of the same dataset
- **Quality Assurance**: Validate data consistency between systems
- **Audit Trails**: Track changes in data over time
- **Merge Validation**: Verify data integrity after merging datasets

## Technical Requirements

- Python 3.7 or higher
- Modern web browser for the Streamlit interface
- Sufficient memory to handle your Excel files (for large files, consider chunking)

## Error Handling

The application includes comprehensive error handling for:

- Invalid Excel file formats
- Missing sheets or columns
- Duplicate primary keys
- Memory limitations
- File access issues

## Performance Considerations

- For large Excel files (>100MB), consider splitting into smaller chunks
- The application loads entire sheets into memory for comparison
- Processing time depends on file size and number of differences found

## Contributing

Feel free to contribute to this project by:

1. Forking the repository
2. Creating a feature branch
3. Making your changes
4. Submitting a pull request

## License

This project is open source and available under the MIT License.

## Support

If you encounter any issues or have questions, please create an issue in the repository or contact the development team.

---

**Happy Comparing! 📊**