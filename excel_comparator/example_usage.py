"""
Example usage of Excel Comparator

This script shows how to use the Excel Comparator programmatically
without the Streamlit interface.
"""

from excel_comparator.excel_comparator import ExcelComparator


def main():
    """Example of using the Excel Comparator."""
    
    # Initialize the comparator
    comparator = ExcelComparator()
    
    # Example file paths (replace with your actual file paths)
    file1_path = "path/to/your/first_file.xlsx"
    file2_path = "path/to/your/second_file.xlsx"
    
    try:
        # Get available sheets
        print("Available sheets in file 1:", comparator.get_sheet_names(file1_path))
        print("Available sheets in file 2:", comparator.get_sheet_names(file2_path))
        
        # Perform comparison
        results = comparator.compare_files(
            file1_path=file1_path,
            file2_path=file2_path,
            sheet1_name="Sheet1",  # Replace with actual sheet name
            sheet2_name="Sheet1",  # Replace with actual sheet name
            primary_key="ID"       # Replace with your primary key column
        )
        
        # Access results
        summary = results['summary']
        print(f"\nSummary:")
        print(f"- Records in file 1: {summary['total_records_file1']}")
        print(f"- Records in file 2: {summary['total_records_file2']}")
        print(f"- Common records: {summary['common_records']}")
        print(f"- Records with differences: {summary['records_with_differences']}")
        
        # Export results to Excel
        comparator.export_differences_to_excel("comparison_results.xlsx")
        print("\nResults exported to comparison_results.xlsx")
        
    except Exception as e:
        print(f"Error: {e}")


if __name__ == "__main__":
    main()