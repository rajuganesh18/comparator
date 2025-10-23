"""
Test script for Excel Comparator

This script demonstrates the basic functionality of the Excel Comparator
and can be used to test the core features without the Streamlit interface.
"""

import pandas as pd
import os
from excel_comparator import ExcelComparator


def create_sample_data():
    """Create sample Excel files for testing."""
    
    # Sample data for first file
    data1 = {
        'ID': [1, 2, 3, 4, 5],
        'Name': ['Alice', 'Bob', 'Charlie', 'David', 'Eve'],
        'Age': [25, 30, 35, 28, 32],
        'City': ['New York', 'London', 'Paris', 'Tokyo', 'Berlin'],
        'Salary': [50000, 60000, 55000, 48000, 62000]
    }
    
    # Sample data for second file (with some differences)
    data2 = {
        'ID': [1, 2, 3, 5, 6],  # David (ID 4) removed, Frank (ID 6) added
        'Name': ['Alice', 'Bob', 'Charlie', 'Eve', 'Frank'],
        'Age': [26, 30, 35, 33, 29],  # Alice's age changed, Eve's age changed
        'City': ['New York', 'Manchester', 'Paris', 'Berlin', 'Sydney'],  # Bob's city changed
        'Salary': [50000, 65000, 55000, 62000, 58000]  # Bob's salary changed
    }
    
    # Create DataFrames
    df1 = pd.DataFrame(data1)
    df2 = pd.DataFrame(data2)
    
    # Save to Excel files
    df1.to_excel('test_file1.xlsx', index=False, sheet_name='Employees')
    df2.to_excel('test_file2.xlsx', index=False, sheet_name='Employees')
    
    print("✅ Sample Excel files created: test_file1.xlsx and test_file2.xlsx")
    return 'test_file1.xlsx', 'test_file2.xlsx'


def test_excel_comparator():
    """Test the Excel Comparator functionality."""
    
    print("🧪 Testing Excel Comparator...")
    print("=" * 50)
    
    # Create sample data
    file1, file2 = create_sample_data()
    
    try:
        # Initialize comparator
        comparator = ExcelComparator()
        
        # Get sheet names
        print(f"📋 Sheets in {file1}: {comparator.get_sheet_names(file1)}")
        print(f"📋 Sheets in {file2}: {comparator.get_sheet_names(file2)}")
        
        # Perform comparison
        print("\n🔍 Performing comparison...")
        results = comparator.compare_files(
            file1, file2,
            'Employees', 'Employees',
            'ID'
        )
        
        # Display results
        print("\n📊 COMPARISON RESULTS")
        print("=" * 30)
        
        summary = results['summary']
        print(f"Total records in File 1: {summary['total_records_file1']}")
        print(f"Total records in File 2: {summary['total_records_file2']}")
        print(f"Common records: {summary['common_records']}")
        print(f"Records with differences: {summary['records_with_differences']}")
        print(f"Records only in File 1: {summary['records_only_in_file1']}")
        print(f"Records only in File 2: {summary['records_only_in_file2']}")
        
        # Show differences
        if results['differences']:
            print(f"\n⚠️  DIFFERENCES FOUND ({len(results['differences'])} records):")
            for diff in results['differences']:
                print(f"\n  🔑 ID: {diff['primary_key']}")
                for col_diff in diff['differences']:
                    print(f"    📝 {col_diff['column']}: '{col_diff['file1_value']}' → '{col_diff['file2_value']}'")
        
        # Show unique records
        if not results['only_in_file1'].empty:
            print(f"\n➖ ONLY IN FILE 1:")
            print(results['only_in_file1'].to_string())
        
        if not results['only_in_file2'].empty:
            print(f"\n➕ ONLY IN FILE 2:")
            print(results['only_in_file2'].to_string())
        
        # Test export functionality
        print(f"\n📤 Exporting results to comparison_report.xlsx...")
        comparator.export_differences_to_excel('comparison_report.xlsx')
        print("✅ Export completed successfully!")
        
        print(f"\n🎉 Test completed successfully!")
        
    except Exception as e:
        print(f"❌ Error during testing: {str(e)}")
        raise
    
    finally:
        # Clean up test files
        try:
            os.remove(file1)
            os.remove(file2)
            print(f"\n🧹 Cleaned up test files")
        except:
            pass


def test_edge_cases():
    """Test edge cases and error handling."""
    
    print("\n🧪 Testing Edge Cases...")
    print("=" * 30)
    
    # Test with empty data
    empty_data1 = pd.DataFrame({'ID': [], 'Name': [], 'Value': []})
    normal_data = pd.DataFrame({
        'ID': [1, 2],
        'Name': ['Test1', 'Test2'],
        'Value': [100, 200]
    })
    
    empty_data1.to_excel('empty_file.xlsx', index=False)
    normal_data.to_excel('normal_file.xlsx', index=False)
    
    comparator = ExcelComparator()
    
    try:
        results = comparator.compare_files(
            'empty_file.xlsx', 'normal_file.xlsx',
            'Sheet1', 'Sheet1',
            'ID'
        )
        
        print("✅ Empty file comparison handled successfully")
        print(f"   Only in File 2: {results['summary']['records_only_in_file2']} records")
        
    except Exception as e:
        print(f"❌ Error with empty file: {str(e)}")
    
    finally:
        # Clean up
        try:
            os.remove('empty_file.xlsx')
            os.remove('normal_file.xlsx')
        except:
            pass


if __name__ == "__main__":
    print("🚀 Excel Comparator Test Suite")
    print("=" * 50)
    
    # Run main tests
    test_excel_comparator()
    
    # Run edge case tests
    test_edge_cases()
    
    print("\n✨ All tests completed!")
    print("\nTo run the Streamlit application:")
    print("streamlit run streamlit_app.py")