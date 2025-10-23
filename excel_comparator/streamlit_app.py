"""
Streamlit Application for Excel Comparator

This is the main Streamlit application that provides a user interface
for comparing two Excel files based on a primary identifier column.
"""

import streamlit as st
import pandas as pd
import tempfile
import os
from io import BytesIO
from excel_comparator import ExcelComparator
import plotly.express as px
import plotly.graph_objects as go

# Set page configuration
st.set_page_config(
    page_title="Excel Comparator",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .section-header {
        font-size: 1.5rem;
        color: #2c3e50;
        margin-top: 2rem;
        margin-bottom: 1rem;
    }
    .metric-container {
        background-color: #f8f9fa;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 0.5rem 0;
    }
    .difference-highlight {
        background-color: #fff3cd;
        padding: 0.5rem;
        border-radius: 0.25rem;
        border-left: 4px solid #ffc107;
    }
    .success-box {
        background-color: #d4edda;
        color: #155724;
        padding: 1rem;
        border-radius: 0.5rem;
        border: 1px solid #c3e6cb;
    }
    .error-box {
        background-color: #f8d7da;
        color: #721c24;
        padding: 1rem;
        border-radius: 0.5rem;
        border: 1px solid #f5c6cb;
    }
</style>
""", unsafe_allow_html=True)

def main():
    """Main function to run the Streamlit application."""
    
    # Title and description
    st.markdown('<h1 class="main-header">📊 Excel Comparator</h1>', unsafe_allow_html=True)
    st.markdown("""
    <div style="text-align: center; margin-bottom: 2rem;">
        <p style="font-size: 1.2rem; color: #666;">
            Compare two Excel files and identify differences, additions, and deletions based on a primary identifier column.
        </p>
    </div>
    """, unsafe_allow_html=True)
    
    # Initialize session state
    if 'comparison_results' not in st.session_state:
        st.session_state.comparison_results = None
    if 'comparator' not in st.session_state:
        st.session_state.comparator = ExcelComparator()
    
    # Sidebar for file uploads and settings
    with st.sidebar:
        st.markdown("### 📁 File Upload")
        
        # File upload section
        file1 = st.file_uploader(
            "Choose first Excel file:",
            type=['xlsx', 'xls'],
            help="Upload the first Excel file for comparison"
        )
        
        file2 = st.file_uploader(
            "Choose second Excel file:",
            type=['xlsx', 'xls'],
            help="Upload the second Excel file for comparison"
        )
        
        st.markdown("---")
        
        # Sheet selection and primary key configuration
        if file1 and file2:
            st.markdown("### ⚙️ Configuration")
            
            # Save uploaded files temporarily
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp1:
                tmp1.write(file1.getbuffer())
                temp_file1 = tmp1.name
            
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp2:
                tmp2.write(file2.getbuffer())
                temp_file2 = tmp2.name
            
            try:
                # Get sheet names
                sheets1 = st.session_state.comparator.get_sheet_names(temp_file1)
                sheets2 = st.session_state.comparator.get_sheet_names(temp_file2)
                
                # Sheet selection
                sheet1 = st.selectbox(
                    f"Select sheet from {file1.name}:",
                    sheets1,
                    help="Choose the sheet to compare from the first file"
                )
                
                sheet2 = st.selectbox(
                    f"Select sheet from {file2.name}:",
                    sheets2,
                    help="Choose the sheet to compare from the second file"
                )
                
                # Load sample data to get column names
                if sheet1 and sheet2:
                    try:
                        sample_df1 = st.session_state.comparator.load_excel_file(temp_file1, sheet1)
                        sample_df2 = st.session_state.comparator.load_excel_file(temp_file2, sheet2)
                        
                        # Get common columns for primary key selection
                        common_cols = list(set(sample_df1.columns) & set(sample_df2.columns))
                        
                        if common_cols:
                            primary_key = st.selectbox(
                                "Select Primary Identifier Column:",
                                common_cols,
                                help="Choose the column that uniquely identifies each row"
                            )
                            
                            # Compare button
                            if st.button("🔍 Compare Files", type="primary", use_container_width=True):
                                with st.spinner("Comparing files..."):
                                    try:
                                        results = st.session_state.comparator.compare_files(
                                            temp_file1, temp_file2,
                                            sheet1, sheet2,
                                            primary_key
                                        )
                                        st.session_state.comparison_results = results
                                        st.success("✅ Comparison completed successfully!")
                                    except Exception as e:
                                        st.error(f"❌ Error during comparison: {str(e)}")
                        else:
                            st.warning("⚠️ No common columns found between the selected sheets.")
                    
                    except Exception as e:
                        st.error(f"❌ Error loading sheets: {str(e)}")
            
            except Exception as e:
                st.error(f"❌ Error reading Excel files: {str(e)}")
            
            finally:
                # Clean up temporary files
                try:
                    os.unlink(temp_file1)
                    os.unlink(temp_file2)
                except:
                    pass
    
    # Main content area
    if st.session_state.comparison_results:
        display_comparison_results(st.session_state.comparison_results)
    else:
        display_welcome_message()

def display_welcome_message():
    """Display welcome message and instructions."""
    
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        st.markdown("""
        <div style="text-align: center; padding: 2rem; background-color: #f8f9fa; border-radius: 1rem; margin: 2rem 0;">
            <h3>🚀 How to Use</h3>
            <ol style="text-align: left; font-size: 1.1rem; line-height: 2;">
                <li>Upload two Excel files using the sidebar</li>
                <li>Select the sheets you want to compare</li>
                <li>Choose a primary identifier column</li>
                <li>Click "Compare Files" to start the analysis</li>
            </ol>
            <p style="margin-top: 1.5rem; font-style: italic; color: #666;">
                The comparator will identify differences, additions, and deletions between your files.
            </p>
        </div>
        """, unsafe_allow_html=True)

def display_comparison_results(results):
    """Display the comparison results."""
    
    st.markdown('<h2 class="section-header">📈 Comparison Results</h2>', unsafe_allow_html=True)
    
    # Summary metrics
    summary = results['summary']
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.metric(
            label="📄 Records in File 1",
            value=summary['total_records_file1']
        )
    
    with col2:
        st.metric(
            label="📄 Records in File 2",
            value=summary['total_records_file2']
        )
    
    with col3:
        st.metric(
            label="🔄 Common Records",
            value=summary['common_records']
        )
    
    with col4:
        st.metric(
            label="⚠️ Records with Differences",
            value=summary['records_with_differences']
        )
    
    # Additional metrics
    col5, col6, col7 = st.columns(3)
    
    with col5:
        st.metric(
            label="➖ Only in File 1",
            value=summary['records_only_in_file1'],
            delta=f"-{summary['records_only_in_file1']}" if summary['records_only_in_file1'] > 0 else None
        )
    
    with col6:
        st.metric(
            label="➕ Only in File 2",
            value=summary['records_only_in_file2'],
            delta=f"+{summary['records_only_in_file2']}" if summary['records_only_in_file2'] > 0 else None
        )
    
    with col7:
        st.metric(
            label="📊 Common Columns",
            value=len(summary['common_columns'])
        )
    
    # Visualization
    create_comparison_charts(results)
    
    # Detailed results tabs
    tab1, tab2, tab3, tab4 = st.tabs([
        "🔍 Differences", 
        "➖ Only in File 1", 
        "➕ Only in File 2", 
        "📊 Summary Details"
    ])
    
    with tab1:
        display_differences(results['differences'], results['primary_key'])
    
    with tab2:
        display_unique_records(results['only_in_file1'], "File 1", results['primary_key'])
    
    with tab3:
        display_unique_records(results['only_in_file2'], "File 2", results['primary_key'])
    
    with tab4:
        display_summary_details(results['summary'])
    
    # Export functionality
    create_export_section(results)

def create_comparison_charts(results):
    """Create visualization charts for the comparison results."""
    
    st.markdown('<h3 class="section-header">📊 Comparison Overview</h3>', unsafe_allow_html=True)
    
    col1, col2 = st.columns(2)
    
    with col1:
        # Pie chart for record distribution
        labels = ['Common Records', 'Only in File 1', 'Only in File 2']
        values = [
            results['summary']['common_records'],
            results['summary']['records_only_in_file1'],
            results['summary']['records_only_in_file2']
        ]
        
        fig_pie = px.pie(
            values=values, 
            names=labels,
            title="Record Distribution",
            color_discrete_sequence=['#2E86AB', '#A23B72', '#F18F01']
        )
        st.plotly_chart(fig_pie, use_container_width=True)
    
    with col2:
        # Bar chart for comparison metrics
        categories = ['Total File 1', 'Total File 2', 'Common', 'Differences']
        counts = [
            results['summary']['total_records_file1'],
            results['summary']['total_records_file2'],
            results['summary']['common_records'],
            results['summary']['records_with_differences']
        ]
        
        fig_bar = px.bar(
            x=categories,
            y=counts,
            title="Comparison Metrics",
            color=categories,
            color_discrete_sequence=['#1f77b4', '#ff7f0e', '#2ca02c', '#d62728']
        )
        st.plotly_chart(fig_bar, use_container_width=True)

def display_differences(differences, primary_key):
    """Display the differences found between files."""
    
    if not differences:
        st.info("🎉 No differences found between the files!")
        return
    
    st.markdown(f"**Found {len(differences)} records with differences:**")
    
    # Create a searchable and filterable view
    search_term = st.text_input("🔍 Search differences:", placeholder="Enter search term...")
    
    for i, diff in enumerate(differences):
        # Filter based on search term
        if search_term:
            search_match = False
            if search_term.lower() in str(diff['primary_key']).lower():
                search_match = True
            else:
                for col_diff in diff['differences']:
                    if (search_term.lower() in str(col_diff['column']).lower() or
                        search_term.lower() in str(col_diff['file1_value']).lower() or
                        search_term.lower() in str(col_diff['file2_value']).lower()):
                        search_match = True
                        break
            
            if not search_match:
                continue
        
        with st.expander(f"**{primary_key}: {diff['primary_key']}** ({len(diff['differences'])} differences)"):
            diff_data = []
            for col_diff in diff['differences']:
                diff_data.append({
                    'Column': col_diff['column'],
                    'File 1 Value': col_diff['file1_value'],
                    'File 2 Value': col_diff['file2_value']
                })
            
            diff_df = pd.DataFrame(diff_data)
            st.dataframe(diff_df, use_container_width=True)

def display_unique_records(df, file_name, primary_key):
    """Display records that exist only in one file."""
    
    if df.empty:
        st.info(f"ℹ️ No unique records found in {file_name}")
        return
    
    st.markdown(f"**Records only in {file_name}:** {len(df)} records")
    
    # Reset index to show the primary key as a column
    display_df = df.reset_index()
    
    # Add search functionality
    if len(display_df) > 10:
        search_term = st.text_input(
            f"🔍 Search {file_name} unique records:", 
            placeholder="Enter search term...",
            key=f"search_{file_name.replace(' ', '_')}"
        )
        
        if search_term:
            mask = display_df.astype(str).apply(
                lambda x: x.str.contains(search_term, case=False, na=False)
            ).any(axis=1)
            display_df = display_df[mask]
    
    st.dataframe(display_df, use_container_width=True)
    
    # Option to download as CSV
    csv = display_df.to_csv(index=False)
    st.download_button(
        label=f"📥 Download {file_name} unique records as CSV",
        data=csv,
        file_name=f"unique_records_{file_name.replace(' ', '_').lower()}.csv",
        mime="text/csv"
    )

def display_summary_details(summary):
    """Display detailed summary information."""
    
    st.markdown("### 📋 Detailed Summary")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("**File Statistics:**")
        st.write(f"• Total records in File 1: {summary['total_records_file1']}")
        st.write(f"• Total records in File 2: {summary['total_records_file2']}")
        st.write(f"• Common records: {summary['common_records']}")
        st.write(f"• Records with differences: {summary['records_with_differences']}")
    
    with col2:
        st.markdown("**Unique Records:**")
        st.write(f"• Only in File 1: {summary['records_only_in_file1']}")
        st.write(f"• Only in File 2: {summary['records_only_in_file2']}")
        st.write(f"• Common columns analyzed: {len(summary['common_columns'])}")
    
    if summary['common_columns']:
        st.markdown("**Common Columns:**")
        cols_per_row = 4
        for i in range(0, len(summary['common_columns']), cols_per_row):
            cols = st.columns(cols_per_row)
            for j, col_name in enumerate(summary['common_columns'][i:i+cols_per_row]):
                with cols[j]:
                    st.write(f"• {col_name}")

def create_export_section(results):
    """Create export functionality for comparison results."""
    
    st.markdown('<h3 class="section-header">📤 Export Results</h3>', unsafe_allow_html=True)
    
    col1, col2 = st.columns(2)
    
    with col1:
        if st.button("📊 Generate Excel Report", type="secondary", use_container_width=True):
            try:
                # Create Excel report in memory
                output = BytesIO()
                
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    # Summary sheet
                    summary_df = pd.DataFrame([results['summary']])
                    summary_df.to_excel(writer, sheet_name='Summary', index=False)
                    
                    # Differences sheet
                    if results['differences']:
                        diff_data = []
                        for diff in results['differences']:
                            for col_diff in diff['differences']:
                                diff_data.append({
                                    'Primary Key': diff['primary_key'],
                                    'Column': col_diff['column'],
                                    'File 1 Value': col_diff['file1_value'],
                                    'File 2 Value': col_diff['file2_value']
                                })
                        
                        diff_df = pd.DataFrame(diff_data)
                        diff_df.to_excel(writer, sheet_name='Differences', index=False)
                    
                    # Records only in file 1
                    if not results['only_in_file1'].empty:
                        only_file1_df = results['only_in_file1'].reset_index()
                        only_file1_df.to_excel(writer, sheet_name='Only in File 1', index=False)
                    
                    # Records only in file 2
                    if not results['only_in_file2'].empty:
                        only_file2_df = results['only_in_file2'].reset_index()
                        only_file2_df.to_excel(writer, sheet_name='Only in File 2', index=False)
                
                output.seek(0)
                
                st.download_button(
                    label="📥 Download Excel Report",
                    data=output.getvalue(),
                    file_name="comparison_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
                
                st.success("✅ Excel report generated successfully!")
                
            except Exception as e:
                st.error(f"❌ Error generating Excel report: {str(e)}")
    
    with col2:
        # JSON export option
        if st.button("📄 Export as JSON", type="secondary", use_container_width=True):
            try:
                # Prepare JSON data (convert DataFrames to dict)
                json_data = {
                    'summary': results['summary'],
                    'differences': results['differences'],
                    'only_in_file1': results['only_in_file1'].reset_index().to_dict('records') if not results['only_in_file1'].empty else [],
                    'only_in_file2': results['only_in_file2'].reset_index().to_dict('records') if not results['only_in_file2'].empty else [],
                    'primary_key': results['primary_key']
                }
                
                import json
                json_str = json.dumps(json_data, indent=2, default=str)
                
                st.download_button(
                    label="📥 Download JSON Report",
                    data=json_str,
                    file_name="comparison_report.json",
                    mime="application/json"
                )
                
                st.success("✅ JSON report ready for download!")
                
            except Exception as e:
                st.error(f"❌ Error generating JSON report: {str(e)}")

if __name__ == "__main__":
    main()