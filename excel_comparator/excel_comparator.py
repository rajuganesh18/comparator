"""
Excel Comparator Module

This module provides functionality to compare two Excel files based on a primary identifier column.
It can identify differences, additions, and deletions between the files.
"""

import pandas as pd
import numpy as np
from typing import Dict, List, Tuple, Optional
import logging

# Set up logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


class ExcelComparator:
    """
    A class to compare two Excel files based on a primary identifier column.
    """
    
    def __init__(self):
        self.file1_data = None
        self.file2_data = None
        self.comparison_results = None
    
    def load_excel_file(self, file_path: str, sheet_name: str = None) -> pd.DataFrame:
        """
        Load an Excel file and return a DataFrame.
        
        Args:
            file_path (str): Path to the Excel file
            sheet_name (str): Name of the sheet to load. If None, loads the first sheet.
            
        Returns:
            pd.DataFrame: The loaded data
        """
        try:
            if sheet_name:
                df = pd.read_excel(file_path, sheet_name=sheet_name)
            else:
                df = pd.read_excel(file_path)
            
            logger.info(f"Successfully loaded {file_path} with {len(df)} rows and {len(df.columns)} columns")
            return df
        except Exception as e:
            logger.error(f"Error loading Excel file {file_path}: {str(e)}")
            raise
    
    def get_sheet_names(self, file_path: str) -> List[str]:
        """
        Get all sheet names from an Excel file.
        
        Args:
            file_path (str): Path to the Excel file
            
        Returns:
            List[str]: List of sheet names
        """
        try:
            excel_file = pd.ExcelFile(file_path)
            return excel_file.sheet_names
        except Exception as e:
            logger.error(f"Error reading sheet names from {file_path}: {str(e)}")
            raise
    
    def prepare_data(self, df: pd.DataFrame, primary_key: str) -> pd.DataFrame:
        """
        Prepare data for comparison by setting the primary key as index.
        
        Args:
            df (pd.DataFrame): The dataframe to prepare
            primary_key (str): The column name to use as primary key
            
        Returns:
            pd.DataFrame: Prepared dataframe with primary key as index
        """
        if primary_key not in df.columns:
            raise ValueError(f"Primary key '{primary_key}' not found in the dataframe columns")
        
        # Create a copy and set the primary key as index
        prepared_df = df.copy()
        prepared_df = prepared_df.set_index(primary_key)
        
        # Remove any duplicate indices
        if prepared_df.index.duplicated().any():
            logger.warning("Duplicate primary keys found. Keeping the first occurrence.")
            prepared_df = prepared_df[~prepared_df.index.duplicated(keep='first')]
        
        return prepared_df
    
    def compare_files(self, file1_path: str, file2_path: str, 
                     sheet1_name: str, sheet2_name: str, 
                     primary_key: str) -> Dict:
        """
        Compare two Excel files based on a primary identifier column.
        
        Args:
            file1_path (str): Path to the first Excel file
            file2_path (str): Path to the second Excel file
            sheet1_name (str): Sheet name in the first file
            sheet2_name (str): Sheet name in the second file
            primary_key (str): Column name to use as primary identifier
            
        Returns:
            Dict: Comparison results containing differences, additions, and deletions
        """
        try:
            # Load the Excel files
            df1 = self.load_excel_file(file1_path, sheet1_name)
            df2 = self.load_excel_file(file2_path, sheet2_name)
            
            # Store original data
            self.file1_data = df1.copy()
            self.file2_data = df2.copy()
            
            # Prepare data for comparison
            prepared_df1 = self.prepare_data(df1, primary_key)
            prepared_df2 = self.prepare_data(df2, primary_key)
            
            # Find common columns (excluding the primary key since it's now the index)
            common_columns = list(set(prepared_df1.columns) & set(prepared_df2.columns))
            
            # Align dataframes to have the same columns
            prepared_df1 = prepared_df1[common_columns]
            prepared_df2 = prepared_df2[common_columns]
            
            # Find records that exist in both files
            common_keys = set(prepared_df1.index) & set(prepared_df2.index)
            
            # Find records only in file 1 (deletions in file 2)
            only_in_file1 = set(prepared_df1.index) - set(prepared_df2.index)
            
            # Find records only in file 2 (additions in file 2)
            only_in_file2 = set(prepared_df2.index) - set(prepared_df1.index)
            
            # Find differences in common records
            differences = []
            for key in common_keys:
                row1 = prepared_df1.loc[key]
                row2 = prepared_df2.loc[key]
                
                # Compare each column
                diff_cols = []
                for col in common_columns:
                    val1 = row1[col]
                    val2 = row2[col]
                    
                    # Handle NaN values
                    if pd.isna(val1) and pd.isna(val2):
                        continue
                    elif pd.isna(val1) or pd.isna(val2) or val1 != val2:
                        diff_cols.append({
                            'column': col,
                            'file1_value': val1,
                            'file2_value': val2
                        })
                
                if diff_cols:
                    differences.append({
                        'primary_key': key,
                        'differences': diff_cols
                    })
            
            # Prepare results
            results = {
                'summary': {
                    'total_records_file1': len(prepared_df1),
                    'total_records_file2': len(prepared_df2),
                    'common_records': len(common_keys),
                    'records_only_in_file1': len(only_in_file1),
                    'records_only_in_file2': len(only_in_file2),
                    'records_with_differences': len(differences),
                    'common_columns': common_columns
                },
                'differences': differences,
                'only_in_file1': prepared_df1.loc[list(only_in_file1)] if only_in_file1 else pd.DataFrame(),
                'only_in_file2': prepared_df2.loc[list(only_in_file2)] if only_in_file2 else pd.DataFrame(),
                'primary_key': primary_key
            }
            
            self.comparison_results = results
            logger.info("Comparison completed successfully")
            
            return results
            
        except Exception as e:
            logger.error(f"Error during file comparison: {str(e)}")
            raise
    
    def export_differences_to_excel(self, output_path: str) -> None:
        """
        Export comparison results to an Excel file with multiple sheets.
        
        Args:
            output_path (str): Path for the output Excel file
        """
        if not self.comparison_results:
            raise ValueError("No comparison results available. Run compare_files first.")
        
        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # Summary sheet
                summary_df = pd.DataFrame([self.comparison_results['summary']])
                summary_df.to_excel(writer, sheet_name='Summary', index=False)
                
                # Differences sheet
                if self.comparison_results['differences']:
                    diff_data = []
                    for diff in self.comparison_results['differences']:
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
                if not self.comparison_results['only_in_file1'].empty:
                    only_file1_df = self.comparison_results['only_in_file1'].reset_index()
                    only_file1_df.to_excel(writer, sheet_name='Only in File 1', index=False)
                
                # Records only in file 2
                if not self.comparison_results['only_in_file2'].empty:
                    only_file2_df = self.comparison_results['only_in_file2'].reset_index()
                    only_file2_df.to_excel(writer, sheet_name='Only in File 2', index=False)
            
            logger.info(f"Comparison results exported to {output_path}")
            
        except Exception as e:
            logger.error(f"Error exporting results: {str(e)}")
            raise