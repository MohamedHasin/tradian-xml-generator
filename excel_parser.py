"""
Excel Parser and Validator for Tradian XML Generator
Handles reading and validating Excel manifest data
"""

import pandas as pd
from typing import Dict, List, Tuple, Any
from datetime import datetime


class ValidationError:
    """Represents a validation error"""
    def __init__(self, scope: str, message: str, sheet: str = None, row: int = None, column: str = None):
        self.scope = scope  # 'excel', 'schema', or 'system'
        self.message = message
        self.sheet = sheet
        self.row = row
        self.column = column
    
    def __str__(self):
        parts = [f"[{self.scope.upper()}]"]
        if self.sheet:
            parts.append(f"Sheet '{self.sheet}'")
        if self.row:
            parts.append(f"Row {self.row}")
        if self.column:
            parts.append(f"Column '{self.column}'")
        parts.append(self.message)
        return " - ".join(parts)


# Required columns for Header sheet
REQUIRED_HEADER_COLUMNS = [
    'customs_office_code',
    'voyage_number',
    'date_of_departure',
    'place_of_departure_code',
    'place_of_destination_code',
    'nationality_of_transporter_code',
]

# Required columns for BLs sheet
REQUIRED_BOL_COLUMNS = [
    'bol_no',
    'cargo_type',
    'no_of_packages',
    'package_type_code',
    'goods_gross_weight',
    'goods_description',
]


def parse_excel_file(file) -> Tuple[Dict[str, pd.DataFrame], List[ValidationError]]:
    """
    Parse Excel file and return dataframes for Header and BLs sheets
    
    Args:
        file: File object from Streamlit file_uploader
        
    Returns:
        Tuple of (dataframes dict, errors list)
    """
    errors = []
    dfs = {}
    
    try:
        # Read all sheets
        excel_file = pd.ExcelFile(file)
        
        # Check for required sheets
        if 'Header' not in excel_file.sheet_names:
            errors.append(ValidationError('excel', 'Missing required sheet: "Header"'))
        
        if 'BLs' not in excel_file.sheet_names:
            errors.append(ValidationError('excel', 'Missing required sheet: "BLs"'))
        
        if errors:
            return dfs, errors
        
        # Parse Header sheet
        header_df = pd.read_excel(file, sheet_name='Header')
        if header_df.empty:
            errors.append(ValidationError('excel', 'Header sheet is empty', sheet='Header'))
            return dfs, errors
        
        # Parse BLs sheet
        bols_df = pd.read_excel(file, sheet_name='BLs')
        if bols_df.empty:
            errors.append(ValidationError('excel', 'BLs sheet is empty', sheet='BLs'))
            return dfs, errors
        
        dfs['Header'] = header_df
        dfs['BLs'] = bols_df
        
        return dfs, errors
        
    except Exception as e:
        errors.append(ValidationError('system', f'Failed to parse Excel file: {str(e)}'))
        return dfs, errors


def validate_header_data(header_df: pd.DataFrame) -> List[ValidationError]:
    """Validate Header sheet data"""
    errors = []
    
    # Get actual columns
    actual_columns = header_df.columns.tolist()
    
    # Check for required columns
    for col in REQUIRED_HEADER_COLUMNS:
        if col not in actual_columns:
            errors.append(ValidationError(
                'excel',
                f'Missing required column: "{col}"',
                sheet='Header',
                column=col
            ))
    
    # If missing columns, return early
    if errors:
        return errors
    
    # Validate data in first row (assuming single header row)
    row_data = header_df.iloc[0]
    
    for col in REQUIRED_HEADER_COLUMNS:
        value = row_data[col]
        if pd.isna(value) or str(value).strip() == '':
            errors.append(ValidationError(
                'excel',
                f'Missing or empty required field: "{col}"',
                sheet='Header',
                row=2,  # Excel row (1 = header, 2 = first data row)
                column=col
            ))
    
    # Validate date format
    if 'date_of_departure' in actual_columns:
        date_val = row_data['date_of_departure']
        if not pd.isna(date_val):
            try:
                if isinstance(date_val, str):
                    datetime.strptime(date_val, '%Y-%m-%d')
            except ValueError:
                errors.append(ValidationError(
                    'excel',
                    'Date of departure must be in YYYY-MM-DD format',
                    sheet='Header',
                    row=2,
                    column='date_of_departure'
                ))
    
    return errors


def validate_bols_data(bols_df: pd.DataFrame) -> List[ValidationError]:
    """Validate BLs sheet data"""
    errors = []
    
    # Get actual columns
    actual_columns = bols_df.columns.tolist()
    
    # Check for required columns
    for col in REQUIRED_BOL_COLUMNS:
        if col not in actual_columns:
            errors.append(ValidationError(
                'excel',
                f'Missing required column: "{col}"',
                sheet='BLs',
                column=col
            ))
    
    # If missing columns, return early
    if errors:
        return errors
    
    # Validate each row
    for idx, row in bols_df.iterrows():
        excel_row = idx + 2  # +2 because Excel is 1-indexed and has header row
        
        # Check required fields
        for col in REQUIRED_BOL_COLUMNS:
            value = row[col]
            if pd.isna(value) or str(value).strip() == '':
                errors.append(ValidationError(
                    'excel',
                    f'Missing or empty required field: "{col}"',
                    sheet='BLs',
                    row=excel_row,
                    column=col
                ))
        
        # Validate numeric fields
        if 'no_of_packages' in actual_columns and not pd.isna(row['no_of_packages']):
            try:
                val = float(row['no_of_packages'])
                if val <= 0:
                    errors.append(ValidationError(
                        'excel',
                        'Number of packages must be greater than 0',
                        sheet='BLs',
                        row=excel_row,
                        column='no_of_packages'
                    ))
            except (ValueError, TypeError):
                errors.append(ValidationError(
                    'excel',
                    'Number of packages must be a number',
                    sheet='BLs',
                    row=excel_row,
                    column='no_of_packages'
                ))
        
        if 'goods_gross_weight' in actual_columns and not pd.isna(row['goods_gross_weight']):
            try:
                val = float(row['goods_gross_weight'])
                if val <= 0:
                    errors.append(ValidationError(
                        'excel',
                        'Goods gross weight must be greater than 0',
                        sheet='BLs',
                        row=excel_row,
                        column='goods_gross_weight'
                    ))
            except (ValueError, TypeError):
                errors.append(ValidationError(
                    'excel',
                    'Goods gross weight must be a number',
                    sheet='BLs',
                    row=excel_row,
                    column='goods_gross_weight'
                ))
    
    return errors


def validate_excel_data(dfs: Dict[str, pd.DataFrame]) -> List[ValidationError]:
    """
    Validate all Excel data
    
    Args:
        dfs: Dictionary of dataframes {'Header': df, 'BLs': df}
        
    Returns:
        List of validation errors
    """
    errors = []
    
    if 'Header' in dfs:
        errors.extend(validate_header_data(dfs['Header']))
    
    if 'BLs' in dfs:
        errors.extend(validate_bols_data(dfs['BLs']))
    
    return errors
