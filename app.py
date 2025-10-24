"""
Tradian XML Generator
Streamlit application for converting Excel manifest data to AWMDS XML format
"""

import streamlit as st
from pathlib import Path
import os
from datetime import datetime

from excel_parser import parse_excel_file, validate_excel_data, ValidationError
from xml_generator import build_awmds_xml
from validator import validate_xml_against_xsd


# Page configuration
st.set_page_config(
    page_title="Tradian XML Generator",
    page_icon="🚢",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Custom CSS
st.markdown("""
    <style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        margin-bottom: 0.5rem;
    }
    .sub-header {
        font-size: 1.2rem;
        color: #666;
        margin-bottom: 2rem;
    }
    .success-box {
        padding: 1rem;
        border-left: 5px solid #28a745;
        background-color: #0fbd39;
        border-radius: 5px;
        margin: 1rem 0;
    }
    .error-box {
        padding: 1rem;
        border-left: 5px solid #dc3545;
        background-color: #f8d7da;
        border-radius: 5px;
        margin: 1rem 0;
    }
    .info-box {
        padding: 1rem;
        border-left: 5px solid #17a2b8;
        background-color: #d1ecf1;
        border-radius: 5px;
        margin: 1rem 0;
    }
    </style>
""", unsafe_allow_html=True)


def display_errors(errors):
    """Display validation errors grouped by scope"""
    if not errors:
        return
    
    # Group errors by scope
    excel_errors = [e for e in errors if e.scope == 'excel']
    schema_errors = [e for e in errors if e.scope == 'schema']
    system_errors = [e for e in errors if e.scope == 'system']
    
    if excel_errors:
        st.error(f"**Excel Validation Errors ({len(excel_errors)})**")
        for error in excel_errors:
            st.write(f"❌ {error}")
    
    if schema_errors:
        st.error(f"**Schema Validation Errors ({len(schema_errors)})**")
        for error in schema_errors:
            st.write(f"❌ {error}")
    
    if system_errors:
        st.error(f"**System Errors ({len(system_errors)})**")
        for error in system_errors:
            st.write(f"❌ {error}")


def main():
    # Header
    st.markdown('<div class="main-header">🚢 Tradian XML Generator</div>', unsafe_allow_html=True)
    st.markdown('<div class="sub-header">Convert Excel manifest data to AWMDS-format XML</div>', unsafe_allow_html=True)
    
    # Info box
    with st.expander("ℹ️ How to use this tool", expanded=False):
        st.markdown("""
        ### Required Excel Format
        
        Your Excel file must contain two sheets:
        
        **1. Header Sheet** - Voyage information
        - `customs_office_code` (required)
        - `voyage_number` (required)
        - `date_of_departure` (required, YYYY-MM-DD)
        - `place_of_departure_code` (required)
        - `place_of_destination_code` (required)
        - `nationality_of_transporter_code` (required)
        
        **2. BLs Sheet** - Bill of Lading details (one row per BOL)
        - `bol_no` (required)
        - `cargo_type` (required)
        - `no_of_packages` (required, number)
        - `package_type_code` (required)
        - `goods_gross_weight` (required, number)
        - `goods_description` (required)
        
        See the sample file for reference.
        """)
    
    st.markdown("---")
    
    # File upload
    st.subheader("📁 Upload Excel File")
    uploaded_file = st.file_uploader(
        "Choose an Excel file (.xlsx)",
        type=['xlsx'],
        help="Upload your Excel manifest file with Header and BLs sheets"
    )
    
    if uploaded_file is not None:
        st.success(f"✓ File uploaded: **{uploaded_file.name}**")
        
        # Add a generate button
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            generate_button = st.button("🚀 Generate XML", type="primary", use_container_width=True)
        
        if generate_button:
            with st.spinner("Processing Excel file..."):
                # Parse Excel
                dfs, parse_errors = parse_excel_file(uploaded_file)
                
                if parse_errors:
                    st.markdown('<div class="error-box">❌ <b>Failed to parse Excel file</b></div>', unsafe_allow_html=True)
                    display_errors(parse_errors)
                    return
                
                # Validate Excel data
                validation_errors = validate_excel_data(dfs)
                
                if validation_errors:
                    st.markdown('<div class="error-box">❌ <b>Excel Validation Failed</b></div>', unsafe_allow_html=True)
                    st.write(f"Found **{len(validation_errors)}** error(s). Please fix them and try again.")
                    st.markdown("---")
                    display_errors(validation_errors)
                    return
                
                st.success("✓ Excel data validated successfully")
            
            with st.spinner("Generating XML..."):
                # Generate XML
                try:
                    xml_string = build_awmds_xml(dfs['Header'], dfs['BLs'])
                    st.success("✓ XML generated successfully")
                except Exception as e:
                    st.error(f"Failed to generate XML: {str(e)}")
                    return
            
            with st.spinner("Validating XML against XSD schema..."):
                # Validate against XSD
                xsd_path = Path(__file__).parent / "tradian.xsd"
                
                if xsd_path.exists():
                    schema_errors = validate_xml_against_xsd(xml_string, str(xsd_path))
                    
                    if schema_errors:
                        st.markdown('<div class="error-box">❌ <b>XSD Schema Validation Failed</b></div>', unsafe_allow_html=True)
                        display_errors(schema_errors)
                        return
                    
                    st.success("✓ XML validated against XSD schema")
                else:
                    st.warning("⚠️ XSD schema file not found. Skipping schema validation.")
            
            # Success!
            st.markdown("---")
            st.markdown('<div class="success-box">✅ <b>Success!</b> XML generated and validated successfully</div>', unsafe_allow_html=True)
            
            # Display results
            col1, col2 = st.columns(2)
            
            with col1:
                # Statistics
                st.subheader("📊 Summary")
                st.write(f"**Total BOLs:** {len(dfs['BLs'])}")
                st.write(f"**Total Packages:** {int(dfs['BLs']['no_of_packages'].sum())}")
                st.write(f"**Total Gross Weight:** {dfs['BLs']['goods_gross_weight'].sum():.2f} kg")
            
            with col2:
                # Download button
                st.subheader("📥 Download")
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"awmds_manifest_{timestamp}.xml"
                
                st.download_button(
                    label="⬇️ Download XML File",
                    data=xml_string,
                    file_name=filename,
                    mime="application/xml",
                    use_container_width=True
                )
            
            # XML Preview
            with st.expander("🔍 Preview Generated XML", expanded=False):
                st.code(xml_string, language='xml')
    
    else:
        # Show instructions when no file uploaded
        st.info("👆 Upload an Excel file to get started")
        
        # Sample file download
        st.markdown("---")
        st.subheader("📋 Sample Files")
        st.write("Download sample files to see the expected format:")
        
        col1, col2 = st.columns(2)
        with col1:
            st.write("**Sample Excel Input**")
            st.write("Example manifest data in the correct format")
            # Would need to include sample file
        
        with col2:
            st.write("**Sample XML Output**")
            st.write("Example of generated AWMDS XML")
            # Would need to include sample file


if __name__ == "__main__":
    main()
