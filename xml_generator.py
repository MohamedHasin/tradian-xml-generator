"""
XML Generator for AWMDS Format
Builds XML from Excel data using lxml
"""

import pandas as pd
from lxml import etree
from datetime import datetime
from typing import Dict


def safe_str(value) -> str:
    """Convert value to string, handling NaN and None"""
    if pd.isna(value) or value is None:
        return ''
    return str(value).strip()


def safe_number(value, default=0) -> float:
    """Convert value to number, handling NaN and None"""
    if pd.isna(value) or value is None:
        return default
    try:
        return float(value)
    except (ValueError, TypeError):
        return default


def format_date(value) -> str:
    """Format date value to YYYY-MM-DD string"""
    if pd.isna(value):
        return ''
    
    # If it's already a string in correct format
    if isinstance(value, str):
        return value.split(' ')[0].split('T')[0]
    
    # If it's a datetime object
    if isinstance(value, datetime):
        return value.strftime('%Y-%m-%d')
    
    # If it's a pandas Timestamp
    if hasattr(value, 'strftime'):
        return value.strftime('%Y-%m-%d')
    
    return str(value).split(' ')[0].split('T')[0]


def build_awmds_xml(header_df: pd.DataFrame, bols_df: pd.DataFrame) -> str:
    """
    Build AWMDS-format XML from Excel data
    
    Args:
        header_df: DataFrame from Header sheet
        bols_df: DataFrame from BLs sheet
        
    Returns:
        XML string
    """
    # Get header data (first row)
    header = header_df.iloc[0]
    
    # Calculate totals
    total_bols = len(bols_df)
    total_packages = bols_df['no_of_packages'].fillna(0).sum()
    total_gross_mass = bols_df['goods_gross_weight'].fillna(0).sum()
    
    # Count containers (rows with container_no)
    if 'container_no' in bols_df.columns:
        total_containers = bols_df['container_no'].notna().sum()
    else:
        total_containers = 0
    
    # Create root element
    root = etree.Element('Awmds')
    
    # Build General_segment
    general_segment = etree.SubElement(root, 'General_segment')
    
    # General_segment_id
    general_id = etree.SubElement(general_segment, 'General_segment_id')
    etree.SubElement(general_id, 'Customs_office_code').text = safe_str(header.get('customs_office_code', ''))
    etree.SubElement(general_id, 'Voyage_number').text = safe_str(header.get('voyage_number', ''))
    etree.SubElement(general_id, 'Date_of_departure').text = format_date(header.get('date_of_departure', ''))
    
    if 'date_of_arrival' in header.index and not pd.isna(header['date_of_arrival']):
        etree.SubElement(general_id, 'Date_of_arrival').text = format_date(header['date_of_arrival'])
    
    # Totals_segment
    totals_segment = etree.SubElement(general_segment, 'Totals_segment')
    etree.SubElement(totals_segment, 'Total_number_of_bols').text = str(int(total_bols))
    etree.SubElement(totals_segment, 'Total_number_of_packages').text = str(int(total_packages))
    etree.SubElement(totals_segment, 'Total_number_of_containers').text = str(int(total_containers))
    etree.SubElement(totals_segment, 'Total_gross_mass').text = str(total_gross_mass)
    
    # Transport_information
    transport_info = etree.SubElement(general_segment, 'Transport_information')
    
    carrier = etree.SubElement(transport_info, 'Carrier')
    etree.SubElement(carrier, 'Carrier_code').text = ''
    etree.SubElement(carrier, 'Carrier_name').text = ''
    etree.SubElement(carrier, 'Carrier_address').text = ''
    
    shipping_agent = etree.SubElement(transport_info, 'Shipping_Agent')
    etree.SubElement(shipping_agent, 'Shipping_Agent_code').text = ''
    etree.SubElement(shipping_agent, 'Shipping_Agent_name').text = ''
    
    etree.SubElement(transport_info, 'Mode_of_transport_code').text = '1'
    etree.SubElement(transport_info, 'Identity_of_transporter').text = ''
    etree.SubElement(transport_info, 'Nationality_of_transporter_code').text = safe_str(header.get('nationality_of_transporter_code', ''))
    
    # Load_unload_place
    load_unload = etree.SubElement(general_segment, 'Load_unload_place')
    etree.SubElement(load_unload, 'Place_of_departure_code').text = safe_str(header.get('place_of_departure_code', ''))
    etree.SubElement(load_unload, 'Place_of_destination_code').text = safe_str(header.get('place_of_destination_code', ''))
    
    # Tonnage
    tonnage = etree.SubElement(general_segment, 'Tonnage')
    etree.SubElement(tonnage, 'Tonnage_net_weight').text = '0'
    etree.SubElement(tonnage, 'Tonnage_gross_weight').text = '0'
    
    # Build Bol_segment for each BOL
    for idx, bol in bols_df.iterrows():
        bol_segment = etree.SubElement(root, 'Bol_segment')
        
        # Bol_id
        bol_id = etree.SubElement(bol_segment, 'Bol_id')
        etree.SubElement(bol_id, 'Bol_reference').text = safe_str(bol.get('bol_no', ''))
        etree.SubElement(bol_id, 'Line_number').text = str(idx + 1)
        
        # Use regime from header if available, otherwise cargo_type
        regime = safe_str(header.get('regime', '')) or safe_str(bol.get('cargo_type', ''))
        etree.SubElement(bol_id, 'Bol_nature').text = regime
        etree.SubElement(bol_id, 'Bol_type_code').text = safe_str(bol.get('cargo_type', ''))
        etree.SubElement(bol_id, 'Master_bol_ref_number').text = safe_str(bol.get('master_bol_ref_number', ''))
        etree.SubElement(bol_id, 'Unique_carrier_reference').text = ''
        
        # Load_unload_place
        bol_load_unload = etree.SubElement(bol_segment, 'Load_unload_place')
        etree.SubElement(bol_load_unload, 'Port_of_origin_code').text = safe_str(bol.get('country_of_origin', ''))
        
        original_port = safe_str(bol.get('original_port_of_loading', '')) or safe_str(bol.get('port_of_loading', '')) or safe_str(header.get('place_of_departure_code', ''))
        etree.SubElement(bol_load_unload, 'Original_port_of_loading_code').text = original_port
        
        place_delivery = safe_str(bol.get('place_of_delivery', '')) or safe_str(header.get('place_of_destination_code', ''))
        etree.SubElement(bol_load_unload, 'Place_of_delivery_code').text = place_delivery
        etree.SubElement(bol_load_unload, 'Place_of_ultimate_destination_code').text = place_delivery
        
        place_loading = safe_str(bol.get('port_of_loading', '')) or safe_str(header.get('place_of_departure_code', ''))
        etree.SubElement(bol_load_unload, 'Place_of_loading_code').text = place_loading
        
        place_unloading = safe_str(bol.get('place_of_discharge', '')) or safe_str(header.get('place_of_destination_code', ''))
        etree.SubElement(bol_load_unload, 'Place_of_unloading_code').text = place_unloading
        
        # Traders_segment
        traders = etree.SubElement(bol_segment, 'Traders_segment')
        
        exporter = etree.SubElement(traders, 'Exporter')
        etree.SubElement(exporter, 'Exporter_code').text = ''
        etree.SubElement(exporter, 'Exporter_name').text = safe_str(bol.get('shipper_name', ''))
        etree.SubElement(exporter, 'Exporter_address').text = safe_str(bol.get('shipper_address', ''))
        
        freight_forwarder = etree.SubElement(traders, 'FreightForwarder')
        etree.SubElement(freight_forwarder, 'FFName').text = safe_str(bol.get('freight_forwarder', ''))
        etree.SubElement(freight_forwarder, 'FFId').text = ''
        
        notify = etree.SubElement(traders, 'Notify')
        etree.SubElement(notify, 'Notify_code').text = ''
        etree.SubElement(notify, 'Notify_name').text = safe_str(bol.get('notify_name', ''))
        etree.SubElement(notify, 'Notify_address').text = safe_str(bol.get('notify_address', ''))
        
        consignee = etree.SubElement(traders, 'Consignee')
        etree.SubElement(consignee, 'Consignee_name').text = safe_str(bol.get('consignee_name', ''))
        etree.SubElement(consignee, 'Consignee_address').text = safe_str(bol.get('consignee_address', ''))
        
        # Goods_segment
        goods = etree.SubElement(bol_segment, 'Goods_segment')
        etree.SubElement(goods, 'Quantity').text = safe_str(bol.get('quantity', ''))
        etree.SubElement(goods, 'Quantity_type_code').text = safe_str(bol.get('quantity_type', ''))
        etree.SubElement(goods, 'Number_of_packages').text = str(int(safe_number(bol.get('no_of_packages', 0))))
        etree.SubElement(goods, 'Package_type_code').text = safe_str(bol.get('package_type_code', ''))
        etree.SubElement(goods, 'Gross_mass').text = str(safe_number(bol.get('goods_gross_weight', 0)))
        etree.SubElement(goods, 'Shipping_marks').text = safe_str(bol.get('shipping_marks', ''))
        etree.SubElement(goods, 'Goods_description').text = safe_str(bol.get('goods_description', ''))
        
        if 'volume_in_cubic_meters' in bol.index and not pd.isna(bol['volume_in_cubic_meters']):
            etree.SubElement(goods, 'Volume_in_cubic_meters').text = str(safe_number(bol['volume_in_cubic_meters']))
        
        # Count containers for this BOL
        num_containers = 0
        if 'container_no' in bol.index and not pd.isna(bol['container_no']) and safe_str(bol['container_no']):
            num_containers = 1
        
        etree.SubElement(goods, 'Num_of_ctn_for_this_bol').text = str(num_containers)
        
        # Value_segment (empty but required)
        etree.SubElement(bol_segment, 'Value_segment')
    
    # Convert to string with pretty print
    xml_string = etree.tostring(
        root,
        pretty_print=True,
        xml_declaration=True,
        encoding='UTF-8'
    ).decode('utf-8')
    
    return xml_string
