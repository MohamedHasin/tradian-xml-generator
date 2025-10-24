"""
XSD Schema Validator
Validates XML against XSD schema using lxml
"""

from lxml import etree
from excel_parser import ValidationError
from typing import List


def validate_xml_against_xsd(xml_string: str, xsd_path: str) -> List[ValidationError]:
    """
    Validate XML string against XSD schema
    
    Args:
        xml_string: XML content as string
        xsd_path: Path to XSD schema file
        
    Returns:
        List of validation errors (empty if valid)
    """
    errors = []
    
    try:
        # Parse XSD schema
        with open(xsd_path, 'rb') as xsd_file:
            schema_root = etree.XML(xsd_file.read())
            schema = etree.XMLSchema(schema_root)
        
        # Parse XML
        xml_doc = etree.fromstring(xml_string.encode('utf-8'))
        
        # Validate
        is_valid = schema.validate(xml_doc)
        
        if not is_valid:
            # Get validation errors
            for error in schema.error_log:
                errors.append(ValidationError(
                    scope='schema',
                    message=f"Line {error.line}: {error.message}",
                ))
        else:
            print("✓ XML validation successful!")
        
        return errors
        
    except etree.XMLSyntaxError as e:
        errors.append(ValidationError(
            scope='schema',
            message=f"XML syntax error: {str(e)}"
        ))
        return errors
    except Exception as e:
        errors.append(ValidationError(
            scope='system',
            message=f"Validation error: {str(e)}"
        ))
        return errors


def validate_basic_structure(xml_string: str) -> List[ValidationError]:
    """
    Perform basic XML structure validation without XSD
    
    Args:
        xml_string: XML content as string
        
    Returns:
        List of validation errors (empty if valid)
    """
    errors = []
    
    try:
        # Try to parse XML
        etree.fromstring(xml_string.encode('utf-8'))
        
        # Check for required elements
        required_elements = [
            '<Awmds>',
            '<General_segment>',
            '<General_segment_id>',
            '<Totals_segment>',
            '<Transport_information>',
            '<Load_unload_place>',
            '<Bol_segment>',
        ]
        
        for element in required_elements:
            if element not in xml_string:
                errors.append(ValidationError(
                    scope='schema',
                    message=f"Missing required element: {element.strip('<>')}"
                ))
        
        if not errors:
            print("✓ Basic XML structure validation passed")
        
        return errors
        
    except etree.XMLSyntaxError as e:
        errors.append(ValidationError(
            scope='schema',
            message=f"XML is not well-formed: {str(e)}"
        ))
        return errors
