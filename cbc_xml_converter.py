#!/usr/bin/env python3
"""
CbC (Country-by-Country) Reporting Excel to XML Converter
Converts client-friendly Excel template to IRAS-compliant OECD CbC XML v2.0

Author: Claude
Date: 2026-01-29
"""

import openpyxl
from lxml import etree
from datetime import datetime
from typing import Dict, List, Optional, Any
import re
import sys


# XML Namespaces
CBC_NS = "urn:oecd:ties:cbc:v2"
STF_NS = "urn:oecd:ties:cbcstf:v5"
ISO_NS = "urn:oecd:ties:isocbctypes:v1"

# Namespace-qualified element helpers
def cbc_tag(name):
    """Return fully-qualified tag name for CBC namespace."""
    return f"{{{CBC_NS}}}{name}"

def stf_tag(name):
    """Return fully-qualified tag name for STF namespace."""
    return f"{{{STF_NS}}}{name}"

NSMAP = {
    None: CBC_NS,  # Default namespace
    "stf": STF_NS,
    "iso": ISO_NS
}

# Activity code mapping: Excel code -> XML code
ACTIVITY_CODE_MAP = {
    "R&D": "CBC501",
    "IP": "CBC502",
    "PURCH": "CBC503",
    "MFG": "CBC504",
    "SALES": "CBC505",
    "ADMIN": "CBC506",
    "SERVICES": "CBC507",
    "FINANCE": "CBC508",
    "REG_FIN": "CBC509",
    "INSURANCE": "CBC510",
    "HOLDING": "CBC511",
    "DORMANT": "CBC512",
    "OTHER": "CBC513"
}

# Role code mapping
ROLE_CODE_MAP = {
    "UPE": "CBC801",
    "RE": "CBC802",
    "BOTH": "CBC803"
}

# Reporting role mapping
REPORTING_ROLE_MAP = {
    "ULTIMATE PARENT ENTITY": "CBC701",
    "ULTIMATE PARENT": "CBC701",
    "UPE": "CBC701",
    "SURROGATE PARENT ENTITY": "CBC702",
    "SURROGATE PARENT": "CBC702",
    "SPE": "CBC702"
}

# Summary reference code mapping
SUMMARY_REF_MAP = {
    "REVENUES-UNRELATED": "CBC601",
    "REVENUES-RELATED": "CBC602",
    "REVENUES-TOTAL": "CBC603",
    "PROFITLOSS": "CBC604",
    "TAXPAID": "CBC605",
    "TAXACCRUED": "CBC606",
    "CAPITAL": "CBC607",
    "EARNINGS": "CBC608",
    "EMPLOYEES": "CBC609",
    "ASSETS": "CBC610",
    "MNEGROUP": "CBC611"
}


def escape_xml_text(text: str) -> str:
    """Escape special XML characters in text content."""
    if text is None:
        return ""
    text = str(text)
    # Basic XML escaping
    text = text.replace("&", "&amp;")
    text = text.replace("<", "&lt;")
    text = text.replace(">", "&gt;")
    text = text.replace("'", "&apos;")
    text = text.replace('"', "&quot;")
    return text


def clean_text(value: Any) -> str:
    """Clean and convert value to string."""
    if value is None:
        return ""
    return str(value).strip()


def parse_date(date_value: Any, input_format: str = "DD/MM/YYYY") -> Optional[str]:
    """Parse date and return in YYYY-MM-DD format."""
    if date_value is None:
        return None
    
    if isinstance(date_value, datetime):
        return date_value.strftime("%Y-%m-%d")
    
    date_str = str(date_value).strip()
    if not date_str:
        return None
    
    # Try common formats
    formats = [
        "%d/%m/%Y",  # DD/MM/YYYY
        "%Y-%m-%d",  # YYYY-MM-DD
        "%d-%m-%Y",  # DD-MM-YYYY
        "%m/%d/%Y",  # MM/DD/YYYY
    ]
    
    for fmt in formats:
        try:
            parsed = datetime.strptime(date_str, fmt)
            return parsed.strftime("%Y-%m-%d")
        except ValueError:
            continue
    
    return None


def to_integer(value: Any) -> int:
    """Convert value to integer (whole number, no decimals)."""
    if value is None:
        return 0
    try:
        return int(round(float(value)))
    except (ValueError, TypeError):
        return 0


class CbCExcelReader:
    """Reads and parses the CbC Excel data collection template."""
    
    def __init__(self, filepath: str):
        self.filepath = filepath
        self.workbook = openpyxl.load_workbook(filepath, data_only=True)
        self.data = {}
        
    def read_all(self) -> Dict:
        """Read all data from the Excel template."""
        self.data = {
            "company_info": self._read_company_info(),
            "table1_summary": self._read_table1(),
            "table2_entities": self._read_table2(),
            "table3_additional": self._read_table3()
        }
        return self.data
    
    def _get_cell_value(self, sheet, row: int, col: int) -> Any:
        """Get cell value by row and column (1-indexed)."""
        return sheet.cell(row=row, column=col).value
    
    def _read_company_info(self) -> Dict:
        """Read Company Info sheet."""
        sheet = self.workbook["Company Info"]
        
        # Based on actual Excel structure:
        # Row 4: Legal Name (col B)
        # Row 5: TIN (col B)
        # Row 6: Country of Tax Residence (col B)
        # Row 9: Street Address (col B)
        # Row 10: City (col B)
        # Row 11: State/Province (col B)
        # Row 12: Postal Code (col B)
        # Row 13: Country (col B)
        # Row 16: Name of MNE Group (col B)
        # Row 17: Reporting Role (col B)
        # Row 20: Fiscal Year Start Date (col B)
        # Row 21: Fiscal Year End Date (col B)
        # Row 24: Currency Code (col B)
        # Row 27: Contact Name (col B)
        # Row 28: Contact Email (col B)
        # Row 29: Contact Phone (col B)
        
        info = {
            "legal_name": clean_text(self._get_cell_value(sheet, 4, 2)),
            "tin": clean_text(self._get_cell_value(sheet, 5, 2)),
            "country_residence": clean_text(self._get_cell_value(sheet, 6, 2)).upper(),
            "address": {
                "street": clean_text(self._get_cell_value(sheet, 9, 2)),
                "city": clean_text(self._get_cell_value(sheet, 10, 2)),
                "state_province": clean_text(self._get_cell_value(sheet, 11, 2)),
                "postal_code": clean_text(self._get_cell_value(sheet, 12, 2)),
                "country": clean_text(self._get_cell_value(sheet, 13, 2)).upper()
            },
            "mne_group_name": clean_text(self._get_cell_value(sheet, 16, 2)),
            "reporting_role": clean_text(self._get_cell_value(sheet, 17, 2)).upper(),
            "fiscal_year_start": parse_date(self._get_cell_value(sheet, 20, 2)),
            "fiscal_year_end": parse_date(self._get_cell_value(sheet, 21, 2)),
            "currency_code": clean_text(self._get_cell_value(sheet, 24, 2)).upper(),
            "contact": {
                "name": clean_text(self._get_cell_value(sheet, 27, 2)),
                "email": clean_text(self._get_cell_value(sheet, 28, 2)),
                "phone": clean_text(self._get_cell_value(sheet, 29, 2))
            }
        }
        
        # Use country residence for address country if not specified
        if not info["address"]["country"]:
            info["address"]["country"] = info["country_residence"]
            
        return info
    
    def _read_table1(self) -> List[Dict]:
        """Read Table 1 - Country Summary data."""
        sheet = self.workbook["Table 1 - Country Summary"]
        summaries = []
        
        # Headers are in row 4, data starts at row 5
        row = 5
        while True:
            country_code = clean_text(self._get_cell_value(sheet, row, 1))
            if not country_code:
                break
            
            # Skip if it looks like a header row (contains text like "Tax Jurisdiction")
            if "jurisdiction" in country_code.lower() or "country code" in country_code.lower():
                row += 1
                continue
            
            summary = {
                "country_code": country_code.upper(),
                "revenues_unrelated": to_integer(self._get_cell_value(sheet, row, 2)),
                "revenues_related": to_integer(self._get_cell_value(sheet, row, 3)),
                "revenues_total": to_integer(self._get_cell_value(sheet, row, 4)),
                "profit_loss": to_integer(self._get_cell_value(sheet, row, 5)),
                "tax_paid": to_integer(self._get_cell_value(sheet, row, 6)),
                "tax_accrued": to_integer(self._get_cell_value(sheet, row, 7)),
                "capital": to_integer(self._get_cell_value(sheet, row, 8)),
                "earnings": to_integer(self._get_cell_value(sheet, row, 9)),
                "employees": to_integer(self._get_cell_value(sheet, row, 10)),
                "assets": to_integer(self._get_cell_value(sheet, row, 11))
            }
            summaries.append(summary)
            row += 1
        
        return summaries
    
    def _read_table2(self) -> List[Dict]:
        """Read Table 2 - Entity List data."""
        sheet = self.workbook["Table 2 - Entity List"]
        entities = []
        
        # Headers are in row 4, data starts at row 5
        row = 5
        while True:
            country_code = clean_text(self._get_cell_value(sheet, row, 1))
            entity_name = clean_text(self._get_cell_value(sheet, row, 2))
            
            if not country_code and not entity_name:
                break
            
            # Skip if it looks like a header row
            if "jurisdiction" in country_code.lower() or "country code" in country_code.lower():
                row += 1
                continue
            if "entity name" in entity_name.lower() or "legal name" in entity_name.lower():
                row += 1
                continue
            
            # Parse activity codes (comma-separated)
            activities_raw = clean_text(self._get_cell_value(sheet, row, 5))
            activities = []
            if activities_raw:
                for act in activities_raw.split(","):
                    act_clean = act.strip().upper()
                    if act_clean in ACTIVITY_CODE_MAP:
                        activities.append(ACTIVITY_CODE_MAP[act_clean])
            
            # Parse role
            role_raw = clean_text(self._get_cell_value(sheet, row, 6)).upper()
            role = ROLE_CODE_MAP.get(role_raw, None)
            
            entity = {
                "country_code": country_code.upper(),
                "name": entity_name,
                "tin": clean_text(self._get_cell_value(sheet, row, 3)),
                "incorp_country": clean_text(self._get_cell_value(sheet, row, 4)).upper(),
                "activities": activities if activities else ["CBC513"],  # Default to OTHER
                "role": role,
                "other_info": clean_text(self._get_cell_value(sheet, row, 7))
            }
            entities.append(entity)
            row += 1
        
        return entities
    
    def _read_table3(self) -> List[Dict]:
        """Read Table 3 - Additional Info data."""
        sheet = self.workbook["Table 3 - Additional Info"]
        additional_info = []
        
        # Headers are in row 4, data starts at row 5
        row = 5
        while True:
            description = clean_text(self._get_cell_value(sheet, row, 1))
            if not description:
                break
            
            # Skip if it looks like a header row
            if "description" in description.lower() or "explanation" in description.lower():
                row += 1
                continue
            
            # Parse summary refs (comma-separated)
            refs_raw = clean_text(self._get_cell_value(sheet, row, 3)).upper()
            summary_refs = []
            if refs_raw:
                for ref in refs_raw.split(","):
                    ref_clean = ref.strip().replace(" ", "").replace("-", "")
                    # Try direct match first
                    for key, code in SUMMARY_REF_MAP.items():
                        if ref_clean == key.replace("-", ""):
                            summary_refs.append(code)
                            break
            
            info = {
                "description": description,
                "country_code": clean_text(self._get_cell_value(sheet, row, 2)).upper(),
                "summary_refs": summary_refs
            }
            additional_info.append(info)
            row += 1
        
        return additional_info


class CbCXMLGenerator:
    """Generates IRAS-compliant CbC XML from parsed Excel data."""
    
    def __init__(self, data: Dict):
        self.data = data
        self.company = data["company_info"]
        self.summaries = data["table1_summary"]
        self.entities = data["table2_entities"]
        self.additional = data["table3_additional"]
        
        # Generate message reference ID
        self.timestamp = datetime.now()
        self.message_ref_id = self._generate_message_ref_id()
        
        # Counters for DocRefId generation
        self.doc_counter = {"R": 0, "C": 0, "A": 0}
    
    def _generate_message_ref_id(self) -> str:
        """Generate unique MessageRefId."""
        entity_id = self.company["tin"] or "UNKNOWN"
        ts = self.timestamp.strftime("%Y%m%d%H%M%S")
        return f"{entity_id}.{ts}01"
    
    def _generate_doc_ref_id(self, section: str) -> str:
        """Generate unique DocRefId for a section (R, C, or A)."""
        self.doc_counter[section] += 1
        counter = str(self.doc_counter[section]).zfill(5)
        return f"{self.message_ref_id}.{section}{counter}"
    
    def generate(self) -> etree._Element:
        """Generate the complete CbC XML document."""
        # Create root element with namespaces
        root = etree.Element(
            "CBC_OECD",
            nsmap=NSMAP,
            version="2.0"
        )
        
        # Add MessageSpec
        root.append(self._create_message_spec())
        
        # Add CbcBody
        root.append(self._create_cbc_body())
        
        return root
    
    def _create_message_spec(self) -> etree._Element:
        """Create MessageSpec element."""
        msg_spec = etree.Element("MessageSpec")
        
        # SendingEntityIN
        sending_in = etree.SubElement(msg_spec, "SendingEntityIN")
        sending_in.text = self.company["tin"]
        
        # TransmittingCountry
        trans_country = etree.SubElement(msg_spec, "TransmittingCountry")
        trans_country.text = self.company["country_residence"]
        
        # ReceivingCountry - list all jurisdictions
        recv_country = etree.SubElement(msg_spec, "ReceivingCountry")
        recv_country.text = self.company["country_residence"]
        
        # MessageType
        msg_type = etree.SubElement(msg_spec, "MessageType")
        msg_type.text = "CBC"
        
        # Language
        language = etree.SubElement(msg_spec, "Language")
        language.text = "EN"
        
        # Contact
        if self.company["contact"]["name"]:
            contact = etree.SubElement(msg_spec, "Contact")
            contact_parts = []
            if self.company["contact"]["name"]:
                contact_parts.append(f"Name: {self.company['contact']['name']}")
            if self.company["contact"]["email"]:
                contact_parts.append(f"Email: {self.company['contact']['email']}")
            if self.company["contact"]["phone"]:
                contact_parts.append(f"Phone: {self.company['contact']['phone']}")
            contact.text = "; ".join(contact_parts)
        
        # MessageRefId
        msg_ref_id = etree.SubElement(msg_spec, "MessageRefId")
        msg_ref_id.text = self.message_ref_id
        
        # MessageTypeIndic
        msg_type_indic = etree.SubElement(msg_spec, "MessageTypeIndic")
        msg_type_indic.text = "CBC401"  # New information
        
        # ReportingPeriod
        reporting_period = etree.SubElement(msg_spec, "ReportingPeriod")
        reporting_period.text = self.company["fiscal_year_end"]
        
        # Timestamp
        timestamp = etree.SubElement(msg_spec, "Timestamp")
        timestamp.text = self.timestamp.strftime("%Y-%m-%dT%H:%M:%S")
        
        return msg_spec
    
    def _create_cbc_body(self) -> etree._Element:
        """Create CbcBody element."""
        cbc_body = etree.Element("CbcBody")
        
        # ReportingEntity
        cbc_body.append(self._create_reporting_entity())
        
        # CbcReports - one per jurisdiction
        for summary in self.summaries:
            cbc_body.append(self._create_cbc_report(summary))
        
        # AdditionalInfo
        for info in self.additional:
            cbc_body.append(self._create_additional_info(info))
        
        return cbc_body
    
    def _create_reporting_entity(self) -> etree._Element:
        """Create ReportingEntity element."""
        rep_entity = etree.Element("ReportingEntity")
        
        # Entity (OrganisationParty_Type)
        entity = etree.SubElement(rep_entity, "Entity")
        
        # ResCountryCode
        res_country = etree.SubElement(entity, "ResCountryCode")
        res_country.text = self.company["country_residence"]
        
        # TIN
        tin = etree.SubElement(entity, "TIN")
        tin.text = self.company["tin"] if self.company["tin"] else "NOTIN"
        tin.set("issuedBy", self.company["country_residence"])
        
        # Name
        name = etree.SubElement(entity, "Name")
        name.text = self.company["legal_name"]
        
        # Address
        entity.append(self._create_address(self.company["address"]))
        
        # NameMNEGroup (if different from legal name)
        if self.company["mne_group_name"] and \
           self.company["mne_group_name"] != self.company["legal_name"]:
            mne_name = etree.SubElement(rep_entity, "NameMNEGroup")
            mne_name.text = self.company["mne_group_name"]
        
        # ReportingRole
        reporting_role = etree.SubElement(rep_entity, "ReportingRole")
        role_code = REPORTING_ROLE_MAP.get(
            self.company["reporting_role"], 
            "CBC701"  # Default to Ultimate Parent
        )
        reporting_role.text = role_code
        
        # ReportingPeriod
        rep_period = etree.SubElement(rep_entity, "ReportingPeriod")
        start_date = etree.SubElement(rep_period, "StartDate")
        start_date.text = self.company["fiscal_year_start"]
        end_date = etree.SubElement(rep_period, "EndDate")
        end_date.text = self.company["fiscal_year_end"]
        
        # DocSpec
        rep_entity.append(self._create_doc_spec("R", "OECD1"))
        
        return rep_entity
    
    def _create_address(self, addr: Dict) -> etree._Element:
        """Create Address element."""
        address = etree.Element("Address")
        
        # CountryCode
        country_code = etree.SubElement(address, "CountryCode")
        country_code.text = addr.get("country", "")
        
        # AddressFix
        addr_fix = etree.SubElement(address, "AddressFix")
        
        if addr.get("street"):
            street = etree.SubElement(addr_fix, "Street")
            street.text = addr["street"]
        
        if addr.get("postal_code"):
            post_code = etree.SubElement(addr_fix, "PostCode")
            post_code.text = addr["postal_code"]
        
        # City is required
        city = etree.SubElement(addr_fix, "City")
        city.text = addr.get("city", "Unknown")
        
        if addr.get("state_province"):
            subentity = etree.SubElement(addr_fix, "CountrySubentity")
            subentity.text = addr["state_province"]
        
        return address
    
    def _create_cbc_report(self, summary: Dict) -> etree._Element:
        """Create CbcReports element for a jurisdiction."""
        cbc_report = etree.Element("CbcReports")
        
        # DocSpec
        cbc_report.append(self._create_doc_spec("C", "OECD1"))
        
        # ResCountryCode
        res_country = etree.SubElement(cbc_report, "ResCountryCode")
        res_country.text = summary["country_code"]
        
        # Summary
        cbc_report.append(self._create_summary(summary))
        
        # ConstEntities for this jurisdiction
        jurisdiction_entities = [
            e for e in self.entities 
            if e["country_code"] == summary["country_code"]
        ]
        
        for entity in jurisdiction_entities:
            cbc_report.append(self._create_const_entity(entity))
        
        return cbc_report
    
    def _create_summary(self, summary: Dict) -> etree._Element:
        """Create Summary element."""
        summ = etree.Element("Summary")
        currency = self.company["currency_code"]
        
        # Revenues
        revenues = etree.SubElement(summ, "Revenues")
        
        unrelated = etree.SubElement(revenues, "Unrelated")
        unrelated.text = str(summary["revenues_unrelated"])
        unrelated.set("currCode", currency)
        
        related = etree.SubElement(revenues, "Related")
        related.text = str(summary["revenues_related"])
        related.set("currCode", currency)
        
        total = etree.SubElement(revenues, "Total")
        total.text = str(summary["revenues_total"])
        total.set("currCode", currency)
        
        # ProfitOrLoss
        profit_loss = etree.SubElement(summ, "ProfitOrLoss")
        profit_loss.text = str(summary["profit_loss"])
        profit_loss.set("currCode", currency)
        
        # TaxPaid
        tax_paid = etree.SubElement(summ, "TaxPaid")
        tax_paid.text = str(summary["tax_paid"])
        tax_paid.set("currCode", currency)
        
        # TaxAccrued
        tax_accrued = etree.SubElement(summ, "TaxAccrued")
        tax_accrued.text = str(summary["tax_accrued"])
        tax_accrued.set("currCode", currency)
        
        # Capital
        capital = etree.SubElement(summ, "Capital")
        capital.text = str(summary["capital"])
        capital.set("currCode", currency)
        
        # Earnings
        earnings = etree.SubElement(summ, "Earnings")
        earnings.text = str(summary["earnings"])
        earnings.set("currCode", currency)
        
        # NbEmployees
        nb_employees = etree.SubElement(summ, "NbEmployees")
        nb_employees.text = str(summary["employees"])
        
        # Assets
        assets = etree.SubElement(summ, "Assets")
        assets.text = str(summary["assets"])
        assets.set("currCode", currency)
        
        return summ
    
    def _create_const_entity(self, entity: Dict) -> etree._Element:
        """Create ConstEntities element."""
        const_entities = etree.Element("ConstEntities")
        
        # ConstEntity (OrganisationParty_Type)
        const_entity = etree.SubElement(const_entities, "ConstEntity")
        
        # ResCountryCode
        res_country = etree.SubElement(const_entity, "ResCountryCode")
        res_country.text = entity["country_code"]
        
        # TIN
        tin = etree.SubElement(const_entity, "TIN")
        tin.text = entity["tin"] if entity["tin"] else "NOTIN"
        if entity["country_code"]:
            tin.set("issuedBy", entity["country_code"])
        
        # Name
        name = etree.SubElement(const_entity, "Name")
        name.text = entity["name"]
        
        # Role (if specified)
        if entity.get("role"):
            role = etree.SubElement(const_entities, "Role")
            role.text = entity["role"]
        
        # IncorpCountryCode (if different from residence)
        if entity.get("incorp_country") and \
           entity["incorp_country"] != entity["country_code"]:
            incorp = etree.SubElement(const_entities, "IncorpCountryCode")
            incorp.text = entity["incorp_country"]
        
        # BizActivities
        for activity in entity["activities"]:
            biz_activity = etree.SubElement(const_entities, "BizActivities")
            biz_activity.text = activity
        
        # OtherEntityInfo
        if entity.get("other_info"):
            other_info = etree.SubElement(const_entities, "OtherEntityInfo")
            other_info.text = entity["other_info"]
        
        return const_entities
    
    def _create_additional_info(self, info: Dict) -> etree._Element:
        """Create AdditionalInfo element."""
        add_info = etree.Element("AdditionalInfo")
        
        # DocSpec
        add_info.append(self._create_doc_spec("A", "OECD1"))
        
        # OtherInfo
        other_info = etree.SubElement(add_info, "OtherInfo")
        other_info.text = info["description"]
        other_info.set("language", "EN")
        
        # ResCountryCode (if specified)
        if info.get("country_code"):
            res_country = etree.SubElement(add_info, "ResCountryCode")
            res_country.text = info["country_code"]
        
        # SummaryRef (if specified)
        for ref in info.get("summary_refs", []):
            summary_ref = etree.SubElement(add_info, "SummaryRef")
            summary_ref.text = ref
        
        return add_info
    
    def _create_doc_spec(self, section: str, doc_type: str) -> etree._Element:
        """Create DocSpec element (cbc ns) with stf namespace children."""
        # DocSpec element is in cbc namespace, but children are in stf namespace
        doc_spec = etree.Element("DocSpec")
        
        # DocTypeIndic (stf namespace)
        doc_type_indic = etree.SubElement(doc_spec, stf_tag("DocTypeIndic"))
        doc_type_indic.text = doc_type
        
        # DocRefId (stf namespace)
        doc_ref_id = etree.SubElement(doc_spec, stf_tag("DocRefId"))
        doc_ref_id.text = self._generate_doc_ref_id(section)
        
        return doc_spec
    
    def to_string(self, root: etree._Element) -> str:
        """Convert XML element to string with declaration."""
        return etree.tostring(
            root,
            xml_declaration=True,
            encoding="UTF-8",
            pretty_print=True
        ).decode("UTF-8")


def convert_excel_to_xml(excel_path: str, output_path: str = None) -> str:
    """
    Convert CbC Excel template to XML.
    
    Args:
        excel_path: Path to the Excel template file
        output_path: Optional path for XML output file
        
    Returns:
        XML string
    """
    # Read Excel
    reader = CbCExcelReader(excel_path)
    data = reader.read_all()
    
    # Generate XML
    generator = CbCXMLGenerator(data)
    root = generator.generate()
    xml_string = generator.to_string(root)
    
    # Save to file if output path specified
    if output_path:
        with open(output_path, "w", encoding="UTF-8") as f:
            f.write(xml_string)
        print(f"XML saved to: {output_path}")
    
    return xml_string


def validate_xml_against_schema(xml_path: str, xsd_path: str) -> bool:
    """
    Validate XML file against XSD schema.
    
    Args:
        xml_path: Path to XML file
        xsd_path: Path to XSD schema file
        
    Returns:
        True if valid, raises exception otherwise
    """
    # Parse schema
    with open(xsd_path, "rb") as f:
        schema_doc = etree.parse(f)
    schema = etree.XMLSchema(schema_doc)
    
    # Parse XML
    with open(xml_path, "rb") as f:
        xml_doc = etree.parse(f)
    
    # Validate
    schema.assertValid(xml_doc)
    return True


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python cbc_xml_converter.py <excel_file> [output_xml_file]")
        print("\nExample:")
        print("  python cbc_xml_converter.py CbC_Template.xlsx output.xml")
        sys.exit(1)
    
    excel_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    try:
        xml_output = convert_excel_to_xml(excel_file, output_file)
        if not output_file:
            print(xml_output)
    except Exception as e:
        print(f"Error: {e}")
        sys.exit(1)
