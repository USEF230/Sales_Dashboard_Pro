from pathlib import Path
import sys
import zipfile
import xml.etree.ElementTree as ET


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": MAIN_NS, "r": REL_NS}

REQUIRED_SHEETS = {
    "Dashboard",
    "Analysis_Pivots",
    "Dashboard_Engine",
    "Clean_Data",
    "Raw_Data",
    "Cleaning_Summary",
}


def read_workbook(path):
    with zipfile.ZipFile(path) as archive:
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        relationship_map = {
            item.attrib["Id"]: item.attrib["Target"] for item in relationships
        }

        shared_strings = []
        if "xl/sharedStrings.xml" in archive.namelist():
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            shared_strings = [
                "".join(node.text or "" for node in item.findall(".//m:t", NS))
                for item in root.findall("m:si", NS)
            ]

        sheet_map = {}
        for sheet in workbook.findall("m:sheets/m:sheet", NS):
            name = sheet.attrib["name"]
            relationship_id = sheet.attrib[f"{{{REL_NS}}}id"]
            target = relationship_map[relationship_id].lstrip("/")
            worksheet_path = target if target.startswith("xl/") else f"xl/{target}"
            sheet_map[name] = read_worksheet(
                archive.read(worksheet_path), shared_strings
            )
    return sheet_map


def read_worksheet(xml_bytes, shared_strings):
    worksheet = ET.fromstring(xml_bytes)
    rows = {}
    for row in worksheet.findall(".//m:sheetData/m:row", NS):
        values = {}
        for cell in row.findall("m:c", NS):
            reference = cell.attrib["r"]
            column = "".join(char for char in reference if char.isalpha())
            value_node = cell.find("m:v", NS)
            inline_node = cell.find("m:is", NS)

            if value_node is not None:
                value = value_node.text or ""
            elif inline_node is not None:
                value = "".join(
                    node.text or "" for node in inline_node.findall(".//m:t", NS)
                )
            else:
                value = ""

            if cell.attrib.get("t") == "s" and value:
                value = shared_strings[int(value)]
            values[column] = value
        if values:
            rows[int(row.attrib["r"])] = values
    return rows


def fail(errors, message):
    errors.append(message)


def main():
    if len(sys.argv) > 2:
        print("Usage: python scripts/validate_workbook.py [workbook.xlsx]")
        return 2

    workbook_path = Path(sys.argv[1] if len(sys.argv) > 1 else "Task20_Sales_Dashboard_Pro.xlsx")
    if not workbook_path.exists():
        print(f"ERROR: workbook not found: {workbook_path}")
        return 2

    sheet_map = read_workbook(workbook_path)
    errors = []

    missing_sheets = REQUIRED_SHEETS - sheet_map.keys()
    if missing_sheets:
        fail(errors, f"Missing required sheets: {', '.join(sorted(missing_sheets))}")

    clean = sheet_map.get("Clean_Data")
    if clean:
        headers = clean[1]
        column_count = len(headers)
        if column_count != 33:
            fail(errors, f"Clean_Data has {column_count} columns; expected 33")

        header_names = {value.strip(): column for column, value in headers.items()}
        data_rows = [row_number for row_number in clean if row_number >= 2]
        if len(data_rows) != 2050:
            fail(errors, f"Clean_Data has {len(data_rows)} data rows; expected 2050")

        required_columns = [
            "SalesOrderID",
            "Age",
            "Quantity",
            "Discount",
            "CustomerRating",
            "ShippingDays",
            "OrderYear",
        ]
        missing_columns = [name for name in required_columns if name not in header_names]
        if missing_columns:
            fail(errors, f"Missing cleaned columns: {', '.join(missing_columns)}")

        if "SalesOrderID" in header_names:
            order_column = header_names["SalesOrderID"]
            order_ids = [
                row.get(order_column, "")
                for row_number, row in clean.items()
                if row_number >= 2
            ]
            order_ids = [order_id for order_id in order_ids if order_id]
            if len(order_ids) != len(set(order_ids)):
                fail(errors, "Clean_Data contains duplicate SalesOrderID values")

        ranges = {
            "Age": (18, 70),
            "Quantity": (1, 8),
            "Discount": (0, 25),
            "CustomerRating": (1, 5),
            "ShippingDays": (0, 5),
        }
        for name, (minimum, maximum) in ranges.items():
            column = header_names.get(name)
            if not column:
                continue
            for row_number in data_rows:
                raw_value = clean[row_number].get(column)
                if raw_value in (None, ""):
                    continue
                try:
                    value = float(str(raw_value).replace(",", "").replace("%", ""))
                except ValueError:
                    fail(errors, f"{name} at row {row_number} is not numeric")
                    continue
                if name == "Discount":
                    value = value if value <= 1 else value / 100
                    if not 0 <= value <= 0.25:
                        fail(errors, f"{name} at row {row_number} is outside 0%-25%")
                elif not minimum <= value <= maximum:
                    fail(errors, f"{name} at row {row_number} is outside {minimum}-{maximum}")

    if errors:
        print("VALIDATION FAILED")
        for error in errors:
            print(f"- {error}")
        return 1

    print("VALIDATION PASSED")
    print("- Required sheets found")
    print("- Clean_Data contains 33 columns and 2050 records")
    print("- SalesOrderID values are unique")
    print("- Key numeric ranges are valid")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
