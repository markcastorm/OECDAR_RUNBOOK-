# parser.py
# Parses the downloaded OECD Excel file and extracts the Table tab data
#
# Uses raw XML parsing to bypass openpyxl stylesheet compatibility issues
# with OECD-generated Excel files.

import os
import re
import logging
import zipfile
import xml.etree.ElementTree as ET

import config

logger = logging.getLogger(__name__)

# Spreadsheet ML namespace
_NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


class OECDParser:
    """
    Parses the downloaded OECD Excel file ('Table' tab) and transposes the data
    into the standard output layout matching the manual data file.

    Source layout (OECD Excel — Table tab):
      Row with "Time period" + year columns (years DESCENDING: 2024, 2023, ...)
      Row with "Reference area"
      Country rows: country name + data values aligned to year columns

    Output layout:
      Row 1: column codes    (OECDAR.EFFECTIVELABOUREXITAGE.<CC>.A)
      Row 2: column descriptions
      Row 3+: year data rows (years ASCENDING: 1970, 1971, ...)
              Each column = one country

    All positions discovered dynamically — no hardcoded row/col indices.
    """

    def __init__(self):
        self.logger = logger

    # =========================================================================
    # RAW XLSX READER (bypasses openpyxl style issues)
    # =========================================================================

    def _read_xlsx_raw(self, file_path):
        """
        Read an .xlsx file using raw XML parsing.
        Returns (sheet_names_map, shared_strings) where sheet_names_map
        maps sheet name → sheet XML path.
        """
        zf = zipfile.ZipFile(file_path)

        # Load shared strings
        strings = []
        if 'xl/sharedStrings.xml' in zf.namelist():
            ss_xml = zf.read('xl/sharedStrings.xml')
            ss_root = ET.fromstring(ss_xml)
            for si in ss_root.findall('.//s:si', _NS):
                texts = si.findall('.//s:t', _NS)
                strings.append(''.join(t.text or '' for t in texts))

        # Read workbook.xml for sheet names → rIds
        wb_xml = zf.read('xl/workbook.xml')
        wb_root = ET.fromstring(wb_xml)
        ns_r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

        sheets_info = {}
        for sheet_el in wb_root.findall('.//s:sheet', _NS):
            name = sheet_el.attrib.get('name', '')
            rid = sheet_el.attrib.get(f'{{{ns_r}}}id', '')
            sheets_info[name] = rid

        # Read workbook.xml.rels for rId → file path
        rels_xml = zf.read('xl/_rels/workbook.xml.rels')
        rels_root = ET.fromstring(rels_xml)
        rid_to_path = {}
        for rel in rels_root:
            rid_to_path[rel.attrib.get('Id', '')] = rel.attrib.get('Target', '')

        sheet_names_map = {}
        for name, rid in sheets_info.items():
            target = rid_to_path.get(rid, '')
            if target:
                full_path = f'xl/{target}' if not target.startswith('/') else target.lstrip('/')
                sheet_names_map[name] = full_path

        return zf, sheet_names_map, strings

    def _parse_sheet_data(self, zf, sheet_path, strings):
        """
        Parse a sheet XML file into a dict: {row_num: {col_num: value}}.
        Resolves shared string references. Col nums are 1-based.
        """
        sheet_xml = zf.read(sheet_path)
        sheet_root = ET.fromstring(sheet_xml)

        rows_data = {}
        for row_el in sheet_root.findall('.//s:sheetData/s:row', _NS):
            row_num = int(row_el.attrib.get('r', 0))
            cells = {}
            for cell_el in row_el.findall('s:c', _NS):
                ref = cell_el.attrib.get('r', '')
                cell_type = cell_el.attrib.get('t', '')
                val_el = cell_el.find('s:v', _NS)
                val = val_el.text if val_el is not None else None

                if cell_type == 's' and val is not None:
                    idx = int(val)
                    val = strings[idx] if idx < len(strings) else val

                _, col = self._parse_cell_ref(ref)
                if col is not None:
                    cells[col] = val

            rows_data[row_num] = cells

        return rows_data

    @staticmethod
    def _parse_cell_ref(ref):
        """Parse 'AB12' → (12, col_number). Col is 1-based."""
        m = re.match(r'([A-Z]+)(\d+)', ref)
        if not m:
            return None, None
        col_str = m.group(1)
        row = int(m.group(2))
        col = 0
        for c in col_str:
            col = col * 26 + (ord(c) - ord('A') + 1)
        return row, col

    # =========================================================================
    # FIND TABLE SHEET
    # =========================================================================

    def _find_table_sheet(self, sheet_names_map):
        """Find the sheet whose name matches TABLE_SHEET_KEYWORDS."""
        for name, path in sheet_names_map.items():
            for keyword in config.TABLE_SHEET_KEYWORDS:
                if keyword.lower() in name.lower():
                    self.logger.info(f"Found table sheet: '{name}' -> {path}")
                    return name, path

        # Fallback: first sheet
        first_name = next(iter(sheet_names_map))
        self.logger.warning(
            f"No sheet matching {config.TABLE_SHEET_KEYWORDS} — "
            f"using '{first_name}'"
        )
        return first_name, sheet_names_map[first_name]

    # =========================================================================
    # MAIN PARSE METHOD
    # =========================================================================

    def parse_excel(self, file_path):
        """
        Main parse method.

        Steps:
          1. Open xlsx via raw XML, find Table sheet.
          2. Scan for "Time period" row → extract {col: year} mapping.
          3. Scan for "Reference area" row → country data starts after.
          4. Read country rows: match names → country codes, extract values.
          5. Build output columns in config.COLUMN_ORDER.
          6. Build pivot rows: years ascending, countries as columns.
          7. Return structured result dict.

        Returns dict or None on failure.
        """
        self.logger.info(f"Parsing OECD Excel: {file_path}")

        if not os.path.exists(file_path):
            self.logger.error(f"File not found: {file_path}")
            return None

        try:
            # ----------------------------------------------------------------
            # STEP 1: Open and find Table sheet
            # ----------------------------------------------------------------
            zf, sheet_names_map, strings = self._read_xlsx_raw(file_path)
            self.logger.info(f"Sheets found: {list(sheet_names_map.keys())}")

            sheet_name, sheet_path = self._find_table_sheet(sheet_names_map)
            rows_data = self._parse_sheet_data(zf, sheet_path, strings)
            zf.close()

            self.logger.info(
                f"Sheet '{sheet_name}': {len(rows_data)} rows"
            )

            # ----------------------------------------------------------------
            # STEP 2: Find "Time period" row and extract year columns
            # ----------------------------------------------------------------
            time_period_row = None
            year_columns = {}  # {col_index: year_int}

            for row_num in sorted(rows_data.keys()):
                cells = rows_data[row_num]
                # Check all cells in the row for "Time period" label
                for col, val in cells.items():
                    if val and config.TIME_PERIOD_LABEL.lower() in str(val).lower():
                        time_period_row = row_num
                        break
                if time_period_row:
                    break

            if time_period_row is None:
                self.logger.error("Could not find 'Time period' row in Excel")
                return None

            self.logger.info(f"'Time period' row found at row {time_period_row}")

            # Extract year values from that row
            for col, val in rows_data[time_period_row].items():
                if val is not None:
                    try:
                        year = int(float(str(val).strip()))
                        if 1900 <= year <= 2100:
                            year_columns[col] = year
                    except (ValueError, TypeError):
                        continue

            if not year_columns:
                self.logger.error("No year columns found in 'Time period' row")
                return None

            all_years = sorted(set(year_columns.values()))
            self.logger.info(
                f"Years found: {all_years[0]} – {all_years[-1]} "
                f"({len(all_years)} years)"
            )

            # ----------------------------------------------------------------
            # STEP 3: Find "Reference area" row
            # ----------------------------------------------------------------
            ref_area_row = None

            for row_num in sorted(rows_data.keys()):
                if row_num <= time_period_row:
                    continue
                cells = rows_data[row_num]
                for col, val in cells.items():
                    if val and config.REFERENCE_AREA_LABEL.lower() in str(val).lower():
                        ref_area_row = row_num
                        break
                if ref_area_row:
                    break

            if ref_area_row is None:
                ref_area_row = time_period_row + 1
                self.logger.warning(
                    f"'Reference area' not found — assuming row {ref_area_row}"
                )
            else:
                self.logger.info(f"'Reference area' row at row {ref_area_row}")

            # ----------------------------------------------------------------
            # STEP 4: Read country rows and extract data
            # ----------------------------------------------------------------
            # raw_data: {country_code: {year: value_string}}
            raw_data = {}
            country_labels = {}

            for row_num in sorted(rows_data.keys()):
                if row_num <= ref_area_row:
                    continue

                cells = rows_data[row_num]

                # Find country name (check cols 1-3 for a text label)
                country_name = None
                for check_col in range(1, 4):
                    cell_val = cells.get(check_col)
                    if cell_val and str(cell_val).strip():
                        candidate = str(cell_val).strip()
                        # Skip the "Reference area" label and footer rows
                        if (config.REFERENCE_AREA_LABEL.lower() not in candidate.lower()
                                and 'Terms' not in candidate
                                and len(candidate) > 1):
                            country_name = candidate
                            break

                if not country_name:
                    continue

                # Match to country code
                country_code = self._match_country(country_name)
                if not country_code:
                    self.logger.warning(
                        f"Row {row_num}: Unknown country '{country_name}' — skipping"
                    )
                    continue

                country_labels[country_code] = country_name
                if country_code not in raw_data:
                    raw_data[country_code] = {}

                # Extract data values from year columns
                for col, year in year_columns.items():
                    cell_val = cells.get(col)
                    if cell_val is not None:
                        try:
                            float(str(cell_val).strip())
                            raw_data[country_code][year] = str(cell_val).strip()
                        except (ValueError, TypeError):
                            continue

            self.logger.info(f"Countries extracted: {len(raw_data)}")
            for code in sorted(raw_data.keys()):
                self.logger.debug(
                    f"  {code} ({country_labels.get(code, '?')}): "
                    f"{len(raw_data[code])} values"
                )

            if not raw_data:
                self.logger.error("No country data extracted from Excel")
                return None

            # ----------------------------------------------------------------
            # STEP 5: Build output columns in config.COLUMN_ORDER
            # ----------------------------------------------------------------
            column_codes = []
            column_descs = []
            country_map = {}
            ref_area_map = {}

            for i, col_code in enumerate(config.COLUMN_ORDER):
                parts = col_code.split('.')
                cc = parts[2] if len(parts) >= 4 else None

                column_codes.append(col_code)
                column_descs.append(config.COLUMN_DESCRIPTIONS[i])
                country_name = config.COUNTRY_CODE_MAP.get(
                    cc, country_labels.get(cc, cc)
                )
                country_map[col_code] = country_name
                ref_area_map[col_code] = cc

            # Append countries in data but NOT in COLUMN_ORDER
            known_ccs = {
                c.split('.')[2] for c in config.COLUMN_ORDER
                if len(c.split('.')) >= 4
            }
            for cc in sorted(raw_data.keys()):
                if cc not in known_ccs:
                    col_code = config.COLUMN_CODE_FORMAT.format(country_code=cc)
                    cname = config.COUNTRY_CODE_MAP.get(
                        cc, country_labels.get(cc, cc)
                    )
                    desc = config.COLUMN_DESC_FORMAT.format(country_name=cname)
                    column_codes.append(col_code)
                    column_descs.append(desc)
                    country_map[col_code] = cname
                    ref_area_map[col_code] = cc
                    self.logger.info(f"New country appended: {cc} ({cname})")

            self.logger.info(f"Total output columns: {len(column_codes)}")

            # ----------------------------------------------------------------
            # STEP 6: Build pivot rows (years ASCENDING)
            # ----------------------------------------------------------------
            pivot_rows = []

            for year in all_years:
                row_dict = {'year': year}

                for col_code in column_codes:
                    parts = col_code.split('.')
                    cc = parts[2] if len(parts) >= 4 else None
                    value_raw = raw_data.get(cc, {}).get(year, '')
                    row_dict[col_code] = self._parse_value(value_raw)

                pivot_rows.append(row_dict)

            self.logger.info(
                f"Pivot complete: {len(pivot_rows)} year rows × "
                f"{len(column_codes)} columns"
            )

            return {
                'source_file': file_path,
                'column_codes': column_codes,
                'column_descs': column_descs,
                'country_map': country_map,
                'ref_area_map': ref_area_map,
                'years': all_years,
                'pivot_rows': pivot_rows,
                'row_count': len(pivot_rows),
                'col_count': len(column_codes),
            }

        except Exception as e:
            self.logger.error(f"Error parsing Excel: {e}", exc_info=True)
            return None

    # =========================================================================
    # HELPERS
    # =========================================================================

    def _match_country(self, country_name):
        """
        Match a country name from the Excel to a country code.
        Tries exact match first, then fuzzy (substring) match.
        """
        # Exact match
        code = config.COUNTRY_NAME_TO_CODE.get(country_name)
        if code:
            return code

        # Fuzzy: check if the Excel name contains or is contained by a known name
        name_lower = country_name.lower()
        for known_name, code in config.COUNTRY_NAME_TO_CODE.items():
            if (known_name.lower() in name_lower or
                    name_lower in known_name.lower()):
                return code

        return None

    def _parse_value(self, raw_string):
        """
        Blank → None, numeric string → kept as-is, non-numeric → kept with warning.
        """
        s = str(raw_string).strip() if raw_string else ''
        if s == '' or s == 'None':
            return None
        try:
            float(s)
            return s
        except ValueError:
            self.logger.warning(f"Value '{s}' is not numeric — keeping as string")
            return s


def main():
    """Test the parser independently."""
    import sys

    logging.basicConfig(
        level=logging.DEBUG,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    )

    if len(sys.argv) < 2:
        sample = os.path.join(
            config.BASE_DIR, 'Project_Information',
            'OECD.ELS.SPD,DSD_PAG@DF_PAG,1.0,filtered,2026-04-08 11-45-32.xlsx'
        )
        file_path = sample
    else:
        file_path = sys.argv[1]

    parser = OECDParser()
    result = parser.parse_excel(file_path)

    if result:
        print(f"\n{'='*60}")
        print("PARSE RESULT")
        print(f"{'='*60}")
        print(f"  Columns   : {result['col_count']}")
        print(f"  Year rows : {result['row_count']}")
        print(f"  Year range: {result['years'][0]} – {result['years'][-1]}")
        print(f"\nFirst 5 column codes:")
        for code in result['column_codes'][:5]:
            print(f"  {code}")
        print(f"\nFirst 5 column descriptions:")
        for desc in result['column_descs'][:5]:
            print(f"  {desc}")
        print(f"\nFirst data row (year {result['pivot_rows'][0]['year']}):")
        row = result['pivot_rows'][0]
        non_blank = {k: v for k, v in row.items() if k != 'year' and v is not None}
        print(f"  Non-blank values: {len(non_blank)}")
        for code, val in list(non_blank.items())[:5]:
            print(f"    {code} = {val}")
    else:
        print("Parsing failed — check logs.")


if __name__ == '__main__':
    main()
