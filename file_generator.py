# file_generator.py
# Generates .xlsx data file, .xlsx metadata file, .zip archive, and latest/ copies

import os
import shutil
import zipfile
import logging
from datetime import datetime

import openpyxl

import config

logger = logging.getLogger(__name__)


class OECDFileGenerator:
    """
    Generates all output files from parsed OECD data:
      1. OECDAR_DATA_{timestamp}.xlsx  — pivoted data (codes row, desc row, year rows)
      2. OECDAR_META_{timestamp}.xlsx  — one metadata row per column code
      3. OECDAR_{timestamp}.zip        — archive containing both xlsx files
      4. latest/ copies of all three files
    """

    def __init__(self):
        self.logger = logger

    # =========================================================================
    # DATA FILE
    # =========================================================================

    def create_data_file(self, parsed_result):
        """
        Write the pivoted data to an .xlsx file.

        Layout:
          Row 1  — column codes       (first cell blank = year column)
          Row 2  — column descriptions (first cell blank)
          Row 3+ — year data rows     (first cell = year, then values)

        Returns the output file path, or None on failure.
        """
        self.logger.info("Creating data .xlsx file...")

        os.makedirs(config.OUTPUT_DIR, exist_ok=True)

        filename = config.DATA_FILE_PATTERN.format(timestamp=config.RUN_TIMESTAMP)
        file_path = os.path.join(config.OUTPUT_DIR, filename)

        column_codes = parsed_result['column_codes']
        column_descs = parsed_result['column_descs']
        pivot_rows = parsed_result['pivot_rows']

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Data'

            # Row 1: column codes
            ws.append([''] + column_codes)

            # Row 2: column descriptions
            ws.append([''] + column_descs)

            # Rows 3+: year data (cell-by-cell for numeric precision)
            for xlsx_row, row_dict in enumerate(pivot_rows, start=3):
                ws.cell(row=xlsx_row, column=1, value=row_dict['year'])

                for col_idx, col_code in enumerate(column_codes, start=2):
                    value = row_dict.get(col_code)
                    if value is not None:
                        cell = ws.cell(row=xlsx_row, column=col_idx)
                        cell.value = value
                        cell.data_type = 'n'

            ws.column_dimensions['A'].width = 10

            wb.save(file_path)
            self.logger.info(
                f"Data file saved: {file_path} "
                f"({len(pivot_rows)} rows × {len(column_codes)} cols)"
            )
            return file_path

        except Exception as e:
            self.logger.error(f"Error creating data file: {e}", exc_info=True)
            return None

    # =========================================================================
    # METADATA FILE
    # =========================================================================

    def create_meta_file(self, parsed_result, release_date=None):
        """
        Write one metadata row per column code to an .xlsx file.
        Returns the output file path, or None on failure.
        """
        self.logger.info("Creating metadata .xlsx file...")

        os.makedirs(config.OUTPUT_DIR, exist_ok=True)

        filename = config.META_FILE_PATTERN.format(timestamp=config.RUN_TIMESTAMP)
        file_path = os.path.join(config.OUTPUT_DIR, filename)

        column_codes = parsed_result['column_codes']
        column_descs = parsed_result['column_descs']
        ref_area_map = parsed_result['ref_area_map']

        # Format the release date
        last_release = ''
        if release_date:
            try:
                dt = datetime.strptime(release_date, '%B %d, %Y at %I:%M:%S %p')
                last_release = dt.strftime(config.DATETIME_FORMAT_META)
            except ValueError:
                last_release = release_date

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Metadata'

            # Header row
            ws.append(config.METADATA_COLUMNS)

            defaults = config.METADATA_DEFAULTS

            for i, col_code in enumerate(column_codes):
                description = column_descs[i]
                country_code = ref_area_map.get(col_code, '')

                # CODE_MNEMONIC = code without trailing .A
                mnemonic = col_code
                if mnemonic.endswith('.A'):
                    mnemonic = mnemonic[:-2]

                meta_row = {
                    'CODE': col_code,
                    'CODE_MNEMONIC': mnemonic,
                    'DESCRIPTION': description,
                    'FREQUENCY': defaults['FREQUENCY'],
                    'MULTIPLIER': config.METADATA_MULTIPLIER,
                    'AGGREGATION_TYPE': defaults['AGGREGATION_TYPE'],
                    'UNIT_TYPE': defaults['UNIT_TYPE'],
                    'DATA_TYPE': defaults['DATA_TYPE'],
                    'DATA_UNIT': defaults['DATA_UNIT'],
                    'SEASONALLY_ADJUSTED': defaults['SEASONALLY_ADJUSTED'],
                    'ANNUALIZED': defaults['ANNUALIZED'],
                    'STATE': defaults['STATE'],
                    'PROVIDER_MEASURE_URL': defaults['PROVIDER_MEASURE_URL'],
                    'PROVIDER': defaults['PROVIDER'],
                    'SOURCE': defaults['SOURCE'],
                    'SOURCE_DESCRIPTION': defaults['SOURCE_DESCRIPTION'],
                    'COUNTRY': country_code,
                    'DATASET': defaults['DATASET'],
                    'LAST_RELEASE_DATE': last_release,
                }

                ordered_row = [meta_row[col] for col in config.METADATA_COLUMNS]
                ws.append(ordered_row)

            wb.save(file_path)
            self.logger.info(
                f"Metadata file saved: {file_path} ({len(column_codes)} rows)"
            )
            return file_path

        except Exception as e:
            self.logger.error(f"Error creating metadata file: {e}", exc_info=True)
            return None

    # =========================================================================
    # ZIP ARCHIVE
    # =========================================================================

    def create_zip_file(self, data_file, meta_file):
        """Create a .zip archive containing data and metadata xlsx files."""
        self.logger.info("Creating zip archive...")

        zip_filename = config.ZIP_FILE_PATTERN.format(timestamp=config.RUN_TIMESTAMP)
        zip_path = os.path.join(config.OUTPUT_DIR, zip_filename)

        files_to_zip = [f for f in [data_file, meta_file] if f and os.path.exists(f)]

        if not files_to_zip:
            self.logger.warning("No files to zip.")
            return None

        try:
            with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
                for fp in files_to_zip:
                    arcname = os.path.basename(fp)
                    zf.write(fp, arcname)
                    self.logger.info(f"  Added to zip: {arcname}")

            zip_size = os.path.getsize(zip_path)
            self.logger.info(f"Zip archive saved: {zip_path} ({zip_size:,} bytes)")
            return zip_path

        except Exception as e:
            self.logger.error(f"Error creating zip file: {e}", exc_info=True)
            return None

    # =========================================================================
    # COPY TO LATEST
    # =========================================================================

    def copy_to_latest(self, file_paths):
        """
        Copy all generated files to the latest/ folder.
        Replaces the run timestamp with 'latest' in the filename.
        """
        self.logger.info("Copying files to 'latest' folder...")

        os.makedirs(config.LATEST_OUTPUT_DIR, exist_ok=True)

        copied = {}

        for file_type, source_path in file_paths.items():
            if not source_path or not os.path.exists(source_path):
                continue

            filename = os.path.basename(source_path)
            latest_filename = filename.replace(config.RUN_TIMESTAMP, 'latest')
            dest_path = os.path.join(config.LATEST_OUTPUT_DIR, latest_filename)

            try:
                shutil.copy2(source_path, dest_path)
                self.logger.info(f"  Copied {file_type}: {dest_path}")
                copied[file_type] = dest_path
            except Exception as e:
                self.logger.error(f"  Error copying {file_type}: {e}")

        return copied

    # =========================================================================
    # MAIN ENTRY POINT
    # =========================================================================

    def generate_files(self, parsed_result, release_date=None):
        """
        Generate all output files from the parsed result.
        Returns dict with all file paths, or None if data file creation fails.
        """
        print(f"\n{'='*60}")
        print("Generating output files...")
        print(f"{'='*60}\n")

        # [1/4] Data xlsx
        print("[1/4] Creating data xlsx file...")
        data_file = self.create_data_file(parsed_result)

        if not data_file:
            self.logger.error("Failed to create data file — aborting.")
            return None

        print(f"  [OK] {os.path.basename(data_file)}\n")

        # [2/4] Metadata xlsx
        print("[2/4] Creating metadata xlsx file...")
        meta_file = self.create_meta_file(parsed_result, release_date)

        if meta_file:
            print(f"  [OK] {os.path.basename(meta_file)}\n")
        else:
            print(f"  [FAILED] Metadata file\n")

        # [3/4] Zip archive
        print("[3/4] Creating zip archive...")
        zip_file = self.create_zip_file(data_file, meta_file)

        if zip_file:
            print(f"  [OK] {os.path.basename(zip_file)}\n")
        else:
            print(f"  [FAILED] Zip archive\n")

        # [4/4] Copy to latest/
        print("[4/4] Copying to 'latest' folder...")
        file_paths = {
            'data': data_file,
            'meta': meta_file,
            'zip': zip_file,
        }
        copied = self.copy_to_latest(file_paths)
        print(f"  [OK] {len(copied)} file(s) copied\n")

        print(f"{'='*60}")
        print("File generation complete")
        print(f"{'='*60}\n")

        return {
            'data_file': data_file,
            'meta_file': meta_file,
            'zip_file': zip_file,
            'latest_data_file': copied.get('data'),
            'latest_meta_file': copied.get('meta'),
            'latest_zip_file': copied.get('zip'),
            'output_dir': config.OUTPUT_DIR,
            'latest_dir': config.LATEST_OUTPUT_DIR,
        }


def main():
    """Test file generator with sample parsed data."""
    logging.basicConfig(
        level=logging.DEBUG,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    )

    mock_result = {
        'source_file': 'test.xlsx',
        'column_codes': [
            'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A',
            'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A',
        ],
        'column_descs': [
            'Pensions at a Glance, Effective labour market exit age, men, Australia',
            'Pensions at a Glance, Effective labour market exit age, men, Belgium',
        ],
        'country_map': {
            'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A': 'Australia',
            'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A': 'Belgium',
        },
        'ref_area_map': {
            'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A': 'AUS',
            'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A': 'BEL',
        },
        'years': [2020, 2021, 2022],
        'pivot_rows': [
            {'year': 2020, 'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A': '64.1', 'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A': '60.9'},
            {'year': 2021, 'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A': '64.4', 'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A': '60.7'},
            {'year': 2022, 'OECDAR.EFFECTIVELABOUREXITAGE.AUS.A': '65.1', 'OECDAR.EFFECTIVELABOUREXITAGE.BEL.A': '61.1'},
        ],
        'row_count': 3,
        'col_count': 2,
    }

    generator = OECDFileGenerator()
    result = generator.generate_files(mock_result, release_date='December 16, 2025 at 5:14:54 PM')

    if result:
        print(f"\nGenerated files:")
        print(f"  Data : {result['data_file']}")
        print(f"  Meta : {result['meta_file']}")
        print(f"  Zip  : {result['zip_file']}")


if __name__ == '__main__':
    main()
