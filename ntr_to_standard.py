#!/usr/bin/env python3
"""
NTR Freight Tariff Converter - CORRECTED VERSION

Converts NTR-Freight-Tariffs.xlsx to standard tariff format.
Handles the three required service types:
1. Switzerland Export/Import - "Express Worldwide" 
2. Domestic Express Third Country
3. Switzerland Export - "Economy Select"
"""

import argparse
import logging
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows


class RegionManager:
    """Manages region creation and assignment of stable IDs."""
    
    def __init__(self):
        self.regions: Dict[str, Dict[str, Any]] = {}
        self.region_counter = 0
        
    def add_region(self, identifier: str, country: str = None, zipcode: str = None, 
                   city: str = None, airport: str = None, seaport: str = None,
                   identifier_string: str = None) -> int:
        """Add a region and return its stable ID."""
        # Create a unique key for deduplication
        key = self._create_region_key(identifier, country, zipcode, city, airport, seaport)
        
        if key not in self.regions:
            self.region_counter += 1
            self.regions[key] = {
                'id': self.region_counter,
                'identifier': identifier,
                'country': country,
                'zipcode': zipcode,
                'city': city,
                'airport': airport,
                'seaport': seaport,
                'identifier_string': identifier_string
            }
            
        return self.regions[key]['id']
    
    def _create_region_key(self, identifier: str, country: str = None, 
                          zipcode: str = None, city: str = None, 
                          airport: str = None, seaport: str = None) -> str:
        """Create unique key for region deduplication."""
        parts = [
            identifier,
            country or '',
            zipcode or '',
            city or '',
            airport or '',
            seaport or ''
        ]
        return '|'.join(parts).lower()
    
    def get_regions_dataframe(self) -> pd.DataFrame:
        """Return regions as DataFrame."""
        if not self.regions:
            return pd.DataFrame()
            
        data = []
        for region_data in sorted(self.regions.values(), key=lambda x: x['id']):
            data.append({
                'id': region_data['id'],
                'client': 'Intellyse bePro',
                'carrier': 'NTR Freight',
                'country': region_data['country'],
                'zipcode': region_data['zipcode'],
                'city': region_data['city'],
                'airport': region_data['airport'],
                'seaport': region_data['seaport'],
                'identifier_string': region_data['identifier_string']
            })
        
        return pd.DataFrame(data)


class UnitsLimitsParser:
    """Parses and validates units/limits headers according to spec."""
    
    @staticmethod
    def create_header(lower_limit: float, upper_limit: float, 
                     limit_unit: str, calc_unit: str) -> str:
        """Create properly formatted units/limits header."""
        if upper_limit >= 99999:
            upper_limit = 9999999
            
        return f"{int(lower_limit)}_up_to_{int(upper_limit)}[{limit_unit}][{calc_unit}]"
    
    @staticmethod
    def validate_header(header: str) -> bool:
        """Validate header format according to spec."""
        pattern = r'^\d+_up_to_\d+\[[^\]]+\]\[([^\]]+|flat)\]$'
        return bool(re.match(pattern, header))


class TariffExtractor:
    """Extracts tariff data from NTR Excel sheets."""
    
    def __init__(self, region_manager: RegionManager):
        self.region_manager = region_manager
        self.logger = logging.getLogger(__name__)
    
    def find_zone_header_row(self, df: pd.DataFrame, sheet_name: str) -> int:
        """Find the row that contains zone headers."""
        for idx, row in df.iterrows():
            # Look for a row that contains multiple "Zone" entries
            zone_count = sum(1 for cell in row if pd.notna(cell) and 'Zone' in str(cell))
            if zone_count >= 3:  # Need at least 3 zones to be valid
                self.logger.info(f"Found zone header row {idx} in {sheet_name}")
                return idx
        
        self.logger.error(f"No zone header row found in {sheet_name}")
        return -1
    
    def extract_zone_columns(self, header_row: pd.Series) -> Dict[int, str]:
        """Extract zone column mappings from header row."""
        zones = {}
        for col_idx, value in enumerate(header_row):
            if pd.notna(value) and 'Zone' in str(value):
                zones[col_idx] = str(value).strip()
        return zones
    
    def extract_express_worldwide_export(self, df: pd.DataFrame) -> Tuple[List[Dict], List[str]]:
        """Extract Express Worldwide Export tariffs."""
        tariffs = []
        headers = []
        
        # Find the zone header row
        zone_row_idx = self.find_zone_header_row(df, "Express Worldwide Export")
        if zone_row_idx == -1:
            return tariffs, headers
            
        # Extract zone columns
        zone_columns = self.extract_zone_columns(df.iloc[zone_row_idx])
        if not zone_columns:
            self.logger.error("No zone columns found in Express Worldwide Export")
            return tariffs, headers
            
        self.logger.info(f"Found zones: {list(zone_columns.values())}")
        
        # Create regions for Switzerland (CH) and zones
        ch_region_id = self.region_manager.add_region('CH', country='CH')
        zone_region_ids = {}
        
        for col_idx, zone_name in zone_columns.items():
            zone_num = ''.join(filter(str.isdigit, zone_name))
            if zone_num:
                zone_id = self.region_manager.add_region(
                    f'Zone_{zone_num}', 
                    identifier_string=zone_name
                )
                zone_region_ids[col_idx] = zone_id
        
        # Process data sections (there are multiple sections with different rules)
        data_sections = []
        
        # Find all data sections by looking for rows that start with numeric weights
        current_section_start = None
        for idx in range(zone_row_idx + 1, len(df)):
            row = df.iloc[idx]
            first_cell = str(row.iloc[0]).strip()
            
            # Check if this looks like a weight value
            try:
                weight = float(first_cell)
                if weight > 0:
                    if current_section_start is None:
                        current_section_start = idx
            except (ValueError, TypeError):
                    # If we hit a non-numeric row and were in a section, end it
                    if current_section_start is not None:
                        data_sections.append((current_section_start, idx - 1))
                        current_section_start = None
                    
                    # Check if this row starts a new section (look for "KG" or another zone header)
                    if 'KG' in first_cell or any('Zone' in str(cell) for cell in row if pd.notna(cell)):
                        # Skip this row and start looking for data again
                        continue
        
        # Don't forget the last section if it goes to the end
        if current_section_start is not None:
            data_sections.append((current_section_start, len(df) - 1))
        
        self.logger.info(f"Found {len(data_sections)} data sections")
        
        # Process each data section
        for section_start, section_end in data_sections:
            self.logger.info(f"Processing section rows {section_start}-{section_end}")
            
            for idx in range(section_start, section_end + 1):
                row = df.iloc[idx]
                weight_str = str(row.iloc[0]).strip()
                
                try:
                    weight = float(weight_str)
                    if weight <= 0:
                        continue
                        
                    # Create weight band
                    if weight <= 2.0:
                        lower = max(0, weight - 0.5) if weight > 0.5 else 0
                    else:
                        lower = max(0, weight - 0.5)
                    upper = weight
                    
                    header = UnitsLimitsParser.create_header(lower, upper, 'kg', 'kg')
                    if header not in headers:
                        headers.append(header)
                    
                    # Create tariff entries for each zone
                    for col_idx, zone_region_id in zone_region_ids.items():
                        if col_idx < len(row):
                            rate_value = row.iloc[col_idx]
                            if pd.notna(rate_value):
                                try:
                                    rate = float(rate_value)
                                    if rate > 0:
                                        route = [ch_region_id, zone_region_id]
                                        
                                        tariff_entry = {
                                            'route': route,
                                            'service_type': 'Express Worldwide',
                                            'currency': 'EUR',
                                            header: rate
                                        }
                                        tariffs.append(tariff_entry)
                                except (ValueError, TypeError):
                                    continue
                                    
                except (ValueError, TypeError):
                    continue
                    
        self.logger.info(f"Extracted {len(tariffs)} Express Worldwide tariff entries")
        return tariffs, headers
    
    def extract_domestic_express_third_country(self, df: pd.DataFrame) -> Tuple[List[Dict], List[str]]:
        """Extract Domestic Express Third Country tariffs."""
        tariffs = []
        headers = []
        
        # Find the zone header row
        zone_row_idx = self.find_zone_header_row(df, "Domestic Express Third Country")
        if zone_row_idx == -1:
            return tariffs, headers
            
        # Extract zone columns  
        zone_columns = self.extract_zone_columns(df.iloc[zone_row_idx])
        if not zone_columns:
            self.logger.error("No zone columns found in Domestic Express Third Country")
            return tariffs, headers
            
        self.logger.info(f"Found zones: {list(zone_columns.values())}")
        
        # Create regions for third country zones
        zone_region_ids = {}
        for col_idx, zone_name in zone_columns.items():
            zone_letter = ''.join(c for c in zone_name if c.isalpha() and c != 'Z' and c != 'o' and c != 'n' and c != 'e')
            if zone_letter:
                zone_id = self.region_manager.add_region(
                    f'ThirdCountryZone_{zone_letter}',
                    identifier_string=zone_name
                )
                zone_region_ids[col_idx] = zone_id
        
        # Extract weight bands and rates - similar logic to Express Worldwide
        for idx in range(zone_row_idx + 1, len(df)):
            row = df.iloc[idx]
            weight_str = str(row.iloc[0]).strip()
            
            try:
                weight = float(weight_str)
                if weight <= 0:
                    continue
                
                # Create weight band
                lower = max(0, weight - 0.5) if weight > 0.5 else 0
                upper = weight
                
                header = UnitsLimitsParser.create_header(lower, upper, 'kg', 'kg')
                if header not in headers:
                    headers.append(header)
                
                # Create tariff entries for each zone
                for col_idx, zone_region_id in zone_region_ids.items():
                    if col_idx < len(row):
                        rate_value = row.iloc[col_idx]
                        if pd.notna(rate_value):
                            try:
                                rate = float(rate_value)
                                if rate > 0:
                                    # For domestic third country, route is within the same zone
                                    route = [zone_region_id, zone_region_id]
                                    
                                    tariff_entry = {
                                        'route': route,
                                        'service_type': 'Domestic Express Third Country',
                                        'currency': 'EUR',
                                        header: rate
                                    }
                                    tariffs.append(tariff_entry)
                            except (ValueError, TypeError):
                                continue
                        
            except (ValueError, TypeError):
                continue
                
        self.logger.info(f"Extracted {len(tariffs)} Domestic Express Third Country tariff entries")
        return tariffs, headers
    
    def extract_economy_select_export(self, df: pd.DataFrame) -> Tuple[List[Dict], List[str]]:
        """Extract Economy Select Export tariffs."""
        tariffs = []
        headers = []
        
        # Find the zone header row
        zone_row_idx = self.find_zone_header_row(df, "Economy Select Export")
        if zone_row_idx == -1:
            return tariffs, headers
            
        # Extract zone columns
        zone_columns = self.extract_zone_columns(df.iloc[zone_row_idx])
        if not zone_columns:
            self.logger.error("No zone columns found in Economy Select Export")
            return tariffs, headers
            
        self.logger.info(f"Found zones: {list(zone_columns.values())}")
        
        # Create regions
        ch_region_id = self.region_manager.add_region('CH', country='CH')
        zone_region_ids = {}
        
        for col_idx, zone_name in zone_columns.items():
            zone_num = ''.join(filter(str.isdigit, zone_name))
            if zone_num:
                zone_id = self.region_manager.add_region(
                    f'EconomyZone_{zone_num}',
                    identifier_string=zone_name
                )
                zone_region_ids[col_idx] = zone_id
        
        # Extract weight bands and rates
        for idx in range(zone_row_idx + 1, len(df)):
            row = df.iloc[idx]
            weight_str = str(row.iloc[0]).strip()
            
            try:
                weight = float(weight_str)
                if weight <= 0:
                    continue
                
                # Create weight band (Economy typically has different bands)
                if weight == 1.0:
                    lower = 0
                    upper = weight
                else:
                    lower = weight - 1.0 if weight > 1.0 else max(0, weight - 0.5)
                    upper = weight
                    
                header = UnitsLimitsParser.create_header(lower, upper, 'kg', 'kg')
                if header not in headers:
                    headers.append(header)
                
                # Create tariff entries for each zone
                for col_idx, zone_region_id in zone_region_ids.items():
                    if col_idx < len(row):
                        rate_value = row.iloc[col_idx]
                        if pd.notna(rate_value):
                            try:
                                rate = float(rate_value)
                                if rate > 0:
                                    route = [ch_region_id, zone_region_id]
                                    
                                    tariff_entry = {
                                        'route': route,
                                        'service_type': 'Economy Select',
                                        'currency': 'EUR',
                                        header: rate
                                    }
                                    tariffs.append(tariff_entry)
                            except (ValueError, TypeError):
                                continue
                        
            except (ValueError, TypeError):
                continue
                
        self.logger.info(f"Extracted {len(tariffs)} Economy Select tariff entries")
        return tariffs, headers


class StandardTariffBuilder:
    """Builds standard tariff sheets from extracted data."""
    
    def __init__(self, region_manager: RegionManager):
        self.region_manager = region_manager
        self.logger = logging.getLogger(__name__)
    
    def build_tariffs_sheet(self, all_tariffs: List[Dict], all_headers: List[str]) -> pd.DataFrame:
        """Build the Tariffs sheet."""
        if not all_tariffs:
            return pd.DataFrame()
        
        # Prepare base columns
        base_columns = [
            'id', 'start_date', 'end_date', 'client', 'carrier',
            'route', 'currency', 'service_type', 'ldm_conversion',
            'cbm_conversion', 'min_price', 'max_price'
        ]
        
        # Sort headers for consistent output
        sorted_headers = sorted(all_headers)
        all_columns = base_columns + sorted_headers
        
        # Group tariffs by route and service type
        grouped_tariffs = {}
        for tariff in all_tariffs:
            route_key = str(tariff['route'])
            service_type = tariff['service_type']
            key = f"{route_key}_{service_type}"
            
            if key not in grouped_tariffs:
                grouped_tariffs[key] = {
                    'route': tariff['route'],
                    'service_type': service_type,
                    'currency': tariff['currency'],
                    'rates': {}
                }
            
            # Add rates from this tariff
            for header in sorted_headers:
                if header in tariff:
                    grouped_tariffs[key]['rates'][header] = tariff[header]
        
        # Build DataFrame
        data = []
        tariff_id = 1
        
        for key, grouped in grouped_tariffs.items():
            row = {
                'id': tariff_id,
                'start_date': '2025-01-01',
                'end_date': '2025-12-31',
                'client': 'Intellyse bePro',
                'carrier': 'NTR Freight',
                'route': str(grouped['route']),
                'currency': grouped['currency'],
                'service_type': grouped['service_type'],
                'ldm_conversion': None,
                'cbm_conversion': None,
                'min_price': None,
                'max_price': None
            }
            
            # Add rate data
            for header in sorted_headers:
                row[header] = grouped['rates'].get(header)
            
            data.append(row)
            tariff_id += 1
        
        df = pd.DataFrame(data, columns=all_columns)
        return df
    
    def build_surcharges_sheet(self, tariff_headers: List[str]) -> pd.DataFrame:
        """Build empty Surcharges sheet with proper headers."""
        base_columns = [
            'id', 'start_date', 'end_date', 'client', 'carrier',
            'tariff_ids', 'category', 'route', 'currency',
            'ldm_conversion', 'cbm_conversion', 'min_price', 'max_price'
        ]
        
        # Add tariff headers for consistency
        all_columns = base_columns + sorted(tariff_headers)
        
        # Return empty DataFrame with proper structure
        return pd.DataFrame(columns=all_columns)


class Validator:
    """Validates the output according to requirements."""
    
    def __init__(self):
        self.logger = logging.getLogger(__name__)
        self.errors = []
        self.warnings = []
    
    def validate_regions(self, regions_df: pd.DataFrame) -> bool:
        """Validate Regions sheet."""
        if regions_df.empty:
            self.errors.append("Regions sheet is empty")
            return False
        
        # Check required columns
        required_cols = ['id', 'client', 'carrier']
        missing_cols = [col for col in required_cols if col not in regions_df.columns]
        if missing_cols:
            self.errors.append(f"Missing required columns in Regions: {missing_cols}")
            return False
        
        # Check for duplicate IDs
        if regions_df['id'].duplicated().any():
            self.errors.append("Duplicate IDs found in Regions sheet")
            return False
        
        # Check ID sequence starts at 1
        if regions_df['id'].min() != 1:
            self.errors.append("Region IDs should start at 1")
            return False
        
        self.logger.info(f"Regions validation passed: {len(regions_df)} regions")
        return True
    
    def validate_tariffs(self, tariffs_df: pd.DataFrame, regions_df: pd.DataFrame) -> bool:
        """Validate Tariffs sheet."""
        if tariffs_df.empty:
            self.errors.append("Tariffs sheet is empty")
            return False
        
        # Check required columns
        required_cols = ['id', 'client', 'carrier', 'route', 'service_type', 'currency']
        missing_cols = [col for col in required_cols if col not in tariffs_df.columns]
        if missing_cols:
            self.errors.append(f"Missing required columns in Tariffs: {missing_cols}")
            return False
        
        # Validate routes reference existing region IDs
        valid_region_ids = set(regions_df['id'].tolist())
        
        for idx, route_str in enumerate(tariffs_df['route']):
            try:
                route_list = eval(route_str) if isinstance(route_str, str) else route_str
                if isinstance(route_list, list):
                    for region_id in route_list:
                        if region_id not in valid_region_ids:
                            self.errors.append(f"Invalid region ID {region_id} in tariff {idx + 1}")
                            return False
            except Exception as e:
                self.errors.append(f"Invalid route format in tariff {idx + 1}: {e}")
                return False
        
        # Validate units/limits headers
        units_headers = [col for col in tariffs_df.columns 
                        if '_up_to_' in col and '[' in col and ']' in col]
        
        for header in units_headers:
            if not UnitsLimitsParser.validate_header(header):
                self.errors.append(f"Invalid units/limits header: {header}")
                return False
        
        self.logger.info(f"Tariffs validation passed: {len(tariffs_df)} tariffs")
        return True
    
    def validate_surcharges(self, surcharges_df: pd.DataFrame) -> bool:
        """Validate Surcharges sheet."""
        # Surcharges can be empty as per requirements
        required_cols = ['id', 'client', 'carrier']
        missing_cols = [col for col in required_cols if col not in surcharges_df.columns]
        if missing_cols:
            self.errors.append(f"Missing required columns in Surcharges: {missing_cols}")
            return False
        
        self.logger.info("Surcharges validation passed")
        return True
    
    def get_validation_report(self) -> str:
        """Get validation report."""
        report = []
        if self.errors:
            report.append("VALIDATION ERRORS:")
            for error in self.errors:
                report.append(f"  - {error}")
        
        if self.warnings:
            report.append("VALIDATION WARNINGS:")
            for warning in self.warnings:
                report.append(f"  - {warning}")
        
        if not self.errors and not self.warnings:
            report.append("All validations passed successfully!")
        
        return '\n'.join(report)


class NTRConverter:
    """Main converter class."""
    
    def __init__(self):
        self.logger = self._setup_logging()
        self.region_manager = RegionManager()
        self.extractor = TariffExtractor(self.region_manager)
        self.builder = StandardTariffBuilder(self.region_manager)
        self.validator = Validator()
    
    def _setup_logging(self) -> logging.Logger:
        """Setup logging configuration."""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
        )
        return logging.getLogger(__name__)
    
    def convert(self, input_file: str, output_file: str) -> bool:
        """Main conversion method."""
        try:
            self.logger.info(f"Starting conversion: {input_file} -> {output_file}")
            
            # Load the Excel file
            excel_data = pd.read_excel(input_file, sheet_name=None, header=None)
            
            # Process each required service type
            all_tariffs = []
            all_headers = []
            
            # 1. Express Worldwide Export
            self.logger.info("Processing Express Worldwide Export...")
            if 'CH TD Exp WW' in excel_data:
                tariffs, headers = self.extractor.extract_express_worldwide_export(
                    excel_data['CH TD Exp WW']
                )
                all_tariffs.extend(tariffs)
                all_headers.extend(headers)
                self.logger.info(f"Extracted {len(tariffs)} Express Worldwide tariffs")
            else:
                self.logger.warning("Express Worldwide Export sheet not found")
            
            # 2. Domestic Express Third Country  
            self.logger.info("Processing Domestic Express Third Country...")
            if 'CH TD 3rdCty Domestic' in excel_data:
                tariffs, headers = self.extractor.extract_domestic_express_third_country(
                    excel_data['CH TD 3rdCty Domestic']
                )
                all_tariffs.extend(tariffs)
                all_headers.extend(headers)
                self.logger.info(f"Extracted {len(tariffs)} Domestic Express Third Country tariffs")
            else:
                self.logger.warning("Domestic Express Third Country sheet not found")
            
            # 3. Economy Select Export
            self.logger.info("Processing Economy Select Export...")
            if 'CH DD Exp Economy' in excel_data:
                tariffs, headers = self.extractor.extract_economy_select_export(
                    excel_data['CH DD Exp Economy']
                )
                all_tariffs.extend(tariffs)
                all_headers.extend(headers)
                self.logger.info(f"Extracted {len(tariffs)} Economy Select tariffs")
            else:
                self.logger.warning("Economy Select Export sheet not found")
            
            # Remove duplicate headers
            unique_headers = list(dict.fromkeys(all_headers))
            
            # Build output sheets
            self.logger.info("Building output sheets...")
            regions_df = self.region_manager.get_regions_dataframe()
            tariffs_df = self.builder.build_tariffs_sheet(all_tariffs, unique_headers)
            surcharges_df = self.builder.build_surcharges_sheet(unique_headers)
            
            # Validate output
            self.logger.info("Validating output...")
            validation_passed = (
                self.validator.validate_regions(regions_df) and
                self.validator.validate_tariffs(tariffs_df, regions_df) and
                self.validator.validate_surcharges(surcharges_df)
            )
            
            if not validation_passed:
                self.logger.error("Validation failed:")
                self.logger.error(self.validator.get_validation_report())
                return False
            
            # Write output Excel file
            self.logger.info(f"Writing output to {output_file}...")
            self._write_excel_output(output_file, regions_df, tariffs_df, surcharges_df)
            
            # Summary
            self.logger.info("Conversion completed successfully!")
            self.logger.info(f"Summary:")
            self.logger.info(f"  - Regions: {len(regions_df)}")
            self.logger.info(f"  - Tariffs: {len(tariffs_df)}")
            self.logger.info(f"  - Surcharges: {len(surcharges_df)} (empty as expected)")
            self.logger.info(f"  - Unique rate headers: {len(unique_headers)}")
            
            return True
            
        except Exception as e:
            self.logger.error(f"Conversion failed: {e}", exc_info=True)
            return False
    
    def _write_excel_output(self, output_file: str, regions_df: pd.DataFrame,
                           tariffs_df: pd.DataFrame, surcharges_df: pd.DataFrame):
        """Write output to Excel file."""
        wb = Workbook()
        
        # Remove default sheet
        wb.remove(wb.active)
        
        # Add Regions sheet
        ws_regions = wb.create_sheet("Regions")
        for row in dataframe_to_rows(regions_df, index=False, header=True):
            ws_regions.append(row)
        
        # Add Tariffs sheet
        ws_tariffs = wb.create_sheet("Tariffs")
        for row in dataframe_to_rows(tariffs_df, index=False, header=True):
            ws_tariffs.append(row)
        
        # Add Surcharges sheet
        ws_surcharges = wb.create_sheet("Surcharges")
        for row in dataframe_to_rows(surcharges_df, index=False, header=True):
            ws_surcharges.append(row)
        
        wb.save(output_file)


def main():
    """Main entry point."""
    parser = argparse.ArgumentParser(
        description="Convert NTR freight tariffs to standard format"
    )
    parser.add_argument('--in', dest='input_file', required=True,
                       help='Input NTR tariff Excel file')
    parser.add_argument('--out', dest='output_file', required=True,
                       help='Output standard tariff Excel file')
    
    args = parser.parse_args()
    
    # Validate input file exists
    if not Path(args.input_file).exists():
        print(f"Error: Input file '{args.input_file}' not found")
        sys.exit(1)
    
    # Run conversion
    converter = NTRConverter()
    success = converter.convert(args.input_file, args.output_file)
    
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
