
## Approach & Assumptions

### Data Model

**Regions**: 
- Switzerland (CH) as origin for exports
- Zone-based destinations (Zone 1-9 for Express Worldwide, Zone A-F for Domestic, Zone 1-4 for Economy)
- Stable integer IDs starting at 1
- Deduplication based on identifier + attributes

**Routes**:
- Express Worldwide: [CH_region_id, zone_region_id] 
- Domestic Third Country: [zone_region_id, zone_region_id] (within same zone)
- Economy Select: [CH_region_id, zone_region_id]

**Units/Limits Headers**:
- Format: `{lower}_up_to_{upper}[{unit}][{calc_unit}]`
- Weight-based bands in kilograms
- Per-kg pricing (`[kg][kg]`) for all services

### Key Assumptions

1. **Dynamic Header Detection**: Finds data start by scanning for "KG" column or first numeric weight
2. **Weight Band Logic**: 
   - Express: 0.5kg increments up to 70kg
   - Domestic: 0.5kg increments with larger bands at higher weights  
   - Economy: 1kg increments starting from 1kg
3. **Currency**: All rates preserved in source currency (EUR/CHF as stated)
4. **No Surcharges**: Source data has premium add-ons but no structured surcharges fitting our model

## Robustness Features

- **No Hard-coded Addresses**: Dynamically finds data regions in messy Excel
- **Header Normalization**: Handles "Unnamed:" columns and merged cells
- **Error Handling**: Logs warnings for ambiguous data, continues processing
- **Validation**: Comprehensive checks for region references, header syntax, required fields
- **Deterministic Output**: Same input always produces same region IDs and structure

## Known Limitations & Improvements

### Current Limitations

1. **Surcharges**: Premium add-ons not converted (require manual rate addition, not percentage-based)
2. **Adder Rates**: Complex progressive rate structures simplified to base rates only
3. **Zone Mapping**: Uses generic zone identifiers vs. country-specific mappings
4. **Multi-sheet Dependencies**: Doesn't cross-reference zone definition sheets

### Next Improvements

1. **Enhanced Zone Resolution**: Parse zone definition sheets to map countries to zones
2. **Adder Rate Support**: Handle progressive rate structures for higher weights  
3. **Surcharge Modeling**: Convert premium services to proper surcharge entries
4. **Import/Export Distinction**: Separate tariffs for import vs export where rates differ
5. **Multi-currency Support**: Handle CHF/EUR conversion or flag mixed currencies
6. **Advanced Validation**: Cross-sheet consistency checks, rate reasonableness validation

## File Structure

