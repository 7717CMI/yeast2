"""
Generate value.json, volume.json, and segmentation_analysis.json
from the Excel pivot file with India-only data.

Uses Sheet2 which has explicit columns: Region, Segment, Sub-Segment, Sub-Segment Level 1
This avoids parsing ambiguity from the Value/Volume sheets.

RULES:
- No double counting: parent totals = sum of children only
- Read data exactly as provided in Excel
- Years: 2020-2032
- Geography: India only
"""
import json
import openpyxl

EXCEL_FILE = 'Pivot_Yeast and Enzymes Demand in Indian Ethanol Market_Coherent Market Insights.xlsx'
YEARS = [str(y) for y in range(2020, 2033)]

ENZYME_HIERARCHY = {
    'Amylolytic Enzymes': ['Glucoamylase (GA)', 'Pullulanase (Debranching)', '\u03b1-Amylase'],
    'Sucrase Family Enzymes': ['Invertase', 'Others (Pectinase etc.)', '\u03b1-Glucosidase'],
    'Cellulosic Ethanol Enzymes (2G)': ['Cellulases', 'Hemicellulases', 'Others (Mannanases etc.)'],
    'Fermentation Support Enzymes': ['Others (Dextranase. Etc.)', 'Proteases', 'Yeast-enhancement blends'],
    'Others (Laccases, Peroxidases etc.)': []
}


def read_sheet2_block(ws, start_row, end_row):
    """
    Read a block of rows from Sheet2.
    Columns: Region, Segment, Sub-Segment, Sub-Segment Level 1, 2020..2032
    """
    # Header row
    header = list(ws.iter_rows(min_row=start_row, max_row=start_row, values_only=True))[0]
    year_cols = {}
    for col_idx, val in enumerate(header):
        if val is not None:
            val_str = str(val).strip()
            if val_str in YEARS:
                year_cols[val_str] = col_idx

    data = {}  # { segment_type: { ... } }

    for row in ws.iter_rows(min_row=start_row + 1, max_row=end_row, values_only=True):
        vals = list(row)
        if not vals or all(v is None for v in vals):
            continue

        region = str(vals[0]).strip() if vals[0] else ''
        segment_type = str(vals[1]).strip() if vals[1] else ''
        sub_segment = str(vals[2]).strip() if vals[2] else ''
        sub_segment_l1 = str(vals[3]).strip() if vals[3] else ''

        if not region or not segment_type:
            continue

        # Extract year data
        year_data = {}
        for year in YEARS:
            if year in year_cols:
                val = vals[year_cols[year]]
                if val is not None and val != '':
                    year_data[year] = round(float(val), 2)
                else:
                    year_data[year] = 0

        if segment_type not in data:
            data[segment_type] = {}

        if segment_type == 'By Enzyme Type':
            # sub_segment = parent enzyme group
            # sub_segment_l1 = child enzyme
            # If parent == child, it's a standalone leaf
            if sub_segment == sub_segment_l1 and sub_segment in ENZYME_HIERARCHY and not ENZYME_HIERARCHY[sub_segment]:
                # Standalone leaf (e.g., "Others (Laccases, Peroxidases etc.)")
                data[segment_type][sub_segment] = year_data
            else:
                # Hierarchical: parent -> child
                if sub_segment not in data[segment_type]:
                    data[segment_type][sub_segment] = {}
                data[segment_type][sub_segment][sub_segment_l1] = year_data
        else:
            # Flat segments (By Yeast Type, By End-User)
            data[segment_type][sub_segment] = year_data

    return data


def main():
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb['Sheet2']

    # Sheet2 has two blocks:
    # Rows 1-23: Value data (header at row 1, data rows 2-23)
    # Rows 38-60: Volume data (header at row 38, data rows 39-60)

    print("Reading Value data from Sheet2 (rows 1-23)...")
    value_data = read_sheet2_block(ws, 1, 23)

    print("Reading Volume data from Sheet2 (rows 38-60)...")
    volume_data = read_sheet2_block(ws, 38, 60)

    # Build JSON structure for India only
    value_json = {"India": value_data}
    volume_json = {"India": volume_data}

    # Write value.json
    with open('public/data/value.json', 'w', encoding='utf-8') as f:
        json.dump(value_json, f, indent=2, ensure_ascii=False)
    print("Wrote public/data/value.json")

    # Write volume.json
    with open('public/data/volume.json', 'w', encoding='utf-8') as f:
        json.dump(volume_json, f, indent=2, ensure_ascii=False)
    print("Wrote public/data/volume.json")

    # Build segmentation_analysis.json
    seg_analysis = {
        "Global": {
            "By Yeast Type": {
                "Conventional Distillery Yeast": {},
                "High-Performance / Stress-Tolerant Yeast": {},
                "Genetically Modified / Bioengineered Yeast": {},
                "Specialized 2G Cellulosic Yeast": {}
            },
            "By Enzyme Type": {},
            "By End-User": {
                "Stand-Alone Grain-Based Distilleries": {},
                "Sugar-Integrated Molasses / Cane Juice Distilleries": {},
                "Dual-Feed / Hybrid Sugar-Grain Distilleries": {},
                "Stand-Alone Industrial Alcohol Distilleries": {},
                "2G / Advanced Bioethanol Plants": {}
            },
            "By Region": {
                "India": {}
            }
        }
    }

    for parent, children in ENZYME_HIERARCHY.items():
        if children:
            seg_analysis['Global']['By Enzyme Type'][parent] = {child: {} for child in children}
        else:
            seg_analysis['Global']['By Enzyme Type'][parent] = {}

    with open('public/data/segmentation_analysis.json', 'w', encoding='utf-8') as f:
        json.dump(seg_analysis, f, indent=2, ensure_ascii=False)
    print("Wrote public/data/segmentation_analysis.json")

    print("\nDone!")


if __name__ == '__main__':
    main()
