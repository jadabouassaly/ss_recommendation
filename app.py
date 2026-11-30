"""Run once in the same directory as app_v3_1.py.
Creates app_v3_2.py with display names and clearer filling metrics.
Does not modify the original file.
"""
from pathlib import Path

source = Path(__file__).with_name('app_v3_1.py')
output = Path(__file__).with_name('app_v3_2.py')
if not source.exists():
    raise FileNotFoundError('Place this script next to app_v3_1.py before running it.')
s = source.read_text(encoding='utf-8')

# Build a description lookup from MB51 before filtering its posting dates.
anchor = "    b['Posting Date']=pd.to_datetime(b['Posting Date'],errors='coerce')"
addition = '''    # Material description: prefer nonblank MB51 descriptions, independent of date window.
    material_names = {}
    if 'Material Description' in b.columns:
        desc_rows = b[['Material', 'Material Description']].dropna()
        desc_rows = desc_rows[desc_rows['Material Description'].astype(str).str.strip().ne('')]
        material_names = desc_rows.drop_duplicates('Material').set_index('Material')['Material Description'].to_dict()
    # Filling plant names come from the validated integrated sourcing master.
    filling_names = {}
    for _, source_row in s.iterrows():
        plant_code = source_row.get('Filling Plant', '')
        plant_name = source_row.get('Filling Name', '')
        if pd.notna(plant_code) and pd.notna(plant_name) and str(plant_name).strip():
            filling_names.setdefault(str(plant_code).strip(), str(plant_name).strip())
'''
if anchor not in s:
    raise RuntimeError('Expected MB51 processing anchor not found; app version may differ.')
s = s.replace(anchor, addition + anchor, 1)

# Update the filling plant output dictionary only, preserving branch table labels.
anchor = "        filling_rows.append({'Material':mat,'Filling Plant':fill,"
replacement = "        filling_rows.append({'Material':mat,'Material Name':material_names.get(mat, ''),'Filling Plant':fill,'Filling Plant Name':filling_names.get(fill, ''),"
if anchor not in s:
    raise RuntimeError('Expected filling output anchor not found; app version may differ.')
s = s.replace(anchor, replacement, 1)

changes = {
    "'Branches in Pool':": "'Downstream Branches Supported':",
    "'Filling 601 Qty':": "'Direct Customer Shipments (601)':",
    "'Filling 641 Qty':": "'Interplant Shipments (641)':",
}
for old, new in changes.items():
    if old not in s:
        raise RuntimeError(f'Expected output column not found: {old}')
    s = s.replace(old, new)

# Include material name and location name in branch results too, if present.
branch_anchor = "branch_rows.append({'Material':mat,'Plant':dest,'Branch':row.get('Destination Name',''),"
if branch_anchor in s:
    s = s.replace(branch_anchor,
        "branch_rows.append({'Material':mat,'Material Name':material_names.get(mat, ''),'Plant':dest,'Branch':row.get('Destination Name',''),", 1)

compile(s, str(output), 'exec')
output.write_text(s, encoding='utf-8')
print(f'Created {output.name}; source unchanged.')
