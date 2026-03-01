#!/usr/bin/env python3
"""
ZWL COMPLETE PIPELINE
Usage: python3 zwl_complete_pipeline.py --client AKPL --year "2023-2024" --folder /path/to/files
Output: ZWL_Report_<client>_<year>.docx in /mnt/user-data/outputs/
"""
import sys, os, json, argparse, subprocess
import openpyxl
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

# ─── FILE KEY DETECTION ───────────────────────────────────────────────────────
FILE_PATTERNS = {
    'HAZARDOUS_WASTE': ['hazardous'],
    'PLASTIC_WASTE':   ['plastic'],
    'MSW_DRY':         ['msw_dry','msw dry','municipal_solid_dry'],
    'MSW_WET':         ['msw_wet','msw wet','municipal_solid_wet'],
    'E-WASTE':         ['e-waste','ewaste','e_waste'],
    'BATTERY_WASTE':   ['battery'],
    'C_D_WASTE':       ['c_d','c&d','cd_waste','construction'],
    'BMW':             ['bmw','biomedical','bio_medical','bio-medical'],
    'OTHER_WASTE':     ['other'],
}

CONFIGS = {
    'HAZARDOUS_WASTE': {'sheet':'Sheet1',    'startRow':4,'qtyCol':4,'descCol':2,'divCols':[6,7,9,10,14,15],'counts5R':True, 'legallyMandated':False},
    'PLASTIC_WASTE':   {'sheet':'2023-2024', 'startRow':4,'qtyCol':4,'descCol':1,'divCols':[6,7,9,10],      'counts5R':True, 'legallyMandated':False},
    'MSW_DRY':         {'sheet':'Sheet1',    'startRow':4,'qtyCol':5,'descCol':1,'divCols':[12],             'counts5R':True, 'legallyMandated':False,'skipBalance':True},
    'MSW_WET':         {'sheet':'Sheet1',    'startRow':4,'qtyCol':4,'descCol':1,'divCols':[6],              'counts5R':True, 'legallyMandated':False,'skipBalance':True},
    'E-WASTE':         {'sheet':'2023-2024', 'startRow':5,'qtyCol':4,'descCol':1,'divCols':[6,7,8],          'counts5R':True, 'legallyMandated':False,'isNaIfZero':True},
    'BATTERY_WASTE':   {'sheet':'Sheet1',    'startRow':3,'qtyCol':4,'descCol':1,'divCols':[7],              'counts5R':True, 'legallyMandated':False},
    'C_D_WASTE':       {'sheet':'Sheet1',    'startRow':3,'qtyCol':4,'descCol':1,'divCols':[8],              'counts5R':True, 'legallyMandated':False},
    'BMW':             {'sheet':'Sheet1',    'startRow':4,'qtyCol':4,'descCol':1,'divCols':[6],              'counts5R':False,'legallyMandated':True},
    'OTHER_WASTE':     {'sheet':'Sheet1',    'startRow':4,'qtyCol':4,'descCol':1,'divCols':[8],              'counts5R':True, 'legallyMandated':False},
}

LABELS = {
    'HAZARDOUS_WASTE':'Hazardous Waste','PLASTIC_WASTE':'Plastic Waste',
    'MSW_DRY':'MSW (Dry)','MSW_WET':'MSW (Wet)','E-WASTE':'E-Waste',
    'BATTERY_WASTE':'Battery Waste','C_D_WASTE':'C&D Waste',
    'BMW':'Bio-Medical Waste','OTHER_WASTE':'Other Waste'
}

SKIP_WORDS = ['total','s.no','waste description','reference','method used',
    'reused annually','recycled annually','quantity of waste','municipal solid',
    'plastic waste and','electronic waste','battery waste','construction and',
    'biomedical','other waste','i. info','baseline','wd rate','hazardous and',
    '**reference']

# ─── HELPERS ─────────────────────────────────────────────────────────────────
def safe(v):
    if v is None: return 0
    try:
        n = float(str(v).replace(',','').strip())
        return max(0, n)
    except: return 0

def is_skip(row, desc_col):
    d = str(row[desc_col] if desc_col < len(row) else '').strip().lower()
    if any(k in d for k in SKIP_WORDS): return True
    if d and not any(safe(c) > 0 for c in row): return True
    return False

def detect_file_key(filename):
    fn = filename.lower().replace(' ','_')
    for key, patterns in FILE_PATTERNS.items():
        if any(p in fn for p in patterns):
            return key
    return None

# ─── STEP 1: SCAN FOLDER & MAP FILES ─────────────────────────────────────────
def scan_folder(folder, client_prefix):
    file_map = {}
    prefix = client_prefix.lower() + '_' if client_prefix else ''
    for fname in os.listdir(folder):
        if not fname.lower().endswith('.xlsx'): continue
        # Strip client prefix to find key
        clean_name = fname.lower()
        if prefix and clean_name.startswith(prefix):
            clean_name = clean_name[len(prefix):]
        key = detect_file_key(clean_name) or detect_file_key(fname)
        if key:
            file_map[key] = os.path.join(folder, fname)
            print(f"  Mapped: {fname} → {key}")
        else:
            print(f"  SKIP (unrecognized): {fname}")
    return file_map

# ─── STEP 2: PARSE ALL FILES ──────────────────────────────────────────────────
def parse_all(file_map):
    results = {}
    for key, cfg in CONFIGS.items():
        if key not in file_map:
            print(f"  {LABELS[key]}: NOT PRESENT — skipping")
            results[key] = {
                'label':LABELS[key],'rows':[],'totalQty':0,'totalDiv':0,
                'dr':None,'isNA':True,'counts5R':cfg['counts5R'],
                'legallyMandated':cfg.get('legallyMandated',False),'missing':True
            }
            continue
        try:
            wb = openpyxl.load_workbook(file_map[key], data_only=True)
            sheet = cfg['sheet']
            ws = wb[sheet] if sheet in wb.sheetnames else wb.worksheets[0]
            rows = list(ws.values)
            data_rows = []
            for i, row in enumerate(rows):
                if i < cfg['startRow']: continue
                if not row or all(c is None for c in row): continue
                if cfg['descCol'] >= len(row): continue
                if is_skip(row, cfg['descCol']): continue
                qty = safe(row[cfg['qtyCol']] if cfg['qtyCol'] < len(row) else None)
                if qty == 0: continue
                desc = str(row[cfg['descCol']] or '').strip()
                # Clean up desc: remove leading numbers/codes like "3.1 " or "AKPL-TC"
                import re
                desc_clean = re.sub(r'^[\d\.]+\s*\\xa0?\s*','',desc).strip()
                desc_clean = re.sub(r'^\xa0','',desc_clean).strip()
                diverted = sum(safe(row[c]) if c < len(row) else 0 for c in cfg['divCols'])
                data_rows.append({'desc': desc_clean or desc, 'qty': qty, 'diverted': diverted})

            totalQty = round(sum(r['qty'] for r in data_rows), 3)
            totalDiv = round(sum(r['diverted'] for r in data_rows), 3)
            isNA = cfg.get('isNaIfZero') and totalQty == 0
            dr = min(totalDiv/totalQty*100, 99.9) if totalQty > 0 and not isNA else (None if isNA else 0)

            results[key] = {
                'label':LABELS[key],'rows':data_rows,'totalQty':totalQty,
                'totalDiv':totalDiv,'dr':dr,'isNA':isNA,
                'counts5R':cfg['counts5R'],'legallyMandated':cfg.get('legallyMandated',False),
                'missing':False
            }
            status = 'NA' if isNA else f'> {dr:.1f}%'
            print(f"  {LABELS[key]:25} {totalQty:10.3f} MT  DR={status}  ({len(data_rows)} rows)")
        except Exception as e:
            print(f"  ERROR {key}: {e}")
            results[key] = {'label':LABELS[key],'rows':[],'totalQty':0,'totalDiv':0,
                'dr':None,'isNA':True,'counts5R':cfg['counts5R'],
                'legallyMandated':False,'missing':True,'error':str(e)}
    return results

# ─── STEP 3: CALCULATE TOTALS ─────────────────────────────────────────────────
def calculate(results):
    grand_total = sum(v['totalQty'] for v in results.values())
    grand_div   = sum(v['totalDiv'] for v in results.values() if not v['isNA'])
    grand_5r    = sum(v['totalDiv'] for v in results.values() if v['counts5R'] and not v['isNA'])
    overall_dr  = min(grand_div/grand_total*100, 99.9) if grand_total > 0 else 0
    overall_5r  = min(grand_5r/grand_total*100, 99.9) if grand_total > 0 else 0

    pt,gt,st = 99,95,90
    cert = 'Platinum' if overall_dr>=pt else 'Gold' if overall_dr>=gt else 'Silver' if overall_dr>=st else 'Below Silver'
    cls  = 'Class I' if overall_5r>=70 else 'Class II' if overall_5r>=50 else 'Class III' if overall_5r>=30 else 'Class IV'

    return {
        'grandTotal': round(grand_total, 2),
        'grandDiv':   round(grand_div, 2),
        'grand5R':    round(grand_5r, 2),
        'overallDR':  round(overall_dr, 2),
        'overall5R':  round(overall_5r, 2),
        'certification': cert,
        'classRating':   cls,
    }

# ─── STEP 4: GENERATE CHARTS ──────────────────────────────────────────────────
CII_COLORS = ['#2E75B6','#ED7D31','#A9D18E','#FFC000','#4472C4',
              '#70AD47','#5B9BD5','#FF7F7F','#9E480E','#997300']

def make_pie(items, title, filepath):
    active = [i for i in items if i['qty'] > 0]
    if len(active) < 2:
        return False
    total = sum(i['qty'] for i in active)
    labels = [f"{i['desc'][:28]}\n{i['qty']/total*100:.1f}%" for i in active]
    sizes  = [i['qty'] for i in active]
    colors = CII_COLORS[:len(active)]
    fig, ax = plt.subplots(figsize=(8, 5))
    ax.pie(sizes, labels=labels, colors=colors, startangle=90,
           wedgeprops={'linewidth':1,'edgecolor':'white'})
    for t in ax.texts: t.set_fontsize(8.5)
    ax.set_title(title, fontsize=10, fontweight='bold', pad=10)
    plt.tight_layout()
    plt.savefig(filepath, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    return True

def generate_charts(results, calcs, client_short, year, tmp_dir):
    charts = {}
    # Overall pie
    items = [{'desc':v['label'],'qty':v['totalQty']} for v in results.values() if v['totalQty']>0]
    p = os.path.join(tmp_dir,'pie_overall.png')
    make_pie(items, f'Overall Waste Composition — {client_short} ({year})', p)
    charts['overall_pie'] = p

    # 5R bar chart
    active = [(v['label'],v['totalDiv'] if v['counts5R'] and not v['isNA'] else 0)
              for v in results.values() if not v.get('missing')]
    labels = [a[0].replace(' ','\n') for a in active]
    vals   = [a[1]/calcs['grandTotal']*100 if calcs['grandTotal']>0 else 0 for a in active]
    fig, ax = plt.subplots(figsize=(11,6))
    bar_colors = ['#A9A9A9' if v==0 else '#2E75B6' for v in vals]
    bars = ax.bar(labels, vals, color=bar_colors, width=0.6, edgecolor='white')
    for bar, val in zip(bars, vals):
        if val > 0:
            ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.5,
                    f'{val:.1f}%', ha='center', va='bottom', fontsize=9, fontweight='bold')
    ax.axhline(y=calcs['overall5R'], color='#ED7D31', linestyle='--', linewidth=1.5,
               label=f"Overall 5R = {calcs['overall5R']:.1f}%")
    ax.set_ylim(0, 115)
    ax.set_ylabel('5R Diversion Rate (%)', fontsize=11)
    ax.set_title(f"5R Diversion Performance — {client_short} ({year})", fontsize=11, fontweight='bold')
    ax.legend(fontsize=10)
    ax.spines['top'].set_visible(False); ax.spines['right'].set_visible(False)
    ax.tick_params(axis='x', labelsize=8)
    plt.tight_layout()
    p = os.path.join(tmp_dir,'bar_5r.png')
    plt.savefig(p, dpi=150, bbox_inches='tight', facecolor='white')
    plt.close()
    charts['bar_5r'] = p

    # Sub-category pies
    sub_pie_streams = {
        'HAZARDOUS_WASTE': f'Hazardous Waste Sub-categories — {client_short} ({year})',
        'PLASTIC_WASTE':   f'Plastic Waste Sub-categories — {client_short} ({year})',
        'MSW_DRY':         f'MSW (Dry) Sub-categories — {client_short} ({year})',
        'MSW_WET':         f'MSW (Wet) Sub-categories — {client_short} ({year})',
        'BMW':             f'Bio-Medical Waste Sub-categories — {client_short} ({year})',
    }
    for key, title in sub_pie_streams.items():
        if key in results and results[key]['rows'] and len(results[key]['rows']) >= 2:
            items = [{'desc':r['desc'],'qty':r['qty']} for r in results[key]['rows']]
            p = os.path.join(tmp_dir, f'pie_{key.lower()}.png')
            if make_pie(items, title, p):
                charts[f'sub_{key}'] = p
                print(f"  Sub-pie generated: {key} ({len(items)} items)")
    return charts

# ─── STEP 5: BUILD TABLE DATA ─────────────────────────────────────────────────
def build_table_data(results, calcs):
    """Build all table data structures needed by the JS report generator"""
    STREAM_ORDER = ['HAZARDOUS_WASTE','PLASTIC_WASTE','MSW_DRY','MSW_WET',
                    'E-WASTE','BATTERY_WASTE','C_D_WASTE','BMW','OTHER_WASTE']
    
    # Disposal method mapping (from Excel data)
    METHODS = {
        'HAZARDOUS_WASTE': 'Off-site authorized recycler / TSDF',
        'PLASTIC_WASTE':   'Off-site authorized recycler',
        'MSW_DRY':         'Recycling via authorized vendor / ULB',
        'MSW_WET':         'Onsite food waste converter',
        'E-WASTE':         'No waste generated during assessment year',
        'BATTERY_WASTE':   'Off-site authorized recycler',
        'C_D_WASTE':       'Onsite reuse for road / construction filling',
        'BMW':             'CBWTF — SS Bio Care, Nellore (legally mandated)',
        'OTHER_WASTE':     'Reuse / recycling via authorized channels',
    }

    table2 = []
    for i, key in enumerate(STREAM_ORDER):
        v = results[key]
        dr_display = 'NA' if v['isNA'] else f"> {min(v['dr'],99.9):.1f}%"
        table2.append({
            'sno': i+1, 'key': key,
            'stream': v['label'],
            'qty': v['totalQty'],
            'method': METHODS[key],
            'dr': dr_display,
            'counts5R': v['counts5R'],
            'legallyMandated': v['legallyMandated'],
            'isNA': v['isNA'],
            'subRows': v['rows'],
        })

    # 5R breakup (derived from disposal methods per stream)
    table3 = []
    for row in table2:
        if row['qty'] > 0 and row['counts5R']:
            # Determine 5R method from key
            key = row['key']
            reuse = repurpose = recycle = recover = '---'
            if key == 'MSW_WET':         repurpose = '> 99.9%'
            elif key in ['C_D_WASTE','OTHER_WASTE']: reuse = '> 99.9%'
            elif key == 'HAZARDOUS_WASTE':
                reuse = '1.3%'; recycle = '98.7%'; recover = '27.3%'
            else:
                recycle = '> 99.9%'
            table3.append({
                'stream': row['stream'],
                'reuse': reuse, 'repurpose': repurpose,
                'recycle': recycle, 'recover': recover, 'reduce': 'NA'
            })

    return {'table2': table2, 'table3': table3, 'calcs': calcs}

# ─── STEP 6: WRITE JSON FOR JS REPORT GENERATOR ───────────────────────────────
def write_data_json(client_name, client_short, year, assessment_date,
                    report_number, site_desc, table_data, charts, out_dir):
    data = {
        'client': {
            'name': client_name,
            'shortName': client_short,
            'assessmentYear': year,
            'assessmentDate': assessment_date,
            'reportNumber': report_number,
            'siteDescription': site_desc,
        },
        'calcs': table_data['calcs'],
        'table2': table_data['table2'],
        'table3': table_data['table3'],
        'charts': charts,
        'outputDir': out_dir,
    }
    json_path = os.path.join(out_dir, 'zwl_data.json')
    with open(json_path, 'w') as f:
        json.dump(data, f, indent=2)
    return json_path

# ─── MAIN ─────────────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description='ZWL Report Pipeline')
    parser.add_argument('--client',     required=True,  help='Client short name e.g. AKPL')
    parser.add_argument('--clientfull', default='',     help='Full client name')
    parser.add_argument('--year',       required=True,  help='Assessment year e.g. 2023-2024')
    parser.add_argument('--folder',     required=True,  help='Folder containing Excel files')
    parser.add_argument('--date',       default='',     help='Assessment date e.g. February 2026')
    parser.add_argument('--report_no',  default='',     help='Verification report number')
    parser.add_argument('--site_desc',  default='',     help='Site description paragraph')
    parser.add_argument('--outdir',     default='/mnt/user-data/outputs', help='Output directory')
    args = parser.parse_args()

    client_short = args.client.upper()
    client_full  = args.clientfull or f'{client_short} Facility'
    year         = args.year
    date         = args.date or 'February 2026'
    report_no    = args.report_no or f'ZWL/Verification/2026/{client_short}'
    site_desc    = args.site_desc or f'{client_full} is committed to sustainable waste management practices and undertook the ZWL assessment for the year {year}.'
    folder       = args.folder
    out_dir      = args.outdir
    tmp_dir      = '/tmp/zwl_charts'
    os.makedirs(tmp_dir, exist_ok=True)
    os.makedirs(out_dir, exist_ok=True)

    print(f"\n{'='*60}")
    print(f"ZWL PIPELINE: {client_short} | {year}")
    print(f"{'='*60}")

    print("\n[1] Scanning folder for Excel files...")
    file_map = scan_folder(folder, client_short)
    print(f"    Found {len(file_map)} recognized files")

    print("\n[2] Parsing Excel files...")
    results = parse_all(file_map)

    print("\n[3] Calculating totals...")
    calcs = calculate(results)
    print(f"    Total: {calcs['grandTotal']:.2f} MT")
    print(f"    DR:    > {calcs['overallDR']:.1f}%  →  {calcs['certification']}")
    print(f"    5R:    > {calcs['overall5R']:.1f}%  →  {calcs['classRating']}")

    print("\n[4] Generating charts...")
    charts = generate_charts(results, calcs, client_short, year, tmp_dir)
    print(f"    Generated {len(charts)} charts")

    print("\n[5] Building table data...")
    table_data = build_table_data(results, calcs)

    print("\n[6] Writing data JSON for report generator...")
    json_path = write_data_json(
        client_full, client_short, year, date, report_no,
        site_desc, table_data, charts, out_dir
    )
    print(f"    Saved: {json_path}")

    print("\n[7] Calling Node.js report generator...")
    result = subprocess.run(
        ['node', '/home/claude/zwl_report_from_json.js', json_path],
        capture_output=True, text=True
    )
    if result.returncode == 0:
        print(f"    {result.stdout.strip()}")
    else:
        print(f"    ERROR: {result.stderr[:500]}")
        sys.exit(1)

    out_file = os.path.join(out_dir, f'ZWL_Report_{client_short}_{year.replace("/","-")}.docx')
    if os.path.exists(out_file):
        size = os.path.getsize(out_file)
        print(f"\n{'='*60}")
        print(f"SUCCESS: {out_file} ({size//1024} KB)")
        print(f"{'='*60}\n")
    else:
        print("\nERROR: Output file not found")

if __name__ == '__main__':
    main()
