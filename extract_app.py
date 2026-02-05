import os
import sys
import re
import csv
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from lookup import CITY_MAP  # companion module with city-to-Region/State lookup

# ───── Bundle-root detection ─────
if getattr(sys, 'frozen', False):
    BUNDLE_ROOT = sys._MEIPASS
else:
    BUNDLE_ROOT = os.path.dirname(os.path.abspath(__file__))

ICON_PATH = os.path.join(BUNDLE_ROOT, 'app_icon.ico')

FIELDNAMES = [
    'StateAbbreviation',
    'StateFullName',
    'RegionState',
    'City', 'District', 'Author',
    'Date', 'Batch', 'Transcription'
]

DATE_RE = re.compile(r'^(?:[A-Za-z]+,\s*)?[A-Za-z]+ \d{1,2},(?:\s*\d{4})?')

CANADIAN_PROVINCES = {
    'AB', 'BC', 'MB', 'NB', 'NL', 'NS', 'ON', 'ONT', 'PE', 'QC', 'SK',
    'NT', 'NU', 'YT'
}

LATIN_COUNTRIES = {
    'AR', 'BO', 'BR', 'CL', 'CO', 'CR', 'CU', 'DO', 'EC', 'SV', 'GT',
    'HN', 'MX', 'NI', 'PA', 'PY', 'PE', 'UY', 'VE', 'HT'
}

def show_help():
    help_text = (
        "📄 DOCX → CSV Extractor Help\n\n"
        "Usage Steps:\n"
        "1) Select the folder containing your Word (.docx) files.\n"
        "2) Select an output folder where results.csv & summary.txt will be saved.\n"
        "3) Click 'Extract' to process all files.\n\n"
        "Outputs:\n"
        "- results.csv: Extracted data sorted by StateAbbreviation and City.\n"
        "- summary.txt: Summary of processed files and any unmatched cities.\n\n"
        "For more info, refer to the README or contact support."
    )
    messagebox.showinfo("Help", help_text)

def extract_from_docx(path):
    doc = Document(path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    if len(paras) < 2:
        raise ValueError(f"{os.path.basename(path)}: too few paragraphs")

    raw_city = paras[0]
    key_city = raw_city.split(',', 1)[0].strip().lower()
    date_idx = next((i for i, txt in enumerate(paras[1:6], 1) if DATE_RE.match(txt)), None)

    if date_idx is None:
        date_, author, district = '', paras[1] if len(paras) > 1 else '', ''
        transcription = "\n".join(paras[2:])
    else:
        date_ = paras[date_idx]
        author = paras[date_idx - 1] if date_idx - 1 >= 1 else ''
        district = paras[date_idx - 2] if date_idx - 2 >= 1 else ''
        transcription = "\n".join(paras[date_idx + 1:])

    batch = os.path.splitext(os.path.basename(path))[0]
    return raw_city, key_city, district, author, date_, batch, transcription

def do_extract(src_folder, out_folder):
    os.makedirs(out_folder, exist_ok=True)
    csv_path = os.path.join(out_folder, 'results.csv')
    summary_path = os.path.join(out_folder, 'summary.txt')

    success = fail = 0
    unmatched_cities = set()
    all_rows = []

    for fname in os.listdir(src_folder):
        if not fname.lower().endswith('.docx'):
            continue
        full_path = os.path.join(src_folder, fname)
        try:
            raw_city, key_city, district, author, date_, batch, transcription = extract_from_docx(full_path)
            lookup = CITY_MAP.get(key_city, {})
            region = lookup.get('Region', '')
            state = lookup.get('State', 'No Match Found')

            if ',' in raw_city:
                state_abbrev = raw_city.split(',', 1)[1].strip()
            else:
                state_abbrev = ''

            region_state = f"{region}, {state}" if region else state

            if state == 'No Match Found':
                unmatched_cities.add(raw_city)

            all_rows.append({
                'StateAbbreviation': state_abbrev,
                'StateFullName': state,
                'RegionState': region_state,
                'City': raw_city,
                'District': district,
                'Author': author,
                'Date': date_,
                'Batch': batch,
                'Transcription': transcription
            })
            success += 1
        except Exception:
            fail += 1

    def sort_key(r):
        state = r['StateAbbreviation'].upper()
        if state in CANADIAN_PROVINCES:
            tier = 1
        elif state in LATIN_COUNTRIES:
            tier = 2
        elif re.match(r'^[A-Z]{2,3}$', state):  # likely US
            tier = 0
        else:
            tier = 3
        return (tier, state, r['City'])

    all_rows.sort(key=sort_key)

    with open(csv_path, 'w', newline='', encoding='utf-8-sig') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=FIELDNAMES)
        writer.writeheader()
        writer.writerows(all_rows)

    with open(summary_path, 'w', encoding='utf-8') as summaryfile:
        summaryfile.write(f"Processed: {success}\nFailed:    {fail}\n\n")
        if unmatched_cities:
            summaryfile.write("Cities with no match found:\n")
            for city in sorted(unmatched_cities):
                summaryfile.write(f"- {city}\n")
        else:
            summaryfile.write("All cities matched successfully.\n")

    messagebox.showinfo(
        "Done",
        f"✅ Processed: {success}\n❌ Failed:    {fail}\n\n"
        f"Results → {csv_path}\nSummary → {summary_path}"
    )

def browse(label, key):
    folder = filedialog.askdirectory(title='Select folder')
    if folder:
        label.config(text=folder)
        label.master.selected[key] = folder

def on_extract(root, src_label, out_label):
    src = root.selected['src']
    out = root.selected['out']
    if not src or not out:
        messagebox.showwarning('Missing folders', 'Please choose both Source and Output folders.')
        return
    root.destroy()
    do_extract(src, out)

def build_gui():
    root = tk.Tk()
    root.title("DOCX → CSV Extractor")
    root.resizable(False, False)
    padding = 5

    try:
        root.iconbitmap(ICON_PATH)
    except Exception:
        pass

    menubar = tk.Menu(root)
    help_menu = tk.Menu(menubar, tearoff=0)
    help_menu.add_command(label='Help', command=show_help)
    menubar.add_cascade(label='?', menu=help_menu)
    root.config(menu=menubar)

    desc = tk.Label(
        root,
        text=(
            "📄 Welcome to the DOCX → CSV Extractor!\n\n"
            "1) Select the folder containing your Word (.docx) files.\n"
            "2) Select an output folder where results.csv & summary.txt will be saved.\n"
            "3) Click Extract and watch the magic happen 😊"
        ),
        justify='left',
        wraplength=450
    )
    desc.grid(row=0, column=0, columnspan=3, padx=padding, pady=(padding, 15), sticky='w')

    tk.Label(root, text='Source Folder:').grid(row=1, column=0, sticky='e', padx=padding, pady=padding)
    src_label = tk.Label(root, text='(none)', width=40, relief='sunken', anchor='w')
    src_label.grid(row=1, column=1, padx=padding, pady=padding)
    tk.Button(root, text='Browse…', command=lambda: browse(src_label, 'src')).grid(row=1, column=2, padx=padding, pady=padding)

    tk.Label(root, text='Output Folder:').grid(row=2, column=0, sticky='e', padx=padding, pady=padding)
    out_label = tk.Label(root, text='(none)', width=40, relief='sunken', anchor='w')
    out_label.grid(row=2, column=1, padx=padding, pady=padding)
    tk.Button(root, text='Browse…', command=lambda: browse(out_label, 'out')).grid(row=2, column=2, padx=padding, pady=padding)

    button_frame = tk.Frame(root)
    button_frame.grid(row=3, column=0, columnspan=3, pady=(0, padding))
    tk.Button(button_frame, text='Extract', width=12, command=lambda: on_extract(root, src_label, out_label)).pack(side='left', padx=padding)
    tk.Button(button_frame, text='Cancel',  width=12, command=root.destroy).pack(side='left', padx=padding)

    root.selected = {'src': None, 'out': None}
    root.mainloop()

if __name__ == '__main__':
    build_gui()
