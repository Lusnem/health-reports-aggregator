# -*- coding: utf-8 -*-
"""
HealthReports Aggregator V5.9.13 experimental
Փուլային ներմուծում՝ մարզ առ մարզ։
- Կարդում է միայն .xlsx և .xls ֆայլեր
- Անտեսում է Excel-ի ժամանակավոր ~$ ֆայլերը
- Ամեն ներմուծում գրանցվում է output/imported_files_registry.json-ում
- Կարելի է նույն output պանակով հերթով ներմուծել մարզերը, հետո ստանալ ամփոփները ներմուծված մարզերից

Պահանջվում է Python + openpyxl։ .xls կարդալու համար ցանկալի է xlrd։ START .bat-ը փորձում է տեղադրել երկուսն էլ։
"""
import re
import json
import threading
import traceback
import warnings
import os
import io
import tempfile
from zipfile import BadZipFile
from pathlib import Path
from datetime import datetime
from collections import defaultdict

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

warnings.filterwarnings("ignore", message=".*Conditional Formatting.*")
warnings.filterwarnings("ignore", message=".*conditional formatting.*")
warnings.filterwarnings("ignore", message=".*Data Validation extension.*")

try:
    import xlrd  # for old .xls value reading
except Exception:
    xlrd = None

try:
    import msoffcrypto  # for encrypted Office files
except Exception:
    msoffcrypto = None

# Կոդերի աղյուսակը չպետք է գուշակի հին սխալ տարբերակով։
# Քո նշած կանոններից՝ 1=Արագածոտն, 5=Երևան, 11=Տավուշ, 18=Երևան։
# Մնացածների համար, եթե կա մարզի պանակի անուն, վերցնում ենք պանակից։
REGION_CODES = {
    1: "Արագածոտն",
    5: "Երևան",
    11: "Տավուշ",
    18: "Երևան",
}
REGION_NAME_TO_CODE = {
    "Արագածոտն": 1,
    "Արարատ": 2,
    "Արմավիր": 3,
    "Գեղարքունիք": 4,
    "Երևան": 18,
    "Երեւան": 18,
    "Լոռի": 6,
    "Կոտայք": 7,
    "Շիրակ": 8,
    "Սյունիք": 9,
    "Վայոց ձոր": 10,
    "Տավուշ": 11,
}
SKIP_SHEET_NAMES = {"Title", "Տիտղոս", "Titul", "Տիտղոսաթերթ"}
VALID_EXTENSIONS = {".xls", ".xlsx"}
OUTPUT_PARTS = {"HealthReports_OUTPUT", "ՀՀ ամփոփ", "Մարզային ամփոփներ", "Բազային աղյուսակներ", "Մարզեր_ստուգման_աղյուսակ"}
REGISTRY_NAME = "imported_files_registry.json"
ERRORS_NAME = "Import_Errors.xlsx"
WARNINGS_NAME = "Warnings.xlsx"
ERRORS = []
WARNINGS = []
CONVERTED_XLS_CACHE = {}


def safe_name(s: str) -> str:
    s = str(s).strip()
    s = re.sub(r'[<>:"/\\|?*]+', '_', s)
    s = re.sub(r'\s+', ' ', s)
    return s[:120] or "output"


def normalize_path(p):
    try:
        return str(Path(p).resolve())
    except Exception:
        return str(p)


def clean_prefixes(name: str) -> str:
    """Ֆայլի անվան սկզբից հանում է տեխնիկական բառերը/նշանները։
    Օրինակ՝ new, nor, նոր, դատ, դատ., դատ․, դատարկ, +, ++։
    """
    name = str(name).strip()
    patterns = [
        r'^\s*\++\s*',
        r'^\s*(new|nor|նոր)\s+',
        r'^\s*(դատարկ|դատ\.?|դատ․)\s+',
    ]
    changed = True
    while changed:
        changed = False
        for pat in patterns:
            new_name = re.sub(pat, '', name, flags=re.IGNORECASE).strip()
            if new_name != name:
                name = new_name
                changed = True
    return name.strip()


def detect_region_name_from_folders(path: Path):
    """Մարզի անունը վերցնում ենք պանակից, եթե կոդի mapping-ը բավարար չէ։
    Երևանը կարող է լինել 5 կամ 18 կոդերով, իսկ 11-ը Տավուշ է։
    """
    known = [
        "Արագածոտն", "Արարատ", "Արմավիր", "Գեղարքունիք", "Լոռի",
        "Կոտայք", "Շիրակ", "Սյունիք", "Վայոց ձոր", "Տավուշ", "Երևան", "Երեւան"
    ]
    for part in [x.name.strip() for x in path.parents]:
        for rn in known:
            if rn and rn in part:
                return "Երևան" if rn == "Երեւան" else rn
    return "Չճանաչված մարզ"


def detect_form_from_path(path: Path, clean_name: str):
    # Ձևի համարը՝ նախ ֆայլի անունից, հետո մինչև 6 parent folder-ից
    candidates = [clean_name] + [p.name for p in list(path.parents)[:8]]
    for part in candidates:
        m = re.search(r'(?:ձև\s*)?(?:N|№)?\s*[–—-]?\s*(\d+[ա-ֆԱ-Ֆ]?)', part, re.IGNORECASE)
        # Բայց պարզապես ցանկացած թիվ չվերցնենք․ պետք է լինի Ձև/N/№ կամ folder-ը սկսվի «Ձև»-ով
        m2 = re.search(r'(?:Ձև\s*)?(?:N|№)\s*[–—-]?\s*(\d+[ա-ֆԱ-Ֆ]?)', part, re.IGNORECASE)
        if m2:
            return m2.group(1)
        m3 = re.search(r'ձև\s*№?\s*(\d+[ա-ֆԱ-Ֆ]?)', part, re.IGNORECASE)
        if m3:
            return m3.group(1)
    return None


def to_code(v):
    """Excel-ից կամ ֆայլի անունից կոդը դարձնում է մաքուր string առանց .0-ի։"""
    if v is None:
        return ""
    s = str(v).strip()
    if not s:
        return ""
    # Excel numeric 81257.0 -> 81257
    try:
        f = float(s.replace(",", "."))
        if abs(f - round(f)) < 1e-9:
            return str(int(round(f)))
    except Exception:
        pass
    m = re.search(r'\d+', s)
    return m.group(0) if m else ""


def load_hospital_reference(ref_path: str, log=None):
    """Կարդում է տեղեկատու Excel-ը։ Սպասվող սյունակներ՝ B=Marz_Code, C=Marz_Name, D=Hospital_Code, E=Hospital_Name։"""
    ref = {}
    if not ref_path:
        return ref
    p = Path(ref_path)
    if not p.exists():
        raise RuntimeError(f"Հիմնարկների տեղեկատու ֆայլը չի գտնվել՝ {ref_path}")
    wb = load_workbook(p, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        for r in ws.iter_rows(min_row=1, values_only=True):
            # B,C,D,E -> index 1,2,3,4
            if len(r) < 5:
                continue
            marz_code = to_code(r[1])
            marz_name = str(r[2]).strip() if r[2] is not None else ""
            hosp_code = to_code(r[3])
            hosp_name = str(r[4]).strip() if r[4] is not None else ""
            if not hosp_code or not hosp_name:
                continue
            # skip likely header rows
            if not hosp_code.isdigit():
                continue
            ref[hosp_code] = {
                "region_code": int(marz_code) if marz_code.isdigit() else None,
                "region_name": marz_name,
                "org_code": hosp_code,
                "org_name": hosp_name,
            }
    finally:
        wb.close()
    if log:
        log(f"Հիմնարկների տեղեկատուից կարդացվեց {len(ref)} հիմնարկ։")
    return ref


def extract_file_codes_and_name(name: str):
    """Վերադարձնում է file_region_code, hospital_code, rest_name.
    Թույլ է տալիս՝
      11, 81257, Անուն
      11 81257 Անուն
      81254 N–3  (միայն հիմնարկի կոդ՝ եթե տեղեկատու կա)
    """
    # մինչև N/Ձև մասը գտնվող հատվածը կօգտագործենք անունի համար
    form_split = re.split(r'(?:_?\s*Ձև\s*№?|_?\s*Ձև\s*N|_?\s*(?:N|№)\s*[–—-]?\s*\d+|__uploads|_uploads)', name, maxsplit=1, flags=re.IGNORECASE)
    before_form = form_split[0].strip(' ,_-') if form_split else name

    # սկզբի մեկ կամ երկու թվեր՝ բաժանված comma/space-ով
    m2 = re.match(r'^\s*(\d+)\s*(?:,|\.|\s)\s*(\d+)\s*(?:,|\.|\s)?\s*(.*)$', before_form)
    if m2:
        first, second, rest = m2.group(1), m2.group(2), m2.group(3).strip(' ,_-')
        return first, second, rest

    m1 = re.match(r'^\s*(\d+)\s*(?:,|\.|\s)?\s*(.*)$', before_form)
    if m1:
        return None, m1.group(1), m1.group(2).strip(' ,_-')
    return None, None, before_form.strip(' ,_-')

def parse_filename(path: Path, hospital_ref=None, use_folder_region_if_missing=True):
    """V5 parser՝ տեղեկատուով։
    Եթե hospital_ref կա, հիմնական բանալին Hospital_Code-ն է․ մարզը և հիմնարկի անվանումը վերցնում ենք տեղեկատուից։
    Եթե անվանումը ֆայլի մեջ չկա՝ Warning, բայց ֆայլը մասնակցում է հաշվարկին։
    """
    hospital_ref = hospital_ref or {}
    original_name = path.stem
    name = clean_prefixes(original_name)
    warnings_list = []
    if name != original_name.strip():
        warnings_list.append("Ֆայլի սկզբի տեխնիկական նախածանցը մաքրվել է")

    form_no = detect_form_from_path(path, name)
    if not form_no:
        raise ValueError("Ձևի համարը չճանաչվեց")

    file_region_code, org_code, file_org_name = extract_file_codes_and_name(name)
    org_code = to_code(org_code)
    file_region_code_clean = to_code(file_region_code)

    if not org_code:
        raise ValueError("Հիմնարկի կոդը չի գտնվել")

    # Եթե տեղեկատու ունենք՝ դրան ենք վստահում։ Եթե մարզի կոդը ֆայլում չկա, դա Warning է, բայց ֆայլը մասնակցում է հաշվարկին։
    if hospital_ref:
        if org_code in hospital_ref:
            ref = hospital_ref[org_code]
            region_code = ref.get("region_code")
            region_name = ref.get("region_name") or detect_region_name_from_folders(path)
            org_name = ref.get("org_name") or file_org_name or "Անհայտ"
            if not file_org_name:
                warnings_list.append("Հիմնարկի անվանումը ֆայլի անունում բացակայում է․ լրացվել է տեղեկատուից")
            elif org_name and file_org_name and org_name.strip(' «»') != file_org_name.strip(' «»'):
                warnings_list.append("Հիմնարկի անվանումը ֆայլում տարբերվում է տեղեկատուից․ օգտագործվել է տեղեկատուինը")
            if not file_region_code_clean:
                warnings_list.append("Մարզի կոդը ֆայլի անունում բացակայում է․ լրացվել է տեղեկատուից")
            elif region_code is not None and str(region_code) != str(file_region_code_clean):
                warnings_list.append(f"Ֆայլի մարզի կոդը ({file_region_code_clean}) տարբերվում է տեղեկատուից ({region_code})․ օգտագործվել է տեղեկատուինը")
        else:
            # Եթե կոդը տեղեկատուում չկա, բայց կարգավորումով թույլատրված է՝ մարզը վերցնենք պանակից և թողնենք Warning։
            if not use_folder_region_if_missing:
                raise ValueError(f"Հիմնարկի կոդը տեղեկատուում չկա՝ {org_code}")
            folder_region = detect_region_name_from_folders(path)
            if folder_region == "Չճանաչված մարզ":
                raise ValueError(f"Հիմնարկի կոդը տեղեկատուում չկա և պանակից մարզը չճանաչվեց՝ {org_code}")
            region_name = folder_region
            # Եթե ֆայլում մարզի կոդ չկա՝ լրացնում ենք պանակի մարզի անունից։
            region_code = int(file_region_code_clean) if str(file_region_code_clean).isdigit() else REGION_NAME_TO_CODE.get(region_name)
            org_name = file_org_name.strip(' «»') or "Անհայտ"
            warnings_list.append(f"Հիմնարկի կոդը տեղեկատուում չկա ({org_code})․ մարզը վերցվել է պանակից")
            if not file_org_name:
                warnings_list.append("Հիմնարկի անվանումը ֆայլի անունում բացակայում է")
            if not file_region_code_clean:
                warnings_list.append("Մարզի կոդը ֆայլի անունում բացակայում է")
    else:
        folder_region = detect_region_name_from_folders(path)
        if not file_region_code_clean:
            if use_folder_region_if_missing and folder_region != "Չճանաչված մարզ":
                region_name = folder_region
                region_code = REGION_NAME_TO_CODE.get(region_name)
                warnings_list.append("Մարզի կոդը ֆայլի անունում բացակայում է․ լրացվել է պանակի անունից")
            else:
                raise ValueError("Մարզի կոդը չի գտնվել")
        else:
            region_code = int(file_region_code_clean)
            mapped_region = REGION_CODES.get(region_code)
            region_name = mapped_region or folder_region
            if region_name == "Չճանաչված մարզ":
                warnings_list.append("Մարզի անունը չճանաչվեց պանակից կամ կոդից")
                region_name = f"Մարզ {region_code}"
            elif mapped_region and folder_region != "Չճանաչված մարզ" and mapped_region != folder_region:
                warnings_list.append(f"Մարզի կոդը ասում է '{mapped_region}', պանակը՝ '{folder_region}'")
                region_name = mapped_region

        org_name = file_org_name.strip(' «»')
        if not org_name:
            warnings_list.append("Հիմնարկի անվանումը բացակայում է")
            org_name = "Անհայտ"

    return {
        "path": normalize_path(path),
        "region_code": region_code,
        "region_name": region_name,
        "org_code": str(org_code),
        "org_name": org_name,
        "form_no": str(form_no),
        "ext": path.suffix.lower(),
        "file_name": path.name,
        "clean_name": name,
        "warnings": warnings_list,
        "imported_at": datetime.now().isoformat(timespec="seconds"),
    }




def decrypt_office_to_bytes(p: Path, password: str):
    """Վերադարձնում է գաղտնագրված Office ֆայլի բացված bytes-ը։"""
    if not password:
        raise RuntimeError("Ֆայլը գաղտնագրված է, բայց գաղտնաբառ չի տրվել")
    if msoffcrypto is None:
        raise RuntimeError("Գաղտնագրված ֆայլերի համար պետք է msoffcrypto-tool գրադարանը")
    bio = io.BytesIO()
    with open(p, "rb") as f:
        office = msoffcrypto.OfficeFile(f)
        office.load_key(password=password)
        office.decrypt(bio)
    bio.seek(0)
    return bio


def load_workbook_maybe_encrypted(p: Path, password: str = "", **kwargs):
    try:
        return load_workbook(p, **kwargs)
    except Exception as e:
        msg = str(e)
        if password:
            try:
                bio = decrypt_office_to_bytes(p, password)
                return load_workbook(bio, **kwargs)
            except Exception as e2:
                raise RuntimeError(f"Excel-ը գաղտնագրված է կամ չի բացվում տրված գաղտնաբառով: {e2}") from e
        raise



def convert_xls_to_xlsx_with_excel(p: Path):
    """Փորձում է հին .xls ֆայլը փոխարկել ժամանակավոր .xlsx-ի Microsoft Excel-ի միջոցով։
    Օգտակար է այն դեպքերում, երբ xlrd-ը սխալմամբ տալիս է 'Workbook is encrypted',
    բայց Excel/LibreOffice-ը ֆայլը բացում է։
    """
    p = Path(p)
    key = str(p.resolve())
    if key in CONVERTED_XLS_CACHE and Path(CONVERTED_XLS_CACHE[key]).exists():
        return Path(CONVERTED_XLS_CACHE[key])

    try:
        import win32com.client  # pywin32
    except Exception as e:
        raise RuntimeError("Հին .xls ֆայլը xlrd-ով չկարդացվեց, իսկ Excel-ով փոխարկելու համար pywin32 գրադարանը չկա") from e

    out_dir = Path(tempfile.gettempdir()) / "health_reports_xls_converted"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / (safe_name(p.stem) + ".xlsx")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        # Password դատարկ՝ եթե իրական password չկա, բայց xlrd-ը սխալմամբ encrypted է համարել
        wb = excel.Workbooks.Open(str(p.resolve()), False, True, None, "")
        # 51 = xlOpenXMLWorkbook (.xlsx)
        wb.SaveAs(str(out_path), FileFormat=51)
        wb.Close(False)
        excel.Quit()
        CONVERTED_XLS_CACHE[key] = str(out_path)
        return out_path
    except Exception as e:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass
        raise RuntimeError(f".xls ֆայլը չհաջողվեց ավտոմատ փոխարկել .xlsx-ի: {e}") from e


def open_xls_book_maybe_encrypted(p: Path, password: str = "", on_demand=True):
    if xlrd is None:
        raise RuntimeError(".xls կարդալու համար xlrd գրադարանը չկա")
    try:
        return xlrd.open_workbook(str(p), on_demand=on_demand)
    except Exception as e:
        msg = str(e)
        # Որոշ հին .xls ֆայլեր xlrd-ը սխալմամբ 'Workbook is encrypted' է տալիս,
        # բայց Excel-ը բացում է առանց password-ի։ Այդ դեպքում փորձում ենք Excel-ով փոխարկել xlsx։
        if "encrypted" in msg.lower() or "password" in msg.lower():
            try:
                converted = convert_xls_to_xlsx_with_excel(p)
                raise RuntimeError(f"XLS_CONVERTED_TO_XLSX::{converted}") from e
            except RuntimeError as conv_e:
                if str(conv_e).startswith("XLS_CONVERTED_TO_XLSX::"):
                    raise
                if password:
                    try:
                        bio = decrypt_office_to_bytes(p, password)
                        return xlrd.open_workbook(file_contents=bio.getvalue(), on_demand=on_demand)
                    except Exception as e2:
                        raise RuntimeError(f"Excel-ը գաղտնագրված է կամ չի բացվում տրված գաղտնաբառով: {e2}") from e
                raise conv_e
        if password:
            try:
                bio = decrypt_office_to_bytes(p, password)
                return xlrd.open_workbook(file_contents=bio.getvalue(), on_demand=on_demand)
            except Exception as e2:
                raise RuntimeError(f"Excel-ը գաղտնագրված է կամ չի բացվում տրված գաղտնաբառով: {e2}") from e
        raise


def open_excel_for_check(p: Path, password: str = ""):
    """Փորձում է բացել Excel ֆայլը։ Եթե գաղտնագրված է և password կա՝ փորձում է բացել գաղտնաբառով։"""
    ext = p.suffix.lower()
    try:
        if ext == ".xlsx":
            try:
                wb = load_workbook_maybe_encrypted(p, password=password, read_only=True, data_only=True)
                wb.close()
                return True, ("Ֆայլը գաղտնագրված էր․ բացվեց տրված գաղտնաբառով" if password else ""), ""
            except BadZipFile:
                # Երբեմն .xlsx անվանումով ֆայլը իրականում հին .xls է կամ գաղտնագրված Office ֆայլ։
                if password:
                    try:
                        wb = load_workbook_maybe_encrypted(p, password=password, read_only=True, data_only=True)
                        wb.close()
                        return True, "Ֆայլը գաղտնագրված էր․ բացվեց տրված գաղտնաբառով", ""
                    except Exception:
                        pass
                if xlrd is not None:
                    try:
                        book = open_xls_book_maybe_encrypted(p, password=password, on_demand=True)
                        try:
                            book.release_resources()
                        except Exception:
                            pass
                        return True, "Ֆայլը .xlsx է, բայց կառուցվածքով հին Excel/XLS է․ կկարդացվի որպես հին Excel", ""
                    except Exception as e2:
                        return False, "", f"File is not a zip file․ ֆայլը վնասված է, իրական Excel չէ կամ սխալ գաղտնաբառ է ({e2})"
                return False, "", "File is not a zip file․ ֆայլը վնասված է կամ իրական XLS է, բայց xlrd չկա"
            except Exception as e:
                msg = str(e)
                if "encrypted" in msg.lower() or "password" in msg.lower():
                    return False, "", "Workbook is encrypted․ անհրաժեշտ է ճիշտ Excel գաղտնաբառ"
                return False, "", msg
        elif ext == ".xls":
            if xlrd is None:
                return False, "", ".xls կարդալու համար xlrd գրադարանը չկա"
            try:
                book = open_xls_book_maybe_encrypted(p, password=password, on_demand=True)
                try:
                    book.release_resources()
                except Exception:
                    pass
                return True, ("Ֆայլը գաղտնագրված էր․ բացվեց տրված գաղտնաբառով" if password else ""), ""
            except Exception as e:
                msg = str(e)
                if msg.startswith("XLS_CONVERTED_TO_XLSX::"):
                    return True, "Հին .xls ֆայլը ավտոմատ փոխարկվեց .xlsx-ի և կմասնակցի հաշվարկին", ""
                if "encrypted" in msg.lower() or "password" in msg.lower():
                    return False, "", "Workbook is encrypted․ անհրաժեշտ է ճիշտ Excel գաղտնաբառ կամ ֆայլը պետք է Save As անել .xlsx"
                return False, "", msg
    except Exception as e:
        return False, "", str(e)
    return False, "", "Անհայտ Excel ձևաչափ"

def scan_files(root: Path, hospital_ref=None, log=None, use_folder_region_if_missing=True, excel_password=""):
    """Նախնական ստուգում + ճիշտ ֆայլերի ցանկ։ Սխալները չեն մտնում registry։"""
    ERRORS.clear()
    WARNINGS.clear()
    files = []
    warnings_count = 0
    skipped = 0
    total_excel = 0
    for p in root.rglob("*"):
        if not p.is_file():
            continue
        if p.name.startswith("~$"):
            skipped += 1
            continue
        if p.suffix.lower() not in VALID_EXTENSIONS:
            continue
        if any(part in OUTPUT_PARTS for part in p.parts):
            continue
        total_excel += 1
        try:
            meta = parse_filename(p, hospital_ref=hospital_ref, use_folder_region_if_missing=use_folder_region_if_missing)
            # փորձենք գոնե բացել Excel-ը, որ կոտրված ֆայլերը սկզբից երևան
            ok_open, open_warning, open_error = open_excel_for_check(p, password=excel_password)
            if not ok_open:
                add_error("Excel բացում", p, open_error, form_no=meta.get("form_no", ""), region_name=meta.get("region_name", ""), org_code=meta.get("org_code", ""), org_name=meta.get("org_name", ""))
                skipped += 1
                if log:
                    log(f"❌ Excel-ը չի բացվում՝ {p.name}: {open_error}")
                continue
            if open_warning:
                meta.setdefault("warnings", []).append(open_warning)
            files.append(meta)
            if meta.get("warnings"):
                warnings_count += 1
                for w in meta["warnings"]:
                    add_warning("Նախազգուշացում", p, w, form_no=meta.get("form_no", ""), region_name=meta.get("region_name", ""), org_code=meta.get("org_code", ""), org_name=meta.get("org_name", ""))
                    if log:
                        log(f"⚠️ {p.name}: {w}")
        except Exception as e:
            skipped += 1
            add_error("Ֆայլի անուն", p, e)
            if log:
                log(f"❌ Ֆայլի անունը սխալ է՝ {p.name}: {e}")
    if log:
        log(f"Ստուգումն ավարտված է։ Excel՝ {total_excel}, ճիշտ՝ {len(files)}, զգուշացումներով՝ {warnings_count}, բաց թողնված/սխալ՝ {skipped}")
    return files


def save_valid_files_report(out_root: Path, files):
    out_root.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Valid_Files"
    headers = ["Marz_Code", "Marz_Name", "Hospital_Code", "Hospital_Name", "Form_No", "File_Name", "Folder", "Warnings"]
    ws.append(headers)
    for m in files:
        ws.append([m.get("region_code"), m.get("region_name"), m.get("org_code"), m.get("org_name"), m.get("form_no"), m.get("file_name"), str(Path(m.get("path", "")).parent), "; ".join(m.get("warnings", []))])
    style_header(ws, 1)
    for i, w in enumerate([12,18,14,35,10,45,70,50], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.auto_filter.ref = ws.dimensions
    path = out_root / "Valid_Files.xlsx"
    wb.save(path)
    wb.close()
    return path

def load_registry(out_root: Path):
    p = out_root / REGISTRY_NAME
    if not p.exists():
        return {"created_at": datetime.now().isoformat(timespec="seconds"), "files": []}
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return {"created_at": datetime.now().isoformat(timespec="seconds"), "files": []}


def save_registry(out_root: Path, registry):
    out_root.mkdir(parents=True, exist_ok=True)
    registry["updated_at"] = datetime.now().isoformat(timespec="seconds")
    (out_root / REGISTRY_NAME).write_text(json.dumps(registry, ensure_ascii=False, indent=2), encoding="utf-8")



def add_error(stage, file_path, reason, form_no="", region_name="", org_code="", org_name=""):
    ERRORS.append({
        "Ժամանակ": datetime.now().isoformat(timespec="seconds"),
        "Փուլ": stage,
        "Մարզ": region_name,
        "Ձև": form_no,
        "Հիմնարկի կոդ": org_code,
        "Հիմնարկ": org_name,
        "Ֆայլ": str(file_path),
        "Սխալ": str(reason),
    })


def add_warning(stage, file_path, reason, form_no="", region_name="", org_code="", org_name=""):
    WARNINGS.append({
        "Ժամանակ": datetime.now().isoformat(timespec="seconds"),
        "Փուլ": stage,
        "Մարզ": region_name,
        "Ձև": form_no,
        "Հիմնարկի կոդ": org_code,
        "Հիմնարկ": org_name,
        "Ֆայլ": str(file_path),
        "Նախազգուշացում": str(reason),
    })


def save_warnings_report(out_root: Path):
    if not WARNINGS:
        return None
    out_root.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Warnings"
    headers = ["Ժամանակ", "Փուլ", "Մարզ", "Ձև", "Հիմնարկի կոդ", "Հիմնարկ", "Ֆայլ", "Նախազգուշացում"]
    ws.append(headers)
    for e in WARNINGS:
        ws.append([e.get(h, "") for h in headers])
    style_header(ws, 1)
    widths = [20, 18, 18, 10, 14, 35, 70, 80]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.auto_filter.ref = ws.dimensions
    path = out_root / WARNINGS_NAME
    wb.save(path)
    wb.close()
    return path


def save_errors_report(out_root: Path):
    if not ERRORS:
        return None
    out_root.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Սխալներ"
    headers = ["Ժամանակ", "Փուլ", "Մարզ", "Ձև", "Հիմնարկի կոդ", "Հիմնարկ", "Ֆայլ", "Սխալ"]
    ws.append(headers)
    for e in ERRORS:
        ws.append([e.get(h, "") for h in headers])
    style_header(ws, 1)
    widths = [20, 16, 18, 10, 14, 35, 70, 70]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.auto_filter.ref = ws.dimensions
    path = out_root / ERRORS_NAME
    wb.save(path)
    wb.close()
    return path


def update_registry(out_root: Path, new_files, replace_same_regions=True, log=None):
    reg = load_registry(out_root)
    old = reg.get("files", [])
    new_paths = {f["path"] for f in new_files}
    new_regions = {f.get("region_name") for f in new_files if f.get("region_name")}

    if replace_same_regions and new_regions:
        kept = [f for f in old if f.get("region_name") not in new_regions]
        removed = len(old) - len(kept)
    else:
        # remove only exact duplicate paths, then add new
        kept = [f for f in old if f.get("path") not in new_paths]
        removed = len(old) - len(kept)

    reg["files"] = kept + new_files
    save_registry(out_root, reg)
    if log:
        regs = sorted({f.get("region_name", "Չճանաչված") for f in reg["files"]})
        log(f"Գրանցամատյանում հիմա կա {len(reg['files'])} ֆայլ։ Փոխարինված/հանված՝ {removed}։")
        log("Ներմուծված մարզեր՝ " + ", ".join(regs))
    return reg


def is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)



STRUCTURAL_HEADER_KEYWORDS = (
    "տողի համարը", "տողի համար", "հմդ", "icd", "կոդ", "ծածկագիր",
    "հիվանդության անվանումը", "հիվանդությունների անվանումը"
)
ARM_HEADER_MARKS = {"Ա", "Բ", "Գ", "Դ", "Ե"}


def _norm_text(v):
    return str(v).strip().lower() if v is not None else ""


def _row_is_column_number_row(values):
    """Ճանաչում է աղյուսակի սյունակների/տողերի համարների տողերը, որոնք չպետք է գումարվեն։"""
    texts = {_norm_text(v) for v in values if isinstance(v, str) and str(v).strip()}
    if any(t in {x.lower() for x in ARM_HEADER_MARKS} for t in texts):
        nums = []
        for v in values:
            if is_number(v):
                nums.append(int(v))
        if nums:
            return True
    nums = []
    for v in values:
        if is_number(v):
            try:
                nums.append(int(v))
            except Exception:
                pass
    if len(nums) >= 3:
        # Օրինակ՝ 1,2,3,4... սյունակների համարներ
        nums2 = nums[:]
        if nums2 == list(range(nums2[0], nums2[0] + len(nums2))):
            return True
    return False


def build_summation_rules_xlsx(fp: Path, password: str = ""):
    """Կառուցում է skip կանոններ՝ ըստ ձևի կառուցվածքի։
    Չենք գումարում՝ տողի համարը, ՀՄԴ/կոդի սյունակները և սյունակների համարների տողերը։
    """
    rules = {}
    wb = load_workbook_maybe_encrypted(fp, password=password, data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            if ws.title in SKIP_SHEET_NAMES:
                continue
            skip_cols = set()
            skip_rows = set()
            max_scan_rows = min(ws.max_row or 0, 20)
            for row in ws.iter_rows(min_row=1, max_row=max_scan_rows, values_only=True):
                r_index = len(skip_rows) + 1  # not reliable, recalculated below in enumerate version
            for ridx, row in enumerate(ws.iter_rows(min_row=1, max_row=max_scan_rows, values_only=True), start=1):
                vals = list(row)
                if _row_is_column_number_row(vals):
                    skip_rows.add(ridx)
                for cidx, v in enumerate(vals, start=1):
                    t = _norm_text(v)
                    if not t:
                        continue
                    if any(k in t for k in STRUCTURAL_HEADER_KEYWORDS):
                        skip_cols.add(cidx)
            rules[ws.title] = {"skip_cols": skip_cols, "skip_rows": skip_rows}
    finally:
        wb.close()
    return rules


def build_summation_rules_xls(fp: Path, password: str = ""):
    rules = {}
    if xlrd is None:
        return rules
    book = open_xls_book_maybe_encrypted(fp, password=password, on_demand=True)
    try:
        for sh in book.sheets():
            if sh.name in SKIP_SHEET_NAMES:
                continue
            skip_cols = set()
            skip_rows = set()
            max_scan_rows = min(sh.nrows, 20)
            for ridx in range(max_scan_rows):
                vals = sh.row_values(ridx)
                if _row_is_column_number_row(vals):
                    skip_rows.add(ridx + 1)
                for cidx, v in enumerate(vals, start=1):
                    t = _norm_text(v)
                    if t and any(k in t for k in STRUCTURAL_HEADER_KEYWORDS):
                        skip_cols.add(cidx)
            rules[sh.name] = {"skip_cols": skip_cols, "skip_rows": skip_rows}
    finally:
        try:
            book.release_resources()
        except Exception:
            pass
    return rules


def build_summation_rules(fp: Path, password: str = ""):
    fp = Path(fp)
    try:
        if fp.suffix.lower() == ".xlsx":
            return build_summation_rules_xlsx(fp, password=password)
        if fp.suffix.lower() == ".xls":
            return build_summation_rules_xls(fp, password=password)
    except Exception:
        return {}
    return {}


def iter_summable_numeric_cells(fp, log=None, password: str = ""):
    """Գումարման համար վերադարձնում է միայն իրական տվյալների թվային բջիջները։
    Կառուցվածքային թվերը՝ տողի համար, սյունակի համար, ՀՄԴ/կոդ, չեն գումարվում։
    """
    fp = Path(fp)
    rules = build_summation_rules(fp, password=password)
    for sheet, coord, row, col, val, row_vals in iter_numeric_cells(fp, log=log, password=password):
        r = rules.get(sheet, {})
        if row in r.get("skip_rows", set()):
            continue
        if col in r.get("skip_cols", set()):
            continue
        yield sheet, coord, row, col, val, row_vals

def iter_numeric_cells_xlsx(fp: Path, log=None, password: str = ""):
    try:
        wb = load_workbook_maybe_encrypted(fp, password=password, data_only=True, read_only=True)
    except BadZipFile:
        # .xlsx անունով, բայց իրականում հին .xls / վնասված ֆայլ
        if xlrd is not None:
            if log:
                log(f"⚠️ {fp.name}: .xlsx չէ zip կառուցվածքով, փորձում եմ կարդալ որպես հին Excel")
            yield from iter_numeric_cells_xls(fp, log=log, password=password)
            return
        raise
    try:
        for ws in wb.worksheets:
            if ws.title in SKIP_SHEET_NAMES:
                continue
            for row in ws.iter_rows():
                vals_for_label = []
                for cell in row:
                    vals_for_label.append(cell.value)
                    if is_number(cell.value):
                        yield ws.title, cell.coordinate, cell.row, cell.column, cell.value, vals_for_label
    finally:
        wb.close()


def iter_numeric_cells_xls(fp: Path, log=None, password: str = ""):
    if xlrd is None:
        if log:
            log(f"⚠️ .xls չի կարդացվի, որովհետև xlrd չկա՝ {fp.name}")
        return
    try:
        book = open_xls_book_maybe_encrypted(fp, password=password, on_demand=True)
    except Exception as e:
        msg = str(e)
        if msg.startswith("XLS_CONVERTED_TO_XLSX::"):
            converted = Path(msg.split("::", 1)[1])
            yield from iter_numeric_cells_xlsx(converted, log=log, password="")
            return
        raise
    try:
        for sh in book.sheets():
            if sh.name in SKIP_SHEET_NAMES:
                continue
            for r in range(sh.nrows):
                row_vals = sh.row_values(r)
                for c, v in enumerate(row_vals):
                    if is_number(v):
                        yield sh.name, f"{get_column_letter(c+1)}{r+1}", r+1, c+1, v, row_vals
    finally:
        try:
            book.release_resources()
        except Exception:
            pass


def iter_numeric_cells(fp, log=None, password: str = ""):
    fp = Path(fp)
    if fp.suffix.lower() == ".xlsx":
        yield from iter_numeric_cells_xlsx(fp, log=log, password=password)
    elif fp.suffix.lower() == ".xls":
        yield from iter_numeric_cells_xls(fp, log=log, password=password)


def choose_template(file_paths, password: str = ""):
    # Միայն իսկական xlsx կարող ենք որպես template բացել/պահպանել openpyxl-ով
    for fp in file_paths:
        fp = Path(fp)
        if fp.suffix.lower() == ".xlsx" and fp.exists():
            try:
                wb = load_workbook_maybe_encrypted(fp, password=password, read_only=True)
                wb.close()
                return fp
            except Exception:
                continue
    return None


def sum_workbooks_to_template(file_paths, out_path: Path, title_text=None, progress=None, excel_password=""):
    if not file_paths:
        return False
    template_path = choose_template(file_paths, password=excel_password)
    if template_path is None:
        if progress:
            progress("⚠️ Նույն ձևով ամփոփ չի ստեղծվել․ տվյալ խմբում .xlsx template չկա (.xls-ը միայն կարդացվում է գումարների համար)։")
        return False

    out_wb = load_workbook_maybe_encrypted(template_path, password=excel_password)
    sums = defaultdict(float)

    for idx, fp in enumerate(file_paths, start=1):
        fp = Path(fp)
        if progress:
            progress(f"Կարդում եմ {idx}/{len(file_paths)}․ {fp.name}")
        try:
            for sheet, coord, row, col, val, row_vals in iter_summable_numeric_cells(fp, log=progress, password=excel_password):
                sums[(sheet, coord)] += float(val)
        except Exception as e:
            add_error("Ամփոփի ընթերցում", fp, e)
            if progress:
                progress(f"⚠️ Չկարդացվեց՝ {fp.name}: {e}")

    for (sheet_name, coord), val in sums.items():
        if sheet_name in out_wb.sheetnames:
            ws = out_wb[sheet_name]
            c = ws[coord]
            if isinstance(c, MergedCell):
                continue
            c.value = int(round(val)) if abs(val - round(val)) < 1e-7 else val

    if title_text and "Title" in out_wb.sheetnames:
        ws = out_wb["Title"]
        done = False
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c, MergedCell):
                    continue
                if isinstance(c.value, str) and ("Մարզ" in c.value or "մարզ" in c.value):
                    c.value = title_text
                    done = True
                    break
            if done:
                break

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(out_path)
    out_wb.close()
    return True


def style_header(ws, row=1):
    fill = PatternFill("solid", fgColor="D9EAF7")
    font = Font(bold=True)
    side = Side(style="thin", color="B7B7B7")
    for c in ws[row]:
        c.fill = fill
        c.font = font
        c.border = Border(left=side, right=side, top=side, bottom=side)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def first_text_from_values(values):
    for v in values:
        if isinstance(v, str) and v.strip():
            return v.strip()
    return ""




def _clean_header_text(v):
    """Բազային աղյուսակի սյունակների անունների համար մաքրում է Excel-ի վերնագրային տեքստը։"""
    if v is None:
        return ""
    s = str(v).strip()
    s = re.sub(r"\s+", " ", s)
    s = s.strip(" _-–—:;,.")
    if not s:
        return ""
    low = s.lower()
    # Սրանք սովորաբար կառուցվածքային/տեխնիկական վերնագրեր են, ոչ ցուցանիշի անուն
    bad = [
        "տողի համարը", "տողի համար", "հմդ", "icd", "կոդ", "ծածկագիր",
        "հիվանդության անվանումը", "հիվանդությունների անվանումը",
        "անվանումը", "ըստ", "ձև", "ձեւ", "հաշվետվություն"
    ]
    if any(b == low or b in low for b in bad):
        return ""
    # Միայն մեկ տառ/թիվ վերնագրերը սովորաբար սյունակի համար են
    if len(s) <= 2 and re.fullmatch(r"[Ա-ՖA-Za-z0-9]+", s):
        return ""
    return s


def infer_column_labels(fp: Path, sheet_name: str, numeric_cols, excel_password=""):
    """Փորձում է նույն ձևի վերնագրերից ստանալ իրական սյունակների անունները։
    Եթե չի գտնում՝ թողնում է «Սյուն A» տեսքը։
    """
    labels = {}
    fp = Path(fp)
    try:
        if fp.suffix.lower() == ".xlsx":
            wb = load_workbook_maybe_encrypted(fp, password=excel_password, data_only=True, read_only=True)
            try:
                if sheet_name not in wb.sheetnames:
                    return {}
                ws = wb[sheet_name]
                max_scan_rows = min(ws.max_row or 0, 25)
                for c in numeric_cols:
                    found = []
                    # նույն սյան վերևի տեքստերը
                    for r in range(1, max_scan_rows + 1):
                        val = ws.cell(r, c).value
                        t = _clean_header_text(val)
                        if t and t not in found:
                            found.append(t)
                    if found:
                        labels[c] = " / ".join(found[-2:])[:120]
            finally:
                wb.close()
        elif fp.suffix.lower() == ".xls" and xlrd is not None:
            try:
                book = open_xls_book_maybe_encrypted(fp, password=excel_password, on_demand=True)
            except Exception as e:
                msg = str(e)
                if msg.startswith("XLS_CONVERTED_TO_XLSX::"):
                    converted = Path(msg.split("::", 1)[1])
                    return infer_column_labels(converted, sheet_name, numeric_cols, excel_password="")
                raise
            try:
                if sheet_name not in book.sheet_names():
                    return {}
                sh = book.sheet_by_name(sheet_name)
                max_scan_rows = min(sh.nrows, 25)
                for c in numeric_cols:
                    found = []
                    for r in range(max_scan_rows):
                        try:
                            val = sh.cell_value(r, c - 1)
                        except Exception:
                            val = None
                        t = _clean_header_text(val)
                        if t and t not in found:
                            found.append(t)
                    if found:
                        labels[c] = " / ".join(found[-2:])[:120]
            finally:
                try:
                    book.release_resources()
                except Exception:
                    pass
    except Exception:
        return {}
    return labels


def get_sheet_column_labels(metas, sheet_name, numeric_cols, excel_password=""):
    """Վերցնում է առաջին ընթեռնելի ֆայլից սյունակների անունները։"""
    for m in metas:
        fp = Path(m.get("path", ""))
        if not fp.exists():
            continue
        labels = infer_column_labels(fp, sheet_name, numeric_cols, excel_password=excel_password)
        if labels:
            return labels
    return {}




def _table_id_from_text(v):
    """Միայն [1000], [1200], [2000] կամ (1000) տիպի փակագծերով կոդն է նոր աղյուսակ/sheet։
    Միջանկյալ դասերը, 1.1/2.3 ենթաբաժինները կամ սովորական 4-նիշ թվերը նոր sheet չեն բացում։
    """
    if v is None:
        return ""
    s = str(v).strip()
    s = re.sub(r"\s+", " ", s)
    if not s:
        return ""
    m = re.search(r"[\[\(]\s*(\d{3,4})\s*[\]\)]", s)
    if m:
        return m.group(1)
    return ""

def _is_table_title_row(values):
    for v in values:
        if isinstance(v, str) and _table_id_from_text(v):
            return _table_id_from_text(v)
    return ""


def _is_likely_data_row(values):
    """Տվյալային տող՝ ունի գոնե մեկ նորմալ տեքստային label և մեկ գումարվող թիվ։"""
    has_text = any(isinstance(v, str) and _clean_header_text(v) for v in values)
    has_num = any(is_number(v) for v in values)
    return has_text and has_num


def analyze_tables_xlsx(fp: Path, excel_password=""):
    """Վերլուծում է Excel sheet-երը և յուրաքանչյուր տողին կապում է իր աղյուսակի անունը։
    Արդյունք՝ {(sheet,row): table_name}, {table_name: {col: header_label}}
    """
    row_to_table = {}
    headers_by_table = defaultdict(dict)

    wb = load_workbook_maybe_encrypted(fp, password=excel_password, data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            if ws.title in SKIP_SHEET_NAMES:
                continue
            current_table = safe_name(ws.title)
            table_start_row = 1
            rows = []
            for ridx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                vals = list(row)
                rows.append((ridx, vals))
                tid = _is_table_title_row(vals)
                if tid:
                    current_table = safe_name(tid)
                    table_start_row = ridx
                row_to_table[(ws.title, ridx)] = current_table

            # Սյունակների իրական վերնագրերը՝ տվյալ տողերից վերևի header մասից
            # Յուրաքանչյուր table-ի համար վերցնում ենք table_start-ից մինչև առաջին տվյալային տողը ընկած տեքստերը։
            starts = {}
            for ridx, vals in rows:
                tid = _is_table_title_row(vals)
                if tid:
                    starts[safe_name(tid)] = ridx
            if not starts:
                starts[safe_name(ws.title)] = 1

            for table_name, start_row in starts.items():
                # գտնել հաջորդ table start
                next_starts = [r for t, r in starts.items() if r > start_row]
                end_header_search = min(next_starts) - 1 if next_starts else min(ws.max_row or 0, start_row + 25)
                # առաջին տվյալային տողը
                first_data = None
                for ridx, vals in rows:
                    if ridx <= start_row or ridx > end_header_search:
                        continue
                    if _is_likely_data_row(vals):
                        first_data = ridx
                        break
                header_end = (first_data - 1) if first_data else end_header_search
                for c in range(1, (ws.max_column or 0) + 1):
                    found = []
                    for ridx, vals in rows:
                        if ridx < start_row or ridx > header_end:
                            continue
                        v = vals[c-1] if c-1 < len(vals) else None
                        t = _clean_header_text(v)
                        if t and t not in found:
                            found.append(t)
                    if found:
                        headers_by_table[table_name][c] = " / ".join(found[-3:])[:120]
    finally:
        wb.close()
    return row_to_table, headers_by_table


def analyze_tables_xls(fp: Path, excel_password=""):
    row_to_table = {}
    headers_by_table = defaultdict(dict)
    if xlrd is None:
        return row_to_table, headers_by_table
    try:
        book = open_xls_book_maybe_encrypted(fp, password=excel_password, on_demand=True)
    except Exception as e:
        msg = str(e)
        if msg.startswith("XLS_CONVERTED_TO_XLSX::"):
            converted = Path(msg.split("::", 1)[1])
            return analyze_tables_xlsx(converted, excel_password="")
        raise
    try:
        for sh in book.sheets():
            if sh.name in SKIP_SHEET_NAMES:
                continue
            current_table = safe_name(sh.name)
            rows = []
            starts = {current_table: 1}
            for r in range(sh.nrows):
                vals = sh.row_values(r)
                rows.append((r+1, vals))
                tid = _is_table_title_row(vals)
                if tid:
                    current_table = safe_name(tid)
                    starts[current_table] = r + 1
                row_to_table[(sh.name, r+1)] = current_table
            for table_name, start_row in starts.items():
                next_starts = [rr for t, rr in starts.items() if rr > start_row]
                end_header_search = min(next_starts) - 1 if next_starts else min(sh.nrows, start_row + 25)
                first_data = None
                for ridx, vals in rows:
                    if ridx <= start_row or ridx > end_header_search:
                        continue
                    if _is_likely_data_row(vals):
                        first_data = ridx
                        break
                header_end = (first_data - 1) if first_data else end_header_search
                for c in range(1, sh.ncols + 1):
                    found = []
                    for ridx, vals in rows:
                        if ridx < start_row or ridx > header_end:
                            continue
                        v = vals[c-1] if c-1 < len(vals) else None
                        t = _clean_header_text(v)
                        if t and t not in found:
                            found.append(t)
                    if found:
                        headers_by_table[table_name][c] = " / ".join(found[-3:])[:120]
    finally:
        try:
            book.release_resources()
        except Exception:
            pass
    return row_to_table, headers_by_table


def analyze_tables(fp: Path, excel_password=""):
    fp = Path(fp)
    try:
        if fp.suffix.lower() == ".xlsx":
            return analyze_tables_xlsx(fp, excel_password=excel_password)
        if fp.suffix.lower() == ".xls":
            return analyze_tables_xls(fp, excel_password=excel_password)
    except Exception:
        return {}, {}
    return {}, {}


def unique_sheet_name(base, used):
    base = safe_name(base)[:31] or "Table"
    name = base
    n = 1
    while name in used:
        suf = f"_{n}"
        name = base[:31-len(suf)] + suf
        n += 1
    used.add(name)
    return name




def norm_form_no_for_template(s):
    s = str(s or "").strip().lower()
    s = s.replace("ձև", "").replace("ձեւ", "").replace("n", "").replace("№", "")
    s = s.replace("–", "").replace("—", "").replace("-", "").replace("_", "")
    s = re.sub(r"\s+", "", s)
    s = re.sub(r"[^0-9ա-ֆ]", "", s)
    return s


def find_plus_template_file(templates_dir, form_no):
    """Գտնում է դատարկ ձևի ֆայլը Templates պանակում՝ Ձև 1.xlsx, Ձև 2ա.xlsx և այլն։"""
    if not templates_dir:
        return None
    d = Path(templates_dir)
    if not d.exists():
        return None
    target = norm_form_no_for_template(form_no)
    for p in d.glob("*.xlsx"):
        if norm_form_no_for_template(p.stem) == target:
            return p
    return None


def analyze_template_tables(template_path: Path, excel_password=""):
    """Դատարկ ձևից կառուցում է աղյուսակների քարտեզ։
    Վերադարձնում է՝ row_to_table[(sheet,row)] = table_name և headers_by_table[table_name][col] = header:
    Այսպես յուրաքանչյուր իրական աղյուսակ դառնում է առանձին sheet։
    """
    row_to_table = {}
    headers_by_table = defaultdict(dict)
    if not template_path or not Path(template_path).exists():
        return row_to_table, headers_by_table

    # օգտագործում ենք արդեն առկա analyze_tables-ը, բայց աղբյուրը դատարկ ձևն է
    try:
        row_to_table, headers_by_table = analyze_tables(Path(template_path), excel_password=excel_password)
    except Exception:
        row_to_table, headers_by_table = {}, {}

    # Եթե analyze_tables-ը աղյուսակներ չի գտել, գոնե ամեն sheet-ը դարձնենք առանձին աղյուսակ
    if not row_to_table:
        try:
            wb = load_workbook_maybe_encrypted(Path(template_path), password=excel_password, data_only=True, read_only=True)
            try:
                for ws in wb.worksheets:
                    if ws.title in SKIP_SHEET_NAMES or "լրացման" in ws.title.lower():
                        continue
                    for r in range(1, (ws.max_row or 0) + 1):
                        row_to_table[(ws.title, r)] = safe_name(ws.title)
                    # header-ները վերցնենք վերևի 25 տողերից
                    for c in range(1, (ws.max_column or 0) + 1):
                        found = []
                        for r in range(1, min(ws.max_row or 0, 25) + 1):
                            t = _clean_header_text(ws.cell(r, c).value)
                            if t and t not in found:
                                found.append(t)
                        if found:
                            headers_by_table[safe_name(ws.title)][c] = " / ".join(found[-3:])[:120]
            finally:
                wb.close()
        except Exception:
            pass

    return row_to_table, headers_by_table


def build_row_to_table_from_template_for_file(template_row_to_table, data_sheet, data_row):
    """Template-ի նույն sheet,row քարտեզից վերադարձնում է աղյուսակի անունը։"""
    return template_row_to_table.get((data_sheet, data_row))




EXCLUDE_BASE_ROW_KEYWORDS = (
    "առկա սխալներ",
    "չկա է",
    "չկա",
)

def row_text_join(values):
    parts = []
    for v in values or []:
        if v is None:
            continue
        s = str(v).strip()
        if s:
            parts.append(s)
    return " ".join(parts).lower()

def should_skip_base_row(row_vals, row_label=""):
    """Բազային աղյուսակի համար բաց է թողնում ծառայողական/սխալների/դատարկ տողերը։"""
    txt = (str(row_label or "") + " " + row_text_join(row_vals)).lower()
    txt = re.sub(r"\s+", " ", txt).strip()
    if not txt:
        return True

    # «առկա սխալներ» տողերը հաշվետվական տվյալ չեն
    if "առկա սխալներ" in txt:
        return True

    # «չկա է» և մենակ «չկա» տողերը չտանել
    if txt in {"չկա", "չկա է"}:
        return True
    if " չկա է" in txt or txt.endswith(" չկա է"):
        return True

    # բացատրական/նշումների տողեր՝ առանց թվերի պետք չէ տանենք
    has_number = any(is_number(v) for v in (row_vals or []))
    if not has_number:
        return True

    return False




def _has_error_check_text(v):
    if v is None:
        return False
    t = str(v).strip().lower()
    t = re.sub(r"\s+", " ", t)
    return "առկա սխալ" in t

def _merged_bounds_for_cell(ws, row, col):
    try:
        for mr in ws.merged_cells.ranges:
            if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
                return mr.min_row, mr.min_col, mr.max_row, mr.max_col
    except Exception:
        pass
    return row, col, row, col

def _error_cols_from_template(ws):
    cols = set()
    try:
        for mr in ws.merged_cells.ranges:
            if _has_error_check_text(ws.cell(mr.min_row, mr.min_col).value):
                for c in range(mr.min_col, mr.max_col + 1):
                    cols.add(c)
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 0, 50), values_only=False):
            for cell in row:
                if _has_error_check_text(cell.value):
                    b = _merged_bounds_for_cell(ws, cell.row, cell.column)
                    for c in range(b[1], b[3] + 1):
                        cols.add(c)
    except Exception:
        pass
    return cols

def _real_header_part(v):
    if v is None:
        return ""
    s = str(v).strip()
    s = re.sub(r"\s+", " ", s)
    s = s.strip(" _-–—:;,.")
    if not s:
        return ""
    low = s.lower()
    if "առկա սխալ" in low:
        return ""
    if "սյունակի համար" in low:
        return ""
    if low in {"ա", "բ", "գ", "դ", "ե", "զ", "է", "ը", "թ"}:
        return ""
    if re.fullmatch(r"\d+", s):
        return ""
    if _table_id_from_text(s):
        return ""
    return s

def _table_map_from_template(template_path: Path, excel_password=""):
    """Դատարկ ձևից կառուցում է աղյուսակների քարտեզ՝ [1000] -> sheet։
    headers_by_table[table][absolute_col] = իրական սյունակի անուն
    """
    row_col_to_table = {}
    headers_by_table = defaultdict(dict)
    table_order = []
    wb = load_workbook_maybe_encrypted(Path(template_path), password=excel_password, data_only=True, read_only=False)
    try:
        for ws in wb.worksheets:
            if ws.title in SKIP_SHEET_NAMES or "լրացման" in ws.title.lower():
                continue
            error_cols = _error_cols_from_template(ws)
            max_row = ws.max_row or 0
            max_col = ws.max_column or 0

            titles = []
            seen = set()
            for row in ws.iter_rows(min_row=1, max_row=max_row, values_only=False):
                for cell in row:
                    if cell.column in error_cols:
                        continue
                    if not isinstance(cell.value, str):
                        continue
                    tid = _table_id_from_text(cell.value)
                    if not tid:
                        continue
                    b = _merged_bounds_for_cell(ws, cell.row, cell.column)
                    key = (b[0], b[1], tid)
                    if key in seen:
                        continue
                    seen.add(key)
                    titles.append({"name": safe_name(tid), "row": b[0], "col": b[1], "max_col": b[3]})
            titles.sort(key=lambda x: (x["row"], x["col"]))

            if not titles:
                valid_cols = [c for c in range(1, max_col + 1) if c not in error_cols]
                if not valid_cols:
                    continue
                titles = [{"name": safe_name(ws.title), "row": 1, "col": min(valid_cols), "max_col": max(valid_cols)}]

            rects = []
            for t in titles:
                same_row_next = [n for n in titles if n["row"] == t["row"] and n["col"] > t["col"]]
                right = min([n["col"] for n in same_row_next], default=max_col + 1) - 1
                right = max(right, t["max_col"])

                below = [n["row"] - 1 for n in titles if n["row"] > t["row"] and not (n["col"] > right or n["max_col"] < t["col"])]
                bottom = min(below) if below else max_row

                err_inside = [c for c in error_cols if t["col"] <= c <= right]
                if err_inside:
                    right = min(err_inside) - 1
                if right < t["col"]:
                    continue

                rect = {"name": t["name"], "left": t["col"], "right": right, "top": t["row"], "bottom": bottom}
                rects.append(rect)
                if rect["name"] not in table_order:
                    table_order.append(rect["name"])

            for rect in rects:
                for r in range(rect["top"], rect["bottom"] + 1):
                    for c in range(rect["left"], rect["right"] + 1):
                        if c in error_cols:
                            continue
                        row_col_to_table[(ws.title, r, c)] = rect["name"]

                for c in range(rect["left"], rect["right"] + 1):
                    parts = []
                    for r in range(rect["top"], min(rect["bottom"], rect["top"] + 25) + 1):
                        t = _real_header_part(ws.cell(r, c).value)
                        if not t:
                            continue
                        if _table_id_from_text(t) == rect["name"]:
                            continue
                        if t not in parts:
                            parts.append(t)
                    if parts:
                        headers_by_table[rect["name"]][c] = " / ".join(parts[-4:])[:180]
    finally:
        wb.close()
    return row_col_to_table, headers_by_table, table_order




def _source_error_columns(ws):
    """Գտնում է «Առկա սխալներ» բլոկի սյունակները, որ բազային չգնան։"""
    cols = set()
    try:
        # merged blocks
        if hasattr(ws, "merged_cells"):
            for mr in ws.merged_cells.ranges:
                v = ws.cell(mr.min_row, mr.min_col).value
                if _has_error_check_text(v):
                    for c in range(mr.min_col, mr.max_col + 1):
                        cols.add(c)
        # visible text scan
        max_scan = min(ws.max_row or 0, 60)
        for r in range(1, max_scan + 1):
            for c in range(1, (ws.max_column or 0) + 1):
                try:
                    v = ws.cell(r, c).value
                except Exception:
                    v = None
                if _has_error_check_text(v):
                    cols.add(c)
    except Exception:
        pass
    return cols


def _row_has_any_value(vals):
    for v in vals:
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        return True
    return False


def _copy_sheet_rows_as_base(metas, form_no, wb_out, progress=None, excel_password=""):
    """Բազայինը կառուցում է «ամփոփի պես».
    յուրաքանչյուր սկզբնական sheet պահվում է նույն անունով,
    ամեն տողի սկզբում ավելացվում են 4 սյունակ՝ մարզ/հիմնարկ,
    հետո գալիս է հաշվետվության row-ը նույն կառուցվածքով։
    """
    used = set()
    out_sheets = {}
    header_done = set()

    for idx, m in enumerate(metas, start=1):
        fp = Path(m["path"])
        if progress:
            progress(f"Բազային՝ ամփոփի կառուցվածքով Ձև {form_no}: {idx}/{len(metas)} {fp.name}")
        try:
            wb = load_workbook_maybe_encrypted(fp, password=excel_password, data_only=True, read_only=False)
            try:
                for ws in wb.worksheets:
                    if ws.title in SKIP_SHEET_NAMES or "լրացման" in ws.title.lower():
                        continue

                    out_name = safe_name(ws.title)[:31] or "Sheet"
                    if out_name not in out_sheets:
                        out_ws = wb_out.create_sheet(unique_sheet_name(out_name, used))
                        out_sheets[out_name] = out_ws
                    else:
                        out_ws = out_sheets[out_name]

                    skip_cols = _source_error_columns(ws)
                    max_col = ws.max_column or 0
                    keep_cols = [c for c in range(1, max_col + 1) if c not in skip_cols]

                    # First header row for this output sheet
                    if out_name not in header_done:
                        headers = ["Մարզի կոդ", "Մարզ", "Հիմնարկի կոդ", "Հիմնարկի անվանում"]
                        headers += [f"Սյուն {get_column_letter(c)}" for c in keep_cols]
                        out_ws.append(headers)
                        style_header(out_ws, 1)
                        header_done.add(out_name)

                    # append all non-empty rows exactly like summary/form
                    for r in range(1, (ws.max_row or 0) + 1):
                        vals = [ws.cell(r, c).value for c in keep_cols]
                        if not _row_has_any_value(vals):
                            continue
                        joined = " ".join(str(v).strip().lower() for v in vals if v is not None)
                        if "առկա սխալ" in joined:
                            continue
                        out_ws.append([
                            m.get("region_code"),
                            m.get("region_name"),
                            m.get("org_code"),
                            m.get("org_name"),
                        ] + vals)
            finally:
                wb.close()
        except Exception as e:
            add_error("Բազային աղյուսակ", fp, e, form_no=form_no, region_name=m.get("region_name", ""), org_code=m.get("org_code", ""), org_name=m.get("org_name", ""))
            if progress:
                progress(f"⚠️ Բազայինում չկարդացվեց {fp.name}: {e}")

    for ws in wb_out.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i in range(1, (ws.max_column or 1) + 1):
            ws.column_dimensions[get_column_letter(i)].width = 18
        if ws.max_column >= 4:
            ws.column_dimensions["D"].width = 42


def build_plus_database_excel(metas, out_path: Path, form_no: str, progress=None, excel_password="", templates_dir=""):
    """Բազային (+) աղյուսակ՝ «ամփոփի պես» կառուցվածքով։
    Ոչինչ չի բաժանում դասերի կամ [xxxx]-երի վրա։
    Յուրաքանչյուր սկզբնական sheet մնում է նույն կառուցվածքով,
    ուղղակի ձախից ավելանում են՝ Մարզի կոդ, Մարզ, Հիմնարկի կոդ, Հիմնարկի անվանում։
    «Առկա սխալներ» բլոկները չեն մտնում։
    """
    wb_out = Workbook()
    wb_out.remove(wb_out.active)

    _copy_sheet_rows_as_base(metas, form_no, wb_out, progress=progress, excel_password=excel_password)

    if not wb_out.worksheets:
        ws = wb_out.create_sheet("Տվյալ չկա")
        ws.append(["Տվյալներ չգտնվեցին"])

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(out_path)
    wb_out.close()

def build_region_check_table(region_form_outputs, out_path: Path, form_no: str, progress=None, excel_password=""):
    wb = Workbook()
    ws = wb.active
    ws.title = "Մարզեր_ստուգում"
    ws.append(["Մարզի կոդ", "Մարզ", "Ձև", "Թերթ", "Բջիջ", "Արժեք"])
    for code, region_name, fpath in region_form_outputs:
        try:
            for sheet, coord, row, col, val, row_vals in iter_numeric_cells(fpath, log=progress, password=excel_password):
                ws.append([code, region_name, form_no, sheet, coord, val])
        except Exception as e:
            if progress:
                progress(f"⚠️ Ստուգման աղյուսակի սխալ {Path(fpath).name}: {e}")
    ws.freeze_panes = "A2"
    style_header(ws, 1)
    for col, width in enumerate([12, 20, 10, 25, 10, 18], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    wb.close()


def make_summaries_from_registry(out_root, year, make_same_forms, make_plus_tables, log, excel_password="", templates_dir=""):
    out_root = Path(out_root)
    reg = load_registry(out_root)
    metas = []
    missing = 0
    for m in reg.get("files", []):
        if Path(m["path"]).exists():
            metas.append(m)
        else:
            missing += 1
    log(f"Գրանցամատյանից կօգտագործվի {len(metas)} ֆայլ։ Չգտնված՝ {missing}")
    if not metas:
        raise RuntimeError("Գրանցված ֆայլեր չկան։ Սկզբում ներմուծիր գոնե մեկ մարզ։")

    forms = defaultdict(list)
    for m in metas:
        if m.get("form_no"):
            forms[m["form_no"]].append(m)
    log("Ձևեր՝ " + ", ".join(sorted(forms.keys(), key=lambda x: str(x))))

    log_path = out_root / "import_log.txt"
    with open(log_path, "a", encoding="utf-8") as lf:
        lf.write(f"\nSummaries {datetime.now()} Files: {len(metas)}\n")

    for form_no, form_metas in sorted(forms.items(), key=lambda kv: str(kv[0])):
        log(f"\n=== Ձև {form_no} ===")
        if make_same_forms:
            by_region = defaultdict(list)
            region_codes_by_name = defaultdict(set)
            unknown = []
            for m in form_metas:
                rn = m.get("region_name") or "Չճանաչված մարզ"
                by_region[rn].append(m["path"])
                if m.get("region_code") is not None:
                    region_codes_by_name[rn].add(m.get("region_code"))
            region_outputs = []
            for region_name, fps in sorted(by_region.items()):
                codes = sorted(region_codes_by_name.get(region_name, []))
                code_label = "+".join(str(c) for c in codes) if codes else ""
                out_file = out_root / "Մարզային ամփոփներ" / safe_name(region_name) / f"Ձև {form_no} - {year} {safe_name(region_name)}.xlsx"
                log(f"Ստեղծում եմ մարզային ամփոփ՝ {region_name} ({code_label}), ֆայլեր՝ {len(fps)}")
                ok = sum_workbooks_to_template(fps, out_file, title_text=f"Մարզը   __{region_name} ամփոփ տվյալներ_______________________________________          ", progress=log, excel_password=excel_password)
                if ok:
                    region_outputs.append((code_label, region_name, out_file))

            all_fps = [m["path"] for m in form_metas]
            out_file = out_root / "ՀՀ ամփոփ" / f"Ձև {form_no} - {year} ՀՀ.xlsx"
            log(f"Ստեղծում եմ ՀՀ ամփոփ՝ ֆայլեր՝ {len(all_fps)}")
            sum_workbooks_to_template(all_fps, out_file, title_text="Մարզը   __ՀՀ ամփոփ տվյալներ_______________________________________          ", progress=log, excel_password=excel_password)

            if region_outputs:
                table_file = out_root / "Մարզեր_ստուգման_աղյուսակ" / f"Ձև {form_no} - {year} մարզեր_ստուգում.xlsx"
                build_region_check_table(region_outputs, table_file, form_no, progress=log, excel_password=excel_password)

            if unknown:
                with open(log_path, "a", encoding="utf-8") as lf:
                    lf.write(f"\nՁև {form_no} - մարզը չճանաչված ֆայլեր:\n")
                    for m in unknown:
                        lf.write(str(m["path"]) + "\n")

        if make_plus_tables:
            plus_file = out_root / "Բազային աղյուսակներ" / f"Ձև {form_no}+ - {year}.xlsx"
            log(f"Ստեղծում եմ Ձև {form_no}+ բազային աղյուսակ")
            build_plus_database_excel(form_metas, plus_file, form_no, progress=log, excel_password=excel_password, templates_dir=templates_dir)

    log(f"\nՊատրաստ է։ Արդյունքի պանակը՝ {out_root}")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Health Reports Aggregator V5.2 - տեղեկատուով")
        self.geometry("880x690")
        self.root_var = tk.StringVar()
        self.out_var = tk.StringVar(value=str(Path.home() / "Desktop" / "HealthReports_OUTPUT"))
        self.ref_var = tk.StringVar()
        self.year_var = tk.StringVar(value="2025")
        self.replace_var = tk.BooleanVar(value=True)
        self.same_forms_var = tk.BooleanVar(value=True)
        self.plus_tables_var = tk.BooleanVar(value=True)
        self.folder_region_var = tk.BooleanVar(value=True)
        self.password_var = tk.StringVar()
        self.templates_var = tk.StringVar(value=str(Path(__file__).resolve().parent / "Templates"))
        self._build_ui()

    def _build_ui(self):
        ttk.Label(self, text="Առողջապահական հաշվետվությունների ամփոփման ծրագիր V5.9.13 experimental", font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=10, pady=10)
        ttk.Label(self, text="Փուլային ներմուծում՝ բոլոր փուլերը մեկ ծրագրում։ Սկզբից ստուգում է ֆայլերի անունները, հետո միայն ներմուծում։", font=("Segoe UI", 10)).pack(anchor="w", padx=10)

        frm = ttk.Frame(self)
        frm.pack(fill="x", padx=10, pady=8)
        ttk.Label(frm, text="Ներմուծվող պանակը՝ մեկ մարզ կամ գլխավոր պանակ").grid(row=0, column=0, sticky="w")
        ttk.Entry(frm, textvariable=self.root_var, width=86).grid(row=1, column=0, sticky="we")
        ttk.Button(frm, text="Ընտրել...", command=self.choose_root).grid(row=1, column=1, padx=5)

        ttk.Label(frm, text="Հիմնարկների տեղեկատու Excel-ը՝ B=մարզի կոդ, C=մարզ, D=հիմնարկի կոդ, E=անվանում").grid(row=2, column=0, sticky="w", pady=(10,0))
        ttk.Entry(frm, textvariable=self.ref_var, width=86).grid(row=3, column=0, sticky="we")
        ttk.Button(frm, text="Ընտրել...", command=self.choose_ref).grid(row=3, column=1, padx=5)

        ttk.Label(frm, text="Դատարկ ձևերի պանակը՝ բազային աղյուսակների կառուցման համար").grid(row=4, column=0, sticky="w", pady=(10,0))
        ttk.Entry(frm, textvariable=self.templates_var, width=86).grid(row=5, column=0, sticky="we")
        ttk.Button(frm, text="Ընտրել...", command=self.choose_templates).grid(row=5, column=1, padx=5)

        ttk.Label(frm, text="Արդյունքի/գրանցամատյանի պանակը").grid(row=6, column=0, sticky="w", pady=(10,0))
        ttk.Entry(frm, textvariable=self.out_var, width=86).grid(row=7, column=0, sticky="we")
        ttk.Button(frm, text="Ընտրել...", command=self.choose_out).grid(row=7, column=1, padx=5)

        ttk.Label(frm, text="Տարի").grid(row=8, column=0, sticky="w", pady=(10,0))
        ttk.Entry(frm, textvariable=self.year_var, width=12).grid(row=9, column=0, sticky="w")

        ttk.Label(frm, text="Excel գաղտնաբառը, եթե կան password-ով ֆայլեր").grid(row=10, column=0, sticky="w", pady=(10,0))
        ttk.Entry(frm, textvariable=self.password_var, width=24).grid(row=11, column=0, sticky="w")

        opt = ttk.LabelFrame(self, text="Կարգավորումներ")
        opt.pack(fill="x", padx=10, pady=5)
        ttk.Checkbutton(opt, text="Եթե նույն մարզը նորից ներմուծեմ՝ փոխարինել հինը", variable=self.replace_var).pack(anchor="w", padx=10, pady=3)
        ttk.Checkbutton(opt, text="Ստանալ մարզային և ՀՀ ամփոփներ՝ նույն Excel ձևի մեջ", variable=self.same_forms_var).pack(anchor="w", padx=10, pady=3)
        ttk.Checkbutton(opt, text="Ստանալ Ձև N+ բազային աղյուսակներ", variable=self.plus_tables_var).pack(anchor="w", padx=10, pady=3)
        ttk.Checkbutton(opt, text="ՄԵԾ ԿԱՆՈՆ․ եթե մարզի կոդը/տեղեկատուն պակաս է, հնարավորության դեպքում մարզը վերցնել պանակի անունից և ֆայլը թողնել հաշվարկի մեջ որպես Warning", variable=self.folder_region_var).pack(anchor="w", padx=10, pady=3)

        btns = ttk.Frame(self)
        btns.pack(fill="x", padx=10, pady=8)
        self.btn_import = ttk.Button(btns, text="1) ՆԵՐՄՈՒԾԵԼ ԸՆՏՐՎԱԾ ՊԱՆԱԿԸ", command=self.start_import)
        self.btn_import.pack(side="left", fill="x", expand=True, padx=(0,5))
        self.btn_summary = ttk.Button(btns, text="2) ՍՏԵՂԾԵԼ ԱՄՓՈՓՆԵՐԸ", command=self.start_summary)
        self.btn_summary.pack(side="left", fill="x", expand=True, padx=(5,0))

        btns2 = ttk.Frame(self)
        btns2.pack(fill="x", padx=10, pady=(0,8))
        ttk.Button(btns2, text="Ցույց տալ ներմուծված մարզերը", command=self.show_imported).pack(side="left", fill="x", expand=True, padx=(0,5))
        ttk.Button(btns2, text="Մաքրել գրանցամատյանը", command=self.clear_registry).pack(side="left", fill="x", expand=True, padx=(5,0))

        btns3 = ttk.Frame(self)
        btns3.pack(fill="x", padx=10, pady=(0,8))
        ttk.Button(btns3, text="Բացել Output պանակը", command=self.open_output_folder).pack(side="left", fill="x", expand=True, padx=(0,4))
        ttk.Button(btns3, text="Բացել Import_Errors.xlsx", command=lambda: self.open_output_file(ERRORS_NAME)).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(btns3, text="Բացել Warnings.xlsx", command=lambda: self.open_output_file(WARNINGS_NAME)).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(btns3, text="Բացել Valid_Files.xlsx", command=lambda: self.open_output_file("Valid_Files.xlsx")).pack(side="left", fill="x", expand=True, padx=(4,0))

        self.log = tk.Text(self, height=22, wrap="word")
        self.log.pack(fill="both", expand=True, padx=10, pady=10)
        self.log_msg("Քայլ 1․ ընտրիր մարզի պանակը և ներմուծիր։ Նույն output պանակը պահիր բոլոր մարզերի համար։")
        self.log_msg("Քայլ 2․ երբ մի քանի մարզ ներմուծված լինի, սեղմիր «Ստեղծել ամփոփները»։")


    def open_path(self, p: Path):
        try:
            if not p.exists():
                messagebox.showwarning("Ֆայլ չկա", f"Չի գտնվել՝\n{p}")
                return
            os.startfile(str(p))
        except Exception as e:
            messagebox.showerror("Չբացվեց", str(e))

    def open_output_folder(self):
        out = Path(self.out_var.get().strip())
        out.mkdir(parents=True, exist_ok=True)
        self.open_path(out)

    def open_output_file(self, filename):
        out = Path(self.out_var.get().strip())
        self.open_path(out / filename)

    def choose_root(self):
        d = filedialog.askdirectory(title="Ընտրիր ներմուծվող պանակը")
        if d:
            self.root_var.set(d)

    def choose_ref(self):
        f = filedialog.askopenfilename(title="Ընտրիր հիմնարկների տեղեկատու Excel-ը", filetypes=[("Excel files", "*.xlsx *.xls")])
        if f:
            self.ref_var.set(f)

    def choose_templates(self):
        d = filedialog.askdirectory(title="Ընտրիր դատարկ ձևերի պանակը")
        if d:
            self.templates_var.set(d)

    def choose_out(self):
        d = filedialog.askdirectory(title="Ընտրիր արդյունքի պանակը")
        if d:
            self.out_var.set(d)

    def log_msg(self, msg):
        self.log.insert("end", str(msg) + "\n")
        self.log.see("end")
        self.update_idletasks()

    def buttons_state(self, state):
        self.btn_import.config(state=state)
        self.btn_summary.config(state=state)

    def start_import(self):
        root = self.root_var.get().strip()
        out = self.out_var.get().strip()
        if not root or not Path(root).exists():
            messagebox.showerror("Սխալ", "Ընտրիր ճիշտ ներմուծվող պանակ։")
            return
        self.buttons_state("disabled")
        self.log_msg("\n--- ՆԵՐՄՈՒԾՈՒՄ ---")
        def worker():
            try:
                hospital_ref = load_hospital_reference(self.ref_var.get().strip(), log=self.log_msg)
                files = scan_files(Path(root), hospital_ref=hospital_ref, log=self.log_msg, use_folder_region_if_missing=self.folder_region_var.get(), excel_password=self.password_var.get().strip())
                valid_path = save_valid_files_report(Path(out), files)
                self.log_msg(f"✅ Ճիշտ ֆայլերի ցուցակ՝ {valid_path}")
                if not files:
                    raise RuntimeError("Այս պանակում .xls/.xlsx հաշվետվական ֆայլեր չգտնվեցին։")
                update_registry(Path(out), files, replace_same_regions=self.replace_var.get(), log=self.log_msg)
                warn_path = save_warnings_report(Path(out))
                if warn_path:
                    self.log_msg(f"⚠️ Նախազգուշացումների ֆայլ՝ {warn_path}")
                err_path = save_errors_report(Path(out))
                if err_path:
                    self.log_msg(f"⚠️ Սխալների հաշվետվություն՝ {err_path}")
                messagebox.showinfo("Ներմուծված է", f"Ներմուծվեց {len(files)} ֆայլ։" + (f"\nWarnings՝ {warn_path}" if warn_path else "") + (f"\nErrors՝ {err_path}" if err_path else ""))
            except Exception as e:
                self.log_msg("\nՍԽԱԼ՝ " + str(e))
                self.log_msg(traceback.format_exc())
                messagebox.showerror("Սխալ", str(e))
            finally:
                self.buttons_state("normal")
        threading.Thread(target=worker, daemon=True).start()

    def start_summary(self):
        out = self.out_var.get().strip()
        year = self.year_var.get().strip() or "2025"
        if not out:
            messagebox.showerror("Սխալ", "Ընտրիր արդյունքի պանակը։")
            return
        if not self.same_forms_var.get() and not self.plus_tables_var.get():
            messagebox.showerror("Սխալ", "Ընտրիր գոնե մեկ արդյունքի տեսակ։")
            return
        self.buttons_state("disabled")
        self.log_msg("\n--- ԱՄՓՈՓՆԵՐ ---")
        def worker():
            try:
                make_summaries_from_registry(out, year, self.same_forms_var.get(), self.plus_tables_var.get(), self.log_msg, excel_password=self.password_var.get().strip(), templates_dir=self.templates_var.get().strip())
                warn_path = save_warnings_report(Path(out))
                if warn_path:
                    self.log_msg(f"⚠️ Նախազգուշացումների ֆայլ՝ {warn_path}")
                err_path = save_errors_report(Path(out))
                if err_path:
                    self.log_msg(f"⚠️ Սխալների հաշվետվություն՝ {err_path}")
                messagebox.showinfo("Պատրաստ է", "Ամփոփները ստեղծված են։" + (f"\nWarnings՝ {warn_path}" if warn_path else "") + (f"\nErrors՝ {err_path}" if err_path else ""))
            except Exception as e:
                self.log_msg("\nՍԽԱԼ՝ " + str(e))
                self.log_msg(traceback.format_exc())
                messagebox.showerror("Սխալ", str(e))
            finally:
                self.buttons_state("normal")
        threading.Thread(target=worker, daemon=True).start()

    def show_imported(self):
        reg = load_registry(Path(self.out_var.get().strip()))
        files = reg.get("files", [])
        by_region = defaultdict(int)
        for f in files:
            by_region[f.get("region_name", "Չճանաչված մարզ")] += 1
        self.log_msg("\n--- ՆԵՐՄՈՒԾՎԱԾ ՄԱՐԶԵՐ ---")
        if not by_region:
            self.log_msg("Դեռ ոչինչ ներմուծված չէ։")
        else:
            for rn, cnt in sorted(by_region.items()):
                self.log_msg(f"{rn}: {cnt} ֆայլ")

    def clear_registry(self):
        out = Path(self.out_var.get().strip())
        p = out / REGISTRY_NAME
        if not p.exists():
            messagebox.showinfo("Տեղեկացում", "Գրանցամատյան չկա։")
            return
        if messagebox.askyesno("Հաստատում", "Ջնջե՞լ ներմուծված ֆայլերի գրանցամատյանը։ Արդյունքի Excel-ները չեն ջնջվի։"):
            p.unlink()
            self.log_msg("Գրանցամատյանը մաքրված է։")

if __name__ == "__main__":
    App().mainloop()
