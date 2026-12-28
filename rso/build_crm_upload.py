#!/usr/bin/env python3
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path
import re

src_active = Path("dropbox/РСО_ВОДОКАНАЛ_и_ТЕПЛОСЕТЬ_без_дублей_CRM_ACTIVE.xlsx")
crm_template = Path("dropbox/crm.xlsx")
out_path = Path("CRM_загрузка_ВОДОКАНАЛ_ТЕПЛОСЕТЬ_ACTIVE_3526.xlsx")
out_path2 = Path("dropbox/CRM_загрузка_ВОДОКАНАЛ_ТЕПЛОСЕТЬ_ACTIVE_3526.xlsx")

wb_src = openpyxl.load_workbook(str(src_active), read_only=True, data_only=True)
ws_src = wb_src["Уникальные_для_CRM_ACTIVE"]
headers_src = [c.value for c in next(ws_src.iter_rows(min_row=1, max_row=1))]
print(f"src {len(headers_src)} rows {ws_src.max_row}")
cat_idx = headers_src.index("Категория")
dop_idx = headers_src.index("Доп. категория")
fullname_idx = headers_src.index("Полное наименование")
shortname_idx = headers_src.index("Сокращенное наименование")
inn_idx = headers_src.index("ИНН")
addr_idx = headers_src.index("Юридический адрес")
site_idx = headers_src.index("Официальный сайт в сети Интернет")
site_dd_idx = headers_src.index("Сайт из ЕГРЮЛ (DaData)")
email_idx = headers_src.index("Адрес электронной почты")
email_dd_idx = headers_src.index("Email из ЕГРЮЛ (DaData)")
phone_idx = headers_src.index("Телефон")
phone_dd_idx = headers_src.index("Телефон из ЕГРЮЛ (DaData)")
fio_idx = headers_src.index("Руководитель ФИО (DaData)")
post_idx = headers_src.index("Должность руководителя (DaData)")
adm_idx = headers_src.index("Административная территория")

wb_tpl = openpyxl.load_workbook(str(crm_template))
ws_tpl = wb_tpl.active
headers_crm = [c.value for c in next(ws_tpl.iter_rows(min_row=1, max_row=1))]
print(f"CRM template {len(headers_crm)} headers")

def normalize_region_name(s):
    if not s: return ""
    s=re.sub(r'\s+',' ', s.strip())
    low=s.lower()
    # Moscow/St-Petersburg universal
    if low.strip() in ("москва","г. москва","г москва","г.москва","город москва","г. москва "):
        return "город Москва"
    if "санкт-петербург" in low:
        return "город Санкт-Петербург"
    # Саха special
    if "саха" in low and "якутия" in low:
        return "Республика Саха (Якутия)"
    if "кемеровская" in low and "кузбасс" in low:
        return "Кемеровская область"
    if "кемеровская" in low:
        return "Кемеровская область"
    # Donetsk/Lugansk/Zaporozhye/Kherson new territories to canonical
    if "донецкая" in low:
        return "Донецкая Народная Республика"
    if "луганская" in low:
        return "Луганская Народная Республика"
    if "херсонская" in low:
        return "Херсонская область"
    if "запорожская" in low:
        return "Запорожская область"
    # Expand abbreviations: handle comma-address first
    # If s contains address markers with comma, normalize first segment only
    if "," in s and any(x in low for x in [" ул.", " д.", " г.", " п.", " р-н", " мкр", " рп", " пер.", " обл,", " край,"]):
        first=s.split(",")[0].strip()
        return normalize_region_name(first)
    s_clean=re.sub(r'\.', '', s).strip()
    low_clean=s_clean.lower()
    parts=s_clean.split()
    # early specific for Еврейская (inverted or normal)
    if "еврейская" in low_clean:
        return "Еврейская автономная область"
    if low_clean.startswith("обл "):
        return f"{s_clean[4:].strip().title()} область"
    if low_clean.startswith("область "):
        rest=s_clean[8:].strip()
        # handle "область Еврейская автономная" -> autonomous special
        if "автономная" in rest.lower():
            return normalize_region_name(rest)
        return f"{rest.title()} область"
    if low_clean.startswith("край "):
        return f"{s_clean[5:].strip().title()} край"
    if low_clean.startswith("округ "):
        name=s_clean[6:].strip()
        # Handle autonomous inverted like "округ Ненецкий автономный" -> add " округ"
        if "автономный" in name.lower():
            if not name.lower().endswith("округ"):
                name=name+" округ"
            return normalize_region_name(name)
        return f"{name.title()} округ"
    if low_clean.startswith("респ "):
        return f"Республика {s_clean[5:].strip().title()}"
    # Specific inverted republics that must be flipped: check before generic republic handler
    if "кабардино-балкарская" in low_clean:
        return "Кабардино-Балкарская Республика"
    if "карачаево-черкесская" in low_clean:
        return "Карачаево-Черкесская Республика"
    if "удмуртская" in low_clean:
        return "Удмуртская Республика"
    if "чеченская" in low_clean:
        return "Чеченская Республика"
    if "чувашская" in low_clean:
        return "Чувашская Республика - Чувашия"
    if low_clean.startswith("республика "):
        rest=s_clean[11:].strip()
        # Remove parentheses like (Татарстан)
        rest=re.sub(r'\s*\(.*\)', '', rest).strip()
        # Handle inverted Republic Donetsk/Lugansk inside but already above; still fix order "Донецкая Народная" stays
        if "донецкая" in rest.lower():
            return "Донецкая Народная Республика"
        if "луганская" in rest.lower():
            return "Луганская Народная Республика"
        return f"Республика {rest.title()}" if rest.isupper() or rest.islower() else f"Республика {rest}"
    if parts and parts[-1].lower() in ("респ","респ,"):
        name=" ".join(parts[:-1]).strip().rstrip(",")
        if "донецкая" in name.lower():
            return "Донецкая Народная Республика"
        if "луганская" in name.lower():
            return "Луганская Народная Республика"
        return f"Республика {name.title()}"
    if parts and parts[-1].lower() in ("обл","обл,"):
        return f"{' '.join(parts[:-1]).strip().rstrip(',').title()} область"
    if low_clean.endswith(" республика"):
        # Keep proper capital
        return " ".join(w.title() if w.lower()!="республика" else "Республика" for w in s_clean.split())
    if "автономная область" in low_clean or "автономный округ" in low_clean:
        if "еврейская" in low_clean:
            return "Еврейская автономная область"
        if "ханты-мансийский" in low_clean:
            return "Ханты-Мансийский Автономный округ - Югра" if "югра" in low_clean else "Ханты-Мансийский автономный округ"
        if "ямало-ненецкий" in low_clean:
            return "Ямало-Ненецкий автономный округ"
        if "ненецкий" in low_clean:
            return "Ненецкий автономный округ"
        if "чукотский" in low_clean:
            return "Чукотский автономный округ"
        t=s_clean.title()
        t=t.replace(" Автономная Область"," автономная область").replace(" Автономный Округ"," автономный округ")
        return t
    if len(parts)>=2 and parts[-1].lower().rstrip(",") in ("область","край","республика","округ"):
        name=" ".join(parts[:-1]).title()
        typ=parts[-1].lower().rstrip(",")
        return f"{name} {typ}"
    if "чувашская" in low_clean:
        return "Чувашская Республика - Чувашия"
    if "карачаево-черкесская" in low_clean:
        return "Карачаево-Черкесская Республика"
    if "кабардино-балкарская" in low_clean:
        return "Кабардино-Балкарская Республика"
    if "удмуртская" in low_clean:
        return "Удмуртская Республика"
    if "чеченская" in low_clean:
        return "Чеченская Республика"
    t=s_clean.title()
    t=t.replace(" Область"," область").replace(" Край"," край").replace(" Округ"," округ")
    t=t.replace(" Автономная "," автономная ").replace(" Автономный "," автономный ")
    # Fix Respublika capital remains
    return t

def convert_region(adm, addr_fallback=""):
    if adm and str(adm).strip():
        adm_raw=str(adm).strip()
        # numeric code prefix fallback to address
        if re.match(r'^\d{5,}', adm_raw):
            if addr_fallback:
                parts=[p.strip() for p in str(addr_fallback).split(",")]
                if len(parts)>=2:
                    return normalize_region_name(parts[1])
            return normalize_region_name(adm_raw)
        # If adm is comma-address like "Красноярский край, п. Солнечный, ул. ..." -> extract first
        if "," in adm_raw:
            low=adm_raw.lower()
            if any(m in low for m in [" ул.", " д.", " пр-", " пер.", " мкр", " обл,", " край,", " респ,", " обл ", " край ", " г.", " п.", " р-н"]):
                first=adm_raw.split(",")[0].strip()
                norm=normalize_region_name(first)
                if any(k in norm.lower() for k in ["область","край","республика","округ","москва","петербург"]):
                    return norm
                if addr_fallback:
                    parts=[p.strip() for p in str(addr_fallback).split(",")]
                    if len(parts)>=2:
                        return normalize_region_name(parts[1])
                return norm
        norm=normalize_region_name(adm_raw)
        # if abbrev still present, try fallback
        if "Обл" in norm and "область" not in norm.lower():
            if addr_fallback:
                parts=[p.strip() for p in str(addr_fallback).split(",")]
                if len(parts)>=2:
                    return normalize_region_name(parts[1])
        return norm
    if addr_fallback:
        parts=[p.strip() for p in str(addr_fallback).split(",")]
        if len(parts)>=2:
            region_raw=parts[1].strip()
            return normalize_region_name(region_raw)
    return ""

def extract_city(addr):
    if not addr: return ""
    s=str(addr)
    # Extended prefixes including РАБОЧИЙ ПОСЕЛОК, ПГТ, Ж/Д etc.
    m=re.search(r',\s*(?:Г\.?|ГОРОД|С\.?|СЕЛО|П\.?|ПОСЕЛОК|Д\.?|ДЕРЕВНЯ|Х\.?|ХУТОР|СТ-ЦА|СТАНИЦА|РП|Р\.?\s*П\.?|РАБОЧИЙ\s+ПОСЕЛОК|ПГТ\.?|Ж/?Д_?СТ\.?|АУЛ|КИШЛАК|ХУТОР)\s+([^,]+)', s, re.I)
    if m:
        city=m.group(1).strip()
        return city.title()
    parts=[p.strip() for p in s.split(",")]
    if len(parts)>=3:
        cand=parts[2].strip()
        cand=re.sub(r'^(Г\.?|ГОРОД|С\.?|Село|П\.?|Поселок|Д\.?|Деревня|Х\.?|Хутор|СТ-ЦА|СТАНИЦА|РП|Р\.?\s*П\.?|РАБОЧИЙ\s+ПОСЕЛОК|ПГТ\.?|Ж/?Д_?СТ\.?)\s*', '', cand, flags=re.I).strip()
        if cand:
            return cand.title()
    return ""

# test
tests=[("область Архангельская","163000, АРХАНГЕЛЬСКАЯ ОБЛАСТЬ, Г АРХАНГЕЛЬСК, ПР-КТ ЛОМОНОСОВА"), ("край Краснодарский","350000, КРАСНОДАРСКИЙ КРАЙ, Г КРАСНОДАР, УЛ. КРАСНАЯ"), ("Республика Адыгея","385000, РЕСПУБЛИКА АДЫГЕЯ, Г МАЙКОП, УЛ. ПИОНЕРСКАЯ")]
for adm, addr in tests:
    print(convert_region(adm), "->", extract_city(addr))

# Build output
wb_out=openpyxl.Workbook()
ws_out=wb_out.active
ws_out.title="Лист1"
# Copy header from template with style
# Load template sheet to copy header style
wb_tpl2=openpyxl.load_workbook(str(crm_template))
ws_tpl2=wb_tpl2.active
for col_idx, cell in enumerate(ws_tpl2[1], 1):
    nc=ws_out.cell(row=1, column=col_idx, value=cell.value)
    if cell.has_style:
        nc.font=cell.font
        nc.fill=cell.fill
        nc.alignment=cell.alignment
        nc.border=cell.border
        nc.number_format=cell.number_format
for col_letter, dim in ws_tpl2.column_dimensions.items():
    ws_out.column_dimensions[col_letter].width=dim.width or 16
ws_out.row_dimensions[1].height=ws_tpl2.row_dimensions[1].height or 30

# Build rows
# Mapping indices for CRM
crm_idx_map={h:i for i,h in enumerate(headers_crm)}
# For quick access
def get_crm_col(name):
    return headers_crm.index(name) if name in headers_crm else None

# Precompute
rows_src=list(ws_src.iter_rows(min_row=2, values_only=True))
print(f"Processing {len(rows_src)} rows")
for r in rows_src:
    cat=r[cat_idx] or ""
    dop=r[dop_idx] or ""
    fullname=r[fullname_idx] or ""
    shortname=r[shortname_idx] or ""
    inn=r[inn_idx] or ""
    addr=r[addr_idx] or ""
    site=r[site_idx] or ""
    site_dd=r[site_dd_idx] or ""
    email=r[email_idx] or ""
    email_dd=r[email_dd_idx] or ""
    phone=r[phone_idx] or ""
    phone_dd=r[phone_dd_idx] or ""
    fio=r[fio_idx] or ""
    post=r[post_idx] or ""
    adm=r[adm_idx] or ""

    # Build CRM row array length 48
    crm_row=[None]*len(headers_crm)
    # Контрагент — сокращенное, если пусто полное
    kontragent=shortname.strip() if shortname and str(shortname).strip() else fullname.strip()
    crm_row[headers_crm.index("Контрагент")] = kontragent
    crm_row[headers_crm.index("Регион (выбрать из списка)")] = convert_region(adm, addr)
    crm_row[headers_crm.index("Город")] = extract_city(addr)
    # Категория клиента — uppercase as in CRM
    crm_row[headers_crm.index("Категория клиента")] = str(cat).upper() if cat else ""
    if "Доп. категория*" in headers_crm:
        crm_row[headers_crm.index("Доп. категория*")] = dop or ""
    crm_row[headers_crm.index("Рейтинг клиента")] = "6 - проработать"
    # Интересующие продукты — leave empty
    # Основные контакты — склеить телефон
    main_contact=""
    if phone and phone_dd and str(phone).strip()!=str(phone_dd).strip():
        main_contact=f"{phone} | {phone_dd}"
    elif phone:
        main_contact=str(phone)
    elif phone_dd:
        main_contact=str(phone_dd)
    crm_row[headers_crm.index("Основные контакты")] = main_contact
    # e-mail
    em=email.strip() if email and str(email).strip() else (str(email_dd).strip() if email_dd else "")
    crm_row[headers_crm.index("e-mail")] = em
    crm_row[headers_crm.index("ИНН")] = str(inn).strip() if inn else ""
    # Веб-сайт
    ws_val=site.strip() if site and str(site).strip() else (str(site_dd).strip() if site_dd else "")
    crm_row[headers_crm.index("Веб-сайт")] = ws_val
    # Должность/ФИО
    crm_row[headers_crm.index("Должность руководителя")] = str(post).strip() if post else ""
    crm_row[headers_crm.index("Ф.И.О. руководителя")] = str(fio).strip() if fio else ""
    crm_row[headers_crm.index("Юридический адрес")] = str(addr).strip() if addr else ""
    # Менеджер, Ответственный
    crm_row[headers_crm.index("Менеджер (выбери из списка)")] = "Кулиева Ирина"
    crm_row[headers_crm.index("Ответственный")] = "admin"
    # Полное наименование — для справки
    if "Полное наименование" in headers_crm:
        crm_row[headers_crm.index("Полное наименование")] = fullname
    # Append
    ws_out.append(crm_row)

# Style for data rows
thin = Side(style="thin", color="CBD5E1")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
for row_idx in range(2, ws_out.max_row+1):
    for col_idx in range(1, len(headers_crm)+1):
        cell=ws_out.cell(row=row_idx, column=col_idx)
        cell.border=border
        cell.font=Font(size=8, name="Calibri")
        cell.alignment=Alignment(vertical="center", wrap_text=True)
    ws_out.row_dimensions[row_idx].height=14

ws_out.auto_filter.ref=f"A1:{get_column_letter(len(headers_crm))}1"
ws_out.freeze_panes="A2"
ws_out.sheet_properties.pageSetUpPr.fitToPage=True
ws_out.page_setup.orientation="landscape"
ws_out.page_setup.paperSize=ws_out.PAPERSIZE_A3
ws_out.page_setup.fitToWidth=1
ws_out.print_title_rows="1:1"

print(f"Saving {out_path}")
wb_out.save(out_path)
print(f"OK {out_path.stat().st_size/1024/1024:.2f}MB")
import shutil
shutil.copy(out_path, out_path2)
print(f"Copy {out_path2}")
