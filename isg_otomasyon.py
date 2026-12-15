import streamlit as st
import docx
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import copy
import re
import io
import datetime

st.set_page_config(page_title="İSG Kurul Tutanağı Otomasyonu", page_icon="📋", layout="wide")

# ================= MODERN CAM EFEKTİ (GLASSMORPHISM) CSS =================
st.markdown("""
<style>
    /* Genel Arka Plan */
    .stApp {
        background: linear-gradient(135deg, #f8fafc 0%, #edf2f7 50%, #e2e8f0 100%);
    }

    /* Cam Efekti Kartlar (Formlar, Expanderlar, Kart Blokları) */
    [data-testid="stForm"], div[data-testid="stExpander"] {
        background: rgba(255, 255, 255, 0.74) !important;
        backdrop-filter: blur(14px) !important;
        -webkit-backdrop-filter: blur(14px) !important;
        border: 1px solid rgba(255, 255, 255, 0.88) !important;
        border-radius: 14px !important;
        box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.05), 0 8px 10px -6px rgba(0, 0, 0, 0.03) !important;
        padding: 14px !important;
    }

    /* Girdi Alanları (Inputs & Textareas) */
    .stTextInput > div > div > input, 
    .stTextArea > div > div > textarea,
    .stDateInput > div > div > input {
        background: rgba(255, 255, 255, 0.92) !important;
        border: 1px solid rgba(203, 213, 225, 0.85) !important;
        border-radius: 8px !important;
        font-size: 0.9rem !important;
        transition: all 0.2s ease-in-out !important;
    }

    .stTextInput > div > div > input:focus, 
    .stTextArea > div > div > textarea:focus {
        border-color: #3b82f6 !important;
        box-shadow: 0 0 0 3px rgba(59, 130, 246, 0.15) !important;
        background: #ffffff !important;
    }

    /* Etiket boşluklarını daraltma */
    .stTextInput label, .stTextArea label, .stDateInput label {
        margin-bottom: 2px !important;
        font-size: 0.82rem !important;
        font-weight: 600 !important;
        color: #334155 !important;
    }

    /* Düğmeler */
    button[kind="primary"] {
        background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%) !important;
        border: none !important;
        border-radius: 8px !important;
        box-shadow: 0 4px 12px rgba(37, 99, 235, 0.25) !important;
        transition: all 0.2s ease-in-out !important;
    }

    button[kind="primary"]:hover {
        transform: translateY(-1px) !important;
        box-shadow: 0 6px 16px rgba(37, 99, 235, 0.35) !important;
    }
/* Karar Ekle Butonu (Yeşil) */
    div[data-testid="stFormSubmitButton"] > button,
    button[kind="secondaryFormSubmit"] {
        background: linear-gradient(135deg, #16a34a 0%, #15803d 100%) !important;
        color: #ffffff !important;
        border: none !important;
        border-radius: 8px !important;
        box-shadow: 0 4px 12px rgba(22, 163, 74, 0.25) !important;
        transition: all 0.2s ease-in-out !important;
    }

    div[data-testid="stFormSubmitButton"] > button p,
    button[kind="secondaryFormSubmit"] p {
        color: #ffffff !important;
    }

    div[data-testid="stFormSubmitButton"] > button:hover,
    button[kind="secondaryFormSubmit"]:hover {
        background: linear-gradient(135deg, #15803d 0%, #166534 100%) !important;
        transform: translateY(-1px) !important;
        box-shadow: 0 6px 16px rgba(22, 163, 74, 0.35) !important;
    }
    /* Kırmızı Uyarı Alanı Çerçevesi */
    .durum-alert-box {
        border: 2px solid #dc2626;
        background: rgba(254, 242, 242, 0.9);
        backdrop-filter: blur(8px);
        border-radius: 10px;
        padding: 8px 14px;
        margin-top: 6px;
        margin-bottom: 6px;
        box-shadow: 0 2px 8px rgba(220, 38, 38, 0.12);
    }

    .durum-ok-box {
        border: 1.5px solid #16a34a;
        background: rgba(240, 253, 244, 0.85);
        border-radius: 10px;
        padding: 8px 14px;
        margin-top: 6px;
        margin-bottom: 6px;
    }
</style>
""", unsafe_allow_html=True)

AYLAR_TR = {
    1: "Ocak", 2: "Şubat", 3: "Mart", 4: "Nisan",
    5: "Mayıs", 6: "Haziran", 7: "Temmuz", 8: "Ağustos",
    9: "Eylül", 10: "Ekim", 11: "Kasım", 12: "Aralık"
}

def tr_lower(text):
    """Türkçe büyük/küçük harf dönüşümünü (İ->i, I->ı) hatasız yapar."""
    if not text:
        return ""
    return text.replace("İ", "i").replace("I", "ı").lower()

def get_tc_text(tc, parent):
    lines = []
    for p in tc.p_lst:
        txt = Paragraph(p, parent).text.strip()
        if txt:
            lines.append(txt)
    return "\n".join(lines)

def set_tc_text_preserve_style(tc, text, bold=None):
    p_lst = tc.p_lst
    if not p_lst:
        p = OxmlElement('w:p')
        tc.append(p)
        p_lst = tc.p_lst
    first_p = p_lst[0]
    for extra_p in p_lst[1:]:
        tc.remove(extra_p)

    existing_rPr = None
    for r in first_p.findall(qn('w:r')):
        rPr = r.find(qn('w:rPr'))
        if rPr is not None:
            existing_rPr = copy.deepcopy(rPr)
            break
    if existing_rPr is None:
        pPr = first_p.find(qn('w:pPr'))
        if pPr is not None:
            rPr = pPr.find(qn('w:rPr'))
            if rPr is not None:
                existing_rPr = copy.deepcopy(rPr)

    for child in list(first_p):
        if child.tag != qn('w:pPr'):
            first_p.remove(child)

    new_r = OxmlElement('w:r')
    if existing_rPr is not None:
        if bold is True and existing_rPr.find(qn('w:b')) is None:
            existing_rPr.append(OxmlElement('w:b'))
        elif bold is False:
            b_el = existing_rPr.find(qn('w:b'))
            if b_el is not None:
                existing_rPr.remove(b_el)
        new_r.append(existing_rPr)
    t_el = OxmlElement('w:t')
    t_el.set(qn('xml:space'), 'preserve')
    t_el.text = str(text)
    new_r.append(t_el)
    first_p.append(new_r)

def set_tc_multiline_decision(tc, lines, template_p_intro, template_p_bullet):
    for p in list(tc.p_lst):
        tc.remove(p)

    clean_lines = [l.strip() for l in lines if l.strip()]
    if not clean_lines:
        clean_lines = [""]

    for idx, line in enumerate(clean_lines):
        if idx == 0 or template_p_bullet is None:
            new_p = copy.deepcopy(template_p_intro)
        else:
            new_p = copy.deepcopy(template_p_bullet)

        existing_rPr = None
        for r in new_p.findall(qn('w:r')):
            rPr = r.find(qn('w:rPr'))
            if rPr is not None:
                existing_rPr = copy.deepcopy(rPr)
                break
        for child in list(new_p):
            if child.tag != qn('w:pPr'):
                new_p.remove(child)

        new_r = OxmlElement('w:r')
        if existing_rPr is not None:
            new_r.append(existing_rPr)
        t_el = OxmlElement('w:t')
        t_el.set(qn('xml:space'), 'preserve')
        t_el.text = str(line)
        new_r.append(t_el)
        new_p.append(new_r)
        tc.append(new_p)

def detect_daire_baskanligi(doc, filename=""):
    """Belge üst başlığından, dosya adından veya metin içinden ilgili Daire Başkanlığı / Birim adını çıkarır."""
    ignore_patterns = [
        "mersin büyükşehir kültür",
        "sgk sicil",
        "iş sağlığı ve güvenliği",
        "toplantı tutanağı",
        "toplantı no",
        "toplantı tarihi",
        "toplantı yeri"
    ]
    # 1. Belge üst bilgisi (Header) içinde özel daire/birim başlığı ara
    for sec in doc.sections:
        for h_attr in ["header", "first_page_header"]:
            hdr = getattr(sec, h_attr, None)
            if hdr:
                for p in hdr.paragraphs:
                    for line in p.text.splitlines():
                        clean_line = line.strip()
                        low = tr_lower(clean_line)
                        if clean_line and not any(pat in low for pat in ignore_patterns):
                            if any(kw in low for kw in ["daire", "müdürlüğü", "başkanlığı", "birimi", "işletmesi", "şube"]):
                                return clean_line

    # 2. Dosya adından (başlıktan) birim adını ayıkla
    base = re.sub(r'\.docx$', '', filename, flags=re.IGNORECASE)
    base = re.sub(r'\(\d+\)$', '', base).strip()
    base = re.sub(r'[-_\s]*kopya$', '', base, flags=re.IGNORECASE).strip()
    m = re.split(
        r'\b(20\d{2}|ocak|şubat|mart|nisan|mayıs|haziran|temmuz|ağustos|eylül|ekim|kasım|aralık|isg|kurul)\b',
        base,
        maxsplit=1,
        flags=re.IGNORECASE
    )
    prefix = m[0].strip(" -_.") if m and m[0].strip(" -_.") else ""
    if prefix:
        return prefix

    # 3. Belge gövdesinde geçen '... Dairesi Başkanlığı' ifadesini ara
    body_text = "\n".join([t.strip() for t in doc.element.body.itertext() if t.strip()])
    daire_matches = re.findall(
        r'([A-ZÇĞİÖŞÜ][A-Za-zçğıöşüÇĞİÖŞÜ\s]{3,60}?Daire(?:si)?\s+Başkanlığı)',
        body_text
    )
    for dm in daire_matches:
        dm_clean = " ".join(dm.split()).strip()
        if "ilgili daire" not in tr_lower(dm_clean):
            return dm_clean

    return ""

def find_header_cells(t0):
    """Tablo 0 içinde 'Toplantı No' ve 'Toplantı Tarihi' etiketlerini bulup değer hücrelerini döndürür."""
    no_tc = None
    tarih_tc = None
    for tr in t0._tbl.tr_lst:
        tcs = tr.tc_lst
        for idx, tc in enumerate(tcs):
            txt = tr_lower(get_tc_text(tc, t0))
            if "toplantı no" in txt and idx + 1 < len(tcs):
                no_tc = tcs[idx + 1]
            elif "toplantı tarihi" in txt and idx + 1 < len(tcs):
                tarih_tc = tcs[idx + 1]
    return no_tc, tarih_tc

def parse_kurul_docx(file_bytes, filename=""):
    doc = docx.Document(io.BytesIO(file_bytes))
    t0 = doc.tables[0]
    no_tc, tarih_tc = find_header_cells(t0)

    eski_no = get_tc_text(no_tc, t0).strip() if no_tc is not None else ""
    eski_tarih_str = get_tc_text(tarih_tc, t0).strip() if tarih_tc is not None else ""

    # Tarih metninden GG.AA.YYYY ve varsa saat ekini (ör. '- 09.00') ayıkla
    default_next_date = datetime.date.today()
    tarih_saat_eki = ""
    date_match = re.search(r'(\d{1,2})\.(\d{1,2})\.(\d{4})(.*)', eski_tarih_str)
    if date_match:
        try:
            d, m, y = int(date_match.group(1)), int(date_match.group(2)), int(date_match.group(3))
            tarih_saat_eki = date_match.group(4) or ""
            if m == 12:
                next_m, next_y = 1, y + 1
            else:
                next_m, next_y = m + 1, y
            default_next_date = datetime.date(next_y, next_m, min(d, 28))
        except Exception:
            pass

    # Kararlar tablosunu (son tablo) bul:
    # 4 tablolu şablonlarda Karar 1 tables[2]'de, diğer kararlar tables[3]'tedir.
    # 3 tablolu şablonlarda Karar 1 dahil tüm kararlar tables[2]'dedir.
    decisions_table = doc.tables[-1]
    trs = decisions_table._tbl.tr_lst
    num_blocks = len(trs) // 7
    blocks = []
    for b in range(num_blocks):
        base = b * 7
        sira = get_tc_text(trs[base + 0].tc_lst[0], decisions_table)
        karar_no = get_tc_text(trs[base + 0].tc_lst[2], decisions_table)
        konu_raw = get_tc_text(trs[base + 2].tc_lst[1], decisions_table)
        konu_clean = re.sub(r'^Gündem\s*\d+\s*[.:]\s*', '', konu_raw, flags=re.IGNORECASE).strip()
        gerekce = get_tc_text(trs[base + 2].tc_lst[2], decisions_table)
        karar_text = get_tc_text(trs[base + 4].tc_lst[1], decisions_table)
        durum = get_tc_text(trs[base + 6].tc_lst[1], decisions_table)
        termin = get_tc_text(trs[base + 6].tc_lst[2], decisions_table)
        sorumlu = get_tc_text(trs[base + 6].tc_lst[3], decisions_table)

        has_bullets = False
        p_lst = trs[base + 4].tc_lst[1].p_lst
        if len(p_lst) > 1:
            for p_el in p_lst[1:]:
                if p_el.find('.//' + qn('w:numPr')) is not None:
                    has_bullets = True
                    break

        blocks.append({
            "sira": sira,
            "karar_no": karar_no,
            "konu": konu_clean,
            "gerekce": gerekce,
            "karar": karar_text,
            "durum": durum,
            "orijinal_durum": durum,
            "termin": termin,
            "sorumlu": sorumlu,
            "use_bullets": has_bullets
        })

    # Karar 1 aynı tabloda mı yoksa ayrı tabloda mı tespit et
    karar1_in_same_table = False
    if blocks:
        b0_sira = blocks[0]["sira"].strip()
        b0_konu = tr_lower(blocks[0]["konu"])
        if b0_sira == "1" or "açılış ve yoklama" in b0_konu:
            karar1_in_same_table = True

    # Başlangıç indeksi: Karar 1 aynı tablodaysa Blok 0 (Karar 1) ve Blok 1 (eski Karar 2) atlanır -> indeks 2'den başlar.
    # Ayrı tablodaysa Blok 0 (eski Karar 2) atlanır -> indeks 1'den başlar.
    start_idx = 2 if karar1_in_same_table else 1

    # Bitiş indeksi: 'Gündeme alınması talep edilen konuların belirlenmesi' bloğuna kadar olan TÜM kararlar!
    # Son 2 karar her zaman kapanış (Gündeme alınması talep edilen konular + Dilek ve Temenniler) olarak sabittir.
    closing_start_idx = max(start_idx, len(blocks) - 2)
    for idx in range(start_idx, len(blocks)):
        k_low = tr_lower(blocks[idx]["konu"])
        if "gündeme alınması talep edilen" in k_low or "dilek ve temenniler" in k_low:
            closing_start_idx = idx
            break

    devredenler = blocks[start_idx:closing_start_idx]

    return {
        "eski_no": eski_no,
        "eski_tarih_str": eski_tarih_str,
        "default_next_date": default_next_date,
        "tarih_saat_eki": tarih_saat_eki,
        "devredenler": devredenler,
        "birim_prefix": detect_daire_baskanligi(doc, filename)
    }

def build_updated_kurul_docx(file_bytes, yeni_donem, yeni_tarih_str, devreden_list, yeni_kararlar_list):
    doc = docx.Document(io.BytesIO(file_bytes))
    karar_donem_prefix = yeni_donem.replace("/", "-").strip()

    # 1. TABLO 0: Toplantı No ve Tarih (Dinamik hücre bulma)
    t0 = doc.tables[0]
    no_tc, tarih_tc = find_header_cells(t0)
    if no_tc is not None:
        set_tc_text_preserve_style(no_tc, f" {yeni_donem}", bold=True)
    if tarih_tc is not None:
        set_tc_text_preserve_style(tarih_tc, f" {yeni_tarih_str}", bold=True)

    # 2. TABLO 1: B. GÜNDEM MADDELERİ
    # Sabit yapı:
    # - Başlık + 1. Açılış ve Yoklama + 2. Bir önceki kurulda alınan kararların gözden geçirilmesi
    # - Yeni eklenen gündem maddeleri
    # - Son 2 sabit kapanış maddesi: 'Gündeme alınması talep edilen konuların belirlenmesi,' ve 'Dilek ve Temenniler'
    t1 = doc.tables[1]
    t1_trs = list(t1._tbl.tr_lst)

    idx_gundem2 = None
    for idx, tr in enumerate(t1_trs):
        row_txt = tr_lower(get_tc_text(tr.tc_lst[-1], t1))
        if "gözden geçirilmesi" in row_txt:
            idx_gundem2 = idx
            break
    if idx_gundem2 is None:
        idx_gundem2 = min(2, len(t1_trs) - 2)

    agenda_row_template = copy.deepcopy(t1_trs[idx_gundem2])
    dilek_row = copy.deepcopy(t1_trs[-1])

    # Sondan bir önceki satır 'gündeme alınması talep edilen' ise onu koru, değilse şablondan üret
    prev_last_txt = tr_lower(get_tc_text(t1_trs[-2].tc_lst[-1], t1)) if len(t1_trs) >= 2 else ""
    if "gündeme alınması talep edilen" in prev_last_txt:
        talep_row = copy.deepcopy(t1_trs[-2])
    else:
        talep_row = copy.deepcopy(agenda_row_template)
        set_tc_text_preserve_style(talep_row.tc_lst[-1], "Gündeme alınması talep edilen konuların belirlenmesi,", bold=False)

    for tr in t1_trs[idx_gundem2 + 1:]:
        t1._tbl.remove(tr)

    # Yeni eklenen kararların konularını gündem maddeleri tablosuna ekle
    for yk in yeni_kararlar_list:
        new_tr = copy.deepcopy(agenda_row_template)
        set_tc_text_preserve_style(new_tr.tc_lst[-1], yk["konu"].strip(), bold=False)
        t1._tbl.append(new_tr)

    # Son 2 sabit kapanış gündem maddesini ekle
    t1._tbl.append(talep_row)
    t1._tbl.append(dilek_row)

    # 3. KARARLAR TABLOSU / TABLOLARI (Hem 3 tablolu hem 4 tablolu şablonlarla uyumlu)
    decisions_table = doc.tables[-1]
    t_trs = list(decisions_table._tbl.tr_lst)

    b0_sira = get_tc_text(t_trs[0].tc_lst[0], decisions_table).strip()
    b0_konu = tr_lower(get_tc_text(t_trs[2].tc_lst[1], decisions_table))
    karar1_in_same_table = (b0_sira == "1" or "açılış ve yoklama" in b0_konu)

    if karar1_in_same_table:
        # Karar 1 aynı tablonun ilk bloğu (0..7)
        karar1_block_rows = [copy.deepcopy(r) for r in t_trs[0:7]]
        set_tc_text_preserve_style(karar1_block_rows[0].tc_lst[2], f"{karar_donem_prefix}/001", bold=True)
        search_start = 14
    else:
        # Karar 1 ayrı tabloda (doc.tables[2])
        karar1_block_rows = []
        t2_karar1 = doc.tables[2]
        set_tc_text_preserve_style(t2_karar1._tbl.tr_lst[0].tc_lst[2], f"{karar_donem_prefix}/001", bold=True)
        search_start = 7

    # Temiz 'Sorumlu Kişi' sütununa sahip bir şablon karar bloğu seç
    template_block_rows = None
    for b_start in range(search_start, len(t_trs) - 14, 7):
        hdr_txt = get_tc_text(t_trs[b_start + 5].tc_lst[3], decisions_table)
        if "Sorumlu" in hdr_txt:
            template_block_rows = [copy.deepcopy(r) for r in t_trs[b_start:b_start + 7]]
            break
    if template_block_rows is None:
        fallback_idx = search_start if len(t_trs) >= search_start + 7 else 0
        template_block_rows = [copy.deepcopy(r) for r in t_trs[fallback_idx:fallback_idx + 7]]

    decision_cell_paras = template_block_rows[4].tc_lst[1].p_lst
    p_intro_template = copy.deepcopy(decision_cell_paras[0])
    p_bullet_template = copy.deepcopy(decision_cell_paras[1]) if len(decision_cell_paras) > 1 else None

    # Son 2 blok her zaman kapanış maddeleridir
    closing_block_1_rows = [copy.deepcopy(r) for r in t_trs[-14:-7]]
    closing_block_2_rows = [copy.deepcopy(r) for r in t_trs[-7:]]

    for tr in t_trs:
        decisions_table._tbl.remove(tr)

    # Karar 1 aynı tablodaysa en başa geri ekle
    for r in karar1_block_rows:
        decisions_table._tbl.append(r)

    def append_decision_block(sira_val, karar_no_str, gundem_konu_str, gerekce_str, karar_lines, durum_str, termin_str, sorumlu_str, use_bullets=False):
        rows = [copy.deepcopy(r) for r in template_block_rows]
        set_tc_text_preserve_style(rows[0].tc_lst[0], str(sira_val), bold=True)
        set_tc_text_preserve_style(rows[0].tc_lst[2], karar_no_str, bold=True)
        set_tc_text_preserve_style(rows[2].tc_lst[1], gundem_konu_str, bold=True)
        set_tc_text_preserve_style(rows[2].tc_lst[2], gerekce_str, bold=False)
        set_tc_multiline_decision(
            rows[4].tc_lst[1],
            karar_lines,
            p_intro_template,
            p_bullet_template if use_bullets else None
        )
        set_tc_text_preserve_style(rows[6].tc_lst[1], durum_str, bold=False)
        set_tc_text_preserve_style(rows[6].tc_lst[2], termin_str, bold=False)
        set_tc_text_preserve_style(rows[6].tc_lst[3], sorumlu_str, bold=False)
        for r in rows:
            decisions_table._tbl.append(r)

    # GEÇEN AYDAN DEVREDEN TÜM KARARLAR: Her biri ayrı blok, Sıra=2, No=YYYY-AA/002, Konu=Gündem 2. [Konu]
    for dk in devreden_list:
        konu_clean = re.sub(r'^Gündem\s*\d+\s*[.:]\s*', '', dk["konu"].strip(), flags=re.IGNORECASE)
        gundem_konu_str = f"Gündem 2. {konu_clean}"
        lines = dk["karar"].split("\n")
        append_decision_block(
            sira_val=2,
            karar_no_str=f"{karar_donem_prefix}/002",
            gundem_konu_str=gundem_konu_str,
            gerekce_str=dk["gerekce"],
            karar_lines=lines,
            durum_str=dk["durum"],
            termin_str=dk["termin"],
            sorumlu_str=dk["sorumlu"],
            use_bullets=dk.get("use_bullets", len(lines) > 1)
        )

    current_sira = 3

    # YENİ EKLENEN KARARLAR: Sıra 3'ten başlar (Gündem 3., Gündem 4...)
    for yk in yeni_kararlar_list:
        konu_clean = re.sub(r'^Gündem\s*\d+\s*[.:]\s*', '', yk["konu"].strip(), flags=re.IGNORECASE)
        gundem_konu_str = f"Gündem {current_sira}. {konu_clean}"
        lines = yk["karar"].split("\n")
        append_decision_block(
            sira_val=current_sira,
            karar_no_str=f"{karar_donem_prefix}/{current_sira:03d}",
            gundem_konu_str=gundem_konu_str,
            gerekce_str=yk["gerekce"],
            karar_lines=lines,
            durum_str=yk["durum"],
            termin_str=yk["termin"],
            sorumlu_str=yk["sorumlu"],
            use_bullets=yk.get("use_bullets", len(lines) > 1)
        )
        current_sira += 1

    # Kapanış 1: Gündeme alınması talep edilen konuların belirlenmesi,
    set_tc_text_preserve_style(closing_block_1_rows[0].tc_lst[0], str(current_sira), bold=True)
    set_tc_text_preserve_style(closing_block_1_rows[0].tc_lst[2], f"{karar_donem_prefix}/{current_sira:03d}", bold=True)
    set_tc_text_preserve_style(closing_block_1_rows[2].tc_lst[1], f"Gündem {current_sira}. Gündeme alınması talep edilen konuların belirlenmesi,", bold=True)
    for r in closing_block_1_rows:
        decisions_table._tbl.append(r)
    current_sira += 1

    # Kapanış 2: Dilek ve Temenniler
    set_tc_text_preserve_style(closing_block_2_rows[0].tc_lst[0], f"   {current_sira}", bold=True)
    set_tc_text_preserve_style(closing_block_2_rows[0].tc_lst[2], f"{karar_donem_prefix}/{current_sira:03d}", bold=True)
    set_tc_text_preserve_style(closing_block_2_rows[2].tc_lst[1], f"Gündem {current_sira}. Dilek ve Temenniler", bold=True)
    for r in closing_block_2_rows:
        decisions_table._tbl.append(r)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output

# ================= STREAMLIT ARAYÜZÜ =================
st.title("📋 İSG Kurul Tutanağı Otomasyonu")

uploaded_file = st.file_uploader("Önceki Ayın İSG Kurul Tutanağını Yükleyin (.docx)", type=["docx"])

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    if st.session_state.get("last_uploaded_name") != uploaded_file.name:
        parsed_data = parse_kurul_docx(file_bytes, uploaded_file.name)
        st.session_state.last_uploaded_name = uploaded_file.name
        st.session_state.parsed_data = parsed_data
        st.session_state.devreden_kararlar = copy.deepcopy(parsed_data["devredenler"])
        st.session_state.yeni_kararlar = []

    parsed = st.session_state.parsed_data
    st.success(f"✅ Yüklendi: **{uploaded_file.name}** | Önceki Dönem: `{parsed['eski_no']}` ({parsed['eski_tarih_str']})")

    st.markdown("##### 📅 Yeni Kurul Tarihi, Dönem ve Daire Başkanlığı")
    col_d1, col_d2, col_d3, col_d4 = st.columns([1.2, 1.1, 1.2, 1.8])

    secilen_tarih = col_d1.date_input(
        "Yeni Kurul Tarihi",
        value=parsed["default_next_date"],
        format="DD.MM.YYYY"
    )
    otomatik_donem = f"{secilen_tarih.year}-{secilen_tarih.month:02d}"
    yeni_donem = col_d2.text_input("Yeni Toplantı No", value=otomatik_donem)
    varsayilan_belge_tarihi = secilen_tarih.strftime("%d.%m.%Y") + parsed.get("tarih_saat_eki", "")
    yeni_tarih_str = col_d3.text_input("Belgedeki Tarih", value=varsayilan_belge_tarihi)
    daire_adi = col_d4.text_input(
        "İlgili Daire Başkanlığı / Birim Adı",
        value=parsed.get("birim_prefix", ""),
        placeholder="Örn: Makine İkmal Bakım ve Onarım Dairesi Başkanlığı"
    )
    ay_ismi = AYLAR_TR.get(secilen_tarih.month, "")
    karar_prefix_preview = yeni_donem.replace("/", "-").strip()

    # ÖNCEKİ KURULDAN DEVREDENLER
    st.markdown(f"##### 📌 Gözden Geçirilecek Kararlar (Geçen Aydan Devreden: {len(st.session_state.devreden_kararlar)} Madde)")
    degismeyen_var = False
    updated_devreden = []
    silinecek_devreden_idx = None

    for idx, dk in enumerate(st.session_state.devreden_kararlar):
        with st.expander(f"📌 Karar 2 ({karar_prefix_preview}/002): {dk['konu']}", expanded=True):
            c_top1, c_top2 = st.columns([5, 1])
            d_konu = c_top1.text_input("Konu", value=dk["konu"], key=f"dk_konu_{idx}")
            c_top2.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
            if c_top2.button("🗑️ Çıkar", key=f"dk_del_{idx}", help="Sonuçlanan veya devretmeyecek maddeyi çıkar", use_container_width=True):
                silinecek_devreden_idx = idx

            c_txt1, c_txt2 = st.columns(2)
            d_gerekce = c_txt1.text_area("Gerekçe", value=dk["gerekce"], height=65, key=f"dk_ger_{idx}")
            d_karar = c_txt2.text_area("Alınan Karar / Uygulama", value=dk["karar"], height=65, key=f"dk_kar_{idx}")

            # Mevcut durum henüz değiştirilmediyse kırmızı uyarı çerçevesi göster
            orijinal_d = dk.get("orijinal_durum", dk["durum"]).strip()
            mevcut_val_onizleme = st.session_state.get(f"dk_dur_{idx}", dk["durum"]).strip()
            low_onizleme = tr_lower(mevcut_val_onizleme)
            durum_degismedi = (mevcut_val_onizleme == orijinal_d) or ("bekleniyor" in low_onizleme) or ("beklenmektedir" in low_onizleme)

            if durum_degismedi:
                st.markdown("""
                <div class="durum-alert-box">
                    <b style="color: #b91c1c; font-size: 0.85rem;">🔴 DİKKAT: Mevcut Durum henüz güncellenmedi! Lütfen aşağıdaki kutudan güncelleyin.</b>
                </div>
                """, unsafe_allow_html=True)
            else:
                st.markdown("""
                <div class="durum-ok-box">
                    <b style="color: #15803d; font-size: 0.85rem;">✅ Mevcut Durum güncellendi.</b>
                </div>
                """, unsafe_allow_html=True)

            c1, c2, c3 = st.columns([2, 1.2, 1.8])
            d_durum = c1.text_input("Mevcut Durum", value=dk["durum"], key=f"dk_dur_{idx}")

            low_durum = tr_lower(d_durum)
            if (d_durum.strip() == orijinal_d) or ("bekleniyor" in low_durum) or ("beklenmektedir" in low_durum):
                degismeyen_var = True

            d_termin = c2.text_input("Termin", value=dk["termin"], key=f"dk_ter_{idx}")
            d_sorumlu = c3.text_input("Sorumlu Kişi", value=dk["sorumlu"], key=f"dk_sor_{idx}")

            updated_devreden.append({
                "konu": d_konu,
                "gerekce": d_gerekce,
                "karar": d_karar,
                "durum": d_durum,
                "termin": d_termin,
                "sorumlu": d_sorumlu,
                "use_bullets": dk.get("use_bullets", True)
            })

    if silinecek_devreden_idx is not None:
        st.session_state.devreden_kararlar.pop(silinecek_devreden_idx)
        st.rerun()

    if degismeyen_var:
        st.error("🚨 **Mevcut durumu değiştirmeyecek misin?** Geçen ayki karar(lar)ın Mevcut Durum alanı henüz güncellenmemiş görünüyor! İndirmeden önce kontrol edin.")

    # KOMPAKT YENİ KARAR EKLEME FORMU
    st.markdown("##### ➕ Yeni Karar Ekle (Gündem 3 ve Sonrasından Başlayacak)")
    with st.form("yeni_karar_ekle_form", clear_on_submit=True):
        yk_konu = st.text_input("Yeni Karar Konusu", placeholder="Örn: Yağışlı Havalarda Elektrik Tesisatı ve Ekipman Risklerinin Önlenmesi")

        col_txt1, col_txt2 = st.columns(2)
        yk_gerekce = col_txt1.text_area("Gerekçe", height=70, placeholder="Kararın gerekçesini yazın...")
        yk_karar = col_txt2.text_area("Alınan Karar / Uygulama", height=70, placeholder="Alınan karar maddelerini yazın...")

        fc1, fc2, fc3, fc4 = st.columns([1.8, 1.2, 1.8, 1.2])
        yk_durum = fc1.text_input("Mevcut Durum", value="Uygulama sonucu bekleniyor.")
        yk_termin = fc2.text_input("Termin", value="İvedilikle")
        yk_sorumlu = fc3.text_input("Sorumlu Kişi", value="Üst İşveren")

        fc4.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
        submitted = fc4.form_submit_button("➕ Karar Ekle", use_container_width=True)
        if submitted:
            if yk_konu.strip():
                st.session_state.yeni_kararlar.append({
                    "konu": yk_konu.strip(),
                    "gerekce": yk_gerekce.strip(),
                    "karar": yk_karar.strip(),
                    "durum": yk_durum.strip(),
                    "termin": yk_termin.strip(),
                    "sorumlu": yk_sorumlu.strip()
                })
                st.rerun()

    # Eklenen yeni kararların listesi
    updated_yeni_kararlar = []
    if st.session_state.yeni_kararlar:
        for y_idx, yk in enumerate(st.session_state.yeni_kararlar):
            sira_no = 3 + y_idx
            with st.expander(f"🆕 Karar {sira_no} ({karar_prefix_preview}/{sira_no:03d}): {yk['konu']}", expanded=True):
                e_konu = st.text_input("Konu", value=yk["konu"], key=f"yk_konu_{y_idx}")
                ec_txt1, ec_txt2 = st.columns(2)
                e_gerekce = ec_txt1.text_area("Gerekçe", value=yk["gerekce"], height=65, key=f"yk_ger_{y_idx}")
                e_karar = ec_txt2.text_area("Alınan Karar / Uygulama", value=yk["karar"], height=65, key=f"yk_kar_{y_idx}")

                ec1, ec2, ec3, ec4 = st.columns([1.8, 1.2, 1.8, 1.2])
                e_durum = ec1.text_input("Mevcut Durum", value=yk["durum"], key=f"yk_dur_{y_idx}")
                e_termin = ec2.text_input("Termin", value=yk["termin"], key=f"yk_ter_{y_idx}")
                e_sorumlu = ec3.text_input("Sorumlu Kişi", value=yk["sorumlu"], key=f"yk_sor_{y_idx}")

                ec4.markdown("<div style='height: 24px;'></div>", unsafe_allow_html=True)
                if ec4.button("🗑️ Sil", key=f"yk_del_{y_idx}", use_container_width=True):
                    st.session_state.yeni_kararlar.pop(y_idx)
                    st.rerun()

                updated_yeni_kararlar.append({
                    "konu": e_konu,
                    "gerekce": e_gerekce,
                    "karar": e_karar,
                    "durum": e_durum,
                    "termin": e_termin,
                    "sorumlu": e_sorumlu
                })

    # Çıktı Alma Alanı
    st.markdown("<div style='height: 12px;'></div>", unsafe_allow_html=True)
    output_docx = build_updated_kurul_docx(
        file_bytes,
        yeni_donem.strip(),
        yeni_tarih_str.strip(),
        updated_devreden,
        updated_yeni_kararlar
    )
    temiz_daire = daire_adi.strip()
    prefix_str = f"{temiz_daire} " if temiz_daire else ""
    out_filename = f"{prefix_str}{karar_prefix_preview} {ay_ismi} İSG Kurul Tutanağı.docx".replace("  ", " ").strip()

    st.download_button(
        label=f"📥 Yeni Tutanağı Oluştur ve İndir ({out_filename})",
        data=output_docx,
        file_name=out_filename,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True
    )
