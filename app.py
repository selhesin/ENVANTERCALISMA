import gc
import io
import os
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET

import gdown
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

os.makedirs(".streamlit", exist_ok=True)
_cfg_path = os.path.join(".streamlit", "config.toml")
if not os.path.exists(_cfg_path):
    with open(_cfg_path, "w", encoding="utf-8") as _f:
        _f.write("[server]\nmaxUploadSize = 2048\nmaxMessageSize = 2048\n")

st.set_page_config(
    page_title="e-Defter & Satış Faturası Envanter ve Denetim Portalı",
    page_icon="📊",
    layout="wide",
)

# =========================================================
# GİRİŞ / ŞİFRE KORUMASI (ŞİFRE: 1903)
# =========================================================
GIRIS_SIFRESI = "1903"

if "auth_ok" not in st.session_state:
    st.session_state.auth_ok = False

if not st.session_state.auth_ok:
    st.markdown("## e-Defter & Satış Faturası Envanter ve Denetim Portalı")
    st.caption("Devam etmek için erişim şifresini girin.")

    _, mid_col, _ = st.columns([1, 1.3, 1])
    with mid_col:
        with st.form("login_form", clear_on_submit=False):
            sifre_girisi = st.text_input("Şifre", type="password", placeholder="Şifreyi girin")
            giris_butonu = st.form_submit_button("Giriş Yap", type="primary", use_container_width=True)

        if giris_butonu:
            if sifre_girisi == GIRIS_SIFRESI:
                st.session_state.auth_ok = True
                st.rerun()
            else:
                st.error("Hatalı şifre. Lütfen tekrar deneyin.")

    st.stop()


# =========================================================
# SAYI BİÇİMLENDİRME (ONDALIK & BİNLİK AYRILMIŞ: 1.234.567,89)
# =========================================================
def _tr_fmt(val, decimals=2):
    if val is None or pd.isna(val):
        return ""
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    s = f"{num:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _format_df_ondalik(df, num_cols=None, int_cols=None, decimals=2, max_rows=5000):
    if df is None or df.empty:
        return df
    out = df.head(max_rows).copy()
    num_cols = set(num_cols or [])
    int_cols = set(int_cols or [])
    for col in out.columns:
        if col in int_cols:
            out[col] = out[col].apply(
                lambda v: f"{int(round(float(v))):,}".replace(",", ".")
                if pd.notna(v) and str(v).strip() != ""
                else ""
            )
        elif col in num_cols or pd.api.types.is_float_dtype(out[col]):
            out[col] = out[col].apply(
                lambda v: _tr_fmt(v, decimals=decimals)
                if pd.notna(v) and isinstance(v, (int, float))
                else v
            )
    return out


# =========================================================
# 1. BELLEK DOSTU STREAMING (iterparse) XML AYRIŞTIRICILAR
# =========================================================
def _local(tag):
    return tag.split("}")[-1] if tag else ""


def _to_float(val):
    if val is None:
        return 0.0
    s = str(val).strip().replace(" ", "").replace(",", ".")
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _norm_kod(kod):
    if not kod:
        return ""
    return re.sub(r"[^0-9A-Za-z]", "", str(kod)).upper()


def _temiz_cari_adi(sub_desc, main_desc, desc, ekstra_taraflar):
    adaylar = []
    if sub_desc and sub_desc.strip().upper() not in {"ALICILAR", "SATICILAR", "BANKALAR"}:
        adaylar.append(sub_desc.strip())
    for t in ekstra_taraflar:
        if t and t.strip() not in adaylar:
            adaylar.append(t.strip())
    if desc and desc.strip() not in adaylar:
        adaylar.append(desc.strip())
    if sub_desc and sub_desc.strip() not in adaylar:
        adaylar.append(sub_desc.strip())
    if main_desc and main_desc.strip() not in adaylar:
        adaylar.append(main_desc.strip())
    return " | ".join(adaylar[:2]) if adaylar else ""


def _parse_party_info(party_wrapper):
    vkn = ""
    unvan = ""
    if party_wrapper is None:
        return vkn, unvan
    for el in party_wrapper.iter():
        ln = _local(el.tag)
        txt = (el.text or "").strip()
        if ln == "ID" and txt and not vkn:
            scheme = (el.attrib.get("schemeID") or "").upper()
            if scheme in {"VKN", "TCKN"} or txt.isdigit():
                vkn = txt
        elif ln == "Name" and txt and not unvan:
            unvan = txt
    return vkn, unvan


def iterparse_yevmiye_stream(file_obj, kaynak_adi):
    satirlar = []
    cur_entry_no = ""
    cur_entry_date = ""
    taraf_etiketleri = {
        "partyname", "organizationname", "suppliername", "customername",
        "accountantname", "identifier", "partyid", "entityname", "name"
    }

    context = ET.iterparse(file_obj, events=("end",))
    for _, elem in context:
        ln = _local(elem.tag)

        if ln == "entryHeader":
            for h in elem.iter():
                hl, ht = _local(h.tag), (h.text or "").strip()
                if hl in {"entryNumber", "EntryNumber"} and ht:
                    cur_entry_no = ht
                elif hl in {"enteredDate", "entryDate", "EntryDate", "creationDate"} and ht:
                    cur_entry_date = ht
            elem.clear()

        elif ln == "entryDetail":
            main_id = sub_id = main_desc = sub_desc = desc = line_no = ""
            amt = 0.0
            dc = ""
            p_date = cur_entry_date
            ekstra_taraflar = []

            for d in elem.iter():
                dl = _local(d.tag)
                dl_low = dl.lower()
                dt = (d.text or "").strip()

                if dl in {"lineNumber", "lineNumberCounter"} and not line_no and dt:
                    line_no = dt
                elif dl in {"accountMainID", "AccountMainID"} and dt:
                    main_id = dt
                elif dl in {"accountSubID", "AccountSubID"} and dt:
                    sub_id = dt
                elif dl in {"accountMainDescription", "AccountMainDescription"} and dt and not main_desc:
                    main_desc = dt
                elif dl in {"accountSubDescription", "AccountSubDescription"} and dt and not sub_desc:
                    sub_desc = dt
                elif dl in {"amount", "Amount"} and dt:
                    amt = _to_float(dt)
                elif dl in {"debitCreditCode", "DebitCreditCode"} and dt:
                    dc = dt.upper()
                elif dl in {"postingDate", "lineDate", "entryDate", "PostingDate"} and dt:
                    p_date = dt
                elif dl in {"detail", "description", "Description"} and dt:
                    desc = dt
                elif dl_low in taraf_etiketleri and dt and len(dt) > 1:
                    if dt not in ekstra_taraflar:
                        ekstra_taraflar.append(dt)

            acc_clean = re.sub(r"[^0-9A-Za-z.]", "", (sub_id or main_id)).strip(".")
            if acc_clean:
                if dc in {"D", "B", "BORC", "BORÇ", "DEBIT", "1"}:
                    debit, credit = amt, 0.0
                elif dc in {"C", "A", "ALACAK", "CREDIT", "2"}:
                    debit, credit = 0.0, amt
                else:
                    debit, credit = (amt, 0.0) if amt >= 0 else (0.0, abs(amt))

                hesap_adi_birlesik = sub_desc or main_desc
                cari_bilgisi = _temiz_cari_adi(sub_desc, main_desc, desc, ekstra_taraflar)

                satirlar.append({
                    "Kaynak": kaynak_adi,
                    "Yevmiye_No": str(cur_entry_no).strip(),
                    "Tarih": p_date,
                    "Yil": p_date[:4] if len(p_date) >= 4 else "Bilinmiyor",
                    "Ay": p_date[:7] if len(p_date) >= 7 else "Bilinmiyor",
                    "Satir_No": line_no,
                    "Hesap_Kodu": acc_clean,
                    "Norm_Kod": _norm_kod(acc_clean),
                    "Ana_Hesap": acc_clean.split(".")[0][:3],
                    "Hesap_Adi": hesap_adi_birlesik,
                    "Cari_veya_Taraf": cari_bilgisi,
                    "Borc": round(debit, 2),
                    "Alacak": round(credit, 2),
                    "Aciklama": desc,
                })
            elem.clear()

        elif ln in {"JournalEntryLine", "EntryLine", "Satir", "Hareket"}:
            acc_code = acc_name = desc = cari_txt = ""
            line_date = cur_entry_date
            debit = credit = 0.0
            for l_el in elem.iter():
                ll, lt = _local(l_el.tag).lower(), (l_el.text or "").strip()
                if ll in {"accountmainid", "accountid", "accountsubid", "hesapkodu", "hesap_kodu"} and not acc_code and lt:
                    acc_code = lt
                elif ll in {"accountmaindescription", "accountdescription", "hesapadi", "hesap_adi", "title"} and not acc_name and lt:
                    acc_name = lt
                elif ll in {"cari", "cariadi", "cari_adi", "unvan", "musteri", "tedarikci", "partyname"} and not cari_txt and lt:
                    cari_txt = lt
                elif ll in {"debitamount", "borc", "borç"} and lt:
                    debit = _to_float(lt)
                elif ll in {"creditamount", "alacak"} and lt:
                    credit = _to_float(lt)
                elif ll in {"description", "detail", "aciklama", "açıklama"} and not desc and lt:
                    desc = lt
                elif ll in {"postingdate", "linedate", "date", "tarih"} and lt:
                    line_date = lt

            acc_clean = re.sub(r"[^0-9A-Za-z.]", "", acc_code).strip(".")
            if acc_clean:
                satirlar.append({
                    "Kaynak": kaynak_adi,
                    "Yevmiye_No": str(cur_entry_no).strip(),
                    "Tarih": line_date,
                    "Yil": line_date[:4] if len(line_date) >= 4 else "Bilinmiyor",
                    "Ay": line_date[:7] if len(line_date) >= 7 else "Bilinmiyor",
                    "Satir_No": "",
                    "Hesap_Kodu": acc_clean,
                    "Norm_Kod": _norm_kod(acc_clean),
                    "Ana_Hesap": acc_clean.split(".")[0][:3],
                    "Hesap_Adi": acc_name,
                    "Cari_veya_Taraf": cari_txt or desc or acc_name,
                    "Borc": round(debit, 2),
                    "Alacak": round(credit, 2),
                    "Aciklama": desc,
                })
            elem.clear()

    return satirlar


def iterparse_fatura_stream(file_obj, kaynak_adi):
    fatura_no = fatura_tarihi = fatura_tipi = senaryo = ""
    para_birimi = "TRY"
    satici_vkn = satici_adi = alici_vkn = alici_adi = ""
    matrah_top = kdv_top = genel_top = 0.0
    kalem_ham = []
    is_invoice = False

    context = ET.iterparse(file_obj, events=("start", "end"))
    depth = 0
    for event, elem in context:
        ln = _local(elem.tag)
        if event == "start":
            if depth == 0 and ln == "Invoice":
                is_invoice = True
            depth += 1
            continue

        depth -= 1
        if not is_invoice:
            if depth <= 1:
                elem.clear()
            continue

        if ln in {"UBLExtensions", "AdditionalDocumentReference", "Signature", "EmbeddedDocumentBinaryObject"}:
            elem.clear()
            continue

        if depth == 1:
            ctxt = (elem.text or "").strip()
            if ln == "ID" and ctxt and not fatura_no:
                fatura_no = ctxt
            elif ln == "IssueDate" and ctxt and not fatura_tarihi:
                fatura_tarihi = ctxt
            elif ln == "InvoiceTypeCode" and ctxt and not fatura_tipi:
                fatura_tipi = ctxt
            elif ln == "ProfileID" and ctxt and not senaryo:
                senaryo = ctxt
            elif ln == "DocumentCurrencyCode" and ctxt:
                para_birimi = ctxt
            elif ln == "AccountingSupplierParty":
                satici_vkn, satici_adi = _parse_party_info(elem)
            elif ln == "AccountingCustomerParty":
                alici_vkn, alici_adi = _parse_party_info(elem)
            elif ln == "TaxTotal":
                for t_el in elem:
                    if _local(t_el.tag) == "TaxAmount":
                        kdv_top = _to_float(t_el.text)
            elif ln == "LegalMonetaryTotal":
                for m_el in elem:
                    mln = _local(m_el.tag)
                    if mln == "TaxExclusiveAmount":
                        matrah_top = _to_float(m_el.text)
                    elif mln == "PayableAmount":
                        genel_top = _to_float(m_el.text)
            elif ln == "InvoiceLine":
                satir_no = birim_kod = mal_adi = stok_kodu = ""
                miktar = satir_tutar = satir_kdv = kdv_oran = birim_fiyat = 0.0
                for sub in elem:
                    sln = _local(sub.tag)
                    if sln == "ID":
                        satir_no = (sub.text or "").strip()
                    elif sln == "InvoicedQuantity":
                        miktar = _to_float(sub.text)
                        birim_kod = (sub.attrib.get("unitCode") or "").strip()
                    elif sln == "LineExtensionAmount":
                        satir_tutar = _to_float(sub.text)
                    elif sln == "TaxTotal":
                        for tx in sub.iter():
                            txln = _local(tx.tag)
                            if txln == "TaxAmount" and satir_kdv == 0.0:
                                satir_kdv = _to_float(tx.text)
                            elif txln == "Percent" and kdv_oran == 0.0:
                                kdv_oran = _to_float(tx.text)
                    elif sln == "Item":
                        for it in sub.iter():
                            itln = _local(it.tag)
                            if itln == "Name" and not mal_adi:
                                mal_adi = (it.text or "").strip()
                            elif itln == "SellersItemIdentification":
                                for sid in it:
                                    if _local(sid.tag) == "ID" and (sid.text or "").strip():
                                        stok_kodu = (sid.text or "").strip()
                    elif sln == "Price":
                        for pr in sub.iter():
                            if _local(pr.tag) == "PriceAmount":
                                birim_fiyat = _to_float(pr.text)

                kalem_ham.append({
                    "Satir_No": satir_no,
                    "Stok_Kodu": stok_kodu or "KODSUZ",
                    "Norm_Kod": _norm_kod(stok_kodu),
                    "Mal_Hizmet_Adi": mal_adi,
                    "Miktar": round(miktar, 4),
                    "Birim_Kodu": birim_kod,
                    "Birim_Fiyat": round(birim_fiyat, 4),
                    "Matrah_TL": round(satir_tutar, 2),
                    "KDV_Orani": round(kdv_oran, 2),
                    "KDV_TL": round(satir_kdv, 2),
                    "Toplam_TL": round(satir_tutar + satir_kdv, 2),
                })
            elem.clear()

    if not is_invoice:
        return [], []

    baslik = {
        "Kaynak": kaynak_adi,
        "Fatura_No": fatura_no,
        "Fatura_Tarihi": fatura_tarihi,
        "Yil": fatura_tarihi[:4] if len(fatura_tarihi) >= 4 else "Bilinmiyor",
        "Ay": fatura_tarihi[:7] if len(fatura_tarihi) >= 7 else "Bilinmiyor",
        "Fatura_Tipi": fatura_tipi,
        "Senaryo": senaryo,
        "Satici_VKN": satici_vkn,
        "Satici_Unvan": satici_adi,
        "Alici_VKN": alici_vkn,
        "Alici_Unvan": alici_adi,
        "Para_Birimi": para_birimi,
        "Matrah_TL": round(matrah_top, 2),
        "KDV_TL": round(kdv_top, 2),
        "Genel_Toplam_TL": round(genel_top, 2),
    }

    for k in kalem_ham:
        k["Kaynak"] = kaynak_adi
        k["Fatura_No"] = fatura_no
        k["Fatura_Tarihi"] = fatura_tarihi
        k["Yil"] = baslik["Yil"]
        k["Ay"] = baslik["Ay"]
        k["Fatura_Tipi"] = fatura_tipi
        k["Satici_VKN"] = satici_vkn
        k["Satici_Unvan"] = satici_adi
        k["Alici_VKN"] = alici_vkn
        k["Alici_Unvan"] = alici_adi

    return [baslik], kalem_ham


def _stream_zip_or_xml(file_obj, file_name, mode, out_yev, out_fat_b, out_fat_k):
    fn_low = file_name.lower()
    if fn_low.endswith(".zip"):
        with zipfile.ZipFile(file_obj) as zf:
            for info in zf.infolist():
                if info.is_dir():
                    continue
                inner_name = info.filename
                rp = f"{file_name}::{inner_name}"
                if inner_name.lower().endswith(".zip"):
                    with zf.open(info) as z_inner:
                        inner_bytes = io.BytesIO(z_inner.read())
                    _stream_zip_or_xml(inner_bytes, rp, mode, out_yev, out_fat_b, out_fat_k)
                    inner_bytes.close()
                elif inner_name.lower().endswith(".xml"):
                    with zf.open(info) as xml_stream:
                        if mode == "edefter":
                            out_yev.extend(iterparse_yevmiye_stream(xml_stream, rp))
                        else:
                            fb, fk = iterparse_fatura_stream(xml_stream, rp)
                            out_fat_b.extend(fb)
                            out_fat_k.extend(fk)
    elif fn_low.endswith(".xml"):
        if mode == "edefter":
            out_yev.extend(iterparse_yevmiye_stream(file_obj, file_name))
        else:
            fb, fk = iterparse_fatura_stream(file_obj, file_name)
            out_fat_b.extend(fb)
            out_fat_k.extend(fk)


def _drive_zip_isle(drive_input, mode, out_yev, out_fat_b, out_fat_k):
    temiz = (drive_input or "").strip()
    if not temiz:
        return
    with tempfile.NamedTemporaryFile(suffix=".zip", delete=False) as tmp:
        tmp_path = tmp.name
    try:
        indirilen = gdown.download(url=temiz, output=tmp_path, quiet=True, fuzzy=True)
        if indirilen and os.path.exists(indirilen):
            with open(indirilen, "rb") as f_zip:
                _stream_zip_or_xml(
                    f_zip,
                    f"drive::{os.path.basename(indirilen)}",
                    mode,
                    out_yev,
                    out_fat_b,
                    out_fat_k,
                )
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


# =========================================================
# 2. DASHBOARD EXCEL OLUŞTURMA (HAM YEVMİYE YOK; MUAVİN DAHİL)
# =========================================================
def build_envanter_excel_bytes(
    devir_kontrol_df, fatura_stok_ozet_df, aylik_envanter_df,
    kod_mutabakat_df, fiyat_sapma_df, gelir_tablosu_df,
    bilanco_df, ters_bakiyeler_df, cari_analiz_df,
    mizan_df, muavin_cikti_df, sorgu_df, kpi_dict,
):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame().to_excel(writer, sheet_name="0_Dashboard", index=False)
        devir_kontrol_df.to_excel(writer, sheet_name="1_Envanter_Devir", index=False)
        fatura_stok_ozet_df.to_excel(writer, sheet_name="2_Satis_Fatura_Kalemleri", index=False)
        aylik_envanter_df.to_excel(writer, sheet_name="3_Aylik_Stok_Satis", index=False)
        kod_mutabakat_df.to_excel(writer, sheet_name="4_Stok_Hesap_Eslestirme", index=False)
        fiyat_sapma_df.to_excel(writer, sheet_name="5_Birim_Fiyat_Sapma", index=False)
        gelir_tablosu_df.to_excel(writer, sheet_name="6_Gelir_Tablosu", index=False)
        bilanco_df.to_excel(writer, sheet_name="7_Bilanco", index=False)
        ters_bakiyeler_df.to_excel(writer, sheet_name="8_Ters_Bakiyeler", index=False)
        cari_analiz_df.to_excel(writer, sheet_name="9_Cari_Analiz", index=False)
        mizan_df.to_excel(writer, sheet_name="10_Mizan", index=False)
        muavin_cikti_df.head(1_000_000).to_excel(writer, sheet_name="Muavin", index=False)
        sorgu_df.to_excel(writer, sheet_name="12_Sorgulanan_Yevmiye", index=False)

    buf.seek(0)
    wb = load_workbook(buf)

    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    profit_fill = PatternFill(start_color="1E6B52", end_color="1E6B52", fill_type="solid")
    warn_fill = PatternFill(start_color="9B2C2C", end_color="9B2C2C", fill_type="solid")
    kpi_bg = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
    zebra_fill = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    sec_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    kpi_lbl_font = Font(name="Calibri", size=9, bold=True, color="4A5568")
    kpi_val_font = Font(name="Calibri", size=12, bold=True, color="1B365D")
    body_font = Font(name="Calibri", size=10, bold=False, color="1A202C")
    thin = Side(border_style="thin", color="CBD5E0")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        if ws.title == "0_Dashboard":
            continue
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        for c in range(1, ws.max_column + 1):
            hc = ws.cell(1, c)
            hc.fill = warn_fill if ws.title in {"8_Ters_Bakiyeler", "5_Birim_Fiyat_Sapma"} else (profit_fill if "Envanter" in ws.title or "Stok" in ws.title or "Fatura" in ws.title else navy_fill)
            hc.font = hdr_font
            hc.alignment = Alignment(horizontal="center", vertical="center")
            hc.border = bdr

        stil_satir_limiti = min(ws.max_row, 5000 if ws.title == "Muavin" else 25000)
        for r in range(2, stil_satir_limiti + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                cell.font = body_font
                cell.border = bdr
                if r % 2 == 1:
                    cell.fill = zebra_fill
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")

        for c in range(1, ws.max_column + 1):
            col_l = get_column_letter(c)
            ornek_satir = min(ws.max_row, 200)
            w = max([len(str(ws.cell(r, c).value or "")) for r in range(1, ornek_satir + 1)] + [12])
            ws.column_dimensions[col_l].width = min(w + 4, 48)

    dash = wb["0_Dashboard"]
    dash.merge_cells("A1:H1")
    dash["A1"] = "E-DEFTER & SATIŞ FATURASI ENVANTER, DEVİR KONTROLÜ & DENETİM DASHBOARD"
    dash["A1"].fill = navy_fill
    dash["A1"].font = title_font
    dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    dash.row_dimensions[1].height = 30

    kpis = [
        ("A3:B3", "A4:B4", "DÖNEM SONU ENVANTER (15x - TL)", kpi_dict["donem_sonu_stok"]),
        ("C3:D3", "C4:D4", "SATIŞLARDA ENVANTER AZALIŞI (TL)", kpi_dict["satis_envanter_azalisi"]),
        ("E3:F3", "E4:F4", "NET SATIŞLAR (600-610 - TL)", kpi_dict["net_satislar"]),
        ("G3:H3", "G4:H4", "SATIŞ FATURA XML MATRAHI (TL)", kpi_dict["xml_satis_matrah"]),
    ]
    for lr, vr, lt, vn in kpis:
        dash.merge_cells(lr)
        dash.merge_cells(vr)
        dash[lr.split(":")[0]] = lt
        dash[lr.split(":")[0]].font = kpi_lbl_font
        vc = dash[vr.split(":")[0]]
        vc.value = round(float(vn), 2)
        vc.font = kpi_val_font
        vc.number_format = "#,##0.00"
        for rng in (lr, vr):
            sc, ec = rng.split(":")
            for rr in range(dash[sc].row, dash[ec].row + 1):
                for cc in range(dash[sc].column, dash[ec].column + 1):
                    dash.cell(rr, cc).fill = kpi_bg
                    dash.cell(rr, cc).border = bdr
                    dash.cell(rr, cc).alignment = Alignment(horizontal="center", vertical="center")

    dash.merge_cells("A6:H6")
    dash["A6"] = "YILLAR ARASI ENVANTER DEVİR KONTROLÜ (DÖNEM SONU ↔ ERTESİ YIL DÖNEM BAŞI)"
    dash["A6"].fill = profit_fill
    dash["A6"].font = sec_font

    if not devir_kontrol_df.empty:
        for idx_c, col_name in enumerate(devir_kontrol_df.columns[:8], start=1):
            c_cell = dash.cell(7, idx_c, col_name)
            c_cell.fill = navy_fill
            c_cell.font = hdr_font
            c_cell.alignment = Alignment(horizontal="center", vertical="center")
            c_cell.border = bdr
        for i_r, (_, row_d) in enumerate(devir_kontrol_df.head(10).iterrows()):
            rr = 8 + i_r
            for idx_c, col_name in enumerate(devir_kontrol_df.columns[:8], start=1):
                val = row_d[col_name]
                cell = dash.cell(rr, idx_c, float(val) if isinstance(val, (int, float)) else val)
                cell.font = body_font
                cell.border = bdr
                if isinstance(val, (int, float)):
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")

    ws_ay = wb["3_Aylik_Stok_Satis"]
    if ws_ay.max_row >= 2:
        bc = BarChart()
        bc.title = "Aylık Net Satışlar, Stok Azalışı & Dönem Sonu Envanter (TL)"
        bc.add_data(Reference(ws_ay, min_col=2, max_col=4, min_row=1, max_row=ws_ay.max_row), titles_from_data=True)
        bc.set_categories(Reference(ws_ay, min_col=1, min_row=2, max_row=ws_ay.max_row))
        bc.width, bc.height = 18, 9
        dash.add_chart(bc, "A20")

    for c_i, w_v in {1: 18, 2: 20, 3: 20, 4: 20, 5: 20, 6: 20, 7: 20, 8: 22}.items():
        dash.column_dimensions[get_column_letter(c_i)].width = w_v

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# =========================================================
# 3. STREAMLIT PORTAL ARAYÜZÜ
# =========================================================
st.title("e-Defter & Satış Faturası Envanter ve Denetim Portalı")
st.caption("Limit: 2 GB (2048 MB) | Drive ZIP Linki, Dosya Yükleme ve Yerel Klasör Akış İşleme")

for key_name, default_val in [
    ("yev_df", pd.DataFrame()),
    ("fat_baslik_df", pd.DataFrame()),
    ("fat_kalem_df", pd.DataFrame()),
    ("sorgu_kayitlari", []),
    ("excel_bytes_cache", None),
]:
    if key_name not in st.session_state:
        st.session_state[key_name] = default_val

with st.sidebar:
    st.header("Firma & Denetim Ayarları")
    firma_vkn = st.text_input(
        "Kendi Firma VKN/TCKN",
        value="1380325152",
        help="Yüklenen faturaların satış mı alış mı olduğunu VKN üzerinden ayırmak için kullanılır.",
    )
    sapma_esigi_pct = st.slider(
        "Birim Fiyat Sapma Eşiği (%)",
        min_value=15,
        max_value=90,
        value=40,
    )
    st.divider()
    st.subheader("Google Drive ZIP Linkleri")
    edefter_drive_link = st.text_input("e-Defter ZIP Drive Linki", placeholder="https://drive.google.com/file/d/...")
    fatura_drive_link = st.text_input("Satış Faturaları ZIP Drive Linki", placeholder="https://drive.google.com/file/d/...")

    st.divider()
    st.subheader("Yerel Klasör Yolu (Opsiyonel)")
    yerel_edefter_klasor = st.text_input("e-Defter Klasör Yolu", placeholder=r"C:\Veriler\eDefter_2023_2024")
    yerel_fatura_klasor = st.text_input("Satış Faturası Klasör Yolu", placeholder=r"C:\Veriler\Satis_Faturalari")

    if st.button("Belleği Temizle / Sıfırla", use_container_width=True):
        st.session_state.yev_df = pd.DataFrame()
        st.session_state.fat_baslik_df = pd.DataFrame()
        st.session_state.fat_kalem_df = pd.DataFrame()
        st.session_state.sorgu_kayitlari = []
        st.session_state.excel_bytes_cache = None
        gc.collect()
        st.rerun()

    if st.button("Oturumu Kilitle", use_container_width=True):
        st.session_state.auth_ok = False
        st.rerun()

up_col1, up_col2 = st.columns(2)
with up_col1:
    yuklenen_edefter = st.file_uploader(
        "1) e-Defter Yevmiye (-Y-) XML / ZIP Dosyalarını Yükleyin",
        type=["xml", "zip"],
        accept_multiple_files=True,
        key="edefter_uploader",
    )
with up_col2:
    yuklenen_faturalar = st.file_uploader(
        "2) Satış Faturası XML / ZIP Dosyalarını Yükleyin",
        type=["xml", "zip"],
        accept_multiple_files=True,
        key="satis_fatura_uploader",
    )

analiz_baslat = st.button("Verileri İşle ve Analizi Başlat / Güncelle", type="primary")

if analiz_baslat:
    yev_list, fat_b_list, fat_k_list = [], [], []
    prog = st.progress(0, text="Dosyalar sırayla akış halinde okunuyor...")

    edefter_kaynaklar = list(yuklenen_edefter or [])
    if yerel_edefter_klasor and os.path.exists(yerel_edefter_klasor):
        for root_d, _, fnames in os.walk(yerel_edefter_klasor):
            for fn in sorted(fnames):
                if fn.lower().endswith((".xml", ".zip")):
                    edefter_kaynaklar.append(os.path.join(root_d, fn))

    fatura_kaynaklar = list(yuklenen_faturalar or [])
    if yerel_fatura_klasor and os.path.exists(yerel_fatura_klasor):
        for root_d, _, fnames in os.walk(yerel_fatura_klasor):
            for fn in sorted(fnames):
                if fn.lower().endswith((".xml", ".zip")):
                    fatura_kaynaklar.append(os.path.join(root_d, fn))

    drive_adim = (1 if edefter_drive_link.strip() else 0) + (1 if fatura_drive_link.strip() else 0)
    toplam_adim = max(len(edefter_kaynaklar) + len(fatura_kaynaklar) + drive_adim, 1)
    adim = 0

    for item in edefter_kaynaklar:
        adim += 1
        if isinstance(item, str):
            prog.progress(min(adim / toplam_adim, 1.0), text=f"e-Defter okunuyor: {os.path.basename(item)}")
            with open(item, "rb") as f_disk:
                _stream_zip_or_xml(f_disk, os.path.basename(item), "edefter", yev_list, fat_b_list, fat_k_list)
        else:
            prog.progress(min(adim / toplam_adim, 1.0), text=f"e-Defter okunuyor: {item.name}")
            item.seek(0)
            _stream_zip_or_xml(item, item.name, "edefter", yev_list, fat_b_list, fat_k_list)

    if edefter_drive_link.strip():
        adim += 1
        prog.progress(min(adim / toplam_adim, 1.0), text="e-Defter ZIP Drive üzerinden çekiliyor...")
        _drive_zip_isle(edefter_drive_link, "edefter", yev_list, fat_b_list, fat_k_list)

    for item in fatura_kaynaklar:
        adim += 1
        if isinstance(item, str):
            if adim % 50 == 0 or adim == toplam_adim:
                prog.progress(min(adim / toplam_adim, 1.0), text=f"Fatura okunuyor ({adim}/{toplam_adim}): {os.path.basename(item)}")
            with open(item, "rb") as f_disk:
                _stream_zip_or_xml(f_disk, os.path.basename(item), "fatura", yev_list, fat_b_list, fat_k_list)
        else:
            if adim % 50 == 0 or adim == toplam_adim:
                prog.progress(min(adim / toplam_adim, 1.0), text=f"Fatura okunuyor ({adim}/{toplam_adim}): {item.name}")
            item.seek(0)
            _stream_zip_or_xml(item, item.name, "fatura", yev_list, fat_b_list, fat_k_list)

    if fatura_drive_link.strip():
        adim += 1
        prog.progress(min(adim / toplam_adim, 1.0), text="Satış faturaları ZIP Drive üzerinden çekiliyor...")
        _drive_zip_isle(fatura_drive_link, "fatura", yev_list, fat_b_list, fat_k_list)

    prog.empty()

    if yev_list:
        df_y = pd.DataFrame(yev_list)
        for c_cat in ["Yil", "Ay", "Ana_Hesap"]:
            df_y[c_cat] = df_y[c_cat].astype("category")
        st.session_state.yev_df = df_y
        del yev_list
    if fat_b_list:
        st.session_state.fat_baslik_df = pd.DataFrame(fat_b_list)
        del fat_b_list
    if fat_k_list:
        df_fk = pd.DataFrame(fat_k_list)
        for c_cat in ["Yil", "Ay", "Birim_Kodu", "Fatura_Tipi"]:
            df_fk[c_cat] = df_fk[c_cat].astype("category")
        st.session_state.fat_kalem_df = df_fk
        del fat_k_list

    st.session_state.excel_bytes_cache = None
    gc.collect()

yev_df = st.session_state.yev_df
fat_baslik_df = st.session_state.fat_baslik_df
fat_kalem_df = st.session_state.fat_kalem_df

if yev_df.empty and fat_kalem_df.empty:
    st.info("Dosyaları seçin veya Drive ZIP linki girin; ardından **Verileri İşle ve Analizi Başlat / Güncelle** butonuna basın.")
    st.stop()

# =========================================================
# 4. SATIŞ FATURASI KALEM ANALİZİ & BİRİM FİYAT SAPMA KONTROLÜ
# =========================================================
if not fat_kalem_df.empty:
    vkn_temiz = firma_vkn.strip()

    def _fatura_yonu_series(df_in):
        if not vkn_temiz:
            return "BELGE (" + df_in["Fatura_Tipi"].astype(str) + ")"
        satici_ok = df_in["Satici_VKN"].astype(str).str.strip() == vkn_temiz
        alici_ok = df_in["Alici_VKN"].astype(str).str.strip() == vkn_temiz
        yon = pd.Series("DİĞER", index=df_in.index)
        yon[satici_ok] = "SATIŞ (Çıkış)"
        yon[alici_ok & (~satici_ok)] = "ALIŞ (Giriş)"
        return yon

    fat_baslik_df = fat_baslik_df.copy()
    fat_kalem_df = fat_kalem_df.copy()
    fat_baslik_df["Yon"] = _fatura_yonu_series(fat_baslik_df)
    fat_kalem_df["Yon"] = _fatura_yonu_series(fat_kalem_df)

    fatura_stok_ozet_df = (
        fat_kalem_df.groupby(["Yon", "Stok_Kodu", "Norm_Kod", "Mal_Hizmet_Adi", "Birim_Kodu"], as_index=False, observed=True)
        .agg(
            Fatura_Adedi=("Fatura_No", "nunique"),
            Toplam_Miktar=("Miktar", "sum"),
            Ortalama_Birim_Fiyat=("Birim_Fiyat", "mean"),
            Toplam_Matrah_TL=("Matrah_TL", "sum"),
            Toplam_KDV_TL=("KDV_TL", "sum"),
            Genel_Toplam_TL=("Toplam_TL", "sum"),
        )
        .sort_values(["Yon", "Toplam_Matrah_TL"], ascending=[True, False])
    )
    for col in ["Toplam_Miktar", "Ortalama_Birim_Fiyat", "Toplam_Matrah_TL", "Toplam_KDV_TL", "Genel_Toplam_TL"]:
        fatura_stok_ozet_df[col] = fatura_stok_ozet_df[col].round(2)

    fiyatli = fat_kalem_df[fat_kalem_df["Birim_Fiyat"] > 0].copy()
    if not fiyatli.empty:
        medyan_map = fiyatli.groupby("Norm_Kod")["Birim_Fiyat"].median().to_dict()
        fiyatli["Medyan_Birim_Fiyat"] = fiyatli["Norm_Kod"].map(medyan_map)
        fiyatli["Sapma_Pct"] = (
            ((fiyatli["Birim_Fiyat"] - fiyatli["Medyan_Birim_Fiyat"]) / fiyatli["Medyan_Birim_Fiyat"]) * 100
        ).round(2)
        fiyat_sapma_df = fiyatli[fiyatli["Sapma_Pct"].abs() >= float(sapma_esigi_pct)].copy()
        fiyat_sapma_df = fiyat_sapma_df[[
            "Fatura_No", "Fatura_Tarihi", "Yon", "Alici_Unvan", "Stok_Kodu",
            "Mal_Hizmet_Adi", "Miktar", "Birim_Fiyat", "Medyan_Birim_Fiyat", "Sapma_Pct", "Matrah_TL"
        ]].sort_values("Sapma_Pct", key=lambda s: s.abs(), ascending=False)
    else:
        fiyat_sapma_df = pd.DataFrame(columns=["Fatura_No", "Fatura_Tarihi", "Yon", "Alici_Unvan", "Stok_Kodu", "Mal_Hizmet_Adi", "Miktar", "Birim_Fiyat", "Medyan_Birim_Fiyat", "Sapma_Pct", "Matrah_TL"])

    xml_satis_matrah = round(float(fat_baslik_df[fat_baslik_df["Yon"].str.startswith("SATIŞ")]["Matrah_TL"].sum()), 2)
    if xml_satis_matrah == 0.0 and not vkn_temiz:
        xml_satis_matrah = round(float(fat_baslik_df["Matrah_TL"].sum()), 2)
else:
    fatura_stok_ozet_df = pd.DataFrame(columns=["Yon", "Stok_Kodu", "Norm_Kod", "Mal_Hizmet_Adi", "Birim_Kodu", "Fatura_Adedi", "Toplam_Miktar", "Ortalama_Birim_Fiyat", "Toplam_Matrah_TL", "Toplam_KDV_TL", "Genel_Toplam_TL"])
    fiyat_sapma_df = pd.DataFrame(columns=["Fatura_No", "Fatura_Tarihi", "Yon", "Alici_Unvan", "Stok_Kodu", "Mal_Hizmet_Adi", "Miktar", "Birim_Fiyat", "Medyan_Birim_Fiyat", "Sapma_Pct", "Matrah_TL"])
    xml_satis_matrah = 0.0

# =========================================================
# 5. E-DEFTER ENVANTER, DEVİR, SATIŞ AZALIŞI & STOK KODU EŞLEŞTİRME
# =========================================================
stok_hesaplar = ("150", "151", "152", "153", "157")

if not yev_df.empty:
    muavin_df = yev_df.copy()
    muavin_df["Net_Hareket"] = (muavin_df["Borc"] - muavin_df["Alacak"]).round(2)
    muavin_df = muavin_df.sort_values(["Hesap_Kodu", "Tarih", "Yevmiye_No"]).reset_index(drop=True)
    muavin_cikti_df = muavin_df[[
        "Yil", "Ay", "Hesap_Kodu", "Hesap_Adi", "Cari_veya_Taraf", "Tarih",
        "Yevmiye_No", "Satir_No", "Borc", "Alacak", "Net_Hareket", "Aciklama", "Kaynak"
    ]]

    stok_df = yev_df[yev_df["Hesap_Kodu"].astype(str).str.startswith(stok_hesaplar)].copy()
    yillar = sorted(str(y) for y in yev_df["Yil"].unique() if str(y).isdigit())

    devir_rows = []
    for yil in yillar:
        y_stok = stok_df[stok_df["Yil"].astype(str) == yil]
        if y_stok.empty:
            continue
        ilk_no = sorted(
            set(yev_df[yev_df["Yil"].astype(str) == yil]["Yevmiye_No"].astype(str).str.strip()),
            key=lambda s: (0, int(s)) if s.isdigit() else (1, s),
        )[0]
        acilis_satirlari = y_stok[y_stok["Yevmiye_No"].astype(str).str.strip() == ilk_no]
        donem_basi_stok = round(float(acilis_satirlari["Borc"].sum() - acilis_satirlari["Alacak"].sum()), 2)
        donem_ici_giris = round(float(y_stok[y_stok["Yevmiye_No"].astype(str).str.strip() != ilk_no]["Borc"].sum()), 2)
        donem_ici_cikis = round(float(y_stok[y_stok["Yevmiye_No"].astype(str).str.strip() != ilk_no]["Alacak"].sum()), 2)
        donem_sonu_stok = round(float(y_stok["Borc"].sum() - y_stok["Alacak"].sum()), 2)

        devir_rows.append({
            "Yil": yil,
            "Ilk_Yevmiye_No": ilk_no,
            "Donem_Basi_Envanter_TL": donem_basi_stok,
            "Donem_Ici_Stok_Girisi_TL": donem_ici_giris,
            "Donem_Ici_Stok_Cikisi_TL": donem_ici_cikis,
            "Donem_Sonu_Envanter_TL": donem_sonu_stok,
        })

    devir_kontrol_df = pd.DataFrame(devir_rows)
    if len(devir_kontrol_df) >= 2:
        devir_kontrol_df["Onceki_Yil_Kapanis_TL"] = devir_kontrol_df["Donem_Sonu_Envanter_TL"].shift(1)
        devir_kontrol_df["Devir_Farki_TL"] = (
            devir_kontrol_df["Donem_Basi_Envanter_TL"] - devir_kontrol_df["Onceki_Yil_Kapanis_TL"]
        ).round(2)
        devir_kontrol_df["Devir_Durumu"] = devir_kontrol_df["Devir_Farki_TL"].apply(
            lambda x: "İlk Yıl" if pd.isna(x) else ("TUTUYOR (Fark: 0,00)" if abs(x) < 0.01 else f"FARK VAR ({_tr_fmt(x, 2)} TL)")
        )
    elif not devir_kontrol_df.empty:
        devir_kontrol_df["Onceki_Yil_Kapanis_TL"] = None
        devir_kontrol_df["Devir_Farki_TL"] = None
        devir_kontrol_df["Devir_Durumu"] = "Tek Yıl Yüklendi"

    aylik_env_rows = []
    kumulatif_stok = 0.0
    for ay, g in yev_df.groupby("Ay", observed=True):
        ay_net_satis = float(g[g["Hesap_Kodu"].str.startswith("60")]["Alacak"].sum() - g[g["Hesap_Kodu"].str.startswith("60")]["Borc"].sum())
        ay_iade = float(g[g["Hesap_Kodu"].str.startswith("610")]["Borc"].sum() - g[g["Hesap_Kodu"].str.startswith("610")]["Alacak"].sum())
        ay_smm_62x = float(g[g["Hesap_Kodu"].str.startswith("62")]["Borc"].sum() - g[g["Hesap_Kodu"].str.startswith("62")]["Alacak"].sum())
        ay_stok_giris = float(g[g["Hesap_Kodu"].str.startswith(stok_hesaplar)]["Borc"].sum())
        ay_stok_cikis = float(g[g["Hesap_Kodu"].str.startswith(stok_hesaplar)]["Alacak"].sum())
        kumulatif_stok = round(kumulatif_stok + ay_stok_giris - ay_stok_cikis, 2)

        uyari = "Satış var ama stok/maliyet azalışı yok" if (ay_net_satis > 0 and ay_stok_cikis == 0 and ay_smm_62x == 0) else "Normal"

        aylik_env_rows.append({
            "Ay": str(ay),
            "Net_Satislar_TL": round(ay_net_satis - ay_iade, 2),
            "Satis_Envanter_Azalisi_15x_TL": round(ay_stok_cikis, 2),
            "Donem_Sonu_Envanter_TL": kumulatif_stok,
            "Stok_Girisi_15x_TL": round(ay_stok_giris, 2),
            "SMM_62x_TL": round(ay_smm_62x, 2),
            "Kontrol_Notu": uyari,
        })
    aylik_envanter_df = pd.DataFrame(aylik_env_rows).sort_values("Ay")

    def_153 = (
        stok_df.groupby("Norm_Kod", as_index=False)
        .agg(
            Defter_Hesap_Kodu=("Hesap_Kodu", "first"),
            Defter_Hesap_Adi=("Hesap_Adi", "first"),
            Defter_Borc_TL=("Borc", "sum"),
            Defter_Alacak_TL=("Alacak", "sum"),
        )
    )
    def_153["Defter_Net_Bakiye_TL"] = (def_153["Defter_Borc_TL"] - def_153["Defter_Alacak_TL"]).round(2)

    if not fat_kalem_df.empty:
        fat_153 = (
            fat_kalem_df.groupby("Norm_Kod", as_index=False)
            .agg(
                Fatura_Stok_Kodu=("Stok_Kodu", "first"),
                Mal_Hizmet_Adi=("Mal_Hizmet_Adi", "first"),
                Fatura_Miktar=("Miktar", "sum"),
                Fatura_Matrah_TL=("Matrah_TL", "sum"),
            )
        )
        kod_mutabakat_df = pd.merge(fat_153, def_153, on="Norm_Kod", how="outer")
        kod_mutabakat_df["Fatura_Matrah_TL"] = kod_mutabakat_df["Fatura_Matrah_TL"].fillna(0.0).round(2)
        kod_mutabakat_df["Defter_Borc_TL"] = kod_mutabakat_df["Defter_Borc_TL"].fillna(0.0).round(2)
        kod_mutabakat_df["Defter_Alacak_TL"] = kod_mutabakat_df["Defter_Alacak_TL"].fillna(0.0).round(2)
        kod_mutabakat_df["Defter_Net_Bakiye_TL"] = kod_mutabakat_df["Defter_Net_Bakiye_TL"].fillna(0.0).round(2)
        kod_mutabakat_df["Matrah_Defter_Farki_TL"] = (
            kod_mutabakat_df["Fatura_Matrah_TL"] - kod_mutabakat_df["Defter_Alacak_TL"]
        ).round(2)
    else:
        kod_mutabakat_df = def_153

    mizan_df = yev_df.groupby(["Ana_Hesap", "Hesap_Kodu"], as_index=False, observed=True).agg(
        Hesap_Adi=("Hesap_Adi", "first"),
        Ornek_Cari_Aciklama=("Cari_veya_Taraf", lambda s: next((x for x in s if x), "")),
        Borc_Toplam=("Borc", "sum"),
        Alacak_Toplam=("Alacak", "sum"),
    )
    mizan_df["Borc_Toplam"] = mizan_df["Borc_Toplam"].round(2)
    mizan_df["Alacak_Toplam"] = mizan_df["Alacak_Toplam"].round(2)
    mizan_df["Net_Bakiye"] = (mizan_df["Borc_Toplam"] - mizan_df["Alacak_Toplam"]).round(2)
    mizan_df["Bakiye_Yonu"] = mizan_df["Net_Bakiye"].apply(
        lambda x: "Borç" if x > 0.005 else ("Alacak" if x < -0.005 else "Sıfır")
    )

    def _beklenen_yon(hesap_kodu):
        k = str(hesap_kodu).strip()
        if k.startswith(("1", "2", "7", "62", "63", "65", "66", "68")):
            return "Borç"
        if k.startswith(("3", "4", "5", "60", "61", "64", "67", "69")):
            return "Alacak"
        return "Kontrol"

    mizan_df["Beklenen_Yon"] = mizan_df["Hesap_Kodu"].apply(_beklenen_yon)
    mizan_df["Ters_Bakiye_Mi"] = mizan_df.apply(
        lambda r: (
            "EVET (Ters Bakiye)"
            if (
                (r["Beklenen_Yon"] == "Borç" and r["Net_Bakiye"] < -0.01)
                or (r["Beklenen_Yon"] == "Alacak" and r["Net_Bakiye"] > 0.01)
            )
            else "Normal"
        ),
        axis=1,
    )
    ters_bakiyeler_df = mizan_df[mizan_df["Ters_Bakiye_Mi"] == "EVET (Ters Bakiye)"].copy()
    ters_bakiyeler_df["Ters_Tutar_TL"] = ters_bakiyeler_df["Net_Bakiye"].abs().round(2)
    ters_bakiyeler_df = ters_bakiyeler_df.sort_values("Ters_Tutar_TL", ascending=False)

    def _borc_bakiye_toplam(prefixes):
        sub = mizan_df[mizan_df["Hesap_Kodu"].astype(str).str.startswith(tuple(prefixes))]
        return round(float((sub["Borc_Toplam"] - sub["Alacak_Toplam"]).sum()), 2)

    def _alacak_bakiye_toplam(prefixes):
        sub = mizan_df[mizan_df["Hesap_Kodu"].astype(str).str.startswith(tuple(prefixes))]
        return round(float((sub["Alacak_Toplam"] - sub["Borc_Toplam"]).sum()), 2)

    donen_varliklar = _borc_bakiye_toplam(["10", "11", "12", "13", "15", "17", "18", "19"])
    duran_varliklar = _borc_bakiye_toplam(["22", "23", "24", "25", "26", "27", "28", "29"])
    aktif_toplam = round(donen_varliklar + duran_varliklar, 2)
    kvyk = _alacak_bakiye_toplam(["30", "32", "33", "34", "35", "36", "37", "38", "39"])
    uvyk = _alacak_bakiye_toplam(["40", "42", "43", "44", "47", "48", "49"])
    ozkaynaklar = _alacak_bakiye_toplam(["50", "52", "54", "57", "58", "59"])
    pasif_toplam = round(kvyk + uvyk + ozkaynaklar, 2)

    bilanco_df = pd.DataFrame([
        {"Bilanço_Grubu": "AKTİF (VARLIKLAR)", "Kalem": "Dönen Varlıklar (10-19)", "Tutar_TL": donen_varliklar},
        {"Bilanço_Grubu": "AKTİF (VARLIKLAR)", "Kalem": "Duran Varlıklar (22-29)", "Tutar_TL": duran_varliklar},
        {"Bilanço_Grubu": "AKTİF (VARLIKLAR)", "Kalem": "AKTİF TOPLAMI", "Tutar_TL": aktif_toplam},
        {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "Kısa Vadeli Yabancı Kaynaklar (30-39)", "Tutar_TL": kvyk},
        {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "Uzun Vadeli Yabancı Kaynaklar (40-49)", "Tutar_TL": uvyk},
        {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "Özkaynaklar (50-59)", "Tutar_TL": ozkaynaklar},
        {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "PASİF TOPLAMI", "Tutar_TL": pasif_toplam},
        {"Bilanço_Grubu": "DENGE KONTROLÜ", "Kalem": "Aktif - Pasif Farkı", "Tutar_TL": round(aktif_toplam - pasif_toplam, 2)},
    ])

    brut_satislar = _alacak_bakiye_toplam(["60"])
    satis_indirimleri = _borc_bakiye_toplam(["61"])
    net_satislar = round(brut_satislar - satis_indirimleri, 2)
    satislarin_maliyeti = _borc_bakiye_toplam(["62"])
    brut_satis_kari = round(net_satislar - satislarin_maliyeti, 2)
    faaliyet_giderleri = _borc_bakiye_toplam(["63", "76", "77"])
    faaliyet_kari = round(brut_satis_kari - faaliyet_giderleri, 2)
    diger_gelir_kar = _alacak_bakiye_toplam(["64", "67"])
    diger_gider_zarar = _borc_bakiye_toplam(["65", "68"])
    finansman_giderleri = _borc_bakiye_toplam(["66", "78"])
    donem_kari_zarari = round(faaliyet_kari + diger_gelir_kar - diger_gider_zarar - finansman_giderleri, 2)

    gelir_tablosu_df = pd.DataFrame([
        {"Kalem": "Brüt Satışlar (60)", "Tutar_TL": brut_satislar},
        {"Kalem": "Satış İndirimleri (-61)", "Tutar_TL": round(-satis_indirimleri, 2)},
        {"Kalem": "Net Satışlar", "Tutar_TL": net_satislar},
        {"Kalem": "Satışların Maliyeti (-62)", "Tutar_TL": round(-satislarin_maliyeti, 2)},
        {"Kalem": "★ BRÜT KÂR / ZARARI", "Tutar_TL": brut_satis_kari},
        {"Kalem": "Faaliyet Giderleri (-63 / 76-77)", "Tutar_TL": round(-faaliyet_giderleri, 2)},
        {"Kalem": "★ FAALİYET KÂRI / ZARARI", "Tutar_TL": faaliyet_kari},
        {"Kalem": "Diğer Gelir ve Kârlar (64+67)", "Tutar_TL": diger_gelir_kar},
        {"Kalem": "Diğer Gider ve Zararlar (-65-68)", "Tutar_TL": round(-diger_gider_zarar, 2)},
        {"Kalem": "Finansman Giderleri (-66 / 78)", "Tutar_TL": round(-finansman_giderleri, 2)},
        {"Kalem": "★ NET DÖNEM KÂRI / ZARARI", "Tutar_TL": donem_kari_zarari},
    ])

    cari_mask = yev_df["Hesap_Kodu"].astype(str).str.startswith(("120", "320", "131", "331"))
    cari_sub = yev_df[cari_mask].copy()
    if not cari_sub.empty:
        cari_sub["Cari_Etiket"] = cari_sub.apply(
            lambda r: (r["Cari_veya_Taraf"] or r["Aciklama"] or r["Hesap_Adi"] or r["Hesap_Kodu"]).strip(),
            axis=1,
        )
        cari_analiz_df = cari_sub.groupby(["Ana_Hesap", "Hesap_Kodu", "Cari_Etiket"], as_index=False, observed=True).agg(
            Islem_Sayisi=("Yevmiye_No", "count"),
            Borc_Toplam=("Borc", "sum"),
            Alacak_Toplam=("Alacak", "sum"),
            Aciklamalar=("Aciklama", lambda s: " / ".join(dict.fromkeys(str(x).strip() for x in s if str(x).strip()))[:180]),
        )
        cari_analiz_df["Borc_Toplam"] = cari_analiz_df["Borc_Toplam"].round(2)
        cari_analiz_df["Alacak_Toplam"] = cari_analiz_df["Alacak_Toplam"].round(2)
        cari_analiz_df["Net_Bakiye"] = (cari_analiz_df["Borc_Toplam"] - cari_analiz_df["Alacak_Toplam"]).round(2)
        cari_analiz_df = cari_analiz_df.sort_values(["Ana_Hesap", "Net_Bakiye"], ascending=[True, False])
    else:
        cari_analiz_df = pd.DataFrame(columns=["Ana_Hesap", "Hesap_Kodu", "Cari_Etiket", "Islem_Sayisi", "Borc_Toplam", "Alacak_Toplam", "Net_Bakiye", "Aciklamalar"])

    donem_sonu_stok = _borc_bakiye_toplam(list(stok_hesaplar))
    satis_envanter_azalisi = round(float(aylik_envanter_df["Satis_Envanter_Azalisi_15x_TL"].sum()), 2) if not aylik_envanter_df.empty else 0.0
else:
    muavin_cikti_df = pd.DataFrame()
    devir_kontrol_df = pd.DataFrame()
    aylik_envanter_df = pd.DataFrame()
    kod_mutabakat_df = pd.DataFrame()
    gelir_tablosu_df = pd.DataFrame()
    bilanco_df = pd.DataFrame()
    ters_bakiyeler_df = pd.DataFrame()
    cari_analiz_df = pd.DataFrame()
    mizan_df = pd.DataFrame()
    donem_sonu_stok = 0.0
    satis_envanter_azalisi = 0.0
    net_satislar = 0.0

sorgu_birlesik_df = (
    pd.concat(st.session_state.sorgu_kayitlari, ignore_index=True).drop_duplicates()
    if st.session_state.sorgu_kayitlari
    else pd.DataFrame(columns=["Yevmiye_No", "Satir_No", "Tarih", "Hesap_Kodu", "Hesap_Adi", "Cari_veya_Taraf", "Borc", "Alacak", "Aciklama"])
)

kpi_dict = {
    "donem_sonu_stok": donem_sonu_stok,
    "satis_envanter_azalisi": satis_envanter_azalisi,
    "net_satislar": net_satislar,
    "xml_satis_matrah": xml_satis_matrah,
}

st.caption(
    f"Yüklü Veri Hacmi: {len(yev_df):,}".replace(",", ".") + " Yevmiye Satırı  |  "
    f"{len(fat_baslik_df):,}".replace(",", ".") + " Fatura Belgesi  |  "
    f"{len(fat_kalem_df):,}".replace(",", ".") + " Fatura Kalemi"
)

m1, m2, m3, m4 = st.columns(4)
m1.metric("Dönem Sonu Envanter (15x)", f"{_tr_fmt(donem_sonu_stok, 2)} TL")
m2.metric("Satışlarda Envanter Azalışı (15x)", f"{_tr_fmt(satis_envanter_azalisi, 2)} TL")
m3.metric("Defter Net Satışlar (60-61)", f"{_tr_fmt(net_satislar, 2)} TL")
m4.metric("Satış Fatura XML Matrahı", f"{_tr_fmt(xml_satis_matrah, 2)} TL", f"Fark: {_tr_fmt(round(net_satislar - xml_satis_matrah, 2), 2)} TL")

if st.button("Excel Raporunu Hazırla (.xlsx)", type="secondary"):
    with st.spinner("Biçimlendirilmiş Dashboard Excel oluşturuluyor..."):
        st.session_state.excel_bytes_cache = build_envanter_excel_bytes(
            devir_kontrol_df, fatura_stok_ozet_df, aylik_envanter_df,
            kod_mutabakat_df, fiyat_sapma_df, gelir_tablosu_df,
            bilanco_df, ters_bakiyeler_df, cari_analiz_df,
            mizan_df, muavin_cikti_df, sorgu_birlesik_df, kpi_dict,
        )

if st.session_state.excel_bytes_cache:
    st.download_button(
        label="Envanter, Devir & Denetim Excel Raporunu İndir (.xlsx)",
        data=st.session_state.excel_bytes_cache,
        file_name="edefter_satis_faturasi_envanter_dashboard.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

# --- YEVMİYE KAYIT NO SORGULAMA (SADECE İSTENEN KAYIT NO + BORÇ/ALACAK TOPLAMLARI) ---
if not yev_df.empty:
    st.markdown("### Yevmiye Kayıt No Sorgulama")
    tum_kayit_nolari = sorted(
        set(str(x).strip() for x in yev_df["Yevmiye_No"] if str(x).strip()),
        key=lambda s: (0, int(s)) if s.isdigit() else (1, s),
    )
    q_col1, q_col2 = st.columns([2, 2])
    with q_col1:
        girilen_no = st.text_input("Yevmiye Kayıt No Yazın", placeholder="Örn: 5 veya kapanış/açılış fiş no")
    with q_col2:
        secilen_no = st.selectbox("veya Kayıt No Seçin", options=[""] + tum_kayit_nolari)

    aktif_no = girilen_no.strip() or secilen_no.strip()
    if aktif_no:
        col_no = yev_df["Yevmiye_No"].astype(str).str.strip()
        secili_kayit = yev_df[col_no == aktif_no].copy()
        if secili_kayit.empty:
            st.warning(f"'{aktif_no}' numaralı yevmiye kaydı bulunamadı.")
        else:
            yk_sayi = secili_kayit["Yevmiye_No"].astype(str).str.strip().nunique()
            hs_sayi = secili_kayit["Hesap_Kodu"].astype(str).str.strip().nunique()
            st_sayi = len(secili_kayit)
            tb = round(float(secili_kayit["Borc"].sum()), 2)
            ta = round(float(secili_kayit["Alacak"].sum()), 2)
            fark_tutar = round(tb - ta, 2)

            st.success(f"{yk_sayi} Yevmiye Kaydı | {hs_sayi} Hesap | {st_sayi} Satır")
            k1, k2, k3 = st.columns(3)
            k1.metric("Toplam Borç", f"{_tr_fmt(tb, 2)} TL")
            k2.metric("Toplam Alacak", f"{_tr_fmt(ta, 2)} TL")
            k3.metric("Borç - Alacak Farkı", f"{_tr_fmt(fark_tutar, 2)} TL")

            detay_goster = secili_kayit[[
                "Yevmiye_No", "Satir_No", "Tarih", "Hesap_Kodu", "Hesap_Adi",
                "Cari_veya_Taraf", "Borc", "Alacak", "Aciklama"
            ]].copy()
            toplam_satir = pd.DataFrame([{
                "Yevmiye_No": aktif_no,
                "Satir_No": "",
                "Tarih": "",
                "Hesap_Kodu": "",
                "Hesap_Adi": "TOPLAM",
                "Cari_veya_Taraf": "",
                "Borc": tb,
                "Alacak": ta,
                "Aciklama": f"Fark: {_tr_fmt(fark_tutar, 2)} TL",
            }])
            st.dataframe(
                _format_df_ondalik(pd.concat([detay_goster, toplam_satir], ignore_index=True), num_cols={"Borc", "Alacak"}, decimals=2),
                use_container_width=True,
            )
            st.session_state.sorgu_kayitlari.append(detay_goster)

# --- GRAFİK ---
if not aylik_envanter_df.empty:
    tr_axis_fmt = FuncFormatter(lambda x, pos: _tr_fmt(x, 2))
    fig, ax = plt.subplots(figsize=(11, 3.5))
    ax.bar(aylik_envanter_df["Ay"], aylik_envanter_df["Net_Satislar_TL"], label="Net Satışlar")
    ax.bar(aylik_envanter_df["Ay"], aylik_envanter_df["Satis_Envanter_Azalisi_15x_TL"], label="Stok Azalışı (15x Alacak)")
    ax.plot(aylik_envanter_df["Ay"], aylik_envanter_df["Donem_Sonu_Envanter_TL"], marker="o", label="Dönem Sonu Envanter")
    ax.yaxis.set_major_formatter(tr_axis_fmt)
    ax.legend()
    ax.tick_params(axis="x", rotation=25)
    ax.set_title("Aylık Net Satışlar, Stok Azalışı ve Dönem Sonu Envanter Seyri (TL)")
    plt.tight_layout()
    st.pyplot(fig)

# --- SEKMELER ---
tabs = st.tabs([
    "Envanter Devri (2023–2024)",
    "Satış Fatura XML Kalemleri",
    "Aylık Stok & Satış Azalışı",
    "Stok Kodu ↔ Hesap & Fiyat Sapma",
    "Gelir Tablosu & Bilanço",
    "Ters Bakiyeler & Cari Analiz",
    "Muavin & Mizan",
])

with tabs[0]:
    st.subheader("Dönem Sonu Envanter ↔ Ertesi Yıl Dönem Başı Devir Kontrolü")
    if devir_kontrol_df.empty:
        st.info("Stok hesaplarına (150-157) ait e-Defter verisi bulunamadı.")
    else:
        st.dataframe(
            _format_df_ondalik(
                devir_kontrol_df,
                num_cols={"Donem_Basi_Envanter_TL", "Donem_Ici_Stok_Girisi_TL", "Donem_Ici_Stok_Cikisi_TL", "Donem_Sonu_Envanter_TL", "Onceki_Yil_Kapanis_TL", "Devir_Farki_TL"},
                decimals=2,
            ),
            use_container_width=True,
        )

with tabs[1]:
    st.subheader("Satış Faturası XML Mal / Hizmet Kalemleri")
    if fatura_stok_ozet_df.empty:
        st.info("Henüz satış faturası XML/ZIP dosyası yüklenmedi.")
    else:
        st.dataframe(
            _format_df_ondalik(
                fatura_stok_ozet_df,
                num_cols={"Toplam_Miktar", "Ortalama_Birim_Fiyat", "Toplam_Matrah_TL", "Toplam_KDV_TL", "Genel_Toplam_TL"},
                int_cols={"Fatura_Adedi"},
                decimals=2,
            ),
            use_container_width=True,
        )
        with st.expander("Yüklenen Fatura Başlıkları (İlk 5.000)"):
            st.dataframe(
                _format_df_ondalik(fat_baslik_df, num_cols={"Matrah_TL", "KDV_TL", "Genel_Toplam_TL"}, decimals=2, max_rows=5000),
                use_container_width=True,
            )

with tabs[2]:
    st.subheader("Ay Bazında Satışlar, Envanter Azalışı ve Dönem Sonu Stok")
    if aylik_envanter_df.empty:
        st.info("Aylık e-Defter verisi bulunamadı.")
    else:
        st.dataframe(
            _format_df_ondalik(
                aylik_envanter_df,
                num_cols={"Net_Satislar_TL", "Satis_Envanter_Azalisi_15x_TL", "Donem_Sonu_Envanter_TL", "Stok_Girisi_15x_TL", "SMM_62x_TL"},
                decimals=2,
            ),
            use_container_width=True,
        )

with tabs[3]:
    st.subheader("153 Stok Kodu ↔ e-Defter Hesap Eşleştirmesi")
    if not kod_mutabakat_df.empty:
        st.dataframe(
            _format_df_ondalik(
                kod_mutabakat_df,
                num_cols={"Fatura_Miktar", "Fatura_Matrah_TL", "Defter_Borc_TL", "Defter_Alacak_TL", "Defter_Net_Bakiye_TL", "Matrah_Defter_Farki_TL"},
                decimals=2,
            ),
            use_container_width=True,
        )
    st.subheader(f"Birim Fiyat Sapma Uyarıları (|Sapma| >= %{sapma_esigi_pct})")
    if fiyat_sapma_df.empty:
        st.info("Seçilen eşikte birim fiyat sapması bulunmadı.")
    else:
        st.dataframe(
            _format_df_ondalik(
                fiyat_sapma_df,
                num_cols={"Miktar", "Birim_Fiyat", "Medyan_Birim_Fiyat", "Sapma_Pct", "Matrah_TL"},
                decimals=2,
                max_rows=5000,
            ),
            use_container_width=True,
        )

with tabs[4]:
    c_gel, c_bil = st.columns(2)
    with c_gel:
        st.subheader("Gelir Tablosu")
        st.dataframe(_format_df_ondalik(gelir_tablosu_df, num_cols={"Tutar_TL"}, decimals=2), use_container_width=True)
    with c_bil:
        st.subheader("Bilanço")
        st.dataframe(_format_df_ondalik(bilanco_df, num_cols={"Tutar_TL"}, decimals=2), use_container_width=True)

with tabs[5]:
    st.subheader("Ters Bakiyeler")
    if not ters_bakiyeler_df.empty:
        st.dataframe(
            _format_df_ondalik(
                ters_bakiyeler_df[["Hesap_Kodu", "Hesap_Adi", "Beklenen_Yon", "Bakiye_Yonu", "Net_Bakiye", "Ters_Tutar_TL"]],
                num_cols={"Net_Bakiye", "Ters_Tutar_TL"},
                decimals=2,
            ),
            use_container_width=True,
        )
    st.subheader("Cari Analiz (120 / 320 / 131 / 331)")
    st.dataframe(
        _format_df_ondalik(
            cari_analiz_df,
            num_cols={"Borc_Toplam", "Alacak_Toplam", "Net_Bakiye"},
            int_cols={"Islem_Sayisi"},
            decimals=2,
            max_rows=5000,
        ),
        use_container_width=True,
    )

with tabs[6]:
    st.subheader("Muavin (Ekranda İlk 5.000 Satır Önizleme — Tamamı Excel'e Aktarılır)")
    st.dataframe(
        _format_df_ondalik(muavin_cikti_df, num_cols={"Borc", "Alacak", "Net_Hareket"}, decimals=2, max_rows=5000),
        use_container_width=True,
    )
    st.subheader("Mizan")
    st.dataframe(
        _format_df_ondalik(mizan_df, num_cols={"Borc_Toplam", "Alacak_Toplam", "Net_Bakiye"}, decimals=2, max_rows=10000),
        use_container_width=True,
    )
