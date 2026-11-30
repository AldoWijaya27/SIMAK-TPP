import os
import re
import tempfile
import pandas as pd
from utils import set_precision_as_displayed, recalculate_excel_via_com


def _is_empty_or_excel_error(val):
    if val is None or pd.isna(val):
        return True
    s = str(val).strip()
    if s == "":
        return True
    if s.upper() in {"#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!", "NAN", "NONE"}:
        return True
    return False


def _parse_numeric_string(s):
    s = re.sub(r"(?i)rp\.?\s*", "", str(s).strip()).replace("%", "").strip()
    if "." in s and "," in s:
        s = s.replace(".", "").replace(",", ".")
    elif "." in s:
        parts = s.split(".")
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) == 3 and parts[0].lstrip("-").isdigit()):
            s = s.replace(".", "")
    elif "," in s:
        s = s.replace(",", ".")
    return s


def recalculate_disiplin_sheet(ws, cached_values=None):
    headers = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(1, col).value
        if val:
            headers[str(val).strip().lower()] = col

    def get_val(row, name, default=0):
        c = headers.get(name.lower())
        if not c:
            return default
        v = ws.cell(row, c).value
        if (v is None or str(v).startswith("=")) and cached_values is not None:
            cv = cached_values.get((row, c))
            if cv is not None and not str(cv).startswith("="):
                v = cv
        if v is None or str(v).startswith("="):
            return default
        if isinstance(v, (int, float)):
            return float(v)

        s = _parse_numeric_string(v)
        if not s:
            return default

        try:
            return float(s)
        except (ValueError, TypeError):
            return str(v)

    def set_val(row, name, val):
        c = headers.get(name.lower())
        if c:
            if isinstance(val, float):
                val = round(val, 2)
                if val.is_integer():
                    val = int(val)
            ws.cell(row, c).value = val

    for r in range(2, ws.max_row + 1):
        nama = get_val(r, "NAMA", "")
        nama_bersih = get_val(r, "NAMA BERSIH", "")
        nip = get_val(r, "NIP", "")
        if not any(str(x).strip() for x in (nama, nama_bersih, nip) if x is not None):
            continue

        tmk = get_val(r, "TMK", 0)
        tmk_persen = tmk * 2
        set_val(r, "TMK Persen", tmk_persen)

        tma = get_val(r, "TMA", 0)
        tma_persen = tma * 2
        set_val(r, "TMA Persen", tma_persen)

        tma_lain = get_val(r, "TMA Lain", 0)
        tma_lain_persen = tma_lain * 5
        set_val(r, "TMA Lain Persen", tma_lain_persen)

        p15 = get_val(r, "< 15 menit", 0)
        persen_a = p15 * 0.25
        set_val(r, "Persen a", persen_a)

        p30 = get_val(r, "< 30 menit", 0)
        persen_b = p30 * 0.5
        set_val(r, "Persen b", persen_b)

        p60 = get_val(r, "< 60 menit", 0)
        persen_c = p60 * 1.0
        set_val(r, "Persen c", persen_c)

        p60_gt = get_val(r, "> 60 menit", 0)
        persen_d = p60_gt * 2.5
        set_val(r, "Persen d", persen_d)

        skor_tdk_disiplin = tma_persen + tma_lain_persen + persen_a + persen_b + persen_c + persen_d
        set_val(r, "Skor Tidak Disiplin", skor_tdk_disiplin)

        total_hk = get_val(r, "Total HK", 0)
        hadir_hk = total_hk
        set_val(r, "Hadir HK", hadir_hk)

        persen_hadir = (hadir_hk / total_hk * 100) if total_hk > 0 else 100
        set_val(r, "persentase hadir", persen_hadir)

        predikat = str(get_val(r, "Predikat Kinerja", "Baik/Sangat Baik")).strip().lower()
        if any(w in predikat for w in ["sangat baik", "baik"]):
            persen_kinerja = 100
        elif "butuh" in predikat or "perbaikan" in predikat:
            persen_kinerja = 80
        elif "kurang" in predikat and "sangat" not in predikat:
            persen_kinerja = 60
        elif "sangat kurang" in predikat:
            persen_kinerja = 40
        else:
            persen_kinerja = 100
        set_val(r, "Persentase Kinerja", persen_kinerja)

        skor_kehadiran = (100 - skor_tdk_disiplin) * 0.40
        set_val(r, "Skor Kehadiran (%)", skor_kehadiran)

        skor_kinerja = persen_kinerja * 0.60
        set_val(r, "Skor Kinerja (%)", skor_kinerja)

        skor_total = skor_kehadiran + skor_kinerja
        set_val(r, "Skor Total (%)", skor_total)

        # Bulatkan rupiah ke integer utuh agar seluruh nominal TPP bersih tanpa koma desimal
        tpp_asli = round(get_val(r, "TPP Asli", 0))
        set_val(r, "TPP Asli", tpp_asli)

        persen_total = round(skor_total - tmk_persen, 2)
        set_val(r, "Persentase Total", persen_total)

        jumlah_tp = round((persen_total / 100.0) * tpp_asli)
        set_val(r, "jumlah TP", jumlah_tp)

        tambahan_20 = round(get_val(r, "Tambahan 20%", 0))
        tpp_kotor = jumlah_tp + tambahan_20
        set_val(r, "TPP Kotor", tpp_kotor)

        gol = str(get_val(r, "GOLONGAN", "")).strip().upper()
        if "IV" in gol:
            pph21 = round(tpp_kotor * 0.15)
        elif "III" in gol:
            pph21 = round(tpp_kotor * 0.05)
        else:
            pph21 = 0
        set_val(r, "PPh21", pph21)

        bpjs = round(get_val(r, "BPJS", 0))
        set_val(r, "BPJS", bpjs)

        jumlah_bersih = tpp_kotor - pph21 - bpjs
        set_val(r, "jumlah bersih", jumlah_bersih)

        if jumlah_bersih <= 0:
            zakat = 0
        else:
            jabatan = str(get_val(r, "JABATAN", "")).strip().lower()
            keywords_zakat = [
                "ahli pertama", "mahir", "penyelia", "terampil",
                "penelaah teknis", "penata kelola", "pengolah",
                "pengadministrasi", "operator"
            ]
            if any(kw in jabatan for kw in keywords_zakat):
                if "IV" in gol:
                    zakat = 50000
                elif "III" in gol:
                    zakat = 30000
                elif "II" in gol:
                    zakat = 20000
                else:
                    zakat = round(jumlah_bersih * 0.025)
            else:
                zakat = round(jumlah_bersih * 0.025)
        set_val(r, "zakat", zakat)

        tpp_bersih = jumlah_bersih - zakat
        set_val(r, "TPP bersih", tpp_bersih)

        pengurangan_disiplin = tpp_asli - jumlah_tp
        set_val(r, "pengurangan disiplin", pengurangan_disiplin)

        jumlah_potongan = pph21 + bpjs + zakat + pengurangan_disiplin
        set_val(r, "jumlah potongan", jumlah_potongan)


def format_rupiah(val):
    if _is_empty_or_excel_error(val):
        return "0"
    try:
        s = _parse_numeric_string(val)
        n = int(round(float(s)))
        return f"{n:,}".replace(",", ".")
    except (ValueError, TypeError):
        return "0"


def format_persen(val):
    if _is_empty_or_excel_error(val):
        return "0,00"
    try:
        s = _parse_numeric_string(val)
        f = float(s)
        formatted = f"{f:.2f}".replace(".", ",")
        return formatted
    except (ValueError, TypeError):
        return "0,00"


def format_int_or_zero(val):
    if _is_empty_or_excel_error(val):
        return "0"
    try:
        s = _parse_numeric_string(val)
        n = int(round(float(s)))
        return str(n)
    except (ValueError, TypeError):
        return "0"


def release_file_lock_if_needed(file_path):
    """
    Jika file sedang terkunci di Windows oleh WINWORD.EXE atau wps.exe (sisa Mail Merge sebelumnya),
    secara otomatis mematikan proses background Word/WPS agar file dapat ditulis ulang.
    """
    import sys, os
    if sys.platform != "win32" or not os.path.exists(file_path):
        return
    import subprocess, time
    try:
        with open(file_path, "a"):
            pass
        return
    except IOError:
        pass

    try:
        subprocess.run(
            ["taskkill", "/F", "/IM", "WINWORD.EXE"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=0x08000000
        )
        subprocess.run(
            ["taskkill", "/F", "/IM", "kwps.exe"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=0x08000000
        )
        subprocess.run(
            ["taskkill", "/F", "/IM", "wps.exe"],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=0x08000000
        )
        time.sleep(0.5)
    except Exception:
        pass


def excel_sheet_disiplin_ke_csv(file_excel, output_folder):
    file_excel = os.path.abspath(file_excel)
    output_folder = os.path.abspath(output_folder)

    filename = os.path.splitext(os.path.basename(file_excel))[0] + ".csv"
    output_csv = os.path.join(output_folder, filename)

    # Lepaskan penguncian file jika ada proses background Word yang masih memegang file
    release_file_lock_if_needed(file_excel)
    release_file_lock_if_needed(output_csv)

    from openpyxl import load_workbook

    # 1. Simpan cached value yang sudah ada (jika ada) sebagai cadangan bila Excel COM tidak tersedia
    cached_values = {}
    try:
        wb_data = load_workbook(file_excel, data_only=True)
        sheet_data_name = "DISIPLIN" if "DISIPLIN" in wb_data.sheetnames else wb_data.sheetnames[0]
        ws_data = wb_data[sheet_data_name]
        for r in range(1, ws_data.max_row + 1):
            for c in range(1, ws_data.max_column + 1):
                val_c = ws_data.cell(r, c).value
                if val_c is not None:
                    cached_values[(r, c)] = val_c
        wb_data.close()
    except Exception:
        pass

    # 2. Buka workbook mode formula untuk update kolom TTE tanpa menimpa rumus Excel lainnya
    wb = load_workbook(file_excel, data_only=False)
    sheet_name = "DISIPLIN" if "DISIPLIN" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    col_map = {}
    for c in range(1, ws.max_column + 1):
        h = str(ws.cell(1, c).value or "").strip().lower()
        if h:
            col_map[h] = c

    def _cell_or_cached(r, col_name):
        c = col_map.get(col_name)
        if not c:
            return None
        v = ws.cell(r, c).value
        if (v is None or str(v).startswith("=")) and (r, c) in cached_values:
            return cached_values[(r, c)]
        return v

    tte_col = col_map.get("tte")
    if tte_col:
        auth_nips = {"196902051989101002", "198204182006042012"}
        for r in range(2, ws.max_row + 1):
            has_emp = any(
                not _is_empty_or_excel_error(_cell_or_cached(r, k))
                for k in ("nama", "nama bersih", "nip")
            )
            if not has_emp:
                continue

            nip_p = str(_cell_or_cached(r, "nip pimpinan") or "").replace(" ", "").strip()
            jab_p = str(_cell_or_cached(r, "jabatan pimpinan") or "").strip().upper()

            is_auth = (nip_p in auth_nips) or (("KEPALA DINAS" in jab_p or "SEKRETARIS" in jab_p) and "SEKRETARIS DAERAH" not in jab_p)
            ws.cell(r, tte_col).value = "${ttd_pengirim}" if is_auth else ""

    set_precision_as_displayed(wb)
    try:
        wb.save(file_excel)
    except PermissionError:
        release_file_lock_if_needed(file_excel)
        try:
            wb.save(file_excel)
        except PermissionError:
            raise Exception(f"File Excel '{os.path.basename(file_excel)}' sedang dibuka di Microsoft Excel atau aplikasi lain. Silakan tutup file tersebut terlebih dahulu.")
    finally:
        wb.close()

    # 3. Evaluasi ulang seluruh rumus di workbook menggunakan Excel COM agar cached value lengkap & akurat
    #    tanpa menghapus rumus asli di file_excel.
    com_ok = recalculate_excel_via_com(file_excel)

    if com_ok:
        df = pd.read_excel(file_excel, sheet_name=sheet_name, dtype=object)
    else:
        # Fallback jika Microsoft Excel COM tidak tersedia (mis. macOS):
        # hitung di salinan sementara agar rumus asli di file_excel tetap utuh.
        wb_fb = load_workbook(file_excel, data_only=False)
        ws_fb = wb_fb[sheet_name]
        recalculate_disiplin_sheet(ws_fb, cached_values=cached_values)
        for (r, c), val_c in cached_values.items():
            if r <= ws_fb.max_row and c <= ws_fb.max_column:
                curr_val = ws_fb.cell(r, c).value
                if curr_val is None or str(curr_val).startswith("="):
                    ws_fb.cell(r, c).value = val_c

        tmp_fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx")
        os.close(tmp_fd)
        try:
            wb_fb.save(tmp_xlsx)
            wb_fb.close()
            df = pd.read_excel(tmp_xlsx, sheet_name=sheet_name, dtype=object)
        finally:
            if os.path.exists(tmp_xlsx):
                try:
                    os.remove(tmp_xlsx)
                except OSError:
                    pass

    # Buang baris kosong di akhir sheet (baris tanpa NAMA, NAMA BERSIH, maupun NIP)
    id_cols = [c for c in ["NAMA", "NAMA BERSIH", "NIP"] if c in df.columns]
    if id_cols:
        mask_valid = df[id_cols].apply(
            lambda row: any(not _is_empty_or_excel_error(v) for v in row),
            axis=1
        )
        df = df[mask_valid].copy()

    # Format kolom nominal rupiah dengan pemisah titik ribuan (kosong/error -> "0")
    currency_cols = [
        "TPP Asli", "jumlah TP", "Tambahan 20%", "TPP Kotor",
        "PPh21", "BPJS", "jumlah bersih", "zakat", "TPP bersih",
        "pengurangan disiplin", "jumlah potongan"
    ]
    for col in currency_cols:
        if col in df.columns:
            df[col] = df[col].apply(format_rupiah)

    # Format persentase dengan 2 desimal koma (kosong/error -> "0,00")
    pct_cols = [
        "Skor Kinerja (%)", "Skor Kehadiran (%)", "TMK Persen",
        "Persentase Total", "Skor Total (%)", "Persentase Kinerja",
        "TMA Persen", "TMA Lain Persen", "Persen a", "Persen b",
        "Persen c", "Persen d", "persentase hadir", "Skor Tidak Disiplin"
    ]
    for col in pct_cols:
        if col in df.columns:
            df[col] = df[col].apply(format_persen)

    # Format kolom bilangan bulat / hitungan (hilangkan ".0", kosong/error -> "0")
    int_cols = [
        "NO", "KELAS JABATAN", "Nilai Jabatan",
        "TMK", "TMA", "TMA Lain",
        "< 15 menit", "< 30 menit", "< 60 menit", "> 60 menit",
        "Total HK", "Hadir HK", "bpjs baru"
    ]
    for col in int_cols:
        if col in df.columns:
            df[col] = df[col].apply(format_int_or_zero)

    # Pastikan kolom teks/lainnya tidak menghasilkan "nan" saat Mail Merge
    text_cols = [
        "Bulan", "NAMA", "NAMA BERSIH", "NIP", "PANGKAT", "GOLONGAN",
        "JABATAN", "BIDANG", "NAMA PIMPINAN", "JABATAN PIMPINAN",
        "NIP PIMPINAN", "Predikat Kinerja", "tte"
    ]
    for col in text_cols:
        if col in df.columns:
            df[col] = df[col].apply(lambda v: "" if _is_empty_or_excel_error(v) else str(v).strip())

    # Kolom sisa (mis. kolom tanpa header / Unnamed) dibersihkan dari NaN dan ".0"
    handled_cols = set(currency_cols + pct_cols + int_cols + text_cols)
    for col in df.columns:
        if col not in handled_cols:
            df[col] = df[col].apply(
                lambda v: "" if _is_empty_or_excel_error(v)
                else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v))
            )

    try:
        df.to_csv(output_csv, sep=';', encoding='utf-8', index=False)
    except PermissionError:
        release_file_lock_if_needed(output_csv)
        try:
            df.to_csv(output_csv, sep=';', encoding='utf-8', index=False)
        except PermissionError:
            raise Exception(f"File CSV '{os.path.basename(output_csv)}' sedang dibuka di Microsoft Excel atau aplikasi lain. Silakan tutup jendela Excel/Word Anda terlebih dahulu lalu coba lagi.")
