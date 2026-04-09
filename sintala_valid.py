import pandas as pd
import time
import os
import requests
import re
import logging
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import (
    TimeoutException,
    NoSuchElementException,
    WebDriverException,
    StaleElementReferenceException,
)

from tqdm import tqdm


# =================================================
# ⚙️ KONFIGURASI
# =================================================
FOLDER_EXCEL   = "Input UPTD"
FOLDER_OUTPUT  = "Output UPTD"

ENABLE_DOWNLOAD = False   # True = download, False = validasi saja

TARGET_DOWNLOAD = [
    "Metodologi",
    "Uji Kompetensi",
]

FAST_VALIDATION_TAB = [
    "Pendidikan",
    "Diklat/Pelatihan",
    "Jenjang Jabatan",
    "Pangkat/Golongan",
]

MAPPING_TAB = {
    "Metodologi":     "Metodologi",
    "Pendidikan":     "Pendidikan",
    "Pangkat/Golongan": "Pangkat",
    "Jenjang Jabatan": "Jenjang Jabatan",
    "Diklat/Pelatihan": "Diklat",
    "Uji Kompetensi": "Uji Kompetensi",
}

KOLOM_FINAL = [
    "Nama",
    "NIK",
    "Kategori Intala",
    "Status NIK",
    "Informasi Profil",
    "Metodologi",
    "Pendidikan",
    "Pangkat/Golongan",
    "Jenjang Jabatan",
    "Diklat/Pelatihan",
    "Uji Kompetensi",
    "Hasil Akhir",
]

# Kolom wajib "Sudah" untuk Instruktur (Jenjang Jabatan dikecualikan)
KOLOM_WAJIB_INSTRUKTUR = [
    "Informasi Profil",
    "Metodologi",
    "Pendidikan",
    "Pangkat/Golongan",
    "Diklat/Pelatihan",
    "Uji Kompetensi",
]

# Kolom wajib "Sudah" untuk Tenaga Pelatihan
# (Metodologi, Jenjang Jabatan, Uji Kompetensi dikecualikan)
KOLOM_WAJIB_TENAGA_PELATIHAN = [
    "Informasi Profil",
    "Pendidikan",
    "Pangkat/Golongan",
    "Diklat/Pelatihan",
]

URL_LOGIN = "https://sintala.kemnaker.go.id/login"
URL_DATA  = "https://sintala.kemnaker.go.id/index.php/biodata"

# Simpan otomatis setiap N instruktur agar progress tidak hilang jika crash
AUTOSAVE_EVERY = 10

# Berapa kali retry jika satu instruktur gagal diproses
MAX_RETRY = 2

# Timeout (detik) untuk WebDriverWait
WAIT_TIMEOUT = 10


# =================================================
# 📋 LOGGING
# =================================================
def setup_logger(folder_output: str) -> logging.Logger:
    os.makedirs(folder_output, exist_ok=True)
    log_path = os.path.join(
        folder_output,
        f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
    )

    logger = logging.getLogger("sintala")
    logger.setLevel(logging.DEBUG)
    logger.propagate = False

    fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s", "%H:%M:%S")

    # Tutup & hapus handler lama agar tidak duplikat saat dipanggil ulang per file
    for h in logger.handlers[:]:
        h.close()
        logger.removeHandler(h)

    # File handler — semua level
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)

    # Console handler — hanya WARNING ke atas (supaya tidak mengganggu tqdm)
    ch = logging.StreamHandler()
    ch.setLevel(logging.WARNING)
    ch.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(ch)

    return logger


log: logging.Logger = None  # diisi saat main() dipanggil


# =================================================
# 🔧 FUNGSI UTILITAS
# =================================================
def bersihkan_nama(teks) -> str:
    if pd.isna(teks):
        return "Tanpa_Nama"
    return re.sub(r'[\\/*?:"<>|]', "", str(teks)).strip()


def normalisasi_nik(raw) -> str | None:
    """
    Konversi NIK dari Excel ke string digit murni.
    Menangani float Excel, notasi ilmiah, dan karakter non-digit.
    Hanya skip kalau benar-benar kosong atau tidak ada digit sama sekali.
    """
    if pd.isna(raw):
        return None

    raw_str = str(raw).strip()

    # Tangani notasi ilmiah / float Excel (misal 3.2e+15)
    try:
        raw_str = str(int(float(raw_str)))
    except (ValueError, OverflowError):
        pass

    nik = re.sub(r"\D", "", raw_str)

    # Skip hanya kalau tidak ada digit sama sekali
    if len(nik) == 0:
        return None

    return nik


def get_extension_from_response(response: requests.Response) -> str:
    ct = response.headers.get("Content-Type", "").lower()
    if "pdf"  in ct: return ".pdf"
    if "jpeg" in ct or "jpg" in ct: return ".jpg"
    if "png"  in ct: return ".png"
    return ".bin"


def download_file_backend(
    driver, url: str, path_without_ext: str
) -> bool:
    try:
        session = requests.Session()
        for cookie in driver.get_cookies():
            session.cookies.set(cookie["name"], cookie["value"])

        r = session.get(url, stream=True, timeout=60)
        if r.status_code == 200:
            ext        = get_extension_from_response(r)
            final_path = path_without_ext + ext
            with open(final_path, "wb") as f:
                for chunk in r.iter_content(8192):
                    f.write(chunk)
            log.debug(f"Download OK → {final_path}")
            return True
        else:
            log.warning(f"Download gagal HTTP {r.status_code} → {url}")
    except requests.RequestException as e:
        log.warning(f"Download error: {e} → {url}")
    return False


def wait_for(driver, by, value, timeout=WAIT_TIMEOUT):
    """Shortcut WebDriverWait dengan explicit timeout."""
    return WebDriverWait(driver, timeout).until(
        EC.presence_of_element_located((by, value))
    )


def wait_clickable(driver, by, value, timeout=WAIT_TIMEOUT):
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, value))
    )


def safe_click(driver, element, retries: int = 3) -> bool:
    """
    Klik elemen dengan lebih reliable:
    1. Scroll elemen ke viewport dulu
    2. Coba klik biasa
    3. Jika gagal (ElementClickInterceptedException / masih bergerak),
       fallback ke JavaScript click
    Return True jika berhasil.
    """
    from selenium.common.exceptions import ElementClickInterceptedException

    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", element)

    for attempt in range(retries):
        try:
            element.click()
            return True
        except ElementClickInterceptedException:
            if attempt < retries - 1:
                time.sleep(0.5)
            else:
                # Fallback JS click — melewati overlay / animasi
                driver.execute_script("arguments[0].click();", element)
                return True
        except Exception as e:
            log.debug(f"safe_click attempt {attempt+1} gagal: {e}")
            time.sleep(0.5)
    return False


def tunggu_halaman_stabil(driver, timeout: int = 5):
    """Tunggu sampai document.readyState == 'complete' dan tidak ada AJAX aktif (jQuery)."""
    WebDriverWait(driver, timeout).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )
    # Kalau situs pakai jQuery, tunggu AJAX selesai juga
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: d.execute_script("return typeof jQuery === 'undefined' || jQuery.active === 0")
        )
    except Exception:
        pass


def scroll_tab(driver, container):
    driver.execute_script(
        "arguments[0].scrollTop = arguments[0].scrollHeight", container
    )
    # Ganti sleep dengan polling ringan
    WebDriverWait(driver, 2).until(lambda d: True)


def fast_check_tab(driver) -> bool:
    """Cek apakah tab aktif punya minimal satu tombol 'Lihat File'."""
    try:
        active_tab = driver.find_element(
            By.XPATH,
            "//div[contains(@class,'tab-pane') and contains(@class,'active')]",
        )
        return bool(
            active_tab.find_elements(
                By.XPATH, ".//a[normalize-space()='Lihat File']"
            )
        )
    except (NoSuchElementException, StaleElementReferenceException):
        return False


def init_driver() -> webdriver.Chrome:
    options = webdriver.ChromeOptions()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--no-sandbox")

    profile_path = os.path.join(os.getcwd(), "chrome_profile")
    options.add_argument(f"--user-data-dir={profile_path}")

    if os.name == "posix":
        # Linux: pakai path chromium eksplisit
        chromium_path = "/usr/bin/chromium-browser"
        if os.path.exists(chromium_path):
            options.binary_location = chromium_path
        return webdriver.Chrome(service=Service("/usr/bin/chromedriver"), options=options)
    else:
        # Windows: webdriver-manager auto-download chromedriver yang sesuai
        from webdriver_manager.chrome import ChromeDriverManager
        return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)


KATEGORI_REKAP = [
    "Instruktur Pemerintah",
    "Instruktur Swasta",
    "Tenaga Pelatihan Pemerintah",
    "Tenaga Pelatihan Swasta",
]

KOLOM_KATEGORI = "Kategori Intala"   # nama kolom di Excel sumber


def hitung_hasil_akhir(row: pd.Series) -> str:
    """
    Logic Hasil Akhir:
    - Instruktur (Pemerintah/Swasta):
        Semua kolom wajib harus "Sudah" KECUALI Jenjang Jabatan → OK, else NG
    - Tenaga Pelatihan (Pemerintah/Swasta):
        Hanya cek: Informasi Profil, Pendidikan, Pangkat/Golongan, Diklat/Pelatihan
        Metodologi, Jenjang Jabatan, Uji Kompetensi tidak dihitung
    - Kosong semua → "" (belum diproses)
    """
    kategori = str(row.get(KOLOM_KATEGORI, "")).strip().lower()

    if "tenaga pelatihan" in kategori:
        kolom_cek = KOLOM_WAJIB_TENAGA_PELATIHAN
    else:
        # Instruktur Pemerintah / Instruktur Swasta / fallback
        kolom_cek = KOLOM_WAJIB_INSTRUKTUR

    nilai = [str(row.get(k, "")).strip() for k in kolom_cek]

    # Belum diproses sama sekali
    if all(v == "" for v in nilai):
        return ""

    if any(v == "Belum" for v in nilai):
        return "NG"
    return "OK"


def buat_baris_rekap(df: pd.DataFrame) -> list:
    """
    Hitung jumlah per kategori dari kolom 'Kategori Intala' (Excel sumber).
    Kembalikan list of dict yang siap di-append ke bawah tabel.
    """
    if KOLOM_KATEGORI not in df.columns:
        log.warning(f"Kolom '{KOLOM_KATEGORI}' tidak ditemukan di Excel sumber, rekap dilewati.")
        return []

    baris = []

    # Baris pemisah kosong
    baris.append({col: "" for col in KOLOM_FINAL})

    # Header rekap
    header = {col: "" for col in KOLOM_FINAL}
    header["Nama"] = "REKAP KATEGORI INTALA"
    baris.append(header)

    total_instruktur = 0
    total_ok         = 0

    for kategori in KATEGORI_REKAP:
        mask    = df[KOLOM_KATEGORI].astype(str).str.strip().str.lower().eq(kategori.lower())
        jumlah  = int(mask.sum())
        jumlah_ok = int((df.loc[mask, "Hasil Akhir"] == "OK").sum()) if "Hasil Akhir" in df.columns else 0

        total_instruktur += jumlah
        total_ok         += jumlah_ok

        row_rekap = {col: "" for col in KOLOM_FINAL}
        row_rekap["Nama"]        = kategori
        row_rekap["NIK"]         = str(jumlah)
        row_rekap["Hasil Akhir"] = str(jumlah_ok)
        baris.append(row_rekap)

    # Baris total
    row_total = {col: "" for col in KOLOM_FINAL}
    row_total["Nama"]        = "TOTAL"
    row_total["NIK"]         = str(total_instruktur)
    row_total["Hasil Akhir"] = str(total_ok)
    baris.append(row_total)

    return baris


def simpan_hasil(df: pd.DataFrame, path: str):
    """Simpan kolom final + rekap kategori di bawah tabel ke Excel."""
    # Salin kolom Kategori Intala dari sumber ke kolom output jika belum ada
    if KOLOM_KATEGORI in df.columns and "Kategori Intala" not in df.columns:
        df["Kategori Intala"] = df[KOLOM_KATEGORI]
    elif "Kategori Intala" not in df.columns:
        df["Kategori Intala"] = ""

    # Hitung Hasil Akhir per baris sebelum output
    if KOLOM_KATEGORI in df.columns:
        df["Hasil Akhir"] = df.apply(hitung_hasil_akhir, axis=1)
    else:
        df["Hasil Akhir"] = ""

    df_output = df[KOLOM_FINAL].copy()

    baris_rekap = buat_baris_rekap(df)
    if baris_rekap:
        df_rekap  = pd.DataFrame(baris_rekap, columns=KOLOM_FINAL)
        df_output = pd.concat([df_output, df_rekap], ignore_index=True)

    df_output.to_excel(path, index=False)
    log.info(f"Hasil disimpan → {path}")


# =================================================
# 🔍 PROSES SATU INSTRUKTUR
# =================================================
def proses_instruktur(
    driver,
    index: int,
    row: pd.Series,
    df: pd.DataFrame,
    folder_download_root: str,
) -> None:
    """
    Proses validasi (dan opsional download) untuk satu baris data.
    Semua perubahan ditulis langsung ke df via df.at[index, ...].
    """
    nama = bersihkan_nama(row["Nama"])
    nik  = normalisasi_nik(row["NIK"])

    if not nik:
        df.at[index, "Status NIK"]       = "Tidak Valid (Excel)"
        df.at[index, "Informasi Profil"] = "SKIP"
        log.info(f"[SKIP] NIK tidak valid → {nama} / raw={row['NIK']!r}")
        return

    df.at[index, "Status NIK"] = "Valid"

    folder_normal = os.path.join(folder_download_root, nama)
    folder_kosong = folder_normal + " (kosong)"

    # Resume: sudah pernah diproses SAMPAI SELESAI → lewati
    # folder_normal / folder_kosong hanya ada setelah proses selesai penuh
    # sehingga crash di tengah TIDAK dianggap sudah selesai
    if os.path.exists(folder_normal) or os.path.exists(folder_kosong):
        log.debug(f"[RESUME] Sudah ada folder → {nama}")
        return

    # Folder sementara selama proses berlangsung
    folder_temp = folder_normal + " (proses)"
    if os.path.exists(folder_temp):          # sisa crash sebelumnya
        import shutil; shutil.rmtree(folder_temp)
    os.makedirs(folder_temp, exist_ok=True)
    total_dokumen = 0

    # ── Buka halaman & cari NIK ──────────────────────────────────────────
    driver.get(URL_DATA)
    wait_for(driver, By.NAME, "NIK")

    search = driver.find_element(By.NAME, "NIK")
    search.clear()
    search.send_keys(nik)
    search.send_keys(Keys.ENTER)

    # Tunggu halaman stabil dulu sebelum cari elemen hasil pencarian
    tunggu_halaman_stabil(driver)

    # Tunggu hasil muncul (tombol profil atau indikator "tidak ditemukan")
    try:
        btn_dropdown = wait_clickable(
            driver,
            By.CSS_SELECTOR,
            "button.btn-outline-warning.dropdown-toggle",
        )
    except TimeoutException:
        df.at[index, "Informasi Profil"] = "NIK Tidak Ditemukan"
        log.info(f"[TIDAK DITEMUKAN] NIK={nik} → {nama}")
        _hapus_folder_jika_kosong(folder_normal, folder_kosong)
        return

    # ── Buka profil ──────────────────────────────────────────────────────
    try:
        # Gunakan safe_click agar tidak meleset saat halaman masih bergerak
        safe_click(driver, btn_dropdown)
        wait_clickable(driver, By.LINK_TEXT, "Profil")
        safe_click(driver, driver.find_element(By.LINK_TEXT, "Profil"))
        wait_for(driver, By.XPATH, "//p[normalize-space()='SK'] | //p[normalize-space()='SK PNS']")
    except TimeoutException:
        # Profil mungkin tidak ada SK; lanjut saja
        pass
    except NoSuchElementException as e:
        log.warning(f"Elemen tidak ditemukan saat buka profil {nama}: {e}")

    sk  = driver.find_elements(By.XPATH, "//p[normalize-space()='SK']")
    skp = driver.find_elements(By.XPATH, "//p[normalize-space()='SK PNS']")
    df.at[index, "Informasi Profil"] = "Sudah" if (sk or skp) else "Belum"

    # ── Iterasi tab ──────────────────────────────────────────────────────
    for header_excel, tombol in MAPPING_TAB.items():
        try:
            btn_tab = wait_clickable(
                driver,
                By.XPATH,
                f"//button[contains(., '{tombol}')]",
            )
            safe_click(driver, btn_tab)

            # Tunggu tab aktif + halaman stabil sebelum cek konten
            WebDriverWait(driver, 5).until(
                EC.presence_of_element_located(
                    (By.XPATH, "//div[contains(@class,'tab-pane') and contains(@class,'active')]")
                )
            )
            tunggu_halaman_stabil(driver, timeout=5)

        except TimeoutException:
            log.warning(f"Tab '{tombol}' tidak bisa diklik untuk {nama}")
            df.at[index, header_excel] = "Error"
            continue

        if header_excel in FAST_VALIDATION_TAB:
            ada = fast_check_tab(driver)
            df.at[index, header_excel] = "Sudah" if ada else "Belum"
            continue

        try:
            active_tab = driver.find_element(
                By.XPATH,
                "//div[contains(@class,'tab-pane') and contains(@class,'active')]",
            )
            scroll_tab(driver, active_tab)

            # Re-fetch active_tab setelah scroll karena DOM bisa berubah
            active_tab = driver.find_element(
                By.XPATH,
                "//div[contains(@class,'tab-pane') and contains(@class,'active')]",
            )
            files = active_tab.find_elements(
                By.XPATH, ".//a[normalize-space()='Lihat File']"
            )
        except (NoSuchElementException, StaleElementReferenceException):
            files = []

        if files:
            df.at[index, header_excel] = "Sudah"
            total_dokumen += len(files)

            if ENABLE_DOWNLOAD and header_excel in TARGET_DOWNLOAD:
                for i, f in enumerate(files):
                    link = f.get_attribute("href")
                    base_path = os.path.join(
                        folder_temp,
                        f"{header_excel.replace('/', '-')}_{i + 1}",
                    )
                    download_file_backend(driver, link, base_path)
        else:
            df.at[index, header_excel] = "Belum"

    # Proses selesai → rename folder temp ke nama final
    if total_dokumen == 0:
        os.rename(folder_temp, folder_kosong)
    else:
        os.rename(folder_temp, folder_normal)
    log.info(f"[OK] {nama} | NIK={nik} | dokumen={total_dokumen}")


def _hapus_folder_jika_kosong(
    folder_normal: str, folder_kosong: str, total_dokumen: int = 0
):
    if total_dokumen == 0 and os.path.exists(folder_normal):
        os.rename(folder_normal, folder_kosong)


# =================================================
# 🚀 MAIN PROCESS
# =================================================
def main():
    global log
    log = setup_logger(FOLDER_OUTPUT)
    log.info("=" * 60)
    log.info("SINTALA VALIDATOR dimulai")
    log.info("=" * 60)

    os.makedirs(FOLDER_OUTPUT, exist_ok=True)

    driver = init_driver()
    driver.get(URL_LOGIN)

    print("🔐 LOGIN MANUAL → MASUK MENU DATA INSTRUKTUR")
    input("Tekan ENTER untuk mulai...")

    for file_excel in sorted(os.listdir(FOLDER_EXCEL)):
        if not file_excel.endswith(".xlsx"):
            continue

        nama_bpvp = os.path.splitext(file_excel)[0]
        print(f"\n📂 Memproses: {nama_bpvp}")

        folder_bpvp          = os.path.join(FOLDER_OUTPUT, nama_bpvp)
        folder_download_root = os.path.join(folder_bpvp, "HASIL DOWNLOAD INSTRUKTUR")
        hasil_validasi_path  = os.path.join(folder_bpvp, "HASIL VALIDASI.xlsx")

        os.makedirs(folder_download_root, exist_ok=True)

        # Log masuk ke folder file masing-masing
        log = setup_logger(folder_bpvp)
        log.info(f"FILE: {file_excel}")

        # Baca Excel — gunakan converter agar NIK tidak diubah pandas
        df = pd.read_excel(
            os.path.join(FOLDER_EXCEL, file_excel),
            converters={"NIK": lambda x: str(x).strip()},
        )
        df.columns = df.columns.str.strip()

        # Pastikan semua kolom output ada, isi NaN dengan string kosong
        df = df.reindex(columns=list(df.columns) + [
            c for c in KOLOM_FINAL if c not in df.columns
        ])
        for col in KOLOM_FINAL:
            df[col] = df[col].fillna("").astype("string")

        total = len(df)
        log.info(f"Total instruktur: {total}")

        with tqdm(total=total, desc=f"Progress {nama_bpvp}", unit="instruktur") as pbar:
            for i, (index, row) in enumerate(df.iterrows()):
                retry = 0
                while retry <= MAX_RETRY:
                    try:
                        proses_instruktur(
                            driver, index, row, df, folder_download_root
                        )
                        break  # sukses → keluar loop retry
                    except (WebDriverException, StaleElementReferenceException) as e:
                        retry += 1
                        log.warning(
                            f"WebDriver error (retry {retry}/{MAX_RETRY}) "
                            f"→ {bersihkan_nama(row['Nama'])}: {e}"
                        )
                        if retry > MAX_RETRY:
                            df.at[index, "Informasi Profil"] = "Error"
                            log.error(
                                f"GAGAL setelah {MAX_RETRY} retry "
                                f"→ {bersihkan_nama(row['Nama'])}"
                            )
                        else:
                            time.sleep(3)  # beri jeda sebelum retry

                pbar.update(1)

                # ── Autosave ──────────────────────────────────────────
                if (i + 1) % AUTOSAVE_EVERY == 0:
                    simpan_hasil(df, hasil_validasi_path)
                    log.debug(f"Autosave setelah {i + 1} instruktur")

        # Simpan final setelah seluruh file selesai
        simpan_hasil(df, hasil_validasi_path)

    print("\n✅ SEMUA FILE SELESAI DIPROSES")
    log.info("SELESAI")
    driver.quit()


if __name__ == "__main__":
    main()