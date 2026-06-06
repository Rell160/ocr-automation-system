import os
import io
import re
import logging
import datetime
import numpy as np

import cv2
import pytesseract

from PIL import Image as PILImage
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.styles import Border, Side, Font, Alignment, PatternFill
from openpyxl.worksheet.pagebreak import Break
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Optional

# =============================================================================
# SETUP LOGGING
# =============================================================================
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)


# =============================================================================
# CLASS UTAMA
# =============================================================================

class BinangSystem:
    """
    Kelas utama Binang System V.4.1.
    Menangani pemindaian folder, preprocessing gambar, OCR, dan ekspor Excel.
    """

    def __init__(self, tesseract_path: str, base_path: str, max_workers: int = 4):
        """
        Inisialisasi sistem.

        Args:
            tesseract_path : Path ke executable Tesseract OCR.
            base_path      : Direktori root tempat folder-folder ID berada.
            max_workers    : Jumlah thread paralel untuk OCR (default: 4).
        """
        pytesseract.pytesseract.tesseract_cmd = tesseract_path
        self.base_path = base_path
        self.max_workers = max_workers

        # ── Style Excel ──
        garis = Side(border_style="thin")
        self.border_kotak = Border(
            top=garis, left=garis, right=garis, bottom=garis
        )
        self.font_header = Font(bold=True, size=11)
        self.font_nilai  = Font(size=11)
        self.fill_header = PatternFill(
            start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"
        )
        self.align_left = Alignment(horizontal="center", vertical="center")

    # =========================================================================
    # BAGIAN 1: PREPROCESSING GAMBAR
    # =========================================================================

    def _preprocess_for_ocr(self, pil_image: PILImage.Image) -> PILImage.Image:
        """
        Pipeline preprocessing 4 tahap menggunakan OpenCV.
        Urutan tahap tidak boleh ditukar karena setiap tahap
        bergantung pada output tahap sebelumnya.

        Tahap:
            1. Koreksi kemiringan (Deskewing)
            2. Normalisasi pencahayaan (CLAHE)
            3. Reduksi noise (Bilateral Filter)
            4. Binarisasi adaptif (Otsu Thresholding)

        Args:
            pil_image: Objek PIL Image yang akan diproses.

        Returns:
            PIL Image dalam format grayscale biner, siap untuk Tesseract.
        """
        # Konversi PIL -> NumPy array untuk OpenCV
        img_cv = cv2.cvtColor(np.array(pil_image.convert("RGB")), cv2.COLOR_RGB2BGR)

        # ── TAHAP 1: Koreksi Kemiringan ──
        gray_temp = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
        _, thresh_temp = cv2.threshold(
            gray_temp, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
        )

        yx     = np.where(thresh_temp > 0)
        coords = np.column_stack((yx[1], yx[0]))  # swap: (col, row) = (x, y)

        if len(coords) > 0:
            angle = cv2.minAreaRect(coords)[-1]
            if angle < -45:
                angle = -(90 + angle)
            else:
                angle = -angle

            # Koreksi hanya dilakukan jika kemiringan lebih dari 0.5 derajat
            if abs(angle) > 0.5:
                (h, w) = img_cv.shape[:2]
                M = cv2.getRotationMatrix2D((w // 2, h // 2), angle, 1.0)
                img_cv = cv2.warpAffine(
                    img_cv, M, (w, h),
                    flags=cv2.INTER_CUBIC,
                    borderMode=cv2.BORDER_REPLICATE
                )

        # ── TAHAP 2: Normalisasi Pencahayaan dengan CLAHE ──
        # CLAHE (Contrast Limited Adaptive Histogram Equalization) memproses
        # kontras secara lokal per-tile, lebih baik dari autocontrast global
        # untuk foto dengan pencahayaan tidak merata.
        gray = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
        clahe = cv2.createCLAHE(clipLimit=3.0, tileGridSize=(8, 8))
        gray  = clahe.apply(gray)

        # ── TAHAP 3: Reduksi Noise dengan Bilateral Filter ──
        # Bilateral filter mempertahankan tepi (edge) teks sambil menghaluskan
        # noise di area background. Lebih baik dari Gaussian blur untuk teks.
        gray = cv2.bilateralFilter(gray, d=9, sigmaColor=75, sigmaSpace=75)

        # ── TAHAP 4: Binarisasi dengan Otsu Thresholding ──
        # Otsu secara otomatis menentukan nilai threshold terbaik berdasarkan
        # histogram gambar, efektif untuk memisahkan teks gelap dari kertas.
        _, result = cv2.threshold(
            gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU
        )

        # Konversi kembali ke PIL Image
        return PILImage.fromarray(result)

    def _detect_is_nota(self, pil_image: PILImage.Image) -> bool:
        """
        Mendeteksi apakah sebuah gambar adalah foto nota berdasarkan analisis warna.
        Nota umumnya memiliki warna merah muda (pinkish) atau putih.

        Args:
            pil_image: Objek PIL Image untuk dianalisis.

        Returns:
            True jika gambar terdeteksi sebagai nota, False jika bukan.
        """
        img_small = pil_image.copy()
        img_small.thumbnail((100, 100))
        img_array = np.array(img_small.convert("RGB"))

        r = img_array[:, :, 0]
        g = img_array[:, :, 1]
        b = img_array[:, :, 2]

        is_pinkish = (r > 170) & (g < 220) & (b > 150) & (r > g + 10)
        is_whitish = (r > 200) & (g > 200) & (b > 200)

        pixel_count = img_array.shape[0] * img_array.shape[1]
        ratio       = np.sum(is_pinkish | is_whitish) / pixel_count
        return ratio > 0.35

    # =========================================================================
    # BAGIAN 2: PEMROSESAN OCR
    # =========================================================================

    def process_ocr(self, image_path: str) -> dict:
        """
        Memproses satu file gambar: deteksi nota, preprocessing, lalu OCR.

        Args:
            image_path: Path lengkap ke file gambar.

        Returns:
            Dict berisi:
                - is_nota     (bool)
                - tanggal     (str)
                - no_segel    (str)
                - thumb_cache (BytesIO) -- [FIX-5] thumbnail nota yang di-cache di memori
                - error       (str, opsional, hanya jika terjadi kegagalan)
        """
        try:
            with PILImage.open(image_path) as raw_img:
                raw_img.load()  # Force load agar bisa dipakai setelah context manager tutup

                if not self._detect_is_nota(raw_img):
                    return {"is_nota": False}

                # Preprocessing sebelum dikirim ke Tesseract
                processed = self._preprocess_for_ocr(raw_img)

                # Konfigurasi Tesseract:
                custom_cfg = r"--oem 3 --psm 6 -c tessedit_char_whitelist=0123456789/-: ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
                text = pytesseract.image_to_string(processed, config=custom_cfg)

                tgl   = re.search(r"(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})", text)
                segel = re.search(
                    r"(?:Seri|Segel|No|Sgl)\s*:?\s*(\d+)", text, re.IGNORECASE
                )

                thumb_buf = io.BytesIO()
                raw_img.thumbnail((350, 350))
                raw_img.save(thumb_buf, format="PNG")
                thumb_buf.seek(0)

                return {
                    "is_nota"    : True,
                    "tanggal"    : tgl.group(1)   if tgl   else "",
                    "no_segel"   : segel.group(1) if segel else "",
                    "thumb_cache": thumb_buf,
                }

        except (FileNotFoundError, OSError) as e:
            return {"is_nota": False, "error": f"File tidak bisa dibuka: {e}"}
        except PILImage.UnidentifiedImageError as e:
            return {"is_nota": False, "error": f"Format gambar tidak dikenali: {e}"}
        except pytesseract.TesseractNotFoundError:
            return {
                "is_nota": False,
                "error"  : "Tesseract tidak ditemukan. Periksa tesseract_path di konfigurasi."
            }
        except Exception as e:
            return {"is_nota": False, "error": f"Error tidak terduga: {e}"}

    # =========================================================================
    # BAGIAN 3: PEMINDAIAN FOLDER
    # =========================================================================

    def scan_id_folder(self, id_target: str) -> dict:
        results = {
            "id"              : id_target,
            "folder_path"     : "",
            "foto_teknis"     : [],
            "foto_nota"       : None,
            "nota_thumb_cache": None,
            "data_ocr"        : {"tanggal": "", "no_segel": ""},
            "status"          : "Not Found",
            "warnings"        : [],
        }

        prefix_pattern = re.compile(r'^\d+\s+' + re.escape(id_target) + r'$')

        for root, dirs, files in os.walk(self.base_path):
            folder_name = os.path.basename(root)

            if folder_name != id_target and not prefix_pattern.match(folder_name):
                continue

            results["status"]      = "Found"
            results["folder_path"] = root

            image_files = [
                os.path.join(root, f)
                for f in sorted(files)
                if f.lower().endswith((".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".jfif"))
            ]

            if not image_files:
                results["warnings"].append("Tidak ada file gambar ditemukan di folder ini.")
                break

            with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
                future_map = {
                    executor.submit(self.process_ocr, path): path
                    for path in image_files
                }

                for future in as_completed(future_map):
                    f_path  = future_map[future]
                    ocr_res = future.result()

                    if "error" in ocr_res:
                        results["warnings"].append(
                            f"[{os.path.basename(f_path)}] {ocr_res['error']}"
                        )
                        continue

                    if ocr_res.get("is_nota"):
                        if results["foto_nota"] is None:
                            results["foto_nota"]        = f_path
                            results["nota_thumb_cache"] = ocr_res.get("thumb_cache")
                            results["data_ocr"]["tanggal"]  = ocr_res["tanggal"]
                            results["data_ocr"]["no_segel"] = ocr_res["no_segel"]
                    else:
                        results["foto_teknis"].append(f_path)

            break

        return results

    # =========================================================================
    # BAGIAN 4: PEMBUATAN EXCEL
    # =========================================================================

    def _load_image_to_buffer(
        self,
        f_path: str,
        cached_buf: Optional[io.BytesIO] = None,
    ) -> Optional[io.BytesIO]:
        """
        Membuka gambar dari disk (atau cache), meresize-nya di memori, dan
        mengembalikan BytesIO buffer. Gambar tidak pernah disimpan ke disk
        sebagai file sementara (memory-based processing).

        Args:
            f_path     : Path ke file gambar.
            cached_buf : [FIX-5] BytesIO hasil cache dari process_ocr (opsional).
                         Jika diisi, disk read dilewati sepenuhnya.

        Returns:
            BytesIO buffer berisi gambar PNG, atau None jika gagal.
        """
        # [FIX-5] Gunakan cache jika tersedia, skip disk read
        if cached_buf is not None:
            cached_buf.seek(0)
            return cached_buf

        try:
            with PILImage.open(f_path) as img:
                img.thumbnail((350, 350))
                buf = io.BytesIO()
                img.save(buf, format="PNG")
                buf.seek(0)
                return buf
        except (FileNotFoundError, OSError, PILImage.UnidentifiedImageError) as e:
            logger.warning("Gagal memuat gambar '%s': %s", os.path.basename(f_path), e)
            return None

    def generate_excel_block(self, ws, data_package: dict, row_start: int) -> int:
        """
        Menulis satu blok data untuk satu ID ke worksheet Excel.

        Args:
            ws           : Worksheet openpyxl yang aktif.
            data_package : Dict hasil dari scan_id_folder().
            row_start    : Baris Excel tempat blok ini dimulai.

        Returns:
            Nomor baris berikutnya setelah blok ini selesai ditulis.
        """
        # ── Header Info ──
        raw_tanggal = data_package["data_ocr"]["tanggal"]
        parsed_tanggal = None
        if raw_tanggal:
            for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d/%m/%y", "%d-%m-%y",
                        "%m/%d/%Y", "%m-%d-%Y", "%m/%d/%y", "%m-%d-%y"):
                try:
                    parsed_tanggal = datetime.datetime.strptime(raw_tanggal, fmt)
                    break
                except ValueError:
                    continue
            # Jika semua format gagal, simpan sebagai string biasa agar data tidak hilang.
            if parsed_tanggal is None:
                logger.warning(
                    "Format tanggal '%s' tidak dikenali, disimpan sebagai teks.", raw_tanggal
                )

        header_data = [
            ("No Samb",  data_package["id"],                    None),
            ("Tanggal",  parsed_tanggal or raw_tanggal,         "DD/MM/YYYY"),
            ("No Segel", data_package["data_ocr"]["no_segel"],  "@"),
        ]

        for i, (judul, nilai, num_fmt) in enumerate(header_data):
            row = row_start + i

            cell_judul = ws.cell(row=row, column=1, value=judul)
            cell_judul.font      = self.font_header
            cell_judul.border    = self.border_kotak
            cell_judul.fill      = self.fill_header
            cell_judul.alignment = self.align_left

            cell_nilai = ws.cell(row=row, column=2, value=nilai)
            cell_nilai.font      = self.font_nilai
            cell_nilai.border    = self.border_kotak
            cell_nilai.alignment = self.align_left

            if num_fmt is not None:
                cell_nilai.number_format = num_fmt

        # ── Foto yang Akan Ditampilkan (Maks 4) ──
        foto_list = data_package.get("foto_teknis", [])[:4]

        # Jika foto teknis kurang dari 4, tambahkan foto nota sebagai pelengkap
        if len(foto_list) < 4 and data_package.get("foto_nota"):
            foto_list.append(data_package["foto_nota"])

        foto_list = foto_list[:4]

        # ── Input Gambar ──
        img_row_start = row_start + 3

        for idx, f_path in enumerate(foto_list):
            col      = (idx % 2) + 1
            curr_row = img_row_start + (idx // 2)

            ws.cell(row=curr_row, column=col).border = self.border_kotak
            ws.row_dimensions[curr_row].height = 270

            is_nota_foto = (f_path == data_package.get("foto_nota"))
            cached       = data_package.get("nota_thumb_cache") if is_nota_foto else None

            buf = self._load_image_to_buffer(f_path, cached_buf=cached)
            if buf is not None:
                ex_img = ExcelImage(buf)
                ws.add_image(ex_img, ws.cell(row=curr_row, column=col).coordinate)
            else:
                # Isi sel dengan keterangan error agar mudah diidentifikasi
                cell_err = ws.cell(row=curr_row, column=col, value="⚠️ Gambar Gagal Dimuat")
                cell_err.alignment = self.align_left

        # Hitung baris akhir blok ini
        baris_akhir = img_row_start + ((len(foto_list) + 1) // 2)
        ws.row_breaks.append(Break(id=baris_akhir))

        return baris_akhir + 1

    # =========================================================================
    # BAGIAN 5: EKSPOR EXCEL LENGKAP
    # =========================================================================

    def export_to_excel(self, list_data_package: list, output_dir: str = ".") -> str:
        """
        Membuat satu file Excel lengkap dari daftar data yang sudah discan.

        Args:
            list_data_package : List of dict, masing-masing hasil scan_id_folder().
            output_dir        : Direktori tempat file Excel akan disimpan.

        Returns:
            Path lengkap ke file Excel yang dihasilkan.

        Raises:
            RuntimeError: Jika file Excel tidak bisa disimpan ke disk.
        """

        wb = Workbook()
        ws = wb.active
        ws.title = "Bap 2"

        ws.column_dimensions["A"].width = 50
        ws.column_dimensions["B"].width = 50

        row_now = 1

        for pkg in list_data_package:
            row_now = self.generate_excel_block(ws, pkg, row_now)

        # ==========================================
        # AUTO NAMA FILE TANPA OVERWRITE
        # ==========================================
        total_file = len(list_data_package)

        counter = 1

        while True:
            filename = f"Bap {total_file} Ke-{counter}.xlsx"
            filepath = os.path.join(output_dir, filename)

            # Jika file belum ada, gunakan nama ini
            if not os.path.exists(filepath):
                break

            counter += 1

        # ==========================================
        # SIMPAN FILE EXCEL
        # ==========================================
        try:
            wb.save(filepath)

        except (PermissionError, OSError) as e:
            raise RuntimeError(
                f"Gagal menyimpan file Excel ke '{filepath}': {e}"
            ) from e

        return filepath


# =============================================================================
# MODE CLI (Jalankan langsung via terminal, tanpa API)
# =============================================================================

if __name__ == "__main__":
    TESS_PATH = r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"
    BASE_DIR  = r"C:\FOTO BENGKONG"

    system        = BinangSystem(tesseract_path=TESS_PATH, base_path=BASE_DIR)
    processed_all = []
    id_counter = 0

    logger.info("=" * 50)
    logger.info("BINANG SYSTEM V.4.1 - Mode Terminal")
    logger.info("Ketik 'cetak' untuk generate Excel & keluar.")
    logger.info("=" * 50)

    while True:
        id_input = input("\nMasukkan ID: ").strip()

        if id_input.lower() in ["cetak", "exit", "quit"]:
            break

        if not id_input:
            logger.warning("ID tidak boleh kosong.")
            continue

        logger.info("Memproses '%s'...", id_input)
        data = system.scan_id_folder(id_input)

        if data["status"] == "Found":
            has_foto = data["foto_teknis"] or data["foto_nota"]

            if not has_foto:
                logger.warning("─" * 40)
                logger.warning("[SKIP] ID '%s' ditemukan tapi tidak ada gambar, tidak dimasukkan ke Excel.", id_input)
                logger.warning("─" * 40)
                for w in data["warnings"]:
                    logger.warning(w)
            else:
                id_counter += 1
                processed_all.append(data)
                logger.info("[ID #%d] %s", id_counter, id_input)
                logger.info("[OK] Tanggal : %s", data["data_ocr"]["tanggal"] or "-")
                logger.info("[OK] No Segel: %s", data["data_ocr"]["no_segel"] or "-")
                logger.info(
                    "[OK] Foto    : %d teknis, %s",
                    len(data["foto_teknis"]),
                    "1 nota" if data["foto_nota"] else "0 nota",
                )

                for w in data["warnings"]:
                    logger.warning(w)
        else:
            logger.error("ID '%s' tidak ditemukan di %s", id_input, BASE_DIR)

    if processed_all:
        logger.info("Membuat Excel untuk %d ID...", len(processed_all))
        try:
            output_path = system.export_to_excel(processed_all)
            logger.info("[SUKSES] File tersimpan: %s", output_path)
        except RuntimeError as e:
            logger.error("%s", e)
    else:
        logger.info("Tidak ada data untuk dicetak.")