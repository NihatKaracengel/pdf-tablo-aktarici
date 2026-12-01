import sys
import os
import io

# --- PYINSTALLER WINDOWED HATA ÇÖZÜMÜ ---
# Konsol olmadığı için sys.stdout ve sys.stderr None olur.
# Kütüphanelerin çökmesini engellemek için sahte bir tampon (buffer) atıyoruz.
if sys.stdout is None:
    sys.stdout = io.StringIO()
if sys.stderr is None:
    sys.stderr = io.StringIO()
# ----------------------------------------

import re
import time
import shutil
import subprocess
import threading
import tkinter as tk

from tkinter import filedialog, messagebox, ttk

# BÜYÜK KÜTÜPHANELER BURADAN KALDIRILDI (Hızlı açılış için)
# import pandas as pd
# from docling.document_converter import DocumentConverter, PdfFormatOption
# from docling.datamodel.base_models import InputFormat
# from docling.datamodel.accelerator_options import AcceleratorDevice, AcceleratorOptions
# from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode, TesseractCliOcrOptions

class PdfTabloAktariciApp:

    def __init__(self, root):

        self.root = root
        self.root.title("Universal PDF OCR - Docling")
        self.root.geometry("780x560")
        self.root.minsize(650, 450)

        self.pdf_path_var = tk.StringVar()
        self.xlsx_path_var = tk.StringVar()

        self.status_var = tk.StringVar(
            value="Hazır. PDF dosyası seçin."
        )

        self.is_running = False

        self.tesseract_path = None

        self._build_ui()

    # ------------------------------------------------
    # ARAYÜZ
    # ------------------------------------------------

    def _build_ui(self):

        main = ttk.Frame(self.root, padding=15)
        main.pack(fill=tk.BOTH, expand=True)

        main.columnconfigure(1, weight=1)
        main.rowconfigure(5, weight=1)

        ttk.Label(
            main,
            text="Kaynak PDF:"
        ).grid(row=0, column=0, sticky="w", pady=8)

        ttk.Entry(
            main,
            textvariable=self.pdf_path_var
        ).grid(row=0, column=1, sticky="ew", padx=8)

        self.btn_pdf = ttk.Button(
            main,
            text="PDF Seç",
            command=self._select_pdf
        )
        self.btn_pdf.grid(row=0, column=2)

        ttk.Label(
            main,
            text="Çıktı Excel:"
        ).grid(row=1, column=0, sticky="w", pady=8)

        ttk.Entry(
            main,
            textvariable=self.xlsx_path_var
        ).grid(row=1, column=1, sticky="ew", padx=8)

        self.btn_xlsx = ttk.Button(
            main,
            text="Kaydet...",
            command=self._select_xlsx
        )
        self.btn_xlsx.grid(row=1, column=2)

        action = ttk.Frame(main)
        action.grid(
            row=2,
            column=0,
            columnspan=3,
            sticky="ew",
            pady=12
        )

        action.columnconfigure(1, weight=1)

        self.btn_run = ttk.Button(
            action,
            text="PDF'yi Dönüştür",
            command=self._start_process
        )
        self.btn_run.grid(row=0, column=0, padx=(0, 12))

        self.progress = ttk.Progressbar(
            action,
            mode="indeterminate"
        )
        self.progress.grid(row=0, column=1, sticky="ew")

        ttk.Label(
            main,
            textvariable=self.status_var
        ).grid(
            row=3,
            column=0,
            columnspan=3,
            sticky="w",
            pady=5
        )

        ttk.Label(
            main,
            text="İşlem Günlüğü"
        ).grid(
            row=4,
            column=0,
            columnspan=3,
            sticky="w",
            pady=(10, 5)
        )

        log_frame = ttk.Frame(main)
        log_frame.grid(
            row=5,
            column=0,
            columnspan=3,
            sticky="nsew"
        )

        log_frame.rowconfigure(0, weight=1)
        log_frame.columnconfigure(0, weight=1)

        self.log_text = tk.Text(
            log_frame,
            state=tk.DISABLED,
            wrap=tk.WORD,
            font=("Consolas", 9)
        )

        scrollbar = ttk.Scrollbar(
            log_frame,
            command=self.log_text.yview
        )

        self.log_text.configure(
            yscrollcommand=scrollbar.set
        )

        self.log_text.grid(
            row=0,
            column=0,
            sticky="nsew"
        )

        scrollbar.grid(row=0, column=1, sticky="ns")

    # ------------------------------------------------
    # LOG
    # ------------------------------------------------

    def _log(self, message):

        timestamp = time.strftime("%H:%M:%S")

        self.root.after(
            0,
            self._append_log,
            f"[{timestamp}] {message}"
        )

    def _append_log(self, message):

        self.log_text.configure(state=tk.NORMAL)

        self.log_text.insert(
            tk.END,
            message + "\n"
        )

        self.log_text.see(tk.END)

        self.log_text.configure(state=tk.DISABLED)

    # ------------------------------------------------
    # DURUM
    # ------------------------------------------------

    def _set_running(self, running, status=None):

        self.root.after(
            0,
            self._apply_running,
            running,
            status
        )

    def _apply_running(self, running, status):

        self.is_running = running

        state = tk.DISABLED if running else tk.NORMAL

        self.btn_pdf.configure(state=state)
        self.btn_xlsx.configure(state=state)
        self.btn_run.configure(state=state)

        if running:
            self.progress.start(12)
        else:
            self.progress.stop()

        if status:
            self.status_var.set(status)

    # ------------------------------------------------
    # DOSYA SEÇİMİ
    # ------------------------------------------------

    def _select_pdf(self):

        path = filedialog.askopenfilename(
            title="PDF Dosyası Seç",
            filetypes=[("PDF Dosyaları", "*.pdf")]
        )

        if not path:
            return

        self.pdf_path_var.set(path)

        if not self.xlsx_path_var.get():

            base, _ = os.path.splitext(path)

            self.xlsx_path_var.set(
                base + "_aktarim.xlsx"
            )

    def _select_xlsx(self):

        path = filedialog.asksaveasfilename(
            title="Excel Dosyasını Kaydet",
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")]
        )

        if path:
            self.xlsx_path_var.set(path)

    # ------------------------------------------------
    # GPU ALGILAMA
    # ------------------------------------------------

    def _detect_gpu(self):
        try:
            import torch
            import sys

            # Hangi Python'ın çalıştığını logla (Farklı ortam sorununu yakalamak için)
            self._log(f"Çalışan Python: {sys.executable}")
            self._log(f"PyTorch Sürümü: {torch.__version__}")

            if torch.cuda.is_available():
                name = torch.cuda.get_device_name(0)
                self._log(f"CUDA uyumlu GPU bulundu: {name}")
                self._log(f"CUDA Sürümü: {torch.version.cuda}")
                return True

            if hasattr(torch, "xpu") and torch.xpu.is_available():
                self._log("Intel XPU hızlandırıcısı bulundu.")
                return True

            if hasattr(torch.backends, "mps") and torch.backends.mps.is_available():
                self._log("Apple MPS hızlandırıcısı bulundu.")
                return True

            self._log(
                "UYARI: PyTorch yüklü ancak CUDA aktif değil. Lütfen bu uygulamayı çalıştıran Python ortamını kontrol edin.")

        except Exception as exc:
            self._log(f"GPU algılama hatası: {exc}")

        self._log("Desteklenen GPU algılanamadı. CPU kullanılacak.")
        return False
    # ------------------------------------------------
    # TESSERACT KONTROLÜ
    # ------------------------------------------------

    def _find_tesseract(self):

        possible_paths = [

            shutil.which("tesseract"),

            r"C:\Program Files\Tesseract-OCR\tesseract.exe",

            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",

            "/usr/bin/tesseract",

            "/usr/local/bin/tesseract",

            "/opt/homebrew/bin/tesseract",

        ]

        for path in possible_paths:

            if path and os.path.isfile(path):

                return path

        raise RuntimeError(
            "Tesseract OCR bulunamadı.\n"
            "Tesseract CLI kurulumunu kontrol edin."
        )

    def _check_tesseract(self):
        self._log("Tesseract OCR kontrol ediliyor...")
        self.tesseract_path = self._find_tesseract()
        tesseract_dir = os.path.dirname(self.tesseract_path)
        os.environ["PATH"] = tesseract_dir + os.pathsep + os.environ.get("PATH", "")

        # Windows'ta siyah pencereyi (CMD) gizlemek için ayar
        startupinfo = None
        if os.name == 'nt':
            startupinfo = subprocess.STARTUPINFO()
            startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW

        # 1. Versiyon kontrolü
        result = subprocess.run(
            [self.tesseract_path, "--version"],
            capture_output=True,
            text=True,
            timeout=20,
            startupinfo=startupinfo,             # <-- Eklendi
            creationflags=0x08000000 if os.name == 'nt' else 0  # <-- Eklendi (CREATE_NO_WINDOW)
        )

        if result.returncode != 0:
            raise RuntimeError("Tesseract çalıştırılamadı.")

        self._log("Tesseract: " + result.stdout.splitlines()[0])

        # 2. Dil paketleri kontrolü
        langs = subprocess.run(
            [self.tesseract_path, "--list-langs"],
            capture_output=True,
            text=True,
            timeout=20,
            startupinfo=startupinfo,             # <-- Eklendi
            creationflags=0x08000000 if os.name == 'nt' else 0  # <-- Eklendi
        )

        available = (langs.stdout + "\n" + langs.stderr).splitlines()
        available = [x.strip() for x in available]

        if "tur" not in available:
            raise RuntimeError("Türkçe OCR paketi bulunamadı.\nTur.traineddata yükleyin.")

        if "eng" not in available:
            self._log("UYARI: İngilizce OCR paketi bulunamadı.")

        self._log("Türkçe OCR paketi hazır.")
    # ------------------------------------------------
    # DOCLING DÖNÜŞTÜRÜCÜ
    # ------------------------------------------------

    def _create_converter(self, use_gpu):
        from docling.document_converter import DocumentConverter, PdfFormatOption
        from docling.datamodel.base_models import InputFormat
        from docling.datamodel.accelerator_options import AcceleratorDevice, AcceleratorOptions
        from docling.datamodel.pipeline_options import PdfPipelineOptions, TableFormerMode, TesseractCliOcrOptions
        pipeline = PdfPipelineOptions()
        pipeline.do_ocr = True
        pipeline.do_table_structure = True
        pipeline.table_structure_options.mode = TableFormerMode.ACCURATE

        pipeline.ocr_options = TesseractCliOcrOptions(
            lang=["tur", "eng"],
            force_full_page_ocr=True
        )

        if use_gpu:
            self._log("Docling GPU (CUDA) modunda hazırlanıyor...")
            pipeline.accelerator_options = AcceleratorOptions(
                device="cuda:0"  # device_id yerine doğrudan cuda:0 kullanın
            )
        else:
            self._log("Docling CPU modunda hazırlanıyor...")
            pipeline.accelerator_options = AcceleratorOptions(
                device=AcceleratorDevice.CPU
            )

        converter = DocumentConverter(
            format_options={
                InputFormat.PDF: PdfFormatOption(
                    pipeline_options=pipeline
                )
            }
        )
        return converter
    # ------------------------------------------------
    # PDF DÖNÜŞTÜRME
    # ------------------------------------------------

    def _convert_pdf(self, pdf_path):

        gpu_available = self._detect_gpu()

        if gpu_available:

            try:

                self._log("GPU modu ile dönüştürme başlıyor.")

                converter = self._create_converter(
                    use_gpu=True
                )

                result = converter.convert(pdf_path)

                self._log(
                    "GPU modu ile dönüştürme başarılı."
                )

                return result

            except Exception as gpu_error:

                self._log(
                    f"GPU işlem hatası: {gpu_error}"
                )

                self._log(
                    "CPU moduna geçiliyor ve işlem yeniden deneniyor."
                )

        converter = self._create_converter(
            use_gpu=False
        )

        result = converter.convert(pdf_path)

        self._log("CPU modu ile dönüştürme başarılı.")

        return result

    # ------------------------------------------------
    # SAYFA NUMARASI
    # ------------------------------------------------

    @staticmethod
    def _get_page_number(item):

        provenance = getattr(
            item,
            "prov",
            None
        ) or []

        if not provenance:
            return None

        page_no = getattr(
            provenance[0],
            "page_no",
            None
        )

        if page_no is None:
            return None

        return int(page_no)

    # ------------------------------------------------
    # ANA İŞLEM
    # ------------------------------------------------

    def _process_pdf(self, pdf_path, xlsx_path):

        import pandas as pd  # <-- BURAYA EKLEYİN
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter

        try:

            start = time.perf_counter()

            # 1. OCR kontrolü
            self._check_tesseract()

            # 2. PDF dönüştürme
            self._set_running(True, "PDF analiz ediliyor...")
            result = self._convert_pdf(pdf_path)
            doc = result.document

            self._log(
                f"PDF analiz süresi: "
                f"{time.perf_counter() - start:.2f} saniye"
            )

            page_count = len(doc.pages)
            if page_count == 0:
                raise RuntimeError("PDF sayfası bulunamadı.")
            self._log(f"Toplam PDF sayfası: {page_count}")

            # 3. Metin sayısı (log için)
            text_count = 0
            for item in doc.texts:
                text = getattr(item, "text", "")
                if text and text.strip():
                    text_count += 1
            self._log(f"Çıkarılan metin bloğu: {text_count}")

            # 4. Tabloları al
            tables = getattr(doc, "tables", []) or []
            self._log(f"Algılanan tablo: {len(tables)}")

            self._set_running(True, "Tablolar birleştiriliyor...")
            os.makedirs(os.path.dirname(os.path.abspath(xlsx_path)), exist_ok=True)

            table_items = []

            for idx, table in enumerate(tables, start=1):
                try:
                    df = table.export_to_dataframe(doc=doc)
                    if df is None or df.empty:
                        continue

                    # Docling'in sayfa numarası veya dikey çizgi olarak algıladığı
                    # ve tüm satırlarda aynı olan gereksiz sütunları temizle (Örn: sürekli "1" veya "2" yazan sütun)
                    cols_to_drop = []
                    for col_name in df.columns:
                        if df[col_name].nunique() == 1 and not df[col_name].isnull().all():
                            val = str(df[col_name].iloc[0])
                            if val.replace('.', '', 1).isdigit() and len(val) <= 3:
                                cols_to_drop.append(col_name)

                    if cols_to_drop:
                        df = df.drop(columns=cols_to_drop)

                    if df.empty or len(df.columns) == 0:
                        continue

                    # Sütun isimlerini temizle
                    cols = [str(c) if not str(c).startswith("Unnamed:") and not pd.isna(c) else "" for c in df.columns]

                    table_items.append((idx, df, cols))
                    self._log(f"Tablo {idx} alındı: {len(df)} satır.")
                except Exception as exc:
                    self._log(f"Tablo {idx} hatası: {exc}")

            if not table_items:
                birlesik = pd.DataFrame({"Bilgi": ["PDF içinde tablo algılanamadı."]})
                with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
                    birlesik.to_excel(writer, sheet_name="Birlesik_Tablo", index=False)
                self._set_running(False, "Tamamlandı (tablo yok).")
                self.root.after(0, lambda: messagebox.showinfo("Tamamlandı", "PDF içinde tablo algılanamadı."))
                return

            # 5. Satırları birleştir
            all_rows = []
            max_cols = 0

            for idx, df, cols in table_items:
                if idx == 1:
                    # İlk tablonun sütun isimleri Excel'in asıl başlıkları olacak
                    all_rows.append(cols)
                    max_cols = max(max_cols, len(cols))
                else:
                    # Diğer tablolarda başlık var mı kontrol et
                    first_val = str(cols[0]) if cols else ""
                    if first_val.replace('.', '', 1).isdigit():
                        # Sütun isimleri sayısal ise (Örn: '25', '26'), bu aslında veridir.
                        # Docling bunu yanlışlıkla başlık yapmıştır, veri olarak geri ekle.
                        all_rows.append(cols)
                        max_cols = max(max_cols, len(cols))
                    else:
                        # Metin ise (Örn: 'TC', 'ADI SOYADI') bu tekrar eden bir başlıktır, atla.
                        pass

                # Tablonun veri satırlarını ekle
                for _, row in df.iterrows():
                    vals = ["" if pd.isna(v) else str(v) for v in row.values]
                    all_rows.append(vals)
                    max_cols = max(max_cols, len(vals))

            # Tüm satırları sütun sayısına eşitle
            for r in all_rows:
                while len(r) < max_cols:
                    r.append("")

            # Başlıkları al
            header = all_rows[0]
            while len(header) < max_cols:
                header.append(f"Sütun_{len(header) + 1}")

            # İlk sütun adı "TC", "1" veya boşsa bunu "Sıra No" olarak düzelt
            if header and header[0] in ("TC", "1", "Sıra", "No", ""):
                header[0] = "Sıra No"

            data = all_rows[1:]
            birlesik = pd.DataFrame(data, columns=header)

            # 6. Excel'e yaz
            self._set_running(True, "Excel dosyası yazılıyor...")
            with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
                birlesik.to_excel(writer, sheet_name="Birlesik_Tablo", index=False)

                # Sadece sütun başlıklarına basit bir renk verelim (kırmızı şeritler ve boşluklar yok)
                from openpyxl.styles import Font, PatternFill, Alignment
                from openpyxl.utils import get_column_letter
                ws = writer.sheets["Birlesik_Tablo"]

                header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
                header_font = Font(bold=True, color="FFFFFF")

                for c in range(1, len(header) + 1):
                    cell = ws.cell(row=1, column=c)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                # Sütun genişlikleri
                for c in range(1, len(header) + 1):
                    ws.column_dimensions[get_column_letter(c)].width = 20

                ws.column_dimensions["A"].width = 10  # Sıra No sütunu daha dar olsun
                ws.freeze_panes = "A2"  # İlk satırı dondur

            # 7. Sonuç
            self._log("==============================")
            self._log("İŞLEM TAMAMLANDI")
            self._log(f"Sayfa: {page_count}")
            self._log(f"Tablo: {len(table_items)}")
            self._log(f"Toplam satır: {len(birlesik)}")
            self._log(f"Dosya: {xlsx_path}")
            self._log("==============================")

            self._set_running(False, "Dönüştürme tamamlandı.")
            self.root.after(0, lambda: messagebox.showinfo(
                "Tamamlandı",
                f"PDF tabloları birleştirildi.\n\n"
                f"Tablo: {len(table_items)}\n"
                f"Satır: {len(birlesik)}\n\n"
                f"{xlsx_path}"
            ))

        except Exception as exc:
            error = str(exc)
            self._log("HATA: " + error)
            self._set_running(False, "İşlem başarısız.")
            self.root.after(0, lambda: messagebox.showerror("Hata",
                                                            error))  # ------------------------------------------------
    # BAŞLAT
    # ------------------------------------------------

    def _style_excel(self, ws, row_types, col_count):
        from openpyxl.styles import (
            Font, PatternFill, Alignment, Border, Side
        )
        from openpyxl.utils import get_column_letter

        blue_fill = PatternFill(
            start_color="2F5496", end_color="2F5496", fill_type="solid"
        )
        blue_light = PatternFill(
            start_color="D9E2F3", end_color="D9E2F3", fill_type="solid"
        )
        red_fill = PatternFill(
            start_color="C00000", end_color="C00000", fill_type="solid"
        )

        white_bold = Font(bold=True, color="FFFFFF", size=11)
        bold_dark = Font(bold=True, color="1F3864", size=10)

        thin = Side(style="thin", color="AAAAAA")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        center = Alignment(
            horizontal="center", vertical="center", wrap_text=False
        )
        left_wrap = Alignment(
            horizontal="left", vertical="center", wrap_text=True
        )

        # 1. satır: sütun başlıkları
        for c in range(1, col_count + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = white_bold
            cell.fill = blue_fill
            cell.alignment = center
            cell.border = border

        # Diğer satırlar
        for i, rtype in enumerate(row_types, start=2):

            if rtype == "title":
                ws.merge_cells(
                    start_row=i, start_column=1,
                    end_row=i, end_column=col_count
                )
                cell = ws.cell(row=i, column=1)
                cell.font = white_bold
                cell.fill = red_fill
                cell.alignment = Alignment(
                    horizontal="left", vertical="center"
                )
                ws.row_dimensions[i].height = 22

            elif rtype == "header":
                for c in range(1, col_count + 1):
                    cell = ws.cell(row=i, column=c)
                    cell.font = bold_dark
                    cell.fill = blue_light
                    cell.alignment = center
                    cell.border = border

            elif rtype == "data":
                for c in range(1, col_count + 1):
                    cell = ws.cell(row=i, column=c)
                    cell.alignment = left_wrap
                    cell.border = border

        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 8
        for c in range(3, col_count + 1):
            ws.column_dimensions[get_column_letter(c)].width = 20

        ws.freeze_panes = "A2"


    def _start_process(self):

        if self.is_running:
            return

        pdf_path = self.pdf_path_var.get().strip()
        xlsx_path = self.xlsx_path_var.get().strip()

        if not os.path.isfile(pdf_path):

            messagebox.showwarning(
                "Uyarı",
                "Geçerli PDF seçin."
            )

            return

        if not xlsx_path:

            messagebox.showwarning(
                "Uyarı",
                "Excel kayıt konumunu seçin."
            )

            return

        if not xlsx_path.lower().endswith(".xlsx"):

            xlsx_path += ".xlsx"

        if os.path.abspath(pdf_path) == os.path.abspath(xlsx_path):

            messagebox.showwarning(
                "Uyarı",
                "PDF ve Excel yolları aynı olamaz."
            )

            return

        self.log_text.configure(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state=tk.DISABLED)

        self._set_running(
            True,
            "Donanım ve OCR kontrol ediliyor..."
        )

        self._log("PDF: " + pdf_path)
        self._log("Excel: " + xlsx_path)

        threading.Thread(
            target=self._process_pdf,
            args=(pdf_path, xlsx_path),
            daemon=True
        ).start()


def main():

    root = tk.Tk()

    app = PdfTabloAktariciApp(root)

    root.mainloop()


if __name__ == "__main__":

    main()