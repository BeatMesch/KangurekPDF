import io
import os
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import pymupdf as fitz
from PIL import Image, ImageDraw, ImageWin
import win32print
import win32ui

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


class KangurekLabelApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("KangurekPDF - Przygotowanie etykiet kurierskich")
        self.geometry("1220x900")
        self.minsize(1000, 750)

        self.input_pdf_path = None
        self.raw_page_img = None          # Zbuforowany obraz strony / zdjęcia
        self.base_clean_label = None      # Czysta etykieta po wycięciu (przed obrotem)
        self.processed_label_img = None   # Etykieta po dobraniu obrotu pod wymiary kangurka
        self.preview_ctk_image = None
        self._resize_after_id = None

        # Wymiary A4 w punktach PDF (1 mm = 2.83464567 pt)
        self.MM_TO_PT = 72.0 / 25.4
        self.A4_W = 210.0 * self.MM_TO_PT
        self.A4_H = 297.0 * self.MM_TO_PT

        self._build_ui()

    def _build_ui(self):
        self.grid_columnconfigure(0, weight=0)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # === LEWY PANEL (STEROWANIE) ===
        self.sidebar = ctk.CTkFrame(self, width=340, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew", padx=(0, 2))
        self.sidebar.grid_propagate(False)

        ctk.CTkLabel(
            self.sidebar,
            text="📦 KangurekPDF",
            font=ctk.CTkFont(size=24, weight="bold")
        ).pack(pady=(15, 2), padx=20, anchor="w")

        ctk.CTkLabel(
            self.sidebar,
            text="Centrowanie etykiety w polu kangurka\nw lewym górnym rogu kartki A4",
            font=ctk.CTkFont(size=11),
            text_color="gray70",
            justify="left"
        ).pack(pady=(0, 10), padx=20, anchor="w")

        # PRZEŁĄCZNIK FIRM KURIERSKICH (PROFILI) NA GÓRZE
        ctk.CTkLabel(
            self.sidebar,
            text="Profil kuriera:",
            font=ctk.CTkFont(size=13, weight="bold")
        ).pack(padx=20, pady=(2, 4), anchor="w")

        self.courier_profile_var = ctk.StringVar(value="Vinted (InPost)")
        self.segment_courier = ctk.CTkSegmentedButton(
            self.sidebar,
            values=["Vinted (InPost)", "Orlen Paczka", "Inne"],
            variable=self.courier_profile_var,
            command=self._on_profile_change
        )
        self.segment_courier.pack(fill="x", padx=20, pady=(0, 10))

        # Krok 1: Wczytanie pliku (PDF lub Obraz)
        self.btn_load = ctk.CTkButton(
            self.sidebar,
            text="📂 Wybierz etykietę (PDF / Obraz)",
            height=40,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self.load_file
        )
        self.btn_load.pack(fill="x", padx=20, pady=(0, 6))

        self.lbl_filename = ctk.CTkLabel(
            self.sidebar,
            text="Nie wybrano pliku",
            font=ctk.CTkFont(size=12),
            text_color="gray60",
            wraplength=300
        )
        self.lbl_filename.pack(padx=20, pady=(0, 8), anchor="w")

        ctk.CTkFrame(self.sidebar, height=2, fg_color="gray25").pack(fill="x", padx=20, pady=2)

        # Krok 2: Tryb wycinania (Vinted 2 kopie vs pojedyncza)
        ctk.CTkLabel(
            self.sidebar,
            text="Tryb wycinania (gdy są 2 kopie):",
            font=ctk.CTkFont(size=13, weight="bold")
        ).pack(padx=20, pady=(6, 4), anchor="w")

        self.crop_mode_var = ctk.StringVar(value="Auto (utnij na linii z nożyczkami)")
        self.combo_crop_mode = ctk.CTkOptionMenu(
            self.sidebar,
            values=[
                "Auto (utnij na linii z nożyczkami)",
                "Zostaw tylko 1. kopię (po lewej / u góry)",
                "Cała etykieta (pojedyncza)"
            ],
            variable=self.crop_mode_var,
            command=self._reprocess_label
        )
        self.combo_crop_mode.pack(fill="x", padx=20, pady=(0, 8))

        # Przełącznik usuwania bocznych napisów instrukcji
        self.strip_notes_var = ctk.BooleanVar(value=True)
        self.switch_strip_notes = ctk.CTkSwitch(
            self.sidebar,
            text="Usuń napisy instrukcji obok ramki",
            variable=self.strip_notes_var,
            command=self._reprocess_label
        )
        self.switch_strip_notes.pack(padx=20, pady=(2, 8), anchor="w")

        # Krok 3: Obrót etykiety
        ctk.CTkLabel(
            self.sidebar,
            text="Orientacja / Obrót etykiety:",
            font=ctk.CTkFont(size=13, weight="bold")
        ).pack(padx=20, pady=(2, 4), anchor="w")

        self.rotate_var = ctk.StringVar(value="Auto (dopasuj do kształtu kangurka)")
        self.combo_rotate = ctk.CTkOptionMenu(
            self.sidebar,
            values=[
                "Auto (dopasuj do kształtu kangurka)",
                "0° (bez obrotu)",
                "90° w lewo (poziomo)",
                "90° w prawo (pionowo)",
                "180° (do góry nogami)"
            ],
            variable=self.rotate_var,
            command=self._apply_rotation_and_preview
        )
        self.combo_rotate.pack(fill="x", padx=20, pady=(0, 8))

        # Krok 4: Dokładne wymiary pola kangurka (domyślnie 16.0 cm x 11.0 cm)
        ctk.CTkLabel(
            self.sidebar,
            text="Wymiary okienka kangurka (cm):",
            font=ctk.CTkFont(size=13, weight="bold")
        ).pack(padx=20, pady=(4, 4), anchor="w")

        dim_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        dim_frame.pack(fill="x", padx=20, pady=(0, 6))
        dim_frame.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(dim_frame, text="Szerokość (cm):", font=ctk.CTkFont(size=12), text_color="gray75").grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(dim_frame, text="Wysokość (cm):", font=ctk.CTkFont(size=12), text_color="gray75").grid(row=0, column=1, sticky="w", padx=(8, 0))

        self.entry_w = ctk.CTkEntry(dim_frame, height=28)
        self.entry_w.insert(0, "16")
        self.entry_w.grid(row=1, column=0, sticky="ew", pady=(2, 0))
        self.entry_w.bind("<KeyRelease>", lambda e: self._apply_rotation_and_preview())

        self.entry_h = ctk.CTkEntry(dim_frame, height=28)
        self.entry_h.insert(0, "11")
        self.entry_h.grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(2, 0))
        self.entry_h.bind("<KeyRelease>", lambda e: self._apply_rotation_and_preview())

        # Margines wewnętrzny w kangurku (domyślnie 0 mm)
        self.lbl_margin = ctk.CTkLabel(
            self.sidebar,
            text="Margines wewnątrz kangurka: 0 mm",
            font=ctk.CTkFont(size=12)
        )
        self.lbl_margin.pack(padx=20, pady=(4, 0), anchor="w")

        self.slider_margin = ctk.CTkSlider(
            self.sidebar,
            from_=0,
            to=15,
            number_of_steps=15,
            command=self._on_margin_change
        )
        self.slider_margin.set(0)
        self.slider_margin.pack(fill="x", padx=20, pady=(2, 8))

        # Przełącznik ramki kangurka
        self.show_guides_var = ctk.BooleanVar(value=True)
        self.switch_guides = ctk.CTkSwitch(
            self.sidebar,
            text="Pokaż ramkę kangurka na podglądzie",
            variable=self.show_guides_var,
            command=self.update_preview
        )
        self.switch_guides.pack(padx=20, pady=2, anchor="w")

        # Wybór drukarki
        ctk.CTkFrame(self.sidebar, height=2, fg_color="gray25").pack(fill="x", padx=20, pady=8)

        ctk.CTkLabel(
            self.sidebar,
            text="Wybierz drukarkę:",
            font=ctk.CTkFont(size=13, weight="bold")
        ).pack(padx=20, pady=(0, 4), anchor="w")

        printers = self._get_printers()
        default_printer = self._get_default_printer()
        self.printer_var = ctk.StringVar(
            value=default_printer if default_printer in printers else (printers[0] if printers else "Brak drukarek")
        )

        self.combo_printers = ctk.CTkOptionMenu(
            self.sidebar,
            values=printers if printers else ["Brak drukarek"],
            variable=self.printer_var
        )
        self.combo_printers.pack(fill="x", padx=20, pady=(0, 8))

        # Przyciski akcji na dole
        self.btn_print = ctk.CTkButton(
            self.sidebar,
            text="🖨️ DRUKUJ TERAZ",
            height=42,
            fg_color="#1f8b4c",
            hover_color="#176b3a",
            font=ctk.CTkFont(size=14, weight="bold"),
            state="disabled",
            command=self.print_pdf
        )
        self.btn_print.pack(fill="x", padx=20, pady=(4, 8), side="bottom")

        self.btn_save = ctk.CTkButton(
            self.sidebar,
            text="💾 Zapisz gotowy PDF",
            height=34,
            fg_color="gray30",
            hover_color="gray40",
            state="disabled",
            command=self.save_pdf
        )
        self.btn_save.pack(fill="x", padx=20, pady=(0, 4), side="bottom")

        # === PRAWY PANEL (DUŻY PODGLĄD A4) ===
        self.preview_container = ctk.CTkFrame(self, fg_color="#18181b", corner_radius=12)
        self.preview_container.grid(row=0, column=1, sticky="nsew", padx=14, pady=14)
        self.preview_container.bind("<Configure>", self._on_preview_resize)

        self.lbl_preview_title = ctk.CTkLabel(
            self.preview_container,
            text="Podgląd kartki A4 — czerwona ramka = okienko kangurka (16.0 × 11.0 cm)",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="gray80"
        )
        self.lbl_preview_title.pack(pady=(8, 4))

        self.canvas_label = ctk.CTkLabel(
            self.preview_container,
            text="Wgraj plik PDF lub obraz z etykietą,\naby zobaczyć duży podgląd na kartce A4.",
            font=ctk.CTkFont(size=16),
            text_color="gray50"
        )
        self.canvas_label.pack(expand=True, fill="both", padx=8, pady=(0, 8))

    def _on_profile_change(self, value):
        """Automatyczne ustawianie parametrów w zależności od wybranego kuriera."""
        if "Vinted" in value:
            self.entry_w.delete(0, tk.END)
            self.entry_w.insert(0, "16")
            self.entry_h.delete(0, tk.END)
            self.entry_h.insert(0, "11")
            self.crop_mode_var.set("Auto (utnij na linii z nożyczkami)")
            self.strip_notes_var.set(True)
            self.rotate_var.set("Auto (dopasuj do kształtu kangurka)")
        elif "Orlen" in value:
            # Orlen Paczka w poziomie dla kangurka 16x11 cm
            self.entry_w.delete(0, tk.END)
            self.entry_w.insert(0, "16")
            self.entry_h.delete(0, tk.END)
            self.entry_h.insert(0, "11")
            self.crop_mode_var.set("Cała etykieta (pojedyncza)")
            self.strip_notes_var.set(False)
            self.rotate_var.set("Auto (dopasuj do kształtu kangurka)")
        
        if self.raw_page_img is not None:
            self._reprocess_label()

    def _on_preview_resize(self, event):
        if self.processed_label_img is None:
            return
        if self._resize_after_id:
            self.after_cancel(self._resize_after_id)
        self._resize_after_id = self.after(60, self.update_preview)

    def _get_kangurek_dimensions_pt(self):
        try:
            w_cm = float(self.entry_w.get().replace(",", "."))
            h_cm = float(self.entry_h.get().replace(",", "."))
            w_cm = max(2.0, min(21.0, w_cm))
            h_cm = max(2.0, min(29.7, h_cm))
        except ValueError:
            w_cm, h_cm = 16.0, 11.0
        return (w_cm * 10.0 * self.MM_TO_PT), (h_cm * 10.0 * self.MM_TO_PT), w_cm, h_cm

    def _get_printers(self):
        try:
            flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
            return [p[2] for p in win32print.EnumPrinters(flags)]
        except Exception:
            return []

    def _get_default_printer(self):
        try:
            return win32print.GetDefaultPrinter()
        except Exception:
            return ""

    def _on_margin_change(self, value):
        self.lbl_margin.configure(text=f"Margines wewnątrz kangurka: {int(value)} mm")
        self.update_preview()

    def load_file(self):
        path = filedialog.askopenfilename(
            title="Wybierz etykietę (PDF lub obraz)",
            filetypes=[
                ("Wszystkie obsługiwane", "*.pdf *.jpg *.jpeg *.png"),
                ("Pliki PDF", "*.pdf"),
                ("Obrazy (JPG, PNG)", "*.jpg *.jpeg *.png")
            ]
        )
        if not path:
            return

        try:
            self.input_pdf_path = path
            ext = os.path.splitext(path)[1].lower()

            if ext == ".pdf":
                src_doc = fitz.open(path)
                src_page = src_doc[0]
                pix = src_page.get_pixmap(dpi=350, alpha=False)
                self.raw_page_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                src_doc.close()
            else:
                self.raw_page_img = Image.open(path).convert("RGB")

            self.lbl_filename.configure(text=f"Plik: {os.path.basename(path)}", text_color="#4da6ff")
            self.btn_print.configure(state="normal")
            self.btn_save.configure(state="normal")
            self._reprocess_label()
        except Exception as e:
            messagebox.showerror("Błąd wczytywania", f"Nie udało się otworzyć pliku:\n{e}")

    def _fast_col_activity(self, mask_img):
        w, h = mask_img.size
        scale = min(1.0, 350.0 / max(w, h))
        sw, sh = max(1, int(w * scale)), max(1, int(h * scale))
        small = mask_img.resize((sw, sh), Image.Resampling.BILINEAR)
        raw = small.tobytes()

        col_counts = [0] * sw
        row_counts = [0] * sh
        for y in range(sh):
            row_offset = y * sw
            r_sum = 0
            for x in range(sw):
                if raw[row_offset + x] > 40:
                    col_counts[x] += 1
                    r_sum += 1
            row_counts[y] = r_sum

        return col_counts, row_counts, sw, sh

    def _trim_outer_instructions(self, img):
        gray = img.convert("L")
        mask = gray.point(lambda p: 255 if p < 230 else 0)
        col_counts, row_counts, sw, sh = self._fast_col_activity(mask)
        w, h = img.size

        x0_frac, x1_frac, y0_frac, y1_frac = 0.0, 1.0, 0.0, 1.0

        # Lewa krawędź
        in_text = False
        for x in range(int(sw * 0.18)):
            if 0 < col_counts[x] < sh * 0.45:
                in_text = True
            elif in_text and col_counts[x] <= 1:
                for x_frame in range(x, int(sw * 0.22)):
                    if col_counts[x_frame] > sh * 0.45:
                        x0_frac = max(0.0, (x_frame - 1) / sw)
                        break
                break

        # Prawa krawędź
        in_text = False
        for x in range(sw - 1, int(sw * 0.82), -1):
            if 0 < col_counts[x] < sh * 0.45:
                in_text = True
            elif in_text and col_counts[x] <= 1:
                for x_frame in range(x, int(sw * 0.78), -1):
                    if col_counts[x_frame] > sh * 0.45:
                        x1_frac = min(1.0, (x_frame + 2) / sw)
                        break
                break

        # Dolna krawędź
        in_text = False
        for y in range(sh - 1, int(sh * 0.85), -1):
            if 0 < row_counts[y] < sw * 0.45:
                in_text = True
            elif in_text and row_counts[y] <= 1:
                for y_frame in range(y, int(sh * 0.80), -1):
                    if row_counts[y_frame] > sw * 0.45:
                        y1_frac = min(1.0, (y_frame + 2) / sh)
                        break
                break

        crop_box = (
            max(0, int(x0_frac * w) - 3),
            max(0, int(y0_frac * h) - 3),
            min(w, int(x1_frac * w) + 3),
            min(h, int(y1_frac * h) + 3),
        )
        return img.crop(crop_box)

    def _reprocess_label(self, *args):
        if self.raw_page_img is None:
            return

        img = self.raw_page_img.copy()

        # 1. Przycięcie zewnętrznych białych marginesów
        gray = img.convert("L")
        mask = gray.point(lambda p: 255 if p < 240 else 0)
        bbox = mask.getbbox()
        if bbox:
            pad = 8
            bbox = (
                max(0, bbox[0] - pad),
                max(0, bbox[1] - pad),
                min(img.width, bbox[2] + pad),
                min(img.height, bbox[3] + pad),
            )
            img = img.crop(bbox)
            mask = mask.crop(bbox)

        w, h = img.size
        mode = self.crop_mode_var.get()

        # 2. Odcięcie drugiej kopii (gdy jest linia z nożyczkami w środku)
        if "Cała etykieta" not in mode:
            col_counts, row_counts, sw, sh = self._fast_col_activity(mask)

            mid_x_range = range(int(sw * 0.45), int(sw * 0.55))
            best_sx = min(mid_x_range, key=lambda x: col_counts[x])

            mid_y_range = range(int(sh * 0.45), int(sh * 0.55))
            best_sy = min(mid_y_range, key=lambda y: row_counts[y])

            is_split_x = col_counts[best_sx] < (sh * 0.04) and w > h * 0.85
            is_split_y = row_counts[best_sy] < (sw * 0.04) and h > w * 0.85

            best_x = int((best_sx / sw) * w)
            best_y = int((best_sy / sh) * h)

            if "Zostaw tylko 1. kopię" in mode:
                if w >= h:
                    img = img.crop((0, 0, max(10, best_x - 8), h))
                else:
                    img = img.crop((0, 0, w, max(10, best_y - 8)))
            elif "Auto" in mode:
                if is_split_x:
                    img = img.crop((0, 0, max(10, best_x - 8), h))
                elif is_split_y:
                    img = img.crop((0, 0, w, max(10, best_y - 8)))

            gray2 = img.convert("L")
            mask2 = gray2.point(lambda p: 255 if p < 240 else 0)
            bbox2 = mask2.getbbox()
            if bbox2:
                pad = 6
                img = img.crop((
                    max(0, bbox2[0] - pad),
                    max(0, bbox2[1] - pad),
                    min(img.width, bbox2[2] + pad),
                    min(img.height, bbox2[3] + pad),
                ))

        if self.strip_notes_var.get():
            rotated_temp = False
            if img.width > img.height:
                img = img.rotate(-90, expand=True)
                rotated_temp = True
            
            img = self._trim_outer_instructions(img)
            
            if rotated_temp:
                img = img.rotate(90, expand=True)

        self.base_clean_label = img
        self._apply_rotation_and_preview()

    def _apply_rotation_and_preview(self, *args):
        if self.base_clean_label is None:
            return

        img = self.base_clean_label.copy()
        _, _, w_cm, h_cm = self._get_kangurek_dimensions_pt()
        rot_choice = self.rotate_var.get()

        if "Auto" in rot_choice:
            kangurek_is_landscape = w_cm > h_cm
            label_is_landscape = img.width > img.height
            if kangurek_is_landscape != label_is_landscape:
                img = img.rotate(90, expand=True)
        elif "0°" in rot_choice:
            pass
        elif "90° w lewo" in rot_choice:
            img = img.rotate(90, expand=True)
        elif "90° w prawo" in rot_choice:
            img = img.rotate(-90, expand=True)
        elif "180°" in rot_choice:
            img = img.rotate(180, expand=True)

        self.processed_label_img = img
        self.update_preview()

    def _calculate_placement_mm_and_px(self, canvas_w, canvas_h):
        zone_w_pt, zone_h_pt, w_cm, h_cm = self._get_kangurek_dimensions_pt()
        margin_pt = self.slider_margin.get() * self.MM_TO_PT

        avail_w_pt = max(10.0, zone_w_pt - (2 * margin_pt))
        avail_h_pt = max(10.0, zone_h_pt - (2 * margin_pt))

        img_w, img_h = self.processed_label_img.size
        scale = min(avail_w_pt / img_w, avail_h_pt / img_h)

        final_w_pt = img_w * scale
        final_h_pt = img_h * scale

        offset_x_pt = (zone_w_pt - final_w_pt) / 2.0
        offset_y_pt = (zone_h_pt - final_h_pt) / 2.0

        px_per_pt_x = canvas_w / self.A4_W
        px_per_pt_y = canvas_h / self.A4_H

        x = int(offset_x_pt * px_per_pt_x)
        y = int(offset_y_pt * px_per_pt_y)
        w = max(1, int(final_w_pt * px_per_pt_x))
        h = max(1, int(final_h_pt * px_per_pt_y))

        kx = int(zone_w_pt * px_per_pt_x)
        ky = int(zone_h_pt * px_per_pt_y)

        return (x, y, w, h), (kx, ky), (w_cm, h_cm)

    def update_preview(self, *args):
        if self.processed_label_img is None:
            return

        container_w = max(350, self.preview_container.winfo_width() - 30)
        container_h = max(450, self.preview_container.winfo_height() - 55)

        aspect = self.A4_W / self.A4_H
        preview_h = container_h
        preview_w = int(preview_h * aspect)

        if preview_w > container_w:
            preview_w = container_w
            preview_h = int(preview_w / aspect)

        a4_canvas = Image.new("RGB", (preview_w, preview_h), (255, 255, 255))
        (lx, ly, lw, lh), (kx, ky), (w_cm, h_cm) = self._calculate_placement_mm_and_px(preview_w, preview_h)

        self.lbl_preview_title.configure(
            text=f"Podgląd kartki A4 — czerwona ramka = okienko kangurka ({w_cm:.1f} × {h_cm:.1f} cm)"
        )

        resized_label = self.processed_label_img.resize((lw, lh), Image.Resampling.BILINEAR)
        a4_canvas.paste(resized_label, (lx, ly))

        if self.show_guides_var.get():
            draw = ImageDraw.Draw(a4_canvas)
            dash = 10
            for x in range(0, kx, dash * 2):
                draw.line([(x, ky), (min(x + dash, kx), ky)], fill=(235, 64, 52), width=2)
            for y in range(0, ky, dash * 2):
                draw.line([(kx, y), (kx, min(y + dash, ky))], fill=(235, 64, 52), width=2)

        self.preview_ctk_image = ctk.CTkImage(
            light_image=a4_canvas,
            dark_image=a4_canvas,
            size=(preview_w, preview_h)
        )
        self.canvas_label.configure(image=self.preview_ctk_image, text="")

    def _build_final_pdf_bytes(self):
        zone_w_pt, zone_h_pt, _, _ = self._get_kangurek_dimensions_pt()
        margin_pt = self.slider_margin.get() * self.MM_TO_PT

        avail_w_pt = max(10.0, zone_w_pt - (2 * margin_pt))
        avail_h_pt = max(10.0, zone_h_pt - (2 * margin_pt))

        img_w, img_h = self.processed_label_img.size
        scale = min(avail_w_pt / img_w, avail_h_pt / img_h)
        final_w_pt = img_w * scale
        final_h_pt = img_h * scale

        offset_x_pt = (zone_w_pt - final_w_pt) / 2.0
        offset_y_pt = (zone_h_pt - final_h_pt) / 2.0
        target_rect = fitz.Rect(offset_x_pt, offset_y_pt, offset_x_pt + final_w_pt, offset_y_pt + final_h_pt)

        img_buffer = io.BytesIO()
        self.processed_label_img.save(img_buffer, format="PNG")
        img_bytes = img_buffer.getvalue()

        out_doc = fitz.open()
        out_page = out_doc.new_page(width=self.A4_W, height=self.A4_H)
        out_page.insert_image(target_rect, stream=img_bytes, keep_proportion=True)

        pdf_bytes = out_doc.tobytes()
        out_doc.close()
        return pdf_bytes

    def save_pdf(self):
        if self.processed_label_img is None:
            return

        default_name = "kangurek_" + os.path.splitext(os.path.basename(self.input_pdf_path))[0] + ".pdf"
        save_path = filedialog.asksaveasfilename(
            title="Zapisz gotową etykietę PDF",
            initialfile=default_name,
            defaultextension=".pdf",
            filetypes=[("Pliki PDF", "*.pdf")]
        )
        if save_path:
            pdf_bytes = self._build_final_pdf_bytes()
            with open(save_path, "wb") as f:
                f.write(pdf_bytes)
            messagebox.showinfo("Zapisano", "Gotowy plik PDF został zapisany!")

    def print_pdf(self):
        if self.processed_label_img is None:
            return

        selected_printer = self.printer_var.get()
        if not selected_printer or selected_printer == "Brak drukarek":
            messagebox.showwarning("Brak drukarki", "Nie wykryto żadnej drukarki w systemie.")
            return

        try:
            hdc = win32ui.CreateDC()
            hdc.CreatePrinterDC(selected_printer)

            dpi_x = hdc.GetDeviceCaps(88)
            dpi_y = hdc.GetDeviceCaps(90)
            phys_w = hdc.GetDeviceCaps(110)
            phys_h = hdc.GetDeviceCaps(111)
            offset_phys_x = hdc.GetDeviceCaps(112)
            offset_phys_y = hdc.GetDeviceCaps(113)

            a4_canvas = Image.new("RGB", (phys_w, phys_h), (255, 255, 255))

            zone_w_pt, zone_h_pt, _, _ = self._get_kangurek_dimensions_pt()
            margin_pt = self.slider_margin.get() * self.MM_TO_PT

            avail_w_pt = max(10.0, zone_w_pt - (2 * margin_pt))
            avail_h_pt = max(10.0, zone_h_pt - (2 * margin_pt))

            img_w, img_h = self.processed_label_img.size
            scale = min(avail_w_pt / img_w, avail_h_pt / img_h)

            final_w_pt = img_w * scale
            final_h_pt = img_h * scale

            offset_x_pt = (zone_w_pt - final_w_pt) / 2.0
            offset_y_pt = (zone_h_pt - final_h_pt) / 2.0

            target_x = int((offset_x_pt / 72.0) * dpi_x)
            target_y = int((offset_y_pt / 72.0) * dpi_y)
            target_w = max(1, int((final_w_pt / 72.0) * dpi_x))
            target_h = max(1, int((final_h_pt / 72.0) * dpi_y))

            sharp_label = self.processed_label_img.resize((target_w, target_h), Image.Resampling.LANCZOS)
            a4_canvas.paste(sharp_label, (target_x, target_y))

            hdc.StartDoc(f"KangurekPDF - {os.path.basename(self.input_pdf_path)}")
            hdc.StartPage()

            dib = ImageWin.Dib(a4_canvas)
            dib.draw(
                hdc.GetHandleOutput(),
                (-offset_phys_x, -offset_phys_y, phys_w - offset_phys_x, phys_h - offset_phys_y)
            )

            hdc.EndPage()
            hdc.EndDoc()
            hdc.DeleteDC()

        except Exception as e:
            messagebox.showerror("Błąd drukowania", f"Wystąpił problem podczas drukowania:\n{e}")


if __name__ == "__main__":
    app = KangurekLabelApp()
    app.mainloop()