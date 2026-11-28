"""Modern CustomTkinter GUI (and optional --cli router) for RTL Fixer."""

from __future__ import annotations

import os
import platform
import subprocess
import sys
import threading
import webbrowser
from pathlib import Path
from tkinter import filedialog

import customtkinter as ctk

from rtl_fixer import (
    FileType,
    FixOptions,
    FixReport,
    __version__,
    collect_supported_files,
    detect_file_type,
    fix_file,
)
from rtl_fixer.cli import main as cli_main
from rtl_fixer.win_dnd import enable_windows_drag_and_drop

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

_UI_FONT_FAMILY = "DejaVu Sans" if platform.system() == "Linux" else "Tahoma"
FONT_UI = (_UI_FONT_FAMILY, 13)
FONT_BOLD = (_UI_FONT_FAMILY, 13, "bold")
FONT_TITLE = (_UI_FONT_FAMILY, 18, "bold")
FONT_SMALL = (_UI_FONT_FAMILY, 11)
FONT_HINT = (_UI_FONT_FAMILY, 10)


def rtl_ui(text: str) -> str:
    """Wrap UI strings in Unicode RLE/PDF so mixed Persian+English renders in natural RTL order."""
    if not text:
        return text
    return "\n".join(f"\u202b{line}\u202c" if line else "" for line in text.split("\n"))


class WordFixerApp(ctk.CTk):
    """Desktop GUI for fixing RTL/BiDi layout across Office, ODF, and Subtitle files."""

    def __init__(self, initial_inputs: list[str] | None = None) -> None:
        super().__init__()
        self.title(rtl_ui(f"اصلاح‌گر هوشمند راست‌چین اسناد و زیرنویس (v{__version__})"))
        self.geometry("820x840")
        self.minsize(760, 730)

        self.queued_files: list[Path] = []
        self.last_output_dir: Path | None = None
        self.is_processing = False

        self._build_ui()
        self.after(150, self._attach_drag_and_drop)

        if initial_inputs:
            self.after(200, lambda: self._add_paths([Path(p) for p in initial_inputs]))

    @staticmethod
    def _create_rtl_checkbox(
        parent: ctk.CTkBaseClass,
        text: str,
        variable: ctk.BooleanVar,
        font: tuple[str, int] = FONT_SMALL,
        wraplength: int | None = None,
    ) -> ctk.CTkFrame:
        """Build a true RTL checkbox with the box on the right and clickable right-aligned text."""
        row = ctk.CTkFrame(parent, fg_color="transparent")
        cb = ctk.CTkCheckBox(
            row,
            text="",
            variable=variable,
            width=24,
            checkbox_width=19,
            checkbox_height=19,
        )
        cb.pack(side="right", padx=(6, 0))

        lbl_kwargs: dict[str, object] = {
            "text": rtl_ui(text),
            "font": font,
            "anchor": "e",
            "justify": "right",
            "cursor": "hand2",
        }
        if wraplength is not None:
            lbl_kwargs["wraplength"] = wraplength

        lbl = ctk.CTkLabel(row, **lbl_kwargs)
        lbl.pack(side="right", fill="x", expand=True)
        lbl.bind("<Button-1>", lambda _e: cb.toggle())
        return row

    def _build_ui(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(4, weight=1)

        # 1. Header Bar
        header = ctk.CTkFrame(self, corner_radius=12)
        header.grid(row=0, column=0, padx=16, pady=(14, 8), sticky="ew")
        header.grid_columnconfigure(1, weight=1)

        self.theme_switch = ctk.CTkSegmentedButton(
            header,
            values=["تیره", "روشن"],
            command=self._on_theme_change,
            font=FONT_SMALL,
            width=110,
        )
        self.theme_switch.set("تیره")
        self.theme_switch.grid(row=0, column=0, padx=12, pady=12, sticky="w")

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=1, padx=12, pady=8, sticky="e")

        ctk.CTkLabel(
            title_box,
            text=rtl_ui("راست‌چین و مرتب‌ساز هوشمند اسناد فارسی"),
            font=FONT_TITLE,
            anchor="e",
        ).pack(anchor="e")
        ctk.CTkLabel(
            title_box,
            text=rtl_ui(
                "پشتیبانی بدون نیاز به آفیس از Word · PowerPoint · Excel · LibreOffice (ODT/ODP/ODS) · زیرنویس (SRT/VTT)"
            ),
            font=FONT_SMALL,
            text_color=("gray35", "gray70"),
            anchor="e",
        ).pack(anchor="e")

        # 2. Drop Zone & Selection Buttons
        drop_card = ctk.CTkFrame(self, corner_radius=12, border_width=2, border_color=("gray70", "gray30"))
        drop_card.grid(row=1, column=0, padx=16, pady=6, sticky="ew")
        drop_card.grid_columnconfigure(0, weight=1)

        self.drop_label = ctk.CTkLabel(
            drop_card,
            text=rtl_ui(
                "فایل‌ها یا پوشه‌ها را اینجا بکشید و رها کنید (Drag & Drop)\nDOCX · PPTX · XLSX · ODT · ODP · ODS · SRT · VTT"
            ),
            font=FONT_UI,
            justify="center",
        )
        self.drop_label.grid(row=0, column=0, padx=16, pady=(12, 8))

        btn_row = ctk.CTkFrame(drop_card, fg_color="transparent")
        btn_row.grid(row=1, column=0, padx=12, pady=(2, 10))

        self.btn_clear = ctk.CTkButton(
            btn_row,
            text="پاک کردن لیست",
            command=self._clear_files,
            font=FONT_SMALL,
            fg_color=("gray60", "gray30"),
            hover_color=("gray50", "gray40"),
            width=115,
            height=34,
        )
        self.btn_clear.pack(side="left", padx=6)

        self.btn_folder = ctk.CTkButton(
            btn_row,
            text=rtl_ui("انتخاب پوشه (گروهی)"),
            command=self._pick_folder,
            font=FONT_UI,
            width=165,
            height=34,
        )
        self.btn_folder.pack(side="left", padx=6)

        self.btn_files = ctk.CTkButton(
            btn_row,
            text=rtl_ui("انتخاب فایل(ها)"),
            command=self._pick_files,
            font=FONT_BOLD,
            width=155,
            height=34,
        )
        self.btn_files.pack(side="left", padx=6)

        self.queue_summary = ctk.CTkLabel(
            drop_card,
            text=rtl_ui("هنوز فایلی در صف نیست"),
            font=FONT_SMALL,
            text_color=("gray40", "gray65"),
        )
        self.queue_summary.grid(row=2, column=0, padx=12, pady=(0, 10))

        # 3. Smart Options Grid
        opts_card = ctk.CTkFrame(self, corner_radius=12)
        opts_card.grid(row=2, column=0, padx=16, pady=6, sticky="ew")
        opts_card.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkLabel(opts_card, text=rtl_ui("تنظیمات هوشمند اصلاح:"), font=FONT_BOLD, anchor="e").grid(
            row=0, column=1, padx=14, pady=(10, 4), sticky="e"
        )

        self.var_preserve_center = ctk.BooleanVar(value=True)
        self.var_preserve_ltr = ctk.BooleanVar(value=True)
        self.var_fix_tables = ctk.BooleanVar(value=True)
        self.var_fix_punct = ctk.BooleanVar(value=True)
        self.var_strip_bidi = ctk.BooleanVar(value=True)
        self.var_norm_persian = ctk.BooleanVar(value=True)
        self.var_sync_cs = ctk.BooleanVar(value=True)
        self.var_wrap_subtitle = ctk.BooleanVar(value=True)
        self.var_fix_stretched_justify = ctk.BooleanVar(value=True)
        self.var_all_justify_to_right = ctk.BooleanVar(value=False)

        checkbox_defs = [
            (0, 1, "حفظ تیترها و سلول‌های وسط‌چین", self.var_preserve_center),
            (0, 0, "حفظ بخش‌های تماماً انگلیسی", self.var_preserve_ltr),
            (1, 1, "راست‌به‌چین کردن جداول و شیت‌های اکسل", self.var_fix_tables),
            (1, 0, "اصلاح پرانتز، کروشه و علائم معکوس", self.var_fix_punct),
            (2, 1, "حذف کاراکترهای مخفی جهت‌نما (LRM/RLM)", self.var_strip_bidi),
            (2, 0, "تبدیل ي/ك عربی به ی/ک فارسی", self.var_norm_persian),
            (3, 1, "همگام‌سازی سایز و استایل فارسی (szCs/bCs)", self.var_sync_cs),
            (3, 0, "تثبیت جهت زیرنویس SRT/VTT برای پخش‌کننده‌ها", self.var_wrap_subtitle),
        ]
        for r_idx, c_idx, label_text, var in checkbox_defs:
            cb_row = self._create_rtl_checkbox(opts_card, label_text, var)
            cb_row.grid(row=r_idx + 1, column=c_idx, padx=14, pady=3, sticky="ew")

        # Dedicated Justify / Distributed section with clear explanation
        justify_box = ctk.CTkFrame(opts_card, corner_radius=8, fg_color=("gray85", "gray20"))
        justify_box.grid(row=5, column=0, columnspan=2, padx=12, pady=(8, 6), sticky="ew")
        justify_box.grid_columnconfigure(0, weight=1)

        j_row1 = self._create_rtl_checkbox(
            justify_box,
            "راست‌چین کردن متن‌های کشیده و فاصله‌دار (Distributed / Kashida / خطوط شکسته‌شده)",
            self.var_fix_stretched_justify,
        )
        j_row1.grid(row=0, column=0, padx=10, pady=(8, 2), sticky="ew")

        j_row2 = self._create_rtl_checkbox(
            justify_box,
            "تبدیل همه متن‌های Justify معمولی (تراز دوطرفه / Between) به راست‌چین ساده",
            self.var_all_justify_to_right,
        )
        j_row2.grid(row=1, column=0, padx=10, pady=(2, 4), sticky="ew")

        ctk.CTkLabel(
            justify_box,
            text=rtl_ui(
                "توضیح: در حالت Justify / Distributed (مثل تراز کشیده یا کپی از وب)، ورد و پاورپوینت\n"
                "برای پر کردن عرض خط بین کلمات فاصله‌های بزرگ می‌اندازند:\n"
                "• گزینه اول فقط حالت‌های کشیده/فاصله‌دار (Distributed، کشیدگی و سطرهای Shift+Enter) را راست‌چین می‌کند.\n"
                "• گزینه دوم تمام پاراگراف‌ها و سلول‌های Justify معمولی را هم به راست‌چین بدون فاصله اضافی تبدیل می‌کند."
            ),
            font=FONT_HINT,
            text_color=("gray30", "gray75"),
            anchor="e",
            justify="right",
        ).grid(row=2, column=0, padx=14, pady=(0, 8), sticky="e")

        font_row = ctk.CTkFrame(opts_card, fg_color="transparent")
        font_row.grid(row=6, column=0, columnspan=2, padx=14, pady=(4, 10), sticky="ew")
        font_row.grid_columnconfigure(0, weight=1)

        self.font_choice = ctk.CTkOptionMenu(
            font_row,
            values=["بدون تغییر (فونت اصلی)", "Vazirmatn", "B Nazanin", "IRANSans", "Tahoma", "Sahel"],
            font=FONT_SMALL,
            width=190,
        )
        self.font_choice.set("بدون تغییر (فونت اصلی)")
        self.font_choice.pack(side="left", padx=(0, 8))
        ctk.CTkLabel(font_row, text=rtl_ui("فونت فارسی (اختیاری):"), font=FONT_SMALL).pack(side="left")

        self.var_overwrite = ctk.BooleanVar(value=False)
        cb_over = self._create_rtl_checkbox(
            font_row,
            "ذخیره روی فایل اصلی (بدون پسوند _RTL)",
            self.var_overwrite,
        )
        cb_over.pack(side="right")

        # 4. Run Button & Progress Bar
        action_bar = ctk.CTkFrame(self, fg_color="transparent")
        action_bar.grid(row=3, column=0, padx=16, pady=4, sticky="ew")
        action_bar.grid_columnconfigure(0, weight=1)

        top_act = ctk.CTkFrame(action_bar, fg_color="transparent")
        top_act.grid(row=0, column=0, sticky="ew")
        top_act.grid_columnconfigure(1, weight=1)

        self.btn_open_out = ctk.CTkButton(
            top_act,
            text="باز کردن پوشه خروجی",
            command=self._open_last_output_dir,
            font=FONT_SMALL,
            state="disabled",
            fg_color=("gray55", "gray30"),
            width=155,
            height=40,
        )
        self.btn_open_out.grid(row=0, column=0, padx=(0, 10))

        self.btn_run = ctk.CTkButton(
            top_act,
            text="شروع راست‌چین و اصلاح فایل‌ها",
            command=self._start_processing,
            font=FONT_BOLD,
            height=40,
        )
        self.btn_run.grid(row=0, column=1, sticky="ew")

        self.progress_bar = ctk.CTkProgressBar(action_bar)
        self.progress_bar.set(0)
        self.progress_bar.grid(row=1, column=0, pady=(8, 4), sticky="ew")

        self.status_label = ctk.CTkLabel(
            action_bar,
            text=rtl_ui("آماده دریافت فایل..."),
            font=FONT_SMALL,
            text_color=("gray35", "gray70"),
            anchor="e",
        )
        self.status_label.grid(row=2, column=0, sticky="e")

        # 5. Report Log Box (true right-aligned RTL lines)
        self.log_box = ctk.CTkTextbox(self, font=(_UI_FONT_FAMILY, 12), wrap="word")
        self.log_box.grid(row=4, column=0, padx=16, pady=(4, 6), sticky="nsew")
        self.log_box._textbox.tag_configure("rtl", justify="right")
        self.log_box.configure(state="disabled")

        # 6. Creator & Community Support Bar
        footer = ctk.CTkFrame(self, corner_radius=10, fg_color=("gray88", "gray16"))
        footer.grid(row=5, column=0, padx=16, pady=(2, 12), sticky="ew")
        footer.grid_columnconfigure(0, weight=1)

        links_box = ctk.CTkFrame(footer, fg_color="transparent")
        links_box.grid(row=0, column=0, padx=10, pady=6, sticky="w")

        social_links = [
            ("گیت‌هاب ⭐", "https://github.com/Fadakari/rtl-fixer"),
            ("اینستاگرام", "https://instagram.com/fadakardev"),
            ("گروه تلگرام", "https://t.me/fadakargroup"),
            ("کانال تلگرام", "https://t.me/fadakardev"),
            ("یوتیوب", "https://www.youtube.com/@ErfanFadakar-f8m"),
            ("fadakar-dev.ir", "https://fadakar-dev.ir"),
        ]
        for label, url in social_links:
            btn = ctk.CTkButton(
                links_box,
                text=rtl_ui(label),
                command=lambda u=url: webbrowser.open(u),
                font=FONT_HINT,
                fg_color=("gray75", "gray25"),
                hover_color=("gray65", "gray35"),
                text_color=("gray15", "gray90"),
                height=26,
                width=0,
                corner_radius=6,
            )
            btn.pack(side="left", padx=2)

        ctk.CTkLabel(
            footer,
            text=rtl_ui("ساخته‌شده توسط عرفان فداکار:"),
            font=FONT_HINT,
            text_color=("gray35", "gray70"),
            anchor="e",
        ).grid(row=0, column=1, padx=10, pady=6, sticky="e")

    def _on_theme_change(self, choice: str) -> None:
        ctk.set_appearance_mode("dark" if choice == "تیره" else "light")

    def _attach_drag_and_drop(self) -> None:
        attached = enable_windows_drag_and_drop(self, self._add_paths)
        if not attached and sys.platform != "win32":
            self.drop_label.configure(
                text=rtl_ui(
                    "فایل‌ها یا پوشه مورد نظر را از دکمه‌های زیر انتخاب کنید\nDOCX · PPTX · XLSX · ODT · ODP · ODS · SRT · VTT"
                )
            )

    def _pick_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="انتخاب فایل‌های اسناد یا زیرنویس",
            filetypes=[
                ("All Supported", "*.docx *.pptx *.xlsx *.odt *.odp *.ods *.srt *.vtt"),
                ("Microsoft Office", "*.docx *.pptx *.xlsx"),
                ("LibreOffice / OpenDocument", "*.odt *.odp *.ods"),
                ("Subtitles", "*.srt *.vtt"),
                ("All Files", "*.*"),
            ],
        )
        if files:
            self._add_paths([Path(f) for f in files])

    def _pick_folder(self) -> None:
        folder = filedialog.askdirectory(title="انتخاب پوشه حاوی فایل‌ها")
        if folder:
            self._add_paths([Path(folder)])

    def _add_paths(self, paths: list[Path]) -> None:
        discovered = collect_supported_files(paths, recursive=True)
        existing = {p.resolve() for p in self.queued_files}
        added = 0
        for p in discovered:
            res = p.resolve()
            if res not in existing:
                existing.add(res)
                self.queued_files.append(p)
                added += 1

        self._update_queue_summary()
        if added > 0:
            self._append_log(f"+ {added} فایل به صف اضافه شد (مجموع صف: {len(self.queued_files)}).")
        elif paths:
            self._append_log("! فایل جدید قابل پشتیبانی در مسیر انتخاب‌شده پیدا نشد.")

    def _clear_files(self) -> None:
        if self.is_processing:
            return
        self.queued_files.clear()
        self.progress_bar.set(0)
        self._update_queue_summary()
        self.status_label.configure(text=rtl_ui("صف فایل‌ها پاک شد."), text_color=("gray35", "gray70"))

    def _update_queue_summary(self) -> None:
        if not self.queued_files:
            self.queue_summary.configure(text=rtl_ui("هنوز فایلی در صف نیست"))
            return
        counts: dict[str, int] = {}
        for p in self.queued_files:
            ft = detect_file_type(p)
            key = ft.value.upper() if ft != FileType.UNKNOWN else "نامعتبر"
            counts[key] = counts.get(key, 0) + 1
        parts = [f"{k}: {v}" for k, v in counts.items()]
        self.queue_summary.configure(
            text=rtl_ui(f"تعداد کل فایل‌ها: {len(self.queued_files)}  (" + " | ".join(parts) + ")")
        )

    def _collect_options(self) -> FixOptions:
        font_sel = self.font_choice.get()
        persian_font = None if font_sel.startswith("بدون تغییر") else font_sel
        return FixOptions(
            preserve_center=self.var_preserve_center.get(),
            preserve_justify=not self.var_all_justify_to_right.get(),
            fix_stretched_justify=self.var_fix_stretched_justify.get(),
            preserve_pure_ltr=self.var_preserve_ltr.get(),
            fix_table_direction=self.var_fix_tables.get(),
            fix_punctuation=self.var_fix_punct.get(),
            strip_bidi_controls=self.var_strip_bidi.get(),
            normalize_persian_chars=self.var_norm_persian.get(),
            sync_cs_formatting=self.var_sync_cs.get(),
            wrap_subtitle_rtl=self.var_wrap_subtitle.get(),
            persian_font=persian_font,
            overwrite=self.var_overwrite.get(),
        )

    def _start_processing(self) -> None:
        if self.is_processing:
            return
        if not self.queued_files:
            self._pick_files()
            if not self.queued_files:
                return

        self.is_processing = True
        self._set_controls_enabled(False)
        self.progress_bar.set(0)
        self.status_label.configure(text=rtl_ui("در حال تحلیل و اصلاح فایل‌ها..."), text_color="gold")

        files_copy = list(self.queued_files)
        options = self._collect_options()
        threading.Thread(
            target=self._worker_run,
            args=(files_copy, options),
            daemon=True,
        ).start()

    def _worker_run(self, files: list[Path], options: FixOptions) -> None:
        total = len(files)
        ok_count = 0
        last_dir: Path | None = None

        for idx, fpath in enumerate(files, start=1):
            self.after(
                0,
                lambda i=idx, t=total, n=fpath.name: self._on_file_started(i, t, n),
            )
            rep = fix_file(fpath, options=options)
            if rep.success:
                ok_count += 1
                if rep.output_path is not None:
                    last_dir = rep.output_path.parent
            self.after(
                0,
                lambda r=rep, i=idx, t=total: self._on_file_finished(r, i, t),
            )

        self.after(
            0,
            lambda ok=ok_count, t=total, d=last_dir: self._on_batch_finished(ok, t, d),
        )

    def _on_file_started(self, idx: int, total: int, filename: str) -> None:
        self.status_label.configure(
            text=rtl_ui(f"در حال پردازش {idx} از {total}: {filename}"),
            text_color="gold",
        )

    def _on_file_finished(self, report: FixReport, idx: int, total: int) -> None:
        self.progress_bar.set(idx / max(total, 1))
        if report.success:
            out_name = report.output_path.name if report.output_path else "-"
            self._append_log(f"[موفق] {report.input_path.name}  ←  {out_name}")
            self._append_log(f"    {report.summary_persian()}")
            for warn in report.warnings:
                self._append_log(f"    [توجه] {warn}")
        else:
            self._append_log(f"[خطا] {report.input_path.name}")
            self._append_log(f"    {report.summary_persian()}")

    def _on_batch_finished(self, ok_count: int, total: int, last_dir: Path | None) -> None:
        self.is_processing = False
        self._set_controls_enabled(True)
        if last_dir is not None:
            self.last_output_dir = last_dir
            self.btn_open_out.configure(state="normal")

        if ok_count == total:
            self.status_label.configure(
                text=rtl_ui(f"عملیات کامل شد: هر {total} فایل با موفقیت اصلاح شدند."),
                text_color="lightgreen",
            )
        else:
            self.status_label.configure(
                text=rtl_ui(f"پایان پردازش: {ok_count} موفق، {total - ok_count} خطا."),
                text_color="orange",
            )

    def _set_controls_enabled(self, enabled: bool) -> None:
        state = "normal" if enabled else "disabled"
        self.btn_run.configure(state=state)
        self.btn_files.configure(state=state)
        self.btn_folder.configure(state=state)
        self.btn_clear.configure(state=state)

    def _append_log(self, line: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box._textbox.insert("end", rtl_ui(line) + "\n", "rtl")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _open_last_output_dir(self) -> None:
        if self.last_output_dir is None or not self.last_output_dir.exists():
            return
        if sys.platform == "win32":
            os.startfile(str(self.last_output_dir))
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(self.last_output_dir)])
        else:
            subprocess.Popen(["xdg-open", str(self.last_output_dir)])


def main() -> int:
    args = sys.argv[1:]
    if "--cli" in args:
        cli_args = [a for a in args if a != "--cli"]
        return cli_main(cli_args)

    initial_paths = [a for a in args if not a.startswith("-")]
    app = WordFixerApp(initial_inputs=initial_paths or None)
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
