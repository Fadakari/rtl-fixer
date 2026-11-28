"""Command-line interface for RTL Fixer."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .models import FixOptions
from .processor import fix_batch


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="rtl-fixer",
        description="ابزار هوشمند راست‌چین و اصلاح فایل‌های Word، PowerPoint، Excel، LibreOffice و زیرنویس (SRT/VTT)",
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="مسیر فایل(ها) یا پوشه(های) ورودی",
    )
    parser.add_argument(
        "-o",
        "--output-dir",
        type=Path,
        default=None,
        help="پوشه ذخیره خروجی‌ها (پیش‌فرض: کنار فایل اصلی)",
    )
    parser.add_argument(
        "--suffix",
        default="_RTL",
        help="پسوند نام فایل خروجی (پیش‌فرض: _RTL)",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="بازنویسی فایل‌ها روی خودشان (فقط وقتی output-dir مشخص نباشد)",
    )
    parser.add_argument(
        "--no-recursive",
        action="store_true",
        help="عدم پیمایش زیرپوشه‌ها هنگام انتخاب پوشه",
    )
    parser.add_argument(
        "--no-preserve-center",
        action="store_true",
        help="راست‌چین کردن حتی پاراگراف‌ها/سلول‌های وسط‌چین",
    )
    parser.add_argument(
        "--no-fix-stretched-justify",
        action="store_true",
        help="حفظ حالت‌های کشیده/فاصله‌دار (Distributed / Kashida / خطوط Shift+Enter)",
    )
    parser.add_argument(
        "--justify-to-right",
        action="store_true",
        help="تبدیل تمام پاراگراف‌های Justify معمولی به راست‌چین ساده",
    )
    parser.add_argument(
        "--force-all-rtl",
        action="store_true",
        help="راست‌چین کردن حتی بخش‌های تماماً انگلیسی",
    )
    parser.add_argument(
        "--keep-table-order",
        action="store_true",
        help="عدم تغییر جهت ستون‌های جدول و شیت‌های اکسل",
    )
    parser.add_argument(
        "--keep-arabic-chars",
        action="store_true",
        help="عدم تبدیل ي/ك عربی به ی/ک فارسی",
    )
    parser.add_argument(
        "--no-punctuation",
        action="store_true",
        help="عدم اصلاح پرانتزها و علائم معکوس",
    )
    parser.add_argument(
        "--no-subtitle-rtl-wrap",
        action="store_true",
        help="عدم افزودن کاراکتر جهت‌نمای RTL به خطوط زیرنویس SRT/VTT",
    )
    parser.add_argument(
        "--font",
        default=None,
        help="تنظیم نام فونت فارسی (مثلاً Vazirmatn یا B Nazanin)",
    )
    return parser


def _configure_stdio() -> None:
    """Ensure UTF-8 safe stdout/stderr even on Windows cp1252 or GUI-mode processes."""
    for stream_name in ("stdout", "stderr"):
        stream = getattr(sys, stream_name, None)
        if stream is None:
            continue
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _safe_print(msg: str, err: bool = False) -> None:
    stream = sys.stderr if err else sys.stdout
    if stream is None:
        return
    try:
        print(msg, file=stream)
    except UnicodeEncodeError:
        print(msg.encode("utf-8", errors="replace").decode("ascii", errors="replace"), file=stream)


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)

    options = FixOptions(
        preserve_center=not args.no_preserve_center,
        preserve_justify=not args.justify_to_right,
        fix_stretched_justify=not args.no_fix_stretched_justify,
        preserve_pure_ltr=not args.force_all_rtl,
        fix_table_direction=not args.keep_table_order,
        fix_punctuation=not args.no_punctuation,
        normalize_persian_chars=not args.keep_arabic_chars,
        wrap_subtitle_rtl=not args.no_subtitle_rtl_wrap,
        persian_font=args.font,
        output_suffix=args.suffix,
        overwrite=args.overwrite,
    )

    reports = fix_batch(
        args.inputs,
        options=options,
        output_dir=args.output_dir,
        recursive=not args.no_recursive,
    )

    if not reports:
        _safe_print("هیچ فایل پشتیبانی‌شده‌ای پیدا نشد.", err=True)
        return 1

    ok_count = 0
    for rep in reports:
        status = "OK" if rep.success else "ERR"
        _safe_print(f"[{status}] {rep.input_path.name} -> {rep.output_path.name if rep.output_path else '-'}")
        _safe_print(f"     {rep.summary_persian()}")
        for warn in rep.warnings:
            _safe_print(f"     [!] {warn}")
        if rep.success:
            ok_count += 1

    _safe_print(f"\nنتیجه: {ok_count}/{len(reports)} فایل با موفقیت پردازش شد.")
    return 0 if ok_count == len(reports) else 2


if __name__ == "__main__":
    raise SystemExit(main())
