"""
SMM Xisobot Generator - Excel va Grafik chiqarish moduli.
"""

import os
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from datetime import datetime
import io
import warnings
warnings.filterwarnings("ignore")

# ── Ranglar ──────────────────────────────────────────────────────────────── #
BLUE_DARK   = "1877F2"   # Facebook ko'k
BLUE_LIGHT  = "E7F0FD"
WHITE       = "FFFFFF"
GRAY_DARK   = "3A3A3A"
GRAY_LIGHT  = "F5F5F5"
GREEN       = "42B883"
ORANGE      = "F7931E"
RED         = "E74C3C"
PURPLE      = "9B59B6"



class ReportGenerator:
    def __init__(self, data: dict):
        self.data = data
        self.wb = Workbook()
        self.summary = data.get("summary", {})
        self.output_file = f"SMM_Xisobot_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    def generate(self) -> str:
        # 1. Bosh sahifa
        self._create_cover_sheet()
        # 2. Umumiy statistika
        self._create_summary_sheet()
        # 3. Post tahlili
        if "posts" in self.data:
            self._create_posts_sheet()
        # 4. Sahifa statistikasi
        if "page" in self.data:
            self._create_page_sheet()
        # 5. Qolgan varaqlar
        for key, val in self.data.items():
            if key.startswith("sheet_") and isinstance(val, dict) and "raw" in val:
                sheet_name = key.replace("sheet_", "")[:25]
                self._create_generic_sheet(val, sheet_name)
        # 6. Asosiy varaqni o'chirish
        if "Sheet" in self.wb.sheetnames:
            del self.wb["Sheet"]
        self.wb.save(self.output_file)
        return self.output_file


    # ── COVER ──────────────────────────────────────────────────────────── #
    def _create_cover_sheet(self):
        ws = self.wb.create_sheet("📊 Bosh Sahifa", 0)
        ws.column_dimensions["A"].width = 5
        ws.column_dimensions["B"].width = 40
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 20

        # Sarlavha
        ws.merge_cells("B2:D3")
        cell = ws["B2"]
        cell.value = "📊 FACEBOOK SMM XISOBOTI"
        cell.font = Font(name="Calibri", size=22, bold=True, color=WHITE)
        cell.fill = PatternFill("solid", fgColor=BLUE_DARK)
        cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells("B4:D4")
        sub = ws["B4"]
        sub.value = f"Tayyorlangan: {self.summary.get('generated_at', datetime.now().strftime('%Y-%m-%d %H:%M'))}"
        sub.font = Font(name="Calibri", size=12, color=WHITE)
        sub.fill = PatternFill("solid", fgColor=BLUE_DARK)
        sub.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[2].height = 35
        ws.row_dimensions[3].height = 35
        ws.row_dimensions[4].height = 25

        # Fayl nomi
        ws.merge_cells("B6:D6")
        fn = ws["B6"]
        fn.value = f"📁 Fayl: {self.summary.get('file_name', '')}"
        fn.font = Font(name="Calibri", size=11, color=GRAY_DARK)
        fn.alignment = Alignment(horizontal="center")

        # KPI kartochkalari
        kpis = [
            ("📝 Jami Postlar",      self.summary.get("total_posts", "—"),       GREEN),
            ("👁️ Jami Reach",        self._fmt(self.summary.get("total_reach")), BLUE_DARK),
            ("❤️ Jami Engagement",   self._fmt(self.summary.get("total_engagement")), ORANGE),
            ("👥 Follower O'sishi",  self._fmt(self.summary.get("follower_growth")), PURPLE),
        ]
        row = 9
        for i, (label, value, color) in enumerate(kpis):
            col_letter = get_column_letter(2 + i)
            ws.merge_cells(f"{col_letter}{row}:{col_letter}{row}")
            lc = ws[f"{col_letter}{row}"]
            lc.value = label
            lc.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
            lc.fill = PatternFill("solid", fgColor=color)
            lc.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[row].height = 22

            vc = ws[f"{col_letter}{row+1}"]
            vc.value = value
            vc.font = Font(name="Calibri", size=18, bold=True, color=color)
            vc.fill = PatternFill("solid", fgColor=BLUE_LIGHT)
            vc.alignment = Alignment(horizontal="center", vertical="center")
            ws.row_dimensions[row+1].height = 35


    # ── SUMMARY ────────────────────────────────────────────────────────── #
    def _create_summary_sheet(self):
        ws = self.wb.create_sheet("📈 Umumiy Statistika")
        ws.column_dimensions["A"].width = 5
        ws.column_dimensions["B"].width = 35
        ws.column_dimensions["C"].width = 25
        ws.column_dimensions["D"].width = 20

        self._write_title(ws, "B2", "📈 UMUMIY STATISTIKA", span="B2:D2")

        metrics = [
            ("📝 Jami Postlar",           self.summary.get("total_posts", "—")),
            ("👁️ Jami Reach",             self._fmt(self.summary.get("total_reach"))),
            ("📊 O'rtacha Reach",         self._fmt(self.summary.get("avg_reach"))),
            ("❤️ Jami Engagement",        self._fmt(self.summary.get("total_engagement"))),
            ("📉 O'rtacha Engagement",    self._fmt(self.summary.get("avg_engagement"))),
            ("👥 Yangi Followers",        self._fmt(self.summary.get("follower_growth"))),
            ("📅 O'rtacha Kunlik Follower", self._fmt(self.summary.get("avg_daily_followers"))),
            ("📋 Varaqlar Soni",          self.summary.get("total_sheets", "—")),
        ]

        for i, (label, value) in enumerate(metrics):
            row = 4 + i
            lc = ws[f"B{row}"]
            lc.value = label
            lc.font = Font(name="Calibri", size=11, bold=True, color=GRAY_DARK)
            lc.fill = PatternFill("solid", fgColor=BLUE_LIGHT)
            lc.alignment = Alignment(vertical="center", indent=1)
            lc.border = self._thin_border()
            ws.row_dimensions[row].height = 22

            vc = ws[f"C{row}"]
            vc.value = value
            vc.font = Font(name="Calibri", size=11, color=BLUE_DARK)
            vc.fill = PatternFill("solid", fgColor=WHITE)
            vc.alignment = Alignment(horizontal="center", vertical="center")
            vc.border = self._thin_border()


    # ── POSTS ──────────────────────────────────────────────────────────── #
    def _create_posts_sheet(self):
        posts = self.data["posts"]
        ws = self.wb.create_sheet("📝 Post Tahlili")
        ws.column_dimensions["A"].width = 4

        self._write_title(ws, "B2", "📝 POST TAHLILI", span="B2:H2")

        # Statistika bloki
        stats = posts.get("stats", {})
        row = 4
        ws["B3"].value = "METRIKA STATISTIKASI"
        ws["B3"].font = Font(bold=True, color=WHITE, size=10)
        ws["B3"].fill = PatternFill("solid", fgColor=BLUE_DARK)

        headers = ["Metrika", "Jami", "O'rtacha", "Maksimum", "Minimum"]
        for ci, h in enumerate(headers):
            c = ws.cell(row=row, column=2+ci, value=h)
            c.font = Font(bold=True, color=WHITE, size=10)
            c.fill = PatternFill("solid", fgColor=GRAY_DARK)
            c.alignment = Alignment(horizontal="center")
            c.border = self._thin_border()
            ws.column_dimensions[get_column_letter(2+ci)].width = 18

        for metric, vals in stats.items():
            row += 1
            ws.row_dimensions[row].height = 20
            data_row = [
                metric,
                self._fmt(vals.get("total")),
                self._fmt(vals.get("average")),
                self._fmt(vals.get("max")),
                self._fmt(vals.get("min")),
            ]
            for ci, val in enumerate(data_row):
                c = ws.cell(row=row, column=2+ci, value=val)
                c.font = Font(size=10)
                c.fill = PatternFill("solid", fgColor=BLUE_LIGHT if row % 2 == 0 else WHITE)
                c.alignment = Alignment(horizontal="center" if ci > 0 else "left", indent=1 if ci == 0 else 0)
                c.border = self._thin_border()

        # Post turi tahlili
        post_types = posts.get("post_types", {})
        if post_types:
            row += 2
            ws.merge_cells(f"B{row}:C{row}")
            t = ws[f"B{row}"]
            t.value = "📌 POST TURLARI"
            t.font = Font(bold=True, color=WHITE)
            t.fill = PatternFill("solid", fgColor=ORANGE)
            t.alignment = Alignment(horizontal="center")
            row += 1
            for ptype, count in post_types.items():
                ws.cell(row=row, column=2, value=str(ptype)).font = Font(size=10)
                ws.cell(row=row, column=3, value=count).font = Font(size=10, bold=True, color=BLUE_DARK)
                row += 1

        # Eng yaxshi 5 post
        top_posts = posts.get("top_posts")
        if top_posts is not None and len(top_posts) > 0:
            row += 2
            self._write_df_table(ws, top_posts.head(5), start_row=row, start_col=2,
                                  title="🏆 ENG YAXSHI 5 POST (Reach bo'yicha)")


    # ── PAGE ───────────────────────────────────────────────────────────── #
    def _create_page_sheet(self):
        page = self.data["page"]
        ws = self.wb.create_sheet("👥 Sahifa Statistikasi")
        ws.column_dimensions["A"].width = 4

        self._write_title(ws, "B2", "👥 SAHIFA STATISTIKASI", span="B2:H2")

        stats = page.get("stats", {})
        row = 4
        headers = ["Metrika", "Jami", "O'rtacha", "Maksimum"]
        for ci, h in enumerate(headers):
            c = ws.cell(row=row, column=2+ci, value=h)
            c.font = Font(bold=True, color=WHITE, size=10)
            c.fill = PatternFill("solid", fgColor=PURPLE)
            c.alignment = Alignment(horizontal="center")
            c.border = self._thin_border()
            ws.column_dimensions[get_column_letter(2+ci)].width = 20

        for metric, vals in stats.items():
            row += 1
            ws.row_dimensions[row].height = 20
            data_row = [
                metric,
                self._fmt(vals.get("total")),
                self._fmt(vals.get("average")),
                self._fmt(vals.get("max")),
            ]
            for ci, val in enumerate(data_row):
                c = ws.cell(row=row, column=2+ci, value=val)
                c.font = Font(size=10)
                c.fill = PatternFill("solid", fgColor="F3EEFF" if row % 2 == 0 else WHITE)
                c.alignment = Alignment(horizontal="center" if ci > 0 else "left", indent=1 if ci == 0 else 0)
                c.border = self._thin_border()

        # Raw data jadval
        raw = page.get("raw")
        if raw is not None and len(raw) > 0:
            row += 3
            self._write_df_table(ws, raw.head(30), start_row=row, start_col=2,
                                  title="📋 BATAFSIL MA'LUMOTLAR (dastlabki 30 qator)")

    # ── GENERIC ────────────────────────────────────────────────────────── #
    def _create_generic_sheet(self, sheet_data: dict, sheet_name: str):
        ws = self.wb.create_sheet(f"📋 {sheet_name}"[:31])
        ws.column_dimensions["A"].width = 4
        self._write_title(ws, "B2", f"📋 {sheet_name.upper()}", span="B2:F2")

        stats = sheet_data.get("stats", {})
        row = 4
        if stats:
            headers = ["Metrika", "Jami", "O'rtacha", "Maksimum", "Minimum"]
            for ci, h in enumerate(headers):
                c = ws.cell(row=row, column=2+ci, value=h)
                c.font = Font(bold=True, color=WHITE)
                c.fill = PatternFill("solid", fgColor=GREEN)
                c.alignment = Alignment(horizontal="center")
                c.border = self._thin_border()
                ws.column_dimensions[get_column_letter(2+ci)].width = 18
            for metric, vals in stats.items():
                row += 1
                for ci, val in enumerate([metric, self._fmt(vals.get("total")),
                                           self._fmt(vals.get("average")),
                                           self._fmt(vals.get("max")),
                                           self._fmt(vals.get("min"))]):
                    c = ws.cell(row=row, column=2+ci, value=val)
                    c.font = Font(size=10)
                    c.fill = PatternFill("solid", fgColor="E8FFF4" if row % 2 == 0 else WHITE)
                    c.border = self._thin_border()
            row += 2

        raw = sheet_data.get("raw")
        if raw is not None and len(raw) > 0:
            self._write_df_table(ws, raw.head(50), start_row=row, start_col=2,
                                  title="📋 MA'LUMOTLAR")


    # ── YORDAMCHI METODLAR ─────────────────────────────────────────────── #
    def _write_title(self, ws, cell_addr: str, text: str, span: str = None):
        if span:
            ws.merge_cells(span)
        c = ws[cell_addr]
        c.value = text
        c.font = Font(name="Calibri", size=16, bold=True, color=WHITE)
        c.fill = PatternFill("solid", fgColor=BLUE_DARK)
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[int(cell_addr[1:])].height = 32

    def _write_df_table(self, ws, df: pd.DataFrame, start_row: int,
                        start_col: int, title: str = None):
        if title:
            ws.merge_cells(
                start_row=start_row, start_column=start_col,
                end_row=start_row, end_column=start_col + min(len(df.columns)-1, 7)
            )
            tc = ws.cell(row=start_row, column=start_col, value=title)
            tc.font = Font(bold=True, color=WHITE, size=11)
            tc.fill = PatternFill("solid", fgColor=GRAY_DARK)
            tc.alignment = Alignment(horizontal="center")
            ws.row_dimensions[start_row].height = 22
            start_row += 1

        # Sarlavha
        cols = list(df.columns)[:15]
        for ci, col in enumerate(cols):
            c = ws.cell(row=start_row, column=start_col+ci, value=str(col))
            c.font = Font(bold=True, color=WHITE, size=9)
            c.fill = PatternFill("solid", fgColor=BLUE_DARK)
            c.alignment = Alignment(horizontal="center", wrap_text=True)
            c.border = self._thin_border()
            ws.column_dimensions[get_column_letter(start_col+ci)].width = max(
                15, min(30, len(str(col)) + 4)
            )
        ws.row_dimensions[start_row].height = 28

        # Ma'lumotlar
        for ri, (_, row_data) in enumerate(df.iterrows()):
            r = start_row + 1 + ri
            ws.row_dimensions[r].height = 18
            for ci, col in enumerate(cols):
                val = row_data[col]
                if pd.isna(val) if isinstance(val, float) else False:
                    val = ""
                elif hasattr(val, "strftime"):
                    val = val.strftime("%Y-%m-%d")
                else:
                    try:
                        val = round(float(val), 2) if isinstance(val, (float, np.floating)) else val
                    except Exception:
                        pass
                c = ws.cell(row=r, column=start_col+ci, value=val)
                c.font = Font(size=9)
                c.fill = PatternFill("solid", fgColor=BLUE_LIGHT if ri % 2 == 0 else WHITE)
                c.border = self._thin_border()
                c.alignment = Alignment(horizontal="center" if ci > 0 else "left")

    @staticmethod
    def _thin_border() -> Border:
        side = Side(style="thin", color="CCCCCC")
        return Border(left=side, right=side, top=side, bottom=side)

    @staticmethod
    def _fmt(value) -> str:
        if value is None or (isinstance(value, float) and np.isnan(value)):
            return "—"
        try:
            v = float(value)
            if v >= 1_000_000:
                return f"{v/1_000_000:.1f}M"
            elif v >= 1_000:
                return f"{v/1_000:.1f}K"
            elif v == int(v):
                return str(int(v))
            else:
                return f"{v:.1f}"
        except Exception:
            return str(value)
