"""
Facebook Insights Excel faylini o'qish va tahlil qilish moduli.
Turli varaq (sheet) nomlarini avtomatik aniqlaydi.
"""

import pandas as pd
import numpy as np
from datetime import datetime


class FacebookInsightsAnalyzer:
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.xl = pd.ExcelFile(file_path)
        self.sheets = self.xl.sheet_names
        self.data = {}

    def analyze(self) -> dict:
        print(f"\n📋 Varaqlari: {self.sheets}")

        for sheet in self.sheets:
            df = pd.read_excel(self.file_path, sheet_name=sheet, header=None)
            sheet_lower = sheet.lower()

            if any(k in sheet_lower for k in ["post", "content", "publication"]):
                self.data["posts"] = self._parse_posts(df, sheet)
            elif any(k in sheet_lower for k in ["page", "sahifa", "overview", "summary"]):
                self.data["page"] = self._parse_page(df, sheet)
            elif any(k in sheet_lower for k in ["reach", "qamrov", "impression"]):
                self.data["reach"] = self._parse_generic(df, sheet)
            elif any(k in sheet_lower for k in ["video", "watch"]):
                self.data["videos"] = self._parse_generic(df, sheet)
            elif any(k in sheet_lower for k in ["follower", "fan", "like"]):
                self.data["followers"] = self._parse_generic(df, sheet)
            else:
                self.data[f"sheet_{sheet}"] = self._parse_generic(df, sheet)

        # Umumiy statistika hisoblash
        self.data["summary"] = self._calculate_summary()
        return self.data

    # ------------------------------------------------------------------ #
    #  Post varag'ini tahlil qilish
    # ------------------------------------------------------------------ #
    def _parse_posts(self, df: pd.DataFrame, sheet_name: str) -> dict:
        """Post ma'lumotlarini tahlil qiladi."""
        # Sarlavha qatorini topish (ko'pincha 1–5-qatorlarda bo'ladi)
        header_row = self._find_header_row(df)
        if header_row is not None:
            df_clean = pd.read_excel(
                self.file_path, sheet_name=sheet_name, header=header_row
            )
        else:
            df_clean = df.copy()
            df_clean.columns = df_clean.iloc[0]
            df_clean = df_clean[1:]

        df_clean.columns = [str(c).strip() for c in df_clean.columns]
        df_clean = df_clean.dropna(how="all").reset_index(drop=True)

        result = {
            "raw": df_clean,
            "total_posts": len(df_clean),
            "columns": list(df_clean.columns),
        }

        # Sana ustunini aniqlash
        date_col = self._find_column(df_clean, ["date", "sana", "time", "published", "created"])
        if date_col:
            try:
                df_clean[date_col] = pd.to_datetime(df_clean[date_col], errors="coerce")
                result["date_range"] = {
                    "start": df_clean[date_col].min(),
                    "end": df_clean[date_col].max(),
                }
                result["posts_by_date"] = (
                    df_clean.groupby(df_clean[date_col].dt.date).size().to_dict()
                )
            except Exception:
                pass

        # Raqamli ustunlarni avtomatik hisoblash
        numeric_cols = df_clean.select_dtypes(include=[np.number]).columns.tolist()
        stats = {}
        for col in numeric_cols:
            col_data = df_clean[col].dropna()
            if len(col_data) > 0:
                stats[col] = {
                    "total": float(col_data.sum()),
                    "average": float(col_data.mean()),
                    "max": float(col_data.max()),
                    "min": float(col_data.min()),
                }
        result["stats"] = stats

        # Eng yaxshi postlar (Reach yoki Impressions bo'yicha)
        reach_col = self._find_column(
            df_clean, ["reach", "qamrov", "impression", "views", "ko'rishlar"]
        )
        if reach_col and reach_col in numeric_cols:
            top_posts = df_clean.nlargest(5, reach_col)
            result["top_posts"] = top_posts
            result["reach_col"] = reach_col

        # Engagement hisoblash
        engage_cols = self._find_columns(
            df_clean, ["like", "comment", "share", "reaction", "click"]
        )
        if engage_cols:
            df_clean["_total_engagement"] = df_clean[engage_cols].sum(axis=1, numeric_only=True)
            result["total_engagement"] = float(df_clean["_total_engagement"].sum())
            result["avg_engagement"] = float(df_clean["_total_engagement"].mean())
            result["engagement_cols"] = engage_cols

        # Post turi tahlili
        type_col = self._find_column(df_clean, ["type", "tur", "format", "media"])
        if type_col:
            result["post_types"] = df_clean[type_col].value_counts().to_dict()

        return result

    # ------------------------------------------------------------------ #
    #  Sahifa varag'ini tahlil qilish
    # ------------------------------------------------------------------ #
    def _parse_page(self, df: pd.DataFrame, sheet_name: str) -> dict:
        """Sahifa umumiy statistikasini tahlil qiladi."""
        header_row = self._find_header_row(df)
        if header_row is not None:
            df_clean = pd.read_excel(
                self.file_path, sheet_name=sheet_name, header=header_row
            )
        else:
            df_clean = df.copy()
            df_clean.columns = df_clean.iloc[0]
            df_clean = df_clean[1:]

        df_clean.columns = [str(c).strip() for c in df_clean.columns]
        df_clean = df_clean.dropna(how="all").reset_index(drop=True)

        result = {"raw": df_clean, "columns": list(df_clean.columns)}

        # Sana ustuni
        date_col = self._find_column(df_clean, ["date", "sana", "time", "day"])
        if date_col:
            try:
                df_clean[date_col] = pd.to_datetime(df_clean[date_col], errors="coerce")
                result["date_col"] = date_col
                result["date_range"] = {
                    "start": df_clean[date_col].min(),
                    "end": df_clean[date_col].max(),
                }
            except Exception:
                pass

        # Follower o'sishi
        follower_col = self._find_column(
            df_clean, ["follower", "fan", "subscriber", "like", "obunachilar"]
        )
        if follower_col:
            try:
                fc = pd.to_numeric(df_clean[follower_col], errors="coerce").dropna()
                result["followers"] = {
                    "total_growth": float(fc.sum()),
                    "avg_daily": float(fc.mean()),
                    "max_day": float(fc.max()),
                    "data": fc.tolist(),
                }
                result["follower_col"] = follower_col
            except Exception:
                pass

        # Barcha raqamli ustunlar
        numeric_cols = df_clean.select_dtypes(include=[np.number]).columns.tolist()
        stats = {}
        for col in numeric_cols:
            col_data = df_clean[col].dropna()
            if len(col_data) > 0:
                stats[col] = {
                    "total": float(col_data.sum()),
                    "average": float(col_data.mean()),
                    "max": float(col_data.max()),
                }
        result["stats"] = stats

        return result

    # ------------------------------------------------------------------ #
    #  Umumiy varaqlarni tahlil qilish
    # ------------------------------------------------------------------ #
    def _parse_generic(self, df: pd.DataFrame, sheet_name: str) -> dict:
        """Har qanday varaqni umumiy tahlil qiladi."""
        header_row = self._find_header_row(df)
        if header_row is not None:
            df_clean = pd.read_excel(
                self.file_path, sheet_name=sheet_name, header=header_row
            )
        else:
            df_clean = df.copy()
            df_clean.columns = df_clean.iloc[0]
            df_clean = df_clean[1:]

        df_clean.columns = [str(c).strip() for c in df_clean.columns]
        df_clean = df_clean.dropna(how="all").reset_index(drop=True)

        result = {
            "raw": df_clean,
            "columns": list(df_clean.columns),
            "rows": len(df_clean),
        }

        numeric_cols = df_clean.select_dtypes(include=[np.number]).columns.tolist()
        stats = {}
        for col in numeric_cols:
            col_data = df_clean[col].dropna()
            if len(col_data) > 0:
                stats[col] = {
                    "total": float(col_data.sum()),
                    "average": float(col_data.mean()),
                    "max": float(col_data.max()),
                    "min": float(col_data.min()),
                }
        result["stats"] = stats

        # Sana ustuni
        date_col = self._find_column(df_clean, ["date", "sana", "time", "day"])
        if date_col:
            try:
                df_clean[date_col] = pd.to_datetime(df_clean[date_col], errors="coerce")
                result["date_col"] = date_col
            except Exception:
                pass

        return result

    # ------------------------------------------------------------------ #
    #  Umumiy xulosa hisoblash
    # ------------------------------------------------------------------ #
    def _calculate_summary(self) -> dict:
        """Barcha varaqlardan umumiy xulosa chiqaradi."""
        summary = {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "file_name": os.path.basename(self.file_path),
            "total_sheets": len(self.sheets),
            "sheet_names": self.sheets,
        }

        if "posts" in self.data:
            posts = self.data["posts"]
            summary["total_posts"] = posts.get("total_posts", 0)
            summary["total_engagement"] = posts.get("total_engagement", 0)
            summary["avg_engagement"] = posts.get("avg_engagement", 0)

            stats = posts.get("stats", {})
            reach_key = next(
                (k for k in stats if any(r in k.lower() for r in ["reach", "impression", "view"])),
                None,
            )
            if reach_key:
                summary["total_reach"] = stats[reach_key]["total"]
                summary["avg_reach"] = stats[reach_key]["average"]

        if "page" in self.data:
            page = self.data["page"]
            followers = page.get("followers", {})
            if followers:
                summary["follower_growth"] = followers.get("total_growth", 0)
                summary["avg_daily_followers"] = followers.get("avg_daily", 0)

        return summary

    # ------------------------------------------------------------------ #
    #  Yordamchi metodlar
    # ------------------------------------------------------------------ #
    @staticmethod
    def _find_header_row(df: pd.DataFrame) -> int | None:
        """Sarlavha qatorini topadi (birinchi 10 qatorda)."""
        for i in range(min(10, len(df))):
            row = df.iloc[i]
            non_null = row.dropna()
            if len(non_null) >= 3:
                # Raqam bo'lmagan yetarlicha ustun bo'lsa – sarlavha qator
                text_count = sum(1 for v in non_null if isinstance(v, str))
                if text_count >= 2:
                    return i
        return None

    @staticmethod
    def _find_column(df: pd.DataFrame, keywords: list) -> str | None:
        """Kalit so'zlar bo'yicha ustun nomini topadi."""
        for col in df.columns:
            col_lower = str(col).lower()
            if any(kw in col_lower for kw in keywords):
                return col
        return None

    @staticmethod
    def _find_columns(df: pd.DataFrame, keywords: list) -> list:
        """Kalit so'zlar bo'yicha bir nechta ustun topadi."""
        found = []
        for col in df.columns:
            col_lower = str(col).lower()
            if any(kw in col_lower for kw in keywords):
                numeric_check = pd.to_numeric(df[col], errors="coerce").dropna()
                if len(numeric_check) > 0:
                    found.append(col)
        return found


import os
