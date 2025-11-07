# # # #!/usr/bin/env python3
# # # # -*- coding: utf-8 -*-

# # # """
# # # BOM Commoner (console)
# # # - Reads one or more OutBOM Excel files from InputBoms/
# # # - Asks PCB count per file; computes "Output Quantity"
# # # - Aggregates by 'Comment' to create a Commoned BOM
# # # - Preserves highlighted rows (cell fill) from sources
# # # - Writes versioned output to CommonBOM/
# # # - Logs detailed steps to Logs/BOM_Commoner.log
# # # """

# # # import os
# # # import re
# # # import sys
# # # import logging
# # # import datetime as dt
# # # from pathlib import Path
# # # from typing import List, Dict, Optional

# # # import pandas as pd
# # # from openpyxl import load_workbook
# # # from openpyxl.styles import PatternFill
# # # from openpyxl.utils import get_column_letter
# # # from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
# # # from openpyxl.utils import get_column_letter

# # # APP_NAME = "BOM Commoner"
# # # OUTPUT_PREFIX = "CommonedBOM_"
# # # DEFAULT_VERSION = "V1.0.0"

# # # # ------------------------- paths & logging -------------------------

# # # def detect_base_dir() -> Path:
# # #     """
# # #     We expect this file (or the compiled exe) under BOM_Common/Program.
# # #     Base dir should be BOM_Common (parent of Program).
# # #     """
# # #     if getattr(sys, "frozen", False):
# # #         here = Path(sys.executable).resolve()
# # #     else:
# # #         here = Path(__file__).resolve()
# # #     # if we're inside .../BOM_Common/Program/, go one up
# # #     prog = here.parent
# # #     if prog.name.lower() == "program":
# # #         return prog.parent
# # #     # otherwise use current folder as base (will create subfolders if missing)
# # #     return prog

# # # BASE_DIR = detect_base_dir()
# # # INPUT_DIR = BASE_DIR / "InputBoms"
# # # COMMON_DIR = BASE_DIR / "CommonBOM"
# # # LOG_DIR = BASE_DIR / "Logs"
# # # PROGRAM_DIR = BASE_DIR / "Program"

# # # for p in [INPUT_DIR, COMMON_DIR, LOG_DIR, PROGRAM_DIR]:
# # #     p.mkdir(parents=True, exist_ok=True)

# # # LOG_FILE = LOG_DIR / "BOM_Commoner.log"
# # # logging.basicConfig(
# # #     filename=str(LOG_FILE),
# # #     level=logging.INFO,
# # #     format="%(asctime)s [%(levelname)s] %(message)s",
# # #     encoding="utf-8"
# # # )
# # # logging.info("=== %s started ===", APP_NAME)

# # # # ------------------------- helpers -------------------------

# # # SAFE_COLS_ORDER = [
# # #     "Comment", "Value", "Voltage", "Case", "Box ID",
# # #     "Designator", "Quantity", "Manufacturer ID1", "Price2",
# # #     "Output Quantity"
# # # ]

# # # def list_boms() -> List[Path]:
# # #     files = sorted(INPUT_DIR.glob("*.xlsx"))
# # #     logging.info("Found %d BOM files in %s", len(files), INPUT_DIR)
# # #     return files

# # # def read_bom_dataframe(xlsx_path: Path) -> pd.DataFrame:
# # #     """Read Excel to DataFrame using pandas."""
# # #     df = pd.read_excel(xlsx_path, engine="openpyxl")
# # #     # strip column names and standardize spaces
# # #     df.columns = [str(c).strip() for c in df.columns]
# # #     return df

# # # def normalize_qty(value) -> int:
# # #     try:
# # #         if pd.isna(value):
# # #             return 0
# # #         if isinstance(value, str):
# # #             value = value.strip()
# # #             if value == "":
# # #                 return 0
# # #         return int(float(value))
# # #     except Exception:
# # #         return 0

# # # def choose_color_from_row(ws_row) -> Optional[str]:
# # #     """
# # #     Return an RGB like 'FFFFC000' (no alpha handling) for the first non-white fill.
# # #     Checks cells A..N for practicality.
# # #     """
# # #     for col in range(1, 15):  # A..N
# # #         cell = ws_row[col-1]
# # #         fill = cell.fill
# # #         if fill is None or fill.fill_type is None:
# # #             continue
# # #         color = fill.start_color
# # #         rgb = None
# # #         if color is None:
# # #             continue
# # #         # openpyxl gives theme/tint or rgb. Prefer rgb when present.
# # #         if hasattr(color, "rgb") and color.rgb:
# # #             rgb = color.rgb  # e.g., 'FF92D050'
# # #         elif hasattr(color, "indexed") and color.indexed is not None:
# # #             # simple map for a few common indexed colors; others treated as None
# # #             idx_map = {64: None, 9: "FF000000", 22: "FFFFFFFF"}
# # #             rgb = idx_map.get(color.indexed)
# # #         if rgb and rgb.upper() not in ("FFFFFFFF", "FF000000"):  # ignore white/black
# # #             return rgb.upper()
# # #     return None

# # # def enrich_with_row_colors(xlsx_path: Path, df: pd.DataFrame) -> pd.DataFrame:
# # #     """
# # #     Add a 'RowColor' column containing the first non-white fill color found in the row.
# # #     """
# # #     try:
# # #         wb = load_workbook(filename=str(xlsx_path), data_only=True)
# # #         ws = wb.active
# # #         colors = []
# # #         # pandas usually treats first data row as row 2 in Excel (headers row 1)
# # #         start_row = 2
# # #         for i in range(len(df)):
# # #             excel_row = start_row + i
# # #             ws_row = [ws.cell(row=excel_row, column=c) for c in range(1, ws.max_column + 1)]
# # #             rgb = choose_color_from_row(ws_row)
# # #             colors.append(rgb)
# # #         df = df.copy()
# # #         df["RowColor"] = colors
# # #         return df
# # #     except Exception as e:
# # #         logging.warning("Color read failed for %s: %s", xlsx_path.name, e)
# # #         df = df.copy()
# # #         df["RowColor"] = None
# # #         return df

# # # def ensure_output_quantity(df: pd.DataFrame, pcb_count: int) -> pd.DataFrame:
# # #     df = df.copy()
# # #     if "Quantity" not in df.columns:
# # #         logging.warning("BOM has no 'Quantity' column. Creating zeros.")
# # #         df["Quantity"] = 0
# # #     df["Quantity"] = df["Quantity"].map(normalize_qty)
# # #     df["Output Quantity"] = df["Quantity"] * int(pcb_count)
# # #     return df

# # # def pick_first_nonnull(series: pd.Series):
# # #     for v in series:
# # #         if pd.notna(v) and str(v).strip() != "":
# # #             return v
# # #     return None

# # # def pick_color(series: pd.Series) -> Optional[str]:
# # #     for v in series:
# # #         if isinstance(v, str) and v.strip():
# # #             return v
# # #     return None

# # # def next_version_name() -> str:
# # #     """
# # #     Scan COMMON_DIR and return the next version tag like VX.Y.Z with semantic bump.
# # #     If none exists, return DEFAULT_VERSION.
# # #     """
# # #     rex = re.compile(rf"^{re.escape(OUTPUT_PREFIX)}(V\d+\.\d+\.\d+)\.xlsx$", re.IGNORECASE)
# # #     versions = []
# # #     for p in COMMON_DIR.glob("*.xlsx"):
# # #         m = rex.match(p.name)
# # #         if m:
# # #             versions.append(m.group(1))
# # #     if not versions:
# # #         return DEFAULT_VERSION
# # #     def parse(v):
# # #         nums = re.findall(r"\d+", v)
# # #         return tuple(map(int, nums)) if nums else (0,0,0)
# # #     latest = sorted(versions, key=parse)[-1]
# # #     a,b,c = parse(latest)
# # #     c += 1  # bump patch
# # #     return f"V{a}.{b}.{c}" if isinstance(a, str) else f"V{a}.{b}.{c}"

# # # def write_common_bom(df_common: pd.DataFrame, version_tag: str) -> Path:
# # #     """
# # #     Write the merged/common BOM with:
# # #     - Header style like your left theme (dark blue bg + white text)
# # #     - Thin borders around ALL cells
# # #     - Preserved row highlight colors (RowColor column)
# # #     """
# # #     # Excel theme colors similar to your screenshot
# # #     HEADER_BG = "FF1F497D"   # dark blue (like Excel "Accent 1, Darker 25%")
# # #     HEADER_FG = "FFFFFFFF"   # white text
# # #     ALT_ROW = None           # keep None; we don't zebra so we don't fight your green fills

# # #     out_path = COMMON_DIR / f"{OUTPUT_PREFIX}{version_tag}.xlsx"

# # #     with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
# # #         df_common.to_excel(xw, index=False, sheet_name="CommonBOM")
# # #         ws = xw.book["CommonBOM"]

# # #         # Freeze header
# # #         ws.freeze_panes = "A2"

# # #         # Auto width (rough)
# # #         for col_idx, col_name in enumerate(df_common.columns, start=1):
# # #             max_len = max([len(str(col_name))] + [len(str(v)) for v in df_common[col_name].astype(str).tolist()[:500]])
# # #             ws.column_dimensions[get_column_letter(col_idx)].width = min(60, max(12, max_len + 2))

# # #         # 1) Header styling (row 1)
# # #         header_font = Font(bold=True, color=HEADER_FG)
# # #         header_fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
# # #         header_align = Alignment(vertical="center", horizontal="center", wrap_text=True)
# # #         for c in range(1, len(df_common.columns) + 1):
# # #             cell = ws.cell(row=1, column=c)
# # #             cell.font = header_font
# # #             cell.fill = header_fill
# # #             cell.alignment = header_align
# # #         ws.row_dimensions[1].height = 18

# # #         # 2) Paint highlighted rows using RowColor (if present)
# # #         rowcolor_col_idx = None
# # #         for j, name in enumerate(df_common.columns, start=1):
# # #             if name == "RowColor":
# # #                 rowcolor_col_idx = j
# # #                 break

# # #         if rowcolor_col_idx:
# # #             for r in range(2, 2 + len(df_common)):
# # #                 color = ws.cell(row=r, column=rowcolor_col_idx).value
# # #                 if isinstance(color, str) and color.strip():
# # #                     # Paint the whole row with the saved color
# # #                     try:
# # #                         row_fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
# # #                         for c in range(1, len(df_common.columns) + 1):
# # #                             ws.cell(row=r, column=c).fill = row_fill
# # #                     except Exception:
# # #                         pass

# # #         # 3) Apply thin borders to ALL cells (header + data)
# # #         thin = Side(style="thin", color="FF000000")
# # #         full_border = Border(left=thin, right=thin, top=thin, bottom=thin)

# # #         max_row = 1 + len(df_common)
# # #         max_col = len(df_common.columns)
# # #         for r in range(1, max_row + 1):
# # #             for c in range(1, max_col + 1):
# # #                 ws.cell(row=r, column=c).border = full_border

# # #         # 4) Keep data alignment tidy
# # #         left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
# # #         center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

# # #         # Center a few typical columns if present
# # #         center_cols = {"Voltage", "Case", "Box ID", "Quantity", "Output Quantity"}
# # #         for j, name in enumerate(df_common.columns, start=1):
# # #             for r in range(2, max_row + 1):
# # #                 ws.cell(row=r, column=j).alignment = center_align if name in center_cols else left_align

# # #     logging.info("Wrote common BOM: %s", out_path.name)
# # #     return out_path


# # # def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
# # #     cols = [c for c in SAFE_COLS_ORDER if c in df.columns]
# # #     # Keep everything else at the end
# # #     others = [c for c in df.columns if c not in cols]
# # #     return df[cols + others]

# # # # ------------------------- interactive flow -------------------------

# # # def choose_from_list(options: List[str], prompt: str) -> Optional[int]:
# # #     while True:
# # #         sel = input(prompt).strip()
# # #         if sel.lower() in ("q", "quit", "exit"):
# # #             return None
# # #         if sel.isdigit():
# # #             idx = int(sel)
# # #             if 1 <= idx <= len(options):
# # #                 return idx - 1
# # #         print("Please enter a valid number (or 'q' to quit).")

# # # def ask_int(prompt: str, min_val: int = 0) -> Optional[int]:
# # #     while True:
# # #         s = input(prompt).strip()
# # #         if s.lower() in ("q", "quit", "exit"):
# # #             return None
# # #         try:
# # #             v = int(s)
# # #             if v >= min_val:
# # #                 return v
# # #         except Exception:
# # #             pass
# # #         print(f"Enter an integer >= {min_val} (or 'q' to quit).")

# # # def main():
# # #     print(f"\n{APP_NAME}")
# # #     print("-" * len(APP_NAME))
# # #     print(f"Base folder : {BASE_DIR}")
# # #     print(f"InputBoms   : {INPUT_DIR}")
# # #     print(f"CommonBOM   : {COMMON_DIR}")
# # #     print(f"Logs        : {LOG_FILE}")
# # #     print("")

# # #     basket: List[pd.DataFrame] = []

# # #     while True:
# # #         files = list_boms()
# # #         if not files:
# # #             print("No .xlsx files in InputBoms/. Put your OutBOM files there and run again.")
# # #             logging.info("No BOM files found. Exiting.")
# # #             return

# # #         print("Select a BOM file:")
# # #         for i, p in enumerate(files, 1):
# # #             print(f"  {i}) {p.name}")
# # #         idx = choose_from_list([p.name for p in files], "Your choice (number, or q): ")
# # #         if idx is None:
# # #             logging.info("User aborted before selection.")
# # #             return

# # #         chosen = files[idx]
# # #         pcb_count = ask_int(f"PCB quantity for '{chosen.name}': ", min_val=0)
# # #         if pcb_count is None:
# # #             logging.info("User aborted during PCB quantity.")
# # #             return

# # #         logging.info("Selected %s with PCB count %d", chosen.name, pcb_count)

# # #         df = read_bom_dataframe(chosen)
# # #         df = enrich_with_row_colors(chosen, df)
# # #         df = ensure_output_quantity(df, pcb_count)
# # #         basket.append(df)

# # #         more = input("Add another BOM to basket? (y/N): ").strip().lower()
# # #         if more != "y":
# # #             break

# # #     if not basket:
# # #         print("No BOMs selected. Exiting.")
# # #         logging.info("No BOMs in basket.")
# # #         return

# # #     # concatenate all with only relevant columns retained
# # #     df_all = pd.concat(basket, ignore_index=True)

# # #     # group by 'Comment'
# # #     if "Comment" not in df_all.columns:
# # #         print("ERROR: BOM files have no 'Comment' column.")
# # #         logging.error("Missing 'Comment' column; cannot aggregate.")
# # #         return

# # #     # Aggregate
# # #     agg_map: Dict[str, str] = {}
# # #     if "Output Quantity" in df_all.columns:
# # #         agg_map["Output Quantity"] = "sum"

# # #     # carry some typical columns
# # #     for col in ["Value", "Voltage", "Case", "Box ID", "Manufacturer ID1", "Price2", "Designator", "Quantity"]:
# # #         if col in df_all.columns:
# # #             agg_map[col] = "first"

# # #     if "RowColor" in df_all.columns:
# # #         agg_map["RowColor"] = pick_color

# # #     df_common = (df_all
# # #                  .groupby("Comment", as_index=False)
# # #                  .agg(agg_map))

# # #     # sort by Comment then Output Quantity desc
# # #     if "Output Quantity" in df_common.columns:
# # #         df_common = df_common.sort_values(["Comment", "Output Quantity"], ascending=[True, False])
# # #     else:
# # #         df_common = df_common.sort_values(["Comment"])

# # #     df_common = reorder_columns(df_common)

# # #     version_tag = next_version_name()
# # #     out_path = write_common_bom(df_common, version_tag)

# # #     print(f"\nCreated: {out_path}")
# # #     print("Done. (Details are in Logs/BOM_Commoner.log)")

# # # if __name__ == "__main__":
# # #     try:
# # #         main()
# # #     except KeyboardInterrupt:
# # #         print("\nInterrupted by user.")
# # #         logging.info("Interrupted by user.")
# # #     except Exception as e:
# # #         logging.exception("Unhandled error: %s", e)
# # #         print(f"\nERROR: {e}. See log: {LOG_FILE}")


# ## 1111111111111111111111111111111111111111111111111111111111111111111

# # #!/usr/bin/env python3
# # # -*- coding: utf-8 -*-

# # """
# # BOM Commoner (console)
# # - Reads one or more OutBOM Excel files from InputBoms/
# # - Asks PCB count per file; computes "Output Quantity"
# # - Aggregates by 'Comment' to create a Commoned BOM
# # - Prefixes designators with per-BOM Board code (e.g., B1_U1, B2_R4)
# # - Preserves highlighted rows (cell fill) from sources
# # - Writes versioned output to CommonBOM/
# # - Logs detailed steps to Logs/BOM_Commoner.log
# # """

# # import re
# # import sys
# # import logging
# # from pathlib import Path
# # from typing import List, Dict, Optional

# # import pandas as pd
# # from openpyxl import load_workbook
# # from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
# # from openpyxl.utils import get_column_letter

# # APP_NAME = "BOM Commoner"
# # OUTPUT_PREFIX = "CommonedBOM_"
# # DEFAULT_VERSION = "V1.0.0"

# # # ------------------------- paths & logging -------------------------

# # def detect_base_dir() -> Path:
# #     """
# #     Expect this file (or the compiled exe) under BOM_Common/Program.
# #     Base dir should be BOM_Common (parent of Program).
# #     """
# #     if getattr(sys, "frozen", False):
# #         here = Path(sys.executable).resolve()
# #     else:
# #         here = Path(__file__).resolve()
# #     prog = here.parent
# #     if prog.name.lower() == "program":
# #         return prog.parent
# #     return prog

# # BASE_DIR = detect_base_dir()
# # INPUT_DIR = BASE_DIR / "InputBoms"
# # COMMON_DIR = BASE_DIR / "CommonBOM"
# # LOG_DIR = BASE_DIR / "Logs"
# # PROGRAM_DIR = BASE_DIR / "Program"

# # for p in [INPUT_DIR, COMMON_DIR, LOG_DIR, PROGRAM_DIR]:
# #     p.mkdir(parents=True, exist_ok=True)

# # LOG_FILE = LOG_DIR / "BOM_Commoner.log"
# # logging.basicConfig(
# #     filename=str(LOG_FILE),
# #     level=logging.INFO,
# #     format="%(asctime)s [%(levelname)s] %(message)s",
# #     encoding="utf-8"
# # )
# # logging.info("=== %s started ===", APP_NAME)

# # # ------------------------- helpers -------------------------

# # SAFE_COLS_ORDER = [
# #     "Comment", "Value", "Voltage", "Case", "Box ID",
# #     "Designator", "Quantity",
# #     "Manufacturer ID1", "Link1", "Price1",
# #     "Manufacturer ID2", "Link2", "Price2",
# #     "Output Quantity"
# #     # RowColor (if present) is kept at the end automatically
# # ]

# # def list_boms() -> List[Path]:
# #     files = sorted(INPUT_DIR.glob("*.xlsx"))
# #     logging.info("Found %d BOM files in %s", len(files), INPUT_DIR)
# #     return files

# # def read_bom_dataframe(xlsx_path: Path) -> pd.DataFrame:
# #     """Read Excel to DataFrame using pandas."""
# #     df = pd.read_excel(xlsx_path, engine="openpyxl")
# #     df.columns = [str(c).strip() for c in df.columns]
# #     return df

# # def normalize_qty(value) -> int:
# #     try:
# #         if pd.isna(value):
# #             return 0
# #         if isinstance(value, str):
# #             value = value.strip()
# #             if value == "":
# #                 return 0
# #         return int(float(value))
# #     except Exception:
# #         return 0

# # def choose_color_from_row(ws_row) -> Optional[str]:
# #     """
# #     Return an RGB like 'FFFFC000' for the first non-white/non-black fill found.
# #     """
# #     for col in range(1, 15):  # scan A..N
# #         cell = ws_row[col - 1]
# #         fill = cell.fill
# #         if not fill or not fill.fill_type:
# #             continue
# #         color = fill.start_color
# #         if not color:
# #             continue
# #         rgb = getattr(color, "rgb", None)
# #         if not rgb and getattr(color, "indexed", None) is not None:
# #             # very small map for some indexed colors; most themes use rgb
# #             idx_map = {64: None, 9: "FF000000", 22: "FFFFFFFF"}
# #             rgb = idx_map.get(color.indexed)
# #         if rgb and rgb.upper() not in ("FFFFFFFF", "FF000000"):
# #             return rgb.upper()
# #     return None

# # def enrich_with_row_colors(xlsx_path: Path, df: pd.DataFrame) -> pd.DataFrame:
# #     """Add a 'RowColor' column with per-row first non-white fill color."""
# #     try:
# #         wb = load_workbook(filename=str(xlsx_path), data_only=True)
# #         ws = wb.active
# #         colors = []
# #         start_row = 2  # header is row 1
# #         for i in range(len(df)):
# #             excel_row = start_row + i
# #             ws_row = [ws.cell(row=excel_row, column=c) for c in range(1, ws.max_column + 1)]
# #             colors.append(choose_color_from_row(ws_row))
# #         df = df.copy()
# #         df["RowColor"] = colors
# #         return df
# #     except Exception as e:
# #         logging.warning("Color read failed for %s: %s", xlsx_path.name, e)
# #         df = df.copy()
# #         df["RowColor"] = None
# #         return df

# # def ensure_output_quantity(df: pd.DataFrame, pcb_count: int) -> pd.DataFrame:
# #     df = df.copy()
# #     if "Quantity" not in df.columns:
# #         logging.warning("BOM has no 'Quantity' column. Creating zeros.")
# #         df["Quantity"] = 0
# #     df["Quantity"] = df["Quantity"].map(normalize_qty)
# #     df["Output Quantity"] = df["Quantity"] * int(pcb_count)
# #     return df

# # def pick_color(series: pd.Series) -> Optional[str]:
# #     for v in series:
# #         if isinstance(v, str) and v.strip():
# #             return v
# #     return None

# # def normalize_list_text(s: str) -> str:
# #     if not isinstance(s, str):
# #         return ""
# #     items = [x.strip() for x in s.split(",") if x.strip()]
# #     return ", ".join(items)

# # def prefix_designators(designator_text: pd.Series, board_code: str) -> pd.Series:
# #     """Prefix each designator with board code, e.g., 'U1, U2' -> 'B1_U1, B1_U2'."""
# #     def _one(val):
# #         if pd.isna(val) or str(val).strip() == "":
# #             return ""
# #         tokens = [t.strip() for t in str(val).split(",") if t.strip()]
# #         return ", ".join([f"{board_code}_{t}" for t in tokens])
# #     return designator_text.apply(_one)

# # def merge_unique_designators(series: pd.Series) -> str:
# #     """Combine many comma lists into a unique, ordered comma list."""
# #     seen = []
# #     for v in series.dropna():
# #         text = normalize_list_text(str(v))
# #         if not text:
# #             continue
# #         for tok in [t.strip() for t in text.split(",") if t.strip()]:
# #             if tok not in seen:
# #                 seen.append(tok)
# #     return ", ".join(seen)

# # def next_version_name() -> str:
# #     """
# #     Look in CommonBOM/ for files like 'CommonedBOM_VA.B.C.xlsx' and
# #     return the next version by bumping the patch (C).
# #     """
# #     rex = re.compile(rf"^{re.escape(OUTPUT_PREFIX)}(V\d+\.\d+\.\d+)\.xlsx$", re.IGNORECASE)
# #     versions_num = []

# #     for p in COMMON_DIR.glob("*.xlsx"):
# #         m = rex.match(p.name)
# #         if not m:
# #             continue
# #         tag = m.group(1)  # e.g., 'V1.0.3'
# #         nums = re.findall(r"\d+", tag)
# #         if len(nums) != 3:
# #             continue
# #         a, b, c = map(int, nums)
# #         versions_num.append((a, b, c))

# #     if not versions_num:
# #         return DEFAULT_VERSION

# #     a, b, c = max(versions_num)  # largest (a, b, c)
# #     c += 1                        # bump patch
# #     return f"V{a}.{b}.{c}"


# # def write_common_bom(df_common: pd.DataFrame, version_tag: str) -> Path:
# #     """
# #     Write the merged/common BOM with:
# #     - Header style (dark blue bg + white text)
# #     - Thin borders around ALL cells
# #     - Preserved row highlight colors (RowColor column)
# #     """
# #     HEADER_BG = "FF1F497D"   # dark blue
# #     HEADER_FG = "FFFFFFFF"   # white

# #     out_path = COMMON_DIR / f"{OUTPUT_PREFIX}{version_tag}.xlsx"

# #     with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
# #         df_common.to_excel(xw, index=False, sheet_name="CommonBOM")
# #         ws = xw.book["CommonBOM"]

# #         # Freeze header
# #         ws.freeze_panes = "A2"

# #         # Auto width
# #         for col_idx, col_name in enumerate(df_common.columns, start=1):
# #             max_len = max([len(str(col_name))] +
# #                           [len(str(v)) for v in df_common[col_name].astype(str).tolist()[:500]])
# #             ws.column_dimensions[get_column_letter(col_idx)].width = min(60, max(12, max_len + 2))

# #         # Header styling
# #         header_font = Font(bold=True, color=HEADER_FG)
# #         header_fill = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
# #         header_align = Alignment(vertical="center", horizontal="center", wrap_text=True)
# #         for c in range(1, len(df_common.columns) + 1):
# #             cell = ws.cell(row=1, column=c)
# #             cell.font = header_font
# #             cell.fill = header_fill
# #             cell.alignment = header_align
# #         ws.row_dimensions[1].height = 18

# #         # Repaint highlighted rows using RowColor
# #         rowcolor_col_idx = None
# #         for j, name in enumerate(df_common.columns, start=1):
# #             if name == "RowColor":
# #                 rowcolor_col_idx = j
# #                 break

# #         if rowcolor_col_idx:
# #             for r in range(2, 2 + len(df_common)):
# #                 color = ws.cell(row=r, column=rowcolor_col_idx).value
# #                 if isinstance(color, str) and color.strip():
# #                     try:
# #                         row_fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
# #                         for c in range(1, len(df_common.columns) + 1):
# #                             ws.cell(row=r, column=c).fill = row_fill
# #                     except Exception:
# #                         pass

# #         # Thin borders to all cells
# #         thin = Side(style="thin", color="FF000000")
# #         full_border = Border(left=thin, right=thin, top=thin, bottom=thin)
# #         max_row = 1 + len(df_common)
# #         max_col = len(df_common.columns)
# #         for r in range(1, max_row + 1):
# #             for c in range(1, max_col + 1):
# #                 ws.cell(row=r, column=c).border = full_border

# #         # Alignment
# #         left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
# #         center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
# #         center_cols = {"Voltage", "Case", "Box ID", "Quantity", "Output Quantity"}
# #         for j, name in enumerate(df_common.columns, start=1):
# #             for r in range(2, max_row + 1):
# #                 ws.cell(row=r, column=j).alignment = center_align if name in center_cols else left_align

# #     logging.info("Wrote common BOM: %s", out_path.name)
# #     return out_path

# # def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
# #     cols = [c for c in SAFE_COLS_ORDER if c in df.columns]
# #     others = [c for c in df.columns if c not in cols]
# #     return df[cols + others]

# # # ------------------------- interactive flow -------------------------

# # def choose_from_list(options: List[str], prompt: str) -> Optional[int]:
# #     while True:
# #         sel = input(prompt).strip()
# #         if sel.lower() in ("q", "quit", "exit"):
# #             return None
# #         if sel.isdigit():
# #             idx = int(sel)
# #             if 1 <= idx <= len(options):
# #                 return idx - 1
# #         print("Please enter a valid number (or 'q' to quit).")

# # def ask_int(prompt: str, min_val: int = 0) -> Optional[int]:
# #     while True:
# #         s = input(prompt).strip()
# #         if s.lower() in ("q", "quit", "exit"):
# #             return None
# #         try:
# #             v = int(s)
# #             if v >= min_val:
# #                 return v
# #         except Exception:
# #             pass
# #         print(f"Enter an integer >= {min_val} (or 'q' to quit).")

# # def main():
# #     print(f"\n{APP_NAME}")
# #     print("-" * len(APP_NAME))
# #     print(f"Base folder : {BASE_DIR}")
# #     print(f"InputBoms   : {INPUT_DIR}")
# #     print(f"CommonBOM   : {COMMON_DIR}")
# #     print(f"Logs        : {LOG_FILE}\n")

# #     basket: List[pd.DataFrame] = []

# #     while True:
# #         files = list_boms()
# #         if not files:
# #             print("No .xlsx files in InputBoms/. Put your OutBOM files there and run again.")
# #             logging.info("No BOM files found. Exiting.")
# #             return

# #         print("Select a BOM file:")
# #         for i, p in enumerate(files, 1):
# #             print(f"  {i}) {p.name}")
# #         idx = choose_from_list([p.name for p in files], "Your choice (number, or q): ")
# #         if idx is None:
# #             logging.info("User aborted before selection.")
# #             return

# #         chosen = files[idx]
# #         pcb_count = ask_int(f"PCB quantity for '{chosen.name}': ", min_val=0)
# #         if pcb_count is None:
# #             logging.info("User aborted during PCB quantity.")
# #             return

# #         logging.info("Selected %s with PCB count %d", chosen.name, pcb_count)

# #         df = read_bom_dataframe(chosen)
# #         df = enrich_with_row_colors(chosen, df)

# #         # ask board code to tag designators (e.g., B1, B2, ...)
# #         default_code = f"B{len(basket)+1}"
# #         board_code = input(f"Board code tag for '{chosen.name}' (e.g., B1) [{default_code}]: ").strip() or default_code

# #         # ensure required columns exist; keep empty strings if missing
# #         for col in ["Designator", "Value", "Voltage", "Case", "Box ID",
# #                     "Manufacturer ID1", "Link1", "Price1",
# #                     "Manufacturer ID2", "Link2", "Price2"]:
# #             if col not in df.columns:
# #                 df[col] = ""

# #         # prefix designators with board code
# #         if "Designator" in df.columns:
# #             df["Designator"] = prefix_designators(df["Designator"], board_code)

# #         df = ensure_output_quantity(df, pcb_count)
# #         basket.append(df)

# #         more = input("Add another BOM to basket? (y/N): ").strip().lower()
# #         if more != "y":
# #             break

# #     if not basket:
# #         print("No BOMs selected. Exiting.")
# #         logging.info("No BOMs in basket.")
# #         return

# #     # concatenate
# #     df_all = pd.concat(basket, ignore_index=True)

# #     # ensure Comment exists
# #     if "Comment" not in df_all.columns:
# #         print("ERROR: BOM files have no 'Comment' column.")
# #         logging.error("Missing 'Comment' column; cannot aggregate.")
# #         return

# #     # aggregation
# #     agg_map: Dict[str, object] = {}
# #     if "Output Quantity" in df_all.columns:
# #         agg_map["Output Quantity"] = "sum"

# #     # keep metadata (first non-null) for your full column set
# #     first_cols = [
# #         "Value", "Voltage", "Case", "Box ID",
# #         "Manufacturer ID1", "Link1", "Price1",
# #         "Manufacturer ID2", "Link2", "Price2",
# #         "Quantity"
# #     ]
# #     for col in first_cols:
# #         if col in df_all.columns:
# #             agg_map[col] = "first"

# #     # merge designators uniquely across BOMs
# #     if "Designator" in df_all.columns:
# #         agg_map["Designator"] = merge_unique_designators

# #     # preserve highlight color if any
# #     if "RowColor" in df_all.columns:
# #         agg_map["RowColor"] = pick_color

# #     df_common = (
# #         df_all.groupby("Comment", as_index=False)
# #               .agg(agg_map)
# #     )

# #     # sort
# #     if "Output Quantity" in df_common.columns:
# #         df_common = df_common.sort_values(["Comment", "Output Quantity"], ascending=[True, False])
# #     else:
# #         df_common = df_common.sort_values(["Comment"])

# #     df_common = reorder_columns(df_common)

# #     version_tag = next_version_name()
# #     out_path = write_common_bom(df_common, version_tag)

# #     print(f"\nCreated: {out_path}")
# #     print("Done. (Details are in Logs/BOM_Commoner.log)")

# # if __name__ == "__main__":
# #     try:
# #         main()
# #     except KeyboardInterrupt:
# #         print("\nInterrupted by user.")
# #         logging.info("Interrupted by user.")
# #     except Exception as e:
# #         logging.exception("Unhandled error: %s", e)
# #         print(f"\nERROR: {e}. See log: {LOG_FILE}")

# #2222222222222222222222222222222222222222222222222222222222222222222222222222222222

# #!/usr/bin/env python3
# # -*- coding: utf-8 -*-

# """
# BOM Commoner (console)
# - Select one or more OutBOM .xlsx from InputBoms/
# - Ask PCB count per file; compute "Output Quantity"
# - Auto board tags (BOM1, BOM2, ...) and prefix designators (e.g., BOM1_U1)
# - Merge by 'Comment': sum Output Quantity, merge designators uniquely
# - Keep row highlight colors; apply blue/white zebra ONLY to non-highlighted rows
# - Write versioned Excel to CommonBOM/ with:
#     * header style, thin borders, auto widths, frozen header
#     * RowColor column hidden
#     * Link1/Link2 as clickable hyperlinks
#     * NO 'Quantity' column in output (only 'Output Quantity')
# - Print end-of-run PCB order summary and pause for Enter
# - Log to Logs/BOM_Commoner.log
# """

# import re
# import sys
# import logging
# from pathlib import Path
# from typing import List, Dict, Optional, Tuple

# import pandas as pd
# from openpyxl import load_workbook
# from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
# from openpyxl.utils import get_column_letter

# # ------------------------- meta -------------------------

# APP_NAME = "BOM Commoner"
# PROGRAM_VERSION = "v1.0.5"
# OWNER_NAME = "MUSTAFA ERDOGAN"
# OWNER_EMAIL = "your@email.here"   # set once

# OUTPUT_PREFIX = "CommonedBOM_"
# DEFAULT_VERSION = "V1.0.0"

# # Theme colors (ARGB)
# HDR_BG = "FF1F497D"       # dark blue header
# HDR_FG = "FFFFFFFF"       # white text
# ZEBRA_BLUE  = "FFD9E1F2"  # light blue banding
# ZEBRA_WHITE = "FFFFFFFF"  # white

# # Special row colors we must NOT override (green/orange)
# SPECIAL_GREEN  = {"FF92D050", "0092D050"}
# SPECIAL_ORANGE = {"FFFFC000", "00FFC000"}

# # ------------------------- paths & logging -------------------------

# def detect_base_dir() -> Path:
#     if getattr(sys, "frozen", False):
#         here = Path(sys.executable).resolve()
#     else:
#         here = Path(__file__).resolve()
#     return here.parent.parent if here.parent.name.lower() == "program" else here.parent

# BASE_DIR   = detect_base_dir()
# INPUT_DIR  = BASE_DIR / "InputBoms"
# COMMON_DIR = BASE_DIR / "CommonBOM"
# LOG_DIR    = BASE_DIR / "Logs"
# PROGRAM_DIR= BASE_DIR / "Program"
# for p in [INPUT_DIR, COMMON_DIR, LOG_DIR, PROGRAM_DIR]:
#     p.mkdir(parents=True, exist_ok=True)

# LOG_FILE = LOG_DIR / "BOM_Commoner.log"
# logging.basicConfig(
#     filename=str(LOG_FILE),
#     level=logging.INFO,
#     format="%(asctime)s [%(levelname)s] %(message)s",
#     encoding="utf-8"
# )
# logging.info("=== %s %s started ===", APP_NAME, PROGRAM_VERSION)

# # ------------------------- helpers -------------------------

# # NOTE: 'Quantity' deliberately NOT in this order (only Output Quantity shown)
# SAFE_COLS_ORDER = [
#     "Comment", "Value", "Voltage", "Case", "Box ID",
#     "Designator",
#     "Manufacturer ID1", "Link1", "Price1",
#     "Manufacturer ID2", "Link2", "Price2",
#     "Output Quantity"
#     # RowColor is kept but hidden in Excel
# ]

# def list_boms() -> List[Path]:
#     files = sorted(INPUT_DIR.glob("*.xlsx"))
#     logging.info("Found %d BOM files in %s", len(files), INPUT_DIR)
#     return files

# def read_bom_dataframe(xlsx_path: Path) -> pd.DataFrame:
#     df = pd.read_excel(xlsx_path, engine="openpyxl")
#     df.columns = [str(c).strip() for c in df.columns]
#     return df

# def normalize_qty(value) -> int:
#     try:
#         if pd.isna(value): return 0
#         if isinstance(value, str):
#             value = value.strip()
#             if value == "": return 0
#         return int(float(value))
#     except Exception:
#         return 0

# def _norm_argb(s: Optional[str]) -> Optional[str]:
#     if not s: return None
#     s = s.strip().upper()
#     if len(s) == 6:
#         s = "FF" + s
#     if len(s) == 8 and not s.startswith("FF"):
#         s = "FF" + s[-6:]
#     return s

# def choose_color_from_row(ws_row) -> Optional[str]:
#     for cell in ws_row:
#         fill = cell.fill
#         if not fill or not fill.fill_type:
#             continue
#         color = fill.start_color
#         if not color: continue
#         rgb = getattr(color, "rgb", None)
#         if not rgb and getattr(color, "indexed", None) is not None:
#             idx_map = {64: None, 9: "FF000000", 22: "FFFFFFFF"}
#             rgb = idx_map.get(color.indexed)
#         argb = _norm_argb(rgb)
#         if argb and argb not in {"FFFFFFFF", "FF000000"}:
#             return argb
#     return None

# def enrich_with_row_colors(xlsx_path: Path, df: pd.DataFrame) -> pd.DataFrame:
#     try:
#         wb = load_workbook(filename=str(xlsx_path), data_only=True)
#         ws = wb.active
#         scan_cols = max(8, min(ws.max_column, max(len(df.columns), 14)))
#         colors = []
#         start_row = 2
#         for i in range(len(df)):
#             r = start_row + i
#             if r > ws.max_row:
#                 colors.append(None)
#                 continue
#             ws_row = [ws.cell(row=r, column=c) for c in range(1, scan_cols + 1)]
#             colors.append(choose_color_from_row(ws_row))
#         out = df.copy()
#         out["RowColor"] = colors
#         return out
#     except Exception as e:
#         logging.warning("Color read failed for %s: %s", xlsx_path.name, e)
#         out = df.copy()
#         out["RowColor"] = None
#         return out

# def ensure_output_quantity(df: pd.DataFrame, pcb_count: int) -> pd.DataFrame:
#     df = df.copy()
#     # We still read 'Quantity' for the math, then we'll drop it before writing.
#     if "Quantity" not in df.columns:
#         logging.warning("BOM has no 'Quantity' column. Creating zeros.")
#         df["Quantity"] = 0
#     df["Quantity"] = df["Quantity"].map(normalize_qty)
#     df["Output Quantity"] = df["Quantity"] * int(pcb_count)
#     return df

# def pick_color(series: pd.Series) -> Optional[str]:
#     for v in series:
#         if isinstance(v, str) and v.strip():
#             return _norm_argb(v)
#     return None

# def normalize_list_text(s: str) -> str:
#     if not isinstance(s, str): return ""
#     items = [x.strip() for x in s.split(",") if x.strip()]
#     return ", ".join(items)

# def prefix_designators(designator_text: pd.Series, board_code: str) -> pd.Series:
#     def _one(val):
#         if pd.isna(val) or str(val).strip() == "":
#             return ""
#         tokens = [t.strip() for t in str(val).split(",") if t.strip()]
#         return ", ".join([f"{board_code}_{t}" for t in tokens])
#     return designator_text.apply(_one)

# def merge_unique_designators(series: pd.Series) -> str:
#     seen = []
#     for v in series.dropna():
#         text = normalize_list_text(str(v))
#         if not text: continue
#         for tok in [t.strip() for t in text.split(",") if t.strip()]:
#             if tok not in seen:
#                 seen.append(tok)
#     return ", ".join(seen)

# def next_version_name() -> str:
#     rex = re.compile(rf"^{re.escape(OUTPUT_PREFIX)}(V\d+\.\d+\.\d+)\.xlsx$", re.IGNORECASE)
#     triples = []
#     for p in COMMON_DIR.glob("*.xlsx"):
#         m = rex.match(p.name)
#         if not m: continue
#         nums = re.findall(r"\d+", m.group(1))
#         if len(nums) == 3:
#             triples.append(tuple(map(int, nums)))
#     if not triples:
#         return DEFAULT_VERSION
#     a, b, c = max(triples)
#     c += 1
#     return f"V{a}.{b}.{c}"

# def infer_board_label(file_path: Path) -> str:
#     """
#     Guess a nice board name from filename:
#     e.g., 'OutBOMV1.2_Buzzer_V3.xlsx' -> 'Buzzer'
#           'OutBOMV1.0_TempProtector_V1.0.xlsx' -> 'TempProtector'
#     """
#     name = file_path.stem  # without .xlsx
#     tokens = [t for t in re.split(r"[_\- ]+", name) if t]
#     # drop 'OutBOM...' and version-looking tokens
#     cleaned = [t for t in tokens if not t.lower().startswith("outbom") and not re.match(r"^v\d", t.lower())]
#     # pick first token with letters
#     for t in cleaned:
#         if re.search(r"[A-Za-z]", t):
#             return t
#     # fallback
#     return tokens[0] if tokens else name

# # ------------------------- Excel writer -------------------------

# def apply_hyperlinks(ws, df_common):
#     """Convert Link1/Link2 strings to clickable hyperlinks."""
#     headers = {name: idx+1 for idx, name in enumerate(df_common.columns)}
#     for link_col in ("Link1", "Link2"):
#         if link_col not in headers:
#             continue
#         cidx = headers[link_col]
#         for r in range(2, 2 + len(df_common)):
#             val = ws.cell(row=r, column=cidx).value
#             if isinstance(val, str) and val.strip().lower().startswith(("http://", "https://")):
#                 cell = ws.cell(row=r, column=cidx)
#                 cell.hyperlink = val.strip()
#                 cell.style = "Hyperlink"

# def write_common_bom(df_common: pd.DataFrame, version_tag: str) -> Path:
#     """
#     Write Excel with:
#       - Header (dark blue + white)
#       - FINAL ROW STYLING:
#           * If RowColor is special GREEN/ORANGE → keep & repaint with that exact color
#           * Otherwise → apply fresh blue/white zebra banding
#       - Thin borders around ALL cells
#       - Hyperlinks in Link1/Link2
#       - RowColor column hidden
#     """
#     out_path = COMMON_DIR / f"{OUTPUT_PREFIX}{version_tag}.xlsx"

#     with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
#         df_common.to_excel(xw, index=False, sheet_name="CommonBOM")
#         ws = xw.book["CommonBOM"]

#         # Freeze header
#         ws.freeze_panes = "A2"

#         # Auto width
#         for col_idx, col_name in enumerate(df_common.columns, start=1):
#             max_len = max([len(str(col_name))] +
#                           [len(str(v)) for v in df_common[col_name].astype(str).tolist()[:500]])
#             ws.column_dimensions[get_column_letter(col_idx)].width = min(60, max(12, max_len + 2))

#         # Header style
#         header_font = Font(bold=True, color=HDR_FG)
#         header_fill = PatternFill(start_color=HDR_BG, end_color=HDR_BG, fill_type="solid")
#         header_align = Alignment(vertical="center", horizontal="center", wrap_text=True)
#         for c in range(1, len(df_common.columns) + 1):
#             cell = ws.cell(row=1, column=c)
#             cell.font = header_font
#             cell.fill = header_fill
#             cell.alignment = header_align
#         ws.row_dimensions[1].height = 18

#         # Convert links to hyperlinks
#         apply_hyperlinks(ws, df_common)

#         # Find RowColor column (used only to decide "special" rows)
#         rowcolor_idx = None
#         for j, name in enumerate(df_common.columns, start=1):
#             if name == "RowColor":
#                 rowcolor_idx = j
#                 break

#         # 1) Decide special rows
#         special_rows = set()
#         if rowcolor_idx:
#             for r in range(2, 2 + len(df_common)):
#                 raw = ws.cell(row=r, column=rowcolor_idx).value
#                 col = _norm_argb(str(raw)) if isinstance(raw, str) else None
#                 if col in SPECIAL_GREEN or col in SPECIAL_ORANGE:
#                     special_rows.add(r)

#         # 2) Paint rows:
#         #    - specials: their saved color (green/orange)
#         #    - non-specials: fresh zebra (blue/white) ignoring any saved RowColor
#         zebra_toggle = False
#         data_rows = range(2, 2 + len(df_common))

#         for r in data_rows:
#             if r in special_rows:
#                 raw = ws.cell(row=r, column=rowcolor_idx).value if rowcolor_idx else None
#                 col = _norm_argb(str(raw)) if isinstance(raw, str) else None
#                 # fallback safety
#                 if col not in SPECIAL_GREEN and col not in SPECIAL_ORANGE:
#                     col = ZEBRA_WHITE
#                 row_fill = PatternFill(start_color=col, end_color=col, fill_type="solid")
#             else:
#                 zebra_toggle = not zebra_toggle
#                 col = ZEBRA_BLUE if zebra_toggle else ZEBRA_WHITE
#                 row_fill = PatternFill(start_color=col, end_color=col, fill_type="solid")

#             # apply fill to the entire row (visible columns)
#             for c in range(1, len(df_common.columns) + 1):
#                 ws.cell(row=r, column=c).fill = row_fill

#         # Hide RowColor column after painting
#         if rowcolor_idx:
#             col_letter = get_column_letter(rowcolor_idx)
#             ws.column_dimensions[col_letter].hidden = True
#             ws.column_dimensions[col_letter].width = 2

#         # Alignment
#         left_align   = Alignment(horizontal="left",  vertical="center", wrap_text=True)
#         center_align = Alignment(horizontal="center",vertical="center", wrap_text=True)
#         center_cols = {"Voltage", "Case", "Box ID", "Output Quantity"}
#         max_row = 1 + len(df_common)
#         for j, name in enumerate(df_common.columns, start=1):
#             for r in range(2, max_row + 1):
#                 ws.cell(row=r, column=j).alignment = center_align if name in center_cols else left_align

#         # Borders for ALL cells (header + data) — do last so borders stay visible
#         thin = Side(style="thin", color="FF000000")
#         full_border = Border(left=thin, right=thin, top=thin, bottom=thin)
#         max_col = len(df_common.columns)
#         for r in range(1, max_row + 1):
#             for c in range(1, max_col + 1):
#                 ws.cell(row=r, column=c).border = full_border

#     logging.info("Wrote common BOM: %s", out_path.name)
#     return out_path

# def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
#     cols = [c for c in SAFE_COLS_ORDER if c in df.columns]
#     others = [c for c in df.columns if c not in cols]
#     return df[cols + others]

# # ------------------------- interactive flow -------------------------

# def choose_from_list(options: List[str], prompt: str) -> Optional[int]:
#     while True:
#         sel = input(prompt).strip()
#         if sel.lower() in ("q", "quit", "exit"): return None
#         if sel.isdigit():
#             idx = int(sel)
#             if 1 <= idx <= len(options): return idx - 1
#         print("Please enter a valid number (or 'q' to quit).")

# def ask_int(prompt: str, min_val: int = 0) -> Optional[int]:
#     while True:
#         s = input(prompt).strip()
#         if s.lower() in ("q", "quit", "exit"): return None
#         try:
#             v = int(s)
#             if v >= min_val: return v
#         except Exception:
#             pass
#         print(f"Enter an integer >= {min_val} (or 'q' to quit).")

# def banner():
#     line = "-" * 64
#     print()
#     print(f"{APP_NAME}  {PROGRAM_VERSION}")
#     print(line)
#     print(f"by {OWNER_NAME}  <{OWNER_EMAIL}>")
#     print(line)
#     print(f"Base folder : {BASE_DIR}")
#     print(f"InputBoms   : {INPUT_DIR}")
#     print(f"CommonBOM   : {COMMON_DIR}")
#     print(f"Logs        : {LOG_FILE}")
#     print(line)
#     print()

# def main():
#     banner()
#     basket: List[pd.DataFrame] = []
#     order_summary: List[Tuple[str, int]] = []  # (label, pcb_count)

#     while True:
#         files = list_boms()
#         if not files:
#             print("No .xlsx files in InputBoms/. Put your OutBOM files there and run again.")
#             logging.info("No BOM files found. Exiting.")
#             return

#         print("Select a BOM file:")
#         for i, p in enumerate(files, 1):
#             print(f"  {i}) {p.name}")
#         idx = choose_from_list([p.name for p in files], "Your choice (number, or q): ")
#         if idx is None:
#             logging.info("User aborted before selection.")
#             return

#         chosen = files[idx]
#         pcb_count = ask_int(f"PCB quantity for '{chosen.name}': ", min_val=0)
#         if pcb_count is None:
#             logging.info("User aborted during PCB quantity.")
#             return

#         # Remember for end summary (label inferred from filename)
#         label = infer_board_label(chosen)
#         order_summary.append((label, pcb_count))

#         logging.info("Selected %s with PCB count %d (label: %s)", chosen.name, pcb_count, label)

#         df = read_bom_dataframe(chosen)
#         df = enrich_with_row_colors(chosen, df)

#         # Auto board tag: BOM1, BOM2, ...
#         board_code = f"BOM{len(basket)+1}"

#         # Ensure columns so output always has the full set
#         for col in ["Designator", "Value", "Voltage", "Case", "Box ID",
#                     "Manufacturer ID1", "Link1", "Price1",
#                     "Manufacturer ID2", "Link2", "Price2"]:
#             if col not in df.columns:
#                 df[col] = ""

#         # Prefix designators with board code
#         df["Designator"] = prefix_designators(df["Designator"], board_code)

#         df = ensure_output_quantity(df, pcb_count)
#         basket.append(df)

#         print()
#         more = input("Add another BOM to basket? (y/N): ").strip().lower()
#         print()
#         if more != "y":
#             break

#     if not basket:
#         print("No BOMs selected. Exiting.")
#         logging.info("No BOMs in basket.")
#         return

#     df_all = pd.concat(basket, ignore_index=True)

#     if "Comment" not in df_all.columns:
#         print("ERROR: BOM files have no 'Comment' column.")
#         logging.error("Missing 'Comment' column; cannot aggregate.")
#         return

#     # Aggregation
#     agg_map: Dict[str, object] = {}
#     if "Output Quantity" in df_all.columns:
#         agg_map["Output Quantity"] = "sum"

#     first_cols = [
#         "Value", "Voltage", "Case", "Box ID",
#         "Manufacturer ID1", "Link1", "Price1",
#         "Manufacturer ID2", "Link2", "Price2"
#     ]
#     for col in first_cols:
#         if col in df_all.columns:
#             agg_map[col] = "first"

#     if "Designator" in df_all.columns:
#         agg_map["Designator"] = merge_unique_designators

#     if "RowColor" in df_all.columns:
#         agg_map["RowColor"] = pick_color

#     df_common = df_all.groupby("Comment", as_index=False).agg(agg_map)

#     # Remove 'Quantity' if it exists (we only show Output Quantity)
#     if "Quantity" in df_common.columns:
#         df_common = df_common.drop(columns=["Quantity"])

#     # Sort and reorder
#     if "Output Quantity" in df_common.columns:
#         df_common = df_common.sort_values(["Comment", "Output Quantity"], ascending=[True, False])
#     else:
#         df_common = df_common.sort_values(["Comment"])

#     df_common = reorder_columns(df_common)

#     version_tag = next_version_name()
#     out_path = write_common_bom(df_common, version_tag)

#     # ----- end-of-run summary -----
#     # Merge same labels in case user added same board twice
#     label_totals: Dict[str, int] = {}
#     for label, qty in order_summary:
#         label_totals[label] = label_totals.get(label, 0) + int(qty)

#     ordered_str = " , ".join([f"{qty} X {label}" for label, qty in label_totals.items()])
#     print(f"Ordered PCB —— {ordered_str}")
#     logging.info("Ordered PCB —— %s", ordered_str)

#     print(f"\nCreated: {out_path}")
#     print("Done. (Details are in Logs/BOM_Commoner.log)")
#     print("-" * 64)
#     input("Press Enter to close app ... ")

# if __name__ == "__main__":
#     try:
#         main()
#     except KeyboardInterrupt:
#         print("\nInterrupted by user.")
#         logging.info("Interrupted by user.")
#     except Exception as e:
#         logging.exception("Unhandled error: %s", e)
#         print(f"\nERROR: {e}. See log: {LOG_FILE}")
#         input("Press Enter to close app ... ")


#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
BomBasket (console)
- Select one or more OutBOM .xlsx from InputBoms/
- Ask PCB count per file; compute "Output Quantity"
- Auto board tags (BOM1, BOM2, ...) and prefix designators (e.g., BOM1_U1)
- Merge by 'Comment': sum Output Quantity, merge designators uniquely
- Preserve highlight rows (GREEN/ORANGE), apply fresh blue/white zebra to others
- Write versioned Excel to CommonBOM/ with:
    * header style, thin borders, auto column widths, frozen header
    * RowColor column hidden
    * Link1/Link2 as clickable hyperlinks
    * NO 'Quantity' column in output (only 'Output Quantity')
- Console has section separators and line-by-line "Ordered PCB" summary
- Log to Logs/BOM_Commoner.log
"""

import re
import sys
import logging
from pathlib import Path
from typing import List, Dict, Optional, Tuple

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ------------------------- meta -------------------------

APP_NAME = "BomBasket"
PROGRAM_VERSION = "v1.0.8"
OWNER_NAME = "MUSTAFA ERDOGAN"
OWNER_EMAIL = "bymustafaerdogan@gmail.com"

OUTPUT_PREFIX = "BOMBasket_"
DEFAULT_VERSION = "V1.0.0"

# Theme colors (ARGB)
HDR_BG = "FF1F497D"       # dark blue header
HDR_FG = "FFFFFFFF"       # white text
ZEBRA_BLUE  = "FFD9E1F2"  # light blue banding
ZEBRA_WHITE = "FFFFFFFF"  # white

# Special row colors we must NOT override (green/orange)
SPECIAL_GREEN  = {"FF92D050", "0092D050"}
SPECIAL_ORANGE = {"FFFFC000", "00FFC000"}

# ------------------------- paths & logging -------------------------

def detect_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        here = Path(sys.executable).resolve()
    else:
        here = Path(__file__).resolve()
    return here.parent.parent if here.parent.name.lower() == "program" else here.parent

BASE_DIR   = detect_base_dir()
INPUT_DIR  = BASE_DIR / "InputBoms"
COMMON_DIR = BASE_DIR / "BOMBasket"
LOG_DIR    = BASE_DIR / "Logs"
PROGRAM_DIR= BASE_DIR / "Program"
for p in [INPUT_DIR, COMMON_DIR, LOG_DIR, PROGRAM_DIR]:
    p.mkdir(parents=True, exist_ok=True)

LOG_FILE = LOG_DIR / "BOM_Basket.log"  # keep legacy log name
logging.basicConfig(
    filename=str(LOG_FILE),
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    encoding="utf-8"
)
logging.info("=== %s %s started ===", APP_NAME, PROGRAM_VERSION)

# ------------------------- helpers -------------------------

# NOTE: 'Quantity' deliberately NOT in this order (only Output Quantity shown)
SAFE_COLS_ORDER = [
    "Comment", "Value", "Voltage", "Case", "Box ID",
    "Designator",
    "Manufacturer ID1", "Link1", "Price1",
    "Manufacturer ID2", "Link2", "Price2",
    "Output Quantity"
    # RowColor exists but is hidden in Excel
]

def sep(char="-", width=64):
    print(char * width)

def list_boms() -> List[Path]:
    files = sorted(INPUT_DIR.glob("*.xlsx"))
    logging.info("Found %d BOM files in %s", len(files), INPUT_DIR)
    return files

def read_bom_dataframe(xlsx_path: Path) -> pd.DataFrame:
    df = pd.read_excel(xlsx_path, engine="openpyxl")
    df.columns = [str(c).strip() for c in df.columns]
    return df

def normalize_qty(value) -> int:
    try:
        if pd.isna(value): return 0
        if isinstance(value, str):
            value = value.strip()
            if value == "": return 0
        return int(float(value))
    except Exception:
        return 0

def _norm_argb(s: Optional[str]) -> Optional[str]:
    if not s: return None
    s = s.strip().upper()
    if len(s) == 6:
        s = "FF" + s
    if len(s) == 8 and not s.startswith("FF"):
        s = "FF" + s[-6:]
    return s

def choose_color_from_row(ws_row) -> Optional[str]:
    for cell in ws_row:
        fill = cell.fill
        if not fill or not fill.fill_type:
            continue
        color = fill.start_color
        if not color: continue
        rgb = getattr(color, "rgb", None)
        if not rgb and getattr(color, "indexed", None) is not None:
            idx_map = {64: None, 9: "FF000000", 22: "FFFFFFFF"}
            rgb = idx_map.get(color.indexed)
        argb = _norm_argb(rgb)
        if argb and argb not in {"FFFFFFFF", "FF000000"}:
            return argb
    return None

def enrich_with_row_colors(xlsx_path: Path, df: pd.DataFrame) -> pd.DataFrame:
    try:
        wb = load_workbook(filename=str(xlsx_path), data_only=True)
        ws = wb.active
        scan_cols = max(8, min(ws.max_column, max(len(df.columns), 14)))
        colors = []
        start_row = 2
        for i in range(len(df)):
            r = start_row + i
            if r > ws.max_row:
                colors.append(None)
                continue
            ws_row = [ws.cell(row=r, column=c) for c in range(1, scan_cols + 1)]
            colors.append(choose_color_from_row(ws_row))
        out = df.copy()
        out["RowColor"] = colors
        return out
    except Exception as e:
        logging.warning("Color read failed for %s: %s", xlsx_path.name, e)
        out = df.copy()
        out["RowColor"] = None
        return out

def ensure_output_quantity(df: pd.DataFrame, pcb_count: int) -> pd.DataFrame:
    df = df.copy()
    # still read 'Quantity' for math; we'll drop it in output
    if "Quantity" not in df.columns:
        logging.warning("BOM has no 'Quantity' column. Creating zeros.")
        df["Quantity"] = 0
    df["Quantity"] = df["Quantity"].map(normalize_qty)
    df["Output Quantity"] = df["Quantity"] * int(pcb_count)
    return df

def pick_color(series: pd.Series) -> Optional[str]:
    for v in series:
        if isinstance(v, str) and v.strip():
            return _norm_argb(v)
    return None

def normalize_list_text(s: str) -> str:
    if not isinstance(s, str): return ""
    items = [x.strip() for x in s.split(",") if x.strip()]
    return ", ".join(items)

def prefix_designators(designator_text: pd.Series, board_code: str) -> pd.Series:
    def _one(val):
        if pd.isna(val) or str(val).strip() == "":
            return ""
        tokens = [t.strip() for t in str(val).split(",") if t.strip()]
        return ", ".join([f"{board_code}_{t}" for t in tokens])
    return designator_text.apply(_one)

def merge_unique_designators(series: pd.Series) -> str:
    seen = []
    for v in series.dropna():
        text = normalize_list_text(str(v))
        if not text: continue
        for tok in [t.strip() for t in text.split(",") if t.strip()]:
            if tok not in seen:
                seen.append(tok)
    return ", ".join(seen)

def next_version_name() -> str:
    rex = re.compile(rf"^{re.escape(OUTPUT_PREFIX)}(V\d+\.\d+\.\d+)\.xlsx$", re.IGNORECASE)
    triples = []
    for p in COMMON_DIR.glob("*.xlsx"):
        m = rex.match(p.name)
        if not m: continue
        nums = re.findall(r"\d+", m.group(1))
        if len(nums) == 3:
            triples.append(tuple(map(int, nums)))
    if not triples:
        return DEFAULT_VERSION
    a, b, c = max(triples)
    c += 1
    return f"V{a}.{b}.{c}"

def infer_board_label(file_path: Path) -> str:
    """Guess a board name from filename."""
    name = file_path.stem
    tokens = [t for t in re.split(r"[_\- ]+", name) if t]
    cleaned = [t for t in tokens if not t.lower().startswith("outbom") and not re.match(r"^v\d", t.lower())]
    for t in cleaned:
        if re.search(r"[A-Za-z]", t):
            return t
    return tokens[0] if tokens else name

# ------------------------- Excel writer -------------------------

def apply_hyperlinks(ws, df_common):
    headers = {name: idx+1 for idx, name in enumerate(df_common.columns)}
    for link_col in ("Link1", "Link2"):
        if link_col not in headers:
            continue
        cidx = headers[link_col]
        for r in range(2, 2 + len(df_common)):
            val = ws.cell(row=r, column=cidx).value
            if isinstance(val, str) and val.strip().lower().startswith(("http://", "https://")):
                cell = ws.cell(row=r, column=cidx)
                cell.hyperlink = val.strip()
                cell.style = "Hyperlink"

# def write_common_bom(df_common: pd.DataFrame, version_tag: str) -> Path:
#     """
#     Write Excel; preserve green/orange rows, zebra others; hyperlinks; borders; auto column widths;
#     hide RowColor; and compute a reasonable row height so wrapped text (Designator/Link1/Link2)
#     is fully visible without manual resizing.
#     """
#     out_path = COMMON_DIR / f"{OUTPUT_PREFIX}{version_tag}.xlsx"

#     with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
#         df_common.to_excel(xw, index=False, sheet_name="BOMBasket")
#         ws = xw.book["BOMBasket"]

#         # Freeze header
#         ws.freeze_panes = "A2"

#         # Auto column widths (rough)
#         for col_idx, col_name in enumerate(df_common.columns, start=1):
#             max_len = max([len(str(col_name))] +
#                           [len(str(v)) for v in df_common[col_name].astype(str).tolist()[:600]])
#             ws.column_dimensions[get_column_letter(col_idx)].width = min(80, max(12, max_len + 2))

#         # Header style
#         header_font = Font(bold=True, color=HDR_FG)
#         header_fill = PatternFill(start_color=HDR_BG, end_color=HDR_BG, fill_type="solid")
#         header_align = Alignment(vertical="center", horizontal="center", wrap_text=True)
#         for c in range(1, len(df_common.columns) + 1):
#             cell = ws.cell(row=1, column=c)
#             cell.font = header_font
#             cell.fill = header_fill
#             cell.alignment = header_align

#         # Hyperlinks
#         apply_hyperlinks(ws, df_common)

#         # Locate RowColor column
#         rowcolor_idx = None
#         for j, name in enumerate(df_common.columns, start=1):
#             if name == "RowColor":
#                 rowcolor_idx = j
#                 break

#         # Which rows are special (keep exact color)?
#         special_rows = set()
#         if rowcolor_idx:
#             for r in range(2, 2 + len(df_common)):
#                 raw = ws.cell(row=r, column=rowcolor_idx).value
#                 col = _norm_argb(str(raw)) if isinstance(raw, str) else None
#                 if col in SPECIAL_GREEN or col in SPECIAL_ORANGE:
#                     special_rows.add(r)

#         # Paint rows
#         zebra_toggle = False
#         for r in range(2, 2 + len(df_common)):
#             if r in special_rows:
#                 raw = ws.cell(row=r, column=rowcolor_idx).value if rowcolor_idx else None
#                 col = _norm_argb(str(raw)) if isinstance(raw, str) else ZEBRA_WHITE
#             else:
#                 zebra_toggle = not zebra_toggle
#                 col = ZEBRA_BLUE if zebra_toggle else ZEBRA_WHITE
#             row_fill = PatternFill(start_color=col, end_color=col, fill_type="solid")
#             for c in range(1, len(df_common.columns) + 1):
#                 ws.cell(row=r, column=c).fill = row_fill

#         # Hide RowColor column
#         if rowcolor_idx:
#             col_letter = get_column_letter(rowcolor_idx)
#             ws.column_dimensions[col_letter].hidden = True
#             ws.column_dimensions[col_letter].width = 2

#         # Alignment (wrap on all cells; center a few)
#         left_align   = Alignment(horizontal="left",  vertical="center", wrap_text=True)
#         center_align = Alignment(horizontal="center",vertical="center", wrap_text=True)
#         center_cols = {"Voltage", "Case", "Box ID", "Output Quantity"}
#         max_row = 1 + len(df_common)
#         for j, name in enumerate(df_common.columns, start=1):
#             for r in range(2, max_row + 1):
#                 ws.cell(row=r, column=j).alignment = center_align if name in center_cols else left_align

#         # Borders last
#         thin = Side(style="thin", color="FF000000")
#         full_border = Border(left=thin, right=thin, top=thin, bottom=thin)
#         max_col = len(df_common.columns)
#         for r in range(1, max_row + 1):
#             for c in range(1, max_col + 1):
#                 ws.cell(row=r, column=c).border = full_border

#         # --- Smart row height calculation (so wrapped text is visible) ---
#         # We estimate lines needed from cell text length and column width.
#         # Tweakables:
#         WRAP_COLS = {"Designator", "Link1", "Link2"}
#         BASE_PT   = 15.0      # approx single-line height at Calibri 11
#         PADDING   = 4.0       # a little extra headroom
#         CHAR_FUDGE = 0.92     # characters-per-width fudge factor

#         # Map col name -> index + width (chars)
#         col_index = {name: idx+1 for idx, name in enumerate(df_common.columns)}
#         col_width = {name: ws.column_dimensions[get_column_letter(col_index[name])].width
#                      for name in df_common.columns}

#         for r in range(2, 2 + len(df_common)):
#             max_lines = 1
#             for name in WRAP_COLS:
#                 if name not in col_index:
#                     continue
#                 c = col_index[name]
#                 val = ws.cell(row=r, column=c).value
#                 if not val:
#                     continue
#                 text = str(val)
#                 width_chars = max(1.0, float(col_width.get(name, 12)))
#                 # very rough “chars per line” estimate
#                 chars_per_line = max(1.0, width_chars * CHAR_FUDGE)
#                 lines = int((len(text) / chars_per_line) + 0.999)  # ceil
#                 # long strings with many commas break better → small bonus lines
#                 if name == "Designator":
#                     lines += text.count(",") // 6
#                 max_lines = max(max_lines, lines)

#             ws.row_dimensions[r].height = min(200.0, BASE_PT * max_lines + PADDING)

#     logging.info("Wrote BOM Basket: %s", out_path.name)
#     return out_path

def write_common_bom(df_common: pd.DataFrame, version_tag: str) -> Path:
    """
    Write Excel; preserve green/orange rows, zebra others; hyperlinks; borders; auto column widths;
    hide RowColor; compute smart row heights for wrapped cells; and set a fixed header height.
    """
    out_path = COMMON_DIR / f"{OUTPUT_PREFIX}{version_tag}.xlsx"

    # --- header height in points (24 ≈ good for Calibri 11, wrapped) ---
    HDR_HEIGHT_PT = 24.0

    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        df_common.to_excel(xw, index=False, sheet_name="BOMBasket")
        ws = xw.book["BOMBasket"]

        # Freeze header
        ws.freeze_panes = "A2"

        # Auto column widths (rough)
        for col_idx, col_name in enumerate(df_common.columns, start=1):
            max_len = max([len(str(col_name))] +
                          [len(str(v)) for v in df_common[col_name].astype(str).tolist()[:600]])
            ws.column_dimensions[get_column_letter(col_idx)].width = min(80, max(12, max_len + 2))

        # Header style
        header_font = Font(bold=True, color=HDR_FG)
        header_fill = PatternFill(start_color=HDR_BG, end_color=HDR_BG, fill_type="solid")
        header_align = Alignment(vertical="center", horizontal="center", wrap_text=True)
        for c in range(1, len(df_common.columns) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align
        # Fixed header row height
        ws.row_dimensions[1].height = HDR_HEIGHT_PT

        # Hyperlinks
        apply_hyperlinks(ws, df_common)

        # Locate RowColor column
        rowcolor_idx = None
        for j, name in enumerate(df_common.columns, start=1):
            if name == "RowColor":
                rowcolor_idx = j
                break

        # Special rows (keep exact color)
        special_rows = set()
        if rowcolor_idx:
            for r in range(2, 2 + len(df_common)):
                raw = ws.cell(row=r, column=rowcolor_idx).value
                col = _norm_argb(str(raw)) if isinstance(raw, str) else None
                if col in SPECIAL_GREEN or col in SPECIAL_ORANGE:
                    special_rows.add(r)

        # Paint rows
        zebra_toggle = False
        for r in range(2, 2 + len(df_common)):
            if r in special_rows:
                raw = ws.cell(row=r, column=rowcolor_idx).value if rowcolor_idx else None
                col = _norm_argb(str(raw)) if isinstance(raw, str) else ZEBRA_WHITE
            else:
                zebra_toggle = not zebra_toggle
                col = ZEBRA_BLUE if zebra_toggle else ZEBRA_WHITE
            row_fill = PatternFill(start_color=col, end_color=col, fill_type="solid")
            for c in range(1, len(df_common.columns) + 1):
                ws.cell(row=r, column=c).fill = row_fill

        # Hide RowColor column
        if rowcolor_idx:
            col_letter = get_column_letter(rowcolor_idx)
            ws.column_dimensions[col_letter].hidden = True
            ws.column_dimensions[col_letter].width = 2

        # Alignment (wrap on all cells; center a few)
        left_align   = Alignment(horizontal="left",  vertical="center", wrap_text=True)
        center_align = Alignment(horizontal="center",vertical="center", wrap_text=True)
        center_cols = {"Voltage", "Case", "Box ID", "Output Quantity"}
        max_row = 1 + len(df_common)
        for j, name in enumerate(df_common.columns, start=1):
            for r in range(2, max_row + 1):
                ws.cell(row=r, column=j).alignment = center_align if name in center_cols else left_align

        # Borders last
        thin = Side(style="thin", color="FF000000")
        full_border = Border(left=thin, right=thin, top=thin, bottom=thin)
        max_col = len(df_common.columns)
        for r in range(1, max_row + 1):
            for c in range(1, max_col + 1):
                ws.cell(row=r, column=c).border = full_border

        # --- Smart row height for wrapped cells (Designator/Link1/Link2) ---
        WRAP_COLS = {"Designator", "Link1", "Link2"}
        BASE_PT   = 15.0
        PADDING   = 4.0
        CHAR_FUDGE = 0.92

        col_index = {name: idx+1 for idx, name in enumerate(df_common.columns)}
        col_width = {name: ws.column_dimensions[get_column_letter(col_index[name])].width
                     for name in df_common.columns}

        for r in range(2, 2 + len(df_common)):
            max_lines = 1
            for name in WRAP_COLS:
                if name not in col_index:
                    continue
                c = col_index[name]
                val = ws.cell(row=r, column=c).value
                if not val:
                    continue
                text = str(val)
                width_chars = max(1.0, float(col_width.get(name, 12)))
                chars_per_line = max(1.0, width_chars * CHAR_FUDGE)
                lines = int((len(text) / chars_per_line) + 0.999)
                if name == "Designator":
                    lines += text.count(",") // 6
                max_lines = max(max_lines, lines)
            ws.row_dimensions[r].height = min(200.0, BASE_PT * max_lines + PADDING)

    logging.info("Wrote BOM Basket: %s", out_path.name)
    return out_path


def reorder_columns(df: pd.DataFrame) -> pd.DataFrame:
    cols = [c for c in SAFE_COLS_ORDER if c in df.columns]
    others = [c for c in df.columns if c not in cols]
    return df[cols + others]

# ------------------------- interactive flow -------------------------

def choose_from_list(options: List[str], prompt: str) -> Optional[int]:
    while True:
        sel = input(prompt).strip()
        if sel.lower() in ("q", "quit", "exit"): return None
        if sel.isdigit():
            idx = int(sel)
            if 1 <= idx <= len(options): return idx - 1
        print("Please enter a valid number (or 'q' to quit).")

def ask_int(prompt: str, min_val: int = 0) -> Optional[int]:
    while True:
        s = input(prompt).strip()
        if s.lower() in ("q", "quit", "exit"): return None
        try:
            v = int(s)
            if v >= min_val: return v
        except Exception:
            pass
        print(f"Enter an integer >= {min_val} (or 'q' to quit).")

def banner():
    print()
    print(f"{APP_NAME}  {PROGRAM_VERSION}")
    sep("=")
    print(f"by {OWNER_NAME}  <{OWNER_EMAIL}>")
    sep("-")
    print(f"Base folder : {BASE_DIR}")
    print(f"InputBoms   : {INPUT_DIR}")
    print(f"BOMBasket   : {COMMON_DIR}")
    print(f"Logs        : {LOG_FILE}")
    sep("=")
    print()

def main():
    banner()
    basket: List[pd.DataFrame] = []
    order_summary: List[Tuple[str, int]] = []

    section = 1
    while True:
        sep()
        print(f"Selection #{section}")
        sep()

        files = list_boms()
        if not files:
            print("No .xlsx files in InputBoms/. Put your OutBOM files there and run again.")
            logging.info("No BOM files found. Exiting.")
            return

        print("Select a BOM file:")
        for i, p in enumerate(files, 1):
            print(f"  {i}) {p.name}")
        idx = choose_from_list([p.name for p in files], "Your choice (number, or q): ")
        if idx is None:
            logging.info("User aborted before selection.")
            return

        chosen = files[idx]
        pcb_count = ask_int(f"PCB quantity for '{chosen.name}': ", min_val=0)
        if pcb_count is None:
            logging.info("User aborted during PCB quantity.")
            return

        # Remember for end summary
        label = infer_board_label(chosen)
        order_summary.append((label, pcb_count))

        logging.info("Selected %s with PCB count %d (label: %s)", chosen.name, pcb_count, label)

        df = read_bom_dataframe(chosen)
        df = enrich_with_row_colors(chosen, df)

        # Auto board tag: BOM1, BOM2, ...
        board_code = f"BOM{len(basket)+1}"

        # Ensure columns so output always has the full set
        for col in ["Designator", "Value", "Voltage", "Case", "Box ID",
                    "Manufacturer ID1", "Link1", "Price1",
                    "Manufacturer ID2", "Link2", "Price2"]:
            if col not in df.columns:
                df[col] = ""

        # Prefix designators with board code
        df["Designator"] = prefix_designators(df["Designator"], board_code)

        df = ensure_output_quantity(df, pcb_count)
        basket.append(df)

        print()
        more = input("Add another BOM to basket? (y/N): ").strip().lower()
        print()
        section += 1
        if more != "y":
            break

    if not basket:
        print("No BOMs selected. Exiting.")
        logging.info("No BOMs in basket.")
        return

    df_all = pd.concat(basket, ignore_index=True)

    if "Comment" not in df_all.columns:
        print("ERROR: BOM files have no 'Comment' column.")
        logging.error("Missing 'Comment' column; cannot aggregate.")
        return

    # Aggregation
    agg_map: Dict[str, object] = {}
    if "Output Quantity" in df_all.columns:
        agg_map["Output Quantity"] = "sum"

    first_cols = [
        "Value", "Voltage", "Case", "Box ID",
        "Manufacturer ID1", "Link1", "Price1",
        "Manufacturer ID2", "Link2", "Price2"
    ]
    for col in first_cols:
        if col in df_all.columns:
            agg_map[col] = "first"

    if "Designator" in df_all.columns:
        agg_map["Designator"] = merge_unique_designators

    if "RowColor" in df_all.columns:
        agg_map["RowColor"] = pick_color

    df_common = df_all.groupby("Comment", as_index=False).agg(agg_map)

    # Ensure no 'Quantity' column remains
    if "Quantity" in df_common.columns:
        df_common = df_common.drop(columns=["Quantity"])

    # Sort and reorder
    if "Output Quantity" in df_common.columns:
        df_common = df_common.sort_values(["Comment", "Output Quantity"], ascending=[True, False])
    else:
        df_common = df_common.sort_values(["Comment"])

    df_common = reorder_columns(df_common)

    version_tag = next_version_name()
    out_path = write_common_bom(df_common, version_tag)

    # ----- end-of-run summary -----
    sep("=")
    print("Ordered PCB ——")
    label_totals: Dict[str, int] = {}
    for label, qty in order_summary:
        label_totals[label] = label_totals.get(label, 0) + int(qty)
    for label, qty in label_totals.items():
        print(f"  - {qty} X {label}")
    sep("=")

    print(f"\nCreated: {out_path}")
    print("Done. (Details are in Logs/BOM_Basket.log)")
    sep("=")
    input("Press Enter to close app ... ")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nInterrupted by user.")
        logging.info("Interrupted by user.")
        input("Press Enter to close app ... ")
    except Exception as e:
        logging.exception("Unhandled error: %s", e)
        print(f"\nERROR: {e}. See log: {LOG_FILE}")
        input("Press Enter to close app ... ")
