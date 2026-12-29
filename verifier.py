# ==========================================================
#
# src/verifier.py
#
# GLOBAL MULTI-PASS BEST-FIT VERIFICATION ENGINE
#
# ==========================================================

import re
from typing import Any, Dict, Set
import pandas as pd


# ==========================================================
# TEXT NORMALIZATION
# ==========================================================

def normalize_text(val: Any) -> str:
    """Clean string for uniform matching."""

    if pd.isna(val) or val is None:
        return ""

    text = str(val).upper().strip()

    return re.sub(
        r"[^A-Z0-9]",
        "",
        text
    )


# ==========================================================
# GLASS SPECIFICATION MATCHING LOGIC
# ==========================================================

def check_glass_spec_match(
    excel_glass: str,
    pdf_glass: str
) -> bool:

    if not excel_glass or not pdf_glass:
        return True

    ex = str(excel_glass).upper().strip()
    pdf = str(pdf_glass).upper().strip()

    # ======================================================
    # EMPTY / DUMMY PDF VALUE
    # ======================================================

    if pdf in [
        "-",
        "",
        "NONE",
        "NOT SPECIFIED",
        "NAN"
    ]:
        return True

    # ======================================================
    # NEW LOGIC: DETERMINISTIC ABBREVIATION NORMALIZATION
    # (Preserves all existing checks below)
    # ======================================================

    def _expand_glass_abbreviations(text: str) -> str:
        expanded = text
        expanded = re.sub(r"\bLAM\.", "LAMINATED", expanded)
        expanded = re.sub(r"\bLAM\b", "LAMINATED", expanded)
        expanded = re.sub(r"\bTGH\.", "TOUGHENED", expanded)
        expanded = re.sub(r"\bTGH\b", "TOUGHENED", expanded)
        expanded = re.sub(r"\bTOUGH\.", "TOUGHENED", expanded)
        expanded = re.sub(r"\bTOUGH\b", "TOUGHENED", expanded)
        expanded = re.sub(r"\bIGU\b", "DGU", expanded)
        expanded = re.sub(r"\bINSULATING\b|\bINSULATED\b", "DGU", expanded)
        return expanded

    ex = _expand_glass_abbreviations(ex)
    pdf = _expand_glass_abbreviations(pdf)

    # ======================================================
    # 1. THICKNESS CHECK
    #
    # Example:
    # Excel = 5 MM
    # PDF   = 5MM
    #
    # 5MM vs 6MM = MISMATCH
    # ======================================================

    ex_mm = re.search(
        r'(\d+(?:\.\d+)?)\s*MM',
        ex
    )

    pdf_mm = re.search(
        r'(\d+(?:\.\d+)?)\s*MM',
        pdf
    )

    if ex_mm and pdf_mm:

        if float(ex_mm.group(1)) != float(pdf_mm.group(1)):
            return False

    # ======================================================
    # 2. SPECIAL RULE
    #
    # Excel:
    # 5 MM REFLECTIVE TOUGHENED
    #
    # PDF:
    # 5MM REF IMPERIAL BLUE ST 720 SAINT GOBAIN WITH RG
    #
    # PDF colour can be ANYTHING:
    #
    # BLUE
    # GREEN
    # GREY
    # BROWN
    # etc.
    #
    # We IGNORE:
    #
    # IMPERIAL
    # BLUE / GREEN / GREY / ANY COLOUR
    # ST 720
    # SAINT GOBAIN
    # WITH RG
    #
    # Required:
    #
    # Excel -> 5MM + REFLECTIVE + TOUGHENED
    # PDF   -> 5MM + REF
    #
    # ======================================================

    ex_compact = re.sub(
        r"[^A-Z0-9]",
        "",
        ex
    )

    pdf_compact = re.sub(
        r"[^A-Z0-9]",
        "",
        pdf
    )

    excel_reflective_5mm = (
        "5MM" in ex_compact
        and
        "REFLECTIVE" in ex_compact
        and
        "TOUGHENED" in ex_compact
    )

    pdf_reflective_5mm = (
        "5MM" in pdf_compact
        and
        "REF" in pdf_compact
    )

    if (
        excel_reflective_5mm
        and
        pdf_reflective_5mm
    ):
        return True

    # ======================================================
    # 3. NORMAL GLASS TYPE KEYWORD VERIFICATION
    #
    # Existing logic preserved.
    # ======================================================

    keywords = [
        "REFLECTIVE",
        "EXTRA CLEAR",
        "LOW IRON",
        "LOW-IRON",
        "OPTIWHITE",
        "FROSTED",
        "LAMINATED",
        "DGU",
        "TINTED"
    ]

    for kw in keywords:

        if (kw in ex) != (kw in pdf):
            return False

    return True


# ==========================================================
# MULTI-PASS PRIORITY VERIFICATION ENGINE
# ==========================================================

def verify_pi_against_excel(
    excel_df: pd.DataFrame,
    pdf_df: pd.DataFrame,
    tolerance_mm: int = 2
) -> pd.DataFrame:

    """
    Verifies Excel vs PDF using Global Multi-Pass
    Best-Fit Match logic regardless of row positions
    or sequence order.
    """

    if excel_df is None or excel_df.empty:
        return pd.DataFrame()

    excel_df = (
        excel_df
        .copy()
        .reset_index(drop=True)
    )

    pdf_df = (
        pdf_df
        .copy()
        .reset_index(drop=True)
        if pdf_df is not None and not pdf_df.empty
        else pd.DataFrame()
    )

    # ======================================================
    # TRACK MATCHES
    # ======================================================

    matched_pdf_for_excel: Dict[int, Any] = {
        i: None
        for i in range(len(excel_df))
    }

    used_pdf_indices: Set[int] = set()

    # ======================================================
    # HELPER FUNCTION
    # ======================================================

    def parse_row(
        df: pd.DataFrame,
        idx: int,
        is_pdf: bool = False
    ):

        row = df.iloc[idx]

        # --------------------------------------------------
        # WINDOW CODE COLUMN
        # --------------------------------------------------

        code_col = (
            "WindowCode"
            if "WindowCode" in df.columns
            else (
                "Window Code (PDF)"
                if is_pdf
                else "Window Code (Excel)"
            )
        )

        # --------------------------------------------------
        # WIDTH
        # --------------------------------------------------

        w_col = (
            "Width"
            if "Width" in df.columns
            else "WIDTH"
        )

        # --------------------------------------------------
        # HEIGHT
        # --------------------------------------------------

        h_col = (
            "Height"
            if "Height" in df.columns
            else "HEIGHT"
        )

        # --------------------------------------------------
        # QTY
        # --------------------------------------------------

        qty_col = (
            "Qty"
            if "Qty" in df.columns
            else (
                "QTY"
                if "QTY" in df.columns
                else (
                    "PDF Qty"
                    if is_pdf
                    else "Excel Qty"
                )
            )
        )

        # --------------------------------------------------
        # GLASS TYPE
        # --------------------------------------------------

        glass_col = (
            "GlassType"
            if "GlassType" in df.columns
            else (
                "Glass Spec (PDF)"
                if is_pdf
                else "Glass Spec (Excel)"
            )
        )

        # --------------------------------------------------
        # WINDOW CODE
        # --------------------------------------------------

        code = str(
            row.get(
                code_col,
                ""
            )
        ).strip()

        norm_code = normalize_text(code)

        # --------------------------------------------------
        # WIDTH
        # --------------------------------------------------

        try:

            w = (
                int(
                    float(
                        row.get(
                            w_col,
                            0
                        )
                    )
                )
                if pd.notna(
                    row.get(
                        w_col
                    )
                )
                else 0
            )

        except (ValueError, TypeError):

            w = 0

        # --------------------------------------------------
        # HEIGHT
        # --------------------------------------------------

        try:

            h = (
                int(
                    float(
                        row.get(
                            h_col,
                            0
                        )
                    )
                )
                if pd.notna(
                    row.get(
                        h_col
                    )
                )
                else 0
            )

        except (ValueError, TypeError):

            h = 0

        # --------------------------------------------------
        # QTY
        # --------------------------------------------------

        try:

            qty = (
                int(
                    float(
                        row.get(
                            qty_col,
                            1
                        )
                    )
                )
                if pd.notna(
                    row.get(
                        qty_col
                    )
                )
                else 1
            )

        except (ValueError, TypeError):

            qty = 1

        # --------------------------------------------------
        # GLASS
        # --------------------------------------------------

        glass = str(
            row.get(
                glass_col,
                ""
            )
        ).strip()

        return (
            norm_code,
            code,
            w,
            h,
            qty,
            glass
        )

    # ======================================================
    # PRE-PARSE EXCEL & PDF DATA
    # ======================================================

    ex_parsed = [
        parse_row(
            excel_df,
            i,
            False
        )
        for i in range(
            len(excel_df)
        )
    ]

    pdf_parsed = (
        [
            parse_row(
                pdf_df,
                j,
                True
            )
            for j in range(
                len(pdf_df)
            )
        ]
        if not pdf_df.empty
        else []
    )

    # ======================================================
    # PASS 1
    #
    # PERFECT MATCH
    #
    # Code + Size + Qty + Glass Spec
    # ======================================================

    for i, ex in enumerate(
        ex_parsed
    ):

        if matched_pdf_for_excel[i] is not None:
            continue

        (
            ex_norm,
            _,
            ex_w,
            ex_h,
            ex_qty,
            ex_glass
        ) = ex

        for j, pdf in enumerate(
            pdf_parsed
        ):

            if j in used_pdf_indices:
                continue

            (
                pdf_norm,
                _,
                pdf_w,
                pdf_h,
                pdf_qty,
                pdf_glass
            ) = pdf

            if ex_norm == pdf_norm:

                dim_ok = (
                    abs(
                        ex_w - pdf_w
                    ) <= tolerance_mm
                    and
                    abs(
                        ex_h - pdf_h
                    ) <= tolerance_mm
                )

                qty_ok = (
                    ex_qty == pdf_qty
                )

                glass_ok = (
                    check_glass_spec_match(
                        ex_glass,
                        pdf_glass
                    )
                )

                if (
                    dim_ok
                    and
                    qty_ok
                    and
                    glass_ok
                ):

                    matched_pdf_for_excel[i] = j

                    used_pdf_indices.add(j)

                    break

    # ======================================================
    # PASS 2
    #
    # EXACT SIZE & GLASS MATCH
    #
    # Code + Size + Glass Spec
    # ======================================================

    for i, ex in enumerate(
        ex_parsed
    ):

        if matched_pdf_for_excel[i] is not None:
            continue

        (
            ex_norm,
            _,
            ex_w,
            ex_h,
            _,
            ex_glass
        ) = ex

        for j, pdf in enumerate(
            pdf_parsed
        ):

            if j in used_pdf_indices:
                continue

            (
                pdf_norm,
                _,
                pdf_w,
                pdf_h,
                _,
                pdf_glass
            ) = pdf

            if ex_norm == pdf_norm:

                dim_ok = (
                    abs(
                        ex_w - pdf_w
                    ) <= tolerance_mm
                    and
                    abs(
                        ex_h - pdf_h
                    ) <= tolerance_mm
                )

                glass_ok = (
                    check_glass_spec_match(
                        ex_glass,
                        pdf_glass
                    )
                )

                if (
                    dim_ok
                    and
                    glass_ok
                ):

                    matched_pdf_for_excel[i] = j

                    used_pdf_indices.add(j)

                    break

    # ======================================================
    # PASS 3
    #
    # DIMENSION MATCH ONLY
    #
    # Code + Size Match
    # ======================================================

    for i, ex in enumerate(
        ex_parsed
    ):

        if matched_pdf_for_excel[i] is not None:
            continue

        (
            ex_norm,
            _,
            ex_w,
            ex_h,
            _,
            _
        ) = ex

        for j, pdf in enumerate(
            pdf_parsed
        ):

            if j in used_pdf_indices:
                continue

            (
                pdf_norm,
                _,
                pdf_w,
                pdf_h,
                _,
                _
            ) = pdf

            if ex_norm == pdf_norm:

                dim_ok = (
                    abs(
                        ex_w - pdf_w
                    ) <= tolerance_mm
                    and
                    abs(
                        ex_h - pdf_h
                    ) <= tolerance_mm
                )

                if dim_ok:

                    matched_pdf_for_excel[i] = j

                    used_pdf_indices.add(j)

                    break

    # ======================================================
    # PASS 4
    #
    # ROTATED SIZE MATCH
    #
    # Width <-> Height inverted
    # ======================================================

    for i, ex in enumerate(
        ex_parsed
    ):

        if matched_pdf_for_excel[i] is not None:
            continue

        (
            ex_norm,
            _,
            ex_w,
            ex_h,
            _,
            _
        ) = ex

        for j, pdf in enumerate(
            pdf_parsed
        ):

            if j in used_pdf_indices:
                continue

            (
                pdf_norm,
                _,
                pdf_w,
                pdf_h,
                _,
                _
            ) = pdf

            if ex_norm == pdf_norm:

                rotated_dim_ok = (
                    abs(
                        ex_w - pdf_h
                    ) <= tolerance_mm
                    and
                    abs(
                        ex_h - pdf_w
                    ) <= tolerance_mm
                )

                if rotated_dim_ok:

                    matched_pdf_for_excel[i] = j

                    used_pdf_indices.add(j)

                    break

    # ======================================================
    # PASS 5
    #
    # WINDOW CODE REMAINING FALLBACK
    # ======================================================

    for i, ex in enumerate(
        ex_parsed
    ):

        if matched_pdf_for_excel[i] is not None:
            continue

        ex_norm = ex[0]

        for j, pdf in enumerate(
            pdf_parsed
        ):

            if j in used_pdf_indices:
                continue

            pdf_norm = pdf[0]

            if ex_norm == pdf_norm:

                matched_pdf_for_excel[i] = j

                used_pdf_indices.add(j)

                break

    # ======================================================
    # CONSTRUCT FINAL VERIFICATION REPORT
    # ======================================================

    results = []

    for i, ex in enumerate(
        ex_parsed
    ):

        (
            _,
            ex_code,
            ex_w,
            ex_h,
            ex_qty,
            ex_glass
        ) = ex

        j = matched_pdf_for_excel[i]

        # ==================================================
        # NOT FOUND
        # ==================================================

        if j is None:

            status = "❌ NOT FOUND IN PDF"

            remark = (
                "Window Code not present in PDF"
            )

            (
                pdf_code,
                pdf_w,
                pdf_h,
                pdf_qty,
                pdf_glass
            ) = (
                "-",
                "-",
                "-",
                "-",
                "-"
            )

        # ==================================================
        # FOUND
        # ==================================================

        else:

            (
                _,
                pdf_code,
                pdf_w,
                pdf_h,
                pdf_qty,
                pdf_glass
            ) = pdf_parsed[j]

            # ----------------------------------------------
            # DIMENSION CHECK
            # ----------------------------------------------

            dim_match = (
                (
                    abs(
                        ex_w - pdf_w
                    ) <= tolerance_mm
                    and
                    abs(
                        ex_h - pdf_h
                    ) <= tolerance_mm
                )
                or
                (
                    abs(
                        ex_w - pdf_h
                    ) <= tolerance_mm
                    and
                    abs(
                        ex_h - pdf_w
                    ) <= tolerance_mm
                )
            )

            # ----------------------------------------------
            # QTY CHECK
            # ----------------------------------------------

            qty_match = (
                ex_qty == pdf_qty
            )

            # ----------------------------------------------
            # GLASS CHECK
            # ----------------------------------------------

            glass_match = (
                check_glass_spec_match(
                    ex_glass,
                    pdf_glass
                )
            )

            # ----------------------------------------------
            # FINAL STATUS
            # ----------------------------------------------

            if (
                dim_match
                and
                qty_match
                and
                glass_match
            ):

                status = "✅ MATCHED"

                remark = (
                    "All parameters matched"
                )

            elif not dim_match:

                status = (
                    "⚠️ DIMENSION MISMATCH"
                )

                remark = (
                    f"Excel: {ex_w}x{ex_h} | "
                    f"PDF: {pdf_w}x{pdf_h}"
                )

            elif not qty_match:

                status = (
                    "⚠️ QTY MISMATCH"
                )

                remark = (
                    f"Excel Qty: {ex_qty} | "
                    f"PDF Qty: {pdf_qty}"
                )

            elif not glass_match:

                status = (
                    "⚠️ GLASS SPEC MISMATCH"
                )

                remark = (
                    f"Excel: '{ex_glass}' | "
                    f"PDF: '{pdf_glass}'"
                )

        # ==================================================
        # FINAL RESULT ROW
        # ==================================================

        results.append(
            {
                "Window Code (Excel)": ex_code,
                "Window Code (PDF)": pdf_code,
                "Excel Size": (
                    f"{ex_w} x {ex_h}"
                ),
                "PDF Size": (
                    f"{pdf_w} x {pdf_h}"
                    if pdf_w != "-"
                    else "-"
                ),
                "Excel Qty": ex_qty,
                "PDF Qty": pdf_qty,
                "Glass Spec (Excel)": ex_glass,
                "Glass Spec (PDF)": pdf_glass,
                "Verification Status": status,
                "Remarks": remark
            }
        )

    return pd.DataFrame(results)
```[cite: 13]

He repo madhlya `verifier.py` madhe save karun deploy kara — tyamule `11.52mm LAM.` vs `11.52 MM LAMINATED GLASS` match hoil ani `SyntaxError` pan yeṇār nāhī[cite: 13].
