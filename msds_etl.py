# -*- coding: utf-8 -*-
"""
MSDS Toxicity Summary ETL Pipeline
===================================
Extract text from MSDS PDFs → Summarize toxicity via Mistral API
→ 5-step name matching → Write to PIF Excel

Usage:
    $env:MISTRAL_API_KEY = "your-key"
    python msds_etl.py

Author: ETL Pipeline
Date: 2026-05-21
"""

import os
import re
import sys
import json
import time
import glob
import logging
from pathlib import Path
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Optional

from pypdf import PdfReader
from openpyxl import load_workbook
from mistralai.client import Mistral

# ─────────────────────────────────────────────
# Config
# ─────────────────────────────────────────────
WORK_DIR = Path(__file__).parent
PDF_DIR = WORK_DIR  # PDFs in same directory
PIF_INPUT = WORK_DIR / "pif_raw_materials_final.xlsx"
PIF_OUTPUT = WORK_DIR / "pif_raw_materials_final_sds.xlsx"
SDS_TEMPLATE = WORK_DIR / "SDS nguyên liệu.xlsx"

MISTRAL_MODEL = "mistral-large-latest"
MISTRAL_MAX_RETRIES = 3
MISTRAL_RETRY_DELAY = 2  # seconds
MISTRAL_DELAY_BETWEEN = 1  # seconds between API calls

FUZZY_THRESHOLD = 0.70  # Step 4 threshold
TOKEN_OVERLAP_THRESHOLD = 0.5  # Step 3 threshold

# ─────────────────────────────────────────────
# Logging
# ─────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(WORK_DIR / "msds_etl.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────
# Data Classes
# ─────────────────────────────────────────────
@dataclass
class MsdsResult:
    """Kết quả xử lý 1 file PDF MSDS."""
    pdf_path: str
    product_name: str  # tên sản phẩm extract từ PDF
    full_text: str  # toàn bộ text PDF
    toxicity_summary: str = ""  # tóm tắt từ Mistral
    matched_pif_name: str = ""  # tên match trong PIF
    match_step: int = 0  # bước match thành công (1-5)
    match_score: float = 0.0


@dataclass
class PifMaterial:
    """1 dòng trong PIF Excel."""
    row_idx: int  # row index in Excel (1-based)
    ma_hc: str
    ten_nguyen_lieu: str
    chuc_nang: str
    ten_ke_toan: str


# ═════════════════════════════════════════════
# Module 1: PDF Text Extraction
# ═════════════════════════════════════════════
class PdfExtractor:
    """Extract text từ PDF dạng text bằng pypdf."""

    @staticmethod
    def extract_text(pdf_path: str) -> str:
        """Extract toàn bộ text từ PDF."""
        reader = PdfReader(pdf_path)
        pages = []
        for i, page in enumerate(reader.pages):
            text = page.extract_text() or ""
            pages.append(f"--- PAGE {i+1} ---\n{text}")
        return "\n".join(pages)

    @staticmethod
    def extract_product_name(full_text: str) -> str:
        """
        Extract tên sản phẩm từ Section 1 của MSDS.
        Heuristic: tìm 'Product Name', 'Trade name', hoặc dòng đầu tiên chứa
        tên sản phẩm sau header SAFETY DATA SHEET.
        """
        # Pattern 1: "Product Name<value>" hoặc "Trade name: <value>"
        patterns = [
            r"(?:Product\s*Name|Trade\s*name)[:\s]*([^\n]+)",
            r"(?:Product\s*identifier)[:\s]*([^\n]+)",
        ]
        for pat in patterns:
            m = re.search(pat, full_text, re.IGNORECASE)
            if m:
                name = m.group(1).strip()
                # Clean up trailing noise
                name = re.split(r"(?:Material\s*no|CAS|Other\s*name|Synonym)", name, flags=re.IGNORECASE)[0]
                return name.strip()

        # Fallback: lấy từ filename
        return ""

    @staticmethod
    def extract_synonyms(full_text: str) -> list[str]:
        """Extract synonyms/other names từ Section 1."""
        # Keywords that indicate noise (not a real synonym)
        NOISE_KEYWORDS = {
            "section", "cas", "osha", "acgih", "regulation", "hazard",
            "emergency", "telephone", "email", "address", "company",
            "distribution", "precaution", "irritation", "ingestion",
            "inhalation", "contact", "breathing", "dust",
        }

        def is_valid_synonym(s: str) -> bool:
            s = s.strip()
            if not s or len(s) <= 2 or len(s) > 50:
                return False
            # Reject if contains MSDS section noise keywords
            lower = s.lower()
            return not any(kw in lower for kw in NOISE_KEYWORDS)

        synonyms = []
        patterns = [
            r"(?:Synonyms?|Other\s*names?\s*/?\s*Synonyms?)[:\s]*([^\n]+)",
            r"(?:Other\s*means\s*of\s*identification)[:\s]*(?:CAS\s*No\.?:?\s*[\d\-]+\s*)?([^\n]*)",
        ]
        for pat in patterns:
            m = re.search(pat, full_text, re.IGNORECASE)
            if m:
                raw = m.group(1).strip()
                # Truncate at first MSDS section marker
                raw = re.split(
                    r"(?:Recommended\s*Use|Section\s*\d|CAS[\s\-]No|OSHA|ACGIH)",
                    raw, flags=re.IGNORECASE
                )[0]
                parts = re.split(r"[;,.]", raw)
                synonyms.extend(p.strip() for p in parts if is_valid_synonym(p))

        # Also extract CAS-based chemical name
        cas_pat = r"(?:Chemical\s*Name)[:\s]*([^\n]+)"
        m = re.search(cas_pat, full_text, re.IGNORECASE)
        if m:
            name = m.group(1).strip()
            if is_valid_synonym(name):
                synonyms.append(name)

        return synonyms

    def process_pdfs(self, pdf_dir: Path) -> list[MsdsResult]:
        """Scan và xử lý tất cả PDF trong thư mục."""
        pdf_files = sorted(glob.glob(str(pdf_dir / "*.pdf")))
        results = []

        log.info(f"Tìm thấy {len(pdf_files)} PDF files")

        for pdf_path in pdf_files:
            fname = Path(pdf_path).name
            log.info(f"Extracting: {fname}")

            try:
                full_text = self.extract_text(pdf_path)
                product_name = self.extract_product_name(full_text)
                synonyms = self.extract_synonyms(full_text)

                if not product_name:
                    # Fallback: dùng filename (bỏ _MSDS.pdf, _SDS.pdf etc.)
                    product_name = re.sub(
                        r"[\s_]*(MSDS|SDS|Safety\s*Data\s*Sheet).*$", "",
                        Path(pdf_path).stem, flags=re.IGNORECASE
                    ).strip()

                log.info(f"  Product: {product_name}")
                if synonyms:
                    log.info(f"  Synonyms: {synonyms}")

                result = MsdsResult(
                    pdf_path=pdf_path,
                    product_name=product_name,
                    full_text=full_text,
                )
                # Store synonyms as attribute for matching
                result._synonyms = synonyms
                results.append(result)

            except Exception as e:
                log.error(f"  FAILED: {e}")

        return results


# ═════════════════════════════════════════════
# Module 2: Mistral API Summarizer
# ═════════════════════════════════════════════
class MistralSummarizer:
    """Gọi Mistral API tóm tắt độc tính từ MSDS text."""

    SYSTEM_PROMPT = """Bạn là chuyên gia đánh giá an toàn mỹ phẩm. Phân tích tài liệu MSDS được cung cấp và viết tóm tắt thông tin độc tính bằng tiếng Việt.

Viết chính xác 2 đoạn, ngăn cách bằng dòng trống:

**Đoạn 1 - Tóm tắt MSDS:** Bắt đầu bằng "Theo tài liệu MSDS, ". Tập trung vào:
- Khả năng gây kích ứng da, mắt, đường hô hấp
- Độc tính cấp tính (LD50 nếu có trong tài liệu)
- Khả năng gây đột biến gen (mutagenicity)
- Khả năng gây ung thư (carcinogenicity) 
- Ảnh hưởng đến khả năng sinh sản (reproductive toxicity)
- Ngưỡng nồng độ an toàn khi sử dụng trong mỹ phẩm (nếu có)
- Đánh giá PBT (Persistent, Bioaccumulative, Toxic)

**Đoạn 2 - Tóm tắt COA:** Bắt đầu bằng "Theo tài liệu COA và kết quả kiểm tra chất lượng, ". Tập trung vào:
- Hàm lượng kim loại nặng
- Hàm lượng tạp chất
- Kết luận về mức độ an toàn cho người sử dụng

Giữ mỗi đoạn ngắn gọn 2-4 câu. Chỉ nêu thông tin có trong tài liệu, không bịa thêm."""

    def __init__(self, api_key: str):
        self.client = Mistral(api_key=api_key)
        self.model = MISTRAL_MODEL

    def summarize(self, product_name: str, msds_text: str) -> str:
        """
        Gọi Mistral API tóm tắt độc tính cho 1 hóa chất.
        Returns: chuỗi tóm tắt 2 đoạn.
        """
        user_msg = (
            f"Phân tích tài liệu MSDS sau đây cho sản phẩm: {product_name}\n"
            f"---\n{msds_text[:12000]}"  # Limit ~12K chars to stay within token budget
        )

        for attempt in range(1, MISTRAL_MAX_RETRIES + 1):
            try:
                log.info(f"  Mistral API call (attempt {attempt}) for: {product_name}")

                response = self.client.chat.complete(
                    model=self.model,
                    messages=[
                        {"role": "system", "content": self.SYSTEM_PROMPT},
                        {"role": "user", "content": user_msg},
                    ],
                    temperature=0.3,  # Low temp for factual output
                    max_tokens=1000,
                )

                result = response.choices[0].message.content.strip()
                log.info(f"  ✓ Got summary ({len(result)} chars)")
                return result

            except Exception as e:
                log.warning(f"  Attempt {attempt} failed: {e}")
                if attempt < MISTRAL_MAX_RETRIES:
                    wait = MISTRAL_RETRY_DELAY * attempt
                    log.info(f"  Retrying in {wait}s...")
                    time.sleep(wait)
                else:
                    log.error(f"  ✗ All retries exhausted for {product_name}")
                    return f"[ERROR] Không thể tóm tắt: {e}"

        return "[ERROR] Unknown failure"

    def process_results(self, results: list[MsdsResult]) -> list[MsdsResult]:
        """Tóm tắt độc tính cho từng hóa chất (sequential)."""
        for i, r in enumerate(results):
            log.info(f"[{i+1}/{len(results)}] Summarizing: {r.product_name}")
            r.toxicity_summary = self.summarize(r.product_name, r.full_text)

            # Rate limiting giữa các API calls
            if i < len(results) - 1:
                time.sleep(MISTRAL_DELAY_BETWEEN)

        return results


# ═════════════════════════════════════════════
# Module 3: 5-Step Name Matcher
# ═════════════════════════════════════════════
class NameMatcher:
    """
    5-step cascade name matching:
    1. Exact match (case-insensitive)
    2. Cleaned match (remove ®™ và normalize)
    3. Token-set match (so sánh tập từ)
    4. Fuzzy match (SequenceMatcher)
    5. Mistral AI semantic match (fallback)
    """

    def __init__(self, mistral_client: Optional[MistralSummarizer] = None):
        self.mistral = mistral_client

    @staticmethod
    def _normalize(s: str) -> str:
        """Basic normalize: lowercase + strip."""
        return s.strip().lower() if s else ""

    @staticmethod
    def _clean(s: str) -> str:
        """
        Clean: bỏ ®™©, normalize whitespace/hyphens,
        bỏ suffix phổ biến (MSDS, SDS, etc.)
        """
        if not s:
            return ""
        s = re.sub(r"[®™©°]", "", s)
        s = re.sub(r"[\-_]+", " ", s)
        s = re.sub(r"\s+", " ", s)
        # Remove common MSDS suffixes
        s = re.sub(r"\b(msds|sds|safety\s*data\s*sheet)\b", "", s, flags=re.IGNORECASE)
        return s.strip().lower()

    @staticmethod
    def _tokenize(s: str) -> set[str]:
        """Tokenize thành set các từ."""
        cleaned = NameMatcher._clean(s)
        return set(cleaned.split()) if cleaned else set()

    def _step1_exact(self, name_a: str, name_b: str) -> float:
        """Bước 1: Exact match (case-insensitive)."""
        if self._normalize(name_a) == self._normalize(name_b):
            return 1.0
        return 0.0

    def _step2_cleaned(self, name_a: str, name_b: str) -> float:
        """Bước 2: Cleaned match."""
        if self._clean(name_a) == self._clean(name_b):
            return 1.0
        return 0.0

    def _step3_token_set(self, name_a: str, name_b: str) -> float:
        """
        Bước 3: Token-set overlap.
        Overlap ratio = |A ∩ B| / min(|A|, |B|)
        """
        tokens_a = self._tokenize(name_a)
        tokens_b = self._tokenize(name_b)
        if not tokens_a or not tokens_b:
            return 0.0
        intersection = tokens_a & tokens_b
        return len(intersection) / min(len(tokens_a), len(tokens_b))

    def _step4_fuzzy(self, name_a: str, name_b: str) -> float:
        """Bước 4: Fuzzy match bằng SequenceMatcher."""
        ca = self._clean(name_a)
        cb = self._clean(name_b)
        if not ca or not cb:
            return 0.0
        return SequenceMatcher(None, ca, cb).ratio()

    def _step5_mistral_batch(
        self, unmatched: list[MsdsResult], pif_names: list[str]
    ) -> dict[str, tuple[str, float]]:
        """
        Bước 5: Mistral AI semantic match.
        Gửi batch tất cả unmatched names trong 1 API call.
        Returns: {pdf_name: (matched_pif_name, score)}
        """
        if not self.mistral or not unmatched:
            return {}

        unmatched_names = []
        for r in unmatched:
            names = [r.product_name]
            if hasattr(r, "_synonyms"):
                names.extend(r._synonyms)
            unmatched_names.append({
                "pdf_file": Path(r.pdf_path).name,
                "names": names,
            })

        prompt = f"""Bạn là chuyên gia hóa chất mỹ phẩm. Hãy match tên hóa chất từ file PDF MSDS với danh sách nguyên liệu trong hệ thống.

Danh sách cần match:
{json.dumps(unmatched_names, ensure_ascii=False, indent=2)}

Danh sách nguyên liệu trong hệ thống (PIF):
{json.dumps(pif_names[:50], ensure_ascii=False)}

Với mỗi hóa chất từ PDF, tìm tên CHÍNH XÁC tương ứng trong PIF.
Trả lời dạng JSON array:
[{{"pdf_name": "...", "pif_match": "..." hoặc null nếu không tìm thấy, "confidence": 0.0-1.0}}]

Chỉ trả JSON, không giải thích."""

        try:
            response = self.mistral.client.chat.complete(
                model=MISTRAL_MODEL,
                messages=[{"role": "user", "content": prompt}],
                temperature=0.1,
                max_tokens=2000,
            )
            raw = response.choices[0].message.content.strip()
            # Parse JSON from response
            json_match = re.search(r"\[.*\]", raw, re.DOTALL)
            if json_match:
                matches = json.loads(json_match.group())
                result = {}
                for m in matches:
                    if m.get("pif_match") and m.get("confidence", 0) > 0.5:
                        result[m["pdf_name"]] = (m["pif_match"], m["confidence"])
                return result
        except Exception as e:
            log.warning(f"Step 5 Mistral matching failed: {e}")

        return {}

    def match_all(
        self, results: list[MsdsResult], pif_materials: list[PifMaterial]
    ) -> list[MsdsResult]:
        """
        Chạy 5-step matching cho tất cả MSDS results.
        """
        # Build lookup: tất cả tên PIF để so sánh
        pif_names = [m.ten_nguyen_lieu for m in pif_materials]
        pif_accounting = [m.ten_ke_toan for m in pif_materials if m.ten_ke_toan]

        # Tạo map nhanh: cleaned_name → PifMaterial
        pif_lookup = {}
        for m in pif_materials:
            pif_lookup[self._normalize(m.ten_nguyen_lieu)] = m
            if m.ten_ke_toan:
                pif_lookup[self._normalize(m.ten_ke_toan)] = m

        unmatched = []

        for r in results:
            # Tập hợp tất cả tên cần thử match
            candidate_names = [r.product_name]
            if hasattr(r, "_synonyms"):
                candidate_names.extend(r._synonyms)

            best_match = None
            best_score = 0.0
            best_step = 0

            for cand_name in candidate_names:
                if not cand_name:
                    continue

                for pif_m in pif_materials:
                    # So sánh với cả tên nguyên liệu và tên kế toán
                    for pif_name in [pif_m.ten_nguyen_lieu, pif_m.ten_ke_toan]:
                        if not pif_name:
                            continue

                        # Step 1: Exact
                        score = self._step1_exact(cand_name, pif_name)
                        if score > best_score:
                            best_match, best_score, best_step = pif_m, score, 1
                            if score == 1.0:
                                break

                        # Step 2: Cleaned
                        score = self._step2_cleaned(cand_name, pif_name)
                        if score > best_score:
                            best_match, best_score, best_step = pif_m, score, 2

                        # Step 3: Token-set
                        score = self._step3_token_set(cand_name, pif_name)
                        if score >= TOKEN_OVERLAP_THRESHOLD and score > best_score:
                            best_match, best_score, best_step = pif_m, score, 3

                        # Step 4: Fuzzy
                        score = self._step4_fuzzy(cand_name, pif_name)
                        if score >= FUZZY_THRESHOLD and score > best_score:
                            best_match, best_score, best_step = pif_m, score, 4

                    if best_score == 1.0:
                        break
                if best_score == 1.0:
                    break

            if best_match and best_score >= FUZZY_THRESHOLD:
                r.matched_pif_name = best_match.ten_nguyen_lieu
                r.match_step = best_step
                r.match_score = best_score
                log.info(
                    f"  MATCHED: '{r.product_name}' → '{r.matched_pif_name}' "
                    f"(step={r.match_step}, score={r.match_score:.2f})"
                )
            else:
                unmatched.append(r)
                log.warning(f"  UNMATCHED (steps 1-4): '{r.product_name}' (best={best_score:.2f})")

        # Step 5: Mistral AI semantic match for remaining
        if unmatched:
            log.info(f"Step 5: Mistral semantic matching for {len(unmatched)} unmatched...")
            ai_matches = self._step5_mistral_batch(unmatched, pif_names)

            still_unmatched = []
            for r in unmatched:
                if r.product_name in ai_matches:
                    pif_name, confidence = ai_matches[r.product_name]
                    # Verify pif_name exists
                    matched_pif = pif_lookup.get(self._normalize(pif_name))
                    if matched_pif:
                        r.matched_pif_name = matched_pif.ten_nguyen_lieu
                        r.match_step = 5
                        r.match_score = confidence
                        log.info(
                            f"  AI MATCHED: '{r.product_name}' → '{r.matched_pif_name}' "
                            f"(confidence={confidence:.2f})"
                        )
                    else:
                        still_unmatched.append(r)
                else:
                    still_unmatched.append(r)

            if still_unmatched:
                log.warning(
                    f"⚠️ {len(still_unmatched)} chemicals could not be matched: "
                    + ", ".join(f"'{r.product_name}'" for r in still_unmatched)
                )

        return results


# ═════════════════════════════════════════════
# Module 4: Excel Writer
# ═════════════════════════════════════════════
class ExcelWriter:
    """Đọc PIF Excel, merge kết quả, ghi output."""

    @staticmethod
    def load_pif(path: Path) -> list[PifMaterial]:
        """Load danh sách nguyên liệu từ PIF Excel."""
        wb = load_workbook(path)
        ws = wb.active
        materials = []

        for row_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
            ma_hc = str(row[0].value or "")
            ten_nl = str(row[1].value or "").strip()
            chuc_nang = str(row[2].value or "")
            ten_kt = str(row[3].value or "").strip() if row[3].value else ""

            if ten_nl:
                materials.append(PifMaterial(
                    row_idx=row_idx,
                    ma_hc=ma_hc,
                    ten_nguyen_lieu=ten_nl,
                    chuc_nang=chuc_nang,
                    ten_ke_toan=ten_kt,
                ))

        log.info(f"Loaded {len(materials)} materials from PIF")
        return materials

    @staticmethod
    def write_output(
        pif_path: Path,
        output_path: Path,
        materials: list[PifMaterial],
        results: list[MsdsResult],
    ):
        """
        Copy PIF Excel → thêm cột 'Tóm tắt độc tính MSDS' → save.
        """
        import shutil
        shutil.copy2(pif_path, output_path)

        wb = load_workbook(output_path)
        ws = wb.active

        # Thêm header cột E (col 5)
        sds_col = 5
        ws.cell(row=1, column=sds_col, value="Tóm tắt độc tính MSDS")

        # Build lookup: tên nguyên liệu (normalized) → toxicity summary
        summary_map = {}
        for r in results:
            if r.matched_pif_name and r.toxicity_summary:
                key = r.matched_pif_name.strip().lower()
                summary_map[key] = r.toxicity_summary

        matched_count = 0
        for m in materials:
            key = m.ten_nguyen_lieu.strip().lower()
            if key in summary_map:
                ws.cell(row=m.row_idx, column=sds_col, value=summary_map[key])
                matched_count += 1

        # Auto-fit column width (approximate)
        ws.column_dimensions["E"].width = 80

        # Style: wrap text for SDS column
        from openpyxl.styles import Alignment
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=sds_col, max_col=sds_col):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")

        wb.save(output_path)
        log.info(f"✓ Output saved: {output_path}")
        log.info(f"  {matched_count}/{len(materials)} materials have SDS summaries")


# ═════════════════════════════════════════════
# Main Orchestrator
# ═════════════════════════════════════════════
def main():
    log.info("=" * 60)
    log.info("MSDS Toxicity Summary ETL Pipeline")
    log.info("=" * 60)

    # ── Check API key ──
    api_key = os.environ.get("MISTRAL_API_KEY", "")
    if not api_key:
        log.error("❌ MISTRAL_API_KEY not set!")
        log.error("   Run: $env:MISTRAL_API_KEY = 'your-key-here'")
        sys.exit(1)

    # ── Step 1: Extract PDF text ──
    log.info("\n▶ Step 1: Extracting text from PDFs...")
    extractor = PdfExtractor()
    results = extractor.process_pdfs(PDF_DIR)
    if not results:
        log.error("❌ No PDF files found!")
        sys.exit(1)

    # ── Step 2: Mistral API summarize (sequential, per chemical) ──
    log.info("\n▶ Step 2: Summarizing toxicity via Mistral API...")
    summarizer = MistralSummarizer(api_key)
    results = summarizer.process_results(results)

    # ── Step 3: Load PIF materials ──
    log.info("\n▶ Step 3: Loading PIF materials...")
    materials = ExcelWriter.load_pif(PIF_INPUT)

    # ── Step 4: 5-step name matching ──
    log.info("\n▶ Step 4: Running 5-step name matching...")
    matcher = NameMatcher(mistral_client=summarizer)
    results = matcher.match_all(results, materials)

    # ── Step 5: Write output ──
    log.info("\n▶ Step 5: Writing output Excel...")
    ExcelWriter.write_output(PIF_INPUT, PIF_OUTPUT, materials, results)

    # ── Summary ──
    log.info("\n" + "=" * 60)
    log.info("PIPELINE COMPLETE")
    log.info("=" * 60)
    for r in results:
        status = "✓" if r.matched_pif_name else "✗"
        log.info(
            f"  {status} {Path(r.pdf_path).name}: "
            f"'{r.product_name}' → '{r.matched_pif_name or 'UNMATCHED'}' "
            f"(step={r.match_step}, score={r.match_score:.2f})"
        )
    log.info(f"\nOutput: {PIF_OUTPUT}")


if __name__ == "__main__":
    main()
