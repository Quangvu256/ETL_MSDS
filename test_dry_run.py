# -*- coding: utf-8 -*-
"""Dry-run test: extract PDFs + name matching (no API calls)."""
import sys
sys.path.insert(0, ".")
from msds_etl import PdfExtractor, ExcelWriter, NameMatcher
from pathlib import Path

# Test PDF extraction
ext = PdfExtractor()
results = ext.process_pdfs(Path("."))
print(f"Extracted {len(results)} PDFs")
for r in results:
    syns = getattr(r, "_synonyms", [])
    print(f"  {Path(r.pdf_path).name}: product='{r.product_name}', synonyms={syns}")

# Test PIF loading
materials = ExcelWriter.load_pif(Path("pif_raw_materials_final.xlsx"))
print(f"\nLoaded {len(materials)} PIF materials")

# Test name matching (steps 1-4 only, no API)
matcher = NameMatcher(mistral_client=None)
results = matcher.match_all(results, materials)
print("\n=== MATCHING RESULTS ===")
for r in results:
    status = "MATCHED" if r.matched_pif_name else "UNMATCHED"
    print(f"  {status}: '{r.product_name}' -> '{r.matched_pif_name or '???'}' (step={r.match_step}, score={r.match_score:.2f})")
