# ETL Pipeline: Tóm tắt Độc tính MSDS → PIF Raw Materials

## Bối cảnh & Mục tiêu

Xây dựng Python script tự động hóa quy trình:
1. **Extract** text từ PDF MSDS (dạng text, dùng `pypdf`)
2. **Transform** bằng Mistral API: tóm tắt độc tính theo format mẫu tiếng Việt
3. **Load** kết quả vào [pif_raw_materials_final.xlsx](file:///d:/LuckyProject/ETL_MSDS/pif_raw_materials_final.xlsx) qua **5-step name matching**

---

## Phân tích Dữ liệu Hiện có

### Source: PDF MSDS files (3 mẫu)
| File | Pages | Product Name | Sections chính |
|------|-------|-------------|---------------|
| Genencare OSMS BA MSDS.pdf | 5 | GENENCARE™ OSMS BA (Betaine) | Sec 2: Hazards, Sec 11: Toxicology |
| BM-VB5_MSDS.pdf | 9 | BM-VB5 (Panthenol) | Sec 2, Sec 11 với LD50 data |
| SDS_Refind Glycerine.pdf | 7 | Refined Glycerine | Sec 2, Sec 11 với LD50, NOAEL data |

### Template Output: [SDS nguyên liệu.xlsx](file:///d:/LuckyProject/ETL_MSDS/SDS%20nguyên%20liệu.xlsx)
- **43 hóa chất**, mỗi hóa chất **2 dòng** liên tiếp:
  - Dòng 1: Tóm tắt từ MSDS (độc tính, kích ứng, ngưỡng an toàn)
  - Dòng 2: Tóm tắt từ COA (kim loại nặng, tạp chất)
- Cột: `STT | Tên thương mại | Nguyên liệu | SDS (Safety Datasheet)`

### Target: [pif_raw_materials_final.xlsx](file:///d:/LuckyProject/ETL_MSDS/pif_raw_materials_final.xlsx)
- **250 nguyên liệu**, cột: `Mã HC | Tên nguyên liệu | Chức năng | Tên kế toán`
- Cần **bổ sung cột**: `Tóm tắt độc tính MSDS`

### Name Matching Challenge (ví dụ)
| PDF Product Name | PIF Tên nguyên liệu | Độ khó |
|---|---|---|
| GENENCARE™ OSMS BA | Genencare OSMS BA | Ký tự đặc biệt ™ |
| BM-VB5 / Panthenol | D-PANTHENOL | Synonym + format khác |
| Refined Glycerine | Mascerol glycerin 99.7% USP | Brand name + suffix |

---

## Kiến trúc Pipeline

```mermaid
flowchart TD
    A["📁 Scan PDF files<br/>d:/LuckyProject/ETL_MSDS/*.pdf"] --> B["📄 pypdf Extract Text<br/>(per file)"]
    B --> C["🔍 Extract Product Name<br/>from Section 1"]
    B --> D["🤖 Mistral API<br/>Tóm tắt độc tính<br/>(per chemical, sequential)"]
    C --> E["🔗 5-Step Name Matching<br/>PDF name ↔ PIF name"]
    F["📊 PIF Excel<br/>250 materials"] --> E
    D --> G["📝 Merge Results"]
    E --> G
    G --> H["💾 Output Excel<br/>pif_raw_materials_final_sds.xlsx"]
    
    style D fill:#ff6b6b,color:#fff
    style E fill:#4ecdc4,color:#fff
```

---

## Thiết kế Chi tiết

### Step 1: PDF Text Extraction (`pypdf`)

```python
from pypdf import PdfReader

def extract_pdf_text(pdf_path: str) -> str:
    """Extract toàn bộ text từ PDF."""
    reader = PdfReader(pdf_path)
    return "\n".join(page.extract_text() for page in reader.pages)
```

- **[FACT]** `pypdf` 6.0.0 đã có sẵn, PDF dạng text → extract trực tiếp
- Không cần Mistral OCR

---

### Step 2: Mistral API - Tóm tắt Độc tính

#### SDK Import & Client
```python
from mistralai.client import Mistral

client = Mistral(api_key=MISTRAL_API_KEY)
```

- **[FACT]** SDK v2.4.5: `from mistralai.client import Mistral`
- Model: `mistral-large-latest` (tối ưu cost/quality cho summarization)

#### Prompt Engineering

Prompt sẽ được thiết kế theo format mẫu từ [SDS nguyên liệu.xlsx](file:///d:/LuckyProject/ETL_MSDS/SDS%20nguyên%20liệu.xlsx):

```
SYSTEM: Bạn là chuyên gia đánh giá an toàn mỹ phẩm. Phân tích tài liệu MSDS
và tóm tắt thông tin độc tính bằng tiếng Việt, theo format sau:

Đoạn 1 (Tóm tắt MSDS): Tập trung vào:
- Khả năng gây kích ứng da/mắt
- Độc tính cấp (LD50 nếu có)
- Khả năng gây đột biến gen, ung thư, ảnh hưởng sinh sản
- Ngưỡng nồng độ an toàn (nếu có)

Đoạn 2 (Tóm tắt COA): Tập trung vào:
- Hàm lượng kim loại nặng
- Tạp chất
- Kết luận an toàn cho người sử dụng

USER: Phân tích tài liệu MSDS sau đây cho sản phẩm: {product_name}
---
{extracted_text}
```

#### Rate Limiting & Error Handling
- Sequential processing (từng hóa chất một theo yêu cầu user)
- Retry với exponential backoff (max 3 lần)
- `time.sleep(1)` giữa mỗi request
- Logging chi tiết mỗi API call

> [!IMPORTANT]
> **Cost Estimate**: ~3 PDF files × ~5-7 pages/file × ~800 tokens/page = ~16,800 input tokens + ~500 output tokens/file
> Model `mistral-large-latest`: ~$0.002/1K input, ~$0.006/1K output → **[ESTIMATE] ~$0.05 cho 3 files**
> Scale 250 files: **[ESTIMATE] ~$4-5**

---

### Step 3: 5-Step Name Matching Pipeline

Matching tên hóa chất từ PDF với `Tên nguyên liệu` trong PIF, cascade từ chính xác → mờ:

#### Bước 1: Exact Match (case-insensitive + strip)
```python
normalize = lambda s: s.strip().lower()
if normalize(pdf_name) == normalize(pif_name): → MATCH
```

#### Bước 2: Cleaned Match (loại bỏ ký tự đặc biệt)
```python
import re
clean = lambda s: re.sub(r'[®™©°\-\s]+', ' ', s).strip().lower()
# "GENENCARE™ OSMS BA" → "genencare osms ba"
# "Euperlan® PCO"      → "euperlan pco"
```

#### Bước 3: Token-Set Match (so sánh tập token)
```python
tokenize = lambda s: set(clean(s).split())
# "Mascerol glycerin 99.7% USP" → {"mascerol","glycerin","99.7%","usp"}
# "Glycerine"                   → {"glycerine"}
# Overlap ratio = |A ∩ B| / min(|A|, |B|) >= 0.5
```

#### Bước 4: Fuzzy Match (`difflib.SequenceMatcher`)
```python
from difflib import SequenceMatcher
ratio = SequenceMatcher(None, clean(pdf_name), clean(pif_name)).ratio()
if ratio >= 0.70: → MATCH  # threshold 70%
```

#### Bước 5: Mistral AI Semantic Match (fallback)
```python
# Gửi prompt cho Mistral: "Tên A có phải cùng hóa chất với tên B không?"
# Dùng cho trường hợp: "BM-VB5/Panthenol" ↔ "D-PANTHENOL"
# Batch tất cả unmatched names trong 1 API call
```

```mermaid
flowchart LR
    A["PDF Name"] --> B{"Bước 1<br/>Exact?"}
    B -->|✅| M["MATCHED"]
    B -->|❌| C{"Bước 2<br/>Cleaned?"}
    C -->|✅| M
    C -->|❌| D{"Bước 3<br/>Token-Set?"}
    D -->|✅| M
    D -->|❌| E{"Bước 4<br/>Fuzzy≥70%?"}
    E -->|✅| M
    E -->|❌| F{"Bước 5<br/>Mistral AI?"}
    F -->|✅| M
    F -->|❌| U["⚠️ UNMATCHED<br/>Manual review"]
    
    style M fill:#2ecc71,color:#fff
    style U fill:#e74c3c,color:#fff
```

---

## User Review Required

> [!IMPORTANT]
> **Output file**: Ghi vào file MỚI `pif_raw_materials_final_sds.xlsx` hay **ghi đè** vào file gốc `pif_raw_materials_final.xlsx`?

> [!IMPORTANT]
> **Cột output**: Thêm **1 cột** `Tóm tắt độc tính MSDS` (ghép 2 đoạn) hay **2 cột** riêng biệt (`Tóm tắt MSDS` + `Tóm tắt COA`) giống format SDS nguyên liệu.xlsx?

> [!WARNING]
> **API Key**: Script sẽ đọc `MISTRAL_API_KEY` từ biến môi trường. User cần set trước khi chạy:
> ```powershell
> $env:MISTRAL_API_KEY = "your-key-here"
> ```

## Open Questions

1. **Thư mục PDF**: Hiện có 3 file PDF mẫu. Có thêm PDF khác cần xử lý không, hay chỉ 3 file này?
2. **Tên hóa chất từ PDF**: Extract tự động từ Section 1 (Product Name) hay user cung cấp mapping thủ công?
3. **Unmatched chemicals**: Nếu 5 bước matching vẫn không tìm được match → bỏ qua hay thêm dòng mới vào output?
4. **Model Mistral**: Dùng `mistral-large-latest` hay model khác (e.g., `mistral-small-latest` tiết kiệm hơn)?

---

## Proposed Changes

### [NEW] [msds_etl.py](file:///d:/LuckyProject/ETL_MSDS/msds_etl.py)

Script chính với các module:

| Module | Chức năng |
|--------|----------|
| `PdfExtractor` | Extract text từ PDF bằng `pypdf` |
| `MistralSummarizer` | Gọi Mistral API tóm tắt độc tính (sequential, per chemical) |
| `NameMatcher` | 5-step matching pipeline |
| `ExcelWriter` | Đọc PIF Excel, merge kết quả, ghi output |
| `main()` | Orchestrator: scan → extract → summarize → match → write |

**Dependencies cần cài thêm**: Không (chỉ dùng `pypdf`, `openpyxl`, `mistralai`, `difflib` - tất cả đã có)

### [MODIFY] [pif_raw_materials_final.xlsx](file:///d:/LuckyProject/ETL_MSDS/pif_raw_materials_final.xlsx)

Bổ sung cột `Tóm tắt độc tính MSDS` (hoặc tạo file mới tùy quyết định user)

---

## Verification Plan

### Automated Tests
1. Chạy script với 3 PDF mẫu → kiểm tra output Excel
2. Verify name matching: 3 PDF names phải match đúng PIF entries
3. Verify Mistral output: so sánh format với [SDS nguyên liệu.xlsx](file:///d:/LuckyProject/ETL_MSDS/SDS%20nguyên%20liệu.xlsx)

### Manual Verification
- User review output Excel: kiểm tra nội dung tóm tắt có chính xác không
- User review unmatched chemicals list
