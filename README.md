# MSDS ETL Analyzer

Web app va pipeline ETL de trich xuat thong tin tu PDF MSDS, tom tat doc tinh bang Mistral API, match ten nguyen lieu voi file PIF Excel, sau do ghi ket qua ra file Excel moi.

## State Map

- `[FACT]` Entry point web app: `app.py`
- `[FACT]` Core ETL logic: `msds_etl.py`
- `[FACT]` Dry-run khong goi API: `test_dry_run.py`
- `[FACT]` PIF mac dinh: `pif_raw_materials_final.xlsx`
- `[FACT]` Thu muc upload/output runtime: `uploads/`, `outputs/`
- `[ASSUMPTION]` PDF MSDS la dang text PDF, co the doc bang `pypdf`
- `[UNKNOWN]` Chat luong match phu thuoc ten san pham trong PDF va ten nguyen lieu trong PIF

## Tinh nang

- Upload toi da 10 file PDF MSDS tren giao dien web.
- Nhap Mistral API key truc tiep tren UI cho moi lan xu ly.
- Extract text tu PDF bang `pypdf`.
- Tom tat doc tinh MSDS bang model `mistral-large-latest`.
- Match ten san pham PDF voi PIF bang pipeline nhieu buoc:
  - exact match
  - cleaned match
  - token overlap
  - fuzzy match
  - AI-assisted match neu can
- Ghi cot tom tat MSDS vao file Excel ket qua.
- Dry-run de test PDF extraction va name matching ma khong ton API cost.

## Cau truc file

```text
ETL_MSDS/
+-- app.py                         # Flask web app
+-- msds_etl.py                    # ETL pipeline: PDF -> Mistral -> match -> Excel
+-- test_dry_run.py                # Test extraction/matching, khong goi API
+-- implementation_plan.md         # Ghi chu thiet ke pipeline
+-- pif_raw_materials_final.xlsx   # PIF input mac dinh
+-- uploads/                       # File upload theo job
+-- outputs/                       # Excel ket qua
```

## Yeu cau moi truong

- Windows + PowerShell
- Python 3.11+
- Mistral API key

Package Python can co:

```powershell
pip install -r requirements.txt
```

Neu can dong goi `.exe` sau nay:

```powershell
pip install pyinstaller
```

## Dung Ban `.exe` Tu GitHub Release

Day la cach khuyen nghi cho nguoi dung chi muon chay ung dung, khong can cai Python hoac build source code.

1. Mo trang release:

```text
https://github.com/Quangvu256/ETL_MSDS/releases
```

2. Chon release moi nhat, tai file build `.zip` hoac artifact co chua `MSDS_ETL_App.exe`.
3. Giai nen file vua tai ve vao mot thu muc rieng, vi du:

```text
C:\Tools\MSDS_ETL_App
```

4. Chay file:

```text
MSDS_ETL_App.exe
```

5. Sau khi app khoi dong, mo trinh duyet va truy cap:

```text
http://127.0.0.1:5000
```

Quy trinh su dung:

1. Nhap Mistral API key tren giao dien web.
2. Chon 1-10 file PDF MSDS.
3. Tuy chon upload file PIF Excel rieng, neu khong app dung file PIF mac dinh di kem ban release.
4. Bam phan tich.
5. Tai file Excel ket qua o man hinh result.

Luu y khi chay `.exe`:

- Khong can cai Python neu dung ban `.exe` da build san.
- Khong doi ten/xoa cac file va thu muc di kem trong ban release.
- `uploads/` va `outputs/` se duoc tao hoac su dung trong thu muc chay app.
- Neu Windows Defender/SmartScreen hien canh bao voi file tai tu internet, chon `More info` -> `Run anyway` neu ban tin tuong release cua repo nay.
- Khong chia se Mistral API key, file MSDS/PIF noi bo, hoac file output neu chua kiem tra quyen du lieu.

## Chay Web App

Tu thu muc project:

```powershell
cd D:\LuckyProject\ETL_MSDS
python app.py
```

Mo trinh duyet:

```text
http://127.0.0.1:5000
```

Quy trinh tren UI:

1. Nhap Mistral API key.
2. Chon 1-10 file PDF MSDS.
3. Tuy chon upload PIF Excel rieng, neu khong app dung `pif_raw_materials_final.xlsx`.
4. Bam phan tich.
5. Tai file Excel ket qua trong man hinh result.

## Chay Dry-Run Khong Ton API

Dry-run dung de kiem tra PDF co extract duoc text va ten co match duoc voi PIF hay khong.

```powershell
python test_dry_run.py
```

Dry-run se:

- scan PDF trong thu muc hien tai
- extract product name
- load `pif_raw_materials_final.xlsx`
- chay name matching khong goi Mistral API

## Chay CLI Pipeline

`msds_etl.py` co the chay nhu pipeline CLI. Can set API key qua environment variable:

```powershell
$env:MISTRAL_API_KEY = "your-api-key"
python msds_etl.py
```

Output mac dinh:

```text
pif_raw_materials_final_sds.xlsx
```

## Input / Output

Input:

- PDF MSDS: file `.pdf`
- PIF Excel: file `.xlsx` voi cac cot:
  - `Ma HC`
  - `Ten nguyen lieu`
  - `Chuc nang`
  - `Ten ke toan`

Output:

- Excel moi co them cot tom tat doc tinh MSDS.
- File output tu web app nam trong `outputs/`.

## Luu Y Bao Mat Va Du Lieu

- Khong commit `.env` hoac API key len git.
- Khong dung PII that trong training/test data.
- Neu tao data test, gan nhan `[SYNTHETIC]`.
- MSDS/PIF co the la tai lieu noi bo, can kiem tra quyen chia se truoc khi upload vao API ben thu ba.
- Can kiem tra bias/leakage khi dung ket qua LLM cho danh gia an toan hoac bao cao chinh thuc.

## Dong Goi `.exe`

Lenh build de tiep tuc sau khi README on dinh:

```powershell
python -m PyInstaller --clean --noconfirm --onedir --name MSDS_ETL_App --add-data "pif_raw_materials_final.xlsx;." app.py
```

File chay du kien:

```text
dist/MSDS_ETL_App/MSDS_ETL_App.exe
```

Ghi chu:

- Khong dong goi `.env` vao `.exe`.
- `uploads/` va `outputs/` nen nam canh file `.exe` khi chay ban build.
- Build dang folder `--onedir` thuong de debug hon `--onefile`.
- Ban build hien tai da duoc smoke test voi `PORT=5055` va tra ve HTTP 200.

## Troubleshooting

Neu PowerShell bao khong tim thay Python:

```powershell
python --version
```

Neu thieu package:

```powershell
pip install -r requirements.txt
```

Neu PDF extract rong:

- PDF co the la scan image, `pypdf` khong OCR duoc.
- Can OCR pipeline rieng neu PDF khong co text layer.

Neu match sai ten nguyen lieu:

- Chay `python test_dry_run.py` truoc.
- Kiem tra product name extract tu PDF.
- Kiem tra cot `Ten nguyen lieu` trong PIF.
- Them synonym/cleaning rule trong `NameMatcher` neu pattern lap lai nhieu lan.

Neu API loi:

- Kiem tra Mistral API key.
- Kiem tra internet/proxy.
- Giam so PDF moi job neu gap timeout/rate limit.
