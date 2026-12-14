# SurveyFlow

SurveyFlow là package Python xử lý data khảo sát QMe (Fieldcheck), từ data thô đến output
giao cho khách hàng:

```
QMe (MCP / file .xlsx / .zip)
   └─► rawdata.csv + metadata.json          (ingestion, chạy 1 lần)
         ├─► quality check                  (lỗi logic hiển thị câu, mâu thuẫn)
         ├─► biến phái sinh (derived.json)  (recode, compute, trọng số, stack, phân khúc...)
         ├─► datatable.xlsx + chart_data.json   (bảng chéo theo datatable.json, có sig test)
         │      └─► slides.pptx             (appendix chart PowerPoint chỉnh sửa được)
         ├─► analysis.xlsx                  (penalty, PSM, KDA, CA, hồi quy, k-means...)
         └─► data.sav / data_label.xlsx     (xuất data cho SPSS / Excel)
```

Mọi cấu hình nằm trong file JSON (`datatable.json`, `derived.json`, `analysis.json`) — **không sửa
tay `rawdata.csv` / `metadata.json`**. Khi làm việc cùng Claude (skill **fieldcheck-dp**), nhân viên
chỉ cần nói yêu cầu bằng lời ("thêm income vào banner", "chạy PSM cho câu P1–P4"...), Claude sửa JSON
và chạy pipeline. Tài liệu đầy đủ từng field: [CLAUDE.md](CLAUDE.md).

---

## Mục lục

1. [Cài đặt](#1-cài-đặt)
2. [Cấu trúc thư mục một survey](#2-cấu-trúc-thư-mục-một-survey)
3. [Quy trình chuẩn](#3-quy-trình-chuẩn)
4. [Tính năng](#4-tính-năng)
   - 4.1 [Ingestion — đọc data QMe](#41-ingestion--đọc-data-qme)
   - 4.2 [Quality check](#42-quality-check)
   - 4.3 [Bảng chéo — datatable.json](#43-bảng-chéo--datatablejson)
   - 4.4 [Sig test](#44-sig-test)
   - 4.5 [Trọng số](#45-trọng-số)
   - 4.6 [Biến phái sinh — derived.json](#46-biến-phái-sinh--derivedjson)
   - 4.7 [Câu mở (FT) — coding](#47-câu-mở-ft--coding)
   - 4.8 [Appendix PowerPoint](#48-appendix-powerpoint)
   - 4.9 [Phân tích nâng cao — analysis.json](#49-phân-tích-nâng-cao--analysisjson)
   - 4.10 [Xuất data SPSS / Excel](#410-xuất-data-spss--excel)
5. [Lệnh CLI](#5-lệnh-cli)
6. [Dùng trong Python](#6-dùng-trong-python)
7. [Lưu ý quan trọng](#7-lưu-ý-quan-trọng)

---

## 1. Cài đặt

```bash
pip install surveyflow                 # bản cơ bản: ingestion, bảng, derived, analysis
pip install "surveyflow[pptx]"         # + appendix PowerPoint
pip install "surveyflow[spss]"         # + xuất file .sav
pip install "surveyflow[pptx,spss]"    # tất cả
```

Phát triển trên code nguồn (trong thư mục repo): `pip install -e ".[pptx,spss,dev]"`.

Kiểm tra: `python -c "import surveyflow; print(surveyflow.__version__)"`

Sau khi cài có 3 lệnh: `surveyflow-run` (pipeline), `surveyflow-pptx` (appendix),
`surveyflow-codeframe` (import codeframe). Trong repo, `python run_pipeline.py` = `surveyflow-run`.

---

## 2. Cấu trúc thư mục một survey

```
output/VN9xxx - Ten survey/
├── mcp/                      ← data gốc lấy từ QMe
│   ├── definition.json
│   └── data_export.csv
├── data/                     ← sinh ra 1 lần bởi ingestion, dùng lại cho mọi lần chạy bảng
│   ├── rawdata.csv           ← 1 dòng / respondent, cột = code
│   ├── metadata.json         ← câu hỏi, loại câu, choices, cột rawdata
│   ├── derived.json          ← (tuỳ chọn) biến phái sinh
│   ├── weights.csv           ← (tuỳ chọn) trọng số có sẵn: task_id + cột weight
│   ├── ft_codelist_<Q>.json  ← (tuỳ chọn) codelist câu mở
│   ├── ft_coded.csv          ← (tuỳ chọn) câu mở đã code
│   └── rawdata_derived.csv   ← tự sinh: rawdata + biến phái sinh (chỉ để xem)
├── datatable/
│   └── datatable.json        ← cấu hình bảng
├── analysis/
│   └── analysis.json         ← (tuỳ chọn) cấu hình phân tích
├── quality/                  ← kết quả quality check
├── v1/  v2/  v3/ ...         ← mỗi lần chạy 1 version mới, không ghi đè bản cũ
│   ├── datatable.xlsx
│   ├── chart_data.json
│   ├── slides.pptx           ← khi chạy --appendix
│   ├── analysis.xlsx         ← khi chạy --analysis
│   └── data.sav, data_code.xlsx, data_label.xlsx   ← khi chạy --export-data
```

---

## 3. Quy trình chuẩn

| Bước | Việc | Lệnh / ai làm |
|---|---|---|
| 1 | Lấy data: definition + data export từ QMe (qua MCP), hoặc file `.xlsx` 2 sheet "Question"+"Data", hoặc file `.zip` export QMe | Claude (MCP) hoặc nhân viên tải file |
| 2 | Ingestion → `data/rawdata.csv` + `data/metadata.json` | `surveyflow-run --mcp-dir ... --export-csv ... --output-dir ...` |
| 3 | Bổ sung metadata: tiêu đề ngắn (`title_i18n`), phân loại thang đo Ordinal/Nominal (`scale_class`) | Claude (cần AI) — xem CLAUDE.md Step 3a–3c |
| 4 | (Tuỳ chọn) quality check | `--run-quality` |
| 5 | (Tuỳ chọn) biến phái sinh, trọng số, codeframe | `data/derived.json`, `surveyflow-codeframe` |
| 6 | Tạo `datatable/datatable.json` (loại bảng, banner, stub) | Claude hỏi 3 câu, hoặc tự viết |
| 7 | Chạy bảng → `vX/datatable.xlsx` | `surveyflow-run --output-dir ... --version v1` |
| 8 | (Tuỳ chọn) appendix, phân tích, xuất data | `--appendix`, `--analysis`, `--export-data` |
| 9 | Sửa yêu cầu → sửa JSON → chạy version mới (v2, v3...) | |

Ví dụ đầy đủ:

```bash
# Lần đầu: ingestion (data/ chưa có)
surveyflow-run --mcp-dir "output/VN9xxx/mcp" --export-csv "output/VN9xxx/mcp/data_export.csv" \
               --output-dir "output/VN9xxx"

# Chạy bảng (data/ đã có → tự bỏ qua ingestion)
surveyflow-run --output-dir "output/VN9xxx" --version v1

# Bảng + appendix + phân tích + xuất data trong 1 lệnh
surveyflow-run --output-dir "output/VN9xxx" --version v2 --appendix --analysis --export-data

# Có data mới từ QMe → ingest lại
surveyflow-run --mcp-dir "output/VN9xxx/mcp" --export-csv "output/VN9xxx/mcp/data_export.csv" \
               --output-dir "output/VN9xxx" --version v3 --force-ingestion
```

---

## 4. Tính năng

### 4.1 Ingestion — đọc data QMe

- **Nguồn vào**:
  - `definition.json` + `data_export.csv` lấy qua MCP QMe (cách chuẩn).
  - File `.xlsx` gồm 2 sheet "Question" + "Data", hoặc file `.zip` export của QMe (1 CSV câu hỏi +
    1 CSV data): `--xlsx-input "file.xlsx"` (hoặc `.zip`) cùng `--mcp-dir`. Đọc kỹ các dòng
    `WARNING` in ra — đó là những cột converter phải đoán.
- **Loại câu hỗ trợ**: SA, MA, NUM, FT, ranking, Matrix SA/MA/NUM, multiplenumber. Câu ảnh, ghi âm,
  hướng dẫn, tên/số điện thoại bị loại.
- **Lọc trạng thái**: CLI mặc định chỉ lấy `approved`; thêm pending: `--profile-status approved,pending`
  (khi gọi từ Python, `PipelineConfig.profile_status` mặc định là approved + pending). Respondent bị
  reject luôn bị loại.
- **Cột phụ câu FT**: ô "Reply n" → `<Q>_Reply_1, _2...`; FT có AI probing → câu trả lời đầu tiên
  `<Q>_Initial_comment`. Cột thông tin cá nhân không được giữ.
- Chỉ tạo metadata (chưa có data): `--metadata-only`.

### 4.2 Quality check

`surveyflow-run --output-dir ... --run-quality` → `quality/quality_report.json` +
`quality/flagged_profiles.csv`. Phát hiện:

| Loại lỗi | Ý nghĩa |
|---|---|
| `show_condition_extra` | Trả lời câu lẽ ra không được hiển thị |
| `show_condition_missing` | Câu lẽ ra phải hiển thị nhưng bỏ trống |
| `contradiction` | Câu trả lời vi phạm luật mâu thuẫn trong bảng câu hỏi |
| `always_shown_missing` | Câu luôn hiển thị nhưng không có câu trả lời |

### 4.3 Bảng chéo — datatable.json

`datatable.json` là một **mảng**, mỗi phần tử là 1 bảng (sinh ra các sheet riêng trong
`datatable.xlsx`). Một bảng có: `title`, `sub_title`, `tables` (loại sheet), `banner` (cột), `stub`
(dòng).

```json
[
  {
    "title": "VN9xxx - Data Table",
    "sub_title": "Total",
    "tables": [
      { "sheet": "Count", "cell_content": "count" },
      { "sheet": "Pct",   "cell_content": "percentage", "decimal": 0 },
      { "sheet": "Sig",   "cell_content": "percentage", "show_sig": true, "levels": [90, 95] }
    ],
    "banner": [
      { "label": "Total", "filter": null },
      { "label": "Giới tính", "question": "S1",
        "groups": [ { "label": "Nam", "value": 1 }, { "label": "Nữ", "value": 2 } ] },
      { "label": "Tuổi", "question": "S2",
        "groups": [ { "label": "18-29", "values": [1, 2] }, { "label": "30+", "values": [3, 4, 5] } ],
        "show_total": true }
    ],
    "stub": [
      { "question": "Q1", "stats": ["base", "percent"] },
      { "question": "Q5", "stats": ["base", "percent", "mean"],
        "choices": [
          { "code": 1, "factor": 1 }, { "code": 2, "factor": 2 }, { "code": 3, "factor": 3 },
          { "code": 4, "factor": 4 }, { "code": 5, "factor": 5 },
          { "label": "T2B", "codes": [4, 5] },
          { "label": "B2B", "codes": [1, 2] },
          { "label": "T2B - B2B", "formula": "[T2B] - [B2B]" }
        ] },
      { "question": "AGE", "stats": ["base", "percent", "mean", "median"], "num_quantile": 4 }
    ]
  }
]
```

**Banner (cột)**

| Tính năng | Cách khai báo |
|---|---|
| Cột Total | `{ "label": "Total", "filter": null }` (luôn đặt đầu) |
| Nhóm theo code | `"groups": [{ "label": "...", "value": 1 }]`, gộp nhiều code: `"values": [1, 2]` |
| Câu MA làm banner | Như SA — mỗi code 1 cột, 1 người có thể ở nhiều cột |
| Total riêng từng nhóm | `"show_total": true` |
| Header nhiều tầng | `"levels": [...]` (VD Giới tính / Tuổi) |
| Nhóm filter dùng chung | Khai báo `_custom_defs` rồi `{ "type": "custom_ref", "ref": "..." }` |
| Brand (dòng matrix) làm cột | `"banner_matrix": { "question": "Q17", "groups": [...] }` |
| Toàn bảng là matrix, brand nằm ngang | `"matrix_orientation": "horizontal"` (+ `matrix_rows` để chọn/gộp brand) |

**Stub (dòng)**

| Tính năng | Cách khai báo |
|---|---|
| Thống kê | `"stats"`: `base`, `percent`, `mean`, `std`, `se`, `min`, `max`, `median`, `q1`, `q3`, `nps` |
| Mean cho câu thang đo | Mỗi code 1 `{ "code": x, "factor": y }` trong `choices` — **thiếu factor thì mean = 0** |
| Gộp code (T2B, net...) | `{ "label": "T2B", "codes": [4, 5] }`; `"type": "netted"` để hiện thêm các code con bên dưới |
| NPS | Group `"type": "promoters"` / `"detractors"` + `"nps"` trong `stats` |
| Dòng công thức | `{ "label": "T2B - B2B", "formula": "[T2B] - [B2B]" }` — `+ - * /`, tham chiếu theo label hoặc code |
| Ẩn / sắp xếp code | `{ "code": 9, "hidden": true }` |
| Câu số (NUM) | Tự chia nhóm `"num_quantile": 4`, hoặc group khoảng cố định trong `choices` |
| Câu ranking | `"ranking_mode": "rank_dist", "ranking_top_n": 3` (từng hạng) hoặc `"any_rank"` (gộp) |
| Matrix | Tự tách mỗi dòng 1 block; 1 dòng riêng: `"question": "Q17_r10"`; nhóm theo brand: `row_group` |
| Lọc riêng 1 câu | `"filter": { "question": "Q2", "codes": [1] }`, `"filter_label": "User brand A"` |
| Tiêu đề slide ngắn | `"title": "..."` (label gốc vẫn giữ ở footer) |

**Cấp bảng**

| Tính năng | Field |
|---|---|
| Lọc toàn bảng (VD bảng riêng từng brand) | `"filter": { "question": "Q2", "codes": [1] }` — hỗ trợ `and` / `or` / `not` / `range` |
| Trọng số | `"weight": "w_total"` (xem 4.5) |
| Ẩn dòng / cột toàn 0 | `"hide_zero_rows": true`, `"hide_zero_cols": true` |
| Chạy trên dataset stack | `"dataset": "PT"` (xem 4.6) |
| Đánh dấu chạy appendix | `"is_appendix": true` |
| Sheet mục lục | Mặc định có sheet "Content" (link tới từng câu); tắt: `"content_sheet": false` |

Cú pháp filter dùng chung ở mọi nơi:
```json
{ "question": "Q2", "codes": [1, 2] }                      // chọn code 1 hoặc 2
{ "question": "Q5", "codes": [1, 3], "op": "all" }         // MA: chọn cả 1 và 3
{ "question": "AGE", "range": [18, 34] }                   // số trong khoảng (null = không giới hạn)
{ "and": [ {...}, {...} ] }   { "or": [ {...}, {...} ] }   { "not": {...} }
```

### 4.4 Sig test

Bật trên sheet: `"show_sig": true`. Các tuỳ chọn (đặt trên sheet Sig):

| Field | Mặc định | Ý nghĩa |
|---|---|---|
| `levels` | `[90, 95]` | Mức tin cậy; ký tự hoa = mức cao, thường = mức thấp |
| `method` | `independent` | Welch t-test. `related` (paired) chỉ dùng cho bảng matrix brand |
| `min_base` | `30` | Bỏ qua cặp cột có ít hơn N người trả lời |
| `sig_pairs` | mọi cặp | Chỉ so các cặp, VD `[["A","B"], ["B","C"]]` |
| `p_adjust` | không | `bonferroni` / `holm` / `fdr_bh` khi so nhiều cặp |
| `sig_total` | `vs_rest` | Cột Total của `show_total` so với phần còn lại (Total trừ cột đó); `overlap`, `none` |

Sig có trên dòng % từng code, dòng group/net và dòng Mean. Base của sig = số người trả lời câu trong
cột. Dòng net của câu MA đếm số người (không cộng dồn từng code).

### 4.5 Trọng số

Thêm `"weight": "<tên cột>"` vào bảng. Trọng số lấy từ:
- cột cùng tên trong data (VD biến `rim_weight` tạo trong derived.json), hoặc
- file `data/weights.csv` (cột `task_id` + cột trọng số) — nên dùng file này cho trọng số có sẵn vì
  `rawdata.csv` bị sinh lại khi ingest lại.

Kết quả: mỗi câu có 2 dòng base (**Unweighted base** = số người thật, **Weighted base**); %, mean,
NPS... đều tính theo trọng số; sig dùng phương sai Taylor. Respondent thiếu trọng số / trọng số âm →
pipeline dừng và báo `task_id`.

### 4.6 Biến phái sinh — derived.json

File `data/derived.json` (mảng). Pipeline áp **mỗi lần chạy**, trong bộ nhớ — `rawdata.csv` không bị
sửa, ingest lại không mất biến. Biến mới dùng như câu thật (banner, stub, filter, phân tích).

```json
[
  { "name": "AGE_GRP", "op": "recode", "title": "Nhóm tuổi",
    "choices": [
      { "code": 1, "label": "18-29", "filter": { "question": "S2_AGE", "range": [18, 29] } },
      { "code": 2, "label": "30+",   "filter": { "question": "S2_AGE", "range": [30, null] } }
    ] },
  { "name": "SPEND", "op": "compute", "expr": "sum([Q10_1], [Q10_2])" },
  { "name": "N_AWARE", "op": "count_ma", "question": "Q_AWE" },
  { "name": "AWARE_ANY", "op": "combine", "sources": ["Q_TOM", "Q_AWE"] },
  { "name": "w_rim", "op": "rim_weight",
    "targets": [ { "question": "S1", "targets": { "1": 50, "2": 50 } },
                 { "question": "AGE_GRP", "targets": { "1": 40, "2": 60 } } ] }
]
```

| op | Tạo ra | Dùng khi |
|---|---|---|
| `recode` | SA hoặc MA | Nhóm tuổi, nhóm user, phân loại theo điều kiện |
| `compute` | Số | Tổng / tỉ lệ / chênh lệch giữa các cột |
| `count_ma` | Số | Đếm số lựa chọn của câu MA (số brand biết...) |
| `combine` | MA | Gộp nhiều câu (VD TOM + Spontaneous + Aided = Total awareness) |
| `ranking_score` | multiplenumber | Điểm xếp hạng (rank 1 = N điểm...) |
| `rim_weight` | Trọng số | Cân data theo tỉ lệ mục tiêu (giới, tuổi, vùng...) |
| `stack` | Dataset riêng | Product test / nhiều brand: 1 dòng = 1 người × 1 mẫu; bảng dùng `"dataset"` |
| `kmeans` | SA "Nhóm 1..k" | Phân khúc khách hàng để dùng trong banner |

### 4.7 Câu mở (FT) — coding

- **Claude code** (Workflow C trong CLAUDE.md): đọc toàn bộ câu trả lời → đề xuất codelist → nhân viên
  duyệt → phân loại → `data/ft_coded.csv`.
- **Coder làm tay**: import file codeframe .xlsx (sheet `<Q>-CODE` + sheet codelist `<Q>`):
  ```bash
  surveyflow-codeframe "codeframe.xlsx" --data-dir "output/VN9xxx/data"
  ```
- Dù cách nào, mỗi lần chạy bảng pipeline tự nạp câu đã code thành câu MA **`<Q>_OE`** — thêm vào
  stub như câu MA bình thường. Net trong codelist → group `"codes"` trong `choices`.

- **Net / combine verbatim trực tiếp (không cần coding)**: đưa câu FT gốc vào stub — mỗi verbatim
  1 dòng, verbatim chỉ khác hoa/thường/khoảng trắng (bỏ hết: "Red bull" = "Redbull")/dấu câu-ký hiệu ở 2 đầu (và dựng sẵn/tổ hợp Unicode) được coi là 1. Code
  ổn định lưu trong stub entry, group dùng `choices` giống SA (`type` mặc định `"netted"`):
  ```json
  { "question": "Q10", "stats": ["base", "percent"],
    "ft_codes": [ {"code": 1, "text": "Oreo"}, {"code": 2, "text": "Cosy"} ],
    "choices":  [ {"label": "Bánh quy", "codes": [1, 2], "type": "netted"} ] }
  ```
  Verbatim nằm trong group không hiện riêng (netted → hiện dưới group; combine → gộp hẳn). Verbatim
  chưa có trong `ft_codes` (VD sau khi refresh data) được gán code mới và nằm **cuối** bảng. Thuật toán
  ở `steps/table/ft_codes.py`, phải khớp bản JS trong editor apdp. Nhiều code đã lưu trùng key (lưu theo quy
  tắc cũ) → giữ code đầu, code sau thành alias; group tham chiếu code alias tự đổi sang code giữ lại.

- **Verbatim "Khác (ghi rõ)" dưới dòng code Other (câu SA/MA)**: bật theo từng code Other bằng key
  `other_ft` (không có key → bảng như cũ). Text lấy từ cột `<Q>_o<code>` (`rawdata_other_columns`),
  chỉ tính respondent có chọn code đó; % trên base của câu gốc; không sig; dòng không có code (chart /
  appendix bỏ qua). Gộp verbatim, `ft_codes`, group và verbatim mới ở cuối y như câu FT:
  ```json
  { "question": "Q16", "stats": ["base", "percent"],
    "other_ft": { "13": { "ft_codes": [ {"code": 1, "text": "Dễ mua"} ],
                          "choices":  [ {"label": "Tiện", "codes": [1], "type": "netted"} ] } } }
  ```
  Nhãn: `- <verbatim>`, group `- <label>`, verbatim con của group netted `-- <verbatim>`.

  Gộp verbatim của nhiều code Other (VD câu nhớ nhãn hiệu: ô 1 = nhớ đầu tiên, ô 2–10 = các nhãn khác):
  key là danh sách code `"2,3,4,5,6,7,8,9,10"` → verbatim của mọi cột đó gộp chung, mỗi respondent
  tính 1 lần / verbatim, hiện dưới **dòng group** có đúng tập code đó (cần có group trong `choices`):
  ```json
  { "question": "Q11",
    "choices":  [ {"label": "Nhãn hiệu khác", "codes": [2,3,4,5,6,7,8,9,10], "type": "combine"} ],
    "other_ft": { "1": {}, "2,3,4,5,6,7,8,9,10": {} } }
  ```

### 4.8 Appendix PowerPoint

Mỗi lần chạy bảng tự sinh `chart_data.json`. Tạo slide chart (mỗi câu 1 slide, chart chỉnh sửa được):

```bash
surveyflow-run --output-dir "output/VN9xxx" --version v1 --appendix
# hoặc chạy riêng:
surveyflow-pptx "output/VN9xxx/v1/chart_data.json" "output/VN9xxx/v1/slides.pptx"
```

- Bảng nào có `"is_appendix": true` sẽ được vẽ; nhiều bảng → gộp 1 file, mỗi bảng 1 section.
- Format mặc định `default` (template công ty, logo Q&Me + logo khách hàng); `"appendix_format":
  "general"` để dùng style trơn; `"appendix_logo"`: `acecook` / `none` / đường dẫn ảnh logo.
- Loại chart tự chọn: SA thang đo → donut + stacked; MA / SA nhiều lựa chọn → bar.
- Tuỳ chọn `surveyflow-pptx`: `--list-groups`, `--tables 0,2`, `--table N`, `--format`, `--logo`,
  `--start-page`.

### 4.9 Phân tích nâng cao — analysis.json

File `analysis/analysis.json` (mảng, mỗi phần tử 1 sheet). Chạy: `--analysis` → `vX/analysis.xlsx`
(sheet Index + 1 sheet / phân tích, có biểu đồ).

```json
[
  { "type": "penalty", "name": "Penalty", "overall": "OL",
    "attributes": [ { "question": "JAR_SWEET", "jar": [3] } ] },
  { "type": "psm", "name": "PSM", "too_cheap": "P1", "cheap": "P2", "expensive": "P3", "too_expensive": "P4" },
  { "type": "kda", "name": "Drivers", "y": "OVERALL", "x": ["A1", "A2", "A3"] },
  { "type": "ca",  "name": "Brand map", "matrix": "Q_BRAND_IMAGE" },
  { "type": "kmeans", "name": "Segments", "x": ["ATT"], "k": "auto" }
]
```

| type | Kết quả |
|---|---|
| `penalty` | Penalty / JAR: % nhóm Too little / Too much, mean liking, penalty, weighted penalty |
| `psm` | Van Westendorp: 4 điểm giá PMC / OPP / IDP / PME + đường tích luỹ |
| `correlation` | Hệ số tương quan (pearson / spearman / kendall) với 1 biến mục tiêu |
| `regression` | Hồi quy tuyến tính: hệ số, beta chuẩn hoá, p-value, R², VIF |
| `kda` | Key driver: mức quan trọng × mức thể hiện, chia 4 góc phần tư |
| `ca` | Correspondence map brand × hình ảnh |
| `kmeans` | Phân khúc: kích thước, profile từng nhóm, đồ thị elbow |

Mọi phân tích nhận thêm `filter`, `weight`, `dataset`. Chi tiết từng field: CLAUDE.md "Workflow E".

### 4.10 Xuất data SPSS / Excel

`--export-data` → trong `vX/`:
- `data.sav` — có nhãn biến và nhãn giá trị (cần `surveyflow[spss]`),
- `data_code.xlsx` — data dạng code + sheet "Variables" (giải thích từng cột),
- `data_label.xlsx` — data đã đổi code thành nhãn.

Bao gồm cả biến phái sinh và câu `_OE`.

---

## 5. Lệnh CLI

`surveyflow-run` (= `python run_pipeline.py`):

| Tuỳ chọn | Ý nghĩa |
|---|---|
| `--output-dir` | Thư mục survey (bắt buộc) |
| `--version` | Tên thư mục kết quả (`v1`, `v2`...). Bỏ trống → tên theo thời gian |
| `--mcp-dir`, `--export-csv` | Nguồn data cho ingestion |
| `--xlsx-input` | File `.xlsx` 2 sheet hoặc `.zip` export QMe (kèm `--mcp-dir`) |
| `--force-ingestion` | Ingest lại dù `data/` đã có |
| `--data-dir` | Thư mục data khác (mặc định `<output-dir>/data`) |
| `--datatable-config` | File datatable khác (mặc định `<output-dir>/datatable/datatable.json`) |
| `--profile-status` | Lọc trạng thái, VD `approved` |
| `--metadata-only` | Chỉ tạo metadata.json từ definition |
| `--run-quality` | Chạy quality check |
| `--lang` | Ngôn ngữ nhãn trong bảng: `vi` (mặc định) / `en` |
| `--appendix` | Tạo slides.pptx |
| `--analysis [file]` | Chạy phân tích (mặc định `<output-dir>/analysis/analysis.json`) |
| `--export-data` | Xuất .sav + xlsx |

`surveyflow-pptx <chart_data.json> [output.pptx]` — xem 4.8.
`surveyflow-codeframe <file.xlsx> --data-dir <data>` — xem 4.7.

---

## 6. Dùng trong Python

File [main.py](main.py) là ví dụ hoàn chỉnh (sửa phần CẤU HÌNH rồi `python main.py`). Ngắn gọn:

```python
from surveyflow import Pipeline, PipelineConfig

result = Pipeline(PipelineConfig(
    output_dir       = "output/VN9xxx",
    skip_ingestion   = True,                                   # data/ đã có
    datatable_config = "output/VN9xxx/datatable/datatable.json",
    version          = "v1",
    run_appendix     = True,
    analysis_config  = True,                                   # analysis/analysis.json
    export_data      = True,
    lang             = "vi",
)).run()

print(result["datatable_path"])
```

`PipelineConfig` nhận thêm: `definition` / `export_df` (ingestion từ dict / DataFrame), `data_dir`,
`profile_status`, `table_indices`, `run_quality`, `metadata_only`, `derived_config`,
`skip_derived`, `skip_render`.

---

## 7. Lưu ý quan trọng

- **Bảo mật**: `output/` chứa data respondent và data khách hàng — không gửi ra ngoài, không đưa vào
  git (đã được `.gitignore`). File `data.sav` / `data_label.xlsx` cũng vậy.
- **Không sửa tay** `rawdata.csv`, `metadata.json`, `rawdata_derived.csv`, `chart_data.json`. Muốn
  đổi gì → sửa `datatable.json` / `derived.json` / `analysis.json` rồi chạy version mới.
- **Mean bằng 0** ở câu thang đo → thiếu `factor` trong `choices`.
- **Ingest lại** (`--force-ingestion`) sau khi fetch data mới; biến phái sinh, trọng số trong
  `weights.csv`, câu đã code vẫn giữ nguyên vì nằm ở file riêng.
- **Sig trên dataset stack** coi các dòng là độc lập dù cùng 1 người đánh giá nhiều mẫu — chỉ mang
  tính tham khảo.
- Khi làm cùng Claude: Claude luôn hỏi xác nhận trước khi chạy pipeline, sửa JSON, fetch data hoặc
  code câu mở.

Kiểm thử (dev): `pip install -e ".[dev,spss]"` rồi `pytest tests/`.
