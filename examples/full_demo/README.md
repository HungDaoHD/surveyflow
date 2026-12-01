# Dự án demo — kiểm tra toàn bộ tính năng SurveyFlow

Dự án này chạy **mọi tính năng** của SurveyFlow trên **dữ liệu giả**, sinh ngẫu nhiên và không lấy
từ khách hàng nào. Sau khi chạy, script tự kiểm tra kết quả và in danh sách ✓ / ✗. Nên chạy demo này
sau mỗi lần sửa code hoặc trước khi phát hành bản mới.

## Cách chạy

Từ thư mục gốc của repo, sau khi đã cài `pip install -e ".[pptx,spss]"`:

```bash
python examples/full_demo/run_demo.py
```

Kết quả mong đợi là dòng cuối `34/34 kiểm tra đạt.` (exit code 0). Nếu có mục ✗, lý do được in ngay
bên dưới mục đó. Lần chạy đầu mất khoảng 30 giây.

Script tự xoá rồi tạo lại `output/` mỗi lần chạy. Trước khi chạy lại, hãy đóng các file Excel /
PowerPoint đang mở trong thư mục đó.

## Cấu trúc

```
examples/full_demo/
├── make_data.py          ← sinh dữ liệu giả vào input/
├── run_demo.py           ← chạy pipeline + 34 kiểm tra
├── config/
│   ├── datatable.json    ← 7 bảng, dùng gần hết field của datatable.json
│   ├── derived.json      ← 9 biến phái sinh (đủ 8 op)
│   └── analysis.json     ← 8 phân tích (đủ 7 type)
├── input/                ← (tự sinh) file zip QMe giả, rawdata/metadata giả, weights.csv, codeframe
└── output/               ← (tự sinh) kết quả để mở bằng Excel / PowerPoint
    ├── DEMO_ZIP/         ← survey đọc từ file .zip
    └── DEMO_FULL/        ← survey đầy đủ: data/, datatable/, analysis/, quality/, v1/
```

`input/` và `output/` nằm trong `.gitignore`, chỉ code và cấu hình được commit.

## Hai survey giả

**DEMO_ZIP** (~95 người sau khi lọc). File `.zip` theo định dạng export của QMe, gồm 1 CSV câu hỏi và
1 CSV data. Survey này dùng để kiểm tra:
- đọc file `.zip` qua `--xlsx-input`;
- chỉ giữ respondent approved;
- câu FT có AI probing: giữ câu trả lời cuối và `Initial comment`;
- câu FT nhiều ô trả lời ("Reply n");
- cột thông tin cá nhân bị loại.

**DEMO_FULL** (600 người). Tạo thẳng `rawdata.csv` + `metadata.json`, có đủ các loại câu:

| Loại câu | Câu |
|---|---|
| SA | S1 giới tính, S3 khu vực, S4 thu nhập, Q2 |
| SA thang đo | Q3 (1–5), Q4 (0–10, NPS), OL (1–9), A1–A4 |
| NUM | S2_AGE, giá P1–P4 |
| MA | Q1 |
| Matrix_SA | Q5 |
| Matrix_MA | Q6 (brand × hình ảnh) |
| Matrix_NUM | Q7 |
| ranking | Q8 |
| multiplenumber | Q9 |
| FT | Q10, có file codeframe |
| Câu product test | LIK_A/B, JAR_A/B |

Dữ liệu được cài sẵn một số đặc điểm để kiểm tra có ý nghĩa: nam chiếm 65% (để trọng số rim phải sửa
lại), brand Alpha gắn với "Hiện đại", một số người dưới 18 tuổi (vi phạm luật mâu thuẫn), 3 người trả
lời giá sai thứ tự (để PSM loại ra), và brand Omega không ai dùng (để kiểm tra ẩn dòng toàn 0).

## 34 kiểm tra

| Nhóm | Kiểm tra |
|---|---|
| Ingestion | đọc file `.zip`; lọc approved; cột Reply và AI probing; tỉnh lạ được gán code 9000+ |
| Codeframe / FT | import file của coder → `ft_coded.csv` + nets; nạp thành câu MA `Q10_OE` |
| Biến phái sinh | recode, compute, count_ma, combine, ranking_score, kmeans; rim weight đạt target; dataset stack |
| Bảng | ẩn cột / dòng toàn 0; median / Q1 / Q3; dòng công thức; filter riêng 1 câu; Total của `custom_ref` + `show_total`; `range` / `not` trong `custom_ref`; Matrix_NUM; ranking Overall có group + sig; sig (`vs_rest`, `min_base`, `holm`); NPS |
| Trọng số | rim weight (2 dòng base, tỉ lệ đã cân); `weights.csv` kết hợp filter cấp table |
| Matrix | `banner_matrix` với `related` (sig câu Matrix_MA); horizontal + `matrix_rows` |
| Dataset stack | bảng product test chạy trên dataset `PT` |
| Output | sheet Content; xuất xlsx từ kết quả đã lưu (đường APDP) vẫn giữ weight; `slides.pptx`; `analysis.xlsx` |
| Phân tích | PSM loại 3 người sai thứ tự giá; k-means ra đúng các nhóm như biến SEG; penalty theo từng mẫu |
| Xuất data | `data.sav`, `data_code.xlsx`, `data_label.xlsx` |
| Quality | luật mâu thuẫn dạng danh sách được kiểm tra |

## Nên mở file nào để xem tận mắt

- `output/DEMO_FULL/v1/datatable.xlsx`: sheet Content, các sheet Sig (ký tự sig), Weighted (2 dòng
  base), Brand matrix, Product test.
- `output/DEMO_FULL/v1/slides.pptx`: appendix. Bảng "Main" dùng `show_total` nên không có cột Total
  chung và cố ý không ra slide nào; log có cảnh báo cho trường hợp này.
- `output/DEMO_FULL/v1/analysis.xlsx`: biểu đồ PSM, KDA, correspondence map, elbow.
- `output/DEMO_FULL/v1/data_label.xlsx` và `data.sav`.
- `output/DEMO_FULL/quality/quality_report.json`.

## Thêm kiểm tra mới

Thêm 1 hàm có decorator `@check("Tên kiểm tra")` trong `run_demo.py`. Hàm báo ✗ bằng `assert`, và
có thể `return` một chuỗi ngắn để in kèm. Dữ liệu cần thêm thì sửa `make_data.py`; bảng, biến hay
phân tích cần thêm thì sửa các file trong `config/`.
