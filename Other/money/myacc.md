# myacc – Bản thiết kế để làm lại

Một trang HTML đơn (1 file, không thư viện ngoài) gồm 2 tab: **Tiền vay** (khoản vay/thấu chi) và **Tiền gửi** (sổ tiết kiệm). Dữ liệu lưu bằng `localStorage` (khóa `myacc-loans-v1`, `myacc-deps-v1`). Giao diện tiếng Việt, mobile-first.

## 1. Cách dùng lại
- Cách nhanh: gửi file này cho Claude kèm câu "Dựng lại trang này và publish thành artifact tên myacc". Mục 9 chứa mã nguồn đầy đủ.
- Cách làm từ đầu: dùng mục 2–8 như một prompt yêu cầu.
- Khi sửa nhỏ trang đã publish: dùng Artifact action "edit" (old_str/new_str).

## 2. Dữ liệu tab Tiền vay (từ ảnh app ngân hàng)
| Trường | Thấu chi tín chấp | Thấu chi BĐS | Vay nhà DH |
|---|---|---|---|
| Số tài khoản | 400005510618 | 402005806040 | 408004049542 |
| Loại | od (thấu chi) | od | term (trả góp) |
| Lãi suất | 5,6% | 5,6% | 6,1% |
| Dư nợ gốc | 1.152.753.685 | 1.600.000.000 | 2.798.062.093 |
| Hạn mức / vay ban đầu | 1.200.000.000 | 2.000.000.000 | 3.000.000.000 |
| Lãi cộng dồn tạm tính | 176.861 | 245.479 | 4.208.618 |
| Ngày mở | 13/10/2026 | 14/12/2026 | 12/11/2025 |
| Ngày đáo hạn | 13/10/2027 | 14/12/2027 | 13/11/2045 |
| Ngày trả lãi tiếp theo | 15/01/2027 | 15/01/2027 | 05/01/2027 |
| Chi nhánh | PGD Hàng Chiếu | PGD Hàng Chiếu | CN Sở Giao dịch 1 |

## 3. Dữ liệu tab Tiền gửi (từ data_cd.md, 11 sổ)
Cột "Chủ sở hữu" **không có trong dữ liệu gốc**, được đoán từ tên sổ; người dùng có thể sửa trong app.
| # | Chủ sở hữu | Tên | Số TK | Gốc | Lãi suất | Kỳ hạn (th) | Hiệu lực | Đáo hạn | Lãi hiện tại | Lãi cuối kỳ | Trả lãi | Tái tục |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 1 | (chưa gán) | Tiết kiệm siêu đặc quyền | 607765966789 | 400.000.000 | 8,8 | 12 | 15/12/2026 | 15/12/2027 | 0 | 35.200.000 | Cuối kỳ | Quay vòng gốc+lãi |
| 2 | (chưa gán) | Tiết kiệm siêu đặc quyền | 600593412021 | 400.000.000 | 8,8 | 13 | 08/12/2026 | 08/01/2028 | 675.068 | 38.189.589 | Cuối kỳ | Không quay vòng |
| 3 | My | my 1.2 6t | 603729141336 | 1.200.000.000 | 8,88 | 6 | 15/12/2026 | 15/06/2027 | 0 | 53.134.027 | Hàng tháng | Không quay vòng |
| 4 | (chưa gán) | Tiết kiệm siêu đặc quyền | 607572695664 | 160.000.000 | 8,7 | 6 | 30/10/2026 | 03/05/2027 | 1.754.301 | 7.055.342 | Cuối kỳ | Quay vòng gốc+lãi |
| 5 | My | 2.my 1.2ty 6t | 609052625526 | 1.200.000.000 | 9,36 | 6 | 14/10/2026 | 14/04/2027 | 307.726 | 56.006.136 | Hàng tháng | Không quay vòng |
| 6 | Ông bà ngoại | 5.ong ba ngoai 100tr | 605671190601 | 100.000.000 | 8,1 | 13 | 27/02/2026 | 27/03/2027 | 6.457.808 | 8.721.369 | Cuối kỳ | Quay vòng gốc+lãi |
| 7 | Ông bà ngoại | 10. ong ba ngoai | 601556741038 | 60.000.000 | 9,25 | 6 | 08/09/2026 | 08/03/2027 | 1.490.137 | 2.752.191 | Cuối kỳ | Quay vòng gốc+lãi |
| 8 | Dì Thoan | 7.di Thoan | 604603364409 | 320.000.000 | 8,1 | 12 | 27/02/2026 | 27/02/2027 | 20.664.986 | 25.920.000 | Cuối kỳ | Quay vòng gốc+lãi |
| 9 | Cụ 180 & bà ngoại | 6.cu 180 va ba ngoai 50 | 604360680862 | 230.000.000 | 8,1 | 12 | 27/02/2026 | 27/02/2027 | 14.852.959 | 18.630.000 | Cuối kỳ | Quay vòng gốc+lãi |
| 10 | Bố | 4.tiet kiem cua Bo 3042000 | 600775125206 | 3.042.000 | 7,8 | 12 | 23/02/2026 | 23/02/2027 | 191.771 | 237.276 | Cuối kỳ | Quay vòng gốc+lãi |
| 11 | My | 1. my 6t | 608706204348 | 500.000.000 | 8,64 | 6 | 02/07/2026 | 02/01/2027 | 1.538.630 | 21.777.534 | Hàng tháng | Quay vòng gốc |

Tổng gốc 4.573.042.000 · Tổng lãi hiện tại 47.933.386 · Tổng lãi dự kiến cuối kỳ 267.623.464 (số kiểm tra).

## 4. Quy tắc tính toán
- Lãi mỗi ngày = Gốc × lãi suất ÷ 100 ÷ 365 (khớp số lãi cộng dồn trong app).
- Lãi mỗi tháng (tiền gửi, tổng hợp) = Gốc × lãi suất ÷ 100 ÷ 12. Lãi 30 ngày (khoản vay) = lãi/ngày × 30.
- Khoản vay: lãi dự kiến đến ngày trả lãi = lãi cộng dồn + lãi/ngày × số ngày còn lại (không âm). Ước tính phải trả hàng tháng = tổng lãi 30 ngày, **không tính gốc** (đã bỏ hoàn toàn phần gốc phải trả).
- Tiền gửi – ngày trả lãi tiếp theo: sổ trả lãi cuối kỳ = ngày đáo hạn; sổ trả hàng tháng = ngày cùng số với ngày hiệu lực của tháng kế tiếp (≥ hôm nay, kẹp theo ngày cuối tháng, tối đa là ngày đáo hạn).
- Tiền gửi – lãi tính theo ngày đến hôm nay = lãi/ngày × số ngày đã qua (giới hạn trong kỳ hạn).
- Máy tính lãi (cả 2 tab): Gốc × lãi suất ÷ 365 × số ngày (tính ngày bắt đầu, không tính ngày kết thúc). Chọn khoản/sổ thì tự điền; sửa ngày để tính đến ngày bất kỳ.
- Thanh tiến độ = ngày đã qua ÷ tổng ngày (ngày mở/hiệu lực → đáo hạn); còn ≤ 30 ngày thì thanh màu cam.
- Rút gọn tiền: ≥ 1 tỷ → tối đa 2 số thập phân, bỏ số 0 thừa, dấu phẩy ("1,15 tỷ", "2 tỷ"); ≥ 1 triệu → 1 số thập phân ("47,9 triệu").

## 5. Bố cục chung
- Đầu trang: tiêu đề "myacc", ngày hôm nay, nút "+ Thêm" (thêm vào tab đang mở). Dưới là 2 nút tab (Tiền vay / Tiền gửi), tab đang chọn tô màu đậm.
- Cuối trang: ghi chú dữ liệu lưu trên trình duyệt, số liệu là ước tính.
- Dưới ghi chú: nút "Xuất JSON" (tải file `myacc-yyyy-mm-dd.json` chứa `{app,loans,deps}`) và "Nhập JSON" (đọc file, kiểm tra 2 mảng hợp lệ rồi ghi đè dữ liệu; file sai thì giữ nguyên). Thông báo hiện bằng dòng chữ, không dùng `alert`.
- Danh sách mỗi tab sắp theo **ngày đáo hạn sớm nhất trước**.
- Bấm vào thẻ để mở/đóng chi tiết (không có chữ "Xem chi tiết"; bấm trong vùng chi tiết thì không đóng; trạng thái mở được giữ khi render lại). Xóa phải bấm 2 lần (không dùng `confirm()`).

## 6. Tab Tiền vay
1. Thẻ tổng nền xanh đậm: Tổng dư nợ gốc; một hàng 3 cột: Lãi mỗi ngày | Ước tính lãi phải trả mỗi tháng (30 ngày) | Lãi cộng dồn tạm tính.
2. "Lịch thanh toán sắp tới": gom theo ngày trả lãi, tổng tiền lãi + số ngày còn lại + từng khoản.
3. Thẻ khoản vay: dải đầu xanh đậm chữ trắng (tên + nhãn loại + số TK; khung Đáo hạn "Đáo hạn: dd/mm/yyyy · còn N ngày" + thanh tiến độ với ngày mở / "Đã qua X/Y ngày (Z%)" / ngày đáo hạn) → hàng 4 cột ngăn bằng `|`: **Lãi suất | Trả lãi tiếp theo (kèm "còn N ngày") | Đã dùng / hạn mức (tỷ/triệu + %; vay trả góp: "Dư nợ / vay ban đầu") | Số tiền lãi** → chi tiết khi bấm: dư nợ đầy đủ, thanh mức đã dùng, lãi suất, lãi/ngày, lãi 30 ngày, lãi cộng dồn, lãi dự kiến đến kỳ trả, thấu chi khả dụng (chỉ thấu chi), ngày mở, chi nhánh, Sửa/Xóa.
4. "Tính lãi theo ngày" (mặc định ẩn, bấm tiêu đề để mở/đóng).

## 7. Tab Tiền gửi
1. Ô tìm kiếm (không phân biệt dấu/hoa thường; tìm theo chủ sở hữu, tên, số TK, số tiền) + các nút lọc chủ sở hữu "Tất cả (11)", "My (3)"…, nhóm "Chưa gán" cho sổ không có chủ.
2. Thẻ tổng (theo bộ lọc): một hàng `Tổng gốc · N tài khoản · Chủ sở hữu: X` (trái) và tổng số tiền (phải); bên dưới 1 hàng 4 cột ngăn bằng `|` chia đều: **Lãi đến hiện tại | Lãi dự kiến cuối kỳ | Lãi nhận mỗi ngày | Lãi nhận mỗi tháng** (dạng triệu/tỷ).
3. Thẻ sổ tiết kiệm: dải đầu xanh đậm chữ trắng (tên + nhãn chủ sở hữu + số TK; dòng đậm "Số tiền gốc: … · Lãi suất: …%/năm"; **không** có dòng "Đáo hạn"; thanh tiến độ với nhãn giữa "Đã qua 63/182 ngày - còn 119 ngày") → hàng 4 cột nền xanh nhạt: **Lãi hàng tháng (sổ cuối kỳ ghi "(tích lũy)") | Trả lãi tiếp theo | Lãi đến hiện tại | Lãi cuối kỳ** (số không có ký hiệu ₫, chữ 11,5px) → chi tiết khi bấm: gốc, chủ sở hữu, lãi suất, kỳ hạn, lãi/ngày, lãi tính theo ngày đến hôm nay, ngày trả lãi tiếp theo, lãi hiện tại, lãi cuối kỳ, gốc + lãi cuối kỳ, ngày hiệu lực, đáo hạn, trả lãi, tái tục, Sửa/Xóa.
4. "Tính lãi theo ngày" cho sổ tiết kiệm (hiện cả lãi/ngày, lãi/tháng, tổng lãi); mặc định ẩn, bấm tiêu đề để mở/đóng.
5. Form thêm/sửa có ô "Chủ sở hữu".

## 8. Giao diện và kỹ thuật
- Tông xanh lá: `--ac:#1d4a40`, `--ac2:#e3efec`, nền `#f3f5f4`, cam cảnh báo `#b4531a`; chế độ tối bằng biến CSS + `prefers-color-scheme`; có safe-area điện thoại; `max-width:760px`.
- Thẻ trong list có nền `--ac2`, chữ `--ac`; dải đầu thẻ (tên + khung tiến độ) nền `#1d4a40` chữ trắng, kéo sát mép thẻ bằng margin âm.
- Một file `.html`, thêm `<meta name="claude:search">`, favicon 💼. Không dùng `alert/confirm/prompt`; `localStorage` bọc try/catch.
- **Lỗi đã gặp:** hàm đọc số phải bỏ mọi ký tự không phải chữ số (`replace(/[^\d]/g,"")`) vì `toLocaleString("vi-VN")` dùng dấu chấm ngăn hàng nghìn; nếu giữ dấu chấm, máy tính lãi ra 0 ₫ và form lưu số tiền về 0.
- Khi nhập vào ô tìm kiếm chỉ render lại danh sách tiền gửi (không dựng lại ô tìm kiếm để khỏi mất con trỏ).

## 9. Mã nguồn đầy đủ (bản cuối)
Lưu thành `myacc.html` rồi mở bằng trình duyệt.

````html
<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<link rel="icon" href="data:image/svg+xml,<svg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 100 100%22><text y=%22.9em%22 font-size=%2290%22>💼</text></svg>">`n<title>myacc – Tài khoản của tôi</title>
<meta name="claude:search" content="Bảng theo dõi tài khoản cá nhân gồm hai tab: khoản vay/thấu chi (lãi mỗi ngày, lịch trả lãi, máy tính lãi theo ngày) và sổ tiết kiệm/tiền gửi (tìm nhanh theo chủ sở hữu, lãi đến hiện tại, lãi cuối kỳ, ngày đáo hạn). Giống ứng dụng quản lý tài chính ngân hàng.">
<style>
:root{box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px);--bg:#f3f5f4;--card:#fff;--tx:#14231f;--mu:#6a7a75;--ac:#1d4a40;--ac2:#e3efec;--bd:#dfe6e3;--wa:#b4531a;--on:#fff}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#0f1715;--card:#18221f;--tx:#e8f0ed;--mu:#8fa39d;--ac:#5fc2a8;--ac2:#1f3530;--bd:#2a3a35;--wa:#f0a064;--on:#0f1715}}
:root[data-theme="dark"]{--bg:#0f1715;--card:#18221f;--tx:#e8f0ed;--mu:#8fa39d;--ac:#5fc2a8;--ac2:#1f3530;--bd:#2a3a35;--wa:#f0a064;--on:#0f1715}
*{box-sizing:border-box}html{scroll-padding-top:env(safe-area-inset-top,0px)}
body{margin:0;background:var(--bg);color:var(--tx);font:15px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
main{max-width:760px;margin:0 auto;padding:16px}
h1{font-size:22px;margin:4px 0 2px}h2{font-size:16px;margin:22px 0 10px}
.sub,.k{color:var(--mu);font-size:12px}.sub{font-size:13px}
.card{background:var(--card);border:1px solid var(--bd);border-radius:16px;padding:14px;margin-bottom:12px}
.hero{background:var(--ac);color:var(--on);border:0}.hero .sub{color:inherit;opacity:.8}
.big{font-size:28px;font-weight:700;letter-spacing:-.5px}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.v{font-weight:600}
.row{display:flex;justify-content:space-between;gap:10px;padding:5px 0;border-bottom:1px dashed var(--bd)}
.row:last-child{border:0}.row span:first-child{color:var(--mu)}
.tag{display:inline-block;font-size:11px;background:var(--ac2);color:var(--ac);border-radius:99px;padding:2px 8px;margin-left:6px;font-weight:500}
button{font:inherit;border:1px solid var(--bd);background:var(--card);color:var(--tx);border-radius:10px;padding:7px 12px;cursor:pointer}
button.p{background:var(--ac);color:var(--on);border-color:var(--ac)}
.acts{display:flex;gap:8px;margin-top:10px}
input,select{font:inherit;width:100%;padding:8px 10px;border-radius:10px;border:1px solid var(--bd);background:var(--bg);color:var(--tx)}
label{display:block;font-size:12px;color:var(--mu);margin:8px 0 3px}
dialog{border:1px solid var(--bd);border-radius:16px;background:var(--card);color:var(--tx);width:min(94vw,520px);padding:16px;max-height:90vh;overflow:auto}
dialog::backdrop{background:#0008}
.hd{display:flex;justify-content:space-between;align-items:center;gap:8px}
.pay{padding:8px 0;border-bottom:1px solid var(--bd)}.pay:last-child{border:0}.warn{color:var(--wa)}
.bar{height:8px;background:var(--ac2);border-radius:9px;overflow:hidden;margin:6px 0}.bar i{display:block;height:100%;background:var(--ac)}
.note{font-size:12px;color:var(--mu);margin-top:8px}
.bi{display:flex;align-items:stretch;margin-top:4px}.bi>div{padding:0 8px;border-left:1px solid var(--bd);min-width:0}.bi>div:first-child{padding-left:0;border-left:0}.bi>div:last-child{padding-right:0}.bi .v{font-size:12.5px;line-height:1.35}.bi .k{font-size:11px}.bi.s .v{font-size:11.5px}.bi.s{background:var(--ac2);color:var(--ac);padding:8px 10px;border-radius:10px;margin-top:8px}.bi.s>div{border-left-color:color-mix(in srgb,var(--ac) 30%,transparent)}.bi.s .k{color:inherit;opacity:.75}
.card[data-k]{background:var(--ac2);color:var(--ac);border-color:color-mix(in srgb,var(--ac) 25%,transparent)}.card[data-k] .bi.s{background:transparent}.card[data-k] .sub,.card[data-k] .k,.card[data-k] .row span:first-child{color:inherit;opacity:.75}.card[data-k] .tag{background:var(--card)}.card[data-k] .dt{border-top-color:color-mix(in srgb,var(--ac) 25%,transparent)}.card[data-k] .row{border-bottom-color:color-mix(in srgb,var(--ac) 25%,transparent)}
.card[data-k]>.hd{margin:-14px -14px 0;padding:12px 14px 4px;background:#1d4a40;color:#fff;border-radius:15px 15px 0 0}.card[data-k]>.hd .sub{color:#fff;opacity:1}.card[data-k]>div[style*="var(--ac2)"]{margin:0 -14px 8px!important;padding:6px 14px 12px!important;background:#1d4a40!important;color:#fff!important;border-radius:0!important}
.dt{display:none;border-top:1px solid var(--bd);margin-top:8px;padding-top:8px;cursor:default}.dt.on{display:block}
.tabs{display:flex;gap:8px;margin:12px 0}.tabs button{flex:1;padding:10px}
.chips{margin-top:10px}details.calc{margin-top:22px}details.calc>summary{font-size:16px;font-weight:700;cursor:pointer;padding:6px 0;margin-bottom:10px;list-style:none}details.calc>summary::-webkit-details-marker{display:none}details.calc>summary::before{content:"▸ ";display:inline-block;width:1em}details.calc[open]>summary::before{content:"▾ "}
.hb{display:grid;grid-template-columns:repeat(4,1fr);margin-top:12px}.hb>div{padding:0 6px;border-left:1px solid color-mix(in srgb,var(--on) 35%,transparent);min-width:0}.hb>div:first-child{padding-left:0;border-left:0}.hb>div:last-child{padding-right:0}.hb .sub{font-size:11px}.hb .v{font-size:12.5px;line-height:1.35}.chips button{padding:4px 10px;font-size:13px;border-radius:99px;margin:0 6px 6px 0}
:root{--lo:#c62828;--gn:#2e7d32}@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--lo:#ff8a80;--gn:#7bdc9a}}:root[data-theme="dark"]{--lo:#ff8a80;--gn:#7bdc9a}
.tabs{gap:6px}.tabs button{padding:10px 2px;font-size:13.5px}
</style>
</head>
<body>
<main>
<div class="hd"><div><h1>myacc</h1><div class="sub" id="today"></div></div><div style="display:flex;gap:6px;align-items:center"><span class="sub" id="fbs"></span><button id="lo" hidden>Thoát</button><button class="p" id="add">+ Thêm</button></div></div>
<div class="tabs"><button id="bT" data-t="T">Tổng hợp</button><button id="bL" data-t="L">Tiền vay</button><button id="bD" data-t="D">Tiền gửi</button><button id="bS" data-t="S">Chứng khoán</button></div>

<div id="tT"></div>
<div id="tL" hidden>
  <div class="card hero"><div class="sub">Tổng dư nợ gốc</div><div class="big" id="lP"></div>
    <div class="grid" style="margin-top:12px;grid-template-columns:repeat(2,1fr);gap:8px"><div><div class="sub">Lãi mỗi ngày</div><div class="v" id="lD"></div></div><div><div class="sub">Lãi phải trả mỗi tháng (30 ngày)</div><div class="v" id="lM"></div></div></div></div>
  <h2>Lịch thanh toán sắp tới</h2><div class="card" id="sched"></div>
  <h2>Các khoản vay</h2><div id="lList"></div>
  <details class="calc"><summary>Tính lãi theo ngày</summary>
  <div class="card">
    <label>Khoản vay</label><select id="cL"></select>
    <div class="grid"><div><label>Từ ngày</label><input type="date" id="cF"></div><div><label>Đến ngày</label><input type="date" id="cT"></div>
    <div><label>Dư nợ (VND)</label><input inputmode="numeric" data-m id="cP"></div><div><label>Lãi suất (%/năm)</label><input type="number" step="0.01" id="cR"></div></div>
    <div style="margin-top:12px"><div class="k">Số ngày: <b id="cN"></b> · Lãi/ngày: <b id="cD"></b></div><div class="big" id="cI"></div></div>
    <div class="note">Lãi = Dư nợ × lãi suất ÷ 365 × số ngày (tính ngày bắt đầu, không tính ngày kết thúc).</div>
  </div></details>
</div>

<div id="tD" hidden>
  <input id="q" type="search" placeholder="Tìm theo chủ sở hữu, tên, số tài khoản...">
  <div class="chips" id="chips"></div>
  <div class="card hero"><div style="display:flex;justify-content:space-between;align-items:baseline;gap:10px"><div class="sub" id="dN"></div><div class="big" id="dP" style="font-size:22px;white-space:nowrap"></div></div>
    <div class="hb"><div><div class="sub">Lãi đến hiện tại</div><div class="v" id="dA"></div></div><div><div class="sub">Lãi dự kiến cuối kỳ</div><div class="v" id="dE"></div></div><div><div class="sub">Lãi nhận mỗi ngày</div><div class="v" id="dDay"></div></div><div><div class="sub">Lãi nhận mỗi tháng</div><div class="v" id="dMon"></div></div></div></div>
  <div id="dList"></div>
  <details class="calc"><summary>Tính lãi theo ngày</summary>
  <div class="card">
    <label>Sổ tiết kiệm</label><select id="sL"></select>
    <div class="grid"><div><label>Từ ngày</label><input type="date" id="sF"></div><div><label>Đến ngày</label><input type="date" id="sT"></div>
    <div><label>Số tiền gốc (VND)</label><input inputmode="numeric" data-m id="sP"></div><div><label>Lãi suất (%/năm)</label><input type="number" step="0.01" id="sR"></div></div>
    <div style="margin-top:12px"><div class="k">Số ngày: <b id="sN"></b> · Lãi/ngày: <b id="sD"></b> · Lãi/tháng: <b id="sM"></b></div><div class="big" id="sI"></div></div>
    <div class="note">Lãi = Gốc × lãi suất ÷ 365 × số ngày. Chọn sổ để tự điền gốc, lãi suất, ngày hiệu lực và đáo hạn; có thể sửa ngày để tính đến ngày bất kỳ (ví dụ rút trước hạn).</div>
  </div></details>
</div>
<div id="tS" hidden>
  <div class="card hero"><div style="display:flex;justify-content:space-between;align-items:baseline;gap:10px"><div class="sub" id="kN"></div><div class="big" id="kM" style="font-size:22px;white-space:nowrap"></div></div>
  <div class="hb" style="grid-template-columns:repeat(3,1fr)"><div><div class="sub">Tổng giá trị vốn</div><div class="v" id="kC"></div></div><div><div class="sub">Lãi/Lỗ (VNĐ)</div><div class="v" id="kP"></div></div><div><div class="sub">Lãi/Lỗ (%)</div><div class="v" id="kQ"></div></div></div></div>
  <div id="kList"></div>
</div>
<div class="note">Dữ liệu lưu trên trình duyệt của bạn. Số liệu là ước tính, lãi thực tế theo ngân hàng.</div>
<div class="acts" style="align-items:center;flex-wrap:wrap"><button id="bx">Xuất JSON</button><button id="bi">Nhập JSON</button><input type="file" id="fi" accept="application/json,.json" hidden><span class="note" id="bm" style="margin:0"></span></div>
</main>

<dialog id="lg"><b>Đăng nhập myacc</b><label>Email</label><input id="lgE" type="email" autocomplete="username"><label>Mật khẩu</label><input id="lgP" type="password" autocomplete="current-password"><div class="note warn" id="lgM"></div><div class="acts"><button class="p" id="lgB">Đăng nhập</button></div></dialog>
<dialog id="dlg"><div class="hd"><b id="dT"></b><button id="dX">Đóng</button></div><div class="grid" id="dB"></div><div class="acts"><button class="p" id="dS">Lưu</button></div></dialog>

<script src="https://www.gstatic.com/firebasejs/10.12.2/firebase-app-compat.js"></script>
<script src="https://www.gstatic.com/firebasejs/10.12.2/firebase-database-compat.js"></script>
<script>
const $=id=>document.getElementById(id);
const fm=n=>Math.round(n).toLocaleString("vi-VN")+" ₫";
const ty=n=>{const a=Math.abs(n);if(a>=1e9)return (n/1e9).toFixed(2).replace(/\.?0+$/,"").replace(".",",")+" tỷ";if(a>=1e6)return (n/1e6).toFixed(1).replace(/\.?0+$/,"").replace(".",",")+" triệu";return fm(n)};
const nm=n=>fm(n).replace(" ₫","");
const num=s=>Number(String(s).replace(/[^\d]/g,""))||0;
const iso=d=>d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
const U=s=>{const[a,b,c]=s.split("-").map(Number);return Date.UTC(a,b-1,c)};
const days=(a,b)=>Math.round((U(b)-U(a))/864e5);
const dmy=s=>s?s.split("-").reverse().join("/"):"—";
const esc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const norm=s=>String(s).normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/đ/g,"d").toLowerCase();
const today=iso(new Date());$("today").textContent="Hôm nay: "+dmy(today);
const L=(id,name,acct,type,rate,principal,limit,accrued,open,due,nextInt,branch)=>({id,name,acct,type,rate,principal,limit,accrued,open,due,nextInt,branch});
const D=(id,owner,name,acct,principal,rate,term,start,due,accrued,expected,pay,renew)=>({id,owner,name,acct,principal,rate,term,start,due,accrued,expected,pay,renew});
const LS=[L("1","Thấu chi tín chấp tiêu dùng","400005510618","od",5.6,1152753685,1200000000,176861,"2026-10-13","2027-10-13","2027-01-15","PGD Hàng Chiếu"),
L("2","Thấu chi tiêu dùng BĐS","402005806040","od",5.6,1600000000,2000000000,245479,"2026-12-14","2027-12-14","2027-01-15","PGD Hàng Chiếu"),
L("3","Cho vay nhà DH","408004049542","term",6.1,2798062093,3000000000,4208618,"2025-11-12","2045-11-13","2027-01-05","CN Sở Giao dịch 1")];
const SD="Tiết kiệm siêu đặc quyền",OB="Ông bà ngoại";
const DS=[D("1","",SD,"607765966789",4e8,8.8,12,"2026-12-15","2027-12-15",0,35200000,"end","all"),
D("2","",SD,"600593412021",4e8,8.8,13,"2026-12-08","2028-01-08",675068,38189589,"end","none"),
D("3","My","my 1.2 6t","603729141336",12e8,8.88,6,"2026-12-15","2027-06-15",0,53134027,"month","none"),
D("4","",SD,"607572695664",16e7,8.7,6,"2026-10-30","2027-05-03",1754301,7055342,"end","all"),
D("5","My","2.my 1.2ty 6t","609052625526",12e8,9.36,6,"2026-10-14","2027-04-14",307726,56006136,"month","none"),
D("6",OB,"5.ong ba ngoai 100tr","605671190601",1e8,8.1,13,"2026-02-27","2027-03-27",6457808,8721369,"end","all"),
D("7",OB,"10. ong ba ngoai","601556741038",6e7,9.25,6,"2026-09-08","2027-03-08",1490137,2752191,"end","all"),
D("8","Dì Thoan","7.di Thoan","604603364409",32e7,8.1,12,"2026-02-27","2027-02-27",20664986,25920000,"end","all"),
D("9","Cụ 180 & bà ngoại","6.cu 180 va ba ngoai 50","604360680862",23e7,8.1,12,"2026-02-27","2027-02-27",14852959,18630000,"end","all"),
D("10","Bố","4.tiet kiem cua Bo 3042000","600775125206",3042000,7.8,12,"2026-02-23","2027-02-23",191771,237276,"end","all"),
D("11","My","1. my 6t","608706204348",5e8,8.64,6,"2026-07-02","2027-01-02",1538630,21777534,"month","principal")];
const LK="myacc-loans-v1",DK="myacc-deps-v1",STK="myacc-stocks-v1";
const SS=[{id:"1",code:"CTG",price:29.5,chg:-0.34,qty:8000,costTotal:284975000},{id:"2",code:"NLG",price:18.6,chg:-2.11,qty:3200,costTotal:93840000}];
const SF=[["code","Mã CK","t"],["price","Giá hiện tại (nghìn đồng)","r"],["chg","Thay đổi trong ngày (%)","r"],["qty","Khối lượng (CP)","m"],["costTotal","Tổng vốn (VND)","m"]];
function ld(k,s){try{const v=JSON.parse(localStorage.getItem(k)||"null");if(Array.isArray(v))return v}catch(e){}return s.map(x=>({...x}))}
function sv(k,v){try{localStorage.setItem(k,JSON.stringify(v))}catch(e){}if(fbRoot)fbRoot.child(k===LK?"loans":k===DK?"deps":"stocks").set(v).then(()=>{__ls=Date.now();st("☁ Đã lưu lúc "+new Date().toLocaleTimeString("vi-VN"))},e=>st("☁ Lỗi lưu: "+e.code))}
let __ls=0,fbRoot=null,loans=ld(LK,LS),deps=ld(DK,DS),stocks=ld(STK,SS),tab="T",q="",ow="",delArm=null,editing=null;
const openL=new Set(),openD=new Set(),openS=new Set();
const PAY={end:"Cuối kỳ",month:"Hàng tháng"},REN={none:"Không quay vòng",all:"Tự động quay vòng gốc và lãi",principal:"Tự động quay vòng gốc"};
const LF=[["name","Tên gợi nhớ","t"],["acct","Số tài khoản","t"],["type","Loại","s",{od:"Thấu chi",term:"Vay trả góp"}],["rate","Lãi suất (%/năm)","r"],["principal","Dư nợ gốc","m"],["limit","Hạn mức / vay ban đầu","m"],["accrued","Lãi cộng dồn tạm tính","m"],["open","Ngày mở","d"],["due","Ngày đáo hạn","d"],["nextInt","Ngày trả lãi tiếp theo","d"],["branch","Chi nhánh","t"]];
const DF=[["owner","Chủ sở hữu","t"],["name","Tên tiết kiệm","t"],["acct","Số tài khoản","t"],["principal","Số tiền gốc","m"],["rate","Lãi suất (%/năm)","r"],["term","Kỳ hạn (tháng)","r"],["start","Ngày hiệu lực","d"],["due","Ngày đáo hạn","d"],["accrued","Lãi đến hiện tại","m"],["expected","Lãi dự kiến cuối kỳ","m"],["pay","Trả lãi","s",PAY],["renew","Tái tục","s",REN]];
const rem=s=>{if(!s)return"";const n=days(today,s);return n>=0?`(còn ${n} ngày)`:`(quá hạn ${-n} ngày)`};
const bar=(a,b,dep)=>{if(!a||!b)return"";const t=days(a,b),e=days(a,today),pc=t>0?Math.min(100,Math.max(0,e/t*100)):0,c=days(today,b)<=30?"var(--wa)":"var(--ac)";return `<div style="height:12px;background:var(--card);border-radius:99px;overflow:hidden;margin-top:8px"><div style="width:${pc}%;height:100%;background:${c};border-radius:99px"></div></div><div style="display:flex;justify-content:space-between;font-size:11px;margin-top:3px"><span>${dmy(a)}</span><span>Đã qua ${Math.max(0,e)}/${t} ngày${dep?" - "+rem(b).replace(/[()]/g,""):" ("+pc.toFixed(0)+"%)"}</span><span>${dmy(b)}</span></div>`};
const banner=(a,b,pre="",dep)=>`<div style="margin:8px 0;padding:8px 10px;border-radius:10px;background:var(--ac2);color:var(--ac)">${pre}${dep?"":`<b>Đáo hạn: ${dmy(b)}</b> ${rem(b).replace("(","· ").replace(")","")}`}${bar(a,b,dep)}</div>`;
const row=(a,b)=>`<div class="row"><span>${a}</span><span>${b}</span></div>`;
const col=(k,v)=>`<div><div class="k">${k}</div><div class="v">${v}</div></div>`;
const acts=(k,id)=>`<div class="acts"><button data-k="${k}" data-e="${id}">Sửa</button><button data-k="${k}" data-d="${id}">${delArm===k+id?"Bấm lần nữa để xóa":"Xóa"}</button></div>`;
const daily=l=>l.principal*l.rate/100/365;

function rL(){
  loans.sort((a,b)=>(a.due||"9999").localeCompare(b.due||"9999"));
  let tP=0,tD=0,tA=0,tLim=0;const pays=[];
  loans.forEach(l=>{const d=daily(l);tP+=l.principal;tD+=d;if(l.type==="od"){tA+=Math.max(0,l.limit-l.principal);tLim+=l.limit}
    if(l.nextInt)pays.push({date:l.nextInt,l,amt:l.accrued+d*Math.max(0,days(today,l.nextInt))})});
  $("lP").textContent=fm(tP);$("lD").textContent=fm(tD);$("lM").textContent=fm(tD*30);
  pays.sort((a,b)=>a.date.localeCompare(b.date));const g={};pays.forEach(p=>(g[p.date]=g[p.date]||[]).push(p));
  $("sched").innerHTML=Object.keys(g).map(dt=>`<div class="pay"><div class="hd"><b>${dmy(dt)} <span class="sub">${rem(dt)}</span></b><b>${fm(g[dt].reduce((s,p)=>s+p.amt,0))}</b></div>`+g[dt].map(p=>`<div class="sub" style="display:flex;justify-content:space-between"><span>Lãi · ${esc(p.l.name)}</span><span>${fm(p.amt)}</span></div>`).join("")+`</div>`).join("")||'<span class="sub">Chưa có lịch.</span>';
  $("lList").innerHTML=loans.map(l=>{
    const d=daily(l),used=l.limit?Math.min(100,l.principal/l.limit*100):0,dn=l.nextInt?days(today,l.nextInt):null,estI=l.accrued+d*Math.max(0,dn||0),open=openL.has(l.id);
    return `<div class="card" data-k="L" data-id="${l.id}" style="cursor:pointer"><div class="hd"><b>${esc(l.name)}<span class="tag">${l.type==="od"?"Thấu chi":"Trả góp"}</span></b><span class="sub">${esc(l.acct)}</span></div>
    ${banner(l.open,l.due)}
    <div class="bi">${col("Lãi suất",l.rate+"%")}${col("Trả lãi tiếp theo",dmy(l.nextInt)+` <span class="k ${dn!==null&&dn<0?"warn":""}" style="font-weight:400">${rem(l.nextInt)}</span>`)}${col(l.type==="od"?"Đã dùng / hạn mức":"Dư nợ / vay ban đầu",ty(l.principal)+" / "+ty(l.limit)+` <span class="k" style="font-weight:400">(${used.toFixed(1)}%)</span>`)}${col("Số tiền lãi",fm(estI))}</div>
    <div class="dt ${open?"on":""}"><div class="big" style="font-size:22px">${fm(l.principal)}</div><div class="bar"><i style="width:${used}%"></i></div>
    <div class="sub">${l.type==="od"?"Đã dùng "+used.toFixed(1)+"% hạn mức "+fm(l.limit):"Vay ban đầu "+fm(l.limit)}</div><div style="margin-top:8px">
    ${row("Lãi suất",l.rate+"%/năm")}${row("Lãi mỗi ngày","<b>"+fm(d)+"</b>")}${row("Lãi 30 ngày",fm(d*30))}${row("Lãi cộng dồn tạm tính",fm(l.accrued))}${l.nextInt?row("Lãi dự kiến đến "+dmy(l.nextInt),fm(estI)):""}${l.type==="od"?row("Thấu chi khả dụng",fm(l.limit-l.principal)):""}${row("Ngày mở",dmy(l.open))}${row("Chi nhánh",esc(l.branch||"—"))}</div>${acts("L",l.id)}</div></div>`}).join("");
  $("cL").innerHTML=loans.map(l=>`<option value="${l.id}">${esc(l.name)}</option>`).join("")+'<option value="">Tự nhập</option>';fillCalc();
}
function addM(s,k){const[a,b,c]=s.split("-").map(Number),t=new Date(Date.UTC(a,b-1+k,1)),last=new Date(Date.UTC(t.getUTCFullYear(),t.getUTCMonth()+1,0)).getUTCDate();return t.getUTCFullYear()+"-"+String(t.getUTCMonth()+1).padStart(2,"0")+"-"+String(Math.min(c,last)).padStart(2,"0")}
function nextPay(d){if(d.pay!=="month"||!d.start||!d.due)return d.due;for(let k=1;k<=240;k++){const s=addM(d.start,k);if(s>=d.due)return d.due;if(s>=today)return s}return d.due}
function rD(){
  deps.sort((a,b)=>(a.due||"9999").localeCompare(b.due||"9999"));
  const O=d=>d.owner||"Chưa gán",owners=[...new Set(deps.map(O))].sort();
  $("chips").innerHTML=[["","Tất cả ("+deps.length+")"],...owners.map(o=>[o,o+" ("+deps.filter(d=>O(d)===o).length+")"])].map(([v,t])=>`<button data-o="${esc(v)}" class="${ow===v?"p":""}">${esc(t)}</button>`).join("");
  const f=deps.filter(d=>(!ow||O(d)===ow)&&(!q||norm([d.owner,d.name,d.acct,d.principal].join(" ")).includes(norm(q))));
  const S=k=>f.reduce((s,d)=>s+(d[k]||0),0);
  $("dN").textContent="Tổng gốc · "+f.length+" tài khoản"+(ow?" · Chủ sở hữu: "+ow:"");$("dP").textContent=fm(S("principal"));$("dA").textContent=ty(S("accrued"));$("dE").textContent=ty(S("expected"));const dy=f.reduce((s,d)=>s+d.principal*d.rate/100/365,0);$("dDay").textContent=ty(dy);$("dMon").textContent=ty(f.reduce((s,d)=>s+d.principal*d.rate/100/12,0));
  $("dList").innerHTML=f.map(d=>{const open=openD.has(d.id);
    return `<div class="card" data-k="D" data-id="${d.id}" style="cursor:pointer"><div class="hd"><b>${esc(d.name)}<span class="tag">${esc(O(d))}</span></b><span class="sub">${esc(d.acct)}</span></div>
    ${banner(d.start,d.due,`<b>Số tiền gốc: ${fm(d.principal)} · Lãi suất: ${d.rate}%/năm</b><br>`,1)}
    <div class="bi s">${col("Lãi hàng tháng",nm(d.principal*d.rate/100/12)+(d.pay==="month"?"":` <span class="k" style="font-weight:400">(tích lũy)</span>`))}${col("Trả lãi tiếp theo",dmy(nextPay(d))+` <span class="k" style="font-weight:400">${rem(nextPay(d))}</span>`)}${col("Lãi đến hiện tại",nm(d.accrued))}${col("Lãi cuối kỳ",nm(d.expected))}</div>
    <div class="dt ${open?"on":""}">${row("Số tiền gốc",fm(d.principal))}${row("Chủ sở hữu",esc(O(d)))}${row("Lãi suất",d.rate+"%/năm")}${row("Kỳ hạn",d.term+" tháng")}${row("Lãi mỗi ngày",fm(d.principal*d.rate/100/365))}${row("Lãi tính theo ngày đến hôm nay",fm(d.principal*d.rate/100/365*Math.max(0,Math.min(days(d.start,today),days(d.start,d.due)))))}${row("Trả lãi tiếp theo",dmy(nextPay(d)))}${row("Lãi đến hiện tại",fm(d.accrued))}${row("Lãi dự kiến cuối kỳ",fm(d.expected))}${row("Gốc + lãi cuối kỳ",fm(d.principal+d.expected))}${row("Ngày hiệu lực",dmy(d.start))}${row("Ngày đáo hạn",dmy(d.due))}${row("Trả lãi",PAY[d.pay]||"—")}${row("Tái tục",REN[d.renew]||"—")}${acts("D",d.id)}</div></div>`}).join("")||'<div class="card sub">Không tìm thấy tài khoản phù hợp.</div>';
}
function rS(){
  const mvF=s=>s.price*1000*s.qty,sg=n=>(n>0?"+":"")+fm(n),cl=n=>n<0?"var(--lo)":n>0?"var(--gn)":"inherit",pc=n=>(n>0?"+":"")+n.toFixed(2)+"%";
  stocks.sort((a,b)=>mvF(b)-mvF(a));
  const M=stocks.reduce((t,s)=>t+mvF(s),0),C=stocks.reduce((t,s)=>t+s.costTotal,0),P=M-C;
  $("kN").textContent="Giá trị thị trường · "+stocks.length+" mã";$("kM").textContent=fm(M);$("kC").textContent=fm(C);$("kP").textContent=sg(P);$("kQ").textContent=pc(C?P/C*100:0);
  $("kList").innerHTML=stocks.map(s=>{const mv=mvF(s),pl=mv-s.costTotal,pp=s.costTotal?pl/s.costTotal*100:0,cps=s.qty?s.costTotal/s.qty/1000:0,open=openS.has(s.id);
    return `<div class="card" data-k="S" data-id="${s.id}" style="cursor:pointer"><div class="hd"><b>${esc(s.code)}<span class="tag" style="color:${cl(s.chg)}">${pc(s.chg)} hôm nay</span></b><span class="sub">${s.qty.toLocaleString("vi-VN")} CP</span></div>
    <div style="margin:8px 0;padding:8px 10px;border-radius:10px;background:var(--ac2);color:var(--ac)"><b>Giá hiện tại: ${s.price.toFixed(2)} · Giá vốn: ${cps.toFixed(2)}</b></div>
    <div class="bi s">${col("Giá trị thị trường",nm(mv))}${col("Lãi/Lỗ (%)",`<span style="color:${cl(pl)}">${pc(pp)}</span>`)}${col("Lãi/Lỗ (VNĐ)",`<span style="color:${cl(pl)}">${sg(pl).replace(" ₫","")}</span>`)}</div>
    <div class="dt ${open?"on":""}">${row("Mã chứng khoán",esc(s.code))}${row("Giá hiện tại",s.price.toFixed(2)+" (nghìn đồng)")}${row("Thay đổi trong ngày",`<span style="color:${cl(s.chg)}">${pc(s.chg)}</span>`)}${row("Khối lượng",s.qty.toLocaleString("vi-VN")+" CP")}${row("Giá vốn",cps.toFixed(2)+" (nghìn đồng)")}${row("Tổng vốn",fm(s.costTotal))}${row("Giá trị thị trường",fm(mv))}${row("Lãi/Lỗ",`<span style="color:${cl(pl)}">${sg(pl)} (${pc(pp)})</span>`)}${acts("S",s.id)}</div></div>`}).join("")||'<div class="card sub">Chưa có mã nào.</div>';
}
function rT(){
  const fm=ty,nm=ty; // tab Tổng hợp: hiển thị số dạng triệu/tỷ
  const S=(a,f)=>a.reduce((t,x)=>t+f(x),0);
  const my=deps.filter(d=>(d.owner||"").trim().toLowerCase()==="my");
  const dep=S(my,d=>d.principal),depI=S(my,d=>d.accrued),depD=S(my,d=>d.principal*d.rate/100/365);
  const stk=S(stocks,s=>s.price*1000*s.qty),stkC=S(stocks,s=>s.costTotal);
  const ln=S(loans,l=>l.principal),lnI=S(loans,l=>l.accrued),lnD=S(loans,daily);
  const od=loans.filter(l=>l.type==="od"),odR=S(od,l=>Math.max(0,l.limit-l.principal)),odL=S(od,l=>l.limit);
  const as=dep+stk,net=ln-as,cov=ln?Math.min(100,as/ln*100):100,pl=stk-stkC;
  const lo=n=>n<0?"var(--lo)":n>0?"var(--gn)":"inherit";
  const sec=(t,tabk,total,rows)=>`<div class="card"><div class="hd"><b>${t}</b><b>${fm(total)}</b></div><div style="margin-top:6px">${rows.map(r=>row(r[0],r[1])).join("")}</div><div class="acts"><button data-t="${tabk}">Xem chi tiết</button></div></div>`;
  $("tT").innerHTML=`<div class="card hero"><div style="display:flex;justify-content:space-between;align-items:baseline;gap:10px"><div class="sub">${net>0?"Còn nợ ròng hiện tại":"Dư ròng (tài sản vượt nợ)"}</div><div class="big" style="font-size:24px;white-space:nowrap">${fm(Math.abs(net))}</div></div>
  <div style="height:10px;background:color-mix(in srgb,var(--on) 25%,transparent);border-radius:99px;overflow:hidden;margin-top:10px"><div style="width:${cov}%;height:100%;background:var(--on);border-radius:99px"></div></div>
  <div class="sub" style="margin-top:4px">Tài sản (gửi + chứng khoán) bù được ${cov.toFixed(1)}% dư nợ vay</div>
  <div class="hb" style="grid-template-columns:repeat(4,1fr)"><div><div class="sub">Tiền gửi (My)</div><div class="v">${nm(dep)}</div></div><div><div class="sub">Chứng khoán</div><div class="v">${nm(stk)}</div></div><div><div class="sub">Tiền vay</div><div class="v">${nm(ln)}</div></div><div><div class="sub">Thấu chi còn lại</div><div class="v">${ty(odR)} / ${ty(odL)}</div></div></div></div>
  <div class="note" style="margin:-4px 0 12px">Còn nợ = Tiền vay − (Tiền gửi + Chứng khoán). Dùng dư nợ gốc, tổng gốc tiền gửi và giá trị thị trường chứng khoán; chưa cộng lãi. Tiền gửi chỉ tính các sổ có chủ sở hữu là "My".</div>
  ${sec("Tiền vay","L",ln,[["Số khoản vay",loans.length],["Lãi cộng dồn tạm tính",fm(lnI)],["Lãi phải trả mỗi ngày",fm(lnD)],["Lãi 30 ngày",fm(lnD*30)]])}
  ${sec("Tiền gửi (chủ sở hữu My)","D",dep,[["Số sổ tiết kiệm của My",my.length],["Lãi đến hiện tại",fm(depI)],["Lãi nhận mỗi ngày",fm(depD)],["Lãi nhận mỗi tháng",fm(S(my,d=>d.principal*d.rate/100/12))]])}
  ${sec("Chứng khoán","S",stk,[["Số mã",stocks.length],["Tổng vốn",fm(stkC)],["Lãi/Lỗ",`<span style="color:${lo(pl)}">${(pl>0?"+":"")+fm(pl)} (${(stkC?pl/stkC*100:0).toFixed(2)}%)</span>`]])}`;
}
function render(){$("tT").hidden=tab!=="T";$("add").hidden=tab==="T";$("bT").className=tab==="T"?"p":"";$("tL").hidden=tab!=="L";$("tD").hidden=tab!=="D";$("tS").hidden=tab!=="S";$("bL").className=tab==="L"?"p":"";$("bD").className=tab==="D"?"p":"";$("bS").className=tab==="S"?"p":"";tab==="T"?rT():tab==="L"?rL():tab==="D"?(rD(),sOpts()):rS()}

document.addEventListener("click",e=>{
  const t=e.target.closest("[data-t]");if(t){tab=t.dataset.t;render();return}
  const o=e.target.closest("[data-o]");if(o){ow=o.dataset.o;render();return}
  const b=e.target.closest("button[data-e],button[data-d]");
  if(b){const k=b.dataset.k,id=b.dataset.e||b.dataset.d;
    if(b.dataset.e)openDlg(k,id);
    else if(delArm===k+id){if(k==="L"){loans=loans.filter(x=>x.id!==id);sv(LK,loans)}else if(k==="D"){deps=deps.filter(x=>x.id!==id);sv(DK,deps)}else{stocks=stocks.filter(x=>x.id!==id);sv(STK,stocks)}delArm=null;render()}
    else{delArm=k+id;render()}return}
  const c=e.target.closest(".card[data-k]");
  if(c&&!e.target.closest(".dt")){const s=c.dataset.k==="L"?openL:c.dataset.k==="D"?openD:openS,id=c.dataset.id;s.has(id)?s.delete(id):s.add(id);render()}
});
$("q").addEventListener("input",e=>{q=e.target.value;rD()});
$("add").onclick=()=>openDlg(tab,null);$("dX").onclick=()=>$("dlg").close();
function openDlg(k,id){
  editing={k,id};const cfg=k==="L"?LF:k==="D"?DF:SF,arr=k==="L"?loans:k==="D"?deps:stocks;
  const l=arr.find(x=>x.id===id)||(k==="L"?{type:"od",rate:5.6,open:today}:k==="D"?{pay:"end",renew:"none",start:today}:{chg:0});
  $("dB").innerHTML=cfg.map(([key,lb,ty_,opts])=>{const v=l[key]??"";
    const inp=ty_==="s"?`<select id="f_${key}">${Object.entries(opts).map(([a,b])=>`<option value="${a}" ${a===v?"selected":""}>${b}</option>`).join("")}</select>`:
    `<input id="f_${key}" ${ty_==="m"?'data-m inputmode="numeric"':ty_==="d"?'type="date"':ty_==="r"?'type="number" step="0.01"':""} value="${ty_==="m"&&v!==""?Number(v).toLocaleString("vi-VN"):esc(v)}">`;
    return `<div><label>${lb}</label>${inp}</div>`}).join("");
  $("dT").textContent=id?"Sửa":"Thêm";$("dlg").showModal();
}
$("dS").onclick=()=>{
  const {k,id}=editing,cfg=k==="L"?LF:k==="D"?DF:SF,o={};
  cfg.forEach(([key,,t])=>{const v=$("f_"+key).value;o[key]=t==="m"?num(v):t==="r"?Number(v)||0:v});
  let arr=k==="L"?loans:k==="D"?deps:stocks;
  if(id)arr=arr.map(x=>x.id===id?{...x,...o}:x);else{o.id=String(Date.now());arr=[...arr,o]}
  if(k==="L"){loans=arr;sv(LK,loans)}else if(k==="D"){deps=arr;sv(DK,deps)}else{stocks=arr;sv(STK,stocks)}
  $("dlg").close();render();
};
document.addEventListener("input",e=>{if(e.target.dataset&&"m"in e.target.dataset){const n=num(e.target.value);e.target.value=n?n.toLocaleString("vi-VN"):"";if(e.target.id==="cP")calc();if(e.target.id==="sP")sCalc()}});
function fillCalc(){
  const l=loans.find(x=>x.id===$("cL").value);
  if(l){$("cP").value=l.principal.toLocaleString("vi-VN");$("cR").value=l.rate}
  if(!$("cF").value)$("cF").value=today;
  if(!$("cT").value||l&&l.nextInt)$("cT").value=(l&&l.nextInt)||today;calc();
}
function calc(){const p=num($("cP").value),r=Number($("cR").value)||0,f=$("cF").value,t=$("cT").value,n=f&&t?Math.max(0,days(f,t)):0,d=p*r/100/365;
  $("cN").textContent=n;$("cD").textContent=fm(d);$("cI").textContent=fm(d*n)}
$("cL").onchange=()=>{$("cT").value="";fillCalc()};
["cF","cT","cR"].forEach(i=>$(i).addEventListener("input",calc));
function sOpts(){const cur=$("sL").value;$("sL").innerHTML=deps.map(d=>`<option value="${d.id}">${esc((d.owner||"Chưa gán")+" · "+d.name)}</option>`).join("")+'<option value="">Tự nhập</option>';if((cur&&deps.some(d=>d.id===cur))||(cur===""&&$("sP").value)){$("sL").value=cur;sCalc()}else sFill()}
function sFill(){const d=deps.find(x=>x.id===$("sL").value);if(d){$("sP").value=d.principal.toLocaleString("vi-VN");$("sR").value=d.rate;$("sF").value=d.start;$("sT").value=d.due}sCalc()}
function sCalc(){const p=num($("sP").value),r=Number($("sR").value)||0,f=$("sF").value,t=$("sT").value,n=f&&t?Math.max(0,days(f,t)):0,d=p*r/100/365;$("sN").textContent=n;$("sD").textContent=fm(d);$("sM").textContent=fm(p*r/100/12);$("sI").textContent=fm(d*n)}
const bmsg=t=>{$("bm").textContent=t};
$("bx").onclick=()=>{const b=new Blob([JSON.stringify({app:"myacc",loans,deps},null,2)],{type:"application/json"}),a=document.createElement("a");a.href=URL.createObjectURL(b);a.download="myacc-"+today+".json";document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),1000);bmsg("Đã xuất file.")};
$("bi").onclick=()=>$("fi").click();
$("fi").onchange=e=>{const f=e.target.files[0];e.target.value="";if(!f)return;const r=new FileReader();r.onload=()=>{try{const o=JSON.parse(r.result),ok=a=>Array.isArray(a)&&a.every(x=>x&&typeof x==="object"&&x.id!=null);if(!ok(o.loans)||!ok(o.deps))throw 0;loans=o.loans;deps=o.deps;sv(LK,loans);sv(DK,deps);openL.clear();openD.clear();render();bmsg("Đã nhập "+loans.length+" khoản vay, "+deps.length+" sổ tiết kiệm.")}catch(x){bmsg("File không hợp lệ, dữ liệu giữ nguyên.")}};r.onerror=()=>bmsg("Không đọc được file.");r.readAsText(f)};
$("sL").onchange=sFill;["sF","sT","sR"].forEach(i=>$(i).addEventListener("input",sCalc));
// ===== FIREBASE (không cần đăng nhập): dán databaseURL của bạn vào đây =====
const FIREBASE_CONFIG={databaseURL:"https://accountmanager-9cc2e-default-rtdb.asia-southeast1.firebasedatabase.app"};
const DB_PATH="myacc-JKeMlMerBZFLXgtx"; // đường dẫn bí mật, phải trùng với Rules
const st=t=>{$("fbs").textContent=t};
if(FIREBASE_CONFIG.databaseURL&&window.firebase){
  firebase.initializeApp(FIREBASE_CONFIG);
  const r=firebase.database().ref(DB_PATH);fbRoot=r;st("☁ Đang tải...");
  r.on("value",snap=>{const v=snap.val();
    if(v===null){r.set({init:true,loans,deps,stocks});return}
    loans=Object.values(v.loans||{});deps=Object.values(v.deps||{});if(v.stocks===undefined)r.child("stocks").set(stocks);else stocks=Object.values(v.stocks);
    if(Date.now()-__ls>3000)st("☁ Đã đồng bộ");render()},e=>st("☁ Lỗi: "+e.code));
}else st("Lưu cục bộ");
render();
</script>
</body>
</html>

````

## 10. Lưu dữ liệu bằng Firebase Realtime Database, không cần đăng nhập (myacc-firebase.html)
- Dùng Firebase SDK (compat 10.12.2: app + database) ghi/đọc tại đường dẫn bí mật `myacc-JKeMlMerBZFLXgtx`; mọi thay đổi được ghi lên cloud và đồng bộ thời gian thực giữa các thiết bị. Lần đầu, dữ liệu hiện có được tải lên làm dữ liệu gốc.
- Chỉ cần `databaseURL` trong `FIREBASE_CONFIG`; để trống thì chạy chế độ lưu cục bộ.
- Rules (không cần đăng nhập, chỉ mở đúng đường dẫn bí mật): `{ "rules": { "myacc-JKeMlMerBZFLXgtx": { ".read": true, ".write": true } } }`
- Rủi ro: ai biết `databaseURL` và đường dẫn bí mật (có trong mã nguồn trang) đều đọc/ghi/xóa được dữ liệu. Không đưa link trang công khai; nên xuất bản sao lưu định kỳ.
- Không chạy được trong artifact của claude.ai (bị chặn kết nối ra ngoài); phải tự host hoặc chạy `python3 -m http.server`.

## 11. Tab Chứng khoán (từ ck.md)
- Thêm tab thứ 3 "Chứng khoán"; dữ liệu lưu ở `stocks` (Firebase) / `myacc-stocks-v1` (cục bộ). Nếu cơ sở dữ liệu cũ chưa có `stocks`, trang tự đẩy dữ liệu mẫu lên.
- Mỗi mã: `code`, `price` (nghìn đồng), `chg` (% trong ngày), `qty` (CP), `costTotal` (tổng vốn VND). Giá vốn/CP = costTotal ÷ qty ÷ 1000; giá trị thị trường = price × 1000 × qty; lãi/lỗ = thị trường − tổng vốn.
- Dữ liệu mẫu: CTG giá 29,50, -0,34%, 8.000 CP, tổng vốn 284.975.000; NLG giá 18,60, -2,11%, 3.200 CP, tổng vốn 93.840.000. Kiểm tra: tổng vốn 378.815.000, thị trường 295.520.000, lãi/lỗ -83.295.000 (-21,99%).
- Thẻ tổng: "Giá trị thị trường · N mã" + số tiền; hàng 3 cột Tổng giá trị vốn | Lãi/Lỗ (VNĐ) | Lãi/Lỗ (%). Thẻ mã: dải đầu xanh đậm (mã + % hôm nay + số CP, dòng "Giá hiện tại · Giá vốn"), hàng 3 cột Giá trị thị trường | Lãi/Lỗ (%) | Lãi/Lỗ (VNĐ) (lỗ màu đỏ, lãi màu xanh), bấm để xem chi tiết và Sửa/Xóa. Sắp theo giá trị thị trường giảm dần.

## 12. Tab Tổng hợp (tab đầu tiên, mở mặc định)
- Mọi số tiền ở tab này hiển thị dạng triệu/tỷ (hàm `ty`). Lấy số liệu từ 3 tab còn lại, tự cập nhật khi dữ liệu đổi (kể cả từ Firebase). Nút "+ Thêm" bị ẩn ở tab này.
- Công thức: **Còn nợ = Tiền vay (dư nợ gốc) − (Tiền gửi của My (tổng gốc, chỉ các sổ có chủ sở hữu "My") + Chứng khoán (giá trị thị trường))**. Nếu âm thì hiện "Dư ròng (tài sản vượt nợ)". Chưa cộng lãi vào công thức.
- Thẻ đầu: số còn nợ ròng (số lớn), thanh "Tài sản bù được X% dư nợ vay", hàng 4 cột Tiền gửi | Chứng khoán | Tiền vay | Thấu chi còn lại (dạng "447,2 triệu / 3,2 tỷ": hạn mức còn lại / tổng hạn mức, chỉ các khoản thấu chi).
- Dưới là 3 thẻ Tiền vay / Tiền gửi / Chứng khoán với tổng và vài chỉ số (lãi cộng dồn, lãi mỗi ngày, lãi 30 ngày/tháng, lãi/lỗ) và nút "Xem chi tiết" chuyển sang tab tương ứng.
