# Quản lý khoản vay (myln) – Bản thiết kế để làm lại

Một trang HTML đơn (1 file, không thư viện ngoài) để theo dõi các tài khoản vay/thấu chi: tổng hợp tiền lãi, lịch trả lãi, tính lãi theo ngày. Dữ liệu lưu bằng `localStorage` (khóa `loans-v1`).

## 1. Cách dùng lại
- Cách nhanh: gửi cho Claude file này kèm câu "Dựng lại trang này và publish thành artifact". Mục 8 chứa mã nguồn đầy đủ.
- Cách làm từ đầu: dùng mục 2–7 như một prompt yêu cầu.

## 2. Dữ liệu ban đầu (từ ảnh app ngân hàng)
| Trường | Thấu chi tín chấp | Thấu chi BĐS | Vay nhà |
|---|---|---|---|
| Số tài khoản | 400005510618 | 402005806040 | 408004049542 |
| Loại | od (thấu chi) | od | term (trả góp) |
| Lãi suất | 5,6%/năm | 5,6% | 6,1% |
| Dư nợ gốc | 1.152.753.685 | 1.600.000.000 | 2.798.062.093 |
| Hạn mức / vay ban đầu | 1.200.000.000 | 2.000.000.000 | 3.000.000.000 |
| Lãi cộng dồn tạm tính | 176.861 | 245.479 | 4.208.618 |
| Ngày mở | 13/10/2026 | 14/12/2026 | 12/11/2025 |
| Ngày đáo hạn | 13/10/2027 | 14/12/2027 | 13/11/2045 |
| Ngày trả lãi tiếp theo | 15/01/2027 | 15/01/2027 | 05/01/2027 |
| Chi nhánh | PGD Hàng Chiếu | PGD Hàng Chiếu | CN Sở Giao dịch 1 |

## 3. Quy tắc tính toán
- Lãi mỗi ngày = Dư nợ × Lãi suất ÷ 100 ÷ 365 (khớp với số lãi cộng dồn trong app).
- Lãi 30 ngày = Lãi mỗi ngày × 30.
- Lãi dự kiến đến ngày trả lãi = Lãi cộng dồn + Lãi mỗi ngày × số ngày còn lại đến ngày trả lãi (không âm).
- Ước tính phải trả hàng tháng = tổng lãi 30 ngày của mọi khoản. **Không tính gốc.**
- Máy tính lãi: Dư nợ × lãi suất ÷ 365 × số ngày (tính ngày bắt đầu, không tính ngày kết thúc).
- Thanh tiến độ đáo hạn = số ngày đã qua (từ ngày mở đến hôm nay) ÷ tổng số ngày (ngày mở → đáo hạn).

## 4. Bố cục trang (từ trên xuống)
1. Tiêu đề "Quản lý khoản vay" + dòng ngày hôm nay + nút "+ Thêm".
2. Thẻ nổi bật (màu xanh đậm): Tổng dư nợ gốc (số lớn), Lãi mỗi ngày, Lãi cộng dồn tạm tính.
3. Thẻ "Ước tính tiền lãi phải trả mỗi tháng (30 ngày)" – chỉ một số lớn.
4. "Lịch thanh toán sắp tới": gom theo ngày trả lãi, mỗi ngày có tổng tiền lãi, số ngày còn lại (hoặc quá hạn), và dòng chi tiết từng khoản. Chỉ có mục Lãi, không có gốc.
5. "Các khoản vay": danh sách thẻ (mục 5).
6. "Tính lãi theo ngày": chọn khoản vay (hoặc "Tự nhập"), từ ngày, đến ngày, dư nợ, lãi suất → hiện số ngày, lãi/ngày, tổng lãi.
7. Ghi chú cuối trang: dữ liệu lưu trên trình duyệt, số liệu là ước tính.

## 5. Thẻ khoản vay
- **Sắp xếp:** theo ngày đáo hạn sớm nhất lên trước.
- **Luôn hiện:**
  - Tên + nhãn loại (Thấu chi / Trả góp) + số tài khoản.
  - Khung đáo hạn: "Đáo hạn: dd/mm/yyyy · còn N ngày" kèm thanh tiến độ (nền xanh nhạt, thanh xanh; còn ≤ 30 ngày thì thanh màu cam), dưới thanh có ngày mở (trái), "Đã qua X/Y ngày (Z%)" (giữa), ngày đáo hạn (phải).
  - Một hàng 4 cột ngăn bằng thanh dọc mỏng `|`, luôn nằm trên một hàng: **Lãi suất | Trả lãi tiếp theo (dd/mm/yyyy (còn N ngày)) | Đã dùng / hạn mức (dạng tỷ/triệu, kèm %) | Số tiền lãi (lãi dự kiến đến kỳ trả)**.
  - Với vay trả góp nhãn cột 3 là "Dư nợ / vay ban đầu".
  - Dạng rút gọn: ≥ 1 tỷ → tối đa 2 số thập phân, bỏ số 0 thừa, dấu phẩy thập phân (1,15 tỷ; 2 tỷ); ≥ 1 triệu → 1 số thập phân.
- **Bấm vào thẻ để mở chi tiết** (không có chữ "Xem chi tiết/Thu gọn"; bấm vùng chi tiết thì không đóng; trạng thái mở được giữ khi render lại): dư nợ đầy đủ, thanh mức đã dùng + câu "Đã dùng 96.1% hạn mức …", Lãi suất, Lãi mỗi ngày, Lãi 30 ngày, Lãi cộng dồn tạm tính, Lãi dự kiến đến ngày trả lãi, Thấu chi khả dụng (chỉ thấu chi), Ngày mở, Chi nhánh, nút Sửa / Xóa (Xóa phải bấm 2 lần, không dùng `confirm()`).

## 6. Form thêm/sửa (dialog)
Tên gợi nhớ, số tài khoản, loại (od/term), lãi suất, dư nợ gốc, hạn mức/vay ban đầu, lãi cộng dồn, ngày mở, ngày đáo hạn, ngày trả lãi tiếp theo, chi nhánh. Ô tiền tự định dạng dấu chấm ngàn. **Không có** trường gốc trả mỗi kỳ.

## 7. Giao diện và kỹ thuật
- Tiếng Việt, mobile-first, `max-width: 760px`, thẻ bo góc 16px, tông xanh lá đậm (`--ac:#1d4a40`), nền `#f3f5f4`.
- Hỗ trợ chế độ sáng/tối bằng biến CSS và `prefers-color-scheme`; có safe-area cho điện thoại.
- Không dùng `alert/confirm/prompt`. `localStorage` bọc try/catch. Định dạng số `toLocaleString("vi-VN")`, ngày dd/mm/yyyy.
- Khi publish dạng artifact: một file `.html`, thêm `<meta name="claude:search">`, favicon 🏦.

## 7.1. Lỗi đã gặp và cách tránh (quan trọng khi làm lại)
- **Đọc số tiền kiểu Việt Nam:** `toLocaleString("vi-VN")` dùng dấu chấm ngăn hàng nghìn (`1.152.753.685`). Hàm đọc số phải bỏ MỌI ký tự không phải chữ số: `const num=s=>Number(String(s).replace(/[^\d]/g,""))||0;`. Nếu giữ dấu chấm lại, kết quả là NaN → 0, làm máy tính lãi luôn ra 0 ₫ và form Sửa lưu số tiền về 0. Lãi suất (số thập phân) dùng ô `type=number`, đọc bằng `Number()`, không dùng hàm này.
- Mọi ô tiền cần định dạng lại khi gõ (`input` event) bằng hàm trên.
- Không dùng `confirm()`/`alert()` trong trang đã publish; nút Xóa dùng cơ chế bấm 2 lần.

## 7.2. Lịch sử yêu cầu (thứ tự đã làm)
1. Tạo trang quản lý khoản vay: tổng hợp, lãi theo ngày, lịch thanh toán.
2. Bỏ phần gốc phải trả; chỉ tính lãi; sắp xếp theo ngày đáo hạn; ghi rõ ngày đáo hạn trên mỗi tài khoản.
3. Thêm thanh tiến độ ngày còn lại tới đáo hạn.
4. Thẻ gọn: chỉ hiện thông tin cơ bản, bấm vào mới ra chi tiết.
5. Gộp "còn N ngày" cùng dòng ngày trả lãi; bỏ chữ "Xem chi tiết/Thu gọn".
6. Thêm "Đã dùng / hạn mức" ngay sau "Trả lãi tiếp theo", rồi ngăn 4 mục bằng thanh dọc `|` trên một hàng, rút gọn tỷ/triệu.
7. Sửa lỗi máy tính lãi ra 0 ₫ (hàm đọc số).

## 8. Mã nguồn đầy đủ (bản cuối)
Lưu thành `quan-ly-khoan-vay.html` rồi mở bằng trình duyệt.

````html
<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Quản lý khoản vay</title>
<meta name="claude:search" content="Công cụ quản lý các tài khoản vay và thấu chi: tổng dư nợ, lãi mỗi ngày, số tiền phải trả mỗi tháng, lịch thanh toán sắp tới và máy tính lãi theo ngày. Cho phép thêm, sửa, xóa khoản vay. Giống bảng theo dõi khoản vay ngân hàng.">
<style>
:root{box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px);--bg:#f3f5f4;--card:#fff;--tx:#14231f;--mu:#6a7a75;--ac:#1d4a40;--ac2:#e3efec;--bd:#dfe6e3;--wa:#b4531a}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#0f1715;--card:#18221f;--tx:#e8f0ed;--mu:#8fa39d;--ac:#5fc2a8;--ac2:#1f3530;--bd:#2a3a35;--wa:#f0a064}}
:root[data-theme="dark"]{--bg:#0f1715;--card:#18221f;--tx:#e8f0ed;--mu:#8fa39d;--ac:#5fc2a8;--ac2:#1f3530;--bd:#2a3a35;--wa:#f0a064}
*{box-sizing:border-box}html{scroll-padding-top:env(safe-area-inset-top,0px)}
body{margin:0;background:var(--bg);color:var(--tx);font:15px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
main{max-width:760px;margin:0 auto;padding:16px}
h1{font-size:22px;margin:4px 0 2px}h2{font-size:16px;margin:22px 0 10px}
.sub{color:var(--mu);font-size:13px}
.card{background:var(--card);border:1px solid var(--bd);border-radius:16px;padding:14px;margin-bottom:12px}
.hero{background:var(--ac);color:#fff;border:0}
:root:not([data-theme="light"]) .hero{}
.hero .sub{color:#cfe5df}
.big{font-size:28px;font-weight:700;letter-spacing:-.5px}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px}
.k{color:var(--mu);font-size:12px}.v{font-weight:600}
.row{display:flex;justify-content:space-between;gap:10px;padding:5px 0;border-bottom:1px dashed var(--bd)}
.row:last-child{border:0}.row span:first-child{color:var(--mu)}
.tag{display:inline-block;font-size:11px;background:var(--ac2);color:var(--ac);border-radius:99px;padding:2px 8px;margin-left:6px}
button{font:inherit;border:1px solid var(--bd);background:var(--card);color:var(--tx);border-radius:10px;padding:7px 12px;cursor:pointer}
button.p{background:var(--ac);color:#fff;border-color:var(--ac)}
:root[data-theme="dark"] button.p{color:#0f1715}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]) button.p{color:#0f1715}}
.acts{display:flex;gap:8px;margin-top:10px}
input,select{font:inherit;width:100%;padding:8px 10px;border-radius:10px;border:1px solid var(--bd);background:var(--bg);color:var(--tx)}
label{display:block;font-size:12px;color:var(--mu);margin:8px 0 3px}
dialog{border:1px solid var(--bd);border-radius:16px;background:var(--card);color:var(--tx);width:min(94vw,520px);padding:16px;max-height:90vh;overflow:auto}
dialog::backdrop{background:#0008}
.hd{display:flex;justify-content:space-between;align-items:center;gap:8px}
.pay{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid var(--bd)}
.pay:last-child{border:0}.warn{color:var(--wa)}
.bar{height:8px;background:var(--ac2);border-radius:9px;overflow:hidden;margin:6px 0}.bar i{display:block;height:100%;background:var(--ac)}
.note{font-size:12px;color:var(--mu);margin-top:8px}
.bi{display:flex;align-items:stretch;margin-top:4px}.bi>div{padding:0 8px;border-left:1px solid var(--bd);min-width:0}.bi>div:first-child{padding-left:0;border-left:0}.bi>div:last-child{padding-right:0}.bi .v{font-size:12.5px;line-height:1.35}.bi .k{font-size:11px}
</style>
</head>
<body>
<main>
<div class="hd"><div><h1>Quản lý khoản vay</h1><div class="sub" id="today"></div></div><button class="p" id="add">+ Thêm</button></div>

<div class="card hero" style="margin-top:12px">
  <div class="sub">Tổng dư nợ gốc</div><div class="big" id="tP"></div>
  <div class="grid" style="margin-top:12px">
    <div><div class="sub">Lãi mỗi ngày</div><div class="v" id="tD"></div></div>
    <div><div class="sub">Lãi cộng dồn tạm tính</div><div class="v" id="tA"></div></div>
  </div>
</div>

<div class="card">
  <div class="k">Ước tính tiền lãi phải trả mỗi tháng (30 ngày)</div>
  <div class="big" id="tM"></div>
</div>

<h2>Lịch thanh toán sắp tới</h2>
<div class="card" id="sched"></div>

<h2>Các khoản vay</h2>
<div id="list"></div>

<h2>Tính lãi theo ngày</h2>
<div class="card">
  <label>Khoản vay</label><select id="cL"></select>
  <div class="grid">
    <div><label>Từ ngày</label><input type="date" id="cF"></div>
    <div><label>Đến ngày</label><input type="date" id="cT"></div>
  </div>
  <div class="grid">
    <div><label>Dư nợ (VND)</label><input type="text" inputmode="numeric" id="cP"></div>
    <div><label>Lãi suất (%/năm)</label><input type="number" step="0.01" id="cR"></div>
  </div>
  <div style="margin-top:12px"><div class="k">Số ngày: <b id="cN"></b> · Lãi/ngày: <b id="cD"></b></div>
  <div class="big" id="cI"></div></div>
  <div class="note">Công thức: Dư nợ × lãi suất ÷ 365 × số ngày (ngày bắt đầu tính, ngày kết thúc không tính).</div>
</div>
<div class="note">Dữ liệu lưu trên trình duyệt của bạn. Số liệu là ước tính, lãi thực tế theo ngân hàng. Với khoản thấu chi, dư nợ thay đổi theo giao dịch nên hãy cập nhật khi cần.</div>
</main>

<dialog id="dlg">
  <div class="hd"><b id="dT">Khoản vay</b><button id="dX">Đóng</button></div>
  <label>Tên gợi nhớ</label><input id="f_name">
  <div class="grid">
    <div><label>Số tài khoản</label><input id="f_acct"></div>
    <div><label>Loại</label><select id="f_type"><option value="od">Thấu chi (trả lãi, gốc linh hoạt)</option><option value="term">Vay trả góp (gốc định kỳ)</option></select></div>
    <div><label>Lãi suất (%/năm)</label><input type="number" step="0.01" id="f_rate"></div>
    <div><label>Dư nợ gốc</label><input inputmode="numeric" id="f_principal"></div>
    <div><label>Hạn mức / số tiền vay ban đầu</label><input inputmode="numeric" id="f_limit"></div>
    <div><label>Lãi cộng dồn tạm tính</label><input inputmode="numeric" id="f_accrued"></div>
    <div><label>Ngày mở</label><input type="date" id="f_open"></div>
    <div><label>Ngày đáo hạn</label><input type="date" id="f_due"></div>
    <div><label>Ngày trả lãi tiếp theo</label><input type="date" id="f_nextInt"></div>
  </div>
  <label>Chi nhánh</label><input id="f_branch">
  <div class="acts"><button class="p" id="dS">Lưu</button></div>
</dialog>

<script>
const KEY="loans-v1";
const SEED=[
{id:"1",name:"Thấu chi tín chấp tiêu dùng",acct:"400005510618",type:"od",rate:5.6,principal:1152753685,limit:1200000000,accrued:176861,open:"2026-10-13",due:"2027-10-13",nextInt:"2027-01-15",nextPrin:"",monthlyPrin:0,branch:"PGD Hàng Chiếu"},
{id:"2",name:"Thấu chi tiêu dùng BĐS",acct:"402005806040",type:"od",rate:5.6,principal:1600000000,limit:2000000000,accrued:245479,open:"2026-12-14",due:"2027-12-14",nextInt:"2027-01-15",nextPrin:"",monthlyPrin:0,branch:"PGD Hàng Chiếu"},
{id:"3",name:"Cho vay nhà DH",acct:"408004049542",type:"term",rate:6.1,principal:2798062093,limit:3000000000,accrued:4208618,open:"2025-11-12",due:"2045-11-13",nextInt:"2027-01-05",nextPrin:"2027-01-05",monthlyPrin:12500000,branch:"CN Sở Giao dịch 1"}];
let loans;
try{loans=JSON.parse(localStorage.getItem(KEY)||"null")}catch(e){loans=null}
if(!Array.isArray(loans))loans=SEED.map(x=>({...x}));
function save(){try{localStorage.setItem(KEY,JSON.stringify(loans))}catch(e){}}
const $=id=>document.getElementById(id);
const fm=n=>Math.round(n).toLocaleString("vi-VN")+" ₫";
const ty=n=>{const a=Math.abs(n);if(a>=1e9)return (n/1e9).toFixed(2).replace(/\.?0+$/,"").replace(".",",")+" tỷ";if(a>=1e6)return (n/1e6).toFixed(1).replace(/\.?0+$/,"").replace(".",",")+" triệu";return fm(n)};
const num=s=>Number(String(s).replace(/[^\d]/g,""))||0;
const iso=d=>d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0")+"-"+String(d.getDate()).padStart(2,"0");
const U=s=>{const[a,b,c]=s.split("-").map(Number);return Date.UTC(a,b-1,c)};
const days=(a,b)=>Math.round((U(b)-U(a))/864e5);
const dmy=s=>s?s.split("-").reverse().join("/"):"—";
const today=iso(new Date());
$("today").textContent="Hôm nay: "+dmy(today)+" · lãi tính theo năm 365 ngày";
const daily=l=>l.principal*l.rate/100/365;
const esc=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
let delArm=null;const openSet=new Set();

function render(){
  loans.sort((a,b)=>(a.due||"9999").localeCompare(b.due||"9999"));
  let tP=0,tD=0,tA=0,tMI=0;const pays=[];
  loans.forEach(l=>{
    const d=daily(l);tP+=l.principal;tD+=d;tA+=l.accrued;tMI+=d*30;
    if(l.nextInt){const n=Math.max(0,days(today,l.nextInt));pays.push({date:l.nextInt,l,kind:"Lãi",amt:l.accrued+d*n})}
  });
  $("tP").textContent=fm(tP);$("tD").textContent=fm(tD);$("tA").textContent=fm(tA);
  $("tM").textContent=fm(tMI);
  pays.sort((a,b)=>a.date.localeCompare(b.date));
  const g={};pays.forEach(p=>(g[p.date]=g[p.date]||[]).push(p));
  $("sched").innerHTML=Object.keys(g).map(dt=>{
    const tot=g[dt].reduce((s,p)=>s+p.amt,0),n=days(today,dt);
    return `<div class="pay" style="display:block"><div class="hd"><b>${dmy(dt)} <span class="sub">(${n>=0?"còn "+n+" ngày":"quá hạn "+(-n)+" ngày"})</span></b><b>${fm(tot)}</b></div>`+
    g[dt].map(p=>`<div class="sub" style="display:flex;justify-content:space-between"><span>${p.kind} · ${esc(p.l.name)}</span><span>${fm(p.amt)}</span></div>`).join("")+`</div>`}).join("")||'<span class="sub">Chưa có lịch.</span>';
  $("list").innerHTML=loans.map(l=>{
    const d=daily(l),used=l.limit?Math.min(100,l.principal/l.limit*100):0;
    const avail=l.type==="od"?l.limit-l.principal:null;
    const dn=l.nextInt?days(today,l.nextInt):null;const dd=l.due?days(today,l.due):null;const open=openSet.has(l.id);const estI=l.accrued+d*Math.max(0,dn||0);
    return `<div class="card" data-id="${l.id}" style="cursor:pointer"><div class="hd"><b>${esc(l.name)}<span class="tag">${l.type==="od"?"Thấu chi":"Trả góp"}</span></b><span class="sub">${esc(l.acct)}</span></div>
    <div style="margin:8px 0;padding:8px 10px;border-radius:10px;background:var(--ac2);color:var(--ac)"><b>Đáo hạn: ${dmy(l.due)}</b>${dd===null?"":dd>=0?" · còn "+dd+" ngày":" · quá hạn "+(-dd)+" ngày"}${(()=>{if(!l.open||!l.due)return"";const t=days(l.open,l.due),e=days(l.open,today),pc=t>0?Math.min(100,Math.max(0,e/t*100)):0,col=dd!==null&&dd<=30?"var(--wa)":"var(--ac)";return `<div style="height:12px;background:var(--card);border-radius:99px;overflow:hidden;margin-top:8px"><div style="width:${pc}%;height:100%;background:${col};border-radius:99px"></div></div><div style="display:flex;justify-content:space-between;font-size:11px;margin-top:3px"><span>${dmy(l.open)}</span><span>Đã qua ${Math.max(0,e)}/${t} ngày (${pc.toFixed(0)}%)</span><span>${dmy(l.due)}</span></div>`})()}</div>
    <div class="bi"><div><div class="k">Lãi suất</div><div class="v">${l.rate}%</div></div><div><div class="k">Trả lãi tiếp theo</div><div class="v">${dmy(l.nextInt)} <span class="k ${dn!==null&&dn<0?"warn":""}" style="font-weight:400">${dn===null?"":dn>=0?"(còn "+dn+" ngày)":"(quá hạn "+(-dn)+" ngày)"}</span></div></div><div><div class="k">${l.type==="od"?"Đã dùng / hạn mức":"Dư nợ / vay ban đầu"}</div><div class="v">${ty(l.principal)} / ${ty(l.limit)} <span class="k" style="font-weight:400">(${used.toFixed(1)}%)</span></div></div><div><div class="k">Số tiền lãi</div><div class="v">${fm(estI)}</div></div></div>
    <div class="dt" style="display:${open?"block":"none"};border-top:1px solid var(--bd);margin-top:8px;padding-top:8px;cursor:default"><div class="big" style="font-size:22px;margin:6px 0 0">${fm(l.principal)}</div>
    <div class="bar"><i style="width:${used}%"></i></div>
    <div class="sub">${l.type==="od"?"Đã dùng "+used.toFixed(1)+"% hạn mức "+fm(l.limit):"Vay ban đầu "+fm(l.limit)}</div>
    <div style="margin-top:8px">
    <div class="row"><span>Lãi suất</span><span>${l.rate}%/năm</span></div>
    <div class="row"><span>Lãi mỗi ngày</span><span><b>${fm(d)}</b></span></div>
    <div class="row"><span>Lãi 30 ngày</span><span>${fm(d*30)}</span></div>
    <div class="row"><span>Lãi cộng dồn tạm tính</span><span>${fm(l.accrued)}</span></div>
    ${l.nextInt?`<div class="row"><span>Lãi dự kiến đến ${dmy(l.nextInt)}</span><span class="${dn<0?"warn":""}">${fm(l.accrued+d*Math.max(0,dn))}</span></div>`:""}
    ${avail!==null?`<div class="row"><span>Thấu chi khả dụng</span><span>${fm(avail)}</span></div>`:""}
    <div class="row"><span>Ngày mở</span><span>${dmy(l.open)}</span></div>
    <div class="row"><span>Chi nhánh</span><span>${esc(l.branch||"—")}</span></div></div>
    <div class="acts"><button data-e="${l.id}">Sửa</button><button data-d="${l.id}">${delArm===l.id?"Bấm lần nữa để xóa":"Xóa"}</button></div></div></div>`}).join("");
  $("cL").innerHTML=loans.map(l=>`<option value="${l.id}">${esc(l.name)}</option>`).join("")+'<option value="">Tự nhập</option>';
  fillCalc();
}
$("list").onclick=e=>{
  const b=e.target.closest("button");if(!b){if(e.target.closest(".dt"))return;const c=e.target.closest(".card");if(c){const id=c.dataset.id;openSet.has(id)?openSet.delete(id):openSet.add(id);render()}return}
  if(b.dataset.e)openDlg(b.dataset.e);
  if(b.dataset.d){if(delArm===b.dataset.d){loans=loans.filter(x=>x.id!==delArm);delArm=null;save()}else delArm=b.dataset.d;render()}
};
const F=["name","acct","type","rate","principal","limit","accrued","open","due","nextInt","branch"];
const NUMF=["principal","limit","accrued"];
let editing=null;
function openDlg(id){
  editing=id;const l=loans.find(x=>x.id===id)||{type:"od",rate:5.6,principal:0,limit:0,accrued:0,monthlyPrin:0,open:today,due:"",nextInt:"",nextPrin:"",name:"",acct:"",branch:""};
  F.forEach(k=>{const el=$("f_"+k);el.value=NUMF.includes(k)?Number(l[k]||0).toLocaleString("vi-VN"):(l[k]??"")});
  $("dT").textContent=id?"Sửa khoản vay":"Thêm khoản vay";$("dlg").showModal();
}
$("add").onclick=()=>openDlg(null);$("dX").onclick=()=>$("dlg").close();
$("dS").onclick=()=>{
  const o={};F.forEach(k=>{const v=$("f_"+k).value;o[k]=NUMF.includes(k)?num(v):k==="rate"?Number(v)||0:v});
  if(editing){loans=loans.map(x=>x.id===editing?{...x,...o}:x)}else{o.id=String(Date.now());loans.push(o)}
  save();$("dlg").close();render();
};
NUMF.forEach(k=>$("f_"+k).addEventListener("input",e=>{const n=num(e.target.value);e.target.value=n?n.toLocaleString("vi-VN"):""}));
$("cP").addEventListener("input",e=>{const n=num(e.target.value);e.target.value=n?n.toLocaleString("vi-VN"):"";calc()});
function fillCalc(){
  const l=loans.find(x=>x.id===$("cL").value);
  if(l){$("cP").value=l.principal.toLocaleString("vi-VN");$("cR").value=l.rate}
  if(!$("cF").value)$("cF").value=today;
  if(!$("cT").value||l&&l.nextInt)$("cT").value=(l&&l.nextInt)||today;
  calc();
}
function calc(){
  const p=num($("cP").value),r=Number($("cR").value)||0,f=$("cF").value,t=$("cT").value;
  const n=f&&t?Math.max(0,days(f,t)):0,d=p*r/100/365;
  $("cN").textContent=n;$("cD").textContent=fm(d);$("cI").textContent=fm(d*n);
}
$("cL").onchange=()=>{$("cT").value="";fillCalc()};
["cF","cT","cR"].forEach(i=>$(i).addEventListener("input",calc));
render();
</script>
</body>
</html>

````
