/**
 * MÔ-ĐUN XEM TRƯỚC & IN / XUẤT PDF A4 NGANG (MODULE 4)
 * - Phiếu hộ dân cư (Mẫu A0/CTV): Phần I, II (lưới BPTT 5 năm × 12 tháng), III (6 mục thay đổi)
 * - Phiếu thu tin về dân số (Mẫu P0/CTV): Tờ 1 (Mục 1–4) + Tờ 2 (Mục 5–8 + chữ ký)
 */
import { escapeHtml } from "./utils.js";

function pad2(n) {
  return String(n).padStart(2, "0");
}

function dotsOrVal(val, fallbackDots = "...................") {
  const s = String(val ?? "").trim();
  return s ? `<strong>${escapeHtml(s)}</strong>` : fallbackDots;
}

function openPrintWindow(html, title) {
  const win = window.open("", "_blank", "width=1120,height=780");
  if (!win) {
    throw new Error("Trình duyệt đang chặn cửa sổ bật lên (Popup). Hãy cho phép popup để xem & in PDF.");
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  try {
    win.document.title = title;
  } catch {}
}

/**
 * Dựng HTML chuẩn A4 ngang cho Phiếu hộ dân cư (A0/CTV)
 */
export function buildHouseholdFormA0Html(formData, header = {}) {
  const rows = formData.rows || [];
  const minRows = Math.max(8, rows.length);
  const years = formData.years || [];
  const bptt = formData.bptt_info;
  const xa = header.xa || "Phú Hòa Đông";
  const khuPho = header.khu_pho || "Ấp 1";

  const sec1Body = Array.from({ length: minRows }, (_, i) => {
    const r = rows[i] || ["", "", "", "", "", "", "", "", "", ""];
    return `
      <tr>
        <td class="c">${escapeHtml(r[0] || `${i + 1}.`)}</td>
        <td class="l b">${escapeHtml(r[1])}</td>
        <td class="c">${escapeHtml(r[2])}</td>
        <td class="c">${escapeHtml(r[3])}</td>
        <td class="c">${escapeHtml(r[4])}</td>
        <td class="c">${escapeHtml(r[5])}</td>
        <td class="c">${escapeHtml(r[6])}</td>
        <td class="c">${escapeHtml(r[7])}</td>
        <td class="c">${escapeHtml(r[8])}</td>
        <td class="c">${escapeHtml(r[9])}</td>
      </tr>
    `;
  }).join("");

  const bpttRowsHtml = years
    .map((yv) => {
      const cells = Array.from({ length: 12 }, (_, mIdx) => {
        const key = `${yv}-${mIdx + 1}`;
        const val = bptt?.grid?.[key] || "";
        return `<td class="c bptt-cell">${escapeHtml(val)}</td>`;
      }).join("");
      return `<tr><td class="c b">${yv}</td>${cells}</tr>`;
    })
    .join("");

  const listOrBlank = (items, fmtFn, minLines = 2) => {
    const arr = items || [];
    const n = Math.max(minLines, arr.length);
    return Array.from({ length: n }, (_, i) => {
      if (i < arr.length) return `<div class="chg-line">${fmtFn(arr[i], i)}</div>`;
      return `<div class="chg-line">........................................................................</div>`;
    }).join("");
  };

  return `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <title>Phiếu hộ dân cư A0/CTV - ${escapeHtml(formData.chu_ho || "")}</title>
  <style>
    @page { size: A4 landscape; margin: 10mm; }
    * { box-sizing: border-box; }
    body { font-family: "Times New Roman", serif; color: #000; margin: 0; padding: 12px; font-size: 11px; line-height: 1.3; }
    .no-print { display: flex; justify-content: flex-end; gap: 8px; margin-bottom: 10px; }
    .print-btn { background: #0B3D91; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; font-family: "Segoe UI", Arial, sans-serif; font-weight: 700; cursor: pointer; font-size: 12.5px; }
    .top-bar { display: flex; justify-content: space-between; font-size: 10.5px; }
    h1 { text-align: center; font-size: 17px; margin: 4px 0 2px; letter-spacing: 0.4px; }
    .sub-center { text-align: center; font-size: 11px; margin-bottom: 6px; }
    .meta-row { display: flex; flex-wrap: wrap; justify-content: space-between; gap: 12px; margin: 4px 0 8px; font-size: 11.5px; }
    .sec-title { font-weight: bold; font-size: 11.5px; margin: 8px 0 4px; }
    table { width: 100%; border-collapse: collapse; }
    th, td { border: 1px solid #000; padding: 3px 4px; font-size: 10px; vertical-align: middle; }
    th { background: #F1F5F9; font-weight: bold; text-align: center; }
    .c { text-align: center; }
    .l { text-align: left; }
    .b { font-weight: bold; }
    .bptt-cell { width: 28px; font-weight: bold; font-size: 10px; }
    .sec3-grid { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 8px; margin-top: 4px; }
    .sec3-box { border: 1px solid #000; padding: 6px 8px; font-size: 10px; min-height: 68px; }
    .sec3-box-title { font-weight: bold; margin-bottom: 4px; font-size: 10.5px; }
    .chg-line { margin-bottom: 3px; }
    .legend { font-size: 9px; margin-top: 3px; font-style: italic; color: #222; }
    @media print { .no-print { display: none; } body { padding: 0; } }
  </style>
</head>
<body>
  <div class="no-print">
    <button class="print-btn" onclick="window.print()">In / Lưu PDF (A4 Ngang)</button>
  </div>
  <div class="top-bar">
    <div><strong>Mẫu A0/CTV</strong> — Ban hành kèm Thông tư 01/2022/TT-BYT</div>
    <div>Mã hộ (HSCT): ${dotsOrVal(formData.ma_ho, "......................")}</div>
  </div>
  <h1>PHIẾU HỘ DÂN CƯ</h1>
  <div class="sub-center">Khu phố / Ấp: ${dotsOrVal(khuPho, "............")} &nbsp;&nbsp; Xã/Phường: ${dotsOrVal(xa, "............")}</div>
  <div class="meta-row">
    <div>Địa chỉ hộ: ${dotsOrVal(formData.dia_chi, "............................................................")}</div>
    <div>Họ và tên Chủ hộ: ${dotsOrVal(formData.chu_ho, "........................................")}</div>
  </div>

  <div class="sec-title">I. THÔNG TIN CƠ BẢN CỦA HỘ</div>
  <table>
    <thead>
      <tr>
        <th style="width:32px;">Số<br/>TT</th>
        <th style="width:170px;">Họ và tên</th>
        <th style="width:120px;">Mã đối tượng<br/>(Số thẻ BHYT)</th>
        <th style="width:76px;">Quan hệ với<br/>chủ hộ</th>
        <th style="width:44px;">Giới<br/>tính</th>
        <th style="width:82px;">Ngày, tháng,<br/>năm sinh</th>
        <th style="width:52px;">Dân tộc</th>
        <th style="width:56px;">Trình độ<br/>văn hóa</th>
        <th style="width:80px;">Tình trạng<br/>hôn nhân</th>
        <th style="width:86px;">Tình trạng<br/>cư trú</th>
      </tr>
    </thead>
    <tbody>
      ${sec1Body}
    </tbody>
  </table>

  <div class="sec-title">II. THEO DÕI SỬ DỤNG BIỆN PHÁP TRÁNH THAI (BPTT)</div>
  <div style="font-size:10.5px;margin-bottom:4px;">
    Họ và tên vợ (hoặc nam ≥18t): ${dotsOrVal(bptt?.ho_ten, "....................................")} &nbsp;&nbsp;
    Năm sinh: ${dotsOrVal(bptt?.nam_sinh, "............")} &nbsp;&nbsp;
    Ngày bắt đầu SD: ${dotsOrVal(bptt?.ngay_su_dung, "....................")} &nbsp;&nbsp;
    BPTT: ${dotsOrVal(bptt?.bptt_moi, "........................")}
  </div>
  <table>
    <thead>
      <tr>
        <th style="width:54px;">Năm</th>
        ${Array.from({ length: 12 }, (_, i) => `<th>T${i + 1}</th>`).join("")}
      </tr>
    </thead>
    <tbody>
      ${bpttRowsHtml}
    </tbody>
  </table>
  <div class="legend">
    Mã BPTT: 0 Không SD · 1 Vòng · 2 TS nam · 3 TS nữ · 4 BCS · 5 Thuốc uống · 6 Thuốc tiêm · 7 Thuốc cấy · 8 Khác · 1/1 Thay vòng · 7/7 Thay cấy · 19 Thôi vòng · 79 Thôi cấy · T Mang thai · N Phá/sảy · S Sinh con.
  </div>

  <div class="sec-title">III. THEO DÕI CÁC THAY ĐỔI</div>
  <div class="sec3-grid">
    <div class="sec3-box">
      <div class="sec3-box-title">1. Trẻ mới sinh</div>
      ${listOrBlank(formData.newborn_details, (d) => `${escapeHtml(d[0])} — NS: ${escapeHtml(d[1])}${d[2] ? `, Nơi đẻ: ${escapeHtml(d[2])}` : ""}${d[3] ? `, Con thứ ${escapeHtml(d[3])}` : ""}`)}
    </div>
    <div class="sec3-box">
      <div class="sec3-box-title">2. Người chết</div>
      ${listOrBlank(formData.deceased_details, (d) => `${escapeHtml(d[0])}${d[1] ? ` — Ngày chết: ${escapeHtml(d[1])}` : ""}`)}
    </div>
    <div class="sec3-box">
      <div class="sec3-box-title">3. Bà mẹ mang thai</div>
      ${listOrBlank(formData.pregnant, (d) => `${escapeHtml(d[0])}${d[1] ? ` — Lần ${escapeHtml(d[1])}` : ""}${d[2] ? ` (${escapeHtml(d[2])})` : ""}`)}
    </div>
    <div class="sec3-box">
      <div class="sec3-box-title">4. Chuyển đi khỏi xã</div>
      ${listOrBlank(formData.move_out, (d) => `${escapeHtml(d[0])}${d[1] ? ` (${escapeHtml(d[1])})` : ""}${d[2] ? ` → ${escapeHtml(d[2])}` : ""}`)}
    </div>
    <div class="sec3-box">
      <div class="sec3-box-title">5. Chuyển đến từ xã khác</div>
      ${listOrBlank(formData.move_in, (d) => `${escapeHtml(d[0])}${d[1] ? ` (${escapeHtml(d[1])})` : ""}${d[2] ? ` từ ${escapeHtml(d[2])}` : ""}`)}
    </div>
    <div class="sec3-box">
      <div class="sec3-box-title">6. Thay đổi thông tin cơ bản</div>
      ${listOrBlank(formData.changes, (d) => `${escapeHtml(d[0])}: ${escapeHtml(d[1])}`)}
    </div>
  </div>
  <script>window.addEventListener('load', () => setTimeout(() => window.print(), 300));</script>
</body>
</html>`;
}

export function openHouseholdFormA0Print(formData, header = {}) {
  const html = buildHouseholdFormA0Html(formData, header);
  openPrintWindow(html, `Phieu_Ho_A0_CTV_${formData.chu_ho || "Ho"}`);
}

/**
 * Dựng HTML chuẩn 2 tờ A4 ngang cho Phiếu thu tin về dân số (P0/CTV Tờ 1 + Tờ 2)
 */
export function buildPhieuThuTinP0Html(reportData, header = {}, day = null) {
  const m = pad2(reportData.month);
  const y = reportData.year;
  const dStr = pad2(day || new Date().getDate());
  const nguoiBC = header.nguoi_bao_cao || "";
  const noiNhan = header.noi_nhan || "Xã Phú Hòa Đông";
  const diaBan = header.dia_ban || reportData.ap || "";
  const khuPho = header.khu_pho || "Ấp 1";
  const xa = header.xa || "Phú Hòa Đông";

  const makeRows = (items, colCount, minRows, leftCols = [0, 2]) => {
    const arr = items || [];
    const n = Math.max(minRows, arr.length);
    return Array.from({ length: n }, (_, i) => {
      const vals = i < arr.length ? (arr[i].cols || arr[i]) : [];
      return `<tr>${Array.from({ length: colCount }, (_, j) => {
        const cls = leftCols.includes(j) ? "l" : "c";
        return `<td class="${cls}">${escapeHtml(vals[j] ?? "")}</td>`;
      }).join("")}</tr>`;
    }).join("");
  };

  const pregArr = reportData.pregnancy || [];
  const pregT = pregArr[0]?.cols?.[8] || pregArr[0]?.[8] || "";
  const pregN = pregArr[1]?.cols?.[8] || pregArr[1]?.[8] || "";
  const pregRowCount = Math.max(5, pregArr.length);
  const pregBodyHtml = Array.from({ length: pregRowCount }, (_, i) => {
    const vals = i < pregArr.length ? (pregArr[i].cols || pregArr[i]) : [];
    const first8 = Array.from({ length: 8 }, (_, j) => {
      const cls = j === 0 || j === 2 ? "l" : "c";
      return `<td class="${cls}">${escapeHtml(vals[j] ?? "")}</td>`;
    }).join("");
    let lastCell = "<td></td>";
    if (i === 0) {
      lastCell = `<td class="l" style="font-size:8.5px;">Số PN mang thai cuối tháng (T): <strong>${escapeHtml(pregT || "....... ")}</strong></td>`;
    } else if (i === 1) {
      lastCell = `<td class="l" style="font-size:8.5px;">Số PN phá/sảy thai trong tháng (N): <strong>${escapeHtml(pregN || "....... ")}</strong></td>`;
    } else if (i < pregArr.length) {
      lastCell = `<td class="c">${escapeHtml(vals[8] ?? "")}</td>`;
    }
    return `<tr>${first8}${lastCell}</tr>`;
  }).join("");

  return `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <title>Phiếu thu tin về dân số tháng ${m}/${y}</title>
  <style>
    @page { size: A4 landscape; margin: 9mm; }
    * { box-sizing: border-box; }
    body { font-family: "Times New Roman", serif; color: #000; margin: 0; padding: 10px; font-size: 10px; line-height: 1.25; }
    .no-print { display: flex; justify-content: flex-end; margin-bottom: 8px; }
    .print-btn { background: #0B3D91; color: #fff; border: none; padding: 8px 16px; border-radius: 6px; font-family: "Segoe UI", Arial, sans-serif; font-weight: 700; cursor: pointer; font-size: 12.5px; }
    .sheet { page-break-after: always; padding-bottom: 8px; }
    .sheet:last-of-type { page-break-after: auto; }
    .hdr-flex { display: flex; justify-content: space-between; align-items: flex-start; font-size: 10px; }
    .title { text-align: center; font-size: 15px; font-weight: bold; margin: 6px 0 2px; }
    .sub { text-align: center; font-size: 10.5px; margin-bottom: 6px; }
    .sec-h { font-size: 10.5px; font-weight: bold; margin: 8px 0 3px; }
    .sec-h span { font-weight: normal; font-style: italic; }
    table { width: 100%; border-collapse: collapse; table-layout: fixed; }
    th, td { border: 1px solid #000; padding: 2.5px 3px; font-size: 8.8px; vertical-align: middle; word-wrap: break-word; }
    th { background: #F1F5F9; font-weight: bold; text-align: center; }
    td { height: 18px; }
    .c { text-align: center; }
    .l { text-align: left; }
    .split-2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-top: 8px; }
    .sig-row { display: grid; grid-template-columns: 1fr 1fr; text-align: center; margin-top: 14px; font-size: 10.5px; }
    @media print { .no-print { display: none; } body { padding: 0; } }
  </style>
</head>
<body>
  <div class="no-print">
    <button class="print-btn" onclick="window.print()">In / Lưu PDF (2 Tờ A4 Ngang)</button>
  </div>

  <!-- TỜ 1 -->
  <div class="sheet">
    <div class="hdr-flex">
      <div>
        <div><strong>Phiếu P0/CTV (tờ 1)</strong></div>
        <div style="font-style:italic;font-size:9px;">(Ban hành kèm theo Thông tư số 01/2022/TT-BYT<br/>Thời điểm lập: Ngày 01 của tháng sau tháng báo cáo)</div>
      </div>
      <div style="min-width:260px;">
        <div><em>Người báo cáo:</em> ${dotsOrVal(nguoiBC, "...................................")}</div>
        <div><em>Nơi nhận báo cáo:</em> ${dotsOrVal(noiNhan, "................................")}</div>
      </div>
    </div>

    <div class="title">PHIẾU THU TIN VỀ DÂN SỐ THÁNG ${m} NĂM ${y}</div>
    <div class="sub">
      Địa bàn: ${dotsOrVal(diaBan, "..................")} &nbsp;&nbsp;
      Khu phố: ${dotsOrVal(khuPho, "..................")} &nbsp;&nbsp;
      Xã: ${dotsOrVal(xa, "..................")}
    </div>

    <div class="sec-h">1. Danh sách trẻ sinh ra</div>
    <table>
      <thead>
        <tr>
          <th style="width:14%;">Địa chỉ</th><th style="width:7%;">Hộ số</th><th style="width:12%;">Họ và tên con</th>
          <th style="width:5%;">Giới tính</th><th style="width:8%;">Ngày sinh</th><th style="width:5%;">Dân tộc</th>
          <th style="width:12%;">Họ và tên mẹ</th><th style="width:13%;">Số thẻ BHYT mẹ</th>
          <th style="width:8%;">Ngày sinh mẹ</th><th style="width:8%;">Nơi đẻ</th><th style="width:8%;">Con thứ mấy</th>
        </tr>
      </thead>
      <tbody>${makeRows(reportData.births, 11, 3, [0, 2, 6])}</tbody>
    </table>

    <div class="sec-h">2. Danh sách người chết</div>
    <table>
      <thead>
        <tr>
          <th style="width:15%;">Địa chỉ</th><th style="width:8%;">Hộ số</th><th style="width:15%;">Họ và tên người chết</th>
          <th style="width:16%;">Số thẻ BHYT</th><th style="width:10%;">Quan hệ với chủ hộ</th><th style="width:6%;">Giới tính</th>
          <th style="width:10%;">Ngày sinh</th><th style="width:10%;">Ngày chết</th><th style="width:10%;">Ghi chú</th>
        </tr>
      </thead>
      <tbody>${makeRows(reportData.deaths, 9, 4, [0, 2])}</tbody>
    </table>

    <div class="sec-h">3. Danh sách người chuyển đến từ xã khác <span>(Nếu chuyển đến cả hộ thì lập Phiếu hộ dân cư mới)</span></div>
    <table>
      <thead>
        <tr>
          <th style="width:13%;">Địa chỉ</th><th style="width:7%;">Hộ số</th><th style="width:13%;">Họ và tên người đến</th>
          <th style="width:11%;">Số thẻ BHYT</th><th style="width:8%;">Quan hệ</th><th style="width:5%;">GT</th>
          <th style="width:8%;">Ngày sinh</th><th style="width:5%;">Dân tộc</th><th style="width:6%;">TĐHV</th>
          <th style="width:8%;">Hôn nhân</th><th style="width:8%;">Ngày đến</th><th style="width:8%;">Nơi đi</th>
        </tr>
      </thead>
      <tbody>${makeRows(reportData.move_in, 12, 4, [0, 2])}</tbody>
    </table>

    <div class="sec-h">4. Danh sách người chuyển đi khỏi xã <span>(Nếu chuyển đi cả hộ thì chuyển kèm theo Phiếu hộ dân cư)</span></div>
    <table>
      <thead>
        <tr>
          <th style="width:14%;">Địa chỉ</th><th style="width:8%;">Hộ số</th><th style="width:14%;">Họ và tên người đi</th>
          <th style="width:14%;">Số thẻ BHYT</th><th style="width:8%;">Quan hệ</th><th style="width:6%;">GT</th>
          <th style="width:9%;">Ngày sinh</th><th style="width:9%;">Ngày đi</th><th style="width:8%;">Nơi đến</th><th style="width:10%;">Ghi chú</th>
        </tr>
      </thead>
      <tbody>${makeRows(reportData.move_out, 10, 4, [0, 2])}</tbody>
    </table>
  </div>

  <!-- TỜ 2 -->
  <div class="sheet">
    <div style="text-align:right;font-style:italic;font-size:9px;">Phiếu P0/CTV (tờ 2)</div>

    <div class="sec-h">5. Danh sách người thay đổi thông tin cơ bản <span>(Nếu thay đổi cả hộ thì chuyển Phiếu hộ dân cư có sửa)</span></div>
    <table>
      <thead>
        <tr>
          <th style="width:14%;">Địa chỉ</th><th style="width:8%;">Hộ số</th><th style="width:14%;">Họ và tên</th>
          <th style="width:14%;">Số thẻ BHYT</th><th style="width:6%;">GT</th><th style="width:9%;">Ngày sinh</th>
          <th style="width:13%;">Thông tin cũ</th><th style="width:13%;">Thông tin mới</th><th style="width:9%;">Ghi chú</th>
        </tr>
      </thead>
      <tbody>${makeRows(reportData.changes, 9, 5, [0, 2])}</tbody>
    </table>

    <div class="split-2">
      <div>
        <div class="sec-h">6. Danh sách cặp vợ chồng mới sử dụng BPTT</div>
        <table>
          <thead>
            <tr>
              <th style="width:16%;">Địa chỉ</th><th style="width:10%;">Hộ số</th><th style="width:20%;">Họ tên vợ (15–49t)</th>
              <th style="width:17%;">BHYT</th><th style="width:12%;">Ngày sinh</th><th style="width:12%;">Ngày SD</th><th style="width:13%;">BPTT mới</th>
            </tr>
          </thead>
          <tbody>${makeRows(reportData.bptt_new, 7, 4, [0, 2])}</tbody>
        </table>
      </div>
      <div>
        <div class="sec-h">7. Danh sách cặp vợ chồng thôi sử dụng BPTT</div>
        <table>
          <thead>
            <tr>
              <th style="width:16%;">Địa chỉ</th><th style="width:10%;">Hộ số</th><th style="width:20%;">Họ tên vợ (15–49t)</th>
              <th style="width:17%;">BHYT</th><th style="width:12%;">Ngày sinh</th><th style="width:12%;">Ngày thôi</th><th style="width:13%;">BPTT thôi</th>
            </tr>
          </thead>
          <tbody>${makeRows(reportData.bptt_stop, 7, 4, [0, 2])}</tbody>
        </table>
      </div>
    </div>

    <div class="sec-h">8. Danh sách phụ nữ có thông tin mới về sự kiện thai sản <span>(mang thai, sảy thai, phá thai)</span></div>
    <table>
      <thead>
        <tr>
          <th style="width:13%;">Địa chỉ</th><th style="width:7%;">Hộ số</th><th style="width:14%;">Họ và tên phụ nữ</th>
          <th style="width:13%;">Số thẻ BHYT</th><th style="width:8%;">Ngày sinh</th><th style="width:8%;">Ngày sự kiện</th>
          <th style="width:8%;">Sự kiện</th><th style="width:7%;">Lần thứ</th><th style="width:22%;">Cộng số người có sự kiện thai sản</th>
        </tr>
      </thead>
      <tbody>${pregBodyHtml}</tbody>
    </table>

    <div class="sig-row">
      <div>
        <div style="height:14px;"></div>
        <div><strong>Cán bộ dân số xã thẩm định</strong></div>
        <div style="font-style:italic;font-size:9.5px;">(Ký ghi rõ họ và tên)</div>
      </div>
      <div>
        <div style="font-style:italic;">${escapeHtml(xa)}, Ngày ${dStr} tháng ${m} năm ${y}</div>
        <div><strong>Cộng tác viên dân số lập phiếu</strong></div>
        <div style="font-style:italic;font-size:9.5px;">(Ký ghi rõ họ và tên)</div>
      </div>
    </div>
  </div>

  <script>window.addEventListener('load', () => setTimeout(() => window.print(), 300));</script>
</body>
</html>`;
}

export function openPhieuThuTinP0Print(reportData, header = {}, day = null) {
  const html = buildPhieuThuTinP0Html(reportData, header, day);
  openPrintWindow(html, `Phieu_Thu_Tin_P0_CTV_${pad2(reportData.month)}_${reportData.year}`);
}
