// 재고현황 양식 변환: WMS '로케이션재고'(12/15~) → 예전 '재고조정_실사_현황' Sheet1 열 순서
// 행 배열(rows: 셀 값 배열의 배열)을 받아 예전 양식 행 배열로 돌려줌. 예전 양식이면 그대로.
(function (g) {
  const LEGACY_HEAD = ["품목코드", "업체품목코드", "품목명", "분류1", "분류2", "분류3", "유통기한", "규격", "재고상태", "재고수량", "가용수량", "할당수량", "유통기한임박", "출고가능 잔여일", "Lot No.", "제조일자", "매입처", "판매처", "판매단가", "매입단가", "PLANT명", "분류4", "분류5", "분류6", "Batch No."];
  const ns = v => String(v ?? "").replace(/\s+/g, "");
  function headerIndex(rows) {
    for (let i = 0; i < Math.min(rows.length, 20); i++) {
      const h = (rows[i] || []).map(ns);
      if (h.includes("상품코드") && h.includes("로케이션") && (h.includes("소비기한") || h.includes("유통기한"))) return i;
    }
    return -1;
  }
  const isLocation = rows => headerIndex(rows || []) >= 0;
  const num = v => { if (typeof v === "number") return v; const n = parseFloat(String(v ?? "").replace(/,/g, "")); return isNaN(n) ? 0 : n; };
  const pad = n => String(n).padStart(2, "0");
  // 날짜: 문자열/Date/엑셀 일련번호 → YYYY-MM-DD (2999-12-31은 WMS 값 그대로 둠), 빈 값 → empty
  function day(v, empty) {
    if (v instanceof Date) v = v.getUTCFullYear() + "-" + pad(v.getUTCMonth() + 1) + "-" + pad(v.getUTCDate());
    else if (typeof v === "number" && v > 1000) { const d = new Date(Math.round((Math.floor(v) - 25569) * 864e5)); v = d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate()); }
    const m = String(v ?? "").match(/(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
    if (!m || +m[1] < 1900) return empty;
    return m[1] + "-" + pad(m[2]) + "-" + pad(m[3]);
  }
  // 재고상태: 가용(가용) → 가용 · 불용(임박) 등은 그대로
  const state = v => { const s = String(v ?? "").trim(); const m = s.match(/^가용\s*\((.*)\)$/); return m ? "가용" : s; };
  // 로케이션 T-15-01 → 분류1 T · 분류2 15 · 분류3 01
  const splitLoc = v => { const p = String(v ?? "").trim().split("-"); return [p[0] || "", p[1] || "", p.slice(2).join("-")]; };
  function toLegacy(rows) {
    rows = rows || [];
    const hi = headerIndex(rows);
    if (hi < 0) return rows;
    const h = rows[hi].map(ns), ix = (...ks) => { for (const k of ks) { const i = h.indexOf(k); if (i >= 0) return i; } return -1; };
    const C = { code: ix("상품코드"), vcode: ix("업체품목코드"), name: ix("상품명", "품목명"), loc: ix("로케이션"), exp: ix("소비기한", "유통기한"), st: ix("재고상태"),
      qty: ix("재고수량"), avail: ix("가용수량"), alloc: ix("할당수량"), lot: ix("로트번호"), batch: ix("배치번호"), mfg: ix("제조일자"), owner: ix("화주"), plant: ix("물류센터"), unit: ix("단위") };
    const get = (r, i) => i < 0 ? "" : (r[i] ?? "");
    const s = (r, i) => String(get(r, i)).trim().replace(/\.0+$/, "");
    const out = [LEGACY_HEAD.slice()];
    for (let r = hi + 1; r < rows.length; r++) {
      const row = rows[r] || [], code = s(row, C.code);
      if (!code) continue;
      const [l1, l2, l3] = splitLoc(get(row, C.loc));
      out.push([code, s(row, C.vcode), String(get(row, C.name)).trim(), l1, l2, l3, day(get(row, C.exp), "0000-00-00"), "", state(get(row, C.st)),
        num(get(row, C.qty)), num(get(row, C.avail)), num(get(row, C.alloc)), "", "", String(get(row, C.lot)).trim(), day(get(row, C.mfg), ""),
        "", String(get(row, C.owner)).trim(), 0, 0, String(get(row, C.plant)).trim(), "", "", "", String(get(row, C.batch)).trim()]);
    }
    return out;
  }
  // ExcelJS 통합문서: 로케이션재고 시트를 찾아 예전 양식 'Sheet1'로 바꿈 (다른 시트는 그대로)
  function fixExcelJs(wb) {
    const val = c => { const v = c.value; if (v && typeof v === "object" && !(v instanceof Date)) return v.result ?? v.text ?? (v.richText ? v.richText.map(x => x.text).join("") : ""); return v ?? ""; };
    for (const ws of wb.worksheets.slice()) {
      const rows = [];
      for (let r = 1; r <= ws.rowCount; r++) { const row = ws.getRow(r), a = []; for (let c = 1; c <= ws.columnCount; c++) a.push(val(row.getCell(c))); rows.push(a); }
      if (!isLocation(rows)) continue;
      const leg = toLegacy(rows);
      const old = wb.getWorksheet("Sheet1"); if (old) wb.removeWorksheet(old.id);
      if (ws !== old) wb.removeWorksheet(ws.id);
      const nw = wb.addWorksheet("Sheet1");
      leg.forEach((vals, i) => { const row = nw.getRow(i + 1); vals.forEach((v, j) => { row.getCell(j + 1).value = v === "" ? null : v; }); });
      return true;
    }
    return false;
  }
  g.StockFormat = { isLocation, toLegacy, fixExcelJs, LEGACY_HEAD };
})(typeof globalThis !== "undefined" ? globalThis : window);
