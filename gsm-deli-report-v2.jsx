import React, { useState, useMemo, useRef, useEffect } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer,
  LineChart, Line, PieChart, Pie, Cell, CartesianGrid, AreaChart, Area, LabelList,
} from "recharts";

/* ================== CẤU HÌNH ================== */
// Đổi tài khoản tại đây — chặn UI phía client, không phải bảo mật thực sự
const USERS = { vantd: "vantd" };

const PARTNER_NAMES = {
  "db40d73e-1a81-430b-81d0-8d9593ca9109": "Shopee",
  "476168ec-cb99-4cc1-9412-a716b741b497": "Long Châu",
  "d37fdaf7-5a65-4b96-8d53-60816ecffaef": "Capichi",
  "fc1ae730-2766-4c23-b663-3e2509348e7b": "Circle K",
  "39ec9a6f-6d59-44e0-b4c2-b159a3ebe033": "Katinat",
  "f2850af9-75fb-460e-8981-8ca35fe8e0ba": "KiotViet",
  "68865f30-26d3-44b6-bb8e-5569c82c409d": "Viettel Post",
};
const SHOPEE_ID = "db40d73e-1a81-430b-81d0-8d9593ca9109";
const ROUTE_SN = "Green Express 10 Points"; // Express Route
const SN_DISPLAY = {
  "Green Express": "Xanh Express",
  "Green Express 2H": "Xanh Express 2H",
  "Green Express 4H": "Xanh Express 4H",
  "Green Express 10 Points": "Express Route",
  "Green Van": "Green Van",
  "Green Food": "Xanh Ngon",
  "Bship Express": "Bship Express",
};

/* ---- Persistent storage (users & logs) — shared cho mọi người dùng artifact ---- */
const sget = async (k) => { try { const r = await window.storage.get(k, true); return r ? JSON.parse(r.value) : null; } catch (e) { return null; } };
const sset = async (k, v) => { try { await window.storage.set(k, JSON.stringify(v), true); } catch (e) { /* storage không khả dụng */ } };
const DEFAULT_USERS = [{ u: "vantd", p: "vantd", role: "Admin", status: true, created: "2026-07-03" }];
const nowStr = () => new Date().toLocaleString("vi-VN", { hour12: false });
const browserName = () => {
  const ua = navigator.userAgent;
  if (ua.indexOf("Edg") >= 0) return "Edge";
  if (ua.indexOf("Chrome") >= 0) return "Chrome";
  if (ua.indexOf("Firefox") >= 0) return "Firefox";
  if (ua.indexOf("Safari") >= 0) return "Safari";
  return "Khác";
};

// corporate_id → brand (theo KB Phần 7)
const CORP_BRANDS = {
  "1000011724": "Jollibee", "1000011725": "Jollibee", "1000011726": "Jollibee", "1000011727": "Jollibee",
  "1000010921": "Aeon", "1000001627": "Aeon", "1000009438": "Aeon", "1000002462": "Aeon",
  "1000012898": "Aeon", "1000012896": "Aeon", "1000012895": "Aeon", "1000000897": "Aeon",
  "1000043704": "Greenfeed", "1000043584": "Dalat Hasfarm", "1000011588": "CN Hoa Biển",
  "1000044707": "CNDN Hoa Biển", "1000044391": "Non Garden", "1000044392": "SG Link",
  "1000044206": "Ajinomoto", "1000044207": "CPG Retail", "1000042890": "ONEMOUNTS",
  "1000000014": "Vinaplace", "1000045019": "VNPOST HN",
};

const CANCEL_VN = {
  cancelorder_fail_to_match_driver: "Rất tiếc, không tìm thấy tài xế phù hợp",
  cancelorder_fail_to_rematch_driver: "Không tìm được tài xế thay thế",
  cancelorder_wait_driver_too_long: "Chờ tài xế quá lâu",
  cancelorder_change_their_plan: "Khách đổi kế hoạch",
  cancelorder_wrong_order_info: "Sai thông tin đơn",
  cancelorder_other_reason: "Lý do khác",
  cancelorder_payment_not_success: "Thanh toán không thành công",
  system_partner_cancel_order: "Đối tác hủy đơn",
  cancelorder_fd_cus_no_driver: "Không có tài xế",
  cancelorder_fd_cus_change_item: "Muốn đổi món",
  cancelorder_driver_ask_cancel: "Tài xế yêu cầu hủy",
  cancelorder_fd_cus_wrong_address: "Sai địa chỉ",
  cancelorder_fd_cus_cannot_contact_driver: "KH không liên lạc được tài xế",
  cancelorder_cannot_contact_sender: "Không thể liên hệ người gửi",
  cancelorder_cannot_contact_receiver: "Không thể liên hệ người nhận",
  cancelorder_cannot_contact_driver: "Không liên lạc được tài xế",
  cancelorder_fd_cus_use_other_platform: "Dùng dịch vụ giao đồ ăn khác",
  cancelorder_fd_cus_driver_request_cancel: "Tài xế yêu cầu KH hủy",
  cancelorder_fd_driver_wait_too_long_at_the_store: "Đợi quá lâu tại cửa hàng",
  cancelorder_vehicle_breakdown: "Xe hỏng / sự cố kỹ thuật",
  cancelorder_fd_store_item_out_of_stock: "Cửa hàng hết hàng",
  cancelorder_fd_driver_vehicle_issue: "Sự cố phương tiện",
  cancelorder_fd_driver_cannot_find_store_location: "Không tìm được vị trí cửa hàng",
  cancelorder_driver_so_far: "Tài xế quá xa",
  cancelorder_pickup_so_far: "Điểm lấy hàng quá xa",
  cancelorder_driver_want_to_cancel: "Tài xế muốn hủy chuyến",
  cancelorder_restricted_road: "Đường cấm / hạn chế",
  cancelorder_ride_do_not_appear: "Tài xế không xuất hiện",
  cancelorder_fd_driver_customer_location_is_too_far: "Vị trí khách quá xa",
};
const reasonLabel = (r) => (r.ck && CANCEL_VN[r.ck]) || r.crs || (r.ck ? r.ck.replace(/^cancelorder_/, "").replace(/_/g, " ") : "Không rõ");

/* ================== 12 MART (Logic metrics) ================== */
const countKeys = (rows, keyFn) => { const s = new Set(); for (const r of rows) { const k = keyFn(r); if (k !== null && k !== undefined) s.add(k); } return s.size; };
const weekKeyOf = (d) => { const dt = new Date(d + "T00:00:00Z"); const day = (dt.getUTCDay() + 6) % 7; dt.setUTCDate(dt.getUTCDate() - day); return dt.toISOString().slice(0, 10); };
const MARTS = [
  { id: "mv_daily_summary", desc: "KPI dashboard tổng quan — daily summary per city/service/status",
    schema: ["report_date", "pickup_city", "service_name", "status", "total_orders", "total_gmv", "aov", "distinct_drivers"],
    del: "DELETE FROM mv_daily_summary WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_daily_summary\nSELECT\n  date_trunc('day', create_time),\n  pickup_city,\n  {{SVC}},\n  status,\n  count(*),\n  sum(total_fee),\n  avg(total_fee),\n  count(distinct sap_profile_id)\nFROM orders\nWHERE create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3, 4",
    compute: (rows) => countKeys(rows, (r) => r.city + "|" + r.sn + "|" + r.st) },
  { id: "mv_hourly_summary", desc: "Aggregation theo giờ — dùng ở analytics dashboard",
    schema: ["report_hour", "pickup_city", "service_name", "total_orders", "completed_orders"],
    del: "DELETE FROM mv_hourly_summary\nWHERE report_hour >= {{DATE}}\n  AND report_hour < {{DATE}} + interval '1 day'",
    ins: "INSERT INTO mv_hourly_summary\nSELECT\n  date_trunc('hour', create_time),\n  pickup_city,\n  {{SVC}},\n  count(*),\n  count(*) FILTER (WHERE status = 'COMPLETED')\nFROM orders\nWHERE create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => r.h + "|" + r.city + "|" + r.sn) },
  { id: "mv_cancel_matrix", desc: "Ma trận hủy — cancel_by × cancel_key theo ngày",
    schema: ["report_date", "cancel_by", "cancel_key", "cancel_count"],
    del: "DELETE FROM mv_cancel_matrix WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_cancel_matrix\nSELECT\n  date_trunc('day', create_time),\n  coalesce(cancel_by, 'UNKNOWN'),\n  cancel_key,\n  count(*)\nFROM orders\nWHERE status = 'CANCELLED'\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => (r.st === "CANCELLED" ? (r.cb || "UNKNOWN") + "|" + (r.ck || "?") : null)) },
  { id: "mv_brand_summary", desc: "Hiệu suất Brand (Food) — stacked bar dashboard",
    schema: ["report_date", "brand_name", "total_orders", "completed", "cancelled", "gmv"],
    del: "DELETE FROM mv_brand_summary WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_brand_summary\nSELECT\n  date_trunc('day', create_time),\n  brand_name,\n  count(*),\n  count(*) FILTER (WHERE status = 'COMPLETED'),\n  count(*) FILTER (WHERE status = 'CANCELLED'),\n  sum(total_fee) FILTER (WHERE status = 'COMPLETED')\nFROM orders\nWHERE brand_name IS NOT NULL\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2",
    compute: (rows) => countKeys(rows, (r) => r.br || null) },
  { id: "mv_partner_summary", desc: "B2B partner KPI theo partner_id (không dùng tên — QUY TẮC 1)",
    schema: ["report_date", "partner_id", "total_orders", "completed", "gmv", "distinct_drivers"],
    del: "DELETE FROM mv_partner_summary WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_partner_summary\nSELECT\n  date_trunc('day', create_time),\n  partner_id,\n  count(*),\n  count(*) FILTER (WHERE status = 'COMPLETED'),\n  sum(total_fee) FILTER (WHERE status = 'COMPLETED'),\n  count(distinct sap_profile_id) FILTER (WHERE status = 'COMPLETED')\nFROM orders\nWHERE partner_id IS NOT NULL\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2",
    compute: (rows) => countKeys(rows, (r) => r.pid) },
  { id: "mv_driver_active", desc: "TX Active — tài xế có ≥1 đơn COMPLETED (chuẩn KB 6.8)",
    schema: ["report_date", "pickup_city", "service_name", "active_drivers"],
    del: "DELETE FROM mv_driver_active WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_driver_active\nSELECT\n  date_trunc('day', create_time),\n  pickup_city,\n  {{SVC}},\n  count(distinct sap_profile_id)\nFROM orders\nWHERE status = 'COMPLETED'\n  AND sap_profile_id IS NOT NULL\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => (r.st === "COMPLETED" && r.drv ? r.drv : null)) },
  { id: "mv_weekday_hour", desc: "Heatmap Thứ × Giờ — Shopee/Express Route analytics",
    schema: ["weekday", "report_hour", "service_name", "total_orders"],
    del: "DELETE FROM mv_weekday_hour\nWHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_weekday_hour\nSELECT\n  extract(isodow FROM create_time),\n  extract(hour FROM create_time),\n  {{SVC}},\n  count(*)\nFROM orders\nWHERE create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => r.sn + "|" + r.h) },
  { id: "mv_shopee_daily", desc: "Shopee daily KPI — filter partner_id UUID Shopee",
    schema: ["report_date", "pickup_city", "status", "total_orders"],
    del: "DELETE FROM mv_shopee_daily WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_shopee_daily\nSELECT\n  date_trunc('day', create_time),\n  pickup_city,\n  status,\n  count(*)\nFROM orders\nWHERE partner_id = 'db40d73e-1a81-430b-81d0-8d9593ca9109'\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => (r.pid === SHOPEE_ID ? r.city + "|" + r.st : null)) },
  { id: "mv_route_daily", desc: "Express Route daily — service Green Express 10 Points",
    schema: ["report_date", "report_hour", "status", "total_orders"],
    del: "DELETE FROM mv_route_daily WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_route_daily\nSELECT\n  date_trunc('day', create_time),\n  extract(hour FROM create_time),\n  status,\n  count(*)\nFROM orders\nWHERE service_name = 'Green Express 10 Points'\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => (r.sn === ROUTE_SN ? r.h + "|" + r.st : null)) },
  { id: "mv_service_share", desc: "Thị phần dịch vụ — service comparison bars",
    schema: ["report_date", "service_name", "total_orders", "completed"],
    del: "DELETE FROM mv_service_share WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_service_share\nSELECT\n  date_trunc('day', create_time),\n  {{SVC}},\n  count(*),\n  count(*) FILTER (WHERE status = 'COMPLETED')\nFROM orders\nWHERE create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2",
    compute: (rows) => countKeys(rows, (r) => r.sn || null) },
  { id: "mv_city_summary", desc: "Tổng hợp theo tỉnh/thành — heatmap & panel DoD/WoW",
    schema: ["report_date", "pickup_city", "status", "total_orders", "gmv"],
    del: "DELETE FROM mv_city_summary WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_city_summary\nSELECT\n  date_trunc('day', create_time),\n  pickup_city,\n  status,\n  count(*),\n  sum(total_fee) FILTER (WHERE status = 'COMPLETED')\nFROM orders\nWHERE create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => r.city + "|" + r.st) },
  { id: "mv_cancel_reason_top", desc: "Top lý do hủy — donut chart Shopee/Route",
    schema: ["report_date", "cancel_key", "cancel_reason_vn", "cancel_count"],
    del: "DELETE FROM mv_cancel_reason_top WHERE report_date = {{DATE}}",
    ins: "INSERT INTO mv_cancel_reason_top\nSELECT\n  date_trunc('day', create_time),\n  cancel_key,\n  cancel_reason,\n  count(*)\nFROM orders\nWHERE status = 'CANCELLED'\n  AND create_time >= {{DATE}}\n  AND create_time <  {{DATE}} + interval '1 day'\nGROUP BY 1, 2, 3",
    compute: (rows) => countKeys(rows, (r) => (r.st === "CANCELLED" ? reasonLabel(r) : null)) },
];

const TABS = [
  { id: "food", label: "Food (Xanh Ngon)", match: (r) => r.svc === "FOOD-DELIVERY" },
  { id: "ex1h", label: "Express 1H 2W", match: (r) => r.svc === "EXPRESS-ONDEMAND" && r.tm === "Motorcycle" },
  { id: "van", label: "Express Van", match: (r) => r.tm === "Truck" },
  { id: "ex2h", label: "Express 2H", match: (r) => r.svc === "EXPRESS-SAMEDAY" },
  { id: "allex", label: "All Express", match: (r) => r.svc && r.svc.indexOf("EXPRESS") === 0 },
  { id: "partner", label: "Partner Performance", match: (r) => !!r.pid },
];

/* ================== TIỆN ÍCH ================== */
const nf = new Intl.NumberFormat("en-US");
const fmtN = (v) => (v === null || v === undefined ? "—" : nf.format(v));
const fmtK = (v) => (v >= 1000 ? (v / 1000).toFixed(v >= 10000 ? 0 : 1) + "k" : String(v));
const pctChange = (cur, prev) => (prev ? ((cur - prev) / prev) * 100 : null);
const shiftDate = (ds, n) => { const d = new Date(ds + "T00:00:00Z"); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); };
const dispDate = (ds) => (ds ? ds.slice(8, 10) + "/" + ds.slice(5, 7) + "/" + ds.slice(0, 4) : "—");
const dispDM = (ds) => (ds ? ds.slice(8, 10) + "/" + ds.slice(5, 7) : "—");
const weekdayVN = (ds) => ["CN", "T2", "T3", "T4", "T5", "T6", "T7"][new Date(ds + "T00:00:00Z").getUTCDay()];
const WD_ORDER = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"];

const crColor = (pct, req) => {
  if (!req) return { background: "#f1f5f9", color: "#cbd5e1" };
  if (pct >= 90) return { background: "#16a34a", color: "#fff", fontWeight: 600 };
  if (pct >= 80) return { background: "#bbf7d0", color: "#166534", fontWeight: 600 };
  return { background: "#fecaca", color: "#991b1b", fontWeight: 600 };
};
const cntColor = (v, max) => {
  if (!v) return { background: "#f8fafc", color: "#cbd5e1" };
  const a = Math.min(0.85, 0.1 + 0.75 * (v / (max || 1)));
  return { background: `rgba(37,99,235,${a.toFixed(2)})`, color: a > 0.45 ? "#fff" : "#1e3a8a", fontWeight: 600 };
};
const heatOrange = (v, max) => {
  if (!v) return { background: "#f8fafc", color: "#cbd5e1" };
  const a = Math.min(0.9, 0.08 + 0.82 * (v / (max || 1)));
  return { background: `rgba(249,115,22,${a.toFixed(2)})`, color: a > 0.5 ? "#fff" : "#9a3412", fontWeight: 600 };
};
const redShare = (v, max) => {
  if (!v) return { background: "#fff", color: "#e2e8f0" };
  const a = Math.min(0.95, 0.12 + 0.83 * (v / (max || 1)));
  return { background: `rgba(190,18,60,${a.toFixed(2)})`, color: a > 0.4 ? "#fff" : "#9f1239", fontWeight: 700 };
};
const trendStyle = (v, hb = true) => {
  if (v === null || v === undefined || isNaN(v)) return { color: "#94a3b8" };
  const good = hb ? v >= 0 : v <= 0;
  return { color: good ? "#16a34a" : "#dc2626", fontWeight: 600 };
};
const fmtDelta = (v, u) => (v === null || v === undefined || isNaN(v) ? "—" : (v >= 0 ? "+" : "") + v.toFixed(1) + u);

/* ================== PARSE ================== */
function parseWorkbook(buf) {
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  if (!data.length) return { rows: [], maxTsByDate: {} };
  const header = data[0].map((h) => String(h || "").trim());
  const ix = (n) => header.indexOf(n);
  const iSt = ix("Status"), iSvc = ix("Service Type"), iTm = ix("Travel Mode"),
    iCt = ix("Create Time"), iPid = ix("Partner Id"), iDrv = ix("Sap Profile Id"),
    iCity = ix("Pickup City"), iFee = ix("Total Fee Display"), iSn = ix("Service Name"),
    iCb = ix("Cancel By"), iCk = ix("Cancel Key"), iCr = ix("Cancel Reason"),
    iBr = ix("Brand Name"), iCorp = ix("Corporate ID");
  const cityCanon = new Map();
  const rows = []; const maxTsByDate = {};
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r || r[iCt] === null || r[iCt] === undefined) continue;
    let d, h, ts;
    const ct = r[iCt];
    if (typeof ct === "number") {
      const dc = XLSX.SSF.parse_date_code(ct);
      if (!dc) continue;
      d = `${dc.y}-${String(dc.m).padStart(2, "0")}-${String(dc.d).padStart(2, "0")}`;
      h = dc.H; ts = `${String(dc.H).padStart(2, "0")}:${String(dc.M).padStart(2, "0")}`;
    } else {
      const s = String(ct).trim();
      if (s.length < 13) continue;
      d = s.slice(0, 10); h = parseInt(s.slice(11, 13), 10); ts = s.slice(11, 16);
    }
    if (isNaN(h)) continue;
    let city = r[iCity] ? String(r[iCity]).trim() : "Không xác định";
    const key = city.toLowerCase();
    if (cityCanon.has(key)) city = cityCanon.get(key); else cityCanon.set(key, city);
    rows.push({
      d, h,
      st: r[iSt] ? String(r[iSt]).trim().toUpperCase() : "",
      svc: r[iSvc] ? String(r[iSvc]).trim().toUpperCase() : "",
      sn: r[iSn] ? String(r[iSn]).trim() : "",
      tm: r[iTm] ? String(r[iTm]).trim() : "",
      pid: r[iPid] ? String(r[iPid]).trim() : null,
      drv: r[iDrv] ? String(r[iDrv]).trim() : null,
      city,
      fee: typeof r[iFee] === "number" ? r[iFee] : 0,
      cb: r[iCb] ? String(r[iCb]).trim().toUpperCase() : null,
      ck: r[iCk] ? String(r[iCk]).trim() : null,
      crs: r[iCr] ? String(r[iCr]).trim() : null,
      br: r[iBr] ? String(r[iBr]).trim() : null,
      corp: typeof r[iCorp] === "number" ? String(Math.round(r[iCorp])) : (r[iCorp] ? String(r[iCorp]).trim() : null),
    });
    if (!maxTsByDate[d] || ts > maxTsByDate[d]) maxTsByDate[d] = ts;
  }
  return { rows, maxTsByDate };
}

/* ================== AGGREGATE ================== */
function aggregate(rows, match, prov, pid) {
  const map = new Map();
  let totReq = 0, totComp = 0, totGmv = 0;
  const totDrv = new Set();
  const hourTot = Array.from({ length: 24 }, () => ({ req: 0, comp: 0, drv: new Set() }));
  for (const r of rows) {
    if (!match(r)) continue;
    if (prov && r.city !== prov) continue;
    if (pid && r.pid !== pid) continue;
    let p = map.get(r.city);
    if (!p) { p = { name: r.city, req: 0, comp: 0, drv: new Set(), hours: Array.from({ length: 24 }, () => ({ req: 0, comp: 0, drv: new Set() })) }; map.set(r.city, p); }
    p.req++; totReq++;
    p.hours[r.h].req++; hourTot[r.h].req++;
    if (r.st === "COMPLETED") {
      p.comp++; totComp++; totGmv += r.fee;
      p.hours[r.h].comp++; hourTot[r.h].comp++;
      if (r.drv) { p.drv.add(r.drv); totDrv.add(r.drv); p.hours[r.h].drv.add(r.drv); hourTot[r.h].drv.add(r.drv); }
    }
  }
  const provs = [...map.values()].map((p) => ({
    name: p.name, req: p.req, comp: p.comp, drv: p.drv.size,
    cr: p.req ? (p.comp / p.req) * 100 : null,
    hours: p.hours.map((x) => ({ req: x.req, comp: x.comp, drv: x.drv.size })),
  })).sort((a, b) => b.req - a.req);
  return {
    totReq, totComp, totGmv, totDrv: totDrv.size,
    cr: totReq ? (totComp / totReq) * 100 : null,
    provs, hourTot: hourTot.map((x) => ({ req: x.req, comp: x.comp, drv: x.drv.size })),
  };
}

function filterRows(rows, match, prov, pid) {
  const out = [];
  for (const r of rows) {
    if (!match(r)) continue;
    if (prov && r.city !== prov) continue;
    if (pid && r.pid !== pid) continue;
    out.push(r);
  }
  return out;
}

/* ================== UI PHỤ ================== */
const Card = ({ children, style }) => (
  <div style={{ background: "#fff", border: "1px solid #e2e8f0", borderRadius: 12, padding: 18, ...style }}>{children}</div>
);
const SectionTitle = ({ children, right }) => (
  <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 12 }}>
    <div style={{ fontSize: 12, letterSpacing: 1, fontWeight: 700, color: "#64748b", textTransform: "uppercase" }}>{children}</div>
    {right}
  </div>
);
function ToggleGroup({ options, value, onChange }) {
  return (
    <div style={{ display: "flex", gap: 4 }}>
      {options.map((o) => (
        <button key={o.id} onClick={() => onChange(o.id)} style={{
          padding: "4px 10px", fontSize: 12, borderRadius: 6, cursor: "pointer",
          border: "1px solid " + (value === o.id ? "#2563eb" : "#e2e8f0"),
          background: value === o.id ? "#2563eb" : "#fff",
          color: value === o.id ? "#fff" : "#475569", fontWeight: 600,
        }}>{o.label}</button>
      ))}
    </div>
  );
}
const SmallBtn = ({ label, onClick }) => (
  <button onClick={onClick} style={{ padding: "4px 10px", fontSize: 12, borderRadius: 6, border: "1px solid #e2e8f0", background: "#fff", color: "#475569", cursor: "pointer", fontWeight: 600 }}>{label}</button>
);
const copyAoA = (aoa) => navigator.clipboard && navigator.clipboard.writeText(aoa.map((r) => r.map((c) => (c === null || c === undefined ? "" : c)).join("\t")).join("\n"));
const excelAoA = (aoa, name) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), "Data");
  XLSX.writeFile(wb, name + ".xlsx");
};

function KpiCard({ title, value, dod, wow, d1, d7, unit, sub }) {
  return (
    <Card style={{ flex: 1, minWidth: 230, padding: "18px 22px" }}>
      <div style={{ fontSize: 11, letterSpacing: 1, color: "#64748b", fontWeight: 700, textTransform: "uppercase" }}>{title}</div>
      <div style={{ fontSize: 30, fontWeight: 800, color: "#0f172a", margin: "6px 0 4px" }}>{value}</div>
      <div style={{ fontSize: 12, display: "flex", gap: 10 }}>
        <span style={trendStyle(dod)}>{fmtDelta(dod, unit)} <span style={{ color: "#94a3b8", fontWeight: 400 }}>DoD</span></span>
        <span style={trendStyle(wow)}>{fmtDelta(wow, unit)} <span style={{ color: "#94a3b8", fontWeight: 400 }}>WoW</span></span>
      </div>
      <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 8 }}>D-1: {d1}</div>
      <div style={{ fontSize: 11, color: "#94a3b8" }}>D-7: {d7}</div>
      {sub && <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 4 }}>{sub}</div>}
    </Card>
  );
}

/* Thanh bar phân kỳ (DoD/WoW panel) */
function DivergingRow({ label, val, mode, bold }) {
  const W = 90; // nửa chiều rộng vùng bar
  const disp = val === null ? "—" : mode === "pct" ? fmtDelta(val, "%") : (val >= 0 ? "+" : "") + fmtN(Math.round(val));
  const mag = val === null ? 0 : Math.min(1, Math.abs(val) / (mode === "pct" ? 100 : Math.max(1, Math.abs(val))));
  const w = val === null ? 0 : Math.max(3, mag * W);
  const pos = val !== null && val >= 0;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "3.5px 0", fontSize: 11.5 }}>
      <div style={{ width: 130, textAlign: "right", color: bold ? "#0f172a" : "#475569", fontWeight: bold ? 800 : 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{label}</div>
      <div style={{ position: "relative", width: W * 2, height: 12, flexShrink: 0 }}>
        <div style={{ position: "absolute", left: W, top: 0, bottom: 0, width: 1, background: "#e2e8f0" }} />
        {val !== null && (
          <div style={{
            position: "absolute", top: 1, height: 10, borderRadius: 3,
            left: pos ? W : W - w, width: w,
            background: pos ? "#86efac" : "#fca5a5",
          }} />
        )}
      </div>
      <div style={{ width: 56, ...trendStyle(val), fontSize: 11 }}>{disp}</div>
    </div>
  );
}

/* ================== LOGIN ================== */
function Login({ onOk, users }) {
  const [u, setU] = useState(""); const [p, setP] = useState(""); const [err, setErr] = useState("");
  const submit = () => {
    const acc = users.find((x) => x.u === u.trim() && x.p === p && x.status !== false);
    if (acc) onOk(acc); else setErr("Sai tên đăng nhập hoặc mật khẩu (hoặc tài khoản đã khóa)");
  };
  return (
    <div style={{ minHeight: "100vh", background: "#0f172a", display: "flex", alignItems: "center", justifyContent: "center", fontFamily: "'Inter',system-ui,sans-serif" }}>
      <div style={{ background: "#fff", borderRadius: 16, padding: 36, width: 340, boxShadow: "0 20px 60px rgba(0,0,0,.4)" }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 22 }}>
          <div style={{ width: 38, height: 38, borderRadius: 10, background: "#0f172a", color: "#4ade80", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 800 }}>G</div>
          <div>
            <div style={{ fontWeight: 800, fontSize: 17, color: "#0f172a" }}>GSM-Deli</div>
            <div style={{ fontSize: 11, color: "#64748b" }}>Báo cáo Vận hành</div>
          </div>
        </div>
        <label style={{ fontSize: 12, fontWeight: 600, color: "#475569" }}>Tên đăng nhập</label>
        <input value={u} onChange={(e) => setU(e.target.value)} style={{ width: "100%", boxSizing: "border-box", margin: "5px 0 14px", padding: "9px 12px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 14 }} />
        <label style={{ fontSize: 12, fontWeight: 600, color: "#475569" }}>Mật khẩu</label>
        <input type="password" value={p} onChange={(e) => setP(e.target.value)} onKeyDown={(e) => e.key === "Enter" && submit()} style={{ width: "100%", boxSizing: "border-box", margin: "5px 0 6px", padding: "9px 12px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 14 }} />
        {err && <div style={{ color: "#dc2626", fontSize: 12, marginBottom: 6 }}>{err}</div>}
        <button onClick={submit} style={{ width: "100%", marginTop: 10, padding: "10px 0", background: "#0f172a", color: "#fff", border: "none", borderRadius: 8, fontSize: 14, fontWeight: 700, cursor: "pointer" }}>Đăng nhập</button>
        <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 14, lineHeight: 1.5 }}>Phiên đăng nhập và dữ liệu chỉ tồn tại trong tab hiện tại.</div>
      </div>
    </div>
  );
}

/* ================== APP ================== */
export default function App() {
  const [user, setUser] = useState(null);
  const [page, setPage] = useState("daily");
  const [tab, setTab] = useState("food");
  const [rowsByDate, setRowsByDate] = useState({});
  const [maxTsByDate, setMaxTsByDate] = useState({});
  const [selDate, setSelDate] = useState(null);
  const [provFilter, setProvFilter] = useState("");
  const [pidFilter, setPidFilter] = useState("");
  const [hmMode, setHmMode] = useState("cr");
  const [panelMode, setPanelMode] = useState("pct");
  const [expanded, setExpanded] = useState({});
  const [loading, setLoading] = useState(false);
  // Shopee page state
  const [spFrom, setSpFrom] = useState(null);
  const [spTo, setSpTo] = useState(null);
  const [spSvc, setSpSvc] = useState("");
  const [spCity, setSpCity] = useState("");
  const [crView, setCrView] = useState("day");
  // Express Route page
  const [erFrom, setErFrom] = useState(null);
  const [erTo, setErTo] = useState(null);
  const [erCity, setErCity] = useState("");
  const [erCrView, setErCrView] = useState("day");
  const [erCmpMode, setErCmpMode] = useState("prev"); // prev = kỳ trước liền kề, wow = lùi 7 ngày
  const [erMxPct, setErMxPct] = useState(false);
  const fileRef = useRef(null);
  // Quản trị
  const [users, setUsers] = useState(DEFAULT_USERS);
  const [accessLogs, setAccessLogs] = useState([]);
  const [actionLogs, setActionLogs] = useState([]);
  const [adminTab, setAdminTab] = useState("data");
  const [uForm, setUForm] = useState(null); // {idx:null|number, u, p, role, status, err}
  const [storageOk, setStorageOk] = useState(false);

  useEffect(() => {
    (async () => {
      const u = await sget("users");
      if (u && u.length) { setUsers(u); setStorageOk(true); }
      else { await sset("users", DEFAULT_USERS); setStorageOk(!!(await sget("users"))); }
      const la = await sget("logs-access"); if (la) setAccessLogs(la);
      const lx = await sget("logs-action"); if (lx) setActionLogs(lx);
    })();
  }, []);

  const saveUsers = (nx) => { setUsers(nx); sset("users", nx); };
  const logAction = (act, detail) => {
    if (!user) return;
    const e = { u: user.u, act, detail, page: "/" + page, t: nowStr() };
    setActionLogs((prev) => { const nx = [e, ...prev].slice(0, 500); sset("logs-action", nx); return nx; });
  };
  const onLogin = (acc) => {
    setUser(acc);
    const e = { u: acc.u, login: nowStr(), browser: browserName() };
    setAccessLogs((prev) => { const nx = [e, ...prev].slice(0, 200); sset("logs-access", nx); return nx; });
  };

  const dates = useMemo(() => Object.keys(rowsByDate).sort(), [rowsByDate]);

  const handleFiles = (files) => {
    if (!files || !files.length) return;
    setLoading(true);
    setTimeout(async () => {
      const nextRows = { ...rowsByDate }; const nextTs = { ...maxTsByDate };
      for (const f of files) {
        try {
          const buf = await f.arrayBuffer();
          const { rows, maxTsByDate: mts } = parseWorkbook(buf);
          for (const r of rows) { if (!nextRows[r.d]) nextRows[r.d] = []; nextRows[r.d].push(r); }
          for (const [d, t] of Object.entries(mts)) if (!nextTs[d] || t > nextTs[d]) nextTs[d] = t;
        } catch (e) { /* bỏ qua file lỗi */ }
      }
      setRowsByDate(nextRows); setMaxTsByDate(nextTs);
      const all = Object.keys(nextRows).sort();
      if (all.length) {
        setSelDate(all[all.length - 1]);
        setSpTo(all[all.length - 1]);
        setSpFrom(all[Math.max(0, all.length - 7)]);
      }
      logAction("Tải dữ liệu", files.length + " file · " + all.length + " ngày dữ liệu");
      setLoading(false);
    }, 50);
  };
  const removeDate = (d) => {
    const nr = { ...rowsByDate }; delete nr[d]; setRowsByDate(nr);
    const all = Object.keys(nr).sort();
    setSelDate(all.length ? all[all.length - 1] : null);
  };

  const tabDef = TABS.find((t) => t.id === tab);
  const dayRows = selDate ? rowsByDate[selDate] || [] : [];
  const d1 = selDate ? shiftDate(selDate, -1) : null;
  const d7 = selDate ? shiftDate(selDate, -7) : null;
  const d1Rows = d1 && rowsByDate[d1] ? rowsByDate[d1] : null;
  const d7Rows = d7 && rowsByDate[d7] ? rowsByDate[d7] : null;
  const lockedPid = pidFilter || null;

  const agg = useMemo(() => aggregate(dayRows, tabDef.match, provFilter || null, lockedPid), [dayRows, tab, provFilter, lockedPid]);
  const agg1 = useMemo(() => (d1Rows ? aggregate(d1Rows, tabDef.match, provFilter || null, lockedPid) : null), [d1Rows, tab, provFilter, lockedPid]);
  const agg7 = useMemo(() => (d7Rows ? aggregate(d7Rows, tabDef.match, provFilter || null, lockedPid) : null), [d7Rows, tab, provFilter, lockedPid]);

  const provOptions = useMemo(() => {
    const s = new Map();
    for (const r of dayRows) s.set(r.city, (s.get(r.city) || 0) + 1);
    return [...s.entries()].sort((a, b) => b[1] - a[1]).map((x) => x[0]);
  }, [dayRows]);
  const pidOptions = useMemo(() => {
    const s = new Set();
    for (const r of dayRows) if (r.pid) s.add(r.pid);
    return [...s].map((p) => ({ id: p, name: PARTNER_NAMES[p] || p.slice(0, 8) + "…" })).sort((a, b) => a.name.localeCompare(b.name));
  }, [dayRows]);
  const maxHour = useMemo(() => { let m = -1; agg.hourTot.forEach((x, i) => { if (x.req > 0) m = i; }); return m; }, [agg]);

  if (!user) return <Login onOk={onLogin} users={users} />;
  const hasData = dates.length > 0;

  /* ---------- Heatmap Giờ × Tỉnh ---------- */
  const cellVal = (c) => hmMode === "cr" ? (c.req ? Math.round((c.comp / c.req) * 100) : null) : hmMode === "req" ? c.req : hmMode === "comp" ? c.comp : c.drv;
  const cntMax = hmMode !== "cr" ? Math.max(1, ...agg.provs.flatMap((p) => p.hours.map((c) => cellVal(c) || 0))) : 1;
  const heatmapAoA = () => {
    const head = ["Tỉnh/Thành", ...Array.from({ length: 24 }, (_, i) => String(i).padStart(2, "0")), "AVG CR%", "Tổng YC", "DoD CR (pp)", "WoW CR (pp)"];
    const val = (c) => cellVal(c);
    const body = agg.provs.map((p) => {
      const p1 = agg1 && agg1.provs.find((x) => x.name === p.name);
      const p7 = agg7 && agg7.provs.find((x) => x.name === p.name);
      return [p.name, ...p.hours.map(val), p.cr === null ? null : +p.cr.toFixed(1), p.req,
        p1 && p1.cr !== null && p.cr !== null ? +(p.cr - p1.cr).toFixed(1) : null,
        p7 && p7.cr !== null && p.cr !== null ? +(p.cr - p7.cr).toFixed(1) : null];
    });
    return [head, ...body];
  };

  const Heatmap = () => (
    <Card style={{ marginTop: 18 }}>
      <SectionTitle right={
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <ToggleGroup value={hmMode} onChange={setHmMode} options={[{ id: "cr", label: "CR%" }, { id: "req", label: "Tổng yêu cầu" }, { id: "comp", label: "YC HT" }, { id: "drv", label: "Tài xế" }]} />
          <SmallBtn label="⧉ Copy" onClick={() => copyAoA(heatmapAoA())} />
          <SmallBtn label="⬇ Excel" onClick={() => excelAoA(heatmapAoA(), `heatmap_${tab}_${selDate}`)} />
        </div>
      }>Heatmap theo giờ × Tỉnh/Thành</SectionTitle>
      <div style={{ overflowX: "auto" }}>
        <table style={{ borderCollapse: "separate", borderSpacing: 3, fontSize: 12, minWidth: 1200 }}>
          <thead><tr>
            <th style={{ textAlign: "left", padding: "4px 8px", color: "#64748b", fontWeight: 600, position: "sticky", left: 0, background: "#fff" }}>Tỉnh/Thành</th>
            {Array.from({ length: 24 }, (_, i) => <th key={i} style={{ minWidth: 34, color: "#94a3b8", fontWeight: 600 }}>{String(i).padStart(2, "0")}</th>)}
            <th style={{ color: "#64748b", minWidth: 64 }}>AVG CR%</th><th style={{ color: "#64748b", minWidth: 70 }}>Tổng YC</th>
            <th style={{ color: "#64748b", minWidth: 70 }}>DoD CR%</th><th style={{ color: "#64748b", minWidth: 70 }}>WoW CR%</th>
          </tr></thead>
          <tbody>
            {agg.provs.map((p) => {
              const p1 = agg1 && agg1.provs.find((x) => x.name === p.name);
              const p7 = agg7 && agg7.provs.find((x) => x.name === p.name);
              const dod = p1 && p1.cr !== null && p.cr !== null ? p.cr - p1.cr : null;
              const wow = p7 && p7.cr !== null && p.cr !== null ? p.cr - p7.cr : null;
              return (
                <tr key={p.name}>
                  <td style={{ padding: "4px 8px", fontWeight: 600, color: "#334155", whiteSpace: "nowrap", position: "sticky", left: 0, background: "#fff" }}>{p.name}</td>
                  {p.hours.map((c, i) => {
                    const v = cellVal(c);
                    const st = hmMode === "cr" ? crColor(v, c.req) : cntColor(v, cntMax);
                    return <td key={i} style={{ ...st, textAlign: "center", borderRadius: 5, padding: "5px 2px", minWidth: 34 }}>{v === null || (hmMode !== "cr" && !v) ? "" : v}</td>;
                  })}
                  <td style={{ ...crColor(p.cr, p.req), textAlign: "center", borderRadius: 5, padding: "5px 4px" }}>{p.cr === null ? "—" : p.cr.toFixed(1) + "%"}</td>
                  <td style={{ textAlign: "center", fontWeight: 700, color: "#334155" }}>{fmtN(p.req)}</td>
                  <td style={{ textAlign: "center", ...trendStyle(dod) }}>{fmtDelta(dod, "pp")}</td>
                  <td style={{ textAlign: "center", ...trendStyle(wow) }}>{fmtDelta(wow, "pp")}</td>
                </tr>
              );
            })}
            <tr>
              <td style={{ padding: "6px 8px", fontWeight: 800, color: "#0f172a", position: "sticky", left: 0, background: "#fff" }}>TỔNG</td>
              {agg.hourTot.map((c, i) => {
                const v = cellVal(c);
                const st = hmMode === "cr" ? crColor(v, c.req) : cntColor(v, Math.max(1, ...agg.hourTot.map((x) => cellVal(x) || 0)));
                return <td key={i} style={{ ...st, textAlign: "center", borderRadius: 5, padding: "5px 2px" }}>{v === null || (hmMode !== "cr" && !v) ? "" : v}</td>;
              })}
              <td style={{ ...crColor(agg.cr, agg.totReq), textAlign: "center", borderRadius: 5 }}>{agg.cr === null ? "—" : agg.cr.toFixed(1) + "%"}</td>
              <td style={{ textAlign: "center", fontWeight: 800 }}>{fmtN(agg.totReq)}</td>
              <td style={{ textAlign: "center", ...trendStyle(agg1 ? agg.cr - agg1.cr : null) }}>{fmtDelta(agg1 && agg1.cr !== null ? agg.cr - agg1.cr : null, "pp")}</td>
              <td style={{ textAlign: "center", ...trendStyle(agg7 ? agg.cr - agg7.cr : null) }}>{fmtDelta(agg7 && agg7.cr !== null ? agg.cr - agg7.cr : null, "pp")}</td>
            </tr>
          </tbody>
        </table>
      </div>
      <div style={{ display: "flex", gap: 16, marginTop: 10, fontSize: 11, color: "#64748b", alignItems: "center" }}>
        <span><i style={{ display: "inline-block", width: 12, height: 12, background: "#fecaca", borderRadius: 3, marginRight: 5, verticalAlign: "middle" }} />&lt; 80%</span>
        <span><i style={{ display: "inline-block", width: 12, height: 12, background: "#bbf7d0", borderRadius: 3, marginRight: 5, verticalAlign: "middle" }} />80–90%</span>
        <span><i style={{ display: "inline-block", width: 12, height: 12, background: "#16a34a", borderRadius: 3, marginRight: 5, verticalAlign: "middle" }} />≥ 90%</span>
        <span><i style={{ display: "inline-block", width: 12, height: 12, background: "#f1f5f9", borderRadius: 3, marginRight: 5, verticalAlign: "middle" }} />N/A</span>
        {maxHour >= 0 && <span style={{ marginLeft: "auto" }}>Dữ liệu đến hết khung {String(maxHour).padStart(2, "0")}h · Giờ VN (UTC+7)</span>}
      </div>
    </Card>
  );

  /* ---------- Panel DoD/WoW dạng bar ---------- */
  const DodWowBars = ({ title, field }) => {
    const rows = agg.provs.slice(0, 12);
    const mkVal = (cur, ref) => ref === null || ref === undefined ? null : panelMode === "pct" ? pctChange(cur, ref) : cur - ref;
    const col = (refAgg, lbl) => (
      <div style={{ flex: 1, minWidth: 300 }}>
        <div style={{ fontSize: 10.5, fontWeight: 700, color: "#94a3b8", letterSpacing: 1, borderBottom: "1px solid #f1f5f9", paddingBottom: 5, marginBottom: 4 }}>{lbl}</div>
        {rows.map((p) => {
          const rp = refAgg && refAgg.provs.find((x) => x.name === p.name);
          return <DivergingRow key={p.name} label={p.name} mode={panelMode} val={refAgg ? mkVal(p[field], rp ? rp[field] : 0) : null} />;
        })}
        <div style={{ borderTop: "1px solid #f1f5f9", marginTop: 4, paddingTop: 2 }}>
          <DivergingRow label="TỔNG" bold mode={panelMode}
            val={refAgg ? mkVal(field === "req" ? agg.totReq : agg.totDrv, field === "req" ? refAgg.totReq : refAgg.totDrv) : null} />
        </div>
      </div>
    );
    return (
      <Card style={{ flex: 1, minWidth: 480 }}>
        <SectionTitle right={<ToggleGroup value={panelMode} onChange={setPanelMode} options={[{ id: "pct", label: "%" }, { id: "abs", label: "Số" }]} />}>
          {title} — DoD/WoW
        </SectionTitle>
        <div style={{ display: "flex", gap: 20, flexWrap: "wrap" }}>
          {col(agg1, "DOD")}{col(agg7, "WOW")}
        </div>
        <div style={{ fontSize: 10.5, color: "#94a3b8", marginTop: 8 }}>* — = không có data ngày tham chiếu · Dữ liệu giờ VN (UTC+7)</div>
      </Card>
    );
  };

  /* ---------- Chi tiết Tỉnh × Giờ ---------- */
  const detailAoA = () => {
    const out = [["Tỉnh/Thành", "Giờ", "Tổng yêu cầu", "CR%", "TX Active"]];
    for (const p of agg.provs) {
      out.push([p.name, "Lũy tiến", p.req, p.cr === null ? null : +p.cr.toFixed(1), p.drv]);
      p.hours.forEach((c, i) => { if (c.req > 0) out.push(["", String(i).padStart(2, "0") + "h", c.req, +((c.comp / c.req) * 100).toFixed(1), c.drv]); });
    }
    out.push(["TỔNG", "Lũy tiến", agg.totReq, agg.cr === null ? null : +agg.cr.toFixed(1), agg.totDrv]);
    return out;
  };
  const DetailTable = () => (
    <Card style={{ marginTop: 18 }}>
      <SectionTitle right={
        <div style={{ display: "flex", gap: 8 }}>
          <SmallBtn label="Thu gọn" onClick={() => setExpanded({})} />
          <SmallBtn label="Mở rộng" onClick={() => { const e = {}; agg.provs.forEach((p) => (e[p.name] = true)); setExpanded(e); }} />
          <SmallBtn label="⧉ Copy" onClick={() => copyAoA(detailAoA())} />
          <SmallBtn label="⬇ Excel" onClick={() => excelAoA(detailAoA(), `chitiet_${tab}_${selDate}`)} />
        </div>
      }>Chi tiết theo Tỉnh × Giờ</SectionTitle>
      <table style={{ width: "100%", fontSize: 12.5, borderCollapse: "collapse" }}>
        <thead><tr style={{ color: "#94a3b8", fontSize: 11, textTransform: "uppercase", letterSpacing: 0.5 }}>
          <th style={{ textAlign: "left", padding: "6px 0" }}>Tỉnh/Thành</th>
          <th style={{ textAlign: "center" }}>Giờ</th>
          <th style={{ textAlign: "right" }}>Tổng yêu cầu</th>
          <th style={{ textAlign: "right" }}>CR%</th>
          <th style={{ textAlign: "right" }}>TX Active</th>
        </tr></thead>
        <tbody>
          {agg.provs.map((p) => {
            const nHours = p.hours.filter((c) => c.req > 0).length;
            const open = !!expanded[p.name];
            return (
              <React.Fragment key={p.name}>
                <tr style={{ borderTop: "1px solid #f1f5f9", cursor: "pointer" }} onClick={() => setExpanded({ ...expanded, [p.name]: !open })}>
                  <td style={{ padding: "7px 0", fontWeight: 700, color: "#1e40af" }}>
                    <span style={{ color: "#94a3b8", marginRight: 6 }}>{open ? "▾" : "▸"}</span>{p.name}
                    <span style={{ color: "#94a3b8", fontWeight: 400, fontSize: 11, marginLeft: 6 }}>({nHours}h)</span>
                  </td>
                  <td style={{ textAlign: "center", color: "#94a3b8" }}>Lũy tiến</td>
                  <td style={{ textAlign: "right", fontWeight: 700 }}>{fmtN(p.req)}</td>
                  <td style={{ textAlign: "right" }}><span style={{ ...crColor(p.cr, p.req), padding: "2px 8px", borderRadius: 5 }}>{p.cr === null ? "—" : p.cr.toFixed(1) + "%"}</span></td>
                  <td style={{ textAlign: "right", fontWeight: 600 }}>{fmtN(p.drv)}</td>
                </tr>
                {open && p.hours.map((c, i) => c.req > 0 && (
                  <tr key={i} style={{ background: "#f8fafc" }}>
                    <td />
                    <td style={{ textAlign: "center", color: "#64748b", padding: "4px 0" }}>{String(i).padStart(2, "0")}h</td>
                    <td style={{ textAlign: "right" }}>{fmtN(c.req)}</td>
                    <td style={{ textAlign: "right" }}><span style={{ ...crColor((c.comp / c.req) * 100, c.req), padding: "1px 7px", borderRadius: 5, fontSize: 11.5 }}>{((c.comp / c.req) * 100).toFixed(1)}%</span></td>
                    <td style={{ textAlign: "right", color: "#475569" }}>{fmtN(c.drv)}</td>
                  </tr>
                ))}
              </React.Fragment>
            );
          })}
          <tr style={{ borderTop: "2px solid #e2e8f0" }}>
            <td style={{ padding: "8px 0", fontWeight: 800 }}>TỔNG</td>
            <td style={{ textAlign: "center", color: "#94a3b8" }}>Lũy tiến</td>
            <td style={{ textAlign: "right", fontWeight: 800 }}>{fmtN(agg.totReq)}</td>
            <td style={{ textAlign: "right", fontWeight: 800, color: agg.cr >= 80 ? "#16a34a" : "#dc2626" }}>{agg.cr === null ? "—" : agg.cr.toFixed(1) + "%"}</td>
            <td style={{ textAlign: "right", fontWeight: 800 }}>{fmtN(agg.totDrv)}</td>
          </tr>
        </tbody>
      </table>
      <div style={{ fontSize: 10.5, color: "#94a3b8", marginTop: 8 }}>* — = không có data ngày tham chiếu · Dữ liệu giờ VN (UTC+7)</div>
    </Card>
  );

  /* ---------- Ma trận Cancel ---------- */
  const CancelMatrix = () => {
    const canc = filterRows(dayRows, tabDef.match, provFilter || null, lockedPid).filter((r) => r.st === "CANCELLED");
    const canc1 = d1Rows ? filterRows(d1Rows, tabDef.match, provFilter || null, lockedPid).filter((r) => r.st === "CANCELLED") : null;
    if (!canc.length) return null;
    const keyOf = (r) => reasonLabel(r);
    const cnt = new Map();
    for (const r of canc) cnt.set(keyOf(r), (cnt.get(keyOf(r)) || 0) + 1);
    const reasons = [...cnt.entries()].sort((a, b) => b[1] - a[1]).slice(0, 14).map((x) => x[0]);
    const cbs = ["CUSTOMER", "SYSTEM", "MERCHANT", "DRIVER", "PARTNER", "ADMIN"];
    const cell = new Map(); const rowTot = new Map(); const colTot = new Map();
    for (const r of canc) {
      const rk = keyOf(r); if (!reasons.includes(rk)) continue;
      const cb = cbs.includes(r.cb) ? r.cb : "ADMIN";
      const k = cb + "|" + rk;
      cell.set(k, (cell.get(k) || 0) + 1);
      rowTot.set(cb, (rowTot.get(cb) || 0) + 1);
      colTot.set(rk, (colTot.get(rk) || 0) + 1);
    }
    const total = canc.length;
    const shareToday = (rk) => ((cnt.get(rk) || 0) / total) * 100;
    let share1 = null;
    if (canc1 && canc1.length) {
      const c1 = new Map();
      for (const r of canc1) c1.set(keyOf(r), (c1.get(keyOf(r)) || 0) + 1);
      share1 = (rk) => ((c1.get(rk) || 0) / canc1.length) * 100;
    }
    const maxCell = Math.max(1, ...[...cell.values()].map((v) => (v / total) * 100));
    const activeCbs = cbs.filter((c) => rowTot.get(c));
    const aoa = () => {
      const head = ["Cancel By", ...reasons, "TỔNG"];
      const body = activeCbs.map((cb) => [cb, ...reasons.map((rk) => { const v = cell.get(cb + "|" + rk); return v ? +((v / total) * 100).toFixed(2) : null; }), +(((rowTot.get(cb) || 0) / total) * 100).toFixed(2)]);
      const tot = ["TỔNG", ...reasons.map((rk) => +shareToday(rk).toFixed(2)), 100];
      return [head, ...body, tot];
    };
    return (
      <Card style={{ marginTop: 18 }}>
        <SectionTitle right={
          <div style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 11, color: "#64748b" }}>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "rgba(190,18,60,.2)", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Thấp</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "rgba(190,18,60,.9)", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Cao</span>
            <SmallBtn label="⧉ Copy" onClick={() => copyAoA(aoa())} />
            <SmallBtn label="⬇ Excel" onClick={() => excelAoA(aoa(), `cancel_matrix_${tab}_${selDate}`)} />
          </div>
        }>Cancel — Lý do × Cancel By (% trên tổng đơn hủy: {fmtN(total)})</SectionTitle>
        <div style={{ overflowX: "auto" }}>
          <table style={{ borderCollapse: "separate", borderSpacing: 3, fontSize: 11.5 }}>
            <thead>
              <tr>
                <th />
                {reasons.map((rk) => (
                  <th key={rk} style={{ verticalAlign: "bottom", padding: "0 2px" }}>
                    <div style={{ writingMode: "vertical-rl", transform: "rotate(180deg)", fontSize: 10.5, fontWeight: 700, color: "#7f1d1d", maxHeight: 170, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", margin: "0 auto" }}>{rk}</div>
                  </th>
                ))}
                <th style={{ verticalAlign: "bottom", fontSize: 10.5, color: "#0f172a", fontWeight: 800 }}>TỔNG</th>
              </tr>
              <tr>
                <th style={{ fontSize: 10, color: "#94a3b8", textAlign: "right", paddingRight: 6 }}>±DoD (pp)</th>
                {reasons.map((rk) => {
                  const dv = share1 ? shareToday(rk) - share1(rk) : null;
                  return <th key={rk} style={{ fontSize: 9.5, ...trendStyle(dv, false), textAlign: "center" }}>{fmtDelta(dv, "pp")}</th>;
                })}
                <th />
              </tr>
            </thead>
            <tbody>
              {activeCbs.map((cb) => (
                <tr key={cb}>
                  <td style={{ textAlign: "right", paddingRight: 8, fontWeight: 700, color: "#475569", fontSize: 11 }}>{cb}</td>
                  {reasons.map((rk) => {
                    const v = cell.get(cb + "|" + rk);
                    const pct = v ? (v / total) * 100 : 0;
                    return <td key={rk} style={{ ...redShare(pct, maxCell), textAlign: "center", borderRadius: 4, padding: "5px 4px", minWidth: 44, fontSize: 10.5 }}>{v ? pct.toFixed(2) + "%" : ""}</td>;
                  })}
                  <td style={{ ...redShare(((rowTot.get(cb) || 0) / total) * 100, 100), textAlign: "center", borderRadius: 4, padding: "5px 6px", fontSize: 10.5 }}>{(((rowTot.get(cb) || 0) / total) * 100).toFixed(2)}%</td>
                </tr>
              ))}
              <tr>
                <td style={{ textAlign: "right", paddingRight: 8, fontWeight: 800, fontSize: 11 }}>TỔNG</td>
                {reasons.map((rk) => <td key={rk} style={{ ...redShare(shareToday(rk), maxCell), textAlign: "center", borderRadius: 4, padding: "5px 4px", fontSize: 10.5 }}>{shareToday(rk).toFixed(2)}%</td>)}
                <td style={{ background: "#7f1d1d", color: "#fff", textAlign: "center", borderRadius: 4, fontWeight: 800, fontSize: 10.5 }}>100%</td>
              </tr>
            </tbody>
          </table>
        </div>
        {!share1 && <div style={{ fontSize: 10.5, color: "#94a3b8", marginTop: 8 }}>Upload file D-1 để có ±DoD (pp) theo từng lý do.</div>}
      </Card>
    );
  };

  /* ---------- Brand (Food) ---------- */
  const BrandSection = () => {
    const rows = filterRows(dayRows, tabDef.match, provFilter || null, lockedPid);
    const withBrand = rows.filter((r) => r.br);
    if (!withBrand.length) return null;
    const grp = new Map();
    const add = (map, r) => {
      const k = r.br;
      let g = map.get(k);
      if (!g) { g = { name: k, req: 0, comp: 0, canc: 0, inproc: 0, other: 0 }; map.set(k, g); }
      g.req++;
      if (r.st === "COMPLETED") g.comp++;
      else if (r.st === "CANCELLED") g.canc++;
      else if (r.st === "IN PROCESS") g.inproc++;
      else g.other++;
    };
    for (const r of withBrand) add(grp, r);
    const all = [...grp.values()].sort((a, b) => b.req - a.req);
    const top = all.slice(0, 10);
    const rest = all.slice(10);
    if (rest.length) {
      const k = rest.reduce((acc, g) => ({ name: "Khác", req: acc.req + g.req, comp: acc.comp + g.comp, canc: acc.canc + g.canc, inproc: acc.inproc + g.inproc, other: acc.other + g.other }), { name: "Khác", req: 0, comp: 0, canc: 0, inproc: 0, other: 0 });
      top.push(k);
    }
    const brandAggOf = (dayRs) => {
      if (!dayRs) return null;
      const m = new Map();
      for (const r of filterRows(dayRs, tabDef.match, provFilter || null, lockedPid)) if (r.br) add(m, r);
      return m;
    };
    const m1 = brandAggOf(d1Rows), m7 = brandAggOf(d7Rows);
    const maxReq = Math.max(1, ...top.map((g) => g.req));
    const segColors = { comp: "#f59e0b", other: "#93c5fd", inproc: "#cbd5e1", canc: "#e2e8f0" };
    const aoa = () => [["Brand", "Tổng YC", "Completed", "In Process", "Assigned/Khác", "Cancelled", "CR%"],
      ...top.map((g) => [g.name, g.req, g.comp, g.inproc, g.other, g.canc, +((g.comp / g.req) * 100).toFixed(1)])];
    return (
      <Card style={{ marginTop: 18 }}>
        <SectionTitle right={
          <div style={{ display: "flex", gap: 8 }}>
            <SmallBtn label="⧉ Copy" onClick={() => copyAoA(aoa())} />
            <SmallBtn label="⬇ Excel" onClick={() => excelAoA(aoa(), `brand_${selDate}`)} />
          </div>
        }>Brand — Stacked bar · CR% · DoD · WoW</SectionTitle>
        <div style={{ display: "flex", gap: 12, fontSize: 11, color: "#64748b", marginBottom: 12 }}>
          <span><i style={{ display: "inline-block", width: 11, height: 11, background: segColors.comp, borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Completed</span>
          <span><i style={{ display: "inline-block", width: 11, height: 11, background: segColors.other, borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Assigned</span>
          <span><i style={{ display: "inline-block", width: 11, height: 11, background: segColors.inproc, borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />In Process</span>
          <span><i style={{ display: "inline-block", width: 11, height: 11, background: segColors.canc, borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Cancelled</span>
        </div>
        <div style={{ display: "flex", gap: 24, flexWrap: "wrap" }}>
          <div style={{ flex: 1.3, minWidth: 420 }}>
            {top.map((g) => {
              const w = (g.req / maxReq) * 100;
              const crp = (g.comp / g.req) * 100;
              return (
                <div key={g.name} style={{ display: "flex", alignItems: "center", gap: 10, padding: "4px 0" }}>
                  <div style={{ width: 150, textAlign: "right", fontSize: 12, fontWeight: 600, color: "#334155", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{g.name}</div>
                  <div style={{ flex: 1, display: "flex", alignItems: "center", gap: 8 }}>
                    <div style={{ width: w + "%", minWidth: 24, height: 18, display: "flex", borderRadius: 4, overflow: "hidden" }}>
                      <div style={{ width: (g.comp / g.req) * 100 + "%", background: segColors.comp, display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontSize: 10, fontWeight: 700 }}>{w > 25 ? crp.toFixed(1) + "%" : ""}</div>
                      <div style={{ width: (g.other / g.req) * 100 + "%", background: segColors.other }} />
                      <div style={{ width: (g.inproc / g.req) * 100 + "%", background: segColors.inproc }} />
                      <div style={{ width: (g.canc / g.req) * 100 + "%", background: segColors.canc }} />
                    </div>
                    <span style={{ fontSize: 11, color: "#64748b", fontWeight: 600 }}>{fmtN(g.req)}</span>
                  </div>
                </div>
              );
            })}
          </div>
          <div style={{ flex: 1, minWidth: 380 }}>
            <table style={{ width: "100%", fontSize: 11.5, borderCollapse: "collapse" }}>
              <thead><tr style={{ color: "#94a3b8", textAlign: "right" }}>
                <th style={{ textAlign: "left", padding: "4px 0" }}>Brand</th><th>CR%</th><th>DoD %</th><th>WoW %</th><th>DoD CR</th><th>WoW CR</th>
              </tr></thead>
              <tbody>
                {top.map((g) => {
                  const g1 = g.name !== "Khác" && m1 ? m1.get(g.name) : null;
                  const g7 = g.name !== "Khác" && m7 ? m7.get(g.name) : null;
                  const cr = (g.comp / g.req) * 100;
                  const dodR = g1 ? pctChange(g.req, g1.req) : null;
                  const wowR = g7 ? pctChange(g.req, g7.req) : null;
                  const dodC = g1 && g1.req ? cr - (g1.comp / g1.req) * 100 : null;
                  const wowC = g7 && g7.req ? cr - (g7.comp / g7.req) * 100 : null;
                  return (
                    <tr key={g.name} style={{ borderTop: "1px solid #f1f5f9" }}>
                      <td style={{ padding: "5px 0", fontWeight: 600, color: "#334155" }}>{g.name}</td>
                      <td style={{ textAlign: "right", fontWeight: 700 }}>{cr.toFixed(1)}%</td>
                      <td style={{ textAlign: "right", ...trendStyle(dodR) }}>{fmtDelta(dodR, "%")}</td>
                      <td style={{ textAlign: "right", ...trendStyle(wowR) }}>{fmtDelta(wowR, "%")}</td>
                      <td style={{ textAlign: "right", ...trendStyle(dodC) }}>{fmtDelta(dodC, "pp")}</td>
                      <td style={{ textAlign: "right", ...trendStyle(wowC) }}>{fmtDelta(wowC, "pp")}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      </Card>
    );
  };

  /* ---------- Partner table (tab Partner Performance) ---------- */
  const PartnerTable = () => {
    const rows = filterRows(dayRows, () => true, provFilter || null, null).filter((r) => r.pid);
    const grp = new Map();
    for (const r of rows) {
      let g = grp.get(r.pid);
      if (!g) { g = { pid: r.pid, req: 0, comp: 0, gmv: 0, drv: new Set() }; grp.set(r.pid, g); }
      g.req++;
      if (r.st === "COMPLETED") { g.comp++; g.gmv += r.fee; if (r.drv) g.drv.add(r.drv); }
    }
    const list = [...grp.values()].map((g) => ({ ...g, drv: g.drv.size, cr: (g.comp / g.req) * 100, name: PARTNER_NAMES[g.pid] || g.pid.slice(0, 8) + "…" })).sort((a, b) => b.req - a.req);
    return (
      <Card style={{ marginTop: 18 }}>
        <SectionTitle>Hiệu suất theo đối tác (filter theo partner_id — không dùng tên)</SectionTitle>
        <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse" }}>
          <thead><tr style={{ color: "#94a3b8", textAlign: "right" }}>
            <th style={{ textAlign: "left", padding: "6px 0" }}>Đối tác</th><th>Tổng YC</th><th>YC HT</th><th>CR%</th><th>TX Active</th><th>GMV HT</th>
          </tr></thead>
          <tbody>
            {list.map((p) => (
              <tr key={p.pid} style={{ borderTop: "1px solid #f1f5f9" }}>
                <td style={{ padding: "7px 0", fontWeight: 600, color: "#334155" }}>{p.name}<span style={{ color: "#cbd5e1", fontSize: 10, marginLeft: 6 }}>{p.pid.slice(0, 8)}</span></td>
                <td style={{ textAlign: "right", fontWeight: 700 }}>{fmtN(p.req)}</td>
                <td style={{ textAlign: "right" }}>{fmtN(p.comp)}</td>
                <td style={{ textAlign: "right" }}><span style={{ ...crColor(p.cr, p.req), padding: "2px 8px", borderRadius: 5 }}>{p.cr.toFixed(1)}%</span></td>
                <td style={{ textAlign: "right" }}>{fmtN(p.drv)}</td>
                <td style={{ textAlign: "right" }}>{fmtN(p.gmv)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </Card>
    );
  };

  /* ---------- Export All ---------- */
  const exportAll = () => {
    const wb = XLSX.utils.book_new();
    const kpi = [["Chỉ số", "Hôm nay", "D-1", "D-7"],
      ["Tổng yêu cầu", agg.totReq, agg1 ? agg1.totReq : null, agg7 ? agg7.totReq : null],
      ["YC hoàn thành", agg.totComp, agg1 ? agg1.totComp : null, agg7 ? agg7.totComp : null],
      ["CR% (hoàn thành)", agg.cr === null ? null : +agg.cr.toFixed(1), agg1 && agg1.cr !== null ? +agg1.cr.toFixed(1) : null, agg7 && agg7.cr !== null ? +agg7.cr.toFixed(1) : null],
      ["TX Active", agg.totDrv, agg1 ? agg1.totDrv : null, agg7 ? agg7.totDrv : null],
      ["GMV hoàn thành", agg.totGmv, agg1 ? agg1.totGmv : null, agg7 ? agg7.totGmv : null]];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(kpi), "KPI");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(heatmapAoA()), "Heatmap");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detailAoA()), "ChiTiet");
    XLSX.writeFile(wb, `bao_cao_${tab}_${selDate}.xlsx`);
  };

  /* ---------- Dashboard Daily ---------- */
  const Dashboard = () => {
    const reqDod = agg1 ? pctChange(agg.totReq, agg1.totReq) : null;
    const reqWow = agg7 ? pctChange(agg.totReq, agg7.totReq) : null;
    const crDod = agg1 && agg1.cr !== null && agg.cr !== null ? agg.cr - agg1.cr : null;
    const crWow = agg7 && agg7.cr !== null && agg.cr !== null ? agg.cr - agg7.cr : null;
    const txDod = agg1 ? pctChange(agg.totDrv, agg1.totDrv) : null;
    const txWow = agg7 ? pctChange(agg.totDrv, agg7.totDrv) : null;
    return (
      <div>
        <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
          <span style={{ background: "#eef2ff", color: "#4338ca", fontSize: 11, fontWeight: 800, letterSpacing: 1, padding: "4px 10px", borderRadius: 6 }}>GSM-DELI</span>
          <h2 style={{ fontSize: 21, fontWeight: 800, color: "#0f172a", margin: 0 }}>Báo cáo Vận hành — {dispDate(selDate)}</h2>
          <button onClick={exportAll} style={{ marginLeft: "auto", padding: "7px 14px", border: "1px solid #e2e8f0", background: "#fff", borderRadius: 8, fontSize: 12.5, fontWeight: 700, color: "#334155", cursor: "pointer" }}>⬇ Export All Excel</button>
        </div>
        <div style={{ fontSize: 12, color: "#64748b", margin: "6px 0 14px" }}>
          DoD: {dispDate(d1)} {d1Rows ? "" : "(chưa có file)"} | WoW: {dispDate(d7)} {d7Rows ? "" : "(chưa có file)"} |{" "}
          <span style={{ color: "#2563eb", fontWeight: 600 }}>Dữ liệu đến: {dispDate(selDate)} {selDate ? maxTsByDate[selDate] : ""}</span>
        </div>
        <div style={{ display: "flex", gap: 4, borderBottom: "1px solid #e2e8f0", marginBottom: 14, overflowX: "auto" }}>
          {TABS.map((t) => (
            <button key={t.id} onClick={() => { logAction("Thay đổi filter", "tab: " + t.id + ", ngày: " + selDate); setTab(t.id); }} style={{
              padding: "9px 14px", fontSize: 13, fontWeight: tab === t.id ? 700 : 500, whiteSpace: "nowrap",
              border: "none", borderBottom: tab === t.id ? "2px solid #2563eb" : "2px solid transparent",
              background: "transparent", color: tab === t.id ? "#2563eb" : "#64748b", cursor: "pointer",
            }}>{t.label}</button>
          ))}
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 16 }}>
          <select value={selDate || ""} onChange={(e) => { logAction("Thay đổi filter", "tab: " + tab + ", ngày: " + e.target.value); setSelDate(e.target.value); }} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff" }}>
            {dates.map((d) => <option key={d} value={d}>{dispDate(d)}</option>)}
          </select>
          <select value={provFilter} onChange={(e) => { logAction("Thay đổi filter", "tab: " + tab + ", tỉnh: " + (e.target.value || "Tất cả")); setProvFilter(e.target.value); }} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff", maxWidth: 220 }}>
            <option value="">Tất cả tỉnh thành</option>
            {provOptions.map((p) => <option key={p} value={p}>{p}</option>)}
          </select>
          <select value={pidFilter} onChange={(e) => { const n = pidOptions.find((x) => x.id === e.target.value); logAction("Thay đổi filter", "tab: " + tab + ", ngày: " + selDate + ", ĐT: " + (n ? n.name : "Tất cả")); setPidFilter(e.target.value); }} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff", maxWidth: 220 }}>
            <option value="">Tất cả đối tác</option>
            {pidOptions.map((p) => <option key={p.id} value={p.id}>{p.name}</option>)}
          </select>
        </div>
        <div style={{ display: "flex", gap: 14, flexWrap: "wrap" }}>
          <KpiCard title="Tổng yêu cầu" value={fmtN(agg.totReq)} dod={reqDod} wow={reqWow} unit="%" d1={agg1 ? fmtN(agg1.totReq) : "—"} d7={agg7 ? fmtN(agg7.totReq) : "—"} />
          <KpiCard title="CR% (Tỷ lệ hoàn thành)" value={agg.cr === null ? "—" : agg.cr.toFixed(1) + "%"} dod={crDod} wow={crWow} unit="pp" d1={agg1 && agg1.cr !== null ? agg1.cr.toFixed(1) + "%" : "—"} d7={agg7 && agg7.cr !== null ? agg7.cr.toFixed(1) + "%" : "—"} />
          <KpiCard title="TX Active" value={fmtN(agg.totDrv)} dod={txDod} wow={txWow} unit="%" d1={agg1 ? fmtN(agg1.totDrv) : "—"} d7={agg7 ? fmtN(agg7.totDrv) : "—"} sub="TX có ≥1 đơn COMPLETED (Sap Profile Id)" />
        </div>
        {tab === "partner" ? <PartnerTable /> : (
          <>
            <Heatmap />
            <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginTop: 18 }}>
              <DodWowBars title="Tổng yêu cầu" field="req" />
              <DodWowBars title="TX Active" field="drv" />
            </div>
            <DetailTable />
            <CancelMatrix />
            {tab === "food" && <BrandSection />}
          </>
        )}
      </div>
    );
  };

  /* ================== SHOPEE ANALYTICS ================== */
  const ShopeePage = () => {
    const from = spFrom || dates[0], to = spTo || dates[dates.length - 1];
    const rangeDates = dates.filter((d) => d >= from && d <= to);
    const len = rangeDates.length || 1;
    const cmpTo = shiftDate(from, -1), cmpFrom = shiftDate(from, -len);
    const cmpDates = dates.filter((d) => d >= cmpFrom && d <= cmpTo);

    const matchSp = (r) => r.pid === SHOPEE_ID && (!spSvc || r.svc === spSvc) && (!spCity || r.city === spCity);
    const collect = (ds, m) => { const out = []; for (const d of ds) for (const r of rowsByDate[d]) if (m(r)) out.push(r); return out; };
    const spRows = useMemo(() => collect(rangeDates, matchSp), [rangeDates.join(), spSvc, spCity, rowsByDate]);
    const spCmp = useMemo(() => collect(cmpDates, matchSp), [cmpDates.join(), spSvc, spCity, rowsByDate]);
    const allRange = useMemo(() => collect(rangeDates, () => true), [rangeDates.join(), rowsByDate]);

    const tot = spRows.length, comp = spRows.filter((r) => r.st === "COMPLETED").length,
      canc = spRows.filter((r) => r.st === "CANCELLED").length;
    const cr = tot ? (comp / tot) * 100 : null;
    const cancRate = tot ? (canc / tot) * 100 : null;
    const share = allRange.length ? (tot / allRange.length) * 100 : null;
    const cmpTot = spCmp.length, cmpComp = spCmp.filter((r) => r.st === "COMPLETED").length;
    const cmpCr = cmpTot ? (cmpComp / cmpTot) * 100 : null;

    // theo ngày
    const byDay = rangeDates.map((d, i) => {
      const rs = (rowsByDate[d] || []).filter(matchSp);
      const c = rs.filter((r) => r.st === "COMPLETED").length;
      const x = rs.filter((r) => r.st === "CANCELLED").length;
      const pd = cmpDates[i];
      const prev = pd ? (rowsByDate[pd] || []).filter(matchSp).length : 0;
      return { d: dispDM(d), comp: c, canc: x, tot: rs.length, prev, cr: rs.length ? +((c / rs.length) * 100).toFixed(1) : null };
    });
    const byHourCr = Array.from({ length: 24 }, (_, h) => {
      const rs = spRows.filter((r) => r.h === h);
      const c = rs.filter((r) => r.st === "COMPLETED").length;
      return { d: String(h).padStart(2, "0"), cr: rs.length ? +((c / rs.length) * 100).toFixed(1) : null, tot: rs.length };
    }).filter((x) => x.tot > 0);

    // heatmap thứ × giờ
    const wdHour = {}; const wdTot = {}; const hrTot = Array(24).fill(0);
    for (const r of spRows) {
      const wd = weekdayVN(r.d);
      if (!wdHour[wd]) wdHour[wd] = Array(24).fill(0);
      wdHour[wd][r.h]++; wdTot[wd] = (wdTot[wd] || 0) + 1; hrTot[r.h]++;
    }
    const cmpWd = {};
    for (const r of spCmp) { const wd = weekdayVN(r.d); cmpWd[wd] = (cmpWd[wd] || 0) + 1; }
    const hmMax = Math.max(1, ...Object.values(wdHour).flatMap((a) => a));

    // theo thành phố
    const cityMap = new Map(); const cityCmp = new Map();
    for (const r of spRows) {
      let c = cityMap.get(r.city);
      if (!c) { c = { name: r.city, tot: 0, comp: 0 }; cityMap.set(r.city, c); }
      c.tot++; if (r.st === "COMPLETED") c.comp++;
    }
    for (const r of spCmp) cityCmp.set(r.city, (cityCmp.get(r.city) || 0) + 1);
    const cities = [...cityMap.values()].sort((a, b) => b.tot - a.tot).slice(0, 8);
    const cityMax = Math.max(1, ...cities.map((c) => c.tot));

    // cancel by theo ngày
    const CBs = ["ADMIN", "CUSTOMER", "DRIVER", "PARTNER", "SYSTEM", "MERCHANT"];
    const cbColors = { ADMIN: "#f9a8d4", CUSTOMER: "#fdba74", DRIVER: "#fde047", PARTNER: "#a5b4fc", SYSTEM: "#86efac", MERCHANT: "#67e8f9" };
    const cancByDay = rangeDates.map((d) => {
      const rs = (rowsByDate[d] || []).filter((r) => matchSp(r) && r.st === "CANCELLED");
      const o = { d: dispDM(d) };
      for (const cb of CBs) o[cb] = rs.filter((r) => (r.cb || "KHÁC") === cb).length;
      return o;
    });

    // top lý do hủy
    const rsn = new Map();
    for (const r of spRows) if (r.st === "CANCELLED") { const k = reasonLabel(r); rsn.set(k, (rsn.get(k) || 0) + 1); }
    const topRsn = [...rsn.entries()].sort((a, b) => b[1] - a[1]).slice(0, 10).map(([name, value]) => ({ name, value }));
    const pieColors = ["#fda4af", "#fcd34d", "#a5b4fc", "#86efac", "#f9a8d4", "#93c5fd", "#fdba74", "#c4b5fd", "#6ee7b7", "#fca5a5"];

    // shopee vs partner khác (partner_id + corporate brand)
    const grpKey = (r) => {
      if (r.pid) return PARTNER_NAMES[r.pid] || r.pid.slice(0, 8) + "…";
      if (r.corp && CORP_BRANDS[r.corp]) return CORP_BRANDS[r.corp];
      return null;
    };
    const pMap = new Map(); const pCmp = new Map();
    for (const r of allRange) { const k = grpKey(r); if (k) pMap.set(k, (pMap.get(k) || 0) + 1); }
    for (const d of cmpDates) for (const r of rowsByDate[d]) { const k = grpKey(r); if (k) pCmp.set(k, (pCmp.get(k) || 0) + 1); }
    const pRank = [...pMap.entries()].sort((a, b) => b[1] - a[1]).slice(0, 10);
    const pMax = Math.max(1, ...pRank.map((x) => x[1]));

    const svcOptions = [...new Set(spRows.concat(spCmp).map((r) => r.svc))].filter(Boolean);
    const cityOptions = [...new Set(collect(rangeDates, (r) => r.pid === SHOPEE_ID).map((r) => r.city))];

    const Spark = ({ data, color }) => (
      <div style={{ height: 42, marginTop: 8 }}>
        <ResponsiveContainer width="100%" height="100%">
          <AreaChart data={data} margin={{ top: 2, bottom: 0, left: 0, right: 0 }}>
            <Area type="monotone" dataKey="v" stroke={color} fill={color} fillOpacity={0.12} strokeWidth={2} dot={false} isAnimationActive={false} />
          </AreaChart>
        </ResponsiveContainer>
      </div>
    );
    const SpKpi = ({ title, value, delta, color, series, hb }) => (
      <Card style={{ flex: 1, minWidth: 210, padding: "14px 18px" }}>
        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11.5 }}>
          <span style={{ color: "#64748b", fontWeight: 700, letterSpacing: 0.5 }}>{title}</span>
          <span style={trendStyle(delta, hb)}>{fmtDelta(delta, "%")}</span>
        </div>
        <div style={{ fontSize: 26, fontWeight: 800, color: "#0f172a", marginTop: 2 }}>{value}</div>
        <Spark data={series} color={color} />
      </Card>
    );

    return (
      <div>
        <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
          <span style={{ background: "#fee2e2", color: "#dc2626", fontSize: 11, fontWeight: 800, letterSpacing: 1, padding: "4px 10px", borderRadius: 6 }}>SHOPEE</span>
          <h2 style={{ fontSize: 21, fontWeight: 800, color: "#0f172a", margin: 0 }}>Shopee Analytics</h2>
          <span style={{ fontSize: 12, color: "#64748b" }}>{dispDM(from)} – {dispDM(to)} · so sánh {dispDM(cmpFrom)} – {dispDM(cmpTo)}</span>
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", margin: "14px 0 16px", alignItems: "center" }}>
          <span style={{ fontSize: 12, color: "#64748b" }}>Từ</span>
          <select value={from} onChange={(e) => setSpFrom(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff" }}>
            {dates.map((d) => <option key={d} value={d}>{dispDate(d)}</option>)}
          </select>
          <span style={{ fontSize: 12, color: "#64748b" }}>đến</span>
          <select value={to} onChange={(e) => setSpTo(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff" }}>
            {dates.map((d) => <option key={d} value={d}>{dispDate(d)}</option>)}
          </select>
          <select value={spSvc} onChange={(e) => setSpSvc(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff" }}>
            <option value="">Service ▾</option>
            {svcOptions.map((s) => <option key={s} value={s}>{s}</option>)}
          </select>
          <select value={spCity} onChange={(e) => setSpCity(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff", maxWidth: 200 }}>
            <option value="">Thành phố ▾</option>
            {cityOptions.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
          <span style={{ marginLeft: "auto", fontSize: 11.5, color: "#64748b", background: "#f1f5f9", padding: "5px 10px", borderRadius: 8 }}>So sánh: {dispDM(cmpFrom)} – {dispDM(cmpTo)}{cmpDates.length < len ? " (thiếu " + (len - cmpDates.length) + " ngày data)" : ""}</span>
        </div>

        <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
          <SpKpi title="Tổng đơn Shopee" value={fmtN(tot)} delta={pctChange(tot, cmpTot)} color="#f87171" series={byDay.map((x) => ({ v: x.tot }))} hb />
          <SpKpi title="CR% Shopee" value={cr === null ? "—" : cr.toFixed(1) + "%"} delta={cmpCr !== null && cr !== null ? cr - cmpCr : null} color="#22c55e" series={byDay.map((x) => ({ v: x.cr || 0 }))} hb />
          <SpKpi title="Tỷ lệ hủy" value={cancRate === null ? "—" : cancRate.toFixed(1) + "%"} delta={null} color="#f87171" series={byDay.map((x) => ({ v: x.tot ? +((x.canc / x.tot) * 100).toFixed(1) : 0 }))} hb={false} />
          <SpKpi title="Thị phần" value={share === null ? "—" : share.toFixed(1) + "%"} delta={null} color="#818cf8" series={byDay.map((x) => ({ v: x.tot }))} hb />
        </div>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle>Đơn hàng Shopee theo ngày</SectionTitle>
          <div style={{ height: 260 }}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={byDay} margin={{ top: 18, right: 8, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                <YAxis tick={{ fontSize: 11 }} tickFormatter={fmtK} />
                <Tooltip formatter={(v, n) => [fmtN(v), { comp: "Hoàn thành", canc: "Hủy", prev: "Kỳ trước" }[n] || n]} />
                <Bar dataKey="comp" stackId="a" fill="#22c55e" isAnimationActive={false} />
                <Bar dataKey="canc" stackId="a" fill="#f87171" isAnimationActive={false}>
                  <LabelList dataKey="tot" position="top" formatter={fmtK} style={{ fontSize: 10, fontWeight: 700, fill: "#334155" }} />
                </Bar>
                <Bar dataKey="prev" fill="#d6dce5" isAnimationActive={false}>
                  <LabelList dataKey="prev" position="top" formatter={(v) => (v ? fmtK(v) : "")} style={{ fontSize: 10, fill: "#94a3b8" }} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div style={{ display: "flex", gap: 14, fontSize: 11, color: "#64748b", marginTop: 4 }}>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#22c55e", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Hoàn thành</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#f87171", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Hủy</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#d6dce5", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Kỳ trước</span>
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle right={<ToggleGroup value={crView} onChange={setCrView} options={[{ id: "hour", label: "Khung giờ" }, { id: "day", label: "Ngày" }]} />}>CR% Shopee</SectionTitle>
          <div style={{ height: 240 }}>
            <ResponsiveContainer width="100%" height="100%">
              <LineChart data={crView === "day" ? byDay : byHourCr} margin={{ top: 16, right: 8, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                <YAxis domain={[0, 100]} tick={{ fontSize: 11 }} tickFormatter={(v) => v + "%"} />
                <Tooltip formatter={(v) => [v + "%", "CR%"]} />
                <Line type="monotone" dataKey="cr" stroke="#f97316" strokeWidth={2} dot={{ r: 2.5 }} isAnimationActive={false}>
                  <LabelList dataKey="cr" position="top" formatter={(v) => (v === null ? "" : v + "%")} style={{ fontSize: 10, fill: "#64748b" }} />
                </Line>
              </LineChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle right={<span style={{ fontSize: 11, color: "#64748b" }}>WoW so với kỳ {dispDM(cmpFrom)} – {dispDM(cmpTo)}</span>}>Heatmap Thứ × Giờ</SectionTitle>
          <div style={{ overflowX: "auto" }}>
            <table style={{ borderCollapse: "separate", borderSpacing: 3, fontSize: 11.5 }}>
              <thead><tr>
                <th />{Array.from({ length: 24 }, (_, i) => <th key={i} style={{ minWidth: 32, color: "#94a3b8", fontWeight: 600 }}>{String(i).padStart(2, "0")}</th>)}
                <th style={{ color: "#64748b", fontWeight: 700 }}>Tổng</th><th style={{ color: "#64748b", fontWeight: 700 }}>WoW</th>
              </tr></thead>
              <tbody>
                {WD_ORDER.map((wd) => (
                  <tr key={wd}>
                    <td style={{ fontWeight: 700, color: "#475569", paddingRight: 6 }}>{wd}</td>
                    {Array.from({ length: 24 }, (_, h) => {
                      const v = wdHour[wd] ? wdHour[wd][h] : 0;
                      return <td key={h} style={{ ...heatOrange(v, hmMax), textAlign: "center", borderRadius: 4, padding: "4px 2px" }}>{v ? fmtK(v) : ""}</td>;
                    })}
                    <td style={{ textAlign: "center", fontWeight: 800, color: "#334155" }}>{wdTot[wd] ? fmtK(wdTot[wd]) : "—"}</td>
                    <td style={{ textAlign: "center", fontSize: 10.5, ...trendStyle(cmpWd[wd] ? pctChange(wdTot[wd] || 0, cmpWd[wd]) : null) }}>
                      {cmpWd[wd] ? fmtDelta(pctChange(wdTot[wd] || 0, cmpWd[wd]), "%") : "—"}
                    </td>
                  </tr>
                ))}
                <tr>
                  <td style={{ fontWeight: 800 }}>Tổng</td>
                  {hrTot.map((v, h) => <td key={h} style={{ textAlign: "center", fontWeight: 700, color: "#334155", fontSize: 10.5 }}>{v ? fmtK(v) : ""}</td>)}
                  <td style={{ textAlign: "center", fontWeight: 800 }}>{fmtK(tot)}</td>
                  <td style={{ textAlign: "center", fontSize: 10.5, ...trendStyle(pctChange(tot, cmpTot)) }}>{fmtDelta(pctChange(tot, cmpTot), "%")}</td>
                </tr>
              </tbody>
            </table>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 11, color: "#64748b", marginTop: 8 }}>
            Ít <div style={{ width: 120, height: 8, borderRadius: 4, background: "linear-gradient(to right, rgba(249,115,22,.08), rgba(249,115,22,.9))" }} /> Nhiều
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle>Đơn Shopee theo thành phố</SectionTitle>
          {cities.map((c) => {
            const prev = cityCmp.get(c.name);
            const ccr = c.tot ? (c.comp / c.tot) * 100 : null;
            return (
              <div key={c.name} style={{ display: "flex", alignItems: "center", gap: 10, padding: "5px 0", fontSize: 12 }}>
                <div style={{ width: 170, textAlign: "right", fontWeight: 600, color: "#334155", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{c.name}</div>
                <div style={{ flex: 1 }}>
                  <div style={{ width: (c.tot / cityMax) * 100 + "%", minWidth: 6, height: 16, background: "#fbbf77", borderRadius: 4 }} />
                </div>
                <div style={{ width: 80, textAlign: "right" }}>
                  <div style={{ fontWeight: 700 }}>{fmtN(c.tot)}</div>
                  <div style={{ fontSize: 10.5, ...trendStyle(prev ? pctChange(c.tot, prev) : null) }}>{prev ? fmtDelta(pctChange(c.tot, prev), "%") : "—"}</div>
                </div>
                <span style={{ ...crColor(ccr, c.tot), padding: "2px 8px", borderRadius: 5, fontSize: 11, width: 52, textAlign: "center" }}>{ccr === null ? "—" : ccr.toFixed(1) + "%"}</span>
              </div>
            );
          })}
        </Card>

        <div style={{ display: "flex", gap: 16, flexWrap: "wrap", marginTop: 16 }}>
          <Card style={{ flex: 1.2, minWidth: 420 }}>
            <SectionTitle>Cancel By — theo ngày</SectionTitle>
            <div style={{ height: 240 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={cancByDay} margin={{ top: 14, right: 8, left: 0, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                  <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                  <YAxis tick={{ fontSize: 11 }} tickFormatter={fmtK} />
                  <Tooltip formatter={(v, n) => [fmtN(v), n]} />
                  {CBs.map((cb) => <Bar key={cb} dataKey={cb} stackId="c" fill={cbColors[cb]} isAnimationActive={false} />)}
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div style={{ display: "flex", gap: 10, flexWrap: "wrap", fontSize: 10.5, color: "#64748b", marginTop: 4 }}>
              {CBs.map((cb) => <span key={cb}><i style={{ display: "inline-block", width: 10, height: 10, background: cbColors[cb], borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />{cb}</span>)}
            </div>
          </Card>
          <Card style={{ flex: 1, minWidth: 360 }}>
            <SectionTitle>Top lý do hủy Shopee</SectionTitle>
            <div style={{ height: 220 }}>
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={topRsn} dataKey="value" nameKey="name" innerRadius={55} outerRadius={90} isAnimationActive={false}
                    label={(e) => (e.percent > 0.08 ? Math.round(e.percent * 100) + "%" : "")} labelLine={false}>
                    {topRsn.map((_, i) => <Cell key={i} fill={pieColors[i % pieColors.length]} />)}
                  </Pie>
                  <Tooltip formatter={(v, n) => [fmtN(v), n]} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap", fontSize: 10, color: "#64748b" }}>
              {topRsn.map((r, i) => <span key={r.name}><i style={{ display: "inline-block", width: 9, height: 9, background: pieColors[i % pieColors.length], borderRadius: 3, marginRight: 3, verticalAlign: "middle" }} />{r.name}</span>)}
            </div>
          </Card>
        </div>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle>Shopee vs các partner khác (partner_id + corporate_id theo KB)</SectionTitle>
          {pRank.map(([name, v]) => {
            const prev = pCmp.get(name);
            const isSp = name === "Shopee";
            return (
              <div key={name} style={{ display: "flex", alignItems: "center", gap: 10, padding: "5px 0", fontSize: 12 }}>
                <div style={{ width: 140, textAlign: "right", fontWeight: isSp ? 800 : 600, color: isSp ? "#dc2626" : "#334155", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{name}</div>
                <div style={{ flex: 1 }}>
                  <div style={{ width: (v / pMax) * 100 + "%", minWidth: 6, height: 16, background: isSp ? "#ef4444" : "#c4b5fd", borderRadius: 4 }} />
                </div>
                <div style={{ width: 90, textAlign: "right" }}>
                  <span style={{ fontWeight: 700 }}>{fmtK(v)}</span>
                  <span style={{ fontSize: 10.5, marginLeft: 6, ...trendStyle(prev ? pctChange(v, prev) : null) }}>{prev ? fmtDelta(pctChange(v, prev), "%") : "—"}</span>
                </div>
              </div>
            );
          })}
        </Card>
      </div>
    );
  };

  /* ================== EXPRESS ROUTE ANALYTICS ================== */
  const ExpressRoutePage = () => {
    const from = erFrom || dates[0], to = erTo || dates[dates.length - 1];
    const rangeDates = dates.filter((d) => d >= from && d <= to);
    const len = rangeDates.length || 1;
    const cmpTo = shiftDate(from, -1), cmpFrom = shiftDate(from, -len);
    const cmpDates = dates.filter((d) => d >= cmpFrom && d <= cmpTo);
    const cmp2To = shiftDate(cmpFrom, -1), cmp2From = shiftDate(cmpFrom, -len);
    const cmp2Dates = dates.filter((d) => d >= cmp2From && d <= cmp2To);
    const wowDates = rangeDates.map((d) => shiftDate(d, -7)).filter((d) => rowsByDate[d]);

    const matchEr = (r) => r.sn === ROUTE_SN && (!erCity || r.city === erCity);
    const collect = (ds, m) => { const out = []; for (const d of ds) for (const r of (rowsByDate[d] || [])) if (m(r)) out.push(r); return out; };
    const erRows = collect(rangeDates, matchEr);
    const erCmp = collect(cmpDates, matchEr);
    const erCmp2 = collect(cmp2Dates, matchEr);
    const allRange = collect(rangeDates, () => true);

    const tot = erRows.length, comp = erRows.filter((r) => r.st === "COMPLETED").length,
      canc = erRows.filter((r) => r.st === "CANCELLED").length;
    const cr = tot ? (comp / tot) * 100 : null;
    const cancRate = tot ? (canc / tot) * 100 : null;
    const share = allRange.length ? (tot / allRange.length) * 100 : null;
    const cmpTot = erCmp.length, cmpComp = erCmp.filter((r) => r.st === "COMPLETED").length;
    const cmpCr = cmpTot ? (cmpComp / cmpTot) * 100 : null;

    const byDay = rangeDates.map((d, i) => {
      const rs = (rowsByDate[d] || []).filter(matchEr);
      const c = rs.filter((r) => r.st === "COMPLETED").length;
      const x = rs.filter((r) => r.st === "CANCELLED").length;
      const pd = cmpDates[i];
      const prev = pd ? (rowsByDate[pd] || []).filter(matchEr).length : 0;
      return { d: dispDM(d), comp: c, canc: x, tot: rs.length, prev, cr: rs.length ? +((c / rs.length) * 100).toFixed(1) : null };
    });
    const byHourCr = Array.from({ length: 24 }, (_, h) => {
      const rs = erRows.filter((r) => r.h === h);
      const c = rs.filter((r) => r.st === "COMPLETED").length;
      return { d: String(h).padStart(2, "0"), cr: rs.length ? +((c / rs.length) * 100).toFixed(1) : null, tot: rs.length };
    }).filter((x) => x.tot > 0);

    const heatGreen = (v, max) => {
      if (!v) return { background: "#f8fafc", color: "#cbd5e1" };
      const a = Math.min(0.9, 0.12 + 0.78 * (v / (max || 1)));
      return { background: `rgba(22,163,74,${a.toFixed(2)})`, color: a > 0.5 ? "#fff" : "#14532d", fontWeight: 600 };
    };
    const wdHour = {}; const wdTot = {}; const hrTot = Array(24).fill(0);
    for (const r of erRows) {
      const wd = weekdayVN(r.d);
      if (!wdHour[wd]) wdHour[wd] = Array(24).fill(0);
      wdHour[wd][r.h]++; wdTot[wd] = (wdTot[wd] || 0) + 1; hrTot[r.h]++;
    }
    const cmpWd = {}; const cmp2WdT = {};
    for (const r of erCmp) { const wd = weekdayVN(r.d); cmpWd[wd] = (cmpWd[wd] || 0) + 1; }
    for (const r of erCmp2) { const wd = weekdayVN(r.d); cmp2WdT[wd] = (cmp2WdT[wd] || 0) + 1; }
    const hmMax = Math.max(1, ...Object.values(wdHour).flatMap((a) => a));

    const cityMap = new Map(); const cityCmp = new Map();
    for (const r of erRows) {
      let c = cityMap.get(r.city);
      if (!c) { c = { name: r.city, tot: 0, comp: 0 }; cityMap.set(r.city, c); }
      c.tot++; if (r.st === "COMPLETED") c.comp++;
    }
    for (const r of erCmp) cityCmp.set(r.city, (cityCmp.get(r.city) || 0) + 1);
    const cities = [...cityMap.values()].sort((a, b) => b.tot - a.tot).slice(0, 8);
    const cityMax = Math.max(1, ...cities.map((c) => c.tot));

    const CBs = ["ADMIN", "CUSTOMER", "DRIVER", "PARTNER", "SYSTEM", "MERCHANT"];
    const cbColors = { ADMIN: "#6ee7b7", CUSTOMER: "#fca5a5", DRIVER: "#fcd34d", PARTNER: "#a5b4fc", SYSTEM: "#818cf8", MERCHANT: "#67e8f9" };
    const cancByDay = rangeDates.map((d) => {
      const rs = (rowsByDate[d] || []).filter((r) => matchEr(r) && r.st === "CANCELLED");
      const o = { d: dispDM(d) };
      for (const cb of CBs) o[cb] = rs.filter((r) => (r.cb || "KHÁC") === cb).length;
      return o;
    });
    const rsn = new Map();
    for (const r of erRows) if (r.st === "CANCELLED") { const k = reasonLabel(r); rsn.set(k, (rsn.get(k) || 0) + 1); }
    const topRsn = [...rsn.entries()].sort((a, b) => b[1] - a[1]).slice(0, 10).map(([name, value]) => ({ name, value }));
    const pieColors = ["#fda4af", "#fcd34d", "#a5b4fc", "#86efac", "#f9a8d4", "#93c5fd", "#fdba74", "#c4b5fd", "#6ee7b7", "#fca5a5"];

    // Hủy theo thứ trong tuần — Kỳ này / WoW / 2WoW
    const cancWd = (rows) => { const m = {}; for (const r of rows) if (r.st === "CANCELLED") { const wd = weekdayVN(r.d); m[wd] = (m[wd] || 0) + 1; } return m; };
    const wdCur = cancWd(erRows), wdW = cancWd(erCmp), wdW2 = cancWd(erCmp2);
    const wdChart = WD_ORDER.map((wd) => ({ d: wd, ky: wdCur[wd] || 0, wow: wdW[wd] || 0, wow2: wdW2[wd] || 0 }));

    // Ma trận hủy — Cancel By × Lý do
    const refRowsMx = erCmpMode === "prev" ? erCmp : collect(wowDates, matchEr);
    const cancNow = erRows.filter((r) => r.st === "CANCELLED");
    const cancRef = refRowsMx.filter((r) => r.st === "CANCELLED");
    const cntNow = new Map(); const cntRef = new Map();
    for (const r of cancNow) { const k = reasonLabel(r); cntNow.set(k, (cntNow.get(k) || 0) + 1); }
    for (const r of cancRef) { const k = reasonLabel(r); cntRef.set(k, (cntRef.get(k) || 0) + 1); }
    const mxReasons = [...cntNow.entries()].sort((a, b) => b[1] - a[1]).slice(0, 12).map((x) => x[0]);
    const mxCell = new Map(); const mxRowTot = new Map(); const mxRefRowTot = new Map();
    for (const r of cancNow) {
      const rk = reasonLabel(r); if (!mxReasons.includes(rk)) continue;
      const cb = CBs.includes(r.cb) ? r.cb : "ADMIN";
      mxCell.set(cb + "|" + rk, (mxCell.get(cb + "|" + rk) || 0) + 1);
      mxRowTot.set(cb, (mxRowTot.get(cb) || 0) + 1);
    }
    for (const r of cancRef) {
      const cb = CBs.includes(r.cb) ? r.cb : "ADMIN";
      mxRefRowTot.set(cb, (mxRefRowTot.get(cb) || 0) + 1);
    }
    const mxActiveCbs = CBs.filter((c) => mxRowTot.get(c) || mxRefRowTot.get(c));
    const mxMax = Math.max(1, ...[...mxCell.values()]);
    const mxVal = (v) => (v ? (erMxPct ? ((v / Math.max(1, cancNow.length)) * 100).toFixed(1) + "%" : fmtN(v)) : "");
    const DeltaTag = ({ d }) => d === null || d === 0 ? <span style={{ color: "#cbd5e1", fontSize: 9 }}>{d === 0 ? "0" : "mới"}</span>
      : <span style={{ color: d > 0 ? "#dc2626" : "#16a34a", fontSize: 9, fontWeight: 700 }}>{d > 0 ? "▲+" + d : "▼" + d}</span>;

    // Express Route vs các dịch vụ Express khác
    const svcMap = new Map();
    for (const r of allRange) {
      if (!r.svc || r.svc.indexOf("EXPRESS") !== 0 || !r.sn) continue;
      let s = svcMap.get(r.sn);
      if (!s) { s = { sn: r.sn, tot: 0, comp: 0 }; svcMap.set(r.sn, s); }
      s.tot++; if (r.st === "COMPLETED") s.comp++;
    }
    const svcList = [...svcMap.values()].sort((a, b) => (a.sn === ROUTE_SN ? -1 : b.sn === ROUTE_SN ? 1 : b.tot - a.tot)).slice(0, 6);
    const svcMax = Math.max(1, ...svcList.map((s) => s.tot));

    const cityOptions = [...new Set(collect(rangeDates, (r) => r.sn === ROUTE_SN).map((r) => r.city))];

    const Spark = ({ data, color }) => (
      <div style={{ height: 42, marginTop: 8 }}>
        <ResponsiveContainer width="100%" height="100%">
          <AreaChart data={data} margin={{ top: 2, bottom: 0, left: 0, right: 0 }}>
            <Area type="monotone" dataKey="v" stroke={color} fill={color} fillOpacity={0.12} strokeWidth={2} dot={false} isAnimationActive={false} />
          </AreaChart>
        </ResponsiveContainer>
      </div>
    );
    const SpKpi = ({ title, value, delta, color, series, hb, unit }) => (
      <Card style={{ flex: 1, minWidth: 210, padding: "14px 18px" }}>
        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11.5 }}>
          <span style={{ color: "#64748b", fontWeight: 700, letterSpacing: 0.5 }}>{title}</span>
          <span style={trendStyle(delta, hb)}>{fmtDelta(delta, unit || "%")}</span>
        </div>
        <div style={{ fontSize: 26, fontWeight: 800, color: "#0f172a", marginTop: 2 }}>{value}</div>
        <Spark data={series} color={color} />
      </Card>
    );

    return (
      <div>
        <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
          <span style={{ background: "#dcfce7", color: "#15803d", fontSize: 11, fontWeight: 800, letterSpacing: 1, padding: "4px 10px", borderRadius: 6 }}>EXPRESS ROUTE</span>
          <h2 style={{ fontSize: 21, fontWeight: 800, color: "#0f172a", margin: 0 }}>Express Route Analytics</h2>
          <span style={{ fontSize: 12, color: "#64748b" }}>{dispDM(from)} – {dispDM(to)} · so sánh {dispDM(cmpFrom)} – {dispDM(cmpTo)}</span>
        </div>
        <div style={{ fontSize: 11.5, color: "#94a3b8", margin: "4px 0 12px" }}>Service: {ROUTE_SN} (giao nhiều điểm theo tuyến)</div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 16, alignItems: "center" }}>
          <span style={{ fontSize: 12, color: "#64748b" }}>Từ</span>
          <select value={from} onChange={(e) => setErFrom(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff" }}>
            {dates.map((d) => <option key={d} value={d}>{dispDate(d)}</option>)}
          </select>
          <span style={{ fontSize: 12, color: "#64748b" }}>đến</span>
          <select value={to} onChange={(e) => setErTo(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff" }}>
            {dates.map((d) => <option key={d} value={d}>{dispDate(d)}</option>)}
          </select>
          <select value={erCity} onChange={(e) => setErCity(e.target.value)} style={{ padding: "6px 10px", border: "1px solid #e2e8f0", borderRadius: 8, fontSize: 13, background: "#fff", maxWidth: 200 }}>
            <option value="">Thành phố ▾</option>
            {cityOptions.map((c) => <option key={c} value={c}>{c}</option>)}
          </select>
          <span style={{ marginLeft: "auto", fontSize: 11.5, color: "#64748b", background: "#f1f5f9", padding: "5px 10px", borderRadius: 8 }}>So sánh: {dispDM(cmpFrom)} – {dispDM(cmpTo)}{cmpDates.length < len ? " (thiếu " + (len - cmpDates.length) + " ngày data)" : ""}</span>
        </div>

        <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
          <SpKpi title="Tổng đơn Express Route" value={fmtN(tot)} delta={pctChange(tot, cmpTot)} color="#22c55e" series={byDay.map((x) => ({ v: x.tot }))} hb />
          <SpKpi title="CR% Express Route" value={cr === null ? "—" : cr.toFixed(1) + "%"} delta={cmpCr !== null && cr !== null ? cr - cmpCr : null} unit="pp" color="#16a34a" series={byDay.map((x) => ({ v: x.cr || 0 }))} hb />
          <SpKpi title="Tỷ lệ hủy" value={cancRate === null ? "—" : cancRate.toFixed(1) + "%"} delta={null} color="#f87171" series={byDay.map((x) => ({ v: x.tot ? +((x.canc / x.tot) * 100).toFixed(1) : 0 }))} hb={false} />
          <SpKpi title="Thị phần hệ thống" value={share === null ? "—" : share.toFixed(2) + "%"} delta={null} color="#818cf8" series={byDay.map((x) => ({ v: x.tot }))} hb />
        </div>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle>Đơn Express Route theo ngày</SectionTitle>
          <div style={{ height: 250 }}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={byDay} margin={{ top: 18, right: 8, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                <YAxis tick={{ fontSize: 11 }} />
                <Tooltip formatter={(v, n) => [fmtN(v), { comp: "Hoàn thành", canc: "Hủy", prev: "Kỳ trước" }[n] || n]} />
                <Bar dataKey="comp" stackId="a" fill="#22c55e" isAnimationActive={false} />
                <Bar dataKey="canc" stackId="a" fill="#f43f5e" isAnimationActive={false}>
                  <LabelList dataKey="tot" position="top" style={{ fontSize: 10, fontWeight: 700, fill: "#334155" }} />
                </Bar>
                <Bar dataKey="prev" fill="#d6dce5" isAnimationActive={false}>
                  <LabelList dataKey="prev" position="top" formatter={(v) => (v ? v : "")} style={{ fontSize: 10, fill: "#94a3b8" }} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div style={{ display: "flex", gap: 14, fontSize: 11, color: "#64748b", marginTop: 4 }}>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#22c55e", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Hoàn thành</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#f43f5e", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Hủy</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#d6dce5", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Kỳ trước</span>
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle right={<ToggleGroup value={erCrView} onChange={setErCrView} options={[{ id: "hour", label: "Khung giờ" }, { id: "day", label: "Ngày" }]} />}>CR% Express Route</SectionTitle>
          <div style={{ height: 230 }}>
            <ResponsiveContainer width="100%" height="100%">
              <LineChart data={erCrView === "day" ? byDay : byHourCr} margin={{ top: 16, right: 8, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                <YAxis domain={[0, 100]} tick={{ fontSize: 11 }} tickFormatter={(v) => v + "%"} />
                <Tooltip formatter={(v) => [v + "%", "CR%"]} />
                <Line type="monotone" dataKey="cr" stroke="#16a34a" strokeWidth={2} dot={{ r: 2.5 }} isAnimationActive={false}>
                  <LabelList dataKey="cr" position="top" formatter={(v) => (v === null ? "" : v + "%")} style={{ fontSize: 10, fill: "#64748b" }} />
                </Line>
              </LineChart>
            </ResponsiveContainer>
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle right={<span style={{ fontSize: 11, color: "#64748b" }}>WoW so kỳ {dispDM(cmpFrom)}–{dispDM(cmpTo)} · 2WoW so kỳ {dispDM(cmp2From)}–{dispDM(cmp2To)}</span>}>Heatmap Thứ × Giờ</SectionTitle>
          <div style={{ overflowX: "auto" }}>
            <table style={{ borderCollapse: "separate", borderSpacing: 3, fontSize: 11.5 }}>
              <thead><tr>
                <th />{Array.from({ length: 24 }, (_, i) => <th key={i} style={{ minWidth: 30, color: "#94a3b8", fontWeight: 600 }}>{String(i).padStart(2, "0")}</th>)}
                <th style={{ color: "#64748b", fontWeight: 700 }}>Tổng</th><th style={{ color: "#64748b", fontWeight: 700 }}>WoW</th><th style={{ color: "#64748b", fontWeight: 700 }}>2WoW</th>
              </tr></thead>
              <tbody>
                {WD_ORDER.map((wd) => (
                  <tr key={wd}>
                    <td style={{ fontWeight: 700, color: "#475569", paddingRight: 6 }}>{wd}</td>
                    {Array.from({ length: 24 }, (_, h) => {
                      const v = wdHour[wd] ? wdHour[wd][h] : 0;
                      return <td key={h} style={{ ...heatGreen(v, hmMax), textAlign: "center", borderRadius: 4, padding: "4px 2px" }}>{v || ""}</td>;
                    })}
                    <td style={{ textAlign: "center", fontWeight: 800, color: "#334155" }}>{wdTot[wd] || "—"}</td>
                    <td style={{ textAlign: "center", fontSize: 10.5 }}>
                      {cmpWd[wd] ? <span><b>{cmpWd[wd]}</b><br /><span style={trendStyle(pctChange(wdTot[wd] || 0, cmpWd[wd]))}>{fmtDelta(pctChange(wdTot[wd] || 0, cmpWd[wd]), "%")}</span></span> : "—"}
                    </td>
                    <td style={{ textAlign: "center", fontSize: 10.5 }}>
                      {cmp2WdT[wd] ? <span><b>{cmp2WdT[wd]}</b><br /><span style={trendStyle(pctChange(wdTot[wd] || 0, cmp2WdT[wd]))}>{fmtDelta(pctChange(wdTot[wd] || 0, cmp2WdT[wd]), "%")}</span></span> : "—"}
                    </td>
                  </tr>
                ))}
                <tr>
                  <td style={{ fontWeight: 800 }}>Tổng</td>
                  {hrTot.map((v, h) => <td key={h} style={{ textAlign: "center", fontWeight: 700, color: "#334155", fontSize: 10.5 }}>{v || ""}</td>)}
                  <td style={{ textAlign: "center", fontWeight: 800 }}>{tot}</td>
                  <td style={{ textAlign: "center", fontSize: 10.5, ...trendStyle(pctChange(tot, cmpTot)) }}>{cmpTot ? <span><b style={{ color: "#334155" }}>{cmpTot}</b><br />{fmtDelta(pctChange(tot, cmpTot), "%")}</span> : "—"}</td>
                  <td style={{ textAlign: "center", fontSize: 10.5, ...trendStyle(pctChange(tot, erCmp2.length)) }}>{erCmp2.length ? <span><b style={{ color: "#334155" }}>{erCmp2.length}</b><br />{fmtDelta(pctChange(tot, erCmp2.length), "%")}</span> : "—"}</td>
                </tr>
              </tbody>
            </table>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 11, color: "#64748b", marginTop: 8 }}>
            Ít <div style={{ width: 120, height: 8, borderRadius: 4, background: "linear-gradient(to right, rgba(22,163,74,.1), rgba(22,163,74,.9))" }} /> Nhiều
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle>Đơn Express Route theo thành phố</SectionTitle>
          {cities.map((c) => {
            const prev = cityCmp.get(c.name);
            const ccr = c.tot ? (c.comp / c.tot) * 100 : null;
            return (
              <div key={c.name} style={{ display: "flex", alignItems: "center", gap: 10, padding: "5px 0", fontSize: 12 }}>
                <div style={{ width: 170, textAlign: "right", fontWeight: 600, color: "#334155", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{c.name}</div>
                <div style={{ flex: 1 }}>
                  <div style={{ width: (c.tot / cityMax) * 100 + "%", minWidth: 6, height: 16, background: "#34d399", borderRadius: 4 }} />
                </div>
                <div style={{ width: 80, textAlign: "right" }}>
                  <div style={{ fontWeight: 700 }}>{fmtN(c.tot)}</div>
                  <div style={{ fontSize: 10.5, ...trendStyle(prev ? pctChange(c.tot, prev) : null) }}>{prev ? fmtDelta(pctChange(c.tot, prev), "%") : "—"}</div>
                </div>
                <span style={{ ...crColor(ccr, c.tot), padding: "2px 8px", borderRadius: 5, fontSize: 11, width: 52, textAlign: "center" }}>{ccr === null ? "—" : ccr.toFixed(1) + "%"}</span>
              </div>
            );
          })}
          {!cities.length && <div style={{ fontSize: 12.5, color: "#94a3b8" }}>Không có đơn Express Route trong khoảng ngày đã chọn.</div>}
        </Card>

        <div style={{ display: "flex", gap: 16, flexWrap: "wrap", marginTop: 16 }}>
          <Card style={{ flex: 1.2, minWidth: 420 }}>
            <SectionTitle>Cancel By — theo ngày</SectionTitle>
            <div style={{ height: 230 }}>
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={cancByDay} margin={{ top: 14, right: 8, left: 0, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                  <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                  <YAxis tick={{ fontSize: 11 }} />
                  <Tooltip formatter={(v, n) => [fmtN(v), n]} />
                  {CBs.map((cb) => <Bar key={cb} dataKey={cb} stackId="c" fill={cbColors[cb]} isAnimationActive={false} />)}
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div style={{ display: "flex", gap: 10, flexWrap: "wrap", fontSize: 10.5, color: "#64748b", marginTop: 4 }}>
              {CBs.map((cb) => <span key={cb}><i style={{ display: "inline-block", width: 10, height: 10, background: cbColors[cb], borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />{cb}</span>)}
            </div>
          </Card>
          <Card style={{ flex: 1, minWidth: 360 }}>
            <SectionTitle>Top lý do hủy Express Route</SectionTitle>
            <div style={{ height: 210 }}>
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={topRsn} dataKey="value" nameKey="name" innerRadius={52} outerRadius={85} isAnimationActive={false}
                    label={(e) => (e.percent > 0.08 ? Math.round(e.percent * 100) + "%" : "")} labelLine={false}>
                    {topRsn.map((_, i) => <Cell key={i} fill={pieColors[i % pieColors.length]} />)}
                  </Pie>
                  <Tooltip formatter={(v, n) => [fmtN(v), n]} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap", fontSize: 10, color: "#64748b" }}>
              {topRsn.map((r, i) => <span key={r.name}><i style={{ display: "inline-block", width: 9, height: 9, background: pieColors[i % pieColors.length], borderRadius: 3, marginRight: 3, verticalAlign: "middle" }} />{r.name}</span>)}
            </div>
          </Card>
        </div>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle right={<span style={{ fontSize: 11, color: "#64748b" }}>Kỳ này: <b>{fmtN(canc)}</b> đơn hủy · so WoW / 2WoW</span>}>Tổng yêu cầu hủy theo thứ trong tuần</SectionTitle>
          <div style={{ height: 230 }}>
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={wdChart} margin={{ top: 16, right: 8, left: 0, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" />
                <XAxis dataKey="d" tick={{ fontSize: 11 }} />
                <YAxis tick={{ fontSize: 11 }} />
                <Tooltip formatter={(v, n) => [fmtN(v), { ky: "Kỳ này", wow: "WoW", wow2: "2WoW" }[n] || n]} />
                <Bar dataKey="ky" fill="#be123c" isAnimationActive={false}>
                  <LabelList dataKey="ky" position="top" formatter={(v) => (v ? v : "")} style={{ fontSize: 10, fontWeight: 700, fill: "#334155" }} />
                </Bar>
                <Bar dataKey="wow" fill="#fb7185" isAnimationActive={false} />
                <Bar dataKey="wow2" fill="#fecdd3" isAnimationActive={false} />
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div style={{ display: "flex", gap: 14, fontSize: 11, color: "#64748b", marginTop: 4 }}>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#be123c", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />Kỳ này</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#fb7185", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />WoW</span>
            <span><i style={{ display: "inline-block", width: 11, height: 11, background: "#fecdd3", borderRadius: 3, marginRight: 4, verticalAlign: "middle" }} />2WoW</span>
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle right={
            <div style={{ display: "flex", gap: 10, alignItems: "center" }}>
              <span style={{ fontSize: 11, color: "#64748b" }}>So sánh</span>
              <ToggleGroup value={erCmpMode} onChange={setErCmpMode} options={[{ id: "prev", label: "Kỳ trước" }, { id: "wow", label: "WoW" }]} />
              <ToggleGroup value={erMxPct ? "pct" : "abs"} onChange={(v) => setErMxPct(v === "pct")} options={[{ id: "abs", label: "Số đơn" }, { id: "pct", label: "%" }]} />
            </div>
          }>Ma trận hủy — Cancel By × Lý do hủy</SectionTitle>
          <div style={{ overflowX: "auto" }}>
            <table style={{ borderCollapse: "separate", borderSpacing: 3, fontSize: 11.5 }}>
              <thead><tr>
                <th />
                {mxReasons.map((rk) => (
                  <th key={rk} style={{ verticalAlign: "bottom", padding: "0 2px" }}>
                    <div style={{ writingMode: "vertical-rl", transform: "rotate(180deg)", fontSize: 10.5, fontWeight: 600, color: "#475569", maxHeight: 180, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", margin: "0 auto" }}>{rk}</div>
                  </th>
                ))}
                <th style={{ verticalAlign: "bottom", fontSize: 10.5, color: "#0f172a", fontWeight: 800, borderLeft: "1px solid #e2e8f0", paddingLeft: 8 }}>
                  <div style={{ writingMode: "vertical-rl", transform: "rotate(180deg)", maxHeight: 180 }}>TỔNG · ±{erCmpMode === "prev" ? "kỳ trước" : "WoW"}</div>
                </th>
              </tr></thead>
              <tbody>
                {mxActiveCbs.map((cb) => {
                  const rt = mxRowTot.get(cb) || 0, rr = mxRefRowTot.get(cb);
                  const delta = rr === undefined ? (rt ? null : 0) : rt - rr;
                  return (
                    <tr key={cb}>
                      <td style={{ textAlign: "right", paddingRight: 8, fontWeight: 700, color: "#475569", fontSize: 11 }}>{cb}</td>
                      {mxReasons.map((rk) => {
                        const v = mxCell.get(cb + "|" + rk) || 0;
                        return <td key={rk} style={{ ...redShare(v, mxMax), textAlign: "center", borderRadius: 4, padding: "6px 4px", minWidth: 42, fontSize: 10.5 }}>{mxVal(v)}</td>;
                      })}
                      <td style={{ textAlign: "center", borderLeft: "1px solid #e2e8f0", paddingLeft: 8, minWidth: 52 }}>
                        <div style={{ fontWeight: 800, color: "#334155", fontSize: 11.5 }}>{fmtN(rt)}</div>
                        <DeltaTag d={delta} />
                      </td>
                    </tr>
                  );
                })}
                <tr>
                  <td style={{ textAlign: "right", paddingRight: 8, fontWeight: 800, fontSize: 11 }}>TỔNG</td>
                  {mxReasons.map((rk) => {
                    const v = cntNow.get(rk) || 0, rv = cntRef.get(rk);
                    const delta = rv === undefined ? (v ? null : 0) : v - rv;
                    return (
                      <td key={rk} style={{ textAlign: "center", padding: "5px 2px" }}>
                        <div style={{ fontWeight: 800, color: "#334155", fontSize: 11 }}>{mxVal(v)}</div>
                        <DeltaTag d={delta} />
                      </td>
                    );
                  })}
                  <td style={{ textAlign: "center", borderLeft: "1px solid #e2e8f0", paddingLeft: 8 }}>
                    <div style={{ fontWeight: 800, fontSize: 11.5 }}>{fmtN(cancNow.length)}</div>
                    <DeltaTag d={cancRef.length ? cancNow.length - cancRef.length : (cancNow.length ? null : 0)} />
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
          <div style={{ display: "flex", gap: 14, alignItems: "center", fontSize: 11, color: "#64748b", marginTop: 8 }}>
            Ít hủy <div style={{ width: 110, height: 8, borderRadius: 4, background: "linear-gradient(to right, rgba(190,18,60,.12), rgba(190,18,60,.95))" }} /> Nhiều hủy
            <span style={{ marginLeft: 10 }}>±so {erCmpMode === "prev" ? "kỳ trước" : "tuần trước"}: <span style={{ color: "#dc2626", fontWeight: 700 }}>▲ tăng hủy</span> · <span style={{ color: "#16a34a", fontWeight: 700 }}>▼ giảm hủy</span></span>
          </div>
        </Card>

        <Card style={{ marginTop: 16 }}>
          <SectionTitle>Express Route vs các dịch vụ Express khác</SectionTitle>
          {svcList.map((s) => {
            const isEr = s.sn === ROUTE_SN;
            const scr = s.tot ? (s.comp / s.tot) * 100 : null;
            return (
              <div key={s.sn} style={{ display: "flex", alignItems: "center", gap: 10, padding: "6px 0", fontSize: 12 }}>
                <div style={{ width: 130, textAlign: "right", fontWeight: isEr ? 800 : 600, color: isEr ? "#15803d" : "#334155", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{SN_DISPLAY[s.sn] || s.sn}</div>
                <div style={{ flex: 1 }}>
                  <div style={{ width: Math.max(0.4, (s.tot / svcMax) * 100) + "%", minWidth: 4, height: 18, background: isEr ? "#22c55e" : "#c4b5fd", borderRadius: 4 }} />
                </div>
                <div style={{ width: 110, textAlign: "left" }}>
                  <div style={{ fontWeight: 700 }}>{fmtK(s.tot)}</div>
                  <div style={{ fontSize: 10.5, color: "#64748b" }}>CR {scr === null ? "—" : scr.toFixed(1) + "%"}</div>
                </div>
              </div>
            );
          })}
        </Card>
      </div>
    );
  };

  /* ---------- Upload / Admin ---------- */
  const UploadZone = ({ compact }) => (
    <div style={{ background: compact ? "#fff" : "#f8fafc", border: "2px dashed #cbd5e1", borderRadius: 14, padding: compact ? 20 : 60, textAlign: "center", marginTop: compact ? 14 : 40 }}>
      <div style={{ fontSize: compact ? 14 : 18, fontWeight: 700, color: "#334155" }}>Upload file RAW Order (.xlsx)</div>
      <div style={{ fontSize: 12.5, color: "#64748b", margin: "8px 0 16px" }}>Mỗi ngày 1 file — upload nhiều ngày để có DoD/WoW và trang Shopee Analytics. Chọn được nhiều file cùng lúc.</div>
      <button onClick={() => fileRef.current && fileRef.current.click()} style={{ padding: "10px 22px", background: "#2563eb", color: "#fff", border: "none", borderRadius: 8, fontWeight: 700, fontSize: 13.5, cursor: "pointer" }}>
        {loading ? "Đang xử lý…" : "Chọn file"}
      </button>
      <input ref={fileRef} type="file" accept=".xlsx,.xls" multiple style={{ display: "none" }} onChange={(e) => { handleFiles([...e.target.files]); e.target.value = ""; }} />
    </div>
  );
  const AdminPage = () => {
    const isAdmin = user.role === "Admin";
    const aTabs = [
      { id: "data", label: "⇪ Tải dữ liệu" },
      ...(isAdmin ? [{ id: "users", label: "👥 Quản lý User" }] : []),
      { id: "sys", label: "🖥 Hệ thống" },
      { id: "logic", label: "📐 Logic metrics" },
      { id: "info", label: "ℹ Thông tin" },
    ];
    const totRows = dates.reduce((a, d) => a + rowsByDate[d].length, 0);
    const submitUser = () => {
      if (!uForm) return;
      const name = uForm.u.trim();
      if (!name) { setUForm({ ...uForm, err: "Cần nhập username" }); return; }
      if (uForm.idx === null && users.find((x) => x.u === name)) { setUForm({ ...uForm, err: "Username đã tồn tại" }); return; }
      let nx;
      if (uForm.idx === null) {
        if (!uForm.p) { setUForm({ ...uForm, err: "Cần nhập mật khẩu" }); return; }
        nx = [...users, { u: name, p: uForm.p, role: uForm.role, status: true, created: new Date().toISOString().slice(0, 10) }];
        logAction("Quản lý user", "Thêm user " + name + " (" + uForm.role + ")");
      } else {
        nx = users.map((x, i) => (i === uForm.idx ? { ...x, u: name, p: uForm.p ? uForm.p : x.p, role: uForm.role, status: uForm.status } : x));
        logAction("Quản lý user", "Sửa user " + name);
      }
      saveUsers(nx); setUForm(null);
    };
    const delUser = (i) => {
      if (users.length <= 1) return;
      logAction("Quản lý user", "Xóa user " + users[i].u);
      saveUsers(users.filter((_, x) => x !== i));
    };
    const Badge = ({ children, color, bg }) => (
      <span style={{ background: bg, color, fontSize: 11, fontWeight: 700, padding: "2px 10px", borderRadius: 20, border: "1px solid " + color + "33" }}>{children}</span>
    );
    const StatCard = ({ v, label, bg, color }) => (
      <div style={{ flex: 1, minWidth: 170, background: bg, borderRadius: 10, padding: "12px 16px" }}>
        <div style={{ fontSize: 20, fontWeight: 800, color }}>{v}</div>
        <div style={{ fontSize: 11.5, color: "#64748b" }}>{label}</div>
      </div>
    );
    const jsHeap = typeof performance !== "undefined" && performance.memory ? Math.round(performance.memory.usedJSHeapSize / 1048576) : null;
    const LOGIC_ROWS = [
      ["CR% (Tỷ lệ hoàn thành)", "COUNT(COMPLETED) / COUNT(tổng yêu cầu) × 100 — tính trên mọi status trong file (kể cả IN PROCESS, ASSIGNED...)"],
      ["TX Active", "Số Sap Profile Id duy nhất có ≥ 1 đơn COMPLETED (chuẩn KB — không đếm TX chỉ có đơn hủy/đang chạy)"],
      ["GMV", "SUM(Total Fee Display) CHỈ với đơn COMPLETED (chuẩn KB 6.5 — không cộng đơn hủy)"],
      ["DoD / WoW", "So với D-1 / D-7 (file upload theo ngày). Trang Shopee: so với kỳ liền trước cùng độ dài"],
      ["Filter đối tác", "Luôn theo partner_id (UUID) hoặc corporate_id — tuyệt đối không LIKE theo tên (QUY TẮC 1 của KB)"],
      ["Tab dịch vụ", "Food = FOOD-DELIVERY · Express 1H = EXPRESS-ONDEMAND + Motorcycle · Van = Travel Mode Truck · 2H = EXPRESS-SAMEDAY"],
      ["Ma trận Cancel", "% trên tổng đơn hủy trong ngày, phân theo Cancel By × lý do (Cancel Key, nhãn tiếng Việt)"],
      ["Múi giờ", "Giờ VN (UTC+7) theo Create Time trong file"],
    ];
    return (
      <div>
        <div style={{ fontSize: 12, color: "#94a3b8", marginBottom: 4 }}>Dashboard / Quản trị</div>
        <h2 style={{ fontSize: 22, fontWeight: 800, color: "#0f172a", margin: "0 0 4px" }}>Quản trị hệ thống</h2>
        <div style={{ fontSize: 13, color: "#64748b", marginBottom: 14 }}>Tải dữ liệu, quản lý người dùng và tình trạng hệ thống</div>
        <div style={{ display: "flex", gap: 4, borderBottom: "1px solid #e2e8f0", marginBottom: 16, overflowX: "auto" }}>
          {aTabs.map((t) => (
            <button key={t.id} onClick={() => setAdminTab(t.id)} style={{
              padding: "9px 14px", fontSize: 13, fontWeight: adminTab === t.id ? 700 : 500, whiteSpace: "nowrap",
              border: "none", borderBottom: adminTab === t.id ? "2px solid #2563eb" : "2px solid transparent",
              background: "transparent", color: adminTab === t.id ? "#2563eb" : "#64748b", cursor: "pointer",
            }}>{t.label}</button>
          ))}
        </div>

        {adminTab === "data" && (
          <div>
            <UploadZone compact />
            <Card style={{ marginTop: 16 }}>
              <SectionTitle>Ngày dữ liệu đã nạp</SectionTitle>
              {dates.length === 0 && <div style={{ fontSize: 13, color: "#94a3b8" }}>Chưa có dữ liệu. Dữ liệu đơn hàng chỉ tồn tại trong phiên hiện tại — tải lại trang cần upload lại.</div>}
              {dates.map((d) => (
                <div key={d} style={{ display: "flex", alignItems: "center", gap: 12, padding: "8px 0", borderTop: "1px solid #f1f5f9", fontSize: 13 }}>
                  <span style={{ fontWeight: 700, color: "#334155", width: 100 }}>{dispDate(d)}</span>
                  <span style={{ color: "#64748b" }}>{fmtN(rowsByDate[d].length)} dòng</span>
                  <span style={{ color: "#94a3b8" }}>Dữ liệu đến {maxTsByDate[d] || "—"}</span>
                  {isAdmin && <button onClick={() => { logAction("Quản lý dữ liệu", "Xóa ngày " + d); removeDate(d); }} style={{ marginLeft: "auto", border: "1px solid #fecaca", background: "#fff", color: "#dc2626", borderRadius: 6, padding: "3px 10px", fontSize: 12, cursor: "pointer" }}>Xoá</button>}
                </div>
              ))}
            </Card>
          </div>
        )}

        {adminTab === "users" && isAdmin && (
          <div>
            <Card>
              <SectionTitle right={<span style={{ fontSize: 11, color: "#94a3b8" }}>Không bao gồm admin đang đăng nhập</span>}>Thống kê người dùng</SectionTitle>
              <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
                <StatCard v={users.length} label="Người dùng" bg="#eff6ff" color="#1d4ed8" />
                <StatCard v={accessLogs.length} label="Tổng lượt truy cập" bg="#eff6ff" color="#1d4ed8" />
                <StatCard v={users.filter((x) => x.status !== false).length} label="Đang hoạt động" bg="#f0fdf4" color="#16a34a" />
                <StatCard v={fmtN(actionLogs.length)} label="Bản ghi tương tác" bg="#fefce8" color="#a16207" />
              </div>
            </Card>
            <Card style={{ marginTop: 14 }}>
              <SectionTitle right={
                <button onClick={() => setUForm({ idx: null, u: "", p: "", role: "Viewer", status: true })} style={{ padding: "5px 12px", background: "#2563eb", color: "#fff", border: "none", borderRadius: 7, fontSize: 12, fontWeight: 700, cursor: "pointer" }}>+ Thêm user</button>
              }>Danh sách người dùng</SectionTitle>
              {uForm && (
                <div style={{ background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 10, padding: 14, marginBottom: 12, display: "flex", gap: 10, flexWrap: "wrap", alignItems: "center" }}>
                  <input placeholder="Username" value={uForm.u} onChange={(e) => setUForm({ ...uForm, u: e.target.value, err: null })} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 7, fontSize: 13, width: 140 }} />
                  <input placeholder={uForm.idx === null ? "Mật khẩu" : "Mật khẩu mới (bỏ trống = giữ nguyên)"} type="password" value={uForm.p} onChange={(e) => setUForm({ ...uForm, p: e.target.value, err: null })} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 7, fontSize: 13, width: 210 }} />
                  <select value={uForm.role} onChange={(e) => setUForm({ ...uForm, role: e.target.value })} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 7, fontSize: 13 }}>
                    <option value="Admin">Admin</option><option value="Viewer">Viewer</option>
                  </select>
                  {uForm.idx !== null && (
                    <select value={uForm.status ? "1" : "0"} onChange={(e) => setUForm({ ...uForm, status: e.target.value === "1" })} style={{ padding: "7px 10px", border: "1px solid #e2e8f0", borderRadius: 7, fontSize: 13 }}>
                      <option value="1">Hoạt động</option><option value="0">Khóa</option>
                    </select>
                  )}
                  <button onClick={submitUser} style={{ padding: "7px 14px", background: "#16a34a", color: "#fff", border: "none", borderRadius: 7, fontSize: 12.5, fontWeight: 700, cursor: "pointer" }}>Lưu</button>
                  <button onClick={() => setUForm(null)} style={{ padding: "7px 14px", background: "#fff", color: "#64748b", border: "1px solid #e2e8f0", borderRadius: 7, fontSize: 12.5, cursor: "pointer" }}>Hủy</button>
                  {uForm.err && <span style={{ color: "#dc2626", fontSize: 12 }}>{uForm.err}</span>}
                </div>
              )}
              <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse" }}>
                <thead><tr style={{ color: "#94a3b8", fontSize: 11.5, textAlign: "left" }}>
                  <th style={{ padding: "6px 0" }}>Username</th><th>Role</th><th>Trạng thái</th><th>Ngày tạo</th><th style={{ textAlign: "right" }}></th>
                </tr></thead>
                <tbody>
                  {users.map((x, i) => (
                    <tr key={x.u + i} style={{ borderTop: "1px solid #f1f5f9" }}>
                      <td style={{ padding: "9px 0", fontWeight: 600, color: "#334155" }}>◯ {x.u}</td>
                      <td>{x.role === "Admin" ? <Badge color="#7c3aed" bg="#f5f3ff">☑ Admin</Badge> : <span style={{ color: "#64748b", fontSize: 12 }}>Viewer</span>}</td>
                      <td>{x.status !== false ? <Badge color="#16a34a" bg="#f0fdf4">● Hoạt động</Badge> : <Badge color="#dc2626" bg="#fef2f2">● Khóa</Badge>}</td>
                      <td style={{ color: "#94a3b8", fontSize: 12 }}>{x.created ? dispDate(x.created) : "—"}</td>
                      <td style={{ textAlign: "right" }}>
                        <button onClick={() => setUForm({ idx: i, u: x.u, p: "", role: x.role, status: x.status !== false })} style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 14, color: "#94a3b8" }}>✎</button>
                        <button onClick={() => delUser(i)} style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 14, color: "#94a3b8", marginLeft: 6 }}>🗑</button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 10 }}>⚠ Tài khoản lưu trong shared storage của artifact (mọi người mở artifact dùng chung, mật khẩu dạng plain text) — chỉ dùng để phân quyền giao diện, không phải bảo mật thực sự.</div>
            </Card>
            <Card style={{ marginTop: 14 }}>
              <SectionTitle right={<span style={{ fontSize: 11, color: "#94a3b8" }}>{accessLogs.length} bản ghi</span>}>Lịch sử truy cập</SectionTitle>
              <table style={{ width: "100%", fontSize: 12.5, borderCollapse: "collapse" }}>
                <thead><tr style={{ color: "#94a3b8", fontSize: 11.5, textAlign: "left" }}><th style={{ padding: "5px 0" }}>Người dùng</th><th>Đăng nhập</th><th>Trình duyệt</th></tr></thead>
                <tbody>
                  {accessLogs.slice(0, 10).map((l, i) => (
                    <tr key={i} style={{ borderTop: "1px solid #f1f5f9" }}>
                      <td style={{ padding: "7px 0", fontWeight: 600, color: "#334155" }}>{l.u}</td>
                      <td style={{ color: "#64748b" }}>{l.login}</td>
                      <td style={{ color: "#64748b" }}>🌐 {l.browser}</td>
                    </tr>
                  ))}
                  {!accessLogs.length && <tr><td colSpan={3} style={{ padding: "10px 0", color: "#94a3b8", fontSize: 12 }}>Chưa có bản ghi.</td></tr>}
                </tbody>
              </table>
              <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 8 }}>Không hiển thị IP vì ứng dụng chạy phía client, không có server để ghi nhận.</div>
            </Card>
            <Card style={{ marginTop: 14 }}>
              <SectionTitle right={<span style={{ fontSize: 11, color: "#94a3b8" }}>{fmtN(actionLogs.length)} bản ghi (giữ tối đa 500)</span>}>Lịch sử tương tác</SectionTitle>
              <table style={{ width: "100%", fontSize: 12.5, borderCollapse: "collapse" }}>
                <thead><tr style={{ color: "#94a3b8", fontSize: 11.5, textAlign: "left" }}>
                  <th style={{ padding: "5px 0" }}>Người dùng</th><th>Hành động</th><th>Chi tiết</th><th>Trang</th><th>Thời gian</th>
                </tr></thead>
                <tbody>
                  {actionLogs.slice(0, 15).map((l, i) => (
                    <tr key={i} style={{ borderTop: "1px solid #f1f5f9" }}>
                      <td style={{ padding: "7px 0", fontWeight: 600, color: "#334155" }}>{l.u}</td>
                      <td><span style={{ background: l.act === "Xem trang" ? "#eff6ff" : "#fefce8", color: l.act === "Xem trang" ? "#1d4ed8" : "#a16207", fontSize: 11, fontWeight: 600, padding: "2px 8px", borderRadius: 5 }}>{l.act}</span></td>
                      <td style={{ color: "#2563eb", fontSize: 12 }}>{l.detail}</td>
                      <td style={{ color: "#64748b" }}>{l.page}</td>
                      <td style={{ color: "#94a3b8", fontSize: 12 }}>{l.t}</td>
                    </tr>
                  ))}
                  {!actionLogs.length && <tr><td colSpan={5} style={{ padding: "10px 0", color: "#94a3b8", fontSize: 12 }}>Chưa có bản ghi.</td></tr>}
                </tbody>
              </table>
            </Card>
          </div>
        )}

        {adminTab === "sys" && (
          <Card>
            <SectionTitle right={<span style={{ fontSize: 11, color: "#94a3b8" }}>Cập nhật: {nowStr()}</span>}>Tài nguyên phiên làm việc</SectionTitle>
            <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
              <StatCard v={dates.length} label="Ngày dữ liệu đã nạp" bg="#eff6ff" color="#1d4ed8" />
              <StatCard v={fmtN(totRows)} label="Tổng dòng dữ liệu trong bộ nhớ" bg="#eff6ff" color="#1d4ed8" />
              <StatCard v={"~" + Math.max(1, Math.round((totRows * 150) / 1048576)) + " MB"} label="Bộ nhớ dữ liệu ước tính" bg="#f0fdf4" color="#16a34a" />
              {jsHeap !== null && <StatCard v={jsHeap + " MB"} label="JS heap đang dùng (trình duyệt)" bg="#f0fdf4" color="#16a34a" />}
              <StatCard v={browserName()} label="Trình duyệt" bg="#fefce8" color="#a16207" />
              <StatCard v={storageOk ? "Hoạt động" : "Không khả dụng"} label="Persistent storage (user & log)" bg={storageOk ? "#f0fdf4" : "#fef2f2"} color={storageOk ? "#16a34a" : "#dc2626"} />
            </div>
            <div style={{ fontSize: 12, color: "#64748b", marginTop: 14, lineHeight: 1.6 }}>
              Ứng dụng chạy hoàn toàn phía client (trong trình duyệt) nên không có thông số CPU/RAM/ổ đĩa của server như bản web đầy đủ. Dữ liệu đơn hàng nằm trong bộ nhớ phiên — tải lại trang sẽ cần upload lại file. Danh sách user và log được lưu qua persistent storage nên giữ được giữa các phiên.
            </div>
          </Card>
        )}

        {adminTab === "logic" && (
          <Card>
            <SectionTitle>Logic metrics đang áp dụng (theo GSM - Big Query Toolkit)</SectionTitle>
            <table style={{ width: "100%", fontSize: 13, borderCollapse: "collapse" }}>
              <tbody>
                {LOGIC_ROWS.map(([k, v]) => (
                  <tr key={k} style={{ borderTop: "1px solid #f1f5f9" }}>
                    <td style={{ padding: "9px 12px 9px 0", fontWeight: 700, color: "#334155", width: 210, verticalAlign: "top" }}>{k}</td>
                    <td style={{ padding: "9px 0", color: "#475569", lineHeight: 1.55 }}>{v}</td>
                  </tr>
                ))}
              </tbody>
            </table>
            <div style={{ background: "#fffbeb", border: "1px solid #fde68a", borderRadius: 10, padding: "12px 14px", marginTop: 14, fontSize: 12, color: "#92400e", lineHeight: 1.6 }}>
              ⚠ Bản web đầy đủ có SQL editor cho 12 mart (mv_daily_summary, mv_hourly_summary...) với quy trình Edit SQL → Test (dry-run ROLLBACK) → Save &amp; Refresh. Bản artifact này chạy phía client, không có database server nên toàn bộ mart được tính trực tiếp trong bộ nhớ trình duyệt từ file raw — logic ở bảng trên là cố định, không sửa được qua giao diện.
            </div>
          </Card>
        )}

        {adminTab === "info" && (
          <Card>
            <SectionTitle>Thông tin</SectionTitle>
            <div style={{ fontSize: 13, color: "#475569", lineHeight: 1.7 }}>
              <p style={{ margin: "0 0 10px" }}><b>GSM-Deli Báo cáo Vận hành</b> — bản dựng theo mẫu gsm-deli.com, chạy hoàn toàn phía client.</p>
              <p style={{ margin: "0 0 10px" }}><b>Nguồn dữ liệu:</b> file RAW Order (.xlsx) upload thủ công, mỗi ngày 1 file. Cần D-1 và D-7 để đủ so sánh DoD/WoW; trang Shopee cần dải ngày liên tục.</p>
              <p style={{ margin: "0 0 10px" }}><b>Phân quyền:</b> Admin (quản lý user, xóa dữ liệu) · Viewer (chỉ xem báo cáo). Tài khoản và log lưu shared storage — mọi người mở artifact dùng chung, không phải bảo mật thực sự. Nên đổi mật khẩu mặc định của tài khoản vantd.</p>
              <p style={{ margin: 0 }}><b>Giới hạn:</b> không có server backend → không có IP truy cập, không có CPU/RAM server, dữ liệu đơn hàng không lưu giữa các phiên.</p>
            </div>
          </Card>
        )}
      </div>
    );
  };

  const MenuItem = ({ id, label, icon }) => (
    <button onClick={() => { logAction("Xem trang", "/" + page + " → /" + id); setPage(id); }} style={{
      display: "flex", alignItems: "center", gap: 10, width: "100%", padding: "10px 16px",
      background: page === id ? "#134e4a" : "transparent", border: "none", borderRadius: 8,
      color: page === id ? "#fff" : "#94a3b8", fontSize: 13.5, fontWeight: page === id ? 700 : 500, cursor: "pointer", textAlign: "left",
    }}>
      <span style={{ fontSize: 15 }}>{icon}</span>{label}
      {page === id && <span style={{ marginLeft: "auto", width: 6, height: 6, borderRadius: 3, background: "#4ade80" }} />}
    </button>
  );

  return (
    <div style={{ display: "flex", minHeight: "100vh", background: "#f6f8fb", fontFamily: "'Inter',system-ui,sans-serif" }}>
      <div style={{ width: 228, background: "#0f172a", display: "flex", flexDirection: "column", padding: "18px 12px", flexShrink: 0 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "0 6px", marginBottom: 26 }}>
          <div style={{ width: 34, height: 34, borderRadius: 9, background: "#134e4a", color: "#4ade80", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 800 }}>G</div>
          <div>
            <div style={{ color: "#fff", fontWeight: 800, fontSize: 15 }}>GSM-Deli</div>
            <div style={{ color: "#64748b", fontSize: 10.5 }}>Báo cáo Vận hành</div>
          </div>
        </div>
        <div style={{ color: "#475569", fontSize: 10.5, fontWeight: 700, letterSpacing: 1.5, padding: "0 8px 8px" }}>MENU</div>
        <MenuItem id="daily" label="Báo cáo Daily" icon="📊" />
        <MenuItem id="shopee" label="Shopee" icon="🛍" />
        <MenuItem id="route" label="Express Route" icon="🛣" />
        <MenuItem id="admin" label="Quản trị" icon="⚙" />
        <div style={{ marginTop: "auto", borderTop: "1px solid #1e293b", paddingTop: 14 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "0 6px" }}>
            <div style={{ width: 30, height: 30, borderRadius: 15, background: "#334155", color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 13 }}>{user.u[0].toUpperCase()}</div>
            <div>
              <div style={{ color: "#e2e8f0", fontSize: 13, fontWeight: 700 }}>{user.u}</div>
              <div style={{ color: "#64748b", fontSize: 10.5 }}>{user.role === "Admin" ? "Quản trị viên" : "Viewer"}</div>
            </div>
          </div>
          <button onClick={() => setUser(null)} style={{ marginTop: 12, width: "100%", padding: "8px 0", background: "transparent", border: "1px solid #334155", borderRadius: 8, color: "#94a3b8", fontSize: 12.5, cursor: "pointer" }}>↩ Đăng xuất</button>
        </div>
      </div>
      <div style={{ flex: 1, padding: "24px 28px", overflowX: "hidden" }}>
        {loading && <div style={{ background: "#eff6ff", border: "1px solid #bfdbfe", color: "#1d4ed8", padding: "10px 16px", borderRadius: 10, fontSize: 13, marginBottom: 14, fontWeight: 600 }}>Đang đọc và xử lý file… (file lớn có thể mất vài giây)</div>}
        {page === "admin" && AdminPage()}
        {page === "route" && (hasData ? <ExpressRoutePage /> : <div><h2 style={{ fontSize: 21, fontWeight: 800, color: "#0f172a" }}>Express Route Analytics</h2><UploadZone /></div>)}
        {page === "daily" && (hasData ? <Dashboard /> : <div><h2 style={{ fontSize: 21, fontWeight: 800, color: "#0f172a" }}>Báo cáo Vận hành</h2><UploadZone /></div>)}
        {page === "shopee" && (hasData ? <ShopeePage /> : <div><h2 style={{ fontSize: 21, fontWeight: 800, color: "#0f172a" }}>Shopee Analytics</h2><UploadZone /></div>)}
      </div>
    </div>
  );
}
