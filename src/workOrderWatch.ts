import type { FleetRecord, RawWorkOrder } from "./yardCheck";
import { nceInfoFromSnapshotRawJson } from "./yardSession";
import {
  extractFleetMapsFromBinary,
  extractRawWorkOrdersFromBinary,
  FLEET_SYNONYMS,
  normalizeHeaderKey,
  WORK_ORDER_SYNONYMS,
  scoreHeaderMatch,
} from "./yardCheck";
import ExcelJS from "exceljs";
import { getStalenessThresholds } from "./melWatch";
import { buildLineCompletions } from "./meeting";
import { MSX_FORCED_OWNING_UNIT, owningUnitForAssetId } from "./msxUnit";

export type MelTier = "below" | "at" | "above" | "unknown";

export { MSX_FORCED_OWNING_UNIT, owningUnitForAssetId };
/** @deprecated Use owningUnitForAssetId — kept for existing tests/imports. */
export const scheduleMxOwningUnitForAssetId = owningUnitForAssetId;

/** Default staleness in days between expected remarks. Mirrored in melWatch.ts
 *  so the Settings tab can override these without touching code. */
const REMARK_INTERVAL_DEFAULT: Record<MelTier, number | null> = {
  below: 3,
  at: 5,
  above: 10,
  unknown: null,
};

function resolveStaleness(thresholds?: Record<string, number>): Record<MelTier, number | null> {
  if (!thresholds) return REMARK_INTERVAL_DEFAULT;
  return {
    below: typeof thresholds.below === "number" ? thresholds.below : REMARK_INTERVAL_DEFAULT.below,
    at: typeof thresholds.at === "number" ? thresholds.at : REMARK_INTERVAL_DEFAULT.at,
    above: typeof thresholds.above === "number" ? thresholds.above : REMARK_INTERVAL_DEFAULT.above,
    unknown: null,
  };
}

export function classifyMelTier(raw: string): MelTier {
  const s = raw.replace(/\s+/g, " ").trim().toLowerCase();
  if (!s) return "unknown";
  if (/\bbelow\b/i.test(raw) || /\bunder\b/i.test(raw) || /<\s*mel/i.test(raw) || /mel\s*[<≤]/i.test(raw)) {
    return "below";
  }
  if (/\babove\b/i.test(raw) || />\s*mel/i.test(raw) || /mel\s*[>≥]/i.test(raw)) {
    return "above";
  }
  if (/\bat\b/i.test(raw) && /mel/i.test(raw)) return "at";
  if (/^mel\s*[-–]?\s*at\b/i.test(s) || /^at\s+mel\b/i.test(s)) return "at";
  if (/^mel\s*[-–]?\s*below\b/i.test(s) || /^below\s+mel\b/i.test(s)) return "below";
  if (/^mel\s*[-–]?\s*above\b/i.test(s) || /^above\s+mel\b/i.test(s)) return "above";
  const digitOnly = s.replace(/[^\d]/g, "");
  if (digitOnly.length === 1) {
    const n = Number.parseInt(digitOnly, 10);
    if (n <= 2) return "below";
    if (n >= 4) return "above";
    if (n === 3) return "at";
  }
  return "unknown";
}

const MONTH_TOKEN: Record<string, number> = {
  jan: 1,
  feb: 2,
  mar: 3,
  apr: 4,
  may: 5,
  jun: 6,
  jul: 7,
  aug: 8,
  sep: 9,
  oct: 10,
  nov: 11,
  dec: 12,
};

/** Excel 1900 date system: whole-day serial to YYYY-MM-DD (UTC calendar). */
function excelSerialToYyyyMmDd(serial: number): string | null {
  const whole = Math.floor(serial);
  if (!Number.isFinite(whole) || whole < 20000 || whole > 800000) return null;
  const ms = Math.round((whole - 25569) * 86400 * 1000);
  const d = new Date(ms);
  if (Number.isNaN(d.getTime())) return null;
  const y = d.getUTCFullYear();
  if (y < 1970 || y > 2100) return null;
  const m = d.getUTCMonth() + 1;
  const day = d.getUTCDate();
  return `${y}-${String(m).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
}

/** Parse ETIC / due date from workbook cell text or Excel date serialization. */
export function parseEticDate(raw: string): string | null {
  const t = raw.replace(/\s+/g, " ").trim();
  if (!t) return null;
  const iso = /^\d{4}-\d{2}-\d{2}/.exec(t);
  if (iso) return iso[0] ?? null;
  const dm = /\b(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})\b/.exec(t);
  if (dm) {
    const mm = Number.parseInt(dm[1] ?? "", 10);
    const dd = Number.parseInt(dm[2] ?? "", 10);
    let yy = Number.parseInt(dm[3] ?? "", 10);
    if (!Number.isFinite(mm) || !Number.isFinite(dd) || !Number.isFinite(yy)) return null;
    if (yy < 100) yy = yy >= 70 ? 1900 + yy : 2000 + yy;
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${yy}-${String(mm).padStart(2, "0")}-${String(dd).padStart(2, "0")}`;
    }
  }
  const dmy = /\b(\d{1,2})[-/]([A-Za-z]{3})[-/](\d{2,4})\b/i.exec(t);
  if (dmy) {
    const day = Number.parseInt(dmy[1] ?? "", 10);
    const mon = MONTH_TOKEN[(dmy[2] ?? "").toLowerCase().slice(0, 3)] ?? 0;
    let yr = Number.parseInt(dmy[3] ?? "", 10);
    if (!mon || !Number.isFinite(day) || !Number.isFinite(yr)) return null;
    if (yr < 100) yr = yr >= 70 ? 1900 + yr : 2000 + yr;
    return `${yr}-${String(mon).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
  }
  const serialPlain = t.replace(/,/g, "").trim();
  if (/^\d+\.?\d*$/.test(serialPlain)) {
    const serialNum = Number.parseFloat(serialPlain);
    const fromSerial = excelSerialToYyyyMmDd(serialNum);
    if (fromSerial) return fromSerial;
  }
  const tryDate = new Date(t);
  if (!Number.isNaN(tryDate.getTime())) {
    const y = tryDate.getFullYear();
    const m = tryDate.getMonth() + 1;
    const d = tryDate.getDate();
    return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
  }
  return null;
}

function dateKeyToUtcNoon(dateKey: string): Date {
  const [y, m, d] = dateKey.split("-").map((x) => Number.parseInt(x, 10));
  return new Date(Date.UTC(y, (m ?? 1) - 1, d ?? 1, 12, 0, 0));
}

/** Whole calendar days from a to b (a,b are YYYY-MM-DD). */
export function calendarDaysBetween(aKey: string, bKey: string): number {
  const a = dateKeyToUtcNoon(aKey).getTime();
  const b = dateKeyToUtcNoon(bKey).getTime();
  return Math.floor((b - a) / (86400 * 1000));
}

type WoStateRow = {
  work_order_id: string;
  asset_id: string;
  last_snapshot_date: string;
  remarks: string;
  parts_status: string;
  etic_raw: string;
  etic_date: string | null;
  mel_tier: string;
  last_remark_change_date: string;
  etic_push_count: number;
  first_etic_date: string | null;
  last_etic_date: string | null;
  cumulative_etic_slip_days: number;
  owning_unit: string;
  mel_key: string;
  shop: string;
  mgmt_cd: string;
  make_model: string;
  veh_nomen: string;
  updated_at_iso: string;
};

function cleanOwningUnitCandidate(raw: string | null | undefined, opts?: { allowNumeric?: boolean }): string {
  const t = String(raw ?? "").replace(/\s+/g, " ").trim();
  if (!t) return "";
  if (!opts?.allowNumeric && /^\d+$/.test(t)) return "";
  return t;
}

function cleanFullOwningUnitLabel(raw: string | null | undefined): string {
  const t = cleanOwningUnitCandidate(raw);
  if (!t) return "";
  if (/^[A-Z0-9]{1,3}$/i.test(t)) return "";
  if (!/[A-Za-z]/.test(t)) return "";
  return t;
}

function cleanHistoricalOwningUnitLabel(raw: string | null | undefined): string {
  const t = cleanOwningUnitCandidate(raw);
  if (!t) return "";
  if (!/[A-Za-z]/.test(t)) return "";
  return t;
}

const USER_CD_TO_OWNING_UNIT: Record<string, string> = {
  CQ: "5 MXS",
  CU: "5 MXS",
  CM: "5 MXS",
  CO: "5 MXS",
  DP: "23 BGS",
  DS: "5 MUNS",
  DT: "5 MUNS",
  DV: "5 MUNS",
  EG: "5 LRS",
  EM: "5 LRS",
  EP: "5 LRS",
  ES: "5 LRS",
  FB: "91 OSS",
  FD: "91 OSS",
  FG: "91 OSS",
  HH: "5 MDG",
  HK: "5 MDG",
  JP: "5 CES",
  KL: "5 SFS",
  KM: "5 SFS",
  KN: "5 SFS",
  KO: "5 SFS",
  KE: "5 SFS",
  MU: "705 MUNS",
  NW: "91 MW",
};

function userCodeToOwningUnit(raw: string | null | undefined): string {
  const code = String(raw ?? "").replace(/\s+/g, " ").trim().toUpperCase();
  if (!code || /^\d+$/.test(code)) return "";
  return USER_CD_TO_OWNING_UNIT[code] ?? "";
}

function looksLikeFullOwningUnit(raw: string | null | undefined): boolean {
  const t = String(raw ?? "").replace(/\s+/g, " ").trim();
  if (!t || /^\d+$/.test(t)) return false;
  return /\b(?:LRS|MXS|BGS|MUNS|MDG|SFS|BW|MW|OSS|CES|MSOS|MMXS|MSFS|CS|FSS|MXG|SSPTS|CACS|TRS|OG)\b/i.test(t);
}

function pickOwningUnitFromRawInternal(raw: Record<string, string> | undefined, opts?: { allowNumericUnitColumn?: boolean }): string {
  if (!raw) return "";
  const unitKeys = ["fleet.unit", "fleet. unit", " unit", "unit"];
  for (const key of unitKeys) {
    const t = opts?.allowNumericUnitColumn
      ? cleanOwningUnitCandidate(raw[key], { allowNumeric: true })
      : cleanFullOwningUnitLabel(raw[key]);
    if (t) return t;
  }
  const exactKeys = [
    "fleet.owning unit",
    "fleet.owning org",
    "fleet.owning organization",
    "fleet.user/unit",
    "fleet.user unit",
    "fleet.assigned unit",
    "fleet.organization",
    "fleet.squadron",
    "fleet.customer unit",
    "user/unit",
    "user unit",
  ];
  for (const key of exactKeys) {
    const t = cleanFullOwningUnitLabel(raw[key]);
    if (t) return t;
  }
  for (const [k, v] of Object.entries(raw)) {
    const kk = k.toLowerCase();
    const t = cleanFullOwningUnitLabel(v);
    if (!t) continue;
    if (/owning|organization|org\b|squadron|flight|assigned|customer/.test(kk)) return t;
    if (/\bunit\b/.test(kk) && /[a-z]/i.test(t)) return t;
  }
  const fromUserCd = userCodeToOwningUnit(raw["fleet.user cd"]) || userCodeToOwningUnit(raw["fleet.user code"]) || userCodeToOwningUnit(raw["user cd"]) || userCodeToOwningUnit(raw["user code"]);
  if (fromUserCd) return fromUserCd;
  return "";
}

export function pickOwningUnitFromRaw(raw: Record<string, string> | undefined): string {
  return pickOwningUnitFromRawInternal(raw, { allowNumericUnitColumn: true });
}

function guessOwningUnitFromFleetRaw(raw: Record<string, string> | undefined): string {
  return pickOwningUnitFromRaw(raw);
}

function parseRawJsonRecord(rawRowJson: string | null | undefined): Record<string, string> | undefined {
  if (!rawRowJson || !rawRowJson.trim()) return undefined;
  try {
    return JSON.parse(rawRowJson) as Record<string, string>;
  } catch {
    return undefined;
  }
}

export function watchOwningUnitFromRawJson(rawRowJson: string | null | undefined): string {
  return pickOwningUnitFromRaw(parseRawJsonRecord(rawRowJson));
}

function scheduleMxOwningUnitFromRawJson(rawRowJson: string | null | undefined): string {
  return pickOwningUnitFromRawInternal(parseRawJsonRecord(rawRowJson), { allowNumericUnitColumn: false });
}

function guessShopFromFleetRaw(raw: Record<string, string> | undefined, eticLocation: string): string {
  const loc = (eticLocation ?? "").trim();
  if (loc) return loc;
  if (!raw) return "";
  for (const [k, v] of Object.entries(raw)) {
    const kk = k.toLowerCase();
    const t = (v ?? "").trim();
    if (!t) continue;
    if (/shop|location|bay|hangar|eti\s*c|et\s*i\s*c/.test(kk)) return t;
  }
  return "";
}

function guessMelKeyFromFleetRaw(raw: Record<string, string> | undefined): string {
  if (!raw) return "";
  for (const [k, v] of Object.entries(raw)) {
    const t = (v ?? "").trim();
    if (!t) continue;
    const kk = k.toLowerCase();
    if (/mel\s*key|^mel\b/.test(kk)) return t;
  }
  return "";
}

function fleetRowFromFleetRecord(
  rec: FleetRecord,
  raw: Record<string, string> | undefined,
): { owning_unit: string; shop: string; make_model: string; veh_nomen: string; mgmt_cd: string; mel_key: string } {
  return {
    owning_unit: owningUnitForAssetId(
      (rec.assetId ?? "").trim(),
      cleanOwningUnitCandidate((rec as FleetRecord & { owningUnit?: string }).owningUnit) || guessOwningUnitFromFleetRaw(raw),
    ),
    shop: guessShopFromFleetRaw(raw, rec.etiCLocation ?? ""),
    make_model: (rec.makeModel ?? "").trim(),
    veh_nomen: (rec.vehNomen ?? "").trim(),
    mgmt_cd: (rec.mgmtCd ?? "").trim(),
    mel_key: guessMelKeyFromFleetRaw(raw),
  };
}

export async function ingestWorkOrderSnapshot(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
  rows: RawWorkOrder[],
  updatedAtIso: string,
  workbookBinary?: ArrayBuffer,
): Promise<void> {
  const cleaned = rows
    .map((wo) => ({
      wid: (wo.workOrderId ?? "").trim(),
      assetId: (wo.assetId ?? "").trim(),
      remarks: (wo.remarks ?? "").trim(),
      partsStatus: (wo.partsStatus ?? "").trim(),
      eticRaw: (wo.eticDue ?? "").trim(),
      melTier: classifyMelTier(wo.currentMel ?? ""),
      owningUnit: owningUnitForAssetId((wo.assetId ?? "").trim(), (wo.owningUnit ?? "").trim()),
      melKey: (wo.melKey ?? "").trim(),
      shop: (wo.shop ?? "").trim(),
      mgmtCd: (wo.mgmtCd ?? "").trim(),
      makeModel: (wo.makeModel ?? "").trim(),
      vehNomen: (wo.vehNomen ?? "").trim(),
      // Cache the entire parsed row (mapped + unmapped headers) so we can
      // later derive new typed columns from D1 without re-reading R2.
      rawRowJson: JSON.stringify(wo.rawColumns ?? {}),
    }))
    .filter((w) => w.wid.length > 0);

  const dedup = new Map<string, (typeof cleaned)[number]>();
  for (const c of cleaned) dedup.set(c.wid, c);
  const workOrders = [...dedup.values()];
  if (workOrders.length === 0) {
    if (rows.length > 0) {
      console.warn(
        JSON.stringify({
          level: "warn",
          message: "ingestWorkOrderSnapshot_skipped_all_rows_missing_work_order_id",
          dateKey,
          extractedRows: rows.length,
        }),
      );
    } else {
      console.warn(
        JSON.stringify({
          level: "warn",
          message: "ingestWorkOrderSnapshot_skipped_no_rows",
          dateKey,
          hint: "No WO sheet matched or zero data rows — fleet-only analysis may still succeed",
        }),
      );
    }
    return;
  }

  const priorByWid = new Map<string, WoStateRow>();
  const selectBatchSize = 90;
  for (let i = 0; i < workOrders.length; i += selectBatchSize) {
    const chunk = workOrders.slice(i, i + selectBatchSize);
    const placeholders = chunk.map(() => "?").join(",");
    const stmt = env.ETIC_SNAPSHOTS.prepare(
      `SELECT work_order_id, asset_id, remarks, parts_status, etic_raw, etic_date, mel_tier,
              last_remark_change_date, etic_push_count, first_etic_date, last_etic_date, cumulative_etic_slip_days,
              owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen,
              snapshot_date_key AS last_snapshot_date
       FROM work_order_snapshot
       WHERE work_order_id IN (${placeholders})
         AND snapshot_date_key <= ?
       ORDER BY work_order_id ASC, snapshot_date_key DESC`,
    ).bind(...chunk.map((c) => c.wid), dateKey);
    const r = await stmt.all<WoStateRow>();
    // First row per WO wins (ORDER BY snapshot_date_key DESC): same-day
    // re-ingest uses this morning's row as prev, not yesterday's.
    for (const row of r.results ?? []) {
      if (priorByWid.has(row.work_order_id)) continue;
      priorByWid.set(row.work_order_id, row);
    }
  }

  // INSERT OR REPLACE pairs with the UNIQUE(work_order_id, snapshot_date_key, field)
  // index added in migration 0017. Re-ingesting the same snapshot now refreshes
  // that date's change row (instead of leaving stale values), while still
  // preventing duplicate timeline rows.
  const insertLog = env.ETIC_SNAPSHOTS.prepare(
    `INSERT OR REPLACE INTO work_order_changelog (work_order_id, snapshot_date_key, changed_at_iso, field, old_value, new_value)
     VALUES (?, ?, ?, ?, ?, ?)`,
  );
  const upsert = env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO work_order_state (
      work_order_id, asset_id, last_snapshot_date, remarks, parts_status, etic_raw, etic_date, mel_tier,
      last_remark_change_date, etic_push_count, first_etic_date, last_etic_date, cumulative_etic_slip_days,
      owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json, updated_at_iso )
    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(work_order_id) DO UPDATE SET
      asset_id = excluded.asset_id,
      last_snapshot_date = excluded.last_snapshot_date,
      remarks = excluded.remarks,
      parts_status = excluded.parts_status,
      etic_raw = excluded.etic_raw,
      etic_date = excluded.etic_date,
      mel_tier = excluded.mel_tier,
      last_remark_change_date = excluded.last_remark_change_date,
      etic_push_count = excluded.etic_push_count,
      first_etic_date = excluded.first_etic_date,
      last_etic_date = excluded.last_etic_date,
      cumulative_etic_slip_days = excluded.cumulative_etic_slip_days,
      owning_unit = excluded.owning_unit,
      mel_key = excluded.mel_key,
      shop = excluded.shop,
      mgmt_cd = excluded.mgmt_cd,
      make_model = excluded.make_model,
      veh_nomen = excluded.veh_nomen,
      raw_row_json = excluded.raw_row_json,
      updated_at_iso = excluded.updated_at_iso
    WHERE excluded.last_snapshot_date >= work_order_state.last_snapshot_date`,
  );
  const snapUpsert = env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO work_order_snapshot (
      snapshot_date_key, work_order_id, asset_id, remarks, parts_status, etic_raw, etic_date, mel_tier,
      last_remark_change_date, etic_push_count, first_etic_date, last_etic_date, cumulative_etic_slip_days,
      owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(snapshot_date_key, work_order_id) DO UPDATE SET
      asset_id = excluded.asset_id,
      remarks = excluded.remarks,
      parts_status = excluded.parts_status,
      etic_raw = excluded.etic_raw,
      etic_date = excluded.etic_date,
      mel_tier = excluded.mel_tier,
      last_remark_change_date = excluded.last_remark_change_date,
      etic_push_count = excluded.etic_push_count,
      first_etic_date = excluded.first_etic_date,
      last_etic_date = excluded.last_etic_date,
      cumulative_etic_slip_days = excluded.cumulative_etic_slip_days,
      owning_unit = excluded.owning_unit,
      mel_key = excluded.mel_key,
      shop = excluded.shop,
      mgmt_cd = excluded.mgmt_cd,
      make_model = excluded.make_model,
      veh_nomen = excluded.veh_nomen,
      raw_row_json = excluded.raw_row_json`,
  );

  const statements: D1PreparedStatement[] = [];
  for (const wo of workOrders) {
    const { wid, assetId, remarks, partsStatus, eticRaw, melTier, owningUnit, melKey, shop, mgmtCd, makeModel, vehNomen, rawRowJson } = wo;
    const eticDate = parseEticDate(eticRaw);
    const prev = priorByWid.get(wid) ?? null;

    let lastRemarkChange = dateKey;
    let pushCount = 0;
    let firstEtic: string | null = eticDate;
    let lastEtic: string | null = eticDate;
    let slipSum = 0;

    if (prev) {
      lastRemarkChange = prev.last_remark_change_date;
      if (remarks !== (prev.remarks ?? "")) {
        lastRemarkChange = dateKey;
        statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "remarks", prev.remarks ?? "", remarks));
      }
      if (partsStatus !== (prev.parts_status ?? "")) {
        statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "parts_status", prev.parts_status ?? "", partsStatus));
      }
      if (eticRaw !== (prev.etic_raw ?? "")) {
        statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "etic", prev.etic_raw ?? "", eticRaw));
      }
      if (melTier !== (prev.mel_tier as MelTier)) {
        statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "mel_tier", prev.mel_tier ?? "", melTier));
      }
      if (shop !== (prev.shop ?? "")) {
        statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "shop", prev.shop ?? "", shop));
      }
      pushCount = prev.etic_push_count ?? 0;
      firstEtic = prev.first_etic_date ?? eticDate;
      slipSum = prev.cumulative_etic_slip_days ?? 0;
      lastEtic = prev.last_etic_date ?? null;

      const oldD = prev.etic_date;
      const newD = eticDate;
      if (oldD && newD && newD > oldD) {
        pushCount += 1;
        slipSum += calendarDaysBetween(oldD, newD);
        statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "etic_date_slip", oldD, newD));
      }
      if (!firstEtic && newD) firstEtic = newD;
      if (newD) lastEtic = newD;
      else if (lastEtic === null) lastEtic = prev.last_etic_date;
    } else {
      statements.push(insertLog.bind(wid, dateKey, updatedAtIso, "initial", "", "first_seen"));
      firstEtic = eticDate;
      lastEtic = eticDate;
    }

    statements.push(
      upsert.bind(
        wid,
        assetId,
        dateKey,
        remarks,
        partsStatus,
        eticRaw,
        eticDate,
        melTier,
        lastRemarkChange,
        pushCount,
        firstEtic,
        lastEtic,
        slipSum,
        owningUnit,
        melKey,
        shop,
        mgmtCd,
        makeModel,
        vehNomen,
        rawRowJson,
        updatedAtIso,
      ),
    );
    statements.push(
      snapUpsert.bind(
        dateKey,
        wid,
        assetId,
        remarks,
        partsStatus,
        eticRaw,
        eticDate,
        melTier,
        lastRemarkChange,
        pushCount,
        firstEtic,
        lastEtic,
        slipSum,
        owningUnit,
        melKey,
        shop,
        mgmtCd,
        makeModel,
        vehNomen,
        rawRowJson,
      ),
    );
  }

  const BATCH = 50;
  for (let i = 0; i < statements.length; i += BATCH) {
    await env.ETIC_SNAPSHOTS.batch(statements.slice(i, i + BATCH));
  }

  // A second workbook email the same calendar day must fully replace the first
  // for this `dateKey`. Upserts alone leave removed WOs / assets visible.
  const keptWids = new Set(workOrders.map((w) => w.wid));
  const existingSnap = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id FROM work_order_snapshot WHERE snapshot_date_key = ?`,
  )
    .bind(dateKey)
    .all<{ work_order_id: string }>();
  const orphanWids = (existingSnap.results ?? [])
    .map((r) => r.work_order_id)
    .filter((id) => !keptWids.has(id));
  if (orphanWids.length > 0) {
    const delWoSnap = env.ETIC_SNAPSHOTS.prepare(
      `DELETE FROM work_order_snapshot WHERE snapshot_date_key = ? AND work_order_id = ?`,
    );
    for (let i = 0; i < orphanWids.length; i += BATCH) {
      const chunk = orphanWids.slice(i, i + BATCH);
      await env.ETIC_SNAPSHOTS.batch(chunk.map((wid) => delWoSnap.bind(dateKey, wid)));
    }
  }

  // Rolling fleet roster: merge **entire** Fleet (P&A) sheet (all asset rows) with
  // WO-derived rows so FMC-only assets still appear in pickers (abuse tracker, etc.).
  // rawByAsset: full merged Fleet sheet cells per asset (for D1 `fleet_p_a_snapshot`).
  const fleetByAsset = new Map<
    string,
    { owning_unit: string; shop: string; make_model: string; veh_nomen: string; mgmt_cd: string; mel_key: string }
  >();
  const fleetRawByAsset = new Map<string, Record<string, string>>();
  if (workbookBinary && workbookBinary.byteLength > 0) {
    try {
      const fleetMaps = await extractFleetMapsFromBinary(workbookBinary);
      if (fleetMaps) {
        for (const [aid, rec] of fleetMaps.byAsset) {
          const id = (aid ?? "").trim();
          if (!id) continue;
          const raw = fleetMaps.rawByAsset.get(aid);
          if (raw) fleetRawByAsset.set(id, raw);
          fleetByAsset.set(id, fleetRowFromFleetRecord(rec, raw));
        }
      }
    } catch {
      /* fleet parse optional — WO list still updates */
    }
  }
  for (const c of workOrders) {
    const aid = (c.assetId ?? "").trim();
    if (!aid) continue;
    fleetByAsset.set(aid, {
      owning_unit: c.owningUnit,
      shop: c.shop,
      make_model: c.makeModel,
      veh_nomen: c.vehNomen,
      mgmt_cd: c.mgmtCd,
      mel_key: c.melKey,
    });
  }
  const fleetUpsert = env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO fleet_asset_current (
       asset_id, owning_unit, shop, make_model, veh_nomen, mgmt_cd, mel_key, last_seen_snapshot_date, updated_at_iso
     ) VALUES (?,?,?,?,?,?,?,?,?)
     ON CONFLICT(asset_id) DO UPDATE SET
       owning_unit = excluded.owning_unit,
       shop = excluded.shop,
       make_model = excluded.make_model,
       veh_nomen = excluded.veh_nomen,
       mgmt_cd = excluded.mgmt_cd,
       mel_key = excluded.mel_key,
       last_seen_snapshot_date = excluded.last_seen_snapshot_date,
       updated_at_iso = excluded.updated_at_iso`,
  );
  const fleetStmts: D1PreparedStatement[] = [];
  for (const [aid, f] of fleetByAsset) {
    fleetStmts.push(
      fleetUpsert.bind(
        aid,
        f.owning_unit,
        f.shop,
        f.make_model,
        f.veh_nomen,
        f.mgmt_cd,
        f.mel_key,
        dateKey,
        updatedAtIso,
      ),
    );
  }
  for (let i = 0; i < fleetStmts.length; i += BATCH) {
    await env.ETIC_SNAPSHOTS.batch(fleetStmts.slice(i, i + BATCH));
  }

  // Per-report-day Fleet (P&A) fact table — build dashboards off this, not R2.
  const fleetPaSnap = env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO fleet_p_a_snapshot (
       snapshot_date_key, asset_id, owning_unit, shop, make_model, veh_nomen, mgmt_cd, mel_key, raw_row_json, updated_at_iso
     ) VALUES (?,?,?,?,?,?,?,?,?,?)
     ON CONFLICT(snapshot_date_key, asset_id) DO UPDATE SET
       owning_unit = excluded.owning_unit,
       shop = excluded.shop,
       make_model = excluded.make_model,
       veh_nomen = excluded.veh_nomen,
       mgmt_cd = excluded.mgmt_cd,
       mel_key = excluded.mel_key,
       raw_row_json = excluded.raw_row_json,
       updated_at_iso = excluded.updated_at_iso`,
  );
  const fleetPaStmts: D1PreparedStatement[] = [];
  for (const [aid, f] of fleetByAsset) {
    const rawJson = JSON.stringify(fleetRawByAsset.get(aid) ?? {});
    fleetPaStmts.push(
      fleetPaSnap.bind(
        dateKey,
        aid,
        f.owning_unit,
        f.shop,
        f.make_model,
        f.veh_nomen,
        f.mgmt_cd,
        f.mel_key,
        rawJson,
        updatedAtIso,
      ),
    );
  }
  for (let i = 0; i < fleetPaStmts.length; i += BATCH) {
    await env.ETIC_SNAPSHOTS.batch(fleetPaStmts.slice(i, i + BATCH));
  }

  const keptAssetIds = new Set(fleetByAsset.keys());
  const existingPa = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT asset_id FROM fleet_p_a_snapshot WHERE snapshot_date_key = ?`,
  )
    .bind(dateKey)
    .all<{ asset_id: string }>();
  const orphanAssets = (existingPa.results ?? [])
    .map((r) => r.asset_id)
    .filter((id) => !keptAssetIds.has(id));
  if (orphanAssets.length > 0) {
    const delPa = env.ETIC_SNAPSHOTS.prepare(
      `DELETE FROM fleet_p_a_snapshot WHERE snapshot_date_key = ? AND asset_id = ?`,
    );
    for (let i = 0; i < orphanAssets.length; i += BATCH) {
      const chunk = orphanAssets.slice(i, i + BATCH);
      await env.ETIC_SNAPSHOTS.batch(chunk.map((aid) => delPa.bind(dateKey, aid)));
    }
  }

  // Verify any pending FM&A actions against the changes we just wrote.
  // Soft-fails so a verifier bug never blocks an ingest.
  try {
    await verifyWorkOrderActionsForSnapshot(env, dateKey);
  } catch (err) {
    console.error("verifyWorkOrderActionsForSnapshot failed", err);
  }
}

/** One asset row from the Fleet (P&A) sheet for a given report `snapshot_date_key`. */
export type FleetPaSnapshotRow = {
  snapshotDateKey: string;
  assetId: string;
  owningUnit: string;
  shop: string;
  makeModel: string;
  vehNomen: string;
  mgmtCd: string;
  melKey: string;
  /** JSON: merged `fleet.*` raw cells from the workbook for that asset. */
  rawRowJson: string;
  updatedAtIso: string;
};

/** All Fleet (P&A) rows stored for one ETIC day (D1 fact table). */
export async function getFleetPaSnapshotForDate(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
): Promise<FleetPaSnapshotRow[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT snapshot_date_key, asset_id, owning_unit, shop, make_model, veh_nomen, mgmt_cd, mel_key, raw_row_json, updated_at_iso
     FROM fleet_p_a_snapshot WHERE snapshot_date_key = ? ORDER BY asset_id ASC`,
  )
    .bind(dateKey)
    .all<{
      snapshot_date_key: string;
      asset_id: string;
      owning_unit: string;
      shop: string;
      make_model: string;
      veh_nomen: string;
      mgmt_cd: string;
      mel_key: string;
      raw_row_json: string;
      updated_at_iso: string;
    }>();
  return (r.results ?? []).map((row) => ({
    snapshotDateKey: row.snapshot_date_key,
    assetId: row.asset_id,
    owningUnit: owningUnitForAssetId(row.asset_id, row.owning_unit),
    shop: row.shop,
    makeModel: row.make_model,
    vehNomen: row.veh_nomen,
    mgmtCd: row.mgmt_cd,
    melKey: row.mel_key,
    rawRowJson: row.raw_row_json,
    updatedAtIso: row.updated_at_iso,
  }));
}

/** Schedule maintenance (Fleet P&A Schedule Mx / due columns). */
export type ScheduleMxBucket = "missing" | "no_due" | "overdue" | "due_soon" | "ok";

export type WatchRow = {
  workOrderId: string;
  assetId: string;
  melTier: MelTier;
  partsStatus: string;
  eticRaw: string;
  eticDate: string | null;
  remarks: string;
  lastRemarkChangeDate: string;
  daysSinceRemarkChange: number;
  requiredIntervalDays: number | null;
  remarkStale: boolean;
  eticPushCount: number;
  cumulativeEticSlipDays: number;
  firstEticDate: string | null;
  lastEticDate: string | null;
  lastSnapshotDate: string;
  owningUnit: string;
  melKey: string;
  shop: string;
  mgmtCd: string;
  makeModel: string;
  vehNomen: string;
  firstSeenDate: string;
  historyBounded: boolean;
  establishedDate: string;
  establishedDateIso: string | null;
  woReason: string;
  nce: boolean;
  nceStatus: string;
  /** Raw Schedule Mx Status / due cell text from Fleet (P&A). */
  scheduleMxStatus: string;
  scheduleMxDueIso: string | null;
  /** Days until scheduled/call-in date vs snapshot; not used to assert overdue (slicer does). */
  scheduleMxDaysUntil: number | null;
  /** Reserved; overdue is slicer-driven — no calendar day count. */
  scheduleMxOverdueByDays: number | null;
  scheduleMxBucket: ScheduleMxBucket;
  /** No fleet schedule-mx / due data — should be added in the workbook. */
  scheduleMxNeedsEntry: boolean;
  /** Fleet / workbook "days down" style column when present in raw row JSON. */
  daysDown: number | null;
  /**
   * When this WO's asset is **above-MEL** and its mgmt code appears on another MEL line
   * that is also **above MEL** with spare NMC, moving this NMC asset there via recall would
   * keep **both** MEL lines strictly **above** required (heuristic from MEL Calculator sheet).
   */
  melRecallHint?: MelRecallHint | null;
};

export type WatchListSummaryRow = Pick<
  WatchRow,
  | "workOrderId"
  | "assetId"
  | "melTier"
  | "eticDate"
  | "daysSinceRemarkChange"
  | "requiredIntervalDays"
  | "remarkStale"
  | "eticPushCount"
  | "cumulativeEticSlipDays"
  | "lastSnapshotDate"
  | "owningUnit"
  | "melKey"
  | "shop"
  | "mgmtCd"
  | "makeModel"
  | "firstSeenDate"
  | "historyBounded"
  | "establishedDateIso"
  | "woReason"
  | "nce"
  | "nceStatus"
  | "scheduleMxBucket"
  | "scheduleMxNeedsEntry"
  | "daysDown"
  | "melRecallHint"
> & { remarkPreview: string };

export function summarizeWatchRowsForList(rows: WatchRow[]): WatchListSummaryRow[] {
  return rows.map((row) => {
    const preview = (row.remarks || "").replace(/\s+/g, " ").trim().slice(0, 180);
    return {
      workOrderId: row.workOrderId,
      assetId: row.assetId,
      melTier: row.melTier,
      eticDate: row.eticDate,
      daysSinceRemarkChange: row.daysSinceRemarkChange,
      requiredIntervalDays: row.requiredIntervalDays,
      remarkStale: row.remarkStale,
      eticPushCount: row.eticPushCount,
      cumulativeEticSlipDays: row.cumulativeEticSlipDays,
      lastSnapshotDate: row.lastSnapshotDate,
      owningUnit: row.owningUnit,
      melKey: row.melKey,
      shop: row.shop,
      mgmtCd: row.mgmtCd,
      makeModel: row.makeModel,
      firstSeenDate: row.firstSeenDate,
      historyBounded: row.historyBounded,
      establishedDateIso: row.establishedDateIso,
      woReason: row.woReason,
      nce: row.nce,
      nceStatus: row.nceStatus,
      scheduleMxBucket: row.scheduleMxBucket,
      scheduleMxNeedsEntry: row.scheduleMxNeedsEntry,
      daysDown: row.daysDown,
      melRecallHint: row.melRecallHint,
      remarkPreview: preview,
    };
  });
}

/** Computed MEL recall opportunity (see attachMelRecallHints). */
export type MelRecallHint = {
  donorMelKey: string;
  donorUnit: string;
  donorMgmtCodeName: string;
  supporterMelKey: string;
  supporterUnit: string;
  supporterMgmtCodeName: string;
  otherNmcOnDonorMel: number;
  /** FMC − mel_required on donor after hypothetical −1 FMC from recall. */
  donorSurplusAfterRecall: number;
  /** FMC − mel_required on supporter after hypothetical −1 NMC from recall. */
  supporterSurplusAfterRecall: number;
};

type WatchReadRow = {
  work_order_id: string;
  asset_id: string;
  mel_tier: string;
  parts_status: string;
  etic_raw: string;
  etic_date: string | null;
  remarks: string;
  last_remark_change_date: string;
  etic_push_count: number;
  cumulative_etic_slip_days: number;
  first_etic_date: string | null;
  last_etic_date: string | null;
  last_snapshot_date: string;
  owning_unit: string | null;
  mel_key: string | null;
  shop: string | null;
  mgmt_cd: string | null;
  make_model: string | null;
  veh_nomen: string | null;
  raw_row_json: string | null;
};

/**
 * Pull "extra" typed values out of the raw row JSON we already cache in D1.
 * Headers are normalized (lowercased, whitespace-collapsed) by the workbook
 * extractor, so we match against several known variants without rerunning
 * an ingest.
 */
function readRawColumns(json: string | null): Record<string, string> {
  if (!json) return {};
  try {
    const parsed = JSON.parse(json);
    if (parsed && typeof parsed === "object") return parsed as Record<string, string>;
  } catch (_e) {
    /* corrupt JSON — treat as empty */
  }
  return {};
}

function pickRawValue(raw: Record<string, string>, candidates: string[]): string {
  for (const c of candidates) {
    const v = raw[c];
    if (v && v.trim()) return v.trim();
  }
  // Fuzzy fallback: substring match on the candidate.
  const lowerKeys = Object.keys(raw);
  for (const c of candidates) {
    const found = lowerKeys.find((k) => k.includes(c));
    if (found && raw[found] && raw[found].trim()) return raw[found].trim();
  }
  return "";
}

function pickDaysDownFromRaw(raw: Record<string, string>): number | null {
  const s = pickRawValue(raw, [
    "days down",
    "fleet.days down",
    "day down",
    "fleet.day down",
  ]);
  if (!s) return null;
  const n = Number.parseFloat(String(s).replace(/[^\d.-]/g, ""));
  return Number.isFinite(n) ? Math.round(n) : null;
}

function findScheduleMxStatus(raw: Record<string, string>): string {
  const direct = pickRawValue(raw, [
    "fleet.schedule mx status",
    "fleet.schedule maintenance status",
    "schedule mx status",
    "schedule maintenance status",
    "scheduled mx status",
  ]);
  if (direct) return direct;
  for (const [k, v] of Object.entries(raw)) {
    if (!v?.trim()) continue;
    const kn = k.toLowerCase();
    if (kn.includes("wo inquiry")) continue;
    if (kn.includes("schedule mx status")) return v.trim();
    if (kn.includes("schedule maintenance") && kn.includes("status")) return v.trim();
  }
  return "";
}

function findScheduleMxDueText(raw: Record<string, string>): string {
  const direct = pickRawValue(raw, [
    "fleet.next schedule mx",
    "fleet.schedule mx due",
    "fleet.next scheduled maintenance",
    "next schedule mx",
    "schedule mx due",
    "next sched mx",
  ]);
  if (direct) return direct;
  for (const [k, v] of Object.entries(raw)) {
    if (!v?.trim()) continue;
    const kn = k.toLowerCase();
    if (kn.includes("next schedule mx") || kn.includes("schedule mx due") || kn.includes("next sched mx")) {
      return v.trim();
    }
  }
  return "";
}

/** Excel "Schedule Mx Slicer" — authoritative for whether work is overdue (vs scheduled call-in dates). */
function findScheduleMxSlicer(raw: Record<string, string>): string {
  const direct = pickRawValue(raw, [
    "fleet.schedule mx slicer",
    "schedule mx slicer",
    "scheduled mx slicer",
  ]);
  if (direct) return direct;
  for (const [k, v] of Object.entries(raw)) {
    if (!v?.trim()) continue;
    const kn = k.toLowerCase();
    if (kn.includes("wo inquiry")) continue;
    if (kn.includes("schedule mx slicer") || (kn.includes("slicer") && kn.includes("schedule mx"))) {
      return v.trim();
    }
  }
  return "";
}

function slicerSaysOverdue(slicerText: string): boolean {
  const s = slicerText.replace(/\s+/g, " ").trim().toLowerCase();
  return /\boverdue\b|\bpast\s*due\b/i.test(s);
}

/**
 * Derive schedule-maintenance health from merged Fleet (P&A) columns vs snapshot date.
 * Matches headers like "Schedule Mx Status" → `fleet.schedule mx status` in raw JSON.
 * **Overdue** follows the workbook "Schedule Mx Slicer" only: unless that cell says overdue,
 * we do not mark overdue from scheduled/call-in dates alone.
 */
export function analyzeScheduleMxFromRaw(
  raw: Record<string, string>,
  asOfDateKey: string,
): {
  scheduleMxStatus: string;
  scheduleMxDueIso: string | null;
  scheduleMxDaysUntil: number | null;
  scheduleMxOverdueByDays: number | null;
  scheduleMxBucket: ScheduleMxBucket;
  scheduleMxNeedsEntry: boolean;
} {
  const DUE_SOON_DAYS = 30;
  const slicer = findScheduleMxSlicer(raw);
  const status = findScheduleMxStatus(raw);
  const dueText = findScheduleMxDueText(raw);
  let dueIso = parseEticDate(dueText);
  if (!dueIso && status) dueIso = parseEticDate(status);

  const statusLower = status.toLowerCase();
  const slicerOverdue = slicerSaysOverdue(slicer);

  let daysUntil: number | null = null;
  if (dueIso) {
    daysUntil = calendarDaysBetween(asOfDateKey, dueIso);
  }
  const overdueByDays: number | null = null;

  const hasAnyText = !!(slicer.trim() || status.trim() || dueText.trim());
  const needsScheduleMxEntry = !hasAnyText && !dueIso;

  let bucket: ScheduleMxBucket;
  if (needsScheduleMxEntry) {
    bucket = "missing";
  } else if (slicerOverdue) {
    bucket = "overdue";
  } else if (dueIso !== null && daysUntil !== null && daysUntil >= 0 && daysUntil <= DUE_SOON_DAYS) {
    bucket = "due_soon";
  } else if (!dueIso && hasAnyText) {
    if (/\bcurrent\b|\bgreen\b|\bok\b|\bcompliant\b|\bontime\b|\bon[- ]?track\b/i.test(statusLower)) bucket = "ok";
    else bucket = "no_due";
  } else {
    bucket = "ok";
  }

  const displayParts = [slicer.trim(), status.trim(), dueText.trim()].filter(Boolean);
  const displayStatus = displayParts.length ? displayParts.join(" · ") : "";

  return {
    scheduleMxStatus: displayStatus,
    scheduleMxDueIso: dueIso,
    scheduleMxDaysUntil: daysUntil,
    scheduleMxOverdueByDays: overdueByDays,
    scheduleMxBucket: bucket,
    scheduleMxNeedsEntry: needsScheduleMxEntry,
  };
}

/** Excel exports dates as ISO strings, "YYYY-MM-DD HH:MM" or "M/D/YY". */
function parseEstablishedDate(raw: string): string | null {
  if (!raw) return null;
  const s = raw.trim();
  // ISO with time: 2026-04-01T00:00:00Z or 2026-04-01 00:00:00
  const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (isoMatch) return `${isoMatch[1]}-${isoMatch[2]}-${isoMatch[3]}`;
  // US: 4/1/2026, 04/01/26, 4/1/26 8:30 AM
  const usMatch = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})/);
  if (usMatch) {
    const m = Number(usMatch[1]);
    const d = Number(usMatch[2]);
    const yRaw = Number(usMatch[3]);
    const y = yRaw < 70 ? 2000 + yRaw : yRaw < 100 ? 1900 + yRaw : yRaw;
    if (m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    }
  }
  // Fallback: ISO Date.parse
  const t = Date.parse(s);
  if (!Number.isNaN(t)) {
    const d = new Date(t);
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}-${String(d.getUTCDate()).padStart(2, "0")}`;
  }
  return null;
}

function rowToWatchRow(
  row: WatchReadRow,
  asOfDateKey: string,
  ctx?: {
    firstSeenDate?: string | null;
    earliestSnapshot?: string | null;
    intervals?: Record<MelTier, number | null>;
    owningUnitFallback?: string;
  },
): WatchRow {
  const tier = (row.mel_tier as MelTier) || "unknown";
  const intervals = ctx?.intervals ?? REMARK_INTERVAL_DEFAULT;
  const interval = intervals[tier];
  const daysSince = calendarDaysBetween(row.last_remark_change_date, asOfDateKey);
  const stale = interval !== null && daysSince > interval;
  const firstSeen = ctx?.firstSeenDate ?? "";
  const earliest = ctx?.earliestSnapshot ?? "";
  // History is "bounded" (we don't actually know the true age) when the WO was
  // already present in our very first ingested snapshot AND its remarks have
  // not changed since then — i.e., the count below is a lower bound only.
  const historyBounded =
    !!firstSeen && !!earliest && firstSeen === earliest && row.last_remark_change_date <= firstSeen;
  const rawCols = readRawColumns(row.raw_row_json);
  const daysDown = pickDaysDownFromRaw(rawCols);
  return {
    workOrderId: row.work_order_id,
    assetId: row.asset_id,
    melTier: tier,
    partsStatus: row.parts_status,
    eticRaw: row.etic_raw,
    eticDate: row.etic_date,
    remarks: row.remarks,
    lastRemarkChangeDate: row.last_remark_change_date,
    daysSinceRemarkChange: daysSince,
    requiredIntervalDays: interval,
    remarkStale: stale,
    eticPushCount: row.etic_push_count,
    cumulativeEticSlipDays: row.cumulative_etic_slip_days,
    firstEticDate: row.first_etic_date,
    lastEticDate: row.last_etic_date,
    lastSnapshotDate: row.last_snapshot_date,
    owningUnit: owningUnitForAssetId(
      row.asset_id,
      cleanFullOwningUnitLabel(row.owning_unit) ||
        watchOwningUnitFromRawJson(row.raw_row_json) ||
        cleanFullOwningUnitLabel(ctx?.owningUnitFallback),
    ),
    melKey: row.mel_key ?? "",
    shop: row.shop ?? "",
    mgmtCd: row.mgmt_cd ?? "",
    makeModel: row.make_model ?? "",
    vehNomen: row.veh_nomen ?? "",
    firstSeenDate: firstSeen,
    historyBounded,
    daysDown,
    ...extractRawExtrasFromColumns(rawCols),
    ...analyzeScheduleMxFromRaw(rawCols, asOfDateKey),
  };
}

function extractRawExtrasFromColumns(raw: Record<string, string>): {
  establishedDate: string;
  establishedDateIso: string | null;
  woReason: string;
  nce: boolean;
  nceStatus: string;
} {
  const establishedDate = pickRawValue(raw, [
    "estbd dt/time",
    "estbd dt time",
    "estbd date",
    "estbd dt",
    "established date",
    "established dt/time",
    "open date",
    "wo open date",
    "date opened",
  ]);
  const woReason = pickRawValue(raw, [
    "reason",
    "wo reason",
    "work order reason",
    "reason code",
    "reason for maintenance",
    "reason for work",
  ]);
  // NCE comes from the merged Fleet (P&A) columns (any non-empty value in the
  // "NCE Vehicle Listing.Status" column means the asset is NCE).
  const nceStatus = pickRawValue(raw, [
    "fleet.nce vehicle listing.status",
    "fleet.nce vehicle listing status",
    "fleet.nce status",
    "fleet.nce",
  ]);
  return {
    establishedDate,
    establishedDateIso: parseEstablishedDate(establishedDate),
    woReason,
    nce: !!nceStatus,
    nceStatus,
  };
}

export type ScheduleMxFleetRow = {
  assetId: string;
  /** Stable id for this plan row (ELMS); one asset can have many. */
  planRowKey: string;
  planId: string;
  planName: string;
  planDesc: string;
  maintenanceScheduleId: string;
  itemDesc: string;
  location: string;
  makeModel: string;
  mgmtCd: string;
  /** Open work orders on **latest ETIC** snapshot for this asset (preferred for UI). */
  workOrderCount: number;
  nce: boolean;
  nceStatus: string;
  /** Overdue schedule maintenance on an NCE asset — highest leadership priority. */
  scheduleMxNceCritical: boolean;
  /** Owning unit from latest ETIC when available. */
  owningUnit: string;
  /** Vehicle nomenclature / type line from latest ETIC (e.g. LIN nomen). */
  vehNomen: string;
  /** Date key of the ETIC workbook used for unit / NCE / open WO context. */
  eticSnapshotDateKey: string | null;
  /** Sample of open WO ids on latest ETIC (comma-separated). */
  eticOpenWorkOrderIds: string;
  /** True when any open WO parts status looks like in-shop maintenance. */
  eticOpenInMaintenance: boolean;
  /** Latest ETIC: at least one open WO line reads as NMC (in maintenance, not in use). */
  eticOpenNmc: boolean;
  /**
   * After rules: open WO (or in-shop maintenance) clears sched-mx overdue / due-soon noise.
   * KPIs, filters, and badges use this bucket.
   */
  scheduleMxPlanEffectiveBucket: ScheduleMxBucket;
  /** NCE + effective overdue (recomputed after open-WO waiver). */
  scheduleMxPlanEffectiveNceCritical: boolean;
  /** ELMS said overdue/due soon but we treated as OK because of open WO / maintenance. */
  scheduleMxSuppressedByOpenWo: boolean;
  elmsLastMaintDateIso: string | null;
  elmsNextMaintDateIso: string | null;
  elmsLastUtilQty: number | null;
  elmsNextUtilQty: number | null;
  elmsCurrentMeter: number | null;
  /** e.g. miles, hours — lowercase token from extract */
  elmsUtilType: string;
  /** True when current meter at/ past next util qty (ELMS). */
  scheduleMxOverdueUtil: boolean;
  /** nextUtil - currentMeter when both numeric (positive = units until due). */
  scheduleMxUtilRemaining: number | null;
  /**
   * ELMS plan id is set, this asset has open WOs on the latest ETIC book, and
   * that Plan Id does not appear on any OSWO sub line for those parent WOs
   * (or there are no OSWO lines for them). False when not applicable or no OSWO import.
   */
  scheduleMxPlanMissingFromOpenWo: boolean;
} & ReturnType<typeof analyzeElmsScheduleMxFromRaw>;

export type ScheduleMxAssetSummaryRow = Pick<
  ScheduleMxFleetRow,
  | "assetId"
  | "makeModel"
  | "mgmtCd"
  | "workOrderCount"
  | "nce"
  | "nceStatus"
  | "owningUnit"
  | "vehNomen"
  | "eticSnapshotDateKey"
  | "eticOpenWorkOrderIds"
  | "eticOpenInMaintenance"
  | "eticOpenNmc"
  | "scheduleMxPlanEffectiveBucket"
  | "scheduleMxPlanEffectiveNceCritical"
  | "scheduleMxSuppressedByOpenWo"
  | "scheduleMxPlanMissingFromOpenWo"
> & {
  planCount: number;
  earliestNextMaintDateIso: string | null;
  earliestDueIso: string | null;
  firstPlanName: string;
};

/** Overlap several D1 round-trips without unbounded fan-out (D1 limits / latency). */
const SCHEDULE_MX_D1_BATCH_CONCURRENCY = 12;

async function runAssetIdBatchesInParallel<T>(
  ids: string[],
  batchSize: number,
  runBatch: (chunk: string[]) => Promise<T[]>,
): Promise<T[]> {
  const chunks: string[][] = [];
  for (let i = 0; i < ids.length; i += batchSize) {
    chunks.push(ids.slice(i, i + batchSize));
  }
  const flat: T[] = [];
  for (let i = 0; i < chunks.length; i += SCHEDULE_MX_D1_BATCH_CONCURRENCY) {
    const wave = chunks.slice(i, i + SCHEDULE_MX_D1_BATCH_CONCURRENCY);
    const parts = await Promise.all(wave.map((ch) => runBatch(ch)));
    for (const p of parts) flat.push(...p);
  }
  return flat;
}

async function getHistoricalOwningUnitByAsset(
  env: { ETIC_SNAPSHOTS: D1Database },
  assetIds: string[],
): Promise<Map<string, string>> {
  const ids = [...new Set(assetIds.map((x) => (x ?? "").trim()).filter(Boolean))];
  const out = new Map<string, string>();
  if (!ids.length) return out;
  const rows = await runAssetIdBatchesInParallel(ids, 80, async (chunk) => {
    const ph = chunk.map(() => "?").join(",");
    const r = await env.ETIC_SNAPSHOTS.prepare(
      `SELECT asset_id, owning_unit
       FROM (
         SELECT asset_id, owning_unit, snapshot_date_key,
                ROW_NUMBER() OVER (PARTITION BY asset_id ORDER BY snapshot_date_key DESC) AS rn
         FROM fleet_p_a_snapshot
         WHERE asset_id IN (${ph})
           AND owning_unit IS NOT NULL
           AND TRIM(owning_unit) <> ''
           AND owning_unit GLOB '*[A-Za-z]*'
       )
       WHERE rn = 1`,
    )
      .bind(...chunk)
      .all<{ asset_id: string; owning_unit: string }>();
    return r.results ?? [];
  });
  for (const row of rows) {
    const aid = (row.asset_id ?? "").trim();
    const unit = cleanHistoricalOwningUnitLabel(row.owning_unit);
    if (aid && unit && !out.has(aid)) out.set(aid, unit);
  }
  return out;
}

async function loadWoCountsPerAsset(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
): Promise<Map<string, number>> {
  const m = new Map<string, number>();
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT asset_id, COUNT(*) AS c FROM work_order_snapshot WHERE snapshot_date_key = ? GROUP BY asset_id`,
  )
    .bind(dateKey)
    .all<{ asset_id: string; c: number }>();
  for (const row of r.results ?? []) {
    const aid = (row.asset_id ?? "").trim();
    if (aid) m.set(aid, Number(row.c) || 0);
  }
  return m;
}

/** Newest non-deleted ETIC workbook date in D1 (same idea as yard rolling roster). */
export async function getLatestEticSnapshotDateKey(env: { ETIC_SNAPSHOTS: D1Database }): Promise<string | null> {
  const row = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT date_key FROM etic_snapshots WHERE deleted_at_iso IS NULL ORDER BY date_key DESC LIMIT 1`,
  ).first<{ date_key: string }>();
  const k = row?.date_key?.trim() ?? "";
  return k || null;
}

function partsStatusLooksInMaintenance(partsStatus: string): boolean {
  const s = (partsStatus ?? "").replace(/\s+/g, " ").trim().toLowerCase();
  if (!s) return false;
  return (
    s.includes("maint") ||
    s.includes("shop") ||
    s.includes("bay") ||
    s.includes("vm ") ||
    s.includes("in repair") ||
    s.includes("deferred maint") ||
    /\bmx\b/.test(s)
  );
}

/** Open WO (parts line or raw) indicates NMC / not mission capable — vehicle is in maintenance, not in use. */
function workOrderRowLooksNmc(partsStatus: string, rawRowJson: string | null | undefined): boolean {
  const s = (partsStatus ?? "").replace(/\s+/g, " ").trim().toLowerCase();
  if (/\bnmc\b/.test(s)) return true;
  if (s.includes("non-mission") || s.includes("nonmission")) return true;
  if (s === "not mc" || s.includes("not mission")) return true;
  if (s === "down" || /^down\b/.test(s) || s.includes("down for")) return true;
  if (!rawRowJson || !String(rawRowJson).trim()) return false;
  try {
    const raw = JSON.parse(rawRowJson) as Record<string, string>;
    for (const [k, v] of Object.entries(raw)) {
      const kn = (k ?? "").toLowerCase();
      if (!/mc|mission|fmc|nmc|operational|status|capable|ready|not\s*mc|vehicle/.test(kn)) continue;
      const vv = String(v ?? "")
        .toLowerCase()
        .replace(/\s+/g, " ")
        .trim();
      if (/\bnmc\b/.test(vv) || vv.includes("non-mission") || /^nmc\b/.test(vv) || vv === "not mc") return true;
    }
  } catch {
    /* ignore */
  }
  return false;
}

export type ScheduleMxEticAssetContext = {
  workOrderIds: string[];
  owningUnit: string;
  makeModel: string;
  vehNomen: string;
  mgmtCd: string;
  nce: boolean;
  nceStatus: string;
  inMaintenance: boolean;
  /** At least one open WO on latest ETIC shows NMC. */
  nmcOnOpenWorkOrder: boolean;
  /** From Fleet P&A, else first WO line on same snapshot — see {@link utilizationTypeFromFleetRawJson}. */
  fleetUtilizationType: string;
};

function collectDistinctOpenWorkOrderIdsForOswo(byAsset: Map<string, ScheduleMxEticAssetContext>): string[] {
  const s = new Set<string>();
  for (const ctx of byAsset.values()) {
    for (const wid of ctx.workOrderIds) {
      const w = (wid ?? "").trim();
      if (w) s.add(w);
    }
  }
  return [...s];
}

/**
 * Per-asset context from the **latest** ETIC workbook: **Fleet P&A** row for unit /
 * make-model / type / mgmt / NCE, plus **Work Order Inquiry** rows for open WO ids and
 * in-shop parts status. Used to enrich Schedule Mx (ELMS plans) without trusting ELMS
 * item lines for fleet identity.
 * @param preloadedEticDateKey If passed (including `null`), skip {@link getLatestEticSnapshotDateKey};
 *   otherwise fetch it. Lets Schedule Mx pipeline overlap this query with other work.
 */
export async function loadScheduleMxEticContextByAsset(
  env: { ETIC_SNAPSHOTS: D1Database },
  assetIds: string[],
  preloadedEticDateKey?: string | null,
): Promise<{ eticDateKey: string | null; byAsset: Map<string, ScheduleMxEticAssetContext> }> {
  const byAsset = new Map<string, ScheduleMxEticAssetContext>();
  const eticDateKey =
    preloadedEticDateKey !== undefined
      ? preloadedEticDateKey
      : await getLatestEticSnapshotDateKey(env);
  if (!eticDateKey || assetIds.length === 0) {
    return { eticDateKey, byAsset };
  }
  const ids = [...new Set(assetIds.map((a) => (a ?? "").trim()).filter(Boolean))];
  // D1 SQLite bind limit is 100 parameters; leave headroom for snapshot_date_key.
  const batchSize = 90;

  type FleetPaRow = {
    asset_id: string;
    owning_unit: string | null;
    make_model: string | null;
    veh_nomen: string | null;
    mgmt_cd: string | null;
    raw_row_json: string | null;
  };
  const fleetByAsset = new Map<string, FleetPaRow>();
  type WoSnapRow = {
    asset_id: string;
    work_order_id: string;
    parts_status: string | null;
    owning_unit: string | null;
    make_model: string | null;
    veh_nomen: string | null;
    mgmt_cd: string | null;
    raw_row_json: string | null;
  };
  type WoAgg = {
    /** Dedup with Set — WOs can appear many per asset; .includes on an array is O(n²) for large books. */
    workOrderIdSet: Set<string>;
    inMaintenance: boolean;
    nmcOnOpenWorkOrder: boolean;
    owningUnit: string;
    makeModel: string;
    vehNomen: string;
    mgmtCd: string;
    nce: boolean;
    nceStatus: string;
    /** First non-empty utilization UoM from any WO `raw_row_json` (hours vs miles). */
    utilizationType: string;
  };
  const woByAsset = new Map<string, WoAgg>();
  const idSet = new Set(ids);

  const [fleetR, woRowsFlat, historicalUnits] = await Promise.all([
    (async () => {
      const r = await env.ETIC_SNAPSHOTS.prepare(
        `SELECT asset_id, owning_unit, make_model, veh_nomen, mgmt_cd, raw_row_json
         FROM fleet_p_a_snapshot
         WHERE snapshot_date_key = ?`,
      )
        .bind(eticDateKey)
        .all<FleetPaRow>();
      return r.results ?? [];
    })(),
    runAssetIdBatchesInParallel(ids, batchSize, async (chunk) => {
      const ph = chunk.map(() => "?").join(",");
      const r = await env.ETIC_SNAPSHOTS.prepare(
        `SELECT asset_id, work_order_id, parts_status, owning_unit, make_model, veh_nomen, mgmt_cd, raw_row_json
         FROM work_order_snapshot
         WHERE snapshot_date_key = ? AND asset_id IN (${ph})
         ORDER BY asset_id, work_order_id`,
      )
        .bind(eticDateKey, ...chunk)
        .all<WoSnapRow>();
      return r.results ?? [];
    }),
    getHistoricalOwningUnitByAsset(env, ids),
  ]);

  for (const row of fleetR) {
    const aid = (row.asset_id ?? "").trim();
    if (aid && idSet.has(aid)) fleetByAsset.set(aid, row);
  }
  for (const row of woRowsFlat) {
    const aid = (row.asset_id ?? "").trim();
    if (!aid) continue;
    let ctx = woByAsset.get(aid);
    if (!ctx) {
      ctx = {
        workOrderIdSet: new Set(),
        inMaintenance: false,
        nmcOnOpenWorkOrder: false,
        owningUnit: "",
        makeModel: "",
        vehNomen: "",
        mgmtCd: "",
        nce: false,
        nceStatus: "",
        utilizationType: "",
      };
      woByAsset.set(aid, ctx);
    }
    const wid = (row.work_order_id ?? "").trim();
    if (wid) ctx.workOrderIdSet.add(wid);
    const ps = (row.parts_status ?? "").trim();
    if (partsStatusLooksInMaintenance(ps)) ctx.inMaintenance = true;
    if (workOrderRowLooksNmc(ps, row.raw_row_json)) ctx.nmcOnOpenWorkOrder = true;
    const ou = cleanFullOwningUnitLabel(row.owning_unit) || watchOwningUnitFromRawJson(row.raw_row_json);
    if (ou && !ctx.owningUnit) ctx.owningUnit = ou;
    const mm = (row.make_model ?? "").trim();
    if (mm && !ctx.makeModel) ctx.makeModel = mm;
    const vn = (row.veh_nomen ?? "").trim();
    if (vn && !ctx.vehNomen) ctx.vehNomen = vn;
    const mg = (row.mgmt_cd ?? "").trim();
    if (mg && !ctx.mgmtCd) ctx.mgmtCd = mg;
    const ni = nceInfoFromSnapshotRawJson(row.raw_row_json);
    if (ni.nce) {
      ctx.nce = true;
      if (ni.nceStatus && !ctx.nceStatus) ctx.nceStatus = ni.nceStatus;
    }
    if (!ctx.utilizationType) {
      const ut = utilizationTypeFromFleetRawJson(row.raw_row_json);
      if (ut) ctx.utilizationType = ut;
    }
  }

  for (const aid of ids) {
    const f = fleetByAsset.get(aid);
    const w = woByAsset.get(aid);
    if (!f && (!w || w.workOrderIdSet.size === 0)) continue;
    const fpNce = f ? nceInfoFromSnapshotRawJson(f.raw_row_json) : { nce: false, nceStatus: "" };
    const nce = fpNce.nce || !!w?.nce;
    const nceStatus = (fpNce.nceStatus || w?.nceStatus || "").trim();
    byAsset.set(aid, {
      workOrderIds: w ? Array.from(w.workOrderIdSet) : [],
      owningUnit:
        (f ? cleanFullOwningUnitLabel(f.owning_unit) || scheduleMxOwningUnitFromRawJson(f.raw_row_json) : "") ||
        historicalUnits.get(aid) ||
        (w?.owningUnit ?? ""),
      makeModel: (f?.make_model ?? "").trim() || (w?.makeModel ?? ""),
      vehNomen: (f?.veh_nomen ?? "").trim() || (w?.vehNomen ?? ""),
      mgmtCd: (f?.mgmt_cd ?? "").trim() || (w?.mgmtCd ?? ""),
      nce,
      nceStatus,
      inMaintenance: w?.inMaintenance ?? false,
      nmcOnOpenWorkOrder: w?.nmcOnOpenWorkOrder ?? false,
      fleetUtilizationType: (() => {
        const fromFleet = f ? utilizationTypeFromFleetRawJson(f.raw_row_json) : "";
        if (fromFleet) return fromFleet;
        return (w?.utilizationType ?? "").trim();
      })(),
    });
  }
  return { eticDateKey, byAsset };
}

function applyEticContextToScheduleMxRow(
  row: ScheduleMxFleetRow,
  ctx: ScheduleMxEticAssetContext | undefined,
  eticDateKey: string | null,
): ScheduleMxFleetRow {
  const woCount = eticDateKey != null ? (ctx?.workOrderIds.length ?? 0) : row.workOrderCount;
  const owningUnit = scheduleMxOwningUnitForAssetId(
    row.assetId,
    cleanOwningUnitCandidate(ctx && ctx.owningUnit ? ctx.owningUnit : row.owningUnit),
  );
  const makeModel = ctx && ctx.makeModel ? ctx.makeModel : row.makeModel;
  const vehNomen = ctx && ctx.vehNomen ? ctx.vehNomen : row.vehNomen;
  const mgmtCd = ctx && ctx.mgmtCd ? ctx.mgmtCd : row.mgmtCd;
  const nce = ctx ? ctx.nce : row.nce;
  const nceStatus = ctx ? ctx.nceStatus : row.nceStatus;
  const inMaint = ctx ? ctx.inMaintenance : false;
  const nmcOpen = ctx ? ctx.nmcOnOpenWorkOrder : false;
  const openWoSample = ctx ? ctx.workOrderIds.slice(0, 8).join(", ") : "";
  const base = row.scheduleMxBucket;
  let effective: ScheduleMxBucket = base;
  let suppressed = false;
  if ((woCount > 0 || inMaint) && (base === "overdue" || base === "due_soon")) {
    effective = "ok";
    suppressed = true;
  }
  const nceCrit = nce && effective === "overdue";
  return {
    ...row,
    makeModel,
    mgmtCd,
    nce,
    nceStatus,
    workOrderCount: woCount,
    owningUnit,
    vehNomen,
    eticSnapshotDateKey: eticDateKey,
    eticOpenWorkOrderIds: openWoSample,
    eticOpenInMaintenance: inMaint,
    eticOpenNmc: nmcOpen,
    scheduleMxPlanEffectiveBucket: effective,
    scheduleMxPlanEffectiveNceCritical: nceCrit,
    scheduleMxNceCritical: nceCrit,
    scheduleMxSuppressedByOpenWo: suppressed,
  };
}

export function enrichScheduleMxRowsWithLatestEtic(
  rows: ScheduleMxFleetRow[],
  eticDateKey: string | null,
  byAsset: Map<string, ScheduleMxEticAssetContext>,
): ScheduleMxFleetRow[] {
  return rows.map((row) => {
    const aid = (row.assetId ?? "").trim();
    const ctx = aid ? byAsset.get(aid) : undefined;
    return applyEticContextToScheduleMxRow(row, ctx, eticDateKey);
  });
}

/** Per-plan priority for roll-up: lower = worse (uses ETIC-adjusted effective bucket). */
function scheduleMxPlanWorstRank(row: ScheduleMxFleetRow): number {
  if (row.scheduleMxPlanEffectiveNceCritical) return 0;
  const b = row.scheduleMxPlanEffectiveBucket ?? row.scheduleMxBucket;
  if (b === "overdue") return 1;
  if (b === "due_soon") return 2;
  if (b === "missing") return 3;
  return 4;
}

function sortScheduleMxRows(out: ScheduleMxFleetRow[]): ScheduleMxFleetRow[] {
  out.sort(function (a, b) {
    const ra = scheduleMxPlanWorstRank(a);
    const rb = scheduleMxPlanWorstRank(b);
    if (ra !== rb) return ra - rb;
    const ac = a.assetId.localeCompare(b.assetId);
    if (ac !== 0) return ac;
    return a.planRowKey.localeCompare(b.planRowKey);
  });
  return out;
}

export function summarizeScheduleMxAssets(rows: ScheduleMxFleetRow[]): ScheduleMxAssetSummaryRow[] {
  const byAsset = new Map<string, ScheduleMxFleetRow[]>();
  for (const row of rows) {
    const aid = (row.assetId ?? "").trim() || "—";
    if (!byAsset.has(aid)) byAsset.set(aid, []);
    byAsset.get(aid)!.push(row);
  }
  const out: ScheduleMxAssetSummaryRow[] = [];
  for (const [assetId, plans] of byAsset) {
    const sorted = sortScheduleMxRows(plans.slice());
    const first = sorted[0];
    if (!first) continue;
    let earliestNext: string | null = null;
    let earliestDue: string | null = null;
    for (const p of sorted) {
      const n = p.elmsNextMaintDateIso;
      if (n && (!earliestNext || n < earliestNext)) earliestNext = n;
      const d = p.scheduleMxDueIso;
      if (d && (!earliestDue || d < earliestDue)) earliestDue = d;
    }
    out.push({
      assetId,
      makeModel: first.makeModel,
      mgmtCd: first.mgmtCd,
      workOrderCount: first.workOrderCount,
      nce: sorted.some((p) => p.nce),
      nceStatus: sorted.find((p) => p.nceStatus)?.nceStatus ?? first.nceStatus,
      owningUnit: first.owningUnit,
      vehNomen: first.vehNomen,
      eticSnapshotDateKey: first.eticSnapshotDateKey,
      eticOpenWorkOrderIds: first.eticOpenWorkOrderIds,
      eticOpenInMaintenance: first.eticOpenInMaintenance,
      eticOpenNmc: first.eticOpenNmc,
      scheduleMxPlanEffectiveBucket: first.scheduleMxPlanEffectiveBucket,
      scheduleMxPlanEffectiveNceCritical: sorted.some((p) => p.scheduleMxPlanEffectiveNceCritical),
      scheduleMxSuppressedByOpenWo: sorted.some((p) => p.scheduleMxSuppressedByOpenWo),
      scheduleMxPlanMissingFromOpenWo: sorted.some((p) => p.scheduleMxPlanMissingFromOpenWo),
      planCount: sorted.length,
      earliestNextMaintDateIso: earliestNext,
      earliestDueIso: earliestDue,
      firstPlanName: first.planName || "",
    });
  }
  return sortScheduleMxRows(out as unknown as ScheduleMxFleetRow[]) as unknown as ScheduleMxAssetSummaryRow[];
}

/**
 * KPI counts by **asset** (vehicle): each asset is classified by its **worst** plan row.
 * Matches sidebar card logic so tiles are not inflated by multiple plans per asset.
 */
/** Wing / unit rollup for commander-style scheduled maintenance compliance (by asset worst plan). */
export type ScheduleMxCommanderUnitRow = {
  unit: string;
  totalVehicles: number;
  notOverdue: number;
  pctNotOverdue: number;
  overdue: number;
  nceOverdue: number;
};

export type ScheduleMxCommanderSummary = {
  wing: {
    totalVehicles: number;
    notOverdue: number;
    pctNotOverdue: number;
    overdue: number;
    nceOverdue: number;
  };
  units: ScheduleMxCommanderUnitRow[];
};

/** Worst rank for an asset across its plan rows (same scale as scheduleMxPlanWorstRank). */
function scheduleMxAssetWorstRank(plans: ScheduleMxFleetRow[]): number {
  let worst = 4;
  for (const p of plans) {
    const r = scheduleMxPlanWorstRank(p);
    if (r < worst) worst = r;
  }
  return worst;
}

/**
 * Wing / commander table: same per-plan / per-asset logic as the Schedule Mx stat tiles
 * ({@link scheduleMxPlanWorstRank} / open-WO triage). If the vehicle has an open **NMC** WO on
 * the latest ETIC, treat as not in the overdue bucket for the wing (in maintenance, not in use).
 */
function scheduleMxAssetWingReportRank(plans: ScheduleMxFleetRow[]): number {
  const wr = scheduleMxAssetWorstRank(plans);
  const inMaintNmc = plans.some((p) => p.eticOpenNmc && p.workOrderCount > 0);
  if (inMaintNmc && wr <= 1) return 4;
  return wr;
}

/**
 * Commander summary: one row per owning unit + wing totals.
 * `overdue` = assets whose worst plan is **non-NCE** overdue; `nceOverdue` = NCE critical (separate, same
 * as {@link computeScheduleMxAssetStats}). Excludes in-shop NMC (see {@link scheduleMxAssetWingReportRank}).
 */
export function computeScheduleMxCommanderSummary(rows: ScheduleMxFleetRow[]): ScheduleMxCommanderSummary {
  const byAssetInUnit = new Map<string, Map<string, ScheduleMxFleetRow[]>>();
  for (const row of rows) {
    const u = scheduleMxOwningUnitForAssetId(row.assetId, row.owningUnit ?? "") || "(Unknown unit)";
    const aid = (row.assetId ?? "").trim() || "—";
    let am = byAssetInUnit.get(u);
    if (!am) {
      am = new Map();
      byAssetInUnit.set(u, am);
    }
    let al = am.get(aid);
    if (!al) {
      al = [];
      am.set(aid, al);
    }
    al.push(row);
  }
  const units: ScheduleMxCommanderUnitRow[] = [];
  let wingTotal = 0;
  let wingNotOd = 0;
  let wingOd = 0;
  let wingNceOd = 0;
  const sortedUnitNames = [...byAssetInUnit.keys()].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  for (const unit of sortedUnitNames) {
    const am = byAssetInUnit.get(unit)!;
    let total = 0;
    let overdue = 0;
    let nceOverdue = 0;
    for (const [, plans] of am) {
      total += 1;
      const wr = scheduleMxAssetWingReportRank(plans);
      if (wr === 0) nceOverdue += 1;
      else if (wr === 1) overdue += 1;
    }
    const notOverdue = total - nceOverdue - overdue;
    const pct = total > 0 ? Math.round((notOverdue / total) * 10000) / 100 : 0;
    units.push({
      unit,
      totalVehicles: total,
      notOverdue,
      pctNotOverdue: pct,
      overdue,
      nceOverdue,
    });
    wingTotal += total;
    wingNotOd += notOverdue;
    wingOd += overdue;
    wingNceOd += nceOverdue;
  }
  const wingPct = wingTotal > 0 ? Math.round((wingNotOd / wingTotal) * 10000) / 100 : 0;
  return {
    wing: {
      totalVehicles: wingTotal,
      notOverdue: wingNotOd,
      pctNotOverdue: wingPct,
      overdue: wingOd,
      nceOverdue: wingNceOd,
    },
    units,
  };
}

export function computeScheduleMxAssetStats(rows: ScheduleMxFleetRow[]): {
  planRows: number;
  distinctAssets: number;
  assets: number;
  nceCritical: number;
  overdue: number;
  dueSoon: number;
  missing: number;
  ok: number;
  /** Distinct assets with at least one plan row where ELMS plan is not on OSWO for open WOs. */
  planNotOnOpenWo: number;
} {
  const byAsset = new Map<string, ScheduleMxFleetRow[]>();
  for (const row of rows) {
    const aid = (row.assetId ?? "").trim() || "—";
    let list = byAsset.get(aid);
    if (!list) {
      list = [];
      byAsset.set(aid, list);
    }
    list.push(row);
  }
  let nceCritical = 0;
  let overdue = 0;
  let dueSoon = 0;
  let missing = 0;
  let ok = 0;
  let planNotOnOpenWo = 0;
  for (const plans of byAsset.values()) {
    const worst = scheduleMxAssetWingReportRank(plans);
    if (worst === 0) nceCritical++;
    else if (worst === 1) overdue++;
    else if (worst === 2) dueSoon++;
    else if (worst === 3) missing++;
    else ok++;
    if (plans.some((p) => p.scheduleMxPlanMissingFromOpenWo)) planNotOnOpenWo++;
  }
  const distinctAssets = byAsset.size;
  return {
    planRows: rows.length,
    distinctAssets,
    assets: distinctAssets,
    nceCritical,
    overdue,
    dueSoon,
    missing,
    ok,
    planNotOnOpenWo,
  };
}

function pickElmsFromRaw(raw: Record<string, string>, needleFragments: string[]): string {
  for (const [k, v] of Object.entries(raw)) {
    const vv = (v ?? "").trim();
    if (!vv) continue;
    const kn = k.toLowerCase().replace(/^fleet\./, "");
    for (const frag of needleFragments) {
      if (kn.includes(frag)) return vv;
    }
  }
  return "";
}

/**
 * Like {@link pickElmsFromRaw} but when several columns match, choose the one whose header
 * matches the **longest** needle fragment (e.g. "current meter reading" over "current meter").
 */
function pickElmsFromRawBestFragment(raw: Record<string, string>, needleFragments: string[]): string {
  if (!needleFragments.length) return "";
  const frags = [...new Set(needleFragments.map((f) => f.toLowerCase().trim()).filter(Boolean))].sort(
    (a, b) => b.length - a.length,
  );
  let bestVal = "";
  let bestScore = -1;
  let bestKey = "";

  for (const [k, v] of Object.entries(raw)) {
    const vv = (v ?? "").trim();
    if (!vv) continue;
    const kn = k.toLowerCase().replace(/^fleet\./, "");
    let score = 0;
    for (const frag of frags) {
      if (kn.includes(frag)) score = Math.max(score, frag.length);
    }
    if (score === 0) continue;
    if (score > bestScore || (score === bestScore && k.length > bestKey.length)) {
      bestScore = score;
      bestVal = vv;
      bestKey = k;
    } else if (score === bestScore && k.length === bestKey.length && k < bestKey) {
      bestVal = vv;
      bestKey = k;
    }
  }
  return bestVal;
}

/** True if the cell looks like a lone reading (digits + optional decimal), not a UOM label. */
function looksLikePureNumberToken(s: string): boolean {
  const t = s.trim().replace(/,/g, "");
  if (!t) return false;
  return /^-?\d+(?:\.\d+)?$/.test(t);
}

function looksLikeAssetIdentifierToken(s: string): boolean {
  const t = s.trim().toUpperCase();
  if (!t) return false;
  return /^AF\d{2}[A-Z]\d{5,9}$/.test(t) || /^[A-Z]\d{3,}[A-Z]{2}\d{4,}$/.test(t) || /^[A-Z]?\d{6,}[A-Z]?$/.test(t);
}

function looksLikeScheduleSummaryText(s: string): boolean {
  const t = s.trim().toLowerCase();
  if (!t) return false;
  if (/\b(overdue|due\s+soon|current)\b/.test(t) && /\b\d{1,2}\s+[a-z]{3}\s+\d{2,4}\b/.test(t)) return true;
  if (/\b\d+[a-z]{2}\b/.test(t) && /\bor\s+\d[\d,]*(?:\.\d+)?\s*(mile|miles|hour|hours|hr|hrs|km)\b/.test(t)) return true;
  if (/\boverdue\b/.test(t) && /\b\d+[a-z]{2}\b/.test(t) && /\b(mile|miles|hour|hours|hr|hrs|km)\s+overdue\b/.test(t)) return true;
  if (/^overdue\b/.test(t) && /\b\d+[a-z]{2}\b/.test(t) && /[,()]/.test(t)) return true;
  return false;
}

function plausibleUtilTypeLabel(raw: string): string {
  const t = preferLongerUtilLabelHalf(raw);
  if (!t || looksLikePureNumberToken(t) || looksLikeAssetIdentifierToken(t) || looksLikeScheduleSummaryText(t)) return "";
  const s = t.toLowerCase();
  if (
    /^(hrs?|hours?|h|eng(\s+hours?)?|engine(\s+hours?)?|mi|miles?|m|odo(meter)?|km|kilometers?|kilometres?)$/i.test(t) ||
    /\b(hour|hours|hr|hrs|eng|engine|mi|mile|miles|odo|odometer|km|kilometer|kilometre)\b/.test(s)
  ) {
    return t;
  }
  return "";
}

/**
 * When a UoM cell looks like a glossary entry such as `"h - hour"` or `"mi / miles"`,
 * pick the longest human-readable half so downstream code does not show both halves.
 * Returns the input trimmed (with collapsed whitespace) when there is no separator.
 */
function preferLongerUtilLabelHalf(raw: string): string {
  const t = raw.replace(/\s+/g, " ").trim();
  if (!t) return "";
  if (!/[-/|]/.test(t)) return t;
  const halves = t
    .split(/\s*[-/|]\s*/)
    .map((x) => x.trim())
    .filter(Boolean);
  if (halves.length < 2) return t;
  let best = halves[0]!;
  for (const h of halves) {
    if (h.length > best.length) best = h;
  }
  return best;
}

/**
 * Canonical, deterministic display label for a workbook utilization-type cell.
 * - Pure numbers (e.g. `"24858.00"`) → `""` so the renderer drops the unit entirely.
 * - Short codes, full words, and glossary cells (`"h - hour"`, `"mi - miles"`) all map to
 *   pluralized labels: `"hours"`, `"miles"`, `"kilometers"`.
 * - Anything else is returned trimmed with whitespace collapsed (no synthetic dashes).
 *
 * Mirrored verbatim by the dashboard `smxUtilUomLabel()` JS helper in {@link src/index.ts}.
 */
export function cleanUtilUomLabel(utRaw: string | null | undefined): string {
  const raw = String(utRaw ?? "").replace(/\s+/g, " ").trim();
  if (!raw) return "";
  const nocomma = raw.replace(/,/g, "");
  if (/^-?\d+(?:\.\d+)?$/.test(nocomma)) return "";
  if (looksLikeAssetIdentifierToken(raw) || looksLikeScheduleSummaryText(raw)) return "";
  const s = raw.toLowerCase();
  const tokens = s
    .split(/\s*[-/|]\s*/)
    .map((t) => t.trim())
    .filter(Boolean);
  for (const t of tokens) {
    if (/^(h|hr|hrs|hour|hours)$/.test(t)) return "hours";
    if (/^(mi|mile|miles|odo|odometer)$/.test(t)) return "miles";
    if (/^(km|kilometer|kilometers|kilometre|kilometres)$/.test(t)) return "kilometers";
  }
  if (/\b(hour|hours|hr|hrs|operating hour|engine hour|eng)\b/.test(s)) return "hours";
  if (/\b(mile|miles|mi|odometer|mph)\b/.test(s)) return "miles";
  if (/\b(km|kilometer|kilometre)/.test(s)) return "kilometers";
  return raw;
}

function parseUtilNumber(s: string): number | null {
  const t = String(s ?? "").replace(/,/g, "");
  const m = t.match(/-?\d+(?:\.\d+)?/);
  if (!m) return null;
  const n = Number.parseFloat(m[0]!);
  return Number.isFinite(n) ? n : null;
}

function looksLikeBareAssetId(s: string): boolean {
  const t = s.trim().toUpperCase();
  return /^AF\d{2}[A-Z]\d{5,9}$/.test(t) || /^[A-Z]?\d{6,}[A-Z]?$/i.test(t);
}

/** Stable primary key for one ELMS plan row within an import. */
export function elmsPlanRowKeyFromRaw(raw: Record<string, string>, assetId: string, rowIndex: number): string {
  let sched = pickElmsFromRaw(raw, ["maintenance schedule id", "maint schedule id"]).trim();
  const aid = assetId.trim();
  if (sched && aid && sched.toUpperCase() === aid.toUpperCase()) sched = "";
  if (sched && looksLikeBareAssetId(sched) && !sched.includes(" ") && !/MINOT|DF-|LRS/i.test(sched)) {
    sched = "";
  }
  if (sched) return sched;
  const pid = pickElmsFromRaw(raw, ["plan id"]).trim();
  const pname = pickElmsFromRaw(raw, ["plan name"]).trim();
  if (pid && pname) return assetId + "|" + pid + "|" + normalizeHeaderKey(pname);
  if (pid) return assetId + "|" + pid + "|r" + String(rowIndex);
  return assetId + "|r" + String(rowIndex);
}

const DUE_SOON_DAYS_ELMS = 30;

/** Max remaining **meter** distance for "due soon" (miles, km, or unknown odometer-style). */
export const SCHEDULE_MX_DUE_SOON_METER_MILES = 1500;
/** Max remaining **hours** for "due soon" on hour-meter assets. */
export const SCHEDULE_MX_DUE_SOON_METER_HOURS = 50;

/**
 * How close the next utilization target must be (remaining units) to count as meter "due soon".
 * Fleet P&A in D1 is the preferred source of hour vs mile; see {@link utilizationTypeFromFleetRawJson}.
 */
export function scheduleMxMeterDueSoonMaxRemaining(elmsUtilType: string): number {
  const t = (elmsUtilType || "").toLowerCase().replace(/\s+/g, " ").trim();
  if (/\bhr|hour|eng\b|operating hour|engine hour|meter type:\s*hour/.test(t)) {
    return SCHEDULE_MX_DUE_SOON_METER_HOURS;
  }
  if (/\bkm\b|kilometer|kilomet/.test(t)) {
    return SCHEDULE_MX_DUE_SOON_METER_MILES;
  }
  // Miles, odometer, or unknown — treat as miles (matches dashboard default label).
  return SCHEDULE_MX_DUE_SOON_METER_MILES;
}

function scheduleMxUtilMeterIsDueSoon(
  elmsUtilType: string,
  scheduleMxOverdueUtil: boolean,
  scheduleMxUtilRemaining: number | null,
  elmsNextUtilQty: number | null,
): boolean {
  if (scheduleMxOverdueUtil) return false;
  if (scheduleMxUtilRemaining == null || scheduleMxUtilRemaining <= 0) return false;
  if (elmsNextUtilQty == null || elmsNextUtilQty <= 0) return false;
  return scheduleMxUtilRemaining <= scheduleMxMeterDueSoonMaxRemaining(elmsUtilType);
}

/**
 * Header fragments for scoring — real workbooks use "U/M", "Track", "SMR UoM", etc.
 * (Fleet P&A + WO Inquiry `raw_row_json` share the same normalized key pattern.)
 */
const UTIL_TYPE_HEADER_SYNONYMS: Record<"utilType", string[]> = {
  utilType: [
    "utilization type",
    "util type",
    "utilization",
    "util uom",
    "utilization uom",
    "track by",
    "track util",
    "track uom",
    "track um",
    "unit of measure",
    "uom",
    "u/m",
    "u m",
    "um",
    "hrs/mi",
    "mi/hrs",
    "hours/miles",
    "miles/hours",
    "hrs / mi",
    "mi / hrs",
    "odometer type",
    "meter uom",
    "service meter uom",
    "smr uom",
    "smr",
    "eng hour",
    "engine hour",
    "engine hours",
    "vehicle utilization",
    "pm uom",
    "sched uom",
    "maintenance uom",
    "utilization unit",
    "reading type",
    "miles or hours",
    "hour or mile",
    "hour/mile",
    "mile/hour",
    "odo or hours",
  ],
};

/**
 * Read utilization type (hours vs miles) from a D1 `raw_row_json` blob (Fleet P&A or Work Order line).
 * Uses substring pick, then `scoreHeaderMatch` so odd column names still match.
 */
export function utilizationTypeFromFleetRawJson(rawRowJson: string | null | undefined): string {
  if (!rawRowJson || !String(rawRowJson).trim()) return "";
  let raw: Record<string, string> = {};
  try {
    raw = JSON.parse(rawRowJson) as Record<string, string>;
  } catch {
    return "";
  }
  const t0 = pickElmsFromRaw(raw, [
    "utilization type",
    "util type",
    "meter type",
    "uom",
    "track by",
    "service meter uom",
    "vehicle utilization",
  ]);
  const direct = plausibleUtilTypeLabel(t0);
  if (direct) return direct;

  let bestScore = 0;
  let bestVal = "";
  for (const [k, v] of Object.entries(raw)) {
    const vv = (v ?? "").trim();
    if (!vv) continue;
    const header = k
      .toLowerCase()
      .replace(/^fleet\./, "")
      .replace(/^wo\./, "");
    const m = scoreHeaderMatch(header, UTIL_TYPE_HEADER_SYNONYMS);
    if (m && m.score > bestScore) {
      bestScore = m.score;
      bestVal = vv;
    }
  }
  const best = plausibleUtilTypeLabel(bestVal);
  if (best) return best;

  for (const [k, v] of Object.entries(raw)) {
    const vv = (v ?? "").trim();
    if (!vv) continue;
    const kn = k
      .toLowerCase()
      .replace(/^fleet\./, "")
      .replace(/^wo\./, "");
    if (!/(util|uom|track|meter|smr|sched|odo|hour|mile|eng|read)/.test(kn)) continue;
    if (
      /^(hrs?|hours?|h|eng(\s+hours?)?|engine(\s+hours?)?|mi|miles?|m|odo(meter)?|km)$/i.test(vv) ||
      /\b(hour|hr|eng|engine|mi|mile|odo|miles|odometer)\b/i.test(vv)
    ) {
      const label = plausibleUtilTypeLabel(vv);
      if (label) return label;
    }
  }
  return "";
}

/**
 * Re-run ELMS schedule classification after merging Fleet (D1) utilization type on top of
 * the ELMS plan row. Keeps one code path: {@link analyzeElmsScheduleMxFromRaw}.
 */
function reanalyzeScheduleMxRowWithMergedUtilType(
  row: ScheduleMxFleetRow,
  dateKey: string,
  mergedUtilType: string,
): ScheduleMxFleetRow {
  const syn: Record<string, string> = {};
  if (row.elmsLastMaintDateIso) {
    syn["last maintenance"] = row.elmsLastMaintDateIso;
  }
  if (row.elmsNextMaintDateIso) {
    syn["next maintenance"] = row.elmsNextMaintDateIso;
  }
  if (row.elmsLastUtilQty != null) {
    syn["last utilization"] = String(row.elmsLastUtilQty);
  }
  if (row.elmsNextUtilQty != null) {
    syn["next utilization"] = String(row.elmsNextUtilQty);
  }
  if (row.elmsCurrentMeter != null) {
    syn["current meter reading"] = String(row.elmsCurrentMeter);
  }
  syn["utilization type"] = mergedUtilType;
  const smx = analyzeElmsScheduleMxFromRaw(syn, dateKey);
  const nceCrit = row.nce && smx.scheduleMxBucket === "overdue";
  return {
    ...row,
    ...smx,
    elmsUtilType: mergedUtilType,
    scheduleMxNceCritical: nceCrit,
    scheduleMxPlanEffectiveBucket: smx.scheduleMxBucket,
    scheduleMxPlanEffectiveNceCritical: nceCrit,
    scheduleMxSuppressedByOpenWo: false,
  };
}

/**
 * For each plan row, if the latest Fleet P&A snapshot has a non-empty utilization type for the
 * asset, use it (authoritative) and recompute status buckets so meter "due soon" uses hour vs
 * mile thresholds consistently.
 */
function normScheduleMxUtilType(s: string): string {
  return (s || "").replace(/\s+/g, " ").trim().toLowerCase();
}

export function applyScheduleMxFleetUtilizationTypeFromD1(
  rows: ScheduleMxFleetRow[],
  byAsset: Map<string, ScheduleMxEticAssetContext>,
  dateKey: string,
): ScheduleMxFleetRow[] {
  return rows.map((row) => {
    const aid = (row.assetId ?? "").trim();
    const u = aid ? byAsset.get(aid)?.fleetUtilizationType : undefined;
    if (!u) return row;
    const merged = u.replace(/\s+/g, " ").trim().toLowerCase();
    if (!merged) return row;
    if (normScheduleMxUtilType(merged) === normScheduleMxUtilType(row.elmsUtilType)) return row;
    return reanalyzeScheduleMxRowWithMergedUtilType(row, dateKey, merged);
  });
}

/**
 * Merge ELMS date/util signals with legacy Fleet (P&A) schedule fields when present in raw JSON.
 */
export function analyzeElmsScheduleMxFromRaw(
  raw: Record<string, string>,
  asOfDateKey: string,
): {
  scheduleMxStatus: string;
  scheduleMxDueIso: string | null;
  scheduleMxDaysUntil: number | null;
  scheduleMxOverdueByDays: number | null;
  scheduleMxBucket: ScheduleMxBucket;
  scheduleMxNeedsEntry: boolean;
  elmsLastMaintDateIso: string | null;
  elmsNextMaintDateIso: string | null;
  elmsLastUtilQty: number | null;
  elmsNextUtilQty: number | null;
  elmsCurrentMeter: number | null;
  elmsUtilType: string;
  scheduleMxOverdueUtil: boolean;
  scheduleMxUtilRemaining: number | null;
} {
  const lastMaintText = pickElmsFromRawBestFragment(raw, [
    "last maintenance",
    "last maint dt",
    "last maint",
  ]);
  const nextMaintText = pickElmsFromRawBestFragment(raw, [
    "next maintenance",
    "next maint date",
    "next due",
    "next maint",
  ]);
  const lastUtilText = pickElmsFromRawBestFragment(raw, ["last utilization", "last util"]);
  const nextUtilText = pickElmsFromRawBestFragment(raw, ["next utilization", "next util"]);
  const meterText = pickElmsFromRawBestFragment(raw, [
    "current meter reading",
    "current meter",
    "meter reading",
    "current reading",
    "curr meter",
  ]);
  const elmsUtilType = utilizationTypeFromFleetRawJson(JSON.stringify(raw))
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();

  let elmsLastMaintDateIso = parseEticDate(lastMaintText);
  let elmsNextMaintDateIso = parseEticDate(nextMaintText);
  const elmsLastUtilQty = parseUtilNumber(lastUtilText);
  const elmsNextUtilQty = parseUtilNumber(nextUtilText);
  const elmsCurrentMeter = parseUtilNumber(meterText);

  let dateOverdue = false;
  let dateOverdueByDays: number | null = null;
  let daysUntil: number | null = null;
  if (elmsNextMaintDateIso) {
    daysUntil = calendarDaysBetween(asOfDateKey, elmsNextMaintDateIso);
    if (daysUntil < 0) {
      dateOverdue = true;
      dateOverdueByDays = -daysUntil;
    }
  }

  let scheduleMxOverdueUtil = false;
  let scheduleMxUtilRemaining: number | null = null;
  if (elmsNextUtilQty != null && elmsCurrentMeter != null) {
    scheduleMxUtilRemaining = elmsNextUtilQty - elmsCurrentMeter;
    if (elmsCurrentMeter >= elmsNextUtilQty) scheduleMxOverdueUtil = true;
  }

  const legacy = analyzeScheduleMxFromRaw(raw, asOfDateKey);
  const hasElmsSignal =
    !!elmsNextMaintDateIso ||
    (elmsNextUtilQty != null && elmsCurrentMeter != null) ||
    !!lastMaintText ||
    !!nextUtilText ||
    !!lastUtilText ||
    !!nextMaintText ||
    !!meterText;

  let bucket: ScheduleMxBucket;
  let scheduleMxOverdueByDays: number | null = legacy.scheduleMxOverdueByDays;
  let scheduleMxDaysUntil: number | null = legacy.scheduleMxDaysUntil;
  let scheduleMxDueIso: string | null = legacy.scheduleMxDueIso;
  let scheduleMxStatus = legacy.scheduleMxStatus;
  let needsEntry = legacy.scheduleMxNeedsEntry;

  if (hasElmsSignal) {
    /** Due if **either** next maint date is past (calendar) **or** meter is at/past next util (OR). Meter before target does not cancel calendar overdue. */
    const overdue = dateOverdue || scheduleMxOverdueUtil;
    const dateDueSoon = !dateOverdue && elmsNextMaintDateIso != null && daysUntil != null && daysUntil >= 0 && daysUntil <= DUE_SOON_DAYS_ELMS;
    const utilDueSoon = scheduleMxUtilMeterIsDueSoon(
      elmsUtilType,
      scheduleMxOverdueUtil,
      scheduleMxUtilRemaining,
      elmsNextUtilQty,
    );
    if (overdue) {
      bucket = "overdue";
      scheduleMxOverdueByDays = dateOverdueByDays ?? (scheduleMxOverdueUtil ? 0 : null);
      scheduleMxDueIso = elmsNextMaintDateIso ?? legacy.scheduleMxDueIso;
      scheduleMxDaysUntil = daysUntil ?? legacy.scheduleMxDaysUntil;
      scheduleMxStatus = scheduleMxStatus || (dateOverdue ? "Past next maint date" : "Past next util qty");
    } else if (dateDueSoon || utilDueSoon) {
      bucket = "due_soon";
      scheduleMxDueIso = elmsNextMaintDateIso ?? legacy.scheduleMxDueIso;
      scheduleMxDaysUntil = daysUntil ?? legacy.scheduleMxDaysUntil;
      scheduleMxStatus = scheduleMxStatus || "Due soon";
    } else if (elmsNextMaintDateIso || elmsNextUtilQty != null) {
      bucket = "ok";
      scheduleMxDueIso = elmsNextMaintDateIso ?? legacy.scheduleMxDueIso;
      scheduleMxDaysUntil = daysUntil ?? legacy.scheduleMxDaysUntil;
      if (!scheduleMxStatus) {
        if (elmsNextMaintDateIso) {
          scheduleMxStatus = "Current";
        } else if (elmsNextUtilQty != null) {
          scheduleMxStatus =
            elmsCurrentMeter != null
              ? "Current (meter before next utilization target — no calendar date on this plan)"
              : "Utilization target in ELMS — current reading not in this row (no calendar date)";
        }
      }
    } else {
      bucket = "missing";
      needsEntry = true;
    }
  } else {
    bucket = legacy.scheduleMxBucket;
    scheduleMxOverdueByDays = legacy.scheduleMxOverdueByDays;
    scheduleMxDaysUntil = legacy.scheduleMxDaysUntil;
    scheduleMxDueIso = legacy.scheduleMxDueIso;
    scheduleMxStatus = legacy.scheduleMxStatus;
    needsEntry = legacy.scheduleMxNeedsEntry;
  }

  return {
    scheduleMxStatus,
    scheduleMxDueIso,
    scheduleMxDaysUntil,
    scheduleMxOverdueByDays,
    scheduleMxBucket: bucket,
    scheduleMxNeedsEntry: needsEntry,
    elmsLastMaintDateIso,
    elmsNextMaintDateIso,
    elmsLastUtilQty,
    elmsNextUtilQty,
    elmsCurrentMeter,
    elmsUtilType,
    scheduleMxOverdueUtil,
    scheduleMxUtilRemaining,
  };
}

function buildScheduleMxRowsFromFleetSheet(
  rawByAsset: Map<string, Record<string, string>>,
  typedByAsset: Map<string, FleetRecord>,
  woCounts: Map<string, number>,
  dateKey: string,
): ScheduleMxFleetRow[] {
  const out: ScheduleMxFleetRow[] = [];
  for (const [assetId, merged] of rawByAsset) {
    const typed = typedByAsset.get(assetId);
    const nceStatus = pickRawValue(merged, [
      "fleet.nce vehicle listing.status",
      "fleet.nce vehicle listing status",
      "fleet.nce status",
      "fleet.nce",
    ]);
    const nce = !!nceStatus;
    const smx = analyzeElmsScheduleMxFromRaw(merged, dateKey);
    const scheduleMxNceCritical = nce && smx.scheduleMxBucket === "overdue";
    const makeModel =
      (typed?.makeModel ?? "").trim() ||
      pickRawValue(merged, ["fleet.make/model", "fleet.make model", "make model", "fleet.item desc", "item desc"]);
    const mgmtCd =
      (typed?.mgmtCd ?? "").trim() ||
      pickRawValue(merged, ["fleet.mgmt cd", "fleet.mgmt code", "mgmt cd"]);
    const planName = pickElmsFromRaw(merged, ["plan name"]);
    const planId = pickElmsFromRaw(merged, ["plan id"]);
    out.push({
      assetId,
      planRowKey: assetId,
      planId,
      planName,
      planDesc: pickElmsFromRaw(merged, ["plan desc"]),
      maintenanceScheduleId: pickElmsFromRaw(merged, ["maintenance schedule id", "maint schedule id"]),
      itemDesc: pickElmsFromRaw(merged, ["item desc"]),
      location: pickElmsFromRaw(merged, ["location"]),
      makeModel,
      mgmtCd,
      workOrderCount: woCounts.get(assetId) ?? 0,
      nce,
      nceStatus,
      scheduleMxNceCritical,
      ...smx,
      owningUnit: "",
      vehNomen: "",
      eticSnapshotDateKey: null,
      eticOpenWorkOrderIds: "",
      eticOpenInMaintenance: false,
      eticOpenNmc: false,
      scheduleMxPlanEffectiveBucket: smx.scheduleMxBucket,
      scheduleMxPlanEffectiveNceCritical: scheduleMxNceCritical,
      scheduleMxSuppressedByOpenWo: false,
      scheduleMxPlanMissingFromOpenWo: false,
    });
  }
  return sortScheduleMxRows(out);
}

function buildScheduleMxRowsFromPlanRows(
  rows: Array<{ planRowKey: string; assetId: string; raw: Record<string, string> }>,
  woCounts: Map<string, number>,
  dateKey: string,
): ScheduleMxFleetRow[] {
  const out: ScheduleMxFleetRow[] = [];
  for (const pr of rows) {
    const assetId = pr.assetId;
    const merged = pr.raw;
    const nceStatus = pickRawValue(merged, [
      "fleet.nce vehicle listing.status",
      "fleet.nce vehicle listing status",
      "fleet.nce status",
      "fleet.nce",
    ]);
    const nce = !!nceStatus;
    const smx = analyzeElmsScheduleMxFromRaw(merged, dateKey);
    const scheduleMxNceCritical = nce && smx.scheduleMxBucket === "overdue";
    const makeModel =
      pickRawValue(merged, ["fleet.make/model", "fleet.make model", "make model"]) ||
      pickElmsFromRaw(merged, ["item desc"]);
    const mgmtCd = pickRawValue(merged, ["fleet.mgmt cd", "fleet.mgmt code", "mgmt cd"]);
    out.push({
      assetId,
      planRowKey: pr.planRowKey,
      planId: pickElmsFromRaw(merged, ["plan id"]),
      planName: pickElmsFromRaw(merged, ["plan name"]),
      planDesc: pickElmsFromRaw(merged, ["plan desc"]),
      maintenanceScheduleId: pickElmsFromRaw(merged, ["maintenance schedule id", "maint schedule id"]),
      itemDesc: pickElmsFromRaw(merged, ["item desc"]),
      location: pickElmsFromRaw(merged, ["location"]),
      makeModel,
      mgmtCd,
      workOrderCount: woCounts.get(assetId) ?? 0,
      nce,
      nceStatus,
      scheduleMxNceCritical,
      ...smx,
      owningUnit: "",
      vehNomen: "",
      eticSnapshotDateKey: null,
      eticOpenWorkOrderIds: "",
      eticOpenInMaintenance: false,
      eticOpenNmc: false,
      scheduleMxPlanEffectiveBucket: smx.scheduleMxBucket,
      scheduleMxPlanEffectiveNceCritical: scheduleMxNceCritical,
      scheduleMxSuppressedByOpenWo: false,
      scheduleMxPlanMissingFromOpenWo: false,
    });
  }
  return out;
}

/** True when mail was addressed to prevmx@ (Schedule Mx / ELMS extract ingest). */
export function isPrevmxScheduleMxInbox(toHeader: string): boolean {
  const raw = toHeader.replace(/[<>]/g, " ").toLowerCase();
  return /\bprevmx@/.test(raw);
}

/** True when mail was addressed to oswo@ (open sub work order / work-plan extract ingest). */
export function isOswoSubWorkOrderInbox(toHeader: string): boolean {
  const raw = toHeader.replace(/[<>]/g, " ").toLowerCase();
  return /\boswo@/.test(raw);
}

function parseCsvSegment(seg: string): string {
  let t = seg.trim();
  if (t.length >= 2 && t.startsWith('"') && t.endsWith('"')) {
    t = t.slice(1, -1).replace(/""/g, '"');
  }
  return t.trim();
}

/** Split one CSV line into fields (handles quoted commas). */
function parseCsvLine(line: string): string[] {
  const out: string[] = [];
  let cur = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i]!;
    if (inQuotes) {
      if (c === '"') {
        if (line[i + 1] === '"') {
          cur += '"';
          i++;
        } else inQuotes = false;
      } else cur += c;
    } else if (c === '"') inQuotes = true;
    else if (c === ",") {
      out.push(parseCsvSegment(cur));
      cur = "";
    } else cur += c;
  }
  out.push(parseCsvSegment(cur));
  return out;
}

/**
 * Full-file CSV parse: record breaks are newlines **outside** quoted fields.
 * Excel exports often embed CRLF inside quoted cells; splitting the file on \\n loses rows.
 */
export function parseCsvTextToRowArrays(csvText: string): string[][] {
  const text = csvText.replace(/^\uFEFF/, "");
  const rows: string[][] = [];
  let row: string[] = [];
  let cur = "";
  let inQuotes = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i]!;
    if (inQuotes) {
      if (c === '"') {
        if (text[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        cur += c;
      }
      continue;
    }
    if (c === '"') {
      inQuotes = true;
      continue;
    }
    if (c === ",") {
      row.push(parseCsvSegment(cur));
      cur = "";
      continue;
    }
    if (c === "\r" || c === "\n") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      row.push(parseCsvSegment(cur));
      cur = "";
      if (row.some((cell) => (cell ?? "").trim().length > 0)) rows.push(row);
      row = [];
      continue;
    }
    cur += c;
  }
  row.push(parseCsvSegment(cur));
  if (row.some((cell) => (cell ?? "").trim().length > 0)) rows.push(row);
  return rows;
}

function findAssetColumnIndex(headers: string[]): number {
  const scored: { i: number; score: number }[] = [];
  for (let i = 0; i < headers.length; i++) {
    const n = normalizeHeaderKey(headers[i] ?? "");
    if (!n) continue;
    let score = 0;
    if (n.includes("asset id") || n === "assetid" || n.endsWith("asset_id") || /^asset\s*#?$/.test(n)) score = 100;
    else if (n.includes("vehicle id") || n.includes("veh id")) score = 95;
    else if (n.includes("equipment id") || n.includes("equip id")) score = 90;
    else if (/\basset\b/.test(n) && (n.includes("id") || n.includes("#") || n.includes("number") || n.includes("no"))) score = 85;
    else if (n.includes("af inventory") && (n.includes("id") || n.includes("#"))) score = 80;
    else if (n.includes("inventory") && n.includes("asset")) score = 75;
    if (score > 0) scored.push({ i, score });
  }
  if (!scored.length) return -1;
  scored.sort((a, b) => b.score - a.score || a.i - b.i);
  return scored[0]!.i;
}

export type ScheduleMxPlanParseRow = { planRowKey: string; assetId: string; raw: Record<string, string> };

function scoreElmsRowForDedupe(r: ScheduleMxPlanParseRow): number {
  let s = 0;
  const sched = pickElmsFromRaw(r.raw, ["maintenance schedule id", "maint schedule id"]).trim();
  if (sched && sched.toUpperCase() !== r.assetId.toUpperCase()) {
    s += 15;
    if (/MINOT|DF-|LRS/i.test(sched)) s += 25;
    if (sched.length > 20) s += 5;
  }
  if (looksLikeBareAssetId(sched)) s -= 40;
  s += Math.min(Object.keys(r.raw).length, 40);
  return s;
}

/** Same asset + plan id + plan name: keep the richer row (real DF-… schedule id vs mistaken asset id in that column). */
function collapseDuplicateElmsPlans(rows: ScheduleMxPlanParseRow[]): ScheduleMxPlanParseRow[] {
  const byLogical = new Map<string, ScheduleMxPlanParseRow>();
  const orphans: ScheduleMxPlanParseRow[] = [];
  for (const r of rows) {
    const pid = pickElmsFromRaw(r.raw, ["plan id"]).trim();
    const pname = pickElmsFromRaw(r.raw, ["plan name"]).trim();
    if (!pid && !pname) {
      orphans.push(r);
      continue;
    }
    const key = [r.assetId.trim().toUpperCase(), normalizeHeaderKey(pid), normalizeHeaderKey(pname)].join("\x1e");
    const existing = byLogical.get(key);
    if (!existing || scoreElmsRowForDedupe(r) > scoreElmsRowForDedupe(existing)) {
      byLogical.set(key, r);
    }
  }
  const merged = [...byLogical.values(), ...orphans];
  return merged.map((r, idx) => ({
    ...r,
    planRowKey: elmsPlanRowKeyFromRaw(r.raw, r.assetId, idx),
  }));
}

function buildPlanRowsFromTable(headers: string[], dataRows: string[][]): ScheduleMxPlanParseRow[] {
  const assetIdx = findAssetColumnIndex(headers);
  if (assetIdx < 0) {
    const preview = headers
      .filter((h) => (h ?? "").trim())
      .slice(0, 20)
      .join(" | ");
    throw new Error(
      "prevmx: no asset-id column matched (expected headers like Asset Id, Vehicle Id, etc.). First headers: " +
        (preview || "(none)"),
    );
  }
  const headerFleet = headers.map((h) => `fleet.${normalizeHeaderKey(h)}`);
  const out: ScheduleMxPlanParseRow[] = [];
  let rowIndex = 0;
  for (const cells of dataRows) {
    if (cells.length <= assetIdx) continue;
    const aid = (cells[assetIdx] ?? "").trim();
    if (!aid) continue;
    const raw: Record<string, string> = {};
    for (let i = 0; i < headers.length; i++) {
      const v = (cells[i] ?? "").trim();
      if (!v) continue;
      raw[headerFleet[i] ?? `fleet.col${i}`] = v;
    }
    const planRowKey = elmsPlanRowKeyFromRaw(raw, aid, rowIndex);
    rowIndex += 1;
    out.push({ planRowKey, assetId: aid, raw });
  }
  return out;
}

function dedupePlanRowKeys(rows: ScheduleMxPlanParseRow[]): ScheduleMxPlanParseRow[] {
  const counts = new Map<string, number>();
  return rows.map((r) => {
    const base = r.planRowKey;
    const n = counts.get(base) ?? 0;
    counts.set(base, n + 1);
    if (n === 0) return r;
    return { ...r, planRowKey: base + "#" + String(n) };
  });
}

/** Parse ELMS / Schedule Mx CSV: one entry per plan row (many per asset). */
export function parseScheduleMxCsvToPlanRows(csvText: string): ScheduleMxPlanParseRow[] {
  const table = parseCsvTextToRowArrays(csvText);
  if (table.length < 2) return [];
  const headers = table[0]!.map((h) => h.trim());
  const dataRows = table.slice(1);
  return dedupePlanRowKeys(collapseDuplicateElmsPlans(buildPlanRowsFromTable(headers, dataRows)));
}

/** @deprecated for tests; use parseScheduleMxCsvToPlanRows — last plan per asset only. */
export function parseScheduleMxCsvToRawByAsset(csvText: string): Map<string, Record<string, string>> {
  const m = new Map<string, Record<string, string>>();
  for (const row of parseScheduleMxCsvToPlanRows(csvText)) {
    m.set(row.assetId, row.raw);
  }
  return m;
}

async function parseScheduleMxXlsxToPlanRows(bytes: ArrayBuffer): Promise<ScheduleMxPlanParseRow[]> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  const sheet = wb.worksheets[0];
  if (!sheet) return [];
  const headerRow = sheet.getRow(1);
  const colCount = Math.max(headerRow.cellCount, sheet.columnCount ?? 0, 1);
  const headers: string[] = [];
  for (let c = 1; c <= colCount; c++) {
    const v = headerRow.getCell(c).value;
    headers.push(v == null ? "" : String(v).trim());
  }
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  const dataRows: string[][] = [];
  const last = sheet.rowCount || 1;
  for (let r = 2; r <= last; r++) {
    const row = sheet.getRow(r);
    const cells: string[] = [];
    let any = false;
    for (let c = 1; c <= headers.length; c++) {
      const v = row.getCell(c).value;
      const t = v == null ? "" : String(v).trim();
      if (t) any = true;
      cells.push(t);
    }
    if (any) dataRows.push(cells);
  }
  return dedupePlanRowKeys(collapseDuplicateElmsPlans(buildPlanRowsFromTable(headers, dataRows)));
}

/**
 * Store Schedule Mx / ELMS extract (CSV or XLSX) keyed by snapshot_date_key for historical Schedule Mx.
 */
export async function ingestScheduleMxExtractFromAttachment(
  env: { ETIC_SNAPSHOTS: D1Database },
  opts: {
    bytes: ArrayBuffer;
    fileName: string;
    dateKey: string;
    receivedAtIso: string;
    from: string;
    to: string;
  },
): Promise<{ rowCount: number; planRows: number; dateKey: string }> {
  const lower = opts.fileName.toLowerCase();
  let planRows: ScheduleMxPlanParseRow[];
  if (lower.endsWith(".csv")) {
    const text = new TextDecoder("utf-8", { fatal: false }).decode(new Uint8Array(opts.bytes));
    planRows = parseScheduleMxCsvToPlanRows(text);
  } else if (lower.endsWith(".xlsx")) {
    planRows = await parseScheduleMxXlsxToPlanRows(opts.bytes);
  } else {
    throw new Error("prevmx: attachment must be .csv or .xlsx");
  }
  if (planRows.length === 0) {
    throw new Error("prevmx: no data rows with asset ids found");
  }

  await env.ETIC_SNAPSHOTS.prepare(`DELETE FROM schedule_mx_plan_snapshot WHERE snapshot_date_key = ?`)
    .bind(opts.dateKey)
    .run();

  const stmt = env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO schedule_mx_plan_snapshot (
       snapshot_date_key, plan_row_key, asset_id, raw_row_json, source_filename, received_at_iso
     ) VALUES (?,?,?,?,?,?)
     ON CONFLICT(snapshot_date_key, plan_row_key) DO UPDATE SET
       asset_id = excluded.asset_id,
       raw_row_json = excluded.raw_row_json,
       source_filename = excluded.source_filename,
       received_at_iso = excluded.received_at_iso`,
  );
  const BATCH = 50;
  for (let i = 0; i < planRows.length; i += BATCH) {
    const chunk = planRows.slice(i, i + BATCH);
    await env.ETIC_SNAPSHOTS.batch(
      chunk.map((row) =>
        stmt.bind(
          opts.dateKey,
          row.planRowKey,
          row.assetId,
          JSON.stringify(row.raw),
          opts.fileName,
          opts.receivedAtIso,
        ),
      ),
    );
  }
  const assetSet = new Set(planRows.map((r) => r.assetId));
  console.log(
    JSON.stringify({
      level: "info",
      message: "schedule_mx_prevmx_ingested",
      dateKey: opts.dateKey,
      planRows: planRows.length,
      distinctAssets: assetSet.size,
      fileName: opts.fileName,
      from: opts.from,
      to: opts.to,
    }),
  );
  return { rowCount: assetSet.size, planRows: planRows.length, dateKey: opts.dateKey };
}

export type OswoParseRow = {
  rowKey: string;
  parentWorkOrderId: string;
  subWorkOrderId: string;
  raw: Record<string, string>;
};

export type OpenSubWorkOrderRow = {
  rowKey: string;
  parentWorkOrderId: string;
  subWorkOrderId: string;
  /** Sub work order state (e.g. from Sub Work Order State Cd). */
  subWorkOrderStateCd: string;
  /** Requested service / item desc / work order description (primary narrative). */
  requestedService: string;
  /** Work plan type code column when present. */
  workPlanTypeCd: string;
  /** Best-effort one-line label: requested service, else type cd, else other plan columns. */
  workPlanLabel: string;
  raw: Record<string, string>;
};

function normOswoWoId(s: string): string {
  return s.replace(/\s+/g, " ").trim();
}

/** ELMS export: skip rows still in the request/open queue; everything else is kept. */
const OSWO_EXCLUDED_STATE_NORMALIZED = "rqst-open";

function findSubWorkOrderColumnIndexForOswo(headers: string[]): number {
  for (let i = 0; i < headers.length; i++) {
    if (normalizeHeaderKey(headers[i] ?? "") === "sub work order id") return i;
  }
  for (let i = 0; i < headers.length; i++) {
    const n = normalizeHeaderKey(headers[i] ?? "");
    if (!n) continue;
    if (n.includes("sub") && (n.includes("work") || n.includes("wo") || n.includes("order"))) return i;
    if (n === "swo" || n === "swos" || n.includes("sub wo") || n.includes("subwo")) return i;
  }
  return -1;
}

function findParentWorkOrderColumnIndexForOswo(headers: string[], subIdx: number): number {
  for (let i = 0; i < headers.length; i++) {
    if (i === subIdx) continue;
    if (normalizeHeaderKey(headers[i] ?? "") === "work order id") return i;
  }
  const scored: { i: number; score: number }[] = [];
  for (let i = 0; i < headers.length; i++) {
    if (i === subIdx) continue;
    const n = normalizeHeaderKey(headers[i] ?? "");
    if (!n) continue;
    if (n.includes("sub") && (n.includes("work") || n.includes("wo"))) continue;
    let score = 0;
    if (n.includes("parent") && n.includes("work")) score = 100;
    else if (n.includes("open") && n.includes("work")) score = 95;
    else if (n.includes("work order") && n.includes("id")) score = 88;
    else if (n === "wo" || n === "wo id" || n === "workorderid" || n === "work order") score = 85;
    else if (n.includes("work order") && !n.includes("plan")) score = 72;
    else if (n.includes("work") && n.includes("order") && !n.includes("plan")) score = 65;
    if (score > 0) scored.push({ i, score });
  }
  if (!scored.length) return -1;
  scored.sort((a, b) => b.score - a.score || a.i - b.i);
  return scored[0]!.i;
}

function pickOswoSubWorkOrderState(raw: Record<string, string>): string {
  return pickRawValue(raw, [
    "oswo.sub work order state cd",
    "oswo.sub work order state",
    "sub work order state cd",
  ]);
}

function isOswoSubWorkOrderStateExcluded(stateText: string): boolean {
  const t = stateText.replace(/\s+/g, " ").trim().toLowerCase();
  return t === OSWO_EXCLUDED_STATE_NORMALIZED;
}

/** Work plan / maintenance type code only (e.g. REPL-Replace, TYPE-A). */
function pickOswoWorkPlanTypeCd(raw: Record<string, string>): string {
  return pickRawValue(raw, [
    "oswo.work plan type cd",
    "work plan type cd",
  ]);
}

/** Primary narrative line: requested service, item / WO description, etc. */
function pickOswoRequestedService(raw: Record<string, string>): string {
  return pickRawValue(raw, [
    "oswo.requested service",
    "requested service",
    "oswo.item desc",
    "item desc",
    "oswo.work order desc",
    "work order desc",
    "oswo.work order reason",
    "work order reason",
    "oswo.maintenance plan",
    "maintenance plan",
  ]);
}

/** One-line summary for legacy callers: requested service, else type cd, else other plan columns. */
function pickOswoWorkPlanLabel(raw: Record<string, string>): string {
  const svc = pickOswoRequestedService(raw);
  if (svc) return svc;
  const typeCd = pickOswoWorkPlanTypeCd(raw);
  if (typeCd) return typeCd;
  return pickRawValue(raw, [
    "oswo.work plan",
    "oswo.workplan",
    "oswo.plan",
    "oswo.task",
    "work plan",
    "workplan",
    "plan name",
    "plan id",
    "task",
    "description",
  ]);
}

function buildOswoRowsFromTable(headers: string[], dataRows: string[][]): OswoParseRow[] {
  const subIdx = findSubWorkOrderColumnIndexForOswo(headers);
  const parentIdx = findParentWorkOrderColumnIndexForOswo(headers, subIdx);
  if (parentIdx < 0) {
    const preview = headers
      .filter((h) => (h ?? "").trim())
      .slice(0, 24)
      .join(" | ");
    throw new Error(
      "oswo: no parent work order column matched (expected Open work order, Work order id, WO, etc.). Headers: " +
        (preview || "(none)"),
    );
  }
  const headerPref = headers.map((h) => `oswo.${normalizeHeaderKey(h)}`);
  const out: OswoParseRow[] = [];
  let rowIndex = 0;
  for (const cells of dataRows) {
    if (cells.length <= parentIdx) continue;
    const parentWo = normOswoWoId(cells[parentIdx] ?? "");
    if (!parentWo) continue;
    const subWo =
      subIdx >= 0 && cells.length > subIdx ? normOswoWoId(cells[subIdx] ?? "") : "";
    const raw: Record<string, string> = {};
    for (let i = 0; i < headers.length; i++) {
      const v = (cells[i] ?? "").trim();
      if (!v) continue;
      raw[headerPref[i] ?? `oswo.col${i}`] = v;
    }
    if (isOswoSubWorkOrderStateExcluded(pickOswoSubWorkOrderState(raw))) continue;
    const baseKey = normalizeHeaderKey(parentWo) + "|" + normalizeHeaderKey(subWo) + "|" + String(rowIndex);
    rowIndex += 1;
    out.push({ rowKey: baseKey, parentWorkOrderId: parentWo, subWorkOrderId: subWo, raw });
  }
  return dedupeOswoRowKeys(out);
}

function dedupeOswoRowKeys(rows: OswoParseRow[]): OswoParseRow[] {
  const counts = new Map<string, number>();
  return rows.map((r) => {
    const base = r.rowKey;
    const n = counts.get(base) ?? 0;
    counts.set(base, n + 1);
    if (n === 0) return r;
    return { ...r, rowKey: base + "#" + String(n) };
  });
}

/** Parse open sub-WO CSV / XLSX export: one row per line; parent WO column required. */
export function parseOswoCsvToRows(csvText: string): OswoParseRow[] {
  const table = parseCsvTextToRowArrays(csvText);
  if (table.length < 2) return [];
  const headers = table[0]!.map((h) => h.trim());
  const dataRows = table.slice(1);
  return buildOswoRowsFromTable(headers, dataRows);
}

async function parseOswoXlsxToRows(bytes: ArrayBuffer): Promise<OswoParseRow[]> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(bytes);
  const sheet = wb.worksheets[0];
  if (!sheet) return [];
  const headerRow = sheet.getRow(1);
  const colCount = Math.max(headerRow.cellCount, sheet.columnCount ?? 0, 1);
  const headers: string[] = [];
  for (let c = 1; c <= colCount; c++) {
    const v = headerRow.getCell(c).value;
    headers.push(v == null ? "" : String(v).trim());
  }
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  const dataRows: string[][] = [];
  const last = sheet.rowCount || 1;
  for (let r = 2; r <= last; r++) {
    const row = sheet.getRow(r);
    const cells: string[] = [];
    let any = false;
    for (let c = 1; c <= headers.length; c++) {
      const v = row.getCell(c).value;
      const t = v == null ? "" : String(v).trim();
      if (t) any = true;
      cells.push(t);
    }
    if (any) dataRows.push(cells);
  }
  return buildOswoRowsFromTable(headers, dataRows);
}

/**
 * Store open sub-WO extract (CSV or XLSX) from oswo@ email, keyed by snapshot_date_key.
 */
export async function ingestOswoExtractFromAttachment(
  env: { ETIC_SNAPSHOTS: D1Database },
  opts: {
    bytes: ArrayBuffer;
    fileName: string;
    dateKey: string;
    receivedAtIso: string;
    from: string;
    to: string;
  },
): Promise<{ rowCount: number; dateKey: string }> {
  const lower = opts.fileName.toLowerCase();
  let rows: OswoParseRow[];
  if (lower.endsWith(".csv")) {
    const text = new TextDecoder("utf-8", { fatal: false }).decode(new Uint8Array(opts.bytes));
    rows = parseOswoCsvToRows(text);
  } else if (lower.endsWith(".xlsx")) {
    rows = await parseOswoXlsxToRows(opts.bytes);
  } else {
    throw new Error("oswo: attachment must be .csv or .xlsx");
  }
  if (rows.length === 0) {
    await env.ETIC_SNAPSHOTS.prepare(`DELETE FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key = ?`)
      .bind(opts.dateKey)
      .run();
    console.log(
      JSON.stringify({
        level: "warn",
        message: "oswo_sub_wo_ingest_empty",
        dateKey: opts.dateKey,
        fileName: opts.fileName,
        note: "No rows after parse/state filter (e.g. all Sub Work Order State Cd = RQST-Open or no parent WO ids).",
      }),
    );
    return { rowCount: 0, dateKey: opts.dateKey };
  }

  await env.ETIC_SNAPSHOTS.prepare(`DELETE FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key = ?`)
    .bind(opts.dateKey)
    .run();

  const stmt = env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO oswo_sub_work_order_snapshot (
       snapshot_date_key, row_key, parent_work_order_id, sub_work_order_id, raw_row_json, source_filename, received_at_iso
     ) VALUES (?,?,?,?,?,?,?)
     ON CONFLICT(snapshot_date_key, row_key) DO UPDATE SET
       parent_work_order_id = excluded.parent_work_order_id,
       sub_work_order_id = excluded.sub_work_order_id,
       raw_row_json = excluded.raw_row_json,
       source_filename = excluded.source_filename,
       received_at_iso = excluded.received_at_iso`,
  );
  const BATCH = 50;
  for (let i = 0; i < rows.length; i += BATCH) {
    const chunk = rows.slice(i, i + BATCH);
    await env.ETIC_SNAPSHOTS.batch(
      chunk.map((row) =>
        stmt.bind(
          opts.dateKey,
          row.rowKey,
          row.parentWorkOrderId,
          row.subWorkOrderId,
          JSON.stringify(row.raw),
          opts.fileName,
          opts.receivedAtIso,
        ),
      ),
    );
  }
  const parentSet = new Set(rows.map((r) => r.parentWorkOrderId));

  // Going-forward sub-WO change timeline: diff against the previous OSWO snapshot
  // (no historical seeding). Writes rows into `work_order_changelog` keyed to the
  // parent WO so the WO change timeline can surface "sub-WO added / removed /
  // state changed" events alongside ETIC field changes.
  let subWoChangelogEntries = 0;
  try {
    subWoChangelogEntries = await writeOswoSubWorkOrderChangelogDiffs(
      env,
      opts.dateKey,
      opts.receivedAtIso,
    );
  } catch (e) {
    console.error(
      JSON.stringify({
        level: "warn",
        message: "oswo_sub_wo_changelog_diff_failed",
        dateKey: opts.dateKey,
        error: e instanceof Error ? e.message : String(e),
      }),
    );
  }

  console.log(
    JSON.stringify({
      level: "info",
      message: "oswo_sub_wo_ingested",
      dateKey: opts.dateKey,
      rows: rows.length,
      distinctParentWos: parentSet.size,
      changelogEntries: subWoChangelogEntries,
      fileName: opts.fileName,
      from: opts.from,
      to: opts.to,
    }),
  );
  return { rowCount: rows.length, dateKey: opts.dateKey };
}

/**
 * Diff the current OSWO snapshot against the previous one and append change rows
 * to `work_order_changelog`, scoped to the parent work order. Idempotent: any
 * existing `sub_wo_*` rows for the same `snapshot_date_key` are wiped first so
 * repeated ingest of the same OSWO date doesn't duplicate.
 *
 * Field naming honors the `(work_order_id, snapshot_date_key, field)` UNIQUE
 * constraint by suffixing the field with the sub-WO's stable identity:
 *   - `sub_wo_added:<id>`
 *   - `sub_wo_removed:<id>`
 *   - `sub_wo_state:<id>`
 *
 * `<id>` is the Sub Work Order Id when present, otherwise the work-plan label,
 * otherwise the per-snapshot `row_key`. Old/new values carry JSON
 * `{ state, requestedService, workPlanTypeCd }` (legacy ingests may still have
 * `{ state, plan }` where `plan` was the merged label). Returns the number of
 * changelog rows written.
 */
async function writeOswoSubWorkOrderChangelogDiffs(
  env: { ETIC_SNAPSHOTS: D1Database },
  currentDateKey: string,
  receivedAtIso: string,
): Promise<number> {
  const prev = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT MAX(snapshot_date_key) AS k FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key < ?`,
  )
    .bind(currentDateKey)
    .first<{ k: string | null }>();
  const prevKey = (prev?.k ?? "").trim();

  // Always clear any prior sub_wo_* entries for this date so re-ingest is a
  // clean replace. If there's no previous snapshot we still wipe (in case a
  // user deleted the prev one) and exit — there's no baseline to diff against.
  await env.ETIC_SNAPSHOTS.prepare(
    `DELETE FROM work_order_changelog WHERE snapshot_date_key = ? AND field LIKE 'sub_wo_%'`,
  )
    .bind(currentDateKey)
    .run();
  if (!prevKey) return 0;

  const [curR, prvR] = await Promise.all([
    env.ETIC_SNAPSHOTS.prepare(
      `SELECT row_key, parent_work_order_id, sub_work_order_id, raw_row_json
       FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key = ?`,
    )
      .bind(currentDateKey)
      .all<{ row_key: string; parent_work_order_id: string; sub_work_order_id: string; raw_row_json: string }>(),
    env.ETIC_SNAPSHOTS.prepare(
      `SELECT row_key, parent_work_order_id, sub_work_order_id, raw_row_json
       FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key = ?`,
    )
      .bind(prevKey)
      .all<{ row_key: string; parent_work_order_id: string; sub_work_order_id: string; raw_row_json: string }>(),
  ]);

  type SubInfo = { state: string; requestedService: string; workPlanTypeCd: string };
  type ParentMap = Map<string, Map<string, SubInfo>>;
  const parentCasing = new Map<string, string>();
  function group(
    rows: { row_key: string; parent_work_order_id: string; sub_work_order_id: string; raw_row_json: string }[],
  ): ParentMap {
    const m: ParentMap = new Map();
    for (const r of rows) {
      const parent = (r.parent_work_order_id ?? "").trim();
      if (!parent) continue;
      const lower = parent.toLowerCase();
      if (!parentCasing.has(lower)) parentCasing.set(lower, parent);
      let raw: Record<string, string> = {};
      try {
        raw = JSON.parse(r.raw_row_json || "{}") as Record<string, string>;
      } catch {
        raw = {};
      }
      const state = pickOswoSubWorkOrderState(raw);
      const requestedService = pickOswoRequestedService(raw);
      const workPlanTypeCd = pickOswoWorkPlanTypeCd(raw);
      const subId = (r.sub_work_order_id ?? "").trim();
      const idKey = subId || requestedService || workPlanTypeCd || ("row:" + r.row_key);
      if (!m.has(lower)) m.set(lower, new Map());
      const inner = m.get(lower)!;
      if (!inner.has(idKey)) inner.set(idKey, { state, requestedService, workPlanTypeCd });
    }
    return m;
  }
  const cur = group(curR.results ?? []);
  const prv = group(prvR.results ?? []);

  const insert = env.ETIC_SNAPSHOTS.prepare(
    `INSERT OR REPLACE INTO work_order_changelog
       (work_order_id, snapshot_date_key, changed_at_iso, field, old_value, new_value)
     VALUES (?, ?, ?, ?, ?, ?)`,
  );
  const stmts: D1PreparedStatement[] = [];
  const allParents = new Set<string>([...cur.keys(), ...prv.keys()]);
  for (const lower of allParents) {
    const parent = parentCasing.get(lower) || lower;
    const cmap = cur.get(lower) ?? new Map<string, SubInfo>();
    const pmap = prv.get(lower) ?? new Map<string, SubInfo>();
    const allSubs = new Set<string>([...cmap.keys(), ...pmap.keys()]);
    for (const subKey of allSubs) {
      const c = cmap.get(subKey);
      const p = pmap.get(subKey);
      const safeKey = subKey.slice(0, 120);
      if (c && !p) {
        stmts.push(
          insert.bind(
            parent,
            currentDateKey,
            receivedAtIso,
            "sub_wo_added:" + safeKey,
            "",
            JSON.stringify({
              state: c.state,
              requestedService: c.requestedService,
              workPlanTypeCd: c.workPlanTypeCd,
            }),
          ),
        );
      } else if (!c && p) {
        stmts.push(
          insert.bind(
            parent,
            currentDateKey,
            receivedAtIso,
            "sub_wo_removed:" + safeKey,
            JSON.stringify({
              state: p.state,
              requestedService: p.requestedService,
              workPlanTypeCd: p.workPlanTypeCd,
            }),
            "",
          ),
        );
      } else if (c && p && c.state !== p.state) {
        stmts.push(
          insert.bind(
            parent,
            currentDateKey,
            receivedAtIso,
            "sub_wo_state:" + safeKey,
            JSON.stringify({
              state: p.state,
              requestedService: p.requestedService,
              workPlanTypeCd: p.workPlanTypeCd,
            }),
            JSON.stringify({
              state: c.state,
              requestedService: c.requestedService,
              workPlanTypeCd: c.workPlanTypeCd,
            }),
          ),
        );
      }
    }
  }
  if (!stmts.length) return 0;
  const BATCH = 50;
  for (let i = 0; i < stmts.length; i += BATCH) {
    await env.ETIC_SNAPSHOTS.batch(stmts.slice(i, i + BATCH));
  }
  return stmts.length;
}

async function resolveOswoSnapshotDateKeyForAsOf(
  env: { ETIC_SNAPSHOTS: D1Database },
  asOfDateKey: string,
): Promise<string | null> {
  const ex = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT 1 AS o FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key = ? LIMIT 1`,
  )
    .bind(asOfDateKey)
    .first<{ o: number }>();
  if (ex) return asOfDateKey;
  const before = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT MAX(snapshot_date_key) AS k FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key <= ?`,
  )
    .bind(asOfDateKey)
    .first<{ k: string | null }>();
  const k1 = (before?.k ?? "").trim();
  if (k1) return k1;
  const any = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT MAX(snapshot_date_key) AS k FROM oswo_sub_work_order_snapshot`,
  ).first<{ k: string | null }>();
  const k2 = (any?.k ?? "").trim();
  return k2 || null;
}

/** Sub-WO / work-plan lines for a parent work order from the best-matching OSWO import for this as-of date. */
export async function getOpenSubWorkOrdersForWorkOrder(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
  asOfDateKey: string,
): Promise<{ snapshotDateKey: string | null; rows: OpenSubWorkOrderRow[] }> {
  const sk = await resolveOswoSnapshotDateKeyForAsOf(env, asOfDateKey);
  if (!sk) return { snapshotDateKey: null, rows: [] };
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT row_key, parent_work_order_id, sub_work_order_id, raw_row_json
     FROM oswo_sub_work_order_snapshot
     WHERE snapshot_date_key = ? AND UPPER(TRIM(parent_work_order_id)) = UPPER(TRIM(?))
     ORDER BY row_key ASC`,
  )
    .bind(sk, workOrderId)
    .all<{
      row_key: string;
      parent_work_order_id: string;
      sub_work_order_id: string;
      raw_row_json: string;
    }>();
  const rows: OpenSubWorkOrderRow[] = [];
  for (const row of r.results ?? []) {
    let raw: Record<string, string> = {};
    try {
      raw = JSON.parse(row.raw_row_json || "{}") as Record<string, string>;
    } catch {
      raw = {};
    }
    rows.push({
      rowKey: row.row_key,
      parentWorkOrderId: row.parent_work_order_id,
      subWorkOrderId: (row.sub_work_order_id ?? "").trim(),
      subWorkOrderStateCd: pickOswoSubWorkOrderState(raw),
      requestedService: pickOswoRequestedService(raw),
      workPlanTypeCd: pickOswoWorkPlanTypeCd(raw),
      workPlanLabel: pickOswoWorkPlanLabel(raw),
      raw,
    });
  }
  return { snapshotDateKey: sk, rows };
}

function normScheduleMxPlanIdForCompare(s: string): string {
  return (s ?? "").replace(/\s+/g, " ").trim().toLowerCase();
}

type OswoParentAgg = { planKeys: Set<string>; rowCount: number };

/** All OSWO sub lines for one import, keyed by lowercased parent work order id. */
export async function loadOswoParentAggregatesForSnapshot(
  env: { ETIC_SNAPSHOTS: D1Database },
  snapshotKey: string,
): Promise<Map<string, OswoParentAgg>> {
  const byLower = new Map<string, OswoParentAgg>();
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT parent_work_order_id, raw_row_json FROM oswo_sub_work_order_snapshot WHERE snapshot_date_key = ?`,
  )
    .bind(snapshotKey)
    .all<{ parent_work_order_id: string; raw_row_json: string }>();
  for (const row of r.results ?? []) {
    accumulateOswoSnapshotRowIntoParentAgg(byLower, row);
  }
  return byLower;
}

function accumulateOswoSnapshotRowIntoParentAgg(
  byLower: Map<string, OswoParentAgg>,
  row: { parent_work_order_id: string; raw_row_json: string },
): void {
  const p = (row.parent_work_order_id ?? "").trim();
  if (!p) return;
  const kl = p.toLowerCase();
  if (!byLower.has(kl)) {
    byLower.set(kl, { planKeys: new Set(), rowCount: 0 });
  }
  const agg = byLower.get(kl)!;
  agg.rowCount += 1;
  let raw: Record<string, string> = {};
  try {
    raw = JSON.parse(row.raw_row_json || "{}") as Record<string, string>;
  } catch {
    return;
  }
  const pl = normScheduleMxPlanIdForCompare(
    pickRawValue(raw, ["oswo.plan id", "oswo.planid", "oswo.plan  id", "oswo.plan#"]),
  );
  if (pl) agg.planKeys.add(pl);
}

/**
 * Same aggregates as {@link loadOswoParentAggregatesForSnapshot} but only for the given
 * parent work order ids. One D1 read for the import date then filter in memory — many batched
 * `IN (…90)` round-trips were dominating wall time when hundreds of open parents appear on
 * the latest ETIC book.
 */
export async function loadOswoParentAggregatesForParentIds(
  env: { ETIC_SNAPSHOTS: D1Database },
  snapshotKey: string,
  parentIds: string[],
): Promise<Map<string, OswoParentAgg>> {
  const byLower = new Map<string, OswoParentAgg>();
  const parentSet = new Set(parentIds.map((p) => (p ?? "").trim().toLowerCase()).filter(Boolean));
  if (!parentSet.size) return byLower;
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT parent_work_order_id, raw_row_json FROM oswo_sub_work_order_snapshot
     WHERE snapshot_date_key = ?`,
  )
    .bind(snapshotKey)
    .all<{ parent_work_order_id: string; raw_row_json: string }>();
  for (const row of r.results ?? []) {
    const p = (row.parent_work_order_id ?? "").trim();
    if (!p) continue;
    if (!parentSet.has(p.toLowerCase())) continue;
    accumulateOswoSnapshotRowIntoParentAgg(byLower, row);
  }
  return byLower;
}

/** Apply precomputed OSWO plan-key aggregates (see {@link loadOswoParentAggregatesForParentIds}). */
export function applyScheduleMxOswoPlanGapsWithAgg(
  rows: ScheduleMxFleetRow[],
  byAsset: Map<string, ScheduleMxEticAssetContext>,
  agg: Map<string, OswoParentAgg>,
): ScheduleMxFleetRow[] {
  return rows.map((row) => {
    const aid = (row.assetId ?? "").trim();
    const ctx = aid ? byAsset.get(aid) : undefined;
    const planKey = normScheduleMxPlanIdForCompare(row.planId);
    if (!ctx || !ctx.workOrderIds.length || !planKey) {
      return { ...row, scheduleMxPlanMissingFromOpenWo: false };
    }
    const union = new Set<string>();
    let totalSubRows = 0;
    for (const wid of ctx.workOrderIds) {
      const a = agg.get(wid.toLowerCase().trim());
      if (a) {
        totalSubRows += a.rowCount;
        a.planKeys.forEach((k) => union.add(k));
      }
    }
    const missing = totalSubRows === 0 ? true : !union.has(planKey);
    return { ...row, scheduleMxPlanMissingFromOpenWo: missing };
  });
}

/**
 * For each plan row: if the asset has open WOs on the ETIC book and the ELMS Plan Id
 * is not found on any OSWO sub line for those parent work orders, set
 * `scheduleMxPlanMissingFromOpenWo` (requires a matching OSWO import for `eticDateKey`).
 */
export async function applyScheduleMxOswoPlanGaps(
  env: { ETIC_SNAPSHOTS: D1Database },
  rows: ScheduleMxFleetRow[],
  byAsset: Map<string, ScheduleMxEticAssetContext>,
  eticDateKey: string | null,
): Promise<ScheduleMxFleetRow[]> {
  if (!rows.length) return rows;
  if (!eticDateKey) {
    return rows.map((r) => ({ ...r, scheduleMxPlanMissingFromOpenWo: false }));
  }
  const oswoKey = await resolveOswoSnapshotDateKeyForAsOf(env, eticDateKey);
  if (!oswoKey) {
    return rows.map((r) => ({ ...r, scheduleMxPlanMissingFromOpenWo: false }));
  }
  const parentIds = collectDistinctOpenWorkOrderIdsForOswo(byAsset);
  const agg =
    parentIds.length > 0
      ? await loadOswoParentAggregatesForParentIds(env, oswoKey, parentIds)
      : new Map<string, OswoParentAgg>();
  return applyScheduleMxOswoPlanGapsWithAgg(rows, byAsset, agg);
}

async function loadScheduleMxPlanRowsForDate(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
  assetId?: string,
): Promise<ScheduleMxPlanParseRow[]> {
  const aidFilter = (assetId ?? "").trim();
  const stmt = aidFilter
    ? env.ETIC_SNAPSHOTS.prepare(
        `SELECT plan_row_key, asset_id, raw_row_json
         FROM schedule_mx_plan_snapshot
         WHERE snapshot_date_key = ? AND UPPER(TRIM(asset_id)) = UPPER(TRIM(?))
         ORDER BY plan_row_key ASC`,
      ).bind(dateKey, aidFilter)
    : env.ETIC_SNAPSHOTS.prepare(
        `SELECT plan_row_key, asset_id, raw_row_json
         FROM schedule_mx_plan_snapshot
         WHERE snapshot_date_key = ?
         ORDER BY asset_id ASC, plan_row_key ASC`,
      ).bind(dateKey);
  const r = await stmt
    .all<{ plan_row_key: string; asset_id: string; raw_row_json: string }>();
  const out: ScheduleMxPlanParseRow[] = [];
  for (const row of r.results ?? []) {
    const planRowKey = (row.plan_row_key ?? "").trim();
    const aid = (row.asset_id ?? "").trim();
    if (!planRowKey || !aid) continue;
    let raw: Record<string, string> = {};
    try {
      raw = JSON.parse(row.raw_row_json || "{}") as Record<string, string>;
    } catch {
      raw = {};
    }
    out.push({ planRowKey, assetId: aid, raw });
  }
  return out;
}

/** Latest `snapshot_date_key` in schedule_mx_plan_snapshot (prevmx imports), or null. */
export async function getLatestScheduleMxExtractDateKey(env: { ETIC_SNAPSHOTS: D1Database }): Promise<string | null> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT MAX(snapshot_date_key) AS k FROM schedule_mx_plan_snapshot`,
  ).first<{ k: string | null }>();
  const k = r?.k?.trim() ?? "";
  return k || null;
}

/** Distinct import dates (newest first) for Schedule Mx history picker. */
export async function listScheduleMxExtractDateKeysDesc(env: { ETIC_SNAPSHOTS: D1Database }): Promise<string[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT DISTINCT snapshot_date_key AS k FROM schedule_mx_plan_snapshot ORDER BY k DESC`,
  ).all<{ k: string }>();
  return (r.results ?? []).map((row) => (row.k ?? "").trim()).filter(Boolean);
}

/**
 * Schedule Mx tab: **only** `schedule_mx_plan_snapshot` rows (prevmx@ CSV/XLSX), one row per maintenance plan.
 * Open WO counts on the same calendar date are joined from `work_order_snapshot` when present (optional context only).
 *
 * @param opts.includeOswoGaps When false, skips OSWO D1 reads; `scheduleMxPlanMissingFromOpenWo` is always false
 *   (use `GET /api/schedule-mx?gaps=0` for a faster load when the badge is not needed).
 */
export async function getScheduleMxFleetForDate(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
  opts?: { includeOswoGaps?: boolean; assetId?: string },
): Promise<ScheduleMxFleetRow[]> {
  const includeOswoGaps = opts?.includeOswoGaps !== false;
  const assetFilter = (opts?.assetId ?? "").trim();
  const [planRows, woCounts, eticKeyForContext] = await Promise.all([
    loadScheduleMxPlanRowsForDate(env, dateKey, assetFilter),
    loadWoCountsPerAsset(env, dateKey),
    getLatestEticSnapshotDateKey(env),
  ]);
  if (planRows.length === 0) return [];
  const rows = buildScheduleMxRowsFromPlanRows(planRows, woCounts, dateKey);
  const assetIds = [...new Set(rows.map((r) => (r.assetId ?? "").trim()).filter(Boolean))];
  const { eticDateKey, byAsset } = await loadScheduleMxEticContextByAsset(env, assetIds, eticKeyForContext);

  let oswoAggPromise: Promise<Map<string, OswoParentAgg>> = Promise.resolve(new Map<string, OswoParentAgg>());
  if (includeOswoGaps && eticDateKey) {
    const parentIds = collectDistinctOpenWorkOrderIdsForOswo(byAsset);
    if (parentIds.length > 0) {
      oswoAggPromise = (async () => {
        const oswoKey = await resolveOswoSnapshotDateKeyForAsOf(env, eticDateKey);
        if (!oswoKey) return new Map<string, OswoParentAgg>();
        return loadOswoParentAggregatesForParentIds(env, oswoKey, parentIds);
      })();
    }
  }

  const withFleetU = applyScheduleMxFleetUtilizationTypeFromD1(rows, byAsset, dateKey);
  const enriched = enrichScheduleMxRowsWithLatestEtic(withFleetU, eticDateKey, byAsset);
  const agg = await oswoAggPromise;
  const withGaps = includeOswoGaps
    ? applyScheduleMxOswoPlanGapsWithAgg(enriched, byAsset, agg)
    : enriched.map((r) => ({ ...r, scheduleMxPlanMissingFromOpenWo: false }));
  return sortScheduleMxRows(withGaps);
}

async function getEarliestSnapshotDate(env: { ETIC_SNAPSHOTS: D1Database }): Promise<string> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT MIN(snapshot_date_key) AS k FROM work_order_snapshot`,
  ).first<{ k: string | null }>();
  return r?.k ?? "";
}

async function getFirstSeenDates(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderIds?: string[],
): Promise<Map<string, string>> {
  const out = new Map<string, string>();
  if (workOrderIds && workOrderIds.length > 0) {
    const batchSize = 90;
    for (let i = 0; i < workOrderIds.length; i += batchSize) {
      const chunk = workOrderIds.slice(i, i + batchSize);
      const placeholders = chunk.map(() => "?").join(",");
      const r = await env.ETIC_SNAPSHOTS.prepare(
        `SELECT work_order_id, MIN(snapshot_date_key) AS first_seen
         FROM work_order_snapshot
         WHERE work_order_id IN (${placeholders})
         GROUP BY work_order_id`,
      )
        .bind(...chunk)
        .all<{ work_order_id: string; first_seen: string }>();
      for (const row of r.results ?? []) out.set(row.work_order_id, row.first_seen);
    }
  } else {
    const r = await env.ETIC_SNAPSHOTS.prepare(
      `SELECT work_order_id, MIN(snapshot_date_key) AS first_seen
       FROM work_order_snapshot
       GROUP BY work_order_id`,
    ).all<{ work_order_id: string; first_seen: string }>();
    for (const row of r.results ?? []) out.set(row.work_order_id, row.first_seen);
  }
  return out;
}

async function getFirstSeenDate(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
): Promise<string> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT MIN(snapshot_date_key) AS first_seen
     FROM work_order_snapshot WHERE work_order_id = ?`,
  )
    .bind(workOrderId)
    .first<{ first_seen: string | null }>();
  return r?.first_seen ?? "";
}

type MelSnapRecallRow = {
  mel_key: string;
  unit: string;
  mgmt_code_name: string;
  fmc_count: number;
  nmc_count: number;
  mel_required: number;
  mel_status: string;
};

function normMgmtRecall(s: string): string {
  return s.replace(/\s+/g, " ").trim().toUpperCase();
}

/** True if MEL calculator auth mgmt text matches fleet/WO mgmt cd (e.g. B216). */
export function melMgmtCodesMatch(mgmtCodeName: string, assetMgmtCd: string): boolean {
  const a = normMgmtRecall(assetMgmtCd);
  const b = normMgmtRecall(mgmtCodeName);
  if (!a || !b) return false;
  if (a === b) return true;
  if (b.includes(a) || a.includes(b)) return true;
  const tokenRe = /\b([A-Z]{1,3}\d{2,6})\b/g;
  const tokensA = new Set<string>();
  let m: RegExpExecArray | null;
  const reA = new RegExp(tokenRe);
  while ((m = reA.exec(a)) !== null) tokensA.add(m[1]);
  for (const t of tokensA) {
    if (t.length >= 3 && b.includes(t)) return true;
  }
  const tokensB = new Set<string>();
  const reB = new RegExp(tokenRe);
  while ((m = reB.exec(b)) !== null) tokensB.add(m[1]);
  for (const t of tokensB) {
    if (t.length >= 3 && a.includes(t)) return true;
  }
  return false;
}

function melStatusIsAbove(status: string): boolean {
  return (status || "").toLowerCase().includes("above");
}

/**
 * If this WO is **above** MEL tier and a **different** MEL line's authorization mgmt code
 * matches the asset mgmt cd, both lines are **above** in the book, and the source MEL has
 * spare FMC cushion, surface a recall opportunity hint.
 */
export function computeMelRecallHintForRow(
  melRows: MelSnapRecallRow[],
  row: WatchRow,
): MelRecallHint | null {
  if (!melRows.length) return null;
  if (row.melTier !== "above") return null;
  const assetMgmt = (row.mgmtCd || "").trim();
  if (!assetMgmt) return null;
  const sourceKey = (row.melKey || "").trim();
  if (!sourceKey) return null;

  const byKey = new Map<string, MelSnapRecallRow>();
  for (const r of melRows) {
    if (r.mel_key) byKey.set(r.mel_key.trim(), r);
  }
  const source = byKey.get(sourceKey);
  if (!source || !melStatusIsAbove(source.mel_status)) return null;
  const reqS = source.mel_required ?? 0;
  const fmcS = source.fmc_count ?? 0;
  // Cushion: recalling an NMC asset off this MEL should not push a borderline line to at/below.
  if (fmcS < reqS + 2) return null;

  let best: MelRecallHint | null = null;
  for (const dest of melRows) {
    const dk = (dest.mel_key || "").trim();
    if (!dk || dk === sourceKey) continue;
    if (!melMgmtCodesMatch(dest.mgmt_code_name || "", assetMgmt)) continue;
    if (!melStatusIsAbove(dest.mel_status)) continue;
    const reqD = dest.mel_required ?? 0;
    const fmcD = dest.fmc_count ?? 0;
    if (fmcD < reqD + 1) continue;

    const otherNmc = Math.max(0, (source.nmc_count ?? 0) - 1);
    const hint: MelRecallHint = {
      donorMelKey: source.mel_key,
      donorUnit: source.unit ?? "",
      donorMgmtCodeName: source.mgmt_code_name ?? "",
      supporterMelKey: dest.mel_key,
      supporterUnit: dest.unit ?? "",
      supporterMgmtCodeName: dest.mgmt_code_name ?? "",
      otherNmcOnDonorMel: otherNmc,
      donorSurplusAfterRecall: fmcS - reqS,
      supporterSurplusAfterRecall: fmcD - reqD,
    };
    if (!best || hint.supporterSurplusAfterRecall > best.supporterSurplusAfterRecall) best = hint;
  }
  return best;
}

async function loadMelSnapshotRecallRows(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
): Promise<MelSnapRecallRow[]> {
  if (!dateKey) return [];
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT mel_key, unit, mgmt_code_name, fmc_count, nmc_count, mel_required, mel_status
     FROM mel_snapshot WHERE snapshot_date_key = ?`,
  )
    .bind(dateKey)
    .all<MelSnapRecallRow>();
  return r.results ?? [];
}

/** Attaches melRecallHint to each row (same-date MEL snapshot). */
export async function attachMelRecallHints(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
  rows: WatchRow[],
): Promise<void> {
  if (!rows.length || !dateKey) return;
  const melRows = await loadMelSnapshotRecallRows(env, dateKey);
  if (!melRows.length) return;
  for (const row of rows) {
    row.melRecallHint = computeMelRecallHintForRow(melRows, row);
  }
}

/** One work order’s latest state; staleness vs asOfDateKey. Returns null if not in index. */
export async function getWatchRowById(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
  asOfDateKey: string,
): Promise<WatchRow | null> {
  const row = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, asset_id, mel_tier, parts_status, etic_raw, etic_date, remarks,
            last_remark_change_date, etic_push_count, cumulative_etic_slip_days, first_etic_date, last_etic_date,
            last_snapshot_date, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
     FROM work_order_state WHERE work_order_id = ?`,
  )
    .bind(workOrderId)
    .first<WatchReadRow>();
  if (row) {
    const [firstSeen, earliest, intervals] = await Promise.all([
      getFirstSeenDate(env, workOrderId),
      getEarliestSnapshotDate(env),
      getStalenessThresholds(env).then(resolveStaleness),
    ]);
    return rowToWatchRow(row, asOfDateKey, { firstSeenDate: firstSeen, earliestSnapshot: earliest, intervals });
  }
  // WO closed / dropped from the live workbook — still show last ingested row from history.
  const snap = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, asset_id, mel_tier, parts_status, etic_raw, etic_date, remarks,
            last_remark_change_date, etic_push_count, cumulative_etic_slip_days, first_etic_date, last_etic_date,
            snapshot_date_key AS last_snapshot_date, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
       FROM work_order_snapshot
      WHERE work_order_id = ?
      ORDER BY snapshot_date_key DESC
      LIMIT 1`,
  )
    .bind(workOrderId)
    .first<WatchReadRow>();
  if (!snap) return null;
  const [firstSeen, earliest, intervals] = await Promise.all([
    getFirstSeenDate(env, workOrderId),
    getEarliestSnapshotDate(env),
    getStalenessThresholds(env).then(resolveStaleness),
  ]);
  return rowToWatchRow(snap, asOfDateKey, { firstSeenDate: firstSeen, earliestSnapshot: earliest, intervals });
}

/** Latest state per WO; remark staleness computed vs asOfDateKey (report date). */
export async function getWatchRowsLatest(env: { ETIC_SNAPSHOTS: D1Database }, asOfDateKey: string): Promise<WatchRow[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, asset_id, mel_tier, parts_status, etic_raw, etic_date, remarks,
            last_remark_change_date, etic_push_count, cumulative_etic_slip_days, first_etic_date, last_etic_date,
            last_snapshot_date, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
     FROM work_order_state
     ORDER BY work_order_id`,
  ).all<WatchReadRow>();

  const [firstSeenMap, earliest, intervals] = await Promise.all([
    getFirstSeenDates(env),
    getEarliestSnapshotDate(env),
    getStalenessThresholds(env).then(resolveStaleness),
  ]);
  const out: WatchRow[] = [];
  for (const row of r.results ?? []) {
    out.push(
      rowToWatchRow(row, asOfDateKey, {
        firstSeenDate: firstSeenMap.get(row.work_order_id) ?? "",
        earliestSnapshot: earliest,
        intervals,
      }),
    );
  }
  return out;
}

/**
 * All WOs that were present in the given snapshot date (the file the user is viewing).
 * Scales to years of daily files — indexed on snapshot_date_key.
 */
export async function getWatchRowsForDate(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
): Promise<WatchRow[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, asset_id, mel_tier, parts_status, etic_raw, etic_date, remarks,
            last_remark_change_date, etic_push_count, cumulative_etic_slip_days, first_etic_date, last_etic_date,
            snapshot_date_key AS last_snapshot_date, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
     FROM work_order_snapshot
     WHERE snapshot_date_key = ?
     ORDER BY work_order_id`,
  )
    .bind(dateKey)
    .all<WatchReadRow>();

  const resultRows = r.results ?? [];
  const ids = resultRows.map((row) => row.work_order_id);
  const assetIds = [...new Set(resultRows.map((row) => (row.asset_id ?? "").trim()).filter(Boolean))];
  const [firstSeenMap, earliest, intervals, unitFallbacks] = await Promise.all([
    getFirstSeenDates(env, ids),
    getEarliestSnapshotDate(env),
    getStalenessThresholds(env).then(resolveStaleness),
    getHistoricalOwningUnitByAsset(env, assetIds),
  ]);
  const out: WatchRow[] = [];
  for (const row of resultRows) {
    out.push(
      rowToWatchRow(row, dateKey, {
        firstSeenDate: firstSeenMap.get(row.work_order_id) ?? "",
        earliestSnapshot: earliest,
        intervals,
        owningUnitFallback: unitFallbacks.get((row.asset_id ?? "").trim()) ?? "",
      }),
    );
  }
  return out;
}

function rawWorkOrderToEphemeralWatchReadRow(wo: RawWorkOrder, dateKey: string): WatchReadRow {
  const wid = (wo.workOrderId ?? "").trim();
  const eticDate = parseEticDate((wo.eticDue ?? "").trim());
  const melTier = classifyMelTier(wo.currentMel ?? "");
  const assetId = (wo.assetId ?? "").trim();
  return {
    work_order_id: wid,
    asset_id: assetId,
    mel_tier: melTier,
    parts_status: (wo.partsStatus ?? "").trim(),
    etic_raw: (wo.eticDue ?? "").trim(),
    etic_date: eticDate,
    remarks: (wo.remarks ?? "").trim(),
    last_remark_change_date: dateKey,
    etic_push_count: 0,
    cumulative_etic_slip_days: 0,
    first_etic_date: eticDate,
    last_etic_date: eticDate,
    last_snapshot_date: dateKey,
    owning_unit: owningUnitForAssetId(assetId, (wo.owningUnit ?? "").trim()),
    mel_key: (wo.melKey ?? "").trim() || null,
    shop: (wo.shop ?? "").trim() || null,
    mgmt_cd: (wo.mgmtCd ?? "").trim() || null,
    make_model: (wo.makeModel ?? "").trim() || null,
    veh_nomen: (wo.vehNomen ?? "").trim() || null,
    raw_row_json: JSON.stringify(wo.rawColumns ?? {}),
  };
}

/**
 * Build WO list rows directly from workbook bytes (e.g. archived prior same-day ingest)
 * without reading work_order_snapshot.
 */
export async function getWatchRowsFromWorkbookBytes(
  env: { ETIC_SNAPSHOTS: D1Database },
  dateKey: string,
  workbookBytes: ArrayBuffer,
): Promise<WatchRow[]> {
  const raw = await extractRawWorkOrdersFromBinary(workbookBytes);
  const byWid = new Map<string, RawWorkOrder>();
  for (const w of raw) {
    const wid = (w.workOrderId ?? "").trim();
    if (!wid) continue;
    byWid.set(wid, w);
  }
  const cleaned = [...byWid.values()];
  const readRows: WatchReadRow[] = cleaned.map((w) => rawWorkOrderToEphemeralWatchReadRow(w, dateKey));
  const ids = readRows.map((r) => r.work_order_id);
  const assetIds = [...new Set(readRows.map((r) => (r.asset_id ?? "").trim()).filter(Boolean))];
  const [firstSeenMap, earliest, intervals, unitFallbacks] = await Promise.all([
    getFirstSeenDates(env, ids),
    getEarliestSnapshotDate(env),
    getStalenessThresholds(env).then(resolveStaleness),
    getHistoricalOwningUnitByAsset(env, assetIds),
  ]);
  const out: WatchRow[] = [];
  for (const row of readRows) {
    out.push(
      rowToWatchRow(row, dateKey, {
        firstSeenDate: firstSeenMap.get(row.work_order_id) ?? "",
        earliestSnapshot: earliest,
        intervals,
        owningUnitFallback: unitFallbacks.get((row.asset_id ?? "").trim()) ?? "",
      }),
    );
  }
  return out;
}

/** Entire timeline of a single WO across every snapshot it appeared in. */
export async function getWorkOrderTimeline(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
): Promise<WatchRow[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, asset_id, mel_tier, parts_status, etic_raw, etic_date, remarks,
            last_remark_change_date, etic_push_count, cumulative_etic_slip_days, first_etic_date, last_etic_date,
            snapshot_date_key AS last_snapshot_date, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
     FROM work_order_snapshot
     WHERE work_order_id = ?
     ORDER BY snapshot_date_key DESC`,
  )
    .bind(workOrderId)
    .all<WatchReadRow>();

  const [firstSeen, earliest, intervals] = await Promise.all([
    getFirstSeenDate(env, workOrderId),
    getEarliestSnapshotDate(env),
    getStalenessThresholds(env).then(resolveStaleness),
  ]);
  const out: WatchRow[] = [];
  for (const row of r.results ?? []) {
    out.push(
      rowToWatchRow(row, row.last_snapshot_date, {
        firstSeenDate: firstSeen,
        earliestSnapshot: earliest,
        intervals,
      }),
    );
  }
  return out;
}

/** One WO's state on a specific snapshot date; null if it wasn't in that snapshot. */
export async function getWatchRowByIdForDate(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
  dateKey: string,
): Promise<WatchRow | null> {
  const row = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, asset_id, mel_tier, parts_status, etic_raw, etic_date, remarks,
            last_remark_change_date, etic_push_count, cumulative_etic_slip_days, first_etic_date, last_etic_date,
            snapshot_date_key AS last_snapshot_date, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen, raw_row_json
     FROM work_order_snapshot
     WHERE work_order_id = ? AND snapshot_date_key = ?`,
  )
    .bind(workOrderId, dateKey)
    .first<WatchReadRow>();
  if (!row) return null;
  const [firstSeen, earliest, intervals] = await Promise.all([
    getFirstSeenDate(env, workOrderId),
    getEarliestSnapshotDate(env),
    getStalenessThresholds(env).then(resolveStaleness),
  ]);
  return rowToWatchRow(row, dateKey, { firstSeenDate: firstSeen, earliestSnapshot: earliest, intervals });
}

export type WorkOrderChangelogEntry = {
  id: number;
  snapshot_date_key: string;
  changed_at_iso: string;
  field: string;
  old_value: string | null;
  new_value: string | null;
};

export async function getChangelog(env: { ETIC_SNAPSHOTS: D1Database }, workOrderId: string, limit = 200) {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT id, snapshot_date_key, changed_at_iso, field, old_value, new_value
     FROM work_order_changelog WHERE work_order_id = ? ORDER BY id DESC LIMIT ?`,
  )
    .bind(workOrderId, limit)
    .all<{
      id: number;
      snapshot_date_key: string;
      changed_at_iso: string;
      field: string;
      old_value: string | null;
      new_value: string | null;
    }>();
  return r.results ?? [];
}

type SnapChangelogRow = {
  snapshot_date_key: string;
  remarks: string;
  parts_status: string;
  etic_raw: string;
  etic_date: string | null;
  mel_tier: string;
  shop: string | null;
};

/**
 * Synthetic changelog from consecutive `work_order_snapshot` rows (full history, no tail cut).
 * Used by {@link getChangelogFromSnapshots} and {@link getChangelogForDisplay}.
 */
export function snapshotRowsToChangelogEntries(rows: SnapChangelogRow[]): WorkOrderChangelogEntry[] {
  const out: WorkOrderChangelogEntry[] = [];
  let id = 0;
  const nowIso = new Date().toISOString();
  let tick = 0;
  const stamp = (k: string) => {
    const t = Date.parse(k + "T00:00:00.000Z");
    if (Number.isNaN(t)) return nowIso;
    return new Date(t + tick++).toISOString();
  };
  for (let i = 0; i < rows.length; i++) {
    const cur = rows[i]!;
    if (i === 0) {
      out.push({
        id: ++id,
        snapshot_date_key: cur.snapshot_date_key,
        changed_at_iso: stamp(cur.snapshot_date_key),
        field: "initial",
        old_value: "",
        new_value: "first_seen",
      });
      continue;
    }
    const prev = rows[i - 1]!;
    const k = cur.snapshot_date_key;
    if (cur.remarks !== (prev.remarks ?? "")) {
      out.push({
        id: ++id,
        snapshot_date_key: k,
        changed_at_iso: stamp(k),
        field: "remarks",
        old_value: prev.remarks ?? "",
        new_value: cur.remarks,
      });
    }
    if (cur.parts_status !== (prev.parts_status ?? "")) {
      out.push({
        id: ++id,
        snapshot_date_key: k,
        changed_at_iso: stamp(k),
        field: "parts_status",
        old_value: prev.parts_status ?? "",
        new_value: cur.parts_status,
      });
    }
    if (cur.etic_raw !== (prev.etic_raw ?? "")) {
      out.push({
        id: ++id,
        snapshot_date_key: k,
        changed_at_iso: stamp(k),
        field: "etic",
        old_value: prev.etic_raw ?? "",
        new_value: cur.etic_raw,
      });
    }
    if ((cur.mel_tier || "unknown") !== (prev.mel_tier || "unknown")) {
      out.push({
        id: ++id,
        snapshot_date_key: k,
        changed_at_iso: stamp(k),
        field: "mel_tier",
        old_value: prev.mel_tier ?? "",
        new_value: cur.mel_tier,
      });
    }
    if ((cur.shop ?? "") !== (prev.shop ?? "")) {
      out.push({
        id: ++id,
        snapshot_date_key: k,
        changed_at_iso: stamp(k),
        field: "shop",
        old_value: prev.shop ?? "",
        new_value: cur.shop ?? "",
      });
    }
    const oldD = prev.etic_date;
    const newD = cur.etic_date;
    if (oldD && newD && newD > oldD) {
      out.push({
        id: ++id,
        snapshot_date_key: k,
        changed_at_iso: stamp(k),
        field: "etic_date_slip",
        old_value: oldD,
        new_value: newD,
      });
    }
  }
  return out;
}

/** Fields also written to persisted `work_order_changelog`; re-ingest can duplicate them on a wrong date. */
const PERSISTED_SUPERSEDED_IF_IN_SNAPSHOT_DIFF = new Set<string>([
  "remarks",
  "parts_status",
  "etic",
  "etic_date_slip",
  "mel_tier",
  "shop",
  "initial",
]);

function changelogTransitionKeyForMerge(field: string, oldV: string | null, newV: string | null): string {
  return `${field}\t${String(oldV ?? "")}\t${String(newV ?? "")}`;
}

function transitionKeysFromSnapshotDerived(full: WorkOrderChangelogEntry[]): Set<string> {
  const s = new Set<string>();
  for (const e of full) {
    if (PERSISTED_SUPERSEDED_IF_IN_SNAPSHOT_DIFF.has(e.field)) {
      s.add(changelogTransitionKeyForMerge(e.field, e.old_value, e.new_value));
    }
  }
  return s;
}

/**
 * Drop persisted rows that repeat a transition already reconstructed from snapshot diffs
 * (same field + old + new). Removes stale rows after re-ingest (e.g. everything tagged one day).
 */
export function filterPersistedChangelogSupersededBySnapshotDiff(
  fullSnapshotDerived: WorkOrderChangelogEntry[],
  persisted: WorkOrderChangelogEntry[],
): WorkOrderChangelogEntry[] {
  const keys = transitionKeysFromSnapshotDerived(fullSnapshotDerived);
  return persisted.filter((p) => {
    if (!PERSISTED_SUPERSEDED_IF_IN_SNAPSHOT_DIFF.has(p.field)) return true;
    return !keys.has(changelogTransitionKeyForMerge(p.field, p.old_value, p.new_value));
  });
}

function snapshotValueForField(row: SnapChangelogRow, field: string): string {
  switch (field) {
    case "remarks":
      return String(row.remarks ?? "");
    case "parts_status":
      return String(row.parts_status ?? "");
    case "etic":
      return String(row.etic_raw ?? "");
    case "etic_date_slip":
      return String(row.etic_date ?? "");
    case "mel_tier":
      return String(row.mel_tier ?? "");
    case "shop":
      return String(row.shop ?? "");
    default:
      return "";
  }
}

function normalizeChangelogValueForCompare(field: string, raw: unknown): string {
  const t = String(raw ?? "").trim();
  if (!t) return "";
  if (field === "etic" || field === "etic_date_slip") {
    const d = parseEticDate(t);
    return d ?? t;
  }
  return t;
}

/**
 * Validate persisted `work_order_changelog` rows against the snapshot chain: the
 * `old_value` must equal the field's value in the most recent saved snapshot **strictly
 * before** the persisted row's `snapshot_date_key`. Rows that contradict the chain are
 * stale (typical after re-ingest where the prior baseline jumped) and dropped.
 *
 * Same-day re-ingest is preserved: if no snapshot exists strictly before the persisted
 * row's date, the row is kept (no chain to validate against).
 */
export function filterPersistedChangelogStaleAgainstSnapshotChain(
  snapshotRows: SnapChangelogRow[],
  persisted: WorkOrderChangelogEntry[],
): WorkOrderChangelogEntry[] {
  if (!snapshotRows.length) return persisted;
  const sortedSnapshots = [...snapshotRows].sort((a, b) =>
    a.snapshot_date_key.localeCompare(b.snapshot_date_key),
  );
  return persisted.filter((p) => {
    const fld = String(p.field);
    if (!PERSISTED_SUPERSEDED_IF_IN_SNAPSHOT_DIFF.has(fld)) return true;
    if (fld === "initial") return true;
    let prior: SnapChangelogRow | undefined;
    for (const row of sortedSnapshots) {
      if (row.snapshot_date_key < p.snapshot_date_key) prior = row;
      else break;
    }
    if (!prior) return true;
    const expected = normalizeChangelogValueForCompare(fld, p.old_value);
    const actual = normalizeChangelogValueForCompare(fld, snapshotValueForField(prior, fld));
    return expected === actual;
  });
}

/**
 * Several `etic_date_slip` rows can end at the same `new_value` after merges/rebuilds; only one
 * can match the snapshot chain. Keep the row whose `old_value` is the latest (largest date).
 */
export function dedupeEticDateSlipsSameDestination(entries: WorkOrderChangelogEntry[]): WorkOrderChangelogEntry[] {
  const bestIdxByNew = new Map<string, number>();
  for (let i = 0; i < entries.length; i++) {
    const e = entries[i]!;
    if (e.field !== "etic_date_slip") continue;
    const newV = String(e.new_value ?? "").trim();
    const oldV = String(e.old_value ?? "").trim();
    if (!newV) continue;
    const j = bestIdxByNew.get(newV);
    if (j === undefined) {
      bestIdxByNew.set(newV, i);
      continue;
    }
    if (!oldV) continue;
    const oldPrev = String(entries[j]!.old_value ?? "").trim();
    if (!oldPrev || oldV.localeCompare(oldPrev) > 0) {
      bestIdxByNew.set(newV, i);
    }
  }
  const keep = new Set(bestIdxByNew.values());
  return entries.filter((e, i) => e.field !== "etic_date_slip" || keep.has(i));
}

/**
 * Reconstruct field changes by diffing consecutive work_order_snapshot rows (ingest
 * order). This is the correct timeline for "when did the workbook first show a
 * change" even when work_order_changelog is stale, rebuilt in one pass, or all rows
 * share one snapshot_date_key. Uses the same field rules as ingestWorkOrderSnapshot.
 */
export async function getChangelogFromSnapshots(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
  limit = 500,
): Promise<WorkOrderChangelogEntry[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT snapshot_date_key, remarks, parts_status, etic_raw, etic_date, mel_tier, shop
     FROM work_order_snapshot
     WHERE work_order_id = ?
     ORDER BY snapshot_date_key ASC`,
  )
    .bind(workOrderId)
    .all<SnapChangelogRow>();
  const rows = r.results ?? [];
  const out = snapshotRowsToChangelogEntries(rows);
  if (out.length <= limit) return out;
  return out.slice(-limit);
}

/**
 * Work-order change timeline for display. We **merge**:
 * - **Snapshot diffs** — day-over-day field changes from `work_order_snapshot` (canonical
 *   when changelog was rebuilt or persisted log is wrong).
 * - **Persisted `work_order_changelog`** — captures **same-calendar-day** re-ingests
 *   (second email): intra-day updates may not appear in snapshot diffs. Rows whose
 *   (field, old, new) already appear in the full snapshot-derived chain are dropped so
 *   a late re-ingest does not re-tag every transition under one date.
 * - After merge, duplicate `etic_date_slip` rows that share the same `new_value` are reduced
 *   to the single best step (largest `old_value` date) so the timeline does not show two
 *   different “from” dates for the same ETIC destination.
 * - **Sub-WO** events from the persisted log only (not derivable from snapshots).
 *
 * Stale duplicate `initial` rows in D1 are suppressed when snapshot-derived history
 * already includes `initial` (see test).
 */
export async function getChangelogForDisplay(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
  limit = 500,
): Promise<WorkOrderChangelogEntry[]> {
  const [snapQ, subWoR, persistedR] = await Promise.all([
    env.ETIC_SNAPSHOTS.prepare(
      `SELECT snapshot_date_key, remarks, parts_status, etic_raw, etic_date, mel_tier, shop
       FROM work_order_snapshot
       WHERE work_order_id = ?
       ORDER BY snapshot_date_key ASC`,
    )
      .bind(workOrderId)
      .all<SnapChangelogRow>(),
    env.ETIC_SNAPSHOTS.prepare(
      `SELECT id, snapshot_date_key, changed_at_iso, field, old_value, new_value
       FROM work_order_changelog
       WHERE work_order_id = ? AND field LIKE 'sub_wo_%'
       ORDER BY id DESC LIMIT ?`,
    )
      .bind(workOrderId, limit)
      .all<{
        id: number;
        snapshot_date_key: string;
        changed_at_iso: string;
        field: string;
        old_value: string | null;
        new_value: string | null;
      }>(),
    env.ETIC_SNAPSHOTS.prepare(
      `SELECT id, snapshot_date_key, changed_at_iso, field, old_value, new_value
       FROM work_order_changelog
       WHERE work_order_id = ? AND field NOT LIKE 'sub_wo_%'
       ORDER BY id ASC LIMIT ?`,
    )
      .bind(workOrderId, Math.max(limit * 2, 500))
      .all<{
        id: number;
        snapshot_date_key: string;
        changed_at_iso: string;
        field: string;
        old_value: string | null;
        new_value: string | null;
      }>(),
  ]);

  const subWoEntries = (subWoR.results ?? []) as WorkOrderChangelogEntry[];
  const persistedMain = (persistedR.results ?? []) as WorkOrderChangelogEntry[];
  const fullFromSnapshots = snapshotRowsToChangelogEntries(snapQ.results ?? []);

  if (fullFromSnapshots.length === 0) {
    if (subWoEntries.length === 0) {
      return getChangelog(env, workOrderId, limit);
    }
    return subWoEntries;
  }

  const snapshotHasInitial = fullFromSnapshots.some((e) => e.field === "initial");
  let persistedFiltered = snapshotHasInitial
    ? persistedMain.filter((e) => e.field !== "initial")
    : persistedMain;
  persistedFiltered = filterPersistedChangelogSupersededBySnapshotDiff(fullFromSnapshots, persistedFiltered);
  persistedFiltered = filterPersistedChangelogStaleAgainstSnapshotChain(snapQ.results ?? [], persistedFiltered);

  let merged: WorkOrderChangelogEntry[];
  if (persistedFiltered.length === 0) {
    merged = fullFromSnapshots;
  } else {
    const combined = [...fullFromSnapshots, ...persistedFiltered];
    combined.sort((a, b) => {
      const dk = a.snapshot_date_key.localeCompare(b.snapshot_date_key);
      if (dk !== 0) return dk;
      const ta = Date.parse(a.changed_at_iso);
      const tb = Date.parse(b.changed_at_iso);
      if (Number.isFinite(ta) && Number.isFinite(tb) && ta !== tb) return ta - tb;
      return a.id - b.id;
    });
    const seen = new Set<string>();
    merged = [];
    for (const e of combined) {
      const sig = `${e.snapshot_date_key}\t${e.field}\t${String(e.old_value ?? "")}\t${String(e.new_value ?? "")}`;
      if (seen.has(sig)) continue;
      seen.add(sig);
      merged.push(e);
    }
  }

  merged = dedupeEticDateSlipsSameDestination(merged);
  const tail = merged.length > limit ? merged.slice(-limit) : merged;
  return [...tail, ...subWoEntries];
}

/** ETIC meeting rows for this WO (notes / due-outs) for the work-order timeline. */
export type WoTimelineMeetingNote = {
  workOrderId: string;
  meetingId: number;
  meetingTitle: string;
  startedAtIso: string;
  updatedAtIso: string;
  notes: string;
  dueOuts: string;
  /** 0/1 per line, same order as notes.split(newline) */
  notesLineDone: number[];
  /** 0/1 per line, same order as dueOuts.split(newline) */
  dueOutsLineDone: number[];
};

/** Rolling yard_check rows for the asset tied to this WO. */
export type WoTimelineYardWalk = {
  id: number;
  location: string;
  discrepancies: string;
  status: string;
  checkedBy: string;
  checkedAtIso: string;
  sourceDateKey: string;
};

export async function getAssetIdForWorkOrder(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
): Promise<string | null> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT asset_id FROM work_order_state WHERE work_order_id = ?`,
  )
    .bind(workOrderId)
    .first<{ asset_id: string }>();
  const a = (r?.asset_id ?? "").trim();
  if (a) return a;
  const r2 = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT asset_id FROM work_order_snapshot WHERE work_order_id = ? ORDER BY snapshot_date_key DESC LIMIT 1`,
  )
    .bind(workOrderId)
    .first<{ asset_id: string }>();
  const b = (r2?.asset_id ?? "").trim();
  return b || null;
}

/** Every distinct WO id that ever appeared on this asset in ingested snapshots (incl. closed). */
export async function listWorkOrderIdsForAssetHistorical(
  env: { ETIC_SNAPSHOTS: D1Database },
  assetId: string,
  limit = 150,
): Promise<Array<{ workOrderId: string; firstSeenDateKey: string; lastSeenDateKey: string }>> {
  const aid = assetId.trim();
  if (!aid) return [];
  const lim = Math.min(500, Math.max(1, limit));
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id,
            MIN(snapshot_date_key) AS first_seen,
            MAX(snapshot_date_key) AS last_seen
       FROM work_order_snapshot
      WHERE trim(asset_id) != '' AND upper(trim(asset_id)) = upper(?)
      GROUP BY work_order_id
      ORDER BY last_seen DESC
      LIMIT ?`,
  )
    .bind(aid, lim)
    .all<{ work_order_id: string; first_seen: string; last_seen: string }>();
  return (r.results ?? []).map((row) => ({
    workOrderId: row.work_order_id,
    firstSeenDateKey: row.first_seen ?? "",
    lastSeenDateKey: row.last_seen ?? "",
  }));
}

export async function getMeetingNotesForWorkOrder(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
): Promise<WoTimelineMeetingNote[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT n.work_order_id, n.notes, n.due_outs, n.line_completions, n.updated_at_iso, m.id AS meeting_id, m.title AS meeting_title, m.started_at_iso
       FROM meeting_wo_note n
      JOIN meeting m ON m.id = n.meeting_id
      WHERE n.work_order_id = ?
        AND (length(trim(ifnull(n.notes,''))) > 0 OR length(trim(ifnull(n.due_outs,''))) > 0)
      ORDER BY n.updated_at_iso DESC
      LIMIT 200`,
  )
    .bind(workOrderId)
    .all<{
      work_order_id: string;
      notes: string;
      due_outs: string;
      line_completions: string;
      updated_at_iso: string;
      meeting_id: number;
      meeting_title: string;
      started_at_iso: string;
    }>();
  return (r.results ?? []).map((row) => {
    const lc = buildLineCompletions(
      row.line_completions ?? "",
      row.notes ?? "",
      row.due_outs ?? "",
    );
    return {
      workOrderId: row.work_order_id ?? "",
      meetingId: row.meeting_id,
      meetingTitle: row.meeting_title ?? "",
      startedAtIso: row.started_at_iso ?? "",
      updatedAtIso: row.updated_at_iso ?? "",
      notes: row.notes ?? "",
      dueOuts: row.due_outs ?? "",
      notesLineDone: lc.n,
      dueOutsLineDone: lc.d,
    };
  });
}

export async function getYardWalksForAsset(
  env: { ETIC_SNAPSHOTS: D1Database },
  assetId: string,
  limit = 80,
): Promise<WoTimelineYardWalk[]> {
  const aid = assetId.trim();
  if (!aid) return [];
  const lim = Math.max(1, Math.min(limit, 200));
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT id, location, discrepancies, status, checked_by, checked_at_iso, source_date_key
       FROM yard_check WHERE asset_id = ?
       ORDER BY checked_at_iso DESC LIMIT ?`,
  )
    .bind(aid, lim)
    .all<{
      id: number;
      location: string;
      discrepancies: string;
      status: string;
      checked_by: string;
      checked_at_iso: string;
      source_date_key: string;
    }>();
  return (r.results ?? []).map((row) => ({
    id: row.id,
    location: row.location ?? "",
    discrepancies: row.discrepancies ?? "",
    status: row.status ?? "",
    checkedBy: row.checked_by ?? "",
    checkedAtIso: row.checked_at_iso ?? "",
    sourceDateKey: row.source_date_key ?? "",
  }));
}

// ---------------------------------------------------------------------------
// Backfill typed columns from `raw_row_json` already stored in D1.
//
// Lets us add a new typed column (e.g. `mgmt_cd`) and re-derive its value
// across all history without re-parsing any .xlsx out of R2 — as long as
// the raw row JSON has been captured at least once.
// ---------------------------------------------------------------------------

/**
 * Maps each typed column we know how to backfill to:
 *   - the WO-sheet field name (used to look up synonyms in WORK_ORDER_SYNONYMS)
 *   - optionally a fleet-sheet field (used to look up synonyms in FLEET_SYNONYMS)
 * The backfill scores each JSON key against those synonyms and picks the
 * best-matching cell value for that row.
 */
const BACKFILL_FIELDS: Array<{
  column: string;
  woField?: keyof typeof WORK_ORDER_SYNONYMS;
  fleetField?: keyof typeof FLEET_SYNONYMS;
}> = [
  { column: "asset_id",     woField: "assetId",     fleetField: "assetId"     },
  { column: "owning_unit",  woField: "owningUnit"                              },
  { column: "mel_key",      woField: "melKey"                                  },
  { column: "shop",         woField: "shop"                                    },
  { column: "mgmt_cd",      woField: "mgmtCd",      fleetField: "mgmtCd"      },
  { column: "make_model",   woField: "makeModel",   fleetField: "makeModel"   },
  { column: "veh_nomen",                            fleetField: "vehNomen"    },
];

/**
 * Find the best-matching cell value in a parsed raw_row_json object for the
 * given WO and/or fleet synonyms. JSON keys produced by the extractor are
 * already normalized (lowercase, single-spaced); fleet keys are prefixed
 * with `fleet.`. We strip the prefix before scoring so fleet headers are
 * eligible too.
 */
function pickFromRawRow(
  raw: Record<string, string>,
  woField: keyof typeof WORK_ORDER_SYNONYMS | undefined,
  fleetField: keyof typeof FLEET_SYNONYMS | undefined,
): string {
  let bestScore = -Infinity;
  let bestVal = "";
  for (const [key, val] of Object.entries(raw)) {
    if (!val) continue;
    const isFleet = key.startsWith("fleet.");
    const headerText = isFleet ? key.slice("fleet.".length) : key;
    if (!isFleet && woField) {
      const m = scoreHeaderMatch(headerText, WORK_ORDER_SYNONYMS);
      if (m && m.field === woField && m.score > bestScore) {
        bestScore = m.score;
        bestVal = val;
      }
    }
    if (isFleet && fleetField) {
      const m = scoreHeaderMatch(headerText, FLEET_SYNONYMS);
      if (m && m.field === fleetField && m.score > bestScore) {
        bestScore = m.score;
        bestVal = val;
      }
    }
  }
  return bestVal;
}

export type BackfillReport = {
  table: "work_order_state" | "work_order_snapshot";
  rowsScanned: number;
  rowsWithJson: number;
  perColumn: Record<string, { updated: number; sample?: { wid: string; value: string } }>;
};

/**
 * Re-derive typed columns from each row's `raw_row_json` and write them back
 * if the typed column is empty (or, when overwrite=true, regardless).
 * This is the fast path for "I just added a new column and want it populated
 * across history" — no R2, no ExcelJS, just SQL + JSON.
 */
export async function backfillTypedColumnsFromJson(
  env: { ETIC_SNAPSHOTS: D1Database },
  opts: { table: "work_order_state" | "work_order_snapshot"; overwrite?: boolean; limit?: number } = { table: "work_order_state" },
): Promise<BackfillReport> {
  const overwrite = opts.overwrite === true;
  const limit = Math.max(1, Math.min(opts.limit ?? 100000, 200000));
  const report: BackfillReport = {
    table: opts.table,
    rowsScanned: 0,
    rowsWithJson: 0,
    perColumn: Object.fromEntries(BACKFILL_FIELDS.map((f) => [f.column, { updated: 0 }])),
  };

  // Stream rows in pages so we don't blow CPU/memory on a single query.
  const PAGE = 500;
  let offset = 0;
  while (offset < limit) {
    let pageRows: Array<Record<string, unknown>>;
    if (opts.table === "work_order_state") {
      const r = await env.ETIC_SNAPSHOTS.prepare(
        `SELECT rowid AS rid, work_order_id AS wid, raw_row_json,
                asset_id, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen
         FROM work_order_state ORDER BY rowid LIMIT ? OFFSET ?`,
      ).bind(PAGE, offset).all();
      pageRows = (r.results ?? []) as Array<Record<string, unknown>>;
    } else {
      const r = await env.ETIC_SNAPSHOTS.prepare(
        `SELECT rowid AS rid, work_order_id AS wid, raw_row_json,
                asset_id, owning_unit, mel_key, shop, mgmt_cd, make_model, veh_nomen
         FROM work_order_snapshot ORDER BY rowid LIMIT ? OFFSET ?`,
      ).bind(PAGE, offset).all();
      pageRows = (r.results ?? []) as Array<Record<string, unknown>>;
    }
    if (pageRows.length === 0) break;

    const updates: D1PreparedStatement[] = [];
    for (const row of pageRows) {
      report.rowsScanned += 1;
      const rawJson = String(row.raw_row_json ?? "");
      if (!rawJson || rawJson === "{}") continue;
      let parsed: Record<string, string>;
      try {
        parsed = JSON.parse(rawJson) as Record<string, string>;
      } catch {
        continue;
      }
      report.rowsWithJson += 1;

      const setClauses: string[] = [];
      const binds: Array<string | number> = [];
      for (const f of BACKFILL_FIELDS) {
        const cur = String(row[f.column] ?? "").trim();
        if (cur && !overwrite) continue;
        const next = pickFromRawRow(parsed, f.woField, f.fleetField).trim();
        if (!next || next === cur) continue;
        setClauses.push(`${f.column} = ?`);
        binds.push(next);
        const cell = report.perColumn[f.column];
        cell.updated += 1;
        if (!cell.sample) cell.sample = { wid: String(row.wid ?? ""), value: next };
      }
      if (setClauses.length === 0) continue;
      const sql = `UPDATE ${opts.table} SET ${setClauses.join(", ")} WHERE rowid = ?`;
      binds.push(Number(row.rid));
      updates.push(env.ETIC_SNAPSHOTS.prepare(sql).bind(...binds));
    }

    if (updates.length > 0) {
      const BATCH = 50;
      for (let i = 0; i < updates.length; i += BATCH) {
        await env.ETIC_SNAPSHOTS.batch(updates.slice(i, i + BATCH));
      }
    }

    offset += pageRows.length;
    if (pageRows.length < PAGE) break;
  }
  return report;
}

// ---------------------------------------------------------------------------
// FM&A (Fleet Managers & Analysis) hand-logged actions.
//
// A fleet manager opens a WO in the UI and logs "I just updated the remarks
// in the source system at 14:37, signed: Sgt Smith". That row goes into
// work_order_action with status='pending'. When the next ETIC .xlsx is
// ingested, verifyWorkOrderActionsForSnapshot() compares the action's
// expected_field against the changelog entries written for that snapshot:
//   - field changed in the snapshot   -> status='confirmed'
//   - first snapshot after the action AND no change to that field
//                                     -> status='missed'
// ---------------------------------------------------------------------------

// Note: MEL tier is excluded — it's a calculated field derived from remarks/
// position vs the MEL key, not something a fleet manager updates directly.
export type WorkOrderActionType =
  | "remarks_update"
  | "etic_update"
  | "parts_update"
  | "shop_update"
  | "other";

export type WorkOrderActionStatus = "pending" | "confirmed" | "missed";

export type WorkOrderAction = {
  id: number;
  workOrderId: string;
  createdAtIso: string;
  actionType: WorkOrderActionType;
  expectedField: string;
  actorName: string;
  note: string;
  status: WorkOrderActionStatus;
  verifiedAtIso: string | null;
  verifiedInSnapshot: string | null;
  snapshotsChecked: number;
  /** When set, FM&A marked this follow-up note as done (shop email / internal). */
  followupDoneAtIso: string | null;
};

type WorkOrderActionRow = {
  id: number;
  work_order_id: string;
  created_at_iso: string;
  action_type: string;
  expected_field: string;
  actor_name: string;
  note: string;
  status: string;
  verified_at_iso: string | null;
  verified_in_snapshot: string | null;
  snapshots_checked: number;
  followup_done_at_iso: string | null;
};

function rowToAction(r: WorkOrderActionRow): WorkOrderAction {
  return {
    id: r.id,
    workOrderId: r.work_order_id,
    createdAtIso: r.created_at_iso,
    actionType: r.action_type as WorkOrderActionType,
    expectedField: r.expected_field,
    actorName: r.actor_name,
    note: r.note,
    status: r.status as WorkOrderActionStatus,
    verifiedAtIso: r.verified_at_iso,
    verifiedInSnapshot: r.verified_in_snapshot,
    snapshotsChecked: r.snapshots_checked,
    followupDoneAtIso: r.followup_done_at_iso,
  };
}

/** Map FM&A action type -> the field name we'll watch for in the changelog. */
export function expectedFieldForActionType(t: WorkOrderActionType): string {
  switch (t) {
    case "remarks_update": return "remarks";
    case "etic_update":    return "etic";
    case "parts_update":   return "parts_status";
    case "shop_update":    return "shop";
    default:               return "";
  }
}

export async function logWorkOrderAction(
  env: { ETIC_SNAPSHOTS: D1Database },
  input: {
    workOrderId: string;
    actionType: WorkOrderActionType;
    actorName?: string;
    note?: string;
  },
): Promise<WorkOrderAction> {
  const wid = input.workOrderId.trim();
  if (!wid) throw new Error("workOrderId required");
  const expected = expectedFieldForActionType(input.actionType);
  const nowIso = new Date().toISOString();
  const res = await env.ETIC_SNAPSHOTS.prepare(
    `INSERT INTO work_order_action
       (work_order_id, created_at_iso, action_type, expected_field, actor_name, note, status, snapshots_checked)
     VALUES (?, ?, ?, ?, ?, ?, 'pending', 0)
     RETURNING id, work_order_id, created_at_iso, action_type, expected_field, actor_name, note, status,
               verified_at_iso, verified_in_snapshot, snapshots_checked, followup_done_at_iso`,
  )
    .bind(
      wid,
      nowIso,
      input.actionType,
      expected,
      (input.actorName ?? "").trim(),
      (input.note ?? "").trim(),
    )
    .first<WorkOrderActionRow>();
  if (!res) throw new Error("Insert failed");
  return rowToAction(res);
}

export async function getWorkOrderActions(
  env: { ETIC_SNAPSHOTS: D1Database },
  workOrderId: string,
  limit = 200,
): Promise<WorkOrderAction[]> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT id, work_order_id, created_at_iso, action_type, expected_field, actor_name, note, status,
            verified_at_iso, verified_in_snapshot, snapshots_checked, followup_done_at_iso
     FROM work_order_action
     WHERE work_order_id = ?
     ORDER BY id DESC
     LIMIT ?`,
  )
    .bind(workOrderId, limit)
    .all<WorkOrderActionRow>();
  return (r.results ?? []).map(rowToAction);
}

/** FM&A actions that include a note — for shop email / follow-up reports. Shop/asset from live state or last snapshot if WO closed. */
export type FmaFollowUpReportRow = {
  id: number;
  workOrderId: string;
  createdAtIso: string;
  actionType: string;
  actorName: string;
  note: string;
  status: string;
  shop: string;
  assetId: string;
};

export async function listFmaFollowUpActionsForReport(
  env: { ETIC_SNAPSHOTS: D1Database },
  opts?: {
    sinceIso?: string;
    limit?: number;
    /** Substring match on resolved shop (case-insensitive). Empty = no filter. */
    shopContains?: string;
    /** pending = only rows still awaiting verification; all = include confirmed/missed */
    status?: "pending" | "all";
  },
): Promise<FmaFollowUpReportRow[]> {
  const lim = Math.min(800, Math.max(1, opts?.limit ?? 400));
  let sinceIso = (opts?.sinceIso ?? "").trim();
  if (!sinceIso) {
    const cutoff = Date.now() - 14 * 86400000;
    sinceIso = new Date(cutoff).toISOString();
  }
  const shopQ = (opts?.shopContains ?? "").trim();
  const statusMode = opts?.status === "all" ? "all" : "pending";
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT * FROM (
        SELECT
          a.id AS id,
          a.work_order_id AS work_order_id,
          a.created_at_iso AS created_at_iso,
          a.action_type AS action_type,
          a.actor_name AS actor_name,
          a.note AS note,
          a.status AS status,
          COALESCE(
            NULLIF(trim(ws.shop), ''),
            (SELECT trim(s.shop)
               FROM work_order_snapshot s
              WHERE s.work_order_id = a.work_order_id
              ORDER BY s.snapshot_date_key DESC
              LIMIT 1),
            ''
          ) AS shop_resolved,
          COALESCE(
            NULLIF(trim(ws.asset_id), ''),
            (SELECT trim(s.asset_id)
               FROM work_order_snapshot s
              WHERE s.work_order_id = a.work_order_id
              ORDER BY s.snapshot_date_key DESC
              LIMIT 1),
            ''
          ) AS asset_resolved
         FROM work_order_action a
         LEFT JOIN work_order_state ws ON ws.work_order_id = a.work_order_id
        WHERE length(trim(ifnull(a.note, ''))) > 0
          AND (a.followup_done_at_iso IS NULL OR length(trim(a.followup_done_at_iso)) = 0)
          AND datetime(a.created_at_iso) >= datetime(?)
          AND (? = 'all' OR a.status = 'pending')
      ) AS t
      WHERE (length(trim(?)) = 0 OR t.shop_resolved LIKE '%' || trim(?) || '%' COLLATE NOCASE)
      ORDER BY t.shop_resolved COLLATE NOCASE, t.created_at_iso DESC
      LIMIT ?`,
  )
    .bind(sinceIso, statusMode, shopQ, shopQ, lim)
    .all<{
      id: number;
      work_order_id: string;
      created_at_iso: string;
      action_type: string;
      actor_name: string;
      note: string;
      status: string;
      shop_resolved: string;
      asset_resolved: string;
    }>();
  return (r.results ?? []).map((row) => ({
    id: row.id,
    workOrderId: row.work_order_id,
    createdAtIso: row.created_at_iso,
    actionType: row.action_type,
    actorName: row.actor_name ?? "",
    note: row.note ?? "",
    status: row.status,
    shop: row.shop_resolved ?? "",
    assetId: row.asset_resolved ?? "",
  }));
}

/** Mark an FM&A action as follow-up done (or clear). Independent of auto-verify. */
export async function setWorkOrderActionFollowupDone(
  env: { ETIC_SNAPSHOTS: D1Database },
  actionId: number,
  done: boolean,
): Promise<boolean> {
  if (!Number.isFinite(actionId) || actionId <= 0) return false;
  const at = done ? new Date().toISOString() : null;
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `UPDATE work_order_action
        SET followup_done_at_iso = ?
      WHERE id = ?`,
  )
    .bind(at, actionId)
    .run();
  return (r.meta?.changes ?? 0) > 0;
}

export async function deleteWorkOrderAction(
  env: { ETIC_SNAPSHOTS: D1Database },
  id: number,
): Promise<boolean> {
  const r = await env.ETIC_SNAPSHOTS.prepare(
    `DELETE FROM work_order_action WHERE id = ?`,
  ).bind(id).run();
  return (r.meta?.changes ?? 0) > 0;
}

/**
 * Walk every pending action that was logged BEFORE this snapshot's date and
 * decide whether the snapshot reflected the change.
 *   - changelog has an entry for (wid, snapshot_date_key, expected_field)
 *     -> mark confirmed
 *   - no entry, but this snapshot is the first one after the action
 *     -> mark missed (action didn't take)
 *   - if expected_field is empty (action_type='other'), only count the
 *     snapshot but never auto-confirm/miss — humans verify those.
 *
 * Designed to be cheap: pulls just the pending rows for this date, joins
 * against the changelog rows that were just written for the same date.
 */
export async function verifyWorkOrderActionsForSnapshot(
  env: { ETIC_SNAPSHOTS: D1Database },
  snapshotDateKey: string,
): Promise<{ checked: number; confirmed: number; missed: number }> {
  // Only act on actions logged strictly before this snapshot date (00:00 UTC
  // of the next day). An action logged on the same calendar day as the
  // snapshot is treated as "already in this snapshot" only if the field
  // changed; otherwise it remains pending until the next snapshot lands.
  const cutoffIso = snapshotDateKey + "T23:59:59.999Z";
  const pending = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT id, work_order_id, created_at_iso, action_type, expected_field, actor_name, note, status,
            verified_at_iso, verified_in_snapshot, snapshots_checked, followup_done_at_iso
     FROM work_order_action
     WHERE status = 'pending' AND created_at_iso <= ?`,
  )
    .bind(cutoffIso)
    .all<WorkOrderActionRow>();
  const rows = pending.results ?? [];
  if (rows.length === 0) return { checked: 0, confirmed: 0, missed: 0 };

  // Pull every changelog entry written for THIS snapshot date for the WOs
  // we care about. One query covers them all — typically <50 actions.
  const wids = Array.from(new Set(rows.map((r) => r.work_order_id)));
  const placeholders = wids.map(() => "?").join(",");
  const cl = await env.ETIC_SNAPSHOTS.prepare(
    `SELECT work_order_id, field
     FROM work_order_changelog
     WHERE snapshot_date_key = ? AND work_order_id IN (${placeholders})`,
  )
    .bind(snapshotDateKey, ...wids)
    .all<{ work_order_id: string; field: string }>();
  const changedSet = new Set<string>();
  for (const c of cl.results ?? []) {
    changedSet.add(c.work_order_id + "::" + c.field);
  }

  const nowIso = new Date().toISOString();
  const updates: D1PreparedStatement[] = [];
  const stmtConfirm = env.ETIC_SNAPSHOTS.prepare(
    `UPDATE work_order_action
        SET status = 'confirmed',
            verified_at_iso = ?,
            verified_in_snapshot = ?,
            snapshots_checked = snapshots_checked + 1
      WHERE id = ?`,
  );
  const stmtMissed = env.ETIC_SNAPSHOTS.prepare(
    `UPDATE work_order_action
        SET status = 'missed',
            verified_at_iso = ?,
            verified_in_snapshot = ?,
            snapshots_checked = snapshots_checked + 1
      WHERE id = ?`,
  );
  const stmtTouchOnly = env.ETIC_SNAPSHOTS.prepare(
    `UPDATE work_order_action
        SET snapshots_checked = snapshots_checked + 1
      WHERE id = ?`,
  );

  let confirmed = 0;
  let missed = 0;
  for (const a of rows) {
    const created = a.created_at_iso;
    // Compare just the date portion: action was logged on or before this snapshot's day
    const actionDate = created.slice(0, 10);
    const isAfter = snapshotDateKey > actionDate;
    if (a.expected_field) {
      const key = a.work_order_id + "::" + a.expected_field;
      if (changedSet.has(key)) {
        updates.push(stmtConfirm.bind(nowIso, snapshotDateKey, a.id));
        confirmed += 1;
      } else if (isAfter) {
        // First snapshot strictly AFTER the action with no matching change
        // -> the FM&A edit didn't make it in. Mark missed.
        updates.push(stmtMissed.bind(nowIso, snapshotDateKey, a.id));
        missed += 1;
      } else {
        // Same-day snapshot, field didn't change yet — leave pending.
        updates.push(stmtTouchOnly.bind(a.id));
      }
    } else {
      // 'other' actions: just bump the counter, no auto status change.
      updates.push(stmtTouchOnly.bind(a.id));
    }
  }

  if (updates.length) {
    const BATCH = 50;
    for (let i = 0; i < updates.length; i += BATCH) {
      await env.ETIC_SNAPSHOTS.batch(updates.slice(i, i + BATCH));
    }
  }
  return { checked: rows.length, confirmed, missed };
}
