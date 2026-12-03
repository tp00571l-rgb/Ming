import { initializeApp, getApps, getApp } from "firebase/app";
import {
  getAuth,
  signInWithPopup,
  GoogleAuthProvider,
  onAuthStateChanged,
  signOut,
  type User,
} from "firebase/auth";
import firebaseConfig from "../firebase-applet-config.json";

export const SCOPES = ["https://www.googleapis.com/auth/spreadsheets"];

export type TeamRuleType = "relax_grouped" | "relax_separate" | "non_relax";

export interface TeamRule {
  id: string;
  pattern: string;
  teamType: TeamRuleType;
  enabled: boolean;
  note: string;
  updatedAt?: string;
}

export interface TitleRule {
  id: string;
  titlePattern: string;
  enabled: boolean;
  note: string;
  updatedAt?: string;
}

export interface AuthSnapshot {
  user: {
    uid: string;
    displayName: string;
    email: string;
    photoURL: string;
  } | null;
  hasToken: boolean;
}

export interface SheetDatabasePayload {
  teamRules: TeamRule[];
  titleRules: TitleRule[];
}

export interface LoadedSheetResult extends SheetDatabasePayload {
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl: string;
  hasTeamsSheet: boolean;
  hasTitlesSheet: boolean;
  sheetNames: string[];
}

const app = getApps().length > 0 ? getApp() : initializeApp(firebaseConfig);
const auth = getAuth(app);

const provider = new GoogleAuthProvider();
SCOPES.forEach((scope) => provider.addScope(scope));
provider.setCustomParameters({
  include_granted_scopes: "true",
});

// Cache OAuth access token strictly in memory (never in localStorage/sessionStorage).
let isSigningIn = false;
let cachedAccessToken: string | null = null;
let authUnsubscribe: (() => void) | null = null;

function mapUserSnapshot(user: User | null): AuthSnapshot["user"] {
  if (!user) return null;
  return {
    uid: user.uid,
    displayName: user.displayName || user.email || "ผู้ใช้งาน Google",
    email: user.email || "",
    photoURL: user.photoURL || "",
  };
}

export function initGoogleAuth(
  onChange: (snapshot: AuthSnapshot) => void
): () => void {
  if (authUnsubscribe) {
    authUnsubscribe();
  }
  authUnsubscribe = onAuthStateChanged(auth, (user) => {
    if (user) {
      if (!cachedAccessToken && !isSigningIn) {
        cachedAccessToken = null;
      }
      onChange({
        user: mapUserSnapshot(user),
        hasToken: Boolean(cachedAccessToken),
      });
    } else {
      cachedAccessToken = null;
      onChange({
        user: null,
        hasToken: false,
      });
    }
  });
  return authUnsubscribe;
}

export async function signInWithGoogleSheets(): Promise<AuthSnapshot> {
  isSigningIn = true;
  try {
    const result = await signInWithPopup(auth, provider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error(
        "ไม่สามารถรับสิทธิ์เข้าถึง Google Sheets จากบัญชีที่เลือกได้ กรุณาลองใหม่อีกครั้ง"
      );
    }
    cachedAccessToken = credential.accessToken;
    return {
      user: mapUserSnapshot(result.user),
      hasToken: true,
    };
  } finally {
    isSigningIn = false;
  }
}

export async function signOutGoogleSheets(): Promise<void> {
  cachedAccessToken = null;
  await signOut(auth);
}

export function getInMemoryAccessToken(): string | null {
  return cachedAccessToken;
}

export function clearInMemoryAccessToken(): void {
  cachedAccessToken = null;
}

export function extractSpreadsheetId(input: string): string {
  const trimmed = String(input || "").trim();
  if (!trimmed) return "";
  const urlMatch = trimmed.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  if (urlMatch && urlMatch[1]) {
    return urlMatch[1];
  }
  if (/^[a-zA-Z0-9-_]{20,}$/.test(trimmed)) {
    return trimmed;
  }
  return "";
}

async function sheetsFetch<T>(
  url: string,
  options: RequestInit = {}
): Promise<T> {
  const token = cachedAccessToken;
  if (!token) {
    const err = new Error("กรุณาเข้าสู่ระบบด้วย Google เพื่อเชื่อมต่อ Google Sheets");
    (err as Error & { code?: string }).code = "NO_TOKEN";
    throw err;
  }

  const headers = new Headers(options.headers || {});
  headers.set("Authorization", `Bearer ${token}`);
  if (options.body && !headers.has("Content-Type")) {
    headers.set("Content-Type", "application/json");
  }

  const response = await fetch(url, {
    ...options,
    headers,
  });

  if (response.status === 401) {
    cachedAccessToken = null;
    const err = new Error(
      "เซสชันเชื่อมต่อ Google Sheets หมดอายุ กรุณากดปุ่ม Sign in with Google ใหม่อีกครั้ง"
    );
    (err as Error & { code?: string }).code = "TOKEN_EXPIRED";
    throw err;
  }

  const text = await response.text();
  let data: Record<string, unknown> = {};
  try {
    data = text ? (JSON.parse(text) as Record<string, unknown>) : {};
  } catch {
    data = {};
  }

  if (!response.ok) {
    const apiErr = data.error as { message?: string } | undefined;
    const message =
      apiErr?.message || `Google Sheets API error (HTTP ${response.status})`;
    throw new Error(message);
  }

  return data as T;
}

const TEAMS_SHEET_NAME = "Teams";
const TITLES_SHEET_NAME = "ExcludedTitles";

const TEAMS_HEADER = [
  "id",
  "pattern",
  "teamType",
  "enabled",
  "note",
  "updatedAt",
];

const TITLES_HEADER = [
  "id",
  "titlePattern",
  "enabled",
  "note",
  "updatedAt",
];

function parseBooleanCell(val: unknown, fallback = true): boolean {
  if (typeof val === "boolean") return val;
  const s = String(val ?? "").trim().toLowerCase();
  if (!s) return fallback;
  if (s === "false" || s === "0" || s === "no" || s === "ปิด" || s === "off") {
    return false;
  }
  return true;
}

function normalizeTeamTypeCell(val: unknown): TeamRuleType {
  const s = String(val ?? "").trim().toLowerCase();
  if (
    s === "non_relax" ||
    s === "non-relax" ||
    s === "not_relax" ||
    s === "ไม่รีแลค"
  ) {
    return "non_relax";
  }
  if (s === "relax_separate" || s === "separate" || s === "แยกชื่อทีม") {
    return "relax_separate";
  }
  return "relax_grouped";
}

function serializeTeamRows(teamRules: TeamRule[]): string[][] {
  const nowIso = new Date().toISOString();
  const rows = teamRules
    .filter((r) => String(r.pattern || "").trim() !== "")
    .map((r, idx) => [
      String(r.id || `team_${idx + 1}`),
      String(r.pattern || "").trim(),
      normalizeTeamTypeCell(r.teamType),
      r.enabled ? "TRUE" : "FALSE",
      String(r.note || "").trim(),
      String(r.updatedAt || nowIso),
    ]);
  return [TEAMS_HEADER, ...rows];
}

function serializeTitleRows(titleRules: TitleRule[]): string[][] {
  const nowIso = new Date().toISOString();
  const rows = titleRules
    .filter((r) => String(r.titlePattern || "").trim() !== "")
    .map((r, idx) => [
      String(r.id || `title_${idx + 1}`),
      String(r.titlePattern || "").trim(),
      r.enabled ? "TRUE" : "FALSE",
      String(r.note || "").trim(),
      String(r.updatedAt || nowIso),
    ]);
  return [TITLES_HEADER, ...rows];
}

function parseTeamRows(values: string[][] | undefined): TeamRule[] {
  if (!values || values.length === 0) return [];
  const headerRow = values[0].map((c) => String(c || "").trim().toLowerCase());
  const hasHeader =
    headerRow.includes("pattern") || headerRow.includes("teamtype");
  const startIdx = hasHeader ? 1 : 0;

  const idIdx = hasHeader ? headerRow.indexOf("id") : 0;
  const patIdx = hasHeader ? headerRow.indexOf("pattern") : 1;
  const typeIdx = hasHeader ? headerRow.indexOf("teamtype") : 2;
  const enabledIdx = hasHeader ? headerRow.indexOf("enabled") : 3;
  const noteIdx = hasHeader ? headerRow.indexOf("note") : 4;
  const updatedIdx = hasHeader ? headerRow.indexOf("updatedat") : 5;

  const parsed: TeamRule[] = [];
  for (let i = startIdx; i < values.length; i++) {
    const row = values[i] || [];
    const pattern = String(row[patIdx >= 0 ? patIdx : 1] ?? "").trim();
    if (!pattern) continue;
    parsed.push({
      id:
        String(row[idIdx >= 0 ? idIdx : 0] ?? "").trim() ||
        `team_${i}_${Date.now()}`,
      pattern,
      teamType: normalizeTeamTypeCell(row[typeIdx >= 0 ? typeIdx : 2]),
      enabled: parseBooleanCell(row[enabledIdx >= 0 ? enabledIdx : 3], true),
      note: String(row[noteIdx >= 0 ? noteIdx : 4] ?? "").trim(),
      updatedAt: String(row[updatedIdx >= 0 ? updatedIdx : 5] ?? "").trim(),
    });
  }
  return parsed;
}

function parseTitleRows(values: string[][] | undefined): TitleRule[] {
  if (!values || values.length === 0) return [];
  const headerRow = values[0].map((c) => String(c || "").trim().toLowerCase());
  const hasHeader =
    headerRow.includes("titlepattern") || headerRow.includes("title");
  const startIdx = hasHeader ? 1 : 0;

  const idIdx = hasHeader ? headerRow.indexOf("id") : 0;
  const patIdx = hasHeader
    ? headerRow.indexOf("titlepattern") >= 0
      ? headerRow.indexOf("titlepattern")
      : headerRow.indexOf("title")
    : 1;
  const enabledIdx = hasHeader ? headerRow.indexOf("enabled") : 2;
  const noteIdx = hasHeader ? headerRow.indexOf("note") : 3;
  const updatedIdx = hasHeader ? headerRow.indexOf("updatedat") : 4;

  const parsed: TitleRule[] = [];
  for (let i = startIdx; i < values.length; i++) {
    const row = values[i] || [];
    const titlePattern = String(row[patIdx >= 0 ? patIdx : 1] ?? "").trim();
    if (!titlePattern) continue;
    parsed.push({
      id:
        String(row[idIdx >= 0 ? idIdx : 0] ?? "").trim() ||
        `title_${i}_${Date.now()}`,
      titlePattern,
      enabled: parseBooleanCell(row[enabledIdx >= 0 ? enabledIdx : 2], true),
      note: String(row[noteIdx >= 0 ? noteIdx : 3] ?? "").trim(),
      updatedAt: String(row[updatedIdx >= 0 ? updatedIdx : 4] ?? "").trim(),
    });
  }
  return parsed;
}

interface SpreadsheetMetadataResponse {
  spreadsheetId: string;
  spreadsheetUrl?: string;
  properties?: { title?: string };
  sheets?: Array<{ properties?: { sheetId?: number; title?: string } }>;
}

export async function createSettingsSpreadsheet(
  payload: SheetDatabasePayload,
  title = "ระบบติดตามปิดงาน - ฐานข้อมูลตั้งค่า"
): Promise<{
  spreadsheetId: string;
  spreadsheetUrl: string;
  spreadsheetTitle: string;
}> {
  const created = await sheetsFetch<SpreadsheetMetadataResponse>(
    "https://sheets.googleapis.com/v4/spreadsheets",
    {
      method: "POST",
      body: JSON.stringify({
        properties: {
          title,
          locale: "th_TH",
        },
        sheets: [
          {
            properties: {
              title: TEAMS_SHEET_NAME,
              gridProperties: { frozenRowCount: 1 },
            },
          },
          {
            properties: {
              title: TITLES_SHEET_NAME,
              gridProperties: { frozenRowCount: 1 },
            },
          },
        ],
      }),
    }
  );

  const spreadsheetId = created.spreadsheetId;
  const spreadsheetUrl =
    created.spreadsheetUrl ||
    `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`;

  await sheetsFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    {
      method: "POST",
      body: JSON.stringify({
        valueInputOption: "RAW",
        data: [
          {
            range: `${TEAMS_SHEET_NAME}!A1`,
            majorDimension: "ROWS",
            values: serializeTeamRows(payload.teamRules),
          },
          {
            range: `${TITLES_SHEET_NAME}!A1`,
            majorDimension: "ROWS",
            values: serializeTitleRows(payload.titleRules),
          },
        ],
      }),
    }
  );

  return {
    spreadsheetId,
    spreadsheetUrl,
    spreadsheetTitle: created.properties?.title || title,
  };
}

export async function loadSettingsFromSpreadsheet(
  spreadsheetId: string
): Promise<LoadedSheetResult> {
  const cleanId = extractSpreadsheetId(spreadsheetId) || spreadsheetId.trim();
  if (!cleanId) {
    throw new Error("กรุณาระบุลิงก์หรือ Spreadsheet ID ของ Google Sheets");
  }

  const meta = await sheetsFetch<SpreadsheetMetadataResponse>(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(cleanId)}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets.properties.title`
  );

  const sheetNames = (meta.sheets || [])
    .map((s) => s.properties?.title || "")
    .filter(Boolean);

  const hasTeamsSheet = sheetNames.includes(TEAMS_SHEET_NAME);
  const hasTitlesSheet = sheetNames.includes(TITLES_SHEET_NAME);

  const ranges: string[] = [];
  if (hasTeamsSheet) ranges.push(`${TEAMS_SHEET_NAME}!A1:F`);
  if (hasTitlesSheet) ranges.push(`${TITLES_SHEET_NAME}!A1:E`);

  let teamRules: TeamRule[] = [];
  let titleRules: TitleRule[] = [];

  if (ranges.length > 0) {
    const query = ranges
      .map((r) => `ranges=${encodeURIComponent(r)}`)
      .join("&");
    const batch = await sheetsFetch<{
      valueRanges?: Array<{ range?: string; values?: string[][] }>;
    }>(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(cleanId)}/values:batchGet?${query}`
    );

    const valueRanges = batch.valueRanges || [];
    valueRanges.forEach((vr) => {
      const rng = vr.range || "";
      if (rng.startsWith(`${TEAMS_SHEET_NAME}!`) || rng.startsWith(`'${TEAMS_SHEET_NAME}'!`)) {
        teamRules = parseTeamRows(vr.values);
      } else if (
        rng.startsWith(`${TITLES_SHEET_NAME}!`) ||
        rng.startsWith(`'${TITLES_SHEET_NAME}'!`)
      ) {
        titleRules = parseTitleRows(vr.values);
      }
    });
  }

  return {
    spreadsheetId: meta.spreadsheetId || cleanId,
    spreadsheetTitle: meta.properties?.title || "Google Sheets Database",
    spreadsheetUrl:
      meta.spreadsheetUrl ||
      `https://docs.google.com/spreadsheets/d/${cleanId}/edit`,
    hasTeamsSheet,
    hasTitlesSheet,
    sheetNames,
    teamRules,
    titleRules,
  };
}

export async function saveSettingsToSpreadsheet(
  spreadsheetId: string,
  payload: SheetDatabasePayload
): Promise<{
  spreadsheetId: string;
  spreadsheetTitle: string;
  spreadsheetUrl: string;
}> {
  const cleanId = extractSpreadsheetId(spreadsheetId) || spreadsheetId.trim();
  if (!cleanId) {
    throw new Error("ไม่พบ Spreadsheet ID ที่ต้องการบันทึก");
  }

  const meta = await sheetsFetch<SpreadsheetMetadataResponse>(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(cleanId)}?fields=spreadsheetId,spreadsheetUrl,properties.title,sheets.properties.title`
  );

  const existingNames = new Set(
    (meta.sheets || []).map((s) => s.properties?.title || "").filter(Boolean)
  );

  const addSheetRequests: Array<{
    addSheet: {
      properties: { title: string; gridProperties: { frozenRowCount: number } };
    };
  }> = [];

  if (!existingNames.has(TEAMS_SHEET_NAME)) {
    addSheetRequests.push({
      addSheet: {
        properties: {
          title: TEAMS_SHEET_NAME,
          gridProperties: { frozenRowCount: 1 },
        },
      },
    });
  }
  if (!existingNames.has(TITLES_SHEET_NAME)) {
    addSheetRequests.push({
      addSheet: {
        properties: {
          title: TITLES_SHEET_NAME,
          gridProperties: { frozenRowCount: 1 },
        },
      },
    });
  }

  if (addSheetRequests.length > 0) {
    await sheetsFetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(cleanId)}:batchUpdate`,
      {
        method: "POST",
        body: JSON.stringify({ requests: addSheetRequests }),
      }
    );
  }

  await sheetsFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(cleanId)}/values:batchClear`,
    {
      method: "POST",
      body: JSON.stringify({
        ranges: [`${TEAMS_SHEET_NAME}!A1:F`, `${TITLES_SHEET_NAME}!A1:E`],
      }),
    }
  );

  await sheetsFetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${encodeURIComponent(cleanId)}/values:batchUpdate`,
    {
      method: "POST",
      body: JSON.stringify({
        valueInputOption: "RAW",
        data: [
          {
            range: `${TEAMS_SHEET_NAME}!A1`,
            majorDimension: "ROWS",
            values: serializeTeamRows(payload.teamRules),
          },
          {
            range: `${TITLES_SHEET_NAME}!A1`,
            majorDimension: "ROWS",
            values: serializeTitleRows(payload.titleRules),
          },
        ],
      }),
    }
  );

  return {
    spreadsheetId: meta.spreadsheetId || cleanId,
    spreadsheetTitle: meta.properties?.title || "Google Sheets Database",
    spreadsheetUrl:
      meta.spreadsheetUrl ||
      `https://docs.google.com/spreadsheets/d/${cleanId}/edit`,
  };
}

declare global {
  interface Window {
    GoogleSheetsSettingsDb?: {
      SCOPES: string[];
      initGoogleAuth: typeof initGoogleAuth;
      signInWithGoogleSheets: typeof signInWithGoogleSheets;
      signOutGoogleSheets: typeof signOutGoogleSheets;
      getInMemoryAccessToken: typeof getInMemoryAccessToken;
      clearInMemoryAccessToken: typeof clearInMemoryAccessToken;
      extractSpreadsheetId: typeof extractSpreadsheetId;
      createSettingsSpreadsheet: typeof createSettingsSpreadsheet;
      loadSettingsFromSpreadsheet: typeof loadSettingsFromSpreadsheet;
      saveSettingsToSpreadsheet: typeof saveSettingsToSpreadsheet;
    };
  }
}

window.GoogleSheetsSettingsDb = {
  SCOPES,
  initGoogleAuth,
  signInWithGoogleSheets,
  signOutGoogleSheets,
  getInMemoryAccessToken,
  clearInMemoryAccessToken,
  extractSpreadsheetId,
  createSettingsSpreadsheet,
  loadSettingsFromSpreadsheet,
  saveSettingsToSpreadsheet,
};

window.dispatchEvent(new Event("googleSheetsDbReady"));
