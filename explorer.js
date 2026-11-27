/**
 * explorer.js
 * - 한국은행 「2023년 산업연관표(연장표)」 JSON(rows/columns/values) 및 엑셀(.xlsx) 파서
 * - 실제 s00~s11 시트 구조 및 집계 행(9000번대 코드) 자동 분리
 */

const SHEET_METADATA = {
  s00: { title: "A표_총거래표(생산자)", unit: "백만 원", type: "matrix" },
  s01: { title: "A표_수입거래표(생산자)", unit: "백만 원", type: "matrix" },
  s02: { title: "A표_국산거래표(생산자)", unit: "백만 원", type: "matrix" },
  s03: { title: "총투입계수(A)", unit: "무차원 계수", type: "coeff" },
  s04: { title: "수입투입계수(Am)", unit: "무차원 계수", type: "coeff" },
  s05: { title: "국산투입계수(Ad)", unit: "무차원 계수", type: "coeff" },
  s06: { title: "생산유발계수 (I-Ad)⁻¹", unit: "무차원 계수", type: "leontief_domestic" },
  s07: { title: "수입유발계수", unit: "무차원 계수", type: "imp_coeff" },
  s08: { title: "부가가치유발계수", unit: "무차원 계수", type: "va_coeff" },
  s09: { title: "최종수요 항목별 생산유발액", unit: "백만 원", type: "fd_impact" },
  s10: { title: "최종수요 항목별 수입유발액", unit: "백만 원", type: "fd_impact" },
  s11: { title: "최종수요 항목별 부가가치유발액", unit: "백만 원", type: "fd_impact" }
};

const SCALE_LABELS = {
  large: "통합대분류 (33부문)",
  medium: "통합중분류 (83부문)",
  small: "통합소분류 (165부문)",
  basic: "기본부문 (380부문)"
};

// 한국은행 표준 집계 행/열 코드 판별 (9000번대 코드 및 합계 명칭 제외)
function isSummaryCodeOrName(code, name) {
  const c = String(code ?? "").trim();
  const n = String(name ?? "").trim();
  if (/^9\d{3}$/.test(c)) return true;
  if (/^(중간투입계|피용자보수|영업잉여|고정자본소모|생산세|부가가치계|총투입계|중간수요계|최종수요계|총수요계|총공급계|열합|행합|영향력계수|감응도계수|구성비|유발계수)/.test(n)) {
    return true;
  }
  return false;
}

window.IOStore = {
  scale: "medium",
  sourceType: null,
  manifest: null,
  sheets: {},
  sectors: []
};

function resolveDataBaseUrl() {
  const currentUrl = new URL(window.location.href);
  const dirPath = currentUrl.pathname.endsWith("/")
    ? currentUrl.pathname
    : currentUrl.pathname.substring(0, currentUrl.pathname.lastIndexOf("/") + 1);
  return `${currentUrl.origin}${dirPath}data/io/`;
}

async function fetchJsonSafe(url) {
  const res = await fetch(url, { cache: "no-store" });
  if (!res.ok) {
    throw new Error(`HTTP ${res.status} (${url})`);
  }
  return await res.json();
}

async function loadServerData(scale) {
  const baseUrl = resolveDataBaseUrl();
  const manifestUrl = `${baseUrl}manifest.json`;

  let manifest = null;
  try {
    manifest = await fetchJsonSafe(manifestUrl);
  } catch (err) {
    throw new Error(
      `경로 접근 실패: [${manifestUrl}]를 불러올 수 없습니다. ` +
      `저장소 루트(/)에 index.html과 data/io/ 폴더가 있는지 확인하세요. (${err.message})`
    );
  }

  const targetSheets = ["s00", "s01", "s02", "s03", "s04", "s05", "s06", "s07", "s08", "s09", "s10", "s11"];
  const loadedSheets = {};

  await Promise.all(
    targetSheets.map(async (sheetId) => {
      const sheetUrl = `${baseUrl}${scale}/${sheetId}.json`;
      try {
        const raw = await fetchJsonSafe(sheetUrl);
        loadedSheets[sheetId] = normalizeSheetJson(raw, sheetId);
      } catch (e) {
        console.warn(`시트 ${sheetId} 생략됨:`, e.message);
      }
    })
  );

  if (Object.keys(loadedSheets).length === 0) {
    throw new Error(`${SCALE_LABELS[scale]}의 JSON 시트 파일을 찾을 수 없습니다.`);
  }

  const baseSheet = loadedSheets.s06 || loadedSheets.s02 || loadedSheets.s00 || Object.values(loadedSheets)[0];

  window.IOStore = {
    scale,
    sourceType: "server",
    manifest,
    sheets: loadedSheets,
    sectors: baseSheet.sectors
  };

  return window.IOStore;
}

function normalizeSheetJson(raw, sheetId) {
  const defaultMeta = SHEET_METADATA[sheetId] || { title: sheetId, unit: "백만 원" };
  const title = raw.sheet || raw.title || defaultMeta.title;
  const rawUnit = String(raw.unit || defaultMeta.unit);
  const unit = rawUnit.includes("백만") ? "백만 원" : rawUnit.includes("계수") ? "무차원 계수" : defaultMeta.unit;

  const rawRows = Array.isArray(raw.rows) ? raw.rows : [];
  const rawCols = Array.isArray(raw.columns) ? raw.columns : [];
  const rawValues = Array.isArray(raw.values) ? raw.values : [];

  const sectors = [];
  const sectorRowIndices = [];

  rawRows.forEach((r, idx) => {
    const code = String(r.code ?? idx + 1).trim();
    const name = String(r.name ?? `부문 ${idx + 1}`).replace(/\s+/g, " ").trim();
    if (!isSummaryCodeOrName(code, name)) {
      sectors.push({ code, name });
      sectorRowIndices.push(idx);
    }
  });

  // 열(Column) 역시 산업 부문 열만 추출 (s09~s11 최종수요 항목별 표는 전체 열 유지)
  const sectorColIndices = [];
  const colHeaders = [];
  rawCols.forEach((c, idx) => {
    const code = String(c.code ?? idx + 1).trim();
    const name = String(c.name ?? `열 ${idx + 1}`).replace(/\s+/g, " ").trim();
    colHeaders.push({ code, name });
    if (!isSummaryCodeOrName(code, name)) {
      sectorColIndices.push(idx);
    }
  });

  const isSquareMatrix = sectorColIndices.length === sectors.length && sectors.length > 0;
  const matrix = sectorRowIndices.map((rIdx) => {
    const rowArr = rawValues[rIdx] || [];
    if (isSquareMatrix) {
      return sectorColIndices.map((cIdx) => Number(rowArr[cIdx]) || 0);
    }
    return rowArr.map((v) => Number(v) || 0);
  });

  return {
    sheetId,
    meta: { title, unit },
    sectors,
    colHeaders: isSquareMatrix ? sectors : colHeaders,
    matrix,
    rawRows,
    rawCols,
    rawValues
  };
}

async function loadExcelFile(file, scale) {
  const arrayBuffer = await file.arrayBuffer();
  const workbook = XLSX.read(arrayBuffer, { type: "array" });
  const loadedSheets = {};

  workbook.SheetNames.forEach((sheetName, idx) => {
    const ws = workbook.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
    if (!rows || rows.length < 7) return;

    // 한국은행 엑셀 표준: Row 4에 열 코드, Row 5에 열 명칭, Row 6부터 데이터 시작
    let dataStartIdx = rows.findIndex(
      (r, rIdx) => rIdx >= 4 && r && r[0] !== null && r[1] !== null && !isSummaryCodeOrName(r[0], r[1]) && typeof r[2] === "number"
    );
    if (dataStartIdx < 0) dataStartIdx = 6;

    const codeRow = rows[dataStartIdx - 2] || [];
    const nameRow = rows[dataStartIdx - 1] || [];
    const colHeaders = [];
    const sectorColIndices = [];

    for (let c = 2; c < Math.max(codeRow.length, nameRow.length); c++) {
      const cCode = codeRow[c] !== null ? String(codeRow[c]).trim() : String(c - 1);
      const cName = nameRow[c] !== null ? String(nameRow[c]).replace(/\s+/g, " ").trim() : "";
      if (!cName && !cCode) continue;
      colHeaders.push({ code: cCode, name: cName });
      if (!isSummaryCodeOrName(cCode, cName)) {
        sectorColIndices.push(c);
      }
    }

    const sectors = [];
    const rawMatrixRows = [];

    for (let i = dataStartIdx; i < rows.length; i++) {
      const r = rows[i];
      if (!r || r.length < 3) continue;
      const code = r[0] !== null ? String(r[0]).trim() : "";
      const name = r[1] !== null ? String(r[1]).replace(/\s+/g, " ").trim() : "";
      if (!name || isSummaryCodeOrName(code, name)) continue;

      sectors.push({ code: code || String(sectors.length + 1), name });
      rawMatrixRows.push(r);
    }

    if (sectors.length > 0) {
      const isSquare = sectorColIndices.length === sectors.length;
      const matrix = rawMatrixRows.map((r) => {
        if (isSquare) {
          return sectorColIndices.map((cIdx) => Number(String(r[cIdx] ?? 0).replace(/,/g, "")) || 0);
        }
        return r.slice(2).map((v) => Number(String(v ?? 0).replace(/,/g, "")) || 0);
      });

      const key = `s${String(idx).padStart(2, "0")}`;
      const guessedUnit = /계수/.test(sheetName) ? "무차원 계수" : "백만 원";

      loadedSheets[key] = {
        sheetId: key,
        meta: { title: sheetName, unit: guessedUnit },
        sectors,
        colHeaders: isSquare ? sectors : colHeaders,
        matrix
      };
    }
  });

  if (Object.keys(loadedSheets).length === 0) {
    throw new Error("엑셀 파일에서 유효한 투입산출표 행렬을 추출하지 못했습니다.");
  }

  const firstSheet = loadedSheets.s06 || loadedSheets.s00 || Object.values(loadedSheets)[0];
  window.IOStore = {
    scale,
    sourceType: "excel",
    manifest: { filename: file.name },
    sheets: loadedSheets,
    sectors: firstSheet.sectors
  };

  return window.IOStore;
}
