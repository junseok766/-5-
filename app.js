/**
 * app.js
 * - 페이지 진입 시 기본 데이터(통합중분류) 자동 로딩 (Sample_IO 방식)
 * - 분류 변경 시 즉시 자동 재로딩 및 로컬 엑셀(.xlsx) 업로드 지원
 * - 국산/총 생산유발계수, 부가가치유발계수, 영향력·감응도계수 정확한 산출
 */

document.addEventListener("DOMContentLoaded", () => {
  const scaleSelect = document.getElementById("scaleSelect");
  const btnLoadServer = document.getElementById("btnLoadServer");
  const btnTriggerExcel = document.getElementById("btnTriggerExcel");
  const excelFileInput = document.getElementById("excelFileInput");
  const statusBanner = document.getElementById("statusBanner");

  const sheetSelect = document.getElementById("sheetSelect");
  const sectorSearchInput = document.getElementById("sectorSearchInput");
  const sectorSelect = document.getElementById("sectorSelect");
  const currentUnitBadge = document.getElementById("currentUnitBadge");
  const previewTbody = document.getElementById("previewTbody");

  const shockAmountInput = document.getElementById("shockAmount");
  const coeffTypeSelect = document.getElementById("coeffType");
  const btnRunAnalysis = document.getElementById("btnRunAnalysis");

  function setStatus(type, htmlMsg) {
    statusBanner.className = `status-banner ${type}`;
    statusBanner.innerHTML = htmlMsg;
  }

  async function triggerServerLoad(scale) {
    btnLoadServer.disabled = true;
    setStatus("info", `⏳ <strong>${SCALE_LABELS[scale]}</strong> 데이터를 자동으로 불러오는 중입니다...`);

    try {
      const store = await loadServerData(scale);
      onDataLoaded(
        store,
        `데이터 준비 완료: <strong>2023년 산업연관표(연장표) · ${SCALE_LABELS[scale]}</strong> (${store.sectors.length}개 부문, ${Object.keys(store.sheets).length}개 표)`
      );
      runSimulation(); // 로딩 즉시 초기 시뮬레이션 결과 표시
    } catch (err) {
      setStatus("error", `❌ <strong>데이터 로딩 오류:</strong> ${err.message}`);
    } finally {
      btnLoadServer.disabled = false;
    }
  }

  // 1. 버튼 클릭 및 분류 체계 변경 시 즉시 로딩
  btnLoadServer.addEventListener("click", () => triggerServerLoad(scaleSelect.value));
  scaleSelect.addEventListener("change", () => {
    if (window.IOStore.sourceType !== "excel") {
      triggerServerLoad(scaleSelect.value);
    }
  });

  // 2. 로컬 엑셀(.xlsx) 직접 업로드
  btnTriggerExcel.addEventListener("click", () => excelFileInput.click());
  excelFileInput.addEventListener("change", async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const scale = scaleSelect.value;
    setStatus("info", `⏳ 엑셀 파일(<strong>${file.name}</strong>)을 분석하는 중입니다...`);

    try {
      const store = await loadExcelFile(file, scale);
      onDataLoaded(
        store,
        `엑셀 로딩 완료: <strong>${file.name}</strong> (${store.sectors.length}개 산업 부문, ${Object.keys(store.sheets).length}개 시트)`
      );
      runSimulation();
    } catch (err) {
      setStatus("error", `❌ <strong>엑셀 파싱 오류:</strong> ${err.message}`);
    }
  });

  function onDataLoaded(store, successMessage) {
    setStatus("success", `✅ ${successMessage}`);

    sheetSelect.innerHTML = "";
    Object.entries(store.sheets).forEach(([id, sheet]) => {
      const opt = document.createElement("option");
      opt.value = id;
      opt.textContent = `[${id.toUpperCase()}] ${sheet.meta.title} (${sheet.meta.unit})`;
      sheetSelect.appendChild(opt);
    });

    // 기본 미리보기 시트를 생산유발계수(s06) 또는 총거래표(s00)로 설정
    if (store.sheets.s06) sheetSelect.value = "s06";

    sheetSelect.disabled = false;
    sectorSearchInput.disabled = false;
    sectorSelect.disabled = false;
    btnRunAnalysis.disabled = false;

    renderSectorDropdown(store.sectors, "");
    renderSheetPreview();
  }

  sectorSearchInput.addEventListener("input", (e) => {
    const keyword = e.target.value.trim().toLowerCase();
    renderSectorDropdown(window.IOStore.sectors, keyword);
    renderSheetPreview(keyword);
  });

  sheetSelect.addEventListener("change", () => {
    renderSheetPreview(sectorSearchInput.value.trim().toLowerCase());
  });

  function renderSectorDropdown(sectors, keyword) {
    const filtered = keyword
      ? sectors.filter(
          (s) => s.code.toLowerCase().includes(keyword) || s.name.toLowerCase().includes(keyword)
        )
      : sectors;

    sectorSelect.innerHTML = "";
    if (filtered.length === 0) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = "검색 결과 없음";
      sectorSelect.appendChild(opt);
      return;
    }

    filtered.forEach((s) => {
      const origIndex = window.IOStore.sectors.findIndex(
        (item) => item.code === s.code && item.name === s.name
      );
      const opt = document.createElement("option");
      opt.value = origIndex;
      opt.textContent = `[${s.code}] ${s.name}`;
      sectorSelect.appendChild(opt);
    });
  }

  function renderSheetPreview(keyword = "") {
    const sheetId = sheetSelect.value;
    const sheet = window.IOStore.sheets[sheetId];
    if (!sheet) return;

    currentUnitBadge.textContent = `현재 시트 단위: ${sheet.meta.unit}`;
    previewTbody.innerHTML = "";

    const rowsToRender = [];
    sheet.sectors.forEach((sec, rIdx) => {
      if (
        keyword &&
        !sec.code.toLowerCase().includes(keyword) &&
        !sec.name.toLowerCase().includes(keyword)
      ) {
        return;
      }
      const rowVals = sheet.matrix[rIdx] || [];
      // 정방행렬이면 대각 원소(자기부문 투입/유발), 최종수요 항목별 표(s09~s11)면 마지막 열(최종수요계) 표시
      const isSquare = rowVals.length === sheet.sectors.length;
      const displayVal = isSquare
        ? (typeof rowVals[rIdx] === "number" ? rowVals[rIdx] : 0)
        : (rowVals[rowVals.length - 1] ?? 0);

      rowsToRender.push({ sec, displayVal });
    });

    if (rowsToRender.length === 0) {
      previewTbody.innerHTML = `<tr><td colspan="4" class="empty-cell">검색 조건에 일치하는 산업이 없습니다.</td></tr>`;
      return;
    }

    rowsToRender.slice(0, 150).forEach(({ sec, displayVal }) => {
      const tr = document.createElement("tr");
      const formatted = sheet.meta.unit.includes("백만 원")
        ? Math.round(displayVal).toLocaleString("ko-KR")
        : Number(displayVal).toFixed(4);

      tr.innerHTML = `
        <td><code>${sec.code}</code></td>
        <td>${sec.name}</td>
        <td class="num">${formatted}</td>
        <td>${sheet.meta.unit}</td>
      `;
      previewTbody.appendChild(tr);
    });
  }

  btnRunAnalysis.addEventListener("click", runSimulation);
  sectorSelect.addEventListener("change", runSimulation);
  coeffTypeSelect.addEventListener("change", runSimulation);

  function runSimulation() {
    const targetIdx = Number(sectorSelect.value);
    const shock = Number(shockAmountInput.value) || 0;
    const mode = coeffTypeSelect.value;

    if (Number.isNaN(targetIdx) || shock <= 0 || !window.IOStore.sectors.length) {
      return;
    }

    const leontiefMatrix = getLeontiefMatrix(mode);
    if (!leontiefMatrix) {
      alert("생산유발계수표를 구성할 수 있는 데이터가 부족합니다.");
      return;
    }

    const n = window.IOStore.sectors.length;
    const colCoeffs = [];
    let colSum = 0;
    for (let i = 0; i < n; i++) {
      const val = Number(leontiefMatrix[i]?.[targetIdx]) || 0;
      colCoeffs.push(val);
      colSum += val;
    }

    let grandTotal = 0;
    let rowSumTarget = 0;
    for (let i = 0; i < n; i++) {
      for (let j = 0; j < n; j++) {
        const v = Number(leontiefMatrix[i]?.[j]) || 0;
        grandTotal += v;
        if (i === targetIdx) rowSumTarget += v;
      }
    }
    const avgLeontief = grandTotal / (n * n);
    const backwardIndex = (colSum / n) / avgLeontief;
    const forwardIndex = (rowSumTarget / n) / avgLeontief;

    // 부가가치유발계수 (s08) 열합계
    const vaSheet = window.IOStore.sheets.s08;
    let vaCoeffSum = 0;
    if (vaSheet && vaSheet.matrix) {
      for (let i = 0; i < n; i++) {
        vaCoeffSum += Number(vaSheet.matrix[i]?.[targetIdx]) || 0;
      }
    }

    const totalProdImpact = colSum * shock;
    const totalVaImpact = vaCoeffSum * shock;

    document.getElementById("kpiProdCoeff").textContent = `${colSum.toFixed(4)} 계수`;
    document.getElementById("kpiProdImpact").textContent = `${Math.round(totalProdImpact).toLocaleString("ko-KR")} 백만 원`;
    document.getElementById("kpiVaImpact").textContent = `${Math.round(totalVaImpact).toLocaleString("ko-KR")} 백만 원`;
    document.getElementById("kpiBackward").textContent = `${backwardIndex.toFixed(3)} 지수`;
    document.getElementById("kpiForward").textContent = `${forwardIndex.toFixed(3)} 지수`;

    const ranked = colCoeffs
      .map((coeff, idx) => ({
        sector: window.IOStore.sectors[idx],
        coeff,
        impact: coeff * shock,
        share: colSum > 0 ? (coeff / colSum) * 100 : 0
      }))
      .sort((a, b) => b.impact - a.impact)
      .slice(0, 15);

    const impactTbody = document.getElementById("impactTbody");
    impactTbody.innerHTML = "";
    ranked.forEach((item, rankIdx) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `
        <td>${rankIdx + 1}</td>
        <td><code>${item.sector.code}</code></td>
        <td>${item.sector.name}</td>
        <td class="num">${item.coeff.toFixed(4)}</td>
        <td class="num">${Math.round(item.impact).toLocaleString("ko-KR")} 백만 원</td>
        <td class="num">${item.share.toFixed(2)}%</td>
      `;
      impactTbody.appendChild(tr);
    });
  }

  function getLeontiefMatrix(mode) {
    const sheets = window.IOStore.sheets;
    // 한국은행 2023 연장표 기준: s06이 국산 생산유발계수 (I-Ad)^-1
    if (mode === "domestic" && sheets.s06?.matrix) {
      return sheets.s06.matrix;
    }

    // 총거래 기준(I-A)^-1 은 총투입계수(s03)로부터 역행렬 산출
    const inputCoeffKey = mode === "domestic" ? "s05" : "s03";
    const A = sheets[inputCoeffKey]?.matrix || sheets.s06?.matrix || Object.values(sheets)[0]?.matrix;
    if (!A) return null;

    if (A === sheets.s06?.matrix) return A;

    const n = window.IOStore.sectors.length;
    const IminusA = Array.from({ length: n }, (_, i) =>
      Array.from({ length: n }, (_, j) => (i === j ? 1 : 0) - (Number(A[i]?.[j]) || 0))
    );
    return invertMatrix(IminusA);
  }

  function invertMatrix(M) {
    const n = M.length;
    const aug = M.map((row, i) => [
      ...row,
      ...Array.from({ length: n }, (_, j) => (i === j ? 1 : 0))
    ]);

    for (let i = 0; i < n; i++) {
      let maxRow = i;
      for (let k = i + 1; k < n; k++) {
        if (Math.abs(aug[k][i]) > Math.abs(aug[maxRow][i])) maxRow = k;
      }
      [aug[i], aug[maxRow]] = [aug[maxRow], aug[i]];

      const pivot = aug[i][i] || 1e-12;
      for (let j = 0; j < 2 * n; j++) aug[i][j] /= pivot;

      for (let k = 0; k < n; k++) {
        if (k !== i) {
          const factor = aug[k][i];
          for (let j = 0; j < 2 * n; j++) aug[k][j] -= factor * aug[i][j];
        }
      }
    }
    return aug.map((row) => row.slice(n));
  }

  // 페이지 진입 즉시 기본 데이터(통합중분류) 자동 로드
  triggerServerLoad(scaleSelect.value);
});
