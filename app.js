(() => {
  'use strict';

  // --- State ---
  const state = {
    rawData: [],
    filteredData: [],
    sortedData: [],
    fileName: '부산시_2027년_달라지는_주요정책_세부.xlsx (샘플)',
    filters: {
      focuses: new Set(),
      task: 'ALL',
      types: new Set(),
      changeDir: 'ALL',
      search: '',
    },
    sort: {
      key: 'seq',
      dir: 'asc',
    },
    page: 1,
    pageSize: 15,
    heatmapMetric: 'count', // 'count' | 'b2027'
    topRankMode: 'b2027',   // 'b2027' | 'diffUp' | 'diffDown'
    scatterScale: 'value',  // 'value' | 'log'
  };

  // --- Color Palette ---
  const FOCUS_COLORS = ['#2563eb', '#059669', '#d97706', '#7c3aed', '#0284c7', '#db2777', '#0d9488'];
  const TYPE_COLORS = {
    '신규': '#2563eb',
    '확대': '#059669',
    '계속': '#64748b',
    '변경': '#d97706',
    '마무리': '#7c3aed',
  };

  // --- ECharts Instances ---
  const charts = {};

  // --- DOM Helpers ---
  const $ = (id) => document.getElementById(id);

  function fmtNum(val, decimals = 0) {
    if (val === null || val === undefined || Number.isNaN(val)) return '0';
    return Number(val).toLocaleString('ko-KR', {
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
    });
  }

  function fmtSigned(val) {
    const n = Number(val) || 0;
    if (n > 0) return `+${fmtNum(n)}`;
    if (n < 0) return `${fmtNum(n)}`;
    return '0';
  }

  function shortLabel(str, maxLen = 14) {
    if (!str) return '';
    const cleaned = str.replace(/^[①②③④⑤⑥⑦⑧⑨⑩]\s*/, '');
    return cleaned.length > maxLen ? cleaned.slice(0, maxLen) + '…' : cleaned;
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function showToast(msg) {
    const el = $('toast');
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => el.classList.add('hidden'), 3200);
  }

  // --- Excel Parsing ---
  function toNumber(v) {
    if (typeof v === 'number' && !Number.isNaN(v)) return v;
    if (v === null || v === undefined) return 0;
    const s = String(v).replace(/[,원억원%\s]/g, '').trim();
    if (!s || s === '-' || s === '신규') return 0;
    const n = Number(s);
    return Number.isNaN(n) ? 0 : n;
  }

  function parseExcelBuffer(buffer, fileName) {
    if (typeof XLSX === 'undefined') {
      showToast('엑셀 라이브러리를 불러오는 중입니다. 잠시 후 다시 시도해주세요.');
      return;
    }
    const wb = XLSX.read(buffer, { type: 'array' });
    const firstSheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: null });
    if (!rows || rows.length < 2) {
      showToast('유효한 데이터가 포함된 시트를 찾지 못했습니다.');
      return;
    }

    // Find header row
    let headerIdx = 0;
    for (let i = 0; i < Math.min(10, rows.length); i++) {
      const joined = (rows[i] || []).map((c) => String(c || '').replace(/\s+/g, '')).join('|');
      if (joined.includes('투자중점') && (joined.includes('주요사업명') || joined.includes('사업명'))) {
        headerIdx = i;
        break;
      }
    }

    const rawHeaders = (rows[headerIdx] || []).map((h) => String(h || '').replace(/\s+/g, ''));
    const findCol = (keywords, fallbackIdx) => {
      const idx = rawHeaders.findIndex((h) => keywords.some((k) => h.includes(k)));
      return idx >= 0 ? idx : fallbackIdx;
    };

    const col = {
      seq: findCol(['연번', '번호', 'No'], 0),
      focus: findCol(['투자중점'], 1),
      task: findCol(['중점추진과제', '추진과제'], 2),
      name: findCol(['주요사업명', '사업명'], 3),
      type: findCol(['구분'], 4),
      b2026: findCol(['2026', '당초'], 5),
      b2027: findCol(['2027', '예산안'], 6),
      diff: findCol(['증감액'], 7),
      rate: findCol(['증감률'], 8),
      detail: findCol(['세부내용', '내용'], 9),
    };

    const parsed = [];
    for (let i = headerIdx + 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r || r.every((cell) => cell === null || String(cell).trim() === '')) continue;

      const seqVal = r[col.seq];
      const focusVal = String(r[col.focus] ?? '').trim();
      const taskVal = String(r[col.task] ?? '').trim();
      const nameVal = String(r[col.name] ?? '').trim();
      const typeVal = String(r[col.type] ?? '').trim();

      // Skip total/summary rows
      if (
        focusVal === '합계' ||
        focusVal === '총계' ||
        ((seqVal === null || seqVal === '') && (nameVal.includes('합계') || taskVal.endsWith('건')))
      ) {
        continue;
      }
      if (!focusVal && !nameVal) continue;

      const b2026 = toNumber(r[col.b2026]);
      const b2027 = toNumber(r[col.b2027]);
      const diffRaw = r[col.diff];
      const diff = diffRaw !== null && diffRaw !== '' ? toNumber(diffRaw) : b2027 - b2026;

      const rateCell = r[col.rate];
      let rateRaw = null;
      let rateText = '-';
      if (typeof rateCell === 'number' && !Number.isNaN(rateCell)) {
        rateRaw = rateCell;
        const pct = Math.round(rateCell * 1000) / 10;
        rateText = pct > 0 ? `+${pct.toFixed(1)}%` : `${pct.toFixed(1)}%`;
      } else if (rateCell !== null && rateCell !== undefined && String(rateCell).trim() !== '') {
        const s = String(rateCell).trim();
        if (s.endsWith('%')) {
          const num = parseFloat(s.replace('%', ''));
          if (!Number.isNaN(num)) {
            rateRaw = num / 100;
            rateText = num > 0 ? `+${num.toFixed(1)}%` : `${num.toFixed(1)}%`;
          } else {
            rateText = s;
          }
        } else {
          rateText = s;
        }
      }

      parsed.push({
        seq: seqVal !== null && seqVal !== '' && !Number.isNaN(Number(seqVal)) ? Number(seqVal) : parsed.length + 1,
        focus: focusVal || '미분류',
        task: taskVal || '미분류',
        name: nameVal || '미지정 사업',
        type: typeVal || '기타',
        b2026,
        b2027,
        diff,
        rateRaw,
        rateText,
        detail: String(r[col.detail] ?? '').trim(),
      });
    }

    if (parsed.length === 0) {
      showToast('파싱된 사업 행이 없습니다. 열 구성을 확인해주세요.');
      return;
    }

    loadDataset(parsed, fileName);
    showToast(`"${fileName}"에서 ${parsed.length}건의 데이터를 불러왔습니다.`);
  }

  function loadDataset(records, fileName) {
    state.rawData = records.map((d) => ({ ...d }));
    state.fileName = fileName;
    state.filters.focuses.clear();
    state.filters.task = 'ALL';
    state.filters.types.clear();
    state.filters.changeDir = 'ALL';
    state.filters.search = '';
    $('searchInput').value = '';
    $('changeDirSelect').value = 'ALL';
    $('currentFileName').textContent = fileName;
    $('totalRawCount').textContent = fmtNum(records.length);

    buildFilterControls();
    applyFiltersAndRender();
  }

  // --- Filter Controls ---
  function buildFilterControls() {
    // 1. 투자중점 Pills
    const focusCounts = new Map();
    state.rawData.forEach((d) => {
      focusCounts.set(d.focus, (focusCounts.get(d.focus) || 0) + 1);
    });
    const focusContainer = $('focusPills');
    focusContainer.innerHTML = '';

    const allFocusBtn = document.createElement('button');
    allFocusBtn.type = 'button';
    allFocusBtn.className = `filter-pill ${state.filters.focuses.size === 0 ? 'active' : ''}`;
    allFocusBtn.innerHTML = `전체 <span class="pill-count">${state.rawData.length}</span>`;
    allFocusBtn.addEventListener('click', () => {
      state.filters.focuses.clear();
      state.page = 1;
      syncFilterUI();
      applyFiltersAndRender();
    });
    focusContainer.appendChild(allFocusBtn);

    Array.from(focusCounts.entries()).forEach(([focus, cnt]) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `filter-pill ${state.filters.focuses.has(focus) ? 'active' : ''}`;
      btn.dataset.focus = focus;
      btn.innerHTML = `${escapeHtml(focus)} <span class="pill-count">${cnt}</span>`;
      btn.addEventListener('click', () => {
        if (state.filters.focuses.has(focus)) {
          state.filters.focuses.delete(focus);
        } else {
          state.filters.focuses.add(focus);
        }
        state.page = 1;
        syncFilterUI();
        applyFiltersAndRender();
      });
      focusContainer.appendChild(btn);
    });

    // 2. 구분 Pills
    const typeCounts = new Map();
    state.rawData.forEach((d) => {
      typeCounts.set(d.type, (typeCounts.get(d.type) || 0) + 1);
    });
    const typeContainer = $('typePills');
    typeContainer.innerHTML = '';

    const allTypeBtn = document.createElement('button');
    allTypeBtn.type = 'button';
    allTypeBtn.className = `filter-pill ${state.filters.types.size === 0 ? 'active' : ''}`;
    allTypeBtn.innerHTML = `전체 <span class="pill-count">${state.rawData.length}</span>`;
    allTypeBtn.addEventListener('click', () => {
      state.filters.types.clear();
      state.page = 1;
      syncFilterUI();
      applyFiltersAndRender();
    });
    typeContainer.appendChild(allTypeBtn);

    Array.from(typeCounts.entries()).forEach(([t, cnt]) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `filter-pill ${state.filters.types.has(t) ? 'active' : ''}`;
      btn.dataset.type = t;
      btn.innerHTML = `${escapeHtml(t)} <span class="pill-count">${cnt}</span>`;
      btn.addEventListener('click', () => {
        if (state.filters.types.has(t)) {
          state.filters.types.delete(t);
        } else {
          state.filters.types.add(t);
        }
        state.page = 1;
        syncFilterUI();
        applyFiltersAndRender();
      });
      typeContainer.appendChild(btn);
    });

    updateTaskSelectOptions();
  }

  function updateTaskSelectOptions() {
    const taskSelect = $('taskSelect');
    const availableTasks = new Map();
    state.rawData.forEach((d) => {
      if (state.filters.focuses.size === 0 || state.filters.focuses.has(d.focus)) {
        availableTasks.set(d.task, (availableTasks.get(d.task) || 0) + 1);
      }
    });

    if (state.filters.task !== 'ALL' && !availableTasks.has(state.filters.task)) {
      state.filters.task = 'ALL';
    }

    taskSelect.innerHTML = `<option value="ALL">전체 중점추진과제 (${availableTasks.size}개)</option>`;
    Array.from(availableTasks.entries()).forEach(([task, cnt]) => {
      const opt = document.createElement('option');
      opt.value = task;
      opt.textContent = `${task} (${cnt}건)`;
      taskSelect.appendChild(opt);
    });
    taskSelect.value = state.filters.task;
    $('taskCountHint').textContent = `(${availableTasks.size}개 과제)`;
  }

  function syncFilterUI() {
    // Focus pills
    const focusBtns = $('focusPills').querySelectorAll('.filter-pill');
    focusBtns.forEach((btn, idx) => {
      if (idx === 0) {
        btn.classList.toggle('active', state.filters.focuses.size === 0);
      } else {
        btn.classList.toggle('active', state.filters.focuses.has(btn.dataset.focus));
      }
    });

    // Type pills
    const typeBtns = $('typePills').querySelectorAll('.filter-pill');
    typeBtns.forEach((btn, idx) => {
      if (idx === 0) {
        btn.classList.toggle('active', state.filters.types.size === 0);
      } else {
        btn.classList.toggle('active', state.filters.types.has(btn.dataset.type));
      }
    });

    updateTaskSelectOptions();
  }

  function applyFiltersAndRender() {
    const q = state.filters.search.trim().toLowerCase();
    state.filteredData = state.rawData.filter((d) => {
      if (state.filters.focuses.size > 0 && !state.filters.focuses.has(d.focus)) return false;
      if (state.filters.task !== 'ALL' && d.task !== state.filters.task) return false;
      if (state.filters.types.size > 0 && !state.filters.types.has(d.type)) return false;
      if (state.filters.changeDir === 'UP' && !(d.diff > 0)) return false;
      if (state.filters.changeDir === 'DOWN' && !(d.diff < 0)) return false;
      if (state.filters.changeDir === 'FLAT' && d.diff !== 0) return false;
      if (q) {
        const hay = `${d.focus} ${d.task} ${d.name} ${d.detail}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    // Active filter badge
    const activeParts = [];
    if (state.filters.focuses.size > 0) activeParts.push(`투자중점 ${state.filters.focuses.size}개`);
    if (state.filters.task !== 'ALL') activeParts.push(`과제: ${shortLabel(state.filters.task, 12)}`);
    if (state.filters.types.size > 0) activeParts.push(`구분: ${Array.from(state.filters.types).join(',')}`);
    if (state.filters.changeDir !== 'ALL') activeParts.push(`증감방향`);
    if (q) activeParts.push(`검색 "${q}"`);

    $('activeFilterBadge').textContent =
      activeParts.length === 0
        ? `전체 조회 중 (${state.filteredData.length}건)`
        : `${activeParts.join(' · ')} → ${state.filteredData.length}건`;

    sortData();
    renderKPIs();
    renderAllCharts();
    renderTable();
  }

  function sortData() {
    const { key, dir } = state.sort;
    const mul = dir === 'asc' ? 1 : -1;
    state.sortedData = [...state.filteredData].sort((a, b) => {
      let va = a[key];
      let vb = b[key];
      if (key === 'rateRaw') {
        va = va === null ? -999999 : va;
        vb = vb === null ? -999999 : vb;
      }
      if (typeof va === 'number' && typeof vb === 'number') {
        return (va - vb) * mul;
      }
      return String(va ?? '').localeCompare(String(vb ?? ''), 'ko') * mul;
    });
  }

  // --- KPIs ---
  function renderKPIs() {
    const data = state.filteredData;
    const totalCount = state.rawData.length || 1;
    const cnt = data.length;
    const sum2026 = data.reduce((s, d) => s + d.b2026, 0);
    const sum2027 = data.reduce((s, d) => s + d.b2027, 0);
    const sumDiff = data.reduce((s, d) => s + d.diff, 0);
    const ratePct = sum2026 > 0 ? (sumDiff / sum2026) * 100 : 0;

    const newItems = data.filter((d) => d.type === '신규');
    const newBudget = newItems.reduce((s, d) => s + d.b2027, 0);

    const expandItems = data.filter((d) => d.type === '확대');
    const expandDiff = expandItems.reduce((s, d) => s + d.diff, 0);

    $('kpiCount').textContent = `${fmtNum(cnt)}건`;
    $('kpiCountSub').textContent = `전체 ${fmtNum(state.rawData.length)}건 중 ${((cnt / totalCount) * 100).toFixed(1)}%`;

    $('kpi2026').textContent = `${fmtNum(sum2026)}억`;
    $('kpi2026Sub').textContent = cnt ? `건당 평균 ${fmtNum(sum2026 / cnt, 1)}억 원` : '-';

    $('kpi2027').textContent = `${fmtNum(sum2027)}억`;
    $('kpi2027Sub').textContent = cnt ? `건당 평균 ${fmtNum(sum2027 / cnt, 1)}억 원` : '-';

    const diffEl = $('kpiDiff');
    diffEl.textContent = `${fmtSigned(sumDiff)}억`;
    diffEl.className = `kpi-value ${sumDiff > 0 ? 'pos' : sumDiff < 0 ? 'neg' : ''}`;
    $('kpiRate').textContent =
      sum2026 > 0
        ? `전년 대비 ${ratePct >= 0 ? '+' : ''}${ratePct.toFixed(1)}%`
        : '전년 당초 예산 없음';

    $('kpiNew').textContent = `${fmtNum(newItems.length)}건`;
    $('kpiNewBudget').textContent = `2027년 ${fmtNum(newBudget)}억 원`;

    $('kpiExpand').textContent = `${fmtNum(expandItems.length)}건`;
    $('kpiExpandDiff').textContent = `순증액 ${fmtSigned(expandDiff)}억 원`;
  }

  // --- Charts ---
  function getChart(id) {
    if (!charts[id]) {
      charts[id] = echarts.init($(id));
    }
    return charts[id];
  }

  function renderAllCharts() {
    renderChartFocusCompare();
    renderChartTypeDonut();
    renderChartFocusDiff();
    renderChartHeatmap();
    renderChartTreemap();
    renderChartTaskBar();
    renderChartTopRank();
    renderChartScatter();
  }

  function aggregateBy(data, keyField) {
    const map = new Map();
    data.forEach((d) => {
      const k = d[keyField];
      if (!map.has(k)) {
        map.set(k, { key: k, count: 0, b2026: 0, b2027: 0, diff: 0 });
      }
      const item = map.get(k);
      item.count += 1;
      item.b2026 += d.b2026;
      item.b2027 += d.b2027;
      item.diff += d.diff;
    });
    return Array.from(map.values());
  }

  // 1. 투자중점별 2026 vs 2027 비교 & 증감액
  function renderChartFocusCompare() {
    const chart = getChart('chartFocusCompare');
    const agg = aggregateBy(state.filteredData, 'focus');
    const labels = agg.map((a) => shortLabel(a.key, 12));

    chart.setOption({
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'shadow' },
        formatter: (params) => {
          const idx = params[0].dataIndex;
          const item = agg[idx];
          const pct = item.b2026 > 0 ? ((item.diff / item.b2026) * 100).toFixed(1) : '신규';
          return `<strong>${escapeHtml(item.key)}</strong> (${item.count}건)<br/>
            2026년 당초: <b>${fmtNum(item.b2026)}억 원</b><br/>
            2027년 예산안: <b>${fmtNum(item.b2027)}억 원</b><br/>
            증감액: <b>${fmtSigned(item.diff)}억 원</b> (${pct === '신규' ? '신규' : pct + '%'})`;
        },
      },
      legend: { data: ['2026년 당초', '2027년 예산안', '증감액'], bottom: 0 },
      grid: { top: 24, left: 56, right: 56, bottom: 56 },
      xAxis: {
        type: 'category',
        data: labels,
        axisLabel: { interval: 0, fontSize: 11.5 },
      },
      yAxis: [
        {
          type: 'value',
          name: '예산(억 원)',
          axisLabel: { formatter: (v) => fmtNum(v) },
        },
        {
          type: 'value',
          name: '증감(억 원)',
          splitLine: { show: false },
          axisLabel: { formatter: (v) => fmtSigned(v) },
        },
      ],
      series: [
        {
          name: '2026년 당초',
          type: 'bar',
          data: agg.map((a) => a.b2026),
          itemStyle: { color: '#94a3b8', borderRadius: [4, 4, 0, 0] },
          barMaxWidth: 28,
        },
        {
          name: '2027년 예산안',
          type: 'bar',
          data: agg.map((a) => a.b2027),
          itemStyle: { color: '#2563eb', borderRadius: [4, 4, 0, 0] },
          barMaxWidth: 28,
        },
        {
          name: '증감액',
          type: 'line',
          yAxisIndex: 1,
          data: agg.map((a) => a.diff),
          smooth: true,
          symbolSize: 8,
          itemStyle: { color: '#059669' },
          lineStyle: { width: 2.5 },
        },
      ],
    }, true);

    chart.off('click');
    chart.on('click', (params) => {
      const target = agg[params.dataIndex]?.key;
      if (!target) return;
      if (state.filters.focuses.has(target)) {
        state.filters.focuses.delete(target);
      } else {
        state.filters.focuses.clear();
        state.filters.focuses.add(target);
      }
      state.page = 1;
      syncFilterUI();
      applyFiltersAndRender();
    });
  }

  // 2. 구분별 이중 도넛
  function renderChartTypeDonut() {
    const chart = getChart('chartTypeDonut');
    const agg = aggregateBy(state.filteredData, 'type');

    chart.setOption({
      tooltip: {
        trigger: 'item',
        formatter: (p) => {
          const item = agg.find((a) => a.key === p.name);
          if (!item) return p.name;
          return `<strong>${escapeHtml(item.key)}</strong><br/>
            사업 건수: <b>${item.count}건</b><br/>
            2027년 예산: <b>${fmtNum(item.b2027)}억 원</b><br/>
            증감액: <b>${fmtSigned(item.diff)}억 원</b>`;
        },
      },
      legend: { bottom: 0, type: 'scroll' },
      series: [
        {
          name: '사업 건수',
          type: 'pie',
          radius: ['22%', '44%'],
          center: ['50%', '45%'],
          label: { position: 'inner', fontSize: 11, formatter: '{b}\n{c}건' },
          data: agg.map((a) => ({
            name: a.key,
            value: a.count,
            itemStyle: { color: TYPE_COLORS[a.key] || '#64748b' },
          })),
        },
        {
          name: '2027년 예산',
          type: 'pie',
          radius: ['54%', '74%'],
          center: ['50%', '45%'],
          label: { formatter: '{b}: {d}%', fontSize: 11.5 },
          data: agg.map((a) => ({
            name: a.key,
            value: a.b2027,
            itemStyle: { color: TYPE_COLORS[a.key] || '#64748b' },
          })),
        },
      ],
    }, true);

    chart.off('click');
    chart.on('click', (params) => {
      const t = params.name;
      if (!t) return;
      if (state.filters.types.has(t)) {
        state.filters.types.delete(t);
      } else {
        state.filters.types.clear();
        state.filters.types.add(t);
      }
      state.page = 1;
      syncFilterUI();
      applyFiltersAndRender();
    });
  }

  // 3. 투자중점별 순증감액 & 증감률
  function renderChartFocusDiff() {
    const chart = getChart('chartFocusDiff');
    const agg = aggregateBy(state.filteredData, 'focus').sort((a, b) => b.diff - a.diff);

    chart.setOption({
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'shadow' },
        formatter: (params) => {
          const item = agg[params[0].dataIndex];
          const pct = item.b2026 > 0 ? ((item.diff / item.b2026) * 100).toFixed(1) + '%' : '신규';
          return `<strong>${escapeHtml(item.key)}</strong><br/>
            순증감액: <b>${fmtSigned(item.diff)}억 원</b><br/>
            증감률: <b>${pct}</b>`;
        },
      },
      grid: { top: 18, left: 130, right: 115, bottom: 24 },
      xAxis: {
        type: 'value',
        axisLabel: { formatter: (v) => fmtSigned(v) + '억' },
      },
      yAxis: {
        type: 'category',
        inverse: true,
        data: agg.map((a) => shortLabel(a.key, 13)),
        axisLabel: { fontSize: 11.5 },
      },
      series: [
        {
          type: 'bar',
          barMaxWidth: 26,
          data: agg.map((a) => ({
            value: a.diff,
            itemStyle: {
              color: a.diff >= 0 ? '#059669' : '#e11d48',
              borderRadius: a.diff >= 0 ? [0, 4, 4, 0] : [4, 0, 0, 4],
            },
          })),
          label: {
            show: true,
            position: 'right',
            fontSize: 11.5,
            formatter: (p) => {
              const item = agg[p.dataIndex];
              const pct = item.b2026 > 0 ? ` (${((item.diff / item.b2026) * 100).toFixed(1)}%)` : '';
              return `${fmtSigned(item.diff)}억${pct}`;
            },
          },
        },
      ],
    }, true);
  }

  // 4. 투자중점 × 구분 히트맵
  function renderChartHeatmap() {
    const chart = getChart('chartHeatmap');
    const focuses = Array.from(new Set(state.filteredData.map((d) => d.focus)));
    const types = Array.from(new Set(state.filteredData.map((d) => d.type)));

    const matrix = [];
    let maxVal = 1;
    focuses.forEach((f, fi) => {
      types.forEach((t, ti) => {
        const subset = state.filteredData.filter((d) => d.focus === f && d.type === t);
        const val =
          state.heatmapMetric === 'count'
            ? subset.length
            : subset.reduce((s, d) => s + d.b2027, 0);
        if (val > maxVal) maxVal = val;
        matrix.push([ti, fi, val]);
      });
    });

    chart.setOption({
      tooltip: {
        position: 'top',
        formatter: (p) => {
          const [ti, fi, val] = p.value;
          const unit = state.heatmapMetric === 'count' ? '건' : '억 원';
          return `<strong>${escapeHtml(focuses[fi])}</strong><br/>구분: ${escapeHtml(types[ti])}<br/>값: <b>${fmtNum(val)}${unit}</b>`;
        },
      },
      grid: { top: 18, left: 130, right: 24, bottom: 56 },
      xAxis: {
        type: 'category',
        data: types,
        splitArea: { show: true },
      },
      yAxis: {
        type: 'category',
        data: focuses.map((f) => shortLabel(f, 12)),
        splitArea: { show: true },
        axisLabel: { fontSize: 11.5 },
      },
      visualMap: {
        min: 0,
        max: maxVal,
        calculable: false,
        orient: 'horizontal',
        left: 'center',
        bottom: 0,
        inRange: { color: ['#f1f5f9', '#93c5fd', '#2563eb', '#1e3a8a'] },
      },
      series: [
        {
          type: 'heatmap',
          data: matrix,
          label: {
            show: true,
            formatter: (p) => (p.value[2] > 0 ? fmtNum(p.value[2]) : '-'),
          },
          emphasis: { itemStyle: { shadowBlur: 8, shadowColor: 'rgba(0,0,0,0.25)' } },
        },
      ],
    }, true);
  }

  // 5. 트리맵
  function renderChartTreemap() {
    const chart = getChart('chartTreemap');
    const focusMap = new Map();

    state.filteredData.forEach((d) => {
      if (!focusMap.has(d.focus)) focusMap.set(d.focus, new Map());
      const taskMap = focusMap.get(d.focus);
      if (!taskMap.has(d.task)) taskMap.set(d.task, []);
      taskMap.get(d.task).push(d);
    });

    const treeData = Array.from(focusMap.entries()).map(([focus, taskMap], idx) => ({
      name: focus,
      itemStyle: { color: FOCUS_COLORS[idx % FOCUS_COLORS.length] },
      children: Array.from(taskMap.entries()).map(([task, items]) => ({
        name: task,
        children: items.map((d) => ({
          name: d.name,
          value: Math.max(d.b2027, 0.5),
          rawBudget: d.b2027,
          rawDiff: d.diff,
          rawType: d.type,
        })),
      })),
    }));

    chart.setOption({
      tooltip: {
        formatter: (info) => {
          const data = info.data || {};
          const path = (info.treePathInfo || []).map((n) => n.name).filter(Boolean).join(' › ');
          if (data.rawBudget !== undefined) {
            return `<strong>${escapeHtml(path)}</strong><br/>
              구분: ${escapeHtml(data.rawType)}<br/>
              2027년 예산안: <b>${fmtNum(data.rawBudget)}억 원</b><br/>
              증감액: <b>${fmtSigned(data.rawDiff)}억 원</b>`;
          }
          return `<strong>${escapeHtml(path || info.name)}</strong><br/>합계: <b>${fmtNum(info.value)}억 원</b>`;
        },
      },
      series: [
        {
          type: 'treemap',
          roam: false,
          nodeClick: 'zoomToNode',
          breadcrumb: { show: true, bottom: 4 },
          levels: [
            { itemStyle: { borderColor: '#fff', borderWidth: 3, gapWidth: 3 } },
            { itemStyle: { borderColor: '#f8fafc', borderWidth: 2, gapWidth: 2 }, upperLabel: { show: true, height: 22, color: '#fff', backgroundColor: 'rgba(15,23,42,0.45)' } },
            { itemStyle: { borderColor: 'rgba(255,255,255,0.6)', borderWidth: 1 } },
          ],
          data: treeData,
        },
      ],
    }, true);
  }

  // 6. 중점추진과제별 비교
  function renderChartTaskBar() {
    const chart = getChart('chartTaskBar');
    const agg = aggregateBy(state.filteredData, 'task').sort((a, b) => b.b2027 - a.b2027);

    chart.setOption({
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'shadow' },
        formatter: (params) => {
          const item = agg[params[0].dataIndex];
          return `<strong>${escapeHtml(item.key)}</strong> (${item.count}건)<br/>
            2026년 당초: <b>${fmtNum(item.b2026)}억 원</b><br/>
            2027년 예산안: <b>${fmtNum(item.b2027)}억 원</b><br/>
            증감액: <b>${fmtSigned(item.diff)}억 원</b>`;
        },
      },
      legend: { data: ['2026년 당초', '2027년 예산안'], bottom: 0 },
      grid: { top: 14, left: 165, right: 28, bottom: 42 },
      xAxis: { type: 'value', axisLabel: { formatter: (v) => fmtNum(v) } },
      yAxis: {
        type: 'category',
        inverse: true,
        data: agg.map((a) => shortLabel(a.key, 15)),
        axisLabel: { fontSize: 11 },
      },
      series: [
        {
          name: '2026년 당초',
          type: 'bar',
          data: agg.map((a) => a.b2026),
          itemStyle: { color: '#cbd5e1', borderRadius: [0, 3, 3, 0] },
        },
        {
          name: '2027년 예산안',
          type: 'bar',
          data: agg.map((a) => a.b2027),
          itemStyle: { color: '#2563eb', borderRadius: [0, 3, 3, 0] },
        },
      ],
    }, true);

    chart.off('click');
    chart.on('click', (params) => {
      const targetTask = agg[params.dataIndex]?.key;
      if (!targetTask) return;
      state.filters.task = state.filters.task === targetTask ? 'ALL' : targetTask;
      state.page = 1;
      syncFilterUI();
      applyFiltersAndRender();
    });
  }

  // 7. TOP 10 랭킹
  function renderChartTopRank() {
    const chart = getChart('chartTopRank');
    let list = [...state.filteredData];
    let valueKey = 'b2027';
    let barColor = '#2563eb';

    if (state.topRankMode === 'b2027') {
      list.sort((a, b) => b.b2027 - a.b2027);
      list = list.slice(0, 10);
      valueKey = 'b2027';
      barColor = '#2563eb';
    } else if (state.topRankMode === 'diffUp') {
      list = list.filter((d) => d.diff > 0).sort((a, b) => b.diff - a.diff).slice(0, 10);
      valueKey = 'diff';
      barColor = '#059669';
    } else {
      list = list.filter((d) => d.diff < 0).sort((a, b) => a.diff - b.diff).slice(0, 10);
      valueKey = 'diff';
      barColor = '#e11d48';
    }

    chart.setOption({
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'shadow' },
        formatter: (params) => {
          const d = list[params[0].dataIndex];
          if (!d) return '';
          return `<strong>${escapeHtml(d.name)}</strong> (${escapeHtml(d.type)})<br/>
            ${escapeHtml(d.focus)} · ${escapeHtml(d.task)}<br/>
            2026년: <b>${fmtNum(d.b2026)}억</b> → 2027년: <b>${fmtNum(d.b2027)}억</b><br/>
            증감액: <b>${fmtSigned(d.diff)}억 원</b>`;
        },
      },
      grid: { top: 14, left: 175, right: 92, bottom: 26 },
      xAxis: { type: 'value', axisLabel: { formatter: (v) => fmtNum(v) } },
      yAxis: {
        type: 'category',
        inverse: true,
        data: list.map((d) => shortLabel(d.name, 16)),
        axisLabel: { fontSize: 11.5 },
      },
      series: [
        {
          type: 'bar',
          barMaxWidth: 24,
          data: list.map((d) => d[valueKey]),
          itemStyle: {
            color: barColor,
            borderRadius: state.topRankMode === 'diffDown' ? [4, 0, 0, 4] : [0, 4, 4, 0],
          },
          label: {
            show: true,
            position: state.topRankMode === 'diffDown' ? 'left' : 'right',
            fontSize: 11,
            formatter: (p) => `${valueKey === 'diff' ? fmtSigned(p.value) : fmtNum(p.value)}억`,
          },
        },
      ],
    }, true);
  }

  // 8. 산점도 (2026 vs 2027)
  function renderChartScatter() {
    const chart = getChart('chartScatter');
    const types = Array.from(new Set(state.filteredData.map((d) => d.type)));
    const isLog = state.scatterScale === 'log';

    let maxCoord = 10;
    state.filteredData.forEach((d) => {
      if (d.b2026 > maxCoord) maxCoord = d.b2026;
      if (d.b2027 > maxCoord) maxCoord = d.b2027;
    });

    const series = types.map((t) => ({
      name: t,
      type: 'scatter',
      itemStyle: { color: TYPE_COLORS[t] || '#64748b', opacity: 0.78 },
      symbolSize: (val) => {
        const diff = Math.abs(val[2] || 0);
        return Math.max(8, Math.min(34, 7 + Math.sqrt(diff) * 0.65));
      },
      data: state.filteredData
        .filter((d) => d.type === t)
        .map((d) => ({
          value: [isLog ? Math.max(d.b2026, 0.5) : d.b2026, isLog ? Math.max(d.b2027, 0.5) : d.b2027, d.diff],
          raw: d,
        })),
    }));

    // y=x reference line
    series.push({
      name: '동일 예산선 (y=x)',
      type: 'line',
      showSymbol: false,
      silent: true,
      lineStyle: { color: '#94a3b8', type: 'dashed', width: 1.5 },
      data: isLog
        ? [[0.5, 0.5], [maxCoord, maxCoord]]
        : [[0, 0], [maxCoord, maxCoord]],
    });

    chart.setOption({
      tooltip: {
        trigger: 'item',
        formatter: (p) => {
          const d = p.data?.raw;
          if (!d) return '';
          return `<strong>${escapeHtml(d.name)}</strong> (${escapeHtml(d.type)})<br/>
            2026년 당초: <b>${fmtNum(d.b2026)}억 원</b><br/>
            2027년 예산안: <b>${fmtNum(d.b2027)}억 원</b><br/>
            증감액: <b>${fmtSigned(d.diff)}억 원</b> (${escapeHtml(d.rateText)})`;
        },
      },
      legend: { bottom: 0, type: 'scroll' },
      grid: { top: 24, left: 64, right: 32, bottom: 52 },
      xAxis: {
        type: isLog ? 'log' : 'value',
        name: '2026년 당초(억 원)',
        nameLocation: 'middle',
        nameGap: 26,
        min: isLog ? 0.5 : 0,
      },
      yAxis: {
        type: isLog ? 'log' : 'value',
        name: '2027년 예산안(억 원)',
        min: isLog ? 0.5 : 0,
      },
      series,
    }, true);
  }

  // --- Table & Pagination ---
  function renderTable() {
    const data = state.sortedData;
    const total = data.length;
    const pageSize = state.pageSize;
    const totalPages = Math.max(1, Math.ceil(total / pageSize));
    if (state.page > totalPages) state.page = totalPages;

    const start = (state.page - 1) * pageSize;
    const slice = data.slice(start, start + pageSize);

    $('tableSummaryText').textContent = `총 ${fmtNum(total)}건 조회됨 (${total ? start + 1 : 0}~${Math.min(start + pageSize, total)}건 표시). 행을 클릭하면 상세 내용을 확인할 수 있습니다.`;

    const tbody = $('tableBody');
    if (slice.length === 0) {
      tbody.innerHTML = `<tr><td colspan="10" style="text-align:center; padding:36px; color:#64748b;">조건에 맞는 사업이 없습니다. 필터를 조정해보세요.</td></tr>`;
    } else {
      tbody.innerHTML = slice
        .map((d) => {
          const diffClass = d.diff > 0 ? 'val-pos' : d.diff < 0 ? 'val-neg' : 'val-zero';
          const badgeCls = ['신규', '확대', '계속', '변경', '마무리'].includes(d.type)
            ? `badge-${d.type}`
            : 'badge-default';
          return `<tr data-seq="${d.seq}" data-name="${escapeHtml(d.name)}">
            <td class="num">${d.seq}</td>
            <td>${escapeHtml(d.focus)}</td>
            <td>${escapeHtml(d.task)}</td>
            <td><strong>${escapeHtml(d.name)}</strong></td>
            <td class="center"><span class="badge ${badgeCls}">${escapeHtml(d.type)}</span></td>
            <td class="num">${fmtNum(d.b2026)}</td>
            <td class="num"><strong>${fmtNum(d.b2027)}</strong></td>
            <td class="num ${diffClass}">${fmtSigned(d.diff)}</td>
            <td class="num ${diffClass}">${escapeHtml(d.rateText)}</td>
            <td class="detail-cell" title="${escapeHtml(d.detail)}">${escapeHtml(d.detail)}</td>
          </tr>`;
        })
        .join('');
    }

    // Footer totals for filtered data
    const sum2026 = data.reduce((s, d) => s + d.b2026, 0);
    const sum2027 = data.reduce((s, d) => s + d.b2027, 0);
    const sumDiff = data.reduce((s, d) => s + d.diff, 0);
    const totalRate = sum2026 > 0 ? `${sumDiff >= 0 ? '+' : ''}${((sumDiff / sum2026) * 100).toFixed(1)}%` : '-';
    $('tableFoot').innerHTML = `<tr>
      <td colspan="5">조회 결과 합계 (${fmtNum(total)}건)</td>
      <td class="num">${fmtNum(sum2026)}</td>
      <td class="num">${fmtNum(sum2027)}</td>
      <td class="num ${sumDiff >= 0 ? 'val-pos' : 'val-neg'}">${fmtSigned(sumDiff)}</td>
      <td class="num">${totalRate}</td>
      <td></td>
    </tr>`;

    // Sort indicators
    document.querySelectorAll('.data-table thead th.sortable').forEach((th) => {
      const ind = th.querySelector('.sort-ind');
      if (th.dataset.sort === state.sort.key) {
        ind.textContent = state.sort.dir === 'asc' ? '▲' : '▼';
      } else {
        ind.textContent = '';
      }
    });

    // Row click -> modal
    tbody.querySelectorAll('tr[data-seq]').forEach((tr, idx) => {
      tr.addEventListener('click', () => openDetailModal(slice[idx]));
    });

    renderPagination(totalPages);
  }

  function renderPagination(totalPages) {
    const pg = $('pagination');
    if (totalPages <= 1) {
      pg.innerHTML = '';
      return;
    }
    const btns = [];
    btns.push(`<button class="page-btn" ${state.page === 1 ? 'disabled' : ''} data-page="${state.page - 1}">이전</button>`);
    for (let p = 1; p <= totalPages; p++) {
      if (p === 1 || p === totalPages || Math.abs(p - state.page) <= 2) {
        btns.push(`<button class="page-btn ${p === state.page ? 'active' : ''}" data-page="${p}">${p}</button>`);
      } else if (Math.abs(p - state.page) === 3) {
        btns.push(`<span style="padding:0 4px;color:#94a3b8;">…</span>`);
      }
    }
    btns.push(`<button class="page-btn" ${state.page === totalPages ? 'disabled' : ''} data-page="${state.page + 1}">다음</button>`);
    pg.innerHTML = btns.join('');

    pg.querySelectorAll('.page-btn[data-page]').forEach((b) => {
      b.addEventListener('click', () => {
        state.page = Number(b.dataset.page);
        renderTable();
      });
    });
  }

  // --- Detail Modal ---
  function openDetailModal(d) {
    if (!d) return;
    const badgeCls = ['신규', '확대', '계속', '변경', '마무리'].includes(d.type)
      ? `badge-${d.type}`
      : 'badge-default';
    $('modalTypeBadge').className = `badge ${badgeCls}`;
    $('modalTypeBadge').textContent = `${d.type} · 연번 ${d.seq}`;
    $('modalTitle').textContent = d.name;

    $('modalBody').innerHTML = `
      <div class="modal-meta-grid">
        <div class="modal-stat-box">
          <div class="lbl">투자중점</div>
          <div class="val">${escapeHtml(d.focus)}</div>
        </div>
        <div class="modal-stat-box">
          <div class="lbl">중점추진과제</div>
          <div class="val">${escapeHtml(d.task)}</div>
        </div>
        <div class="modal-stat-box">
          <div class="lbl">2026년 당초 → 2027년 예산안</div>
          <div class="val">${fmtNum(d.b2026)}억 원 → ${fmtNum(d.b2027)}억 원</div>
        </div>
        <div class="modal-stat-box">
          <div class="lbl">증감액 · 증감률</div>
          <div class="val ${d.diff >= 0 ? 'val-pos' : 'val-neg'}">${fmtSigned(d.diff)}억 원 (${escapeHtml(d.rateText)})</div>
        </div>
      </div>
      <div>
        <div style="font-size:12.5px; font-weight:600; color:#475569; margin-bottom:6px;">세부내용</div>
        <div class="modal-detail-box">${escapeHtml(d.detail || '세부내용이 등록되어 있지 않습니다.')}</div>
      </div>
    `;
    $('detailModal').classList.remove('hidden');
  }

  function closeDetailModal() {
    $('detailModal').classList.add('hidden');
  }

  // --- Excel Export ---
  function exportToExcel() {
    if (typeof XLSX === 'undefined') {
      showToast('엑셀 내보내기 라이브러리를 불러오지 못했습니다.');
      return;
    }
    const data = state.sortedData;
    if (data.length === 0) {
      showToast('저장할 조회 결과가 없습니다.');
      return;
    }

    const wb = XLSX.utils.book_new();

    // Sheet 1: Detail rows + 합계
    const headers = [
      '연번',
      '투자중점',
      '중점추진과제',
      '주요사업명',
      '구분',
      '2026년 당초(억 원)',
      '2027년 예산안(억 원)',
      '증감액(억 원)',
      '증감률(%)',
      '세부내용',
    ];
    const aoa = [headers];
    data.forEach((d) => {
      aoa.push([
        d.seq,
        d.focus,
        d.task,
        d.name,
        d.type,
        d.b2026,
        d.b2027,
        d.diff,
        d.rateRaw !== null ? d.rateRaw : d.rateText,
        d.detail,
      ]);
    });

    const sum2026 = data.reduce((s, d) => s + d.b2026, 0);
    const sum2027 = data.reduce((s, d) => s + d.b2027, 0);
    const sumDiff = data.reduce((s, d) => s + d.diff, 0);
    const totalRate = sum2026 > 0 ? sumDiff / sum2026 : '-';
    aoa.push(['', '합계', `${data.length}건`, '조회 결과 합계', '', sum2026, sum2027, sumDiff, totalRate, '']);

    const ws1 = XLSX.utils.aoa_to_sheet(aoa);
    // Format % column in Sheet 1
    for (let r = 1; r < aoa.length; r++) {
      const cell = ws1[XLSX.utils.encode_cell({ r, c: 8 })];
      if (cell && typeof cell.v === 'number') {
        cell.z = '0.0%';
      }
    }
    ws1['!cols'] = [
      { wch: 7 },
      { wch: 28 },
      { wch: 28 },
      { wch: 36 },
      { wch: 10 },
      { wch: 18 },
      { wch: 18 },
      { wch: 15 },
      { wch: 12 },
      { wch: 46 },
    ];
    XLSX.utils.book_append_sheet(wb, ws1, '조회결과_세부사업');

    // Sheet 2: 투자중점별 요약
    const agg = aggregateBy(data, 'focus');
    const aoa2 = [['투자중점', '사업 건수', '2026년 당초(억 원)', '2027년 예산안(억 원)', '증감액(억 원)', '증감률(%)']];
    agg.forEach((a) => {
      aoa2.push([a.key, a.count, a.b2026, a.b2027, a.diff, a.b2026 > 0 ? a.diff / a.b2026 : '-']);
    });
    aoa2.push(['합계', data.length, sum2026, sum2027, sumDiff, totalRate]);

    const ws2 = XLSX.utils.aoa_to_sheet(aoa2);
    for (let r = 1; r < aoa2.length; r++) {
      const cell = ws2[XLSX.utils.encode_cell({ r, c: 5 })];
      if (cell && typeof cell.v === 'number') {
        cell.z = '0.0%';
      }
    }
    ws2['!cols'] = [{ wch: 30 }, { wch: 12 }, { wch: 20 }, { wch: 20 }, { wch: 18 }, { wch: 14 }];
    XLSX.utils.book_append_sheet(wb, ws2, '투자중점별_요약');

    const now = new Date();
    const stamp = `${now.getFullYear()}${String(now.getMonth() + 1).padStart(2, '0')}${String(now.getDate()).padStart(2, '0')}_${String(now.getHours()).padStart(2, '0')}${String(now.getMinutes()).padStart(2, '0')}`;
    const outName = `주요정책_예산조회결과_${stamp}.xlsx`;
    XLSX.writeFile(wb, outName);
    showToast(`"${outName}" 파일로 저장했습니다. (${data.length}건)`);
  }

  // --- Event Listeners ---
  function bindEvents() {
    // File upload
    $('excelFileInput').addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = (ev) => parseExcelBuffer(ev.target.result, file.name);
      reader.readAsArrayBuffer(file);
      e.target.value = '';
    });

    // Drag & drop anywhere
    let dragCounter = 0;
    window.addEventListener('dragenter', (e) => {
      e.preventDefault();
      dragCounter++;
      $('dropOverlay').classList.remove('hidden');
    });
    window.addEventListener('dragleave', (e) => {
      e.preventDefault();
      dragCounter--;
      if (dragCounter <= 0) {
        dragCounter = 0;
        $('dropOverlay').classList.add('hidden');
      }
    });
    window.addEventListener('dragover', (e) => e.preventDefault());
    window.addEventListener('drop', (e) => {
      e.preventDefault();
      dragCounter = 0;
      $('dropOverlay').classList.add('hidden');
      const file = e.dataTransfer?.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = (ev) => parseExcelBuffer(ev.target.result, file.name);
      reader.readAsArrayBuffer(file);
    });

    // Sample restore
    $('loadSampleBtn').addEventListener('click', () => {
      if (Array.isArray(window.DEFAULT_BUDGET_DATA)) {
        loadDataset(window.DEFAULT_BUDGET_DATA, '부산시_2027년_달라지는_주요정책_세부.xlsx (샘플)');
        showToast('기본 샘플 데이터를 복원했습니다.');
      }
    });

    // Export Excel buttons
    $('exportExcelBtn').addEventListener('click', exportToExcel);
    $('exportExcelBtn2').addEventListener('click', exportToExcel);

    // Dismiss upload banner
    $('dismissBannerBtn').addEventListener('click', () => {
      $('uploadBanner').classList.add('hidden');
    });

    // Filter controls
    $('taskSelect').addEventListener('change', (e) => {
      state.filters.task = e.target.value;
      state.page = 1;
      applyFiltersAndRender();
    });

    $('changeDirSelect').addEventListener('change', (e) => {
      state.filters.changeDir = e.target.value;
      state.page = 1;
      applyFiltersAndRender();
    });

    $('searchInput').addEventListener('input', (e) => {
      state.filters.search = e.target.value;
      state.page = 1;
      applyFiltersAndRender();
    });

    $('resetFiltersBtn').addEventListener('click', () => {
      state.filters.focuses.clear();
      state.filters.task = 'ALL';
      state.filters.types.clear();
      state.filters.changeDir = 'ALL';
      state.filters.search = '';
      $('searchInput').value = '';
      $('changeDirSelect').value = 'ALL';
      state.page = 1;
      syncFilterUI();
      applyFiltersAndRender();
    });

    // Table sorting
    document.querySelectorAll('.data-table thead th.sortable').forEach((th) => {
      th.addEventListener('click', () => {
        const key = th.dataset.sort;
        if (state.sort.key === key) {
          state.sort.dir = state.sort.dir === 'asc' ? 'desc' : 'asc';
        } else {
          state.sort.key = key;
          state.sort.dir = key === 'b2027' || key === 'b2026' || key === 'diff' ? 'desc' : 'asc';
        }
        sortData();
        renderTable();
      });
    });

    // Page size
    $('pageSizeSelect').addEventListener('change', (e) => {
      state.pageSize = Number(e.target.value);
      state.page = 1;
      renderTable();
    });

    // Chart toggles
    $('heatmapMetricToggle').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      $('heatmapMetricToggle').querySelectorAll('.seg-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.heatmapMetric = btn.dataset.metric;
      renderChartHeatmap();
    });

    $('topRankToggle').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      $('topRankToggle').querySelectorAll('.seg-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.topRankMode = btn.dataset.mode;
      renderChartTopRank();
    });

    $('scatterScaleToggle').addEventListener('click', (e) => {
      const btn = e.target.closest('.seg-btn');
      if (!btn) return;
      $('scatterScaleToggle').querySelectorAll('.seg-btn').forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      state.scatterScale = btn.dataset.scale;
      renderChartScatter();
    });

    // Modal
    $('closeModalBtn').addEventListener('click', closeDetailModal);
    $('modalBackdrop').addEventListener('click', closeDetailModal);
    window.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') closeDetailModal();
    });

    // Resize charts
    window.addEventListener('resize', () => {
      Object.values(charts).forEach((c) => c && c.resize());
    });
  }

  // --- Init ---
  function init() {
    bindEvents();
    if (Array.isArray(window.DEFAULT_BUDGET_DATA)) {
      loadDataset(window.DEFAULT_BUDGET_DATA, '부산시_2027년_달라지는_주요정책_세부.xlsx (샘플)');
    }
  }

  document.addEventListener('DOMContentLoaded', init);
})();
