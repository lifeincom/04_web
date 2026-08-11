/* =====================================================================
 * 판매데이터 분석 + 예측 솔루션 v2.0
 *
 * [모듈 구성]
 *   1. AppState         - 전역 상태
 *   2. Utils            - 공통 유틸 (날짜/숫자/DOM)
 *   3. UI               - 로딩/상태/페이지 네비게이션
 *   4. DataLoader       - 파일 업로드, 컬럼 매핑, 더미 데이터
 *   5. Filter           - 날짜/쇼핑몰 필터
 *   6. Pivot            - 피벗 테이블 생성/렌더
 *   7. KPI              - 핵심 지표 계산
 *   8. Charts           - Chart.js 시각화 (추세/점유/탑상품/예측)
 *   9. Heatmap          - 요일×상품, 상품×쇼핑몰 히트맵
 *  10. Forecast         - 판매예측 엔진 (MA + 선형회귀 + 계절성)
 *  11. Exporter         - Excel 내보내기
 *  12. App              - 부트스트랩 / 이벤트 바인딩
 * ===================================================================== */

'use strict';

/* ========================================================================
 * 1. 전역 상태 (AppState)
 * ====================================================================== */
const AppState = {
    rawData: null,
    filteredData: null,
    columnMap: null,
    pivots: {},
    forecast: { result: null, horizon: 14, model: 'hybrid', window: 60 },
    charts: {},               // Chart.js 인스턴스 캐싱
    isDummy: false,
    currentPage: 'overview',
    currentPivot: 'mall'
};

const COLUMN_CANDIDATES = {
    date:  ['주문일자', '일자', '날짜', 'order_date', 'date'],
    sku:   ['상품코드', '상품', 'product_code', 'sku'],
    mall:  ['쇼핑몰', '몰명', '채널', 'mall', 'channel'],
    qty:   ['수량', '판매수량', 'qty', 'quantity'],
    color: ['컬러', '색상', '색깔', 'color', 'colour'],
    size:  ['사이즈', '크기', 'size']
};

/* ========================================================================
 * 2. 유틸 (Utils)
 * ====================================================================== */
const Utils = {
    $: (id) => document.getElementById(id),
    $$: (sel) => document.querySelectorAll(sel),

    fmt: (n) => Number(n || 0).toLocaleString('ko-KR'),

    fmtCompact(n) {
        n = Number(n) || 0;
        if (Math.abs(n) >= 1e8) return (n / 1e8).toFixed(1) + '억';
        if (Math.abs(n) >= 1e4) return (n / 1e4).toFixed(1) + '만';
        return Utils.fmt(Math.round(n));
    },

    fmtDate(d) {
        if (!(d instanceof Date)) return '';
        const y = d.getFullYear();
        const m = String(d.getMonth() + 1).padStart(2, '0');
        const day = String(d.getDate()).padStart(2, '0');
        return `${y}-${m}-${day}`;
    },

    parseDate(v) {
        if (!v) return null;
        if (v instanceof Date) return v;
        if (typeof v === 'string') {
            const d = new Date(v);
            return isNaN(d) ? null : d;
        }
        if (typeof v === 'number') {
            // Excel serial (1900-01-01 = 1)
            const utc_days = Math.floor(v - 25569);
            const d = new Date(utc_days * 86400 * 1000);
            return new Date(d.getFullYear(), d.getMonth(), d.getDate());
        }
        return null;
    },

    addDays(date, n) {
        const d = new Date(date);
        d.setDate(d.getDate() + n);
        return d;
    },

    daysBetween(a, b) {
        const ms = b - a;
        return Math.round(ms / 86400000);
    },

    weekdayKR(idx) { return ['일', '월', '화', '수', '목', '금', '토'][idx]; },

    safeDiv(a, b) { return b === 0 ? 0 : a / b; },

    // Throttle (간단한 구현)
    throttle(fn, ms) {
        let last = 0;
        return (...args) => {
            const now = Date.now();
            if (now - last >= ms) {
                last = now;
                fn(...args);
            }
        };
    }
};

/* ========================================================================
 * 2.5. Toast 알림 (alert 대체)
 * ====================================================================== */
const Toast = {
    container: null,

    init() {
        const el = document.createElement('div');
        el.id = 'toastContainer';
        document.body.appendChild(el);
        Toast.container = el;
    },

    show(msg, type = 'info', ms = 3500) {
        if (!Toast.container) Toast.init();
        const icons = { success: '✅', error: '❌', warning: '⚠️', info: 'ℹ️' };
        const t = document.createElement('div');
        t.className = `toast toast-${type}`;
        t.innerHTML = `<span class="toast-icon">${icons[type] || 'ℹ️'}</span><span class="toast-msg">${msg}</span><button class="toast-close" aria-label="닫기">✕</button>`;
        t.querySelector('.toast-close').addEventListener('click', () => Toast._remove(t));
        Toast.container.appendChild(t);
        requestAnimationFrame(() => t.classList.add('show'));
        setTimeout(() => Toast._remove(t), ms);
    },

    _remove(t) {
        t.classList.remove('show');
        t.addEventListener('transitionend', () => t.remove(), { once: true });
    },

    success(msg, ms) { Toast.show(msg, 'success', ms); },
    error(msg, ms)   { Toast.show(msg, 'error',   ms || 5000); },
    warning(msg, ms) { Toast.show(msg, 'warning', ms); },
    info(msg, ms)    { Toast.show(msg, 'info',    ms); }
};

/* ========================================================================
 * 3. UI (로딩/상태/페이지 전환)
 * ====================================================================== */
const UI = {
    showLoading(message, progress) {
        const o = Utils.$('loadingOverlay');
        Utils.$('loadingText').textContent = message || '처리 중...';
        Utils.$('loadingSubtext').textContent = '잠시만 기다려주세요';
        Utils.$('progressFill').style.width = Math.max(0, Math.min(100, progress || 0)) + '%';
        o.classList.add('active');
    },

    progress(message, progress) {
        Utils.$('loadingText').textContent = message || '처리 중...';
        Utils.$('progressFill').style.width = Math.max(0, Math.min(100, progress || 0)) + '%';
    },

    hideLoading() { Utils.$('loadingOverlay').classList.remove('active'); },

    setStatus(msg) { Utils.$('statusText').textContent = msg || ''; },

    setFileBadge(text, type) {
        const el = Utils.$('fileName');
        el.classList.remove('loaded', 'dummy');
        if (type) el.classList.add(type);
        el.innerHTML = `<span>${type === 'loaded' ? '✅' : type === 'dummy' ? '📄' : '📁'}</span><span>${text}</span>`;
    },

    /* 페이지 네비게이션 (사이드바) */
    initNav() {
        Utils.$$('.nav-item').forEach(btn => {
            btn.addEventListener('click', () => UI.goToPage(btn.dataset.page));
        });
    },

    goToPage(page) {
        AppState.currentPage = page;
        Utils.$$('.nav-item').forEach(b => b.classList.toggle('active', b.dataset.page === page));
        Utils.$$('.page').forEach(p => p.classList.toggle('active', p.id === `page-${page}`));

        const titles = {
            overview: ['대시보드', '판매 데이터 핵심 지표 한눈에 보기'],
            pivot:    ['피벗 분석', '6가지 기준으로 데이터 다각도 분석'],
            heatmap:  ['판매 히트맵', '시간/상품/쇼핑몰 패턴 시각화'],
            forecast: ['판매 예측', 'MA + 선형회귀 + 계절성 기반 예측'],
            data:     ['데이터 관리', '데이터 요약 및 컬럼 매핑 정보']
        };
        const [t, sub] = titles[page] || [page, ''];
        Utils.$('pageTitle').textContent = t;
        Utils.$('pageSubtitle').textContent = sub;

        // 페이지 진입 시 시각화 트리거 (탭이 보이지 않으면 차트가 0px로 그려지는 문제 방지)
        if (AppState.filteredData && AppState.filteredData.length) {
            if (page === 'heatmap')  Heatmap.renderAll();
            if (page === 'pivot')    Pivot.renderCurrent();
            if (page === 'data')     DataLoader.renderDataPage();
            if (page === 'forecast') ForecastUI.renderTables(); // 예측 테이블 지연 로딩
        }
    }
};

/* ========================================================================
 * 4. DataLoader (파일 / 더미)
 * ====================================================================== */
const DataLoader = {
    async handleFileUpload(event) {
        const file = event.target.files[0];
        if (!file) return;
        UI.showLoading('파일 읽는 중...', 0);
        try {
            const data = await DataLoader.readExcel(file);
            UI.progress('컬럼 매핑 중...', 30);
            const cmap = DataLoader.autoMap(data);
            if (!cmap) throw new Error('필수 컬럼(일자/상품/쇼핑몰/수량)을 찾지 못했습니다');
            UI.progress('데이터 전처리 중...', 55);
            const processed = DataLoader.preprocess(data, cmap);
            AppState.rawData = processed;
            AppState.columnMap = cmap;
            AppState.isDummy = false;

            UI.progress('필터 초기화...', 80);
            Filter.populateMallSelect();
            UI.progress('완료', 100);
            UI.setFileBadge(file.name, 'loaded');
            UI.setStatus(`파일 로드 성공 (${Utils.fmt(processed.length)}행)`);

            setTimeout(() => { UI.hideLoading(); App.runAnalysis(); }, 400);
        } catch (e) {
            UI.hideLoading();
            Toast.error('파일 로드 오류: ' + e.message);
            console.error(e);
        }
    },

    readExcel(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = new Uint8Array(e.target.result);
                    const wb = XLSX.read(data, { type: 'array' });
                    const ws = wb.Sheets[wb.SheetNames[0]];
                    resolve(XLSX.utils.sheet_to_json(ws));
                } catch (err) { reject(err); }
            };
            reader.onerror = () => reject(new Error('파일 읽기 실패'));
            reader.readAsArrayBuffer(file);
        });
    },

    autoMap(data) {
        if (!data || data.length === 0) return null;
        const cols = Object.keys(data[0]);
        const find = (cands) => {
            for (const c of cols) {
                if (cands.includes(c)) return c;
                if (cands.some(x => c.toLowerCase().includes(String(x).toLowerCase()))) return c;
            }
            return null;
        };
        const m = {
            date:  find(COLUMN_CANDIDATES.date),
            sku:   find(COLUMN_CANDIDATES.sku),
            mall:  find(COLUMN_CANDIDATES.mall),
            qty:   find(COLUMN_CANDIDATES.qty),
            color: find(COLUMN_CANDIDATES.color),
            size:  find(COLUMN_CANDIDATES.size)
        };
        if (!m.date || !m.sku || !m.mall || !m.qty) return null;
        console.log('✅ 컬럼 매핑:', m);
        return m;
    },

    preprocess(data, m) {
        return data.map(r => {
            const row = {
                date: Utils.parseDate(r[m.date]),
                sku:  String(r[m.sku] || '').trim(),
                mall: String(r[m.mall] || '').trim(),
                qty:  parseInt(r[m.qty]) || 0
            };
            if (m.color) row.color = String(r[m.color] || '');
            if (m.size)  row.size  = String(r[m.size] || '');
            return row;
        }).filter(r => r.date && r.sku && r.mall);
    },

    /* 더미 데이터 (3년치) - 요일/상품 패턴 + 추세 포함 */
    generateDummy() {
        const skus = ['TPX-001', 'TPX-002', 'TPX-003', 'TPW-010', 'TPW-011', 'TPW-012', 'TPB-020'];
        const malls = ['스마트스토어', '쿠팡', '11번가', '옥션', '지마켓'];
        const colors = ['빨강', '파랑', '검정', '흰색', '회색'];
        const sizes = ['S', 'M', 'L', 'XL'];
        const data = [];

        const end = new Date();
        end.setHours(0, 0, 0, 0);
        // 2년 전 1월 1일부터 → 년도 피벗에서 3개 연도 확인 가능
        const start = new Date(end.getFullYear() - 2, 0, 1);

        // 상품별 베이스 강도 (인기도)
        const skuBase = { 'TPX-001': 8, 'TPX-002': 6, 'TPX-003': 5, 'TPW-010': 7, 'TPW-011': 4, 'TPW-012': 3, 'TPB-020': 5 };
        // 쇼핑몰별 점유율
        const mallShare = { '스마트스토어': 0.35, '쿠팡': 0.30, '11번가': 0.15, '옥션': 0.10, '지마켓': 0.10 };
        // 요일 가중치 (0=일,1=월,...,6=토): 주말 하향, 화수목 강세
        const dayW = [0.7, 1.1, 1.3, 1.4, 1.3, 1.0, 0.8];

        for (let d = new Date(start); d <= end; d = Utils.addDays(d, 1)) {
            const dayIdx = d.getDay();
            const dayFromStart = Utils.daysBetween(start, d);
            // 추세: 천천히 우상향
            const trend = 1 + dayFromStart * 0.005;

            skus.forEach(sku => {
                malls.forEach(mall => {
                    if (Math.random() > mallShare[mall] * 1.5) return;
                    const baseQty = skuBase[sku] * dayW[dayIdx] * trend;
                    const noise = 0.6 + Math.random() * 0.8;
                    const qty = Math.max(0, Math.round(baseQty * noise));
                    if (qty === 0) return;
                    data.push({
                        date: new Date(d),
                        sku, mall, qty,
                        color: colors[Math.floor(Math.random() * colors.length)],
                        size:  sizes[Math.floor(Math.random() * sizes.length)]
                    });
                });
            });
        }
        return data;
    },

    loadDummy() {
        UI.showLoading('더미 데이터 생성 중...', 30);
        const d = DataLoader.generateDummy();
        AppState.rawData = d;
        AppState.columnMap = { date: 'date', sku: 'sku', mall: 'mall', qty: 'qty', color: 'color', size: 'size' };
        AppState.isDummy = true;
        UI.progress('필터 설정...', 80);
        Filter.populateMallSelect();
        UI.progress('완료', 100);
        UI.setFileBadge(`더미 데이터 (${Utils.fmt(d.length)}건)`, 'dummy');
        UI.setStatus(`더미 데이터 ${Utils.fmt(d.length)}건 로드`);
        setTimeout(() => { UI.hideLoading(); App.runAnalysis(); }, 400);
    },

    renderDataPage() {
        if (!AppState.rawData) return;
        const data = AppState.rawData;
        const dates = data.map(r => r.date).filter(Boolean);
        const minD = new Date(Math.min(...dates));
        const maxD = new Date(Math.max(...dates));
        const skuSet = new Set(data.map(r => r.sku));
        const mallSet = new Set(data.map(r => r.mall));
        const totalQty = data.reduce((s, r) => s + r.qty, 0);

        const summaryRows = [
            ['총 행 수', Utils.fmt(data.length)],
            ['총 판매수량', Utils.fmt(totalQty)],
            ['고유 상품 수', Utils.fmt(skuSet.size)],
            ['고유 쇼핑몰 수', Utils.fmt(mallSet.size)],
            ['데이터 시작일', Utils.fmtDate(minD)],
            ['데이터 종료일', Utils.fmtDate(maxD)],
            ['데이터 일수', Utils.fmt(Utils.daysBetween(minD, maxD) + 1)],
            ['데이터 출처', AppState.isDummy ? '더미 데이터' : '업로드 파일']
        ];
        Utils.$('dataSummary').innerHTML = `
            <table class="data-table">
                <thead><tr><th>항목</th><th class="number">값</th></tr></thead>
                <tbody>${summaryRows.map(([k, v]) => `<tr><td>${k}</td><td class="number">${v}</td></tr>`).join('')}</tbody>
            </table>`;

        const m = AppState.columnMap;
        const labels = { date: '일자', sku: '상품코드', mall: '쇼핑몰', qty: '수량', color: '컬러(선택)', size: '사이즈(선택)' };
        const mapRows = Object.keys(labels).map(k => `<tr><td>${labels[k]}</td><td>${m[k] || '<span class="text-muted">— 없음 —</span>'}</td></tr>`).join('');
        Utils.$('columnMappingInfo').innerHTML = `
            <table class="data-table">
                <thead><tr><th>표준 필드</th><th>매핑된 컬럼명</th></tr></thead>
                <tbody>${mapRows}</tbody>
            </table>`;
    }
};

/* ========================================================================
 * 5. Filter
 * ====================================================================== */
const Filter = {
    setDateRange(days) {
        const end = new Date();
        end.setHours(0, 0, 0, 0);
        const start = Utils.addDays(end, -days + 1);
        // valueAsDate는 UTC 기준이라 UTC+9 환경에서 어제로 표시되는 문제 → value에 로컬 날짜 문자열 직접 할당
        Utils.$('startDate').value = Utils.fmtDate(start);
        Utils.$('endDate').value = Utils.fmtDate(end);
    },

    getDateRange() {
        const sv = Utils.$('startDate').value;
        const ev = Utils.$('endDate').value;
        if (!sv || !ev) return { start: null, end: null };
        // "YYYY-MM-DD" + "T00:00:00" → 로컬 자정으로 파싱 (UTC 기준 valueAsDate 방지)
        const s = new Date(sv + 'T00:00:00');
        const e = new Date(ev + 'T00:00:00');
        return s > e ? { start: e, end: s } : { start: s, end: e };
    },

    populateMallSelect() {
        const sel = Utils.$('mallFilter');
        sel.innerHTML = '';
        if (!AppState.rawData) return;
        const malls = [...new Set(AppState.rawData.map(r => r.mall))].sort();
        malls.forEach(m => {
            const opt = document.createElement('option');
            opt.value = m; opt.textContent = m; opt.selected = true;
            sel.appendChild(opt);
        });
    },

    selectedMalls() {
        return Array.from(Utils.$('mallFilter').selectedOptions).map(o => o.value);
    },

    apply() {
        if (!AppState.rawData) return [];
        const { start, end } = Filter.getDateRange();
        const malls = Filter.selectedMalls();
        if (!start || !end) return AppState.rawData;
        // 날짜 비교를 위해 종료일 23:59:59로 확장
        const endInclusive = new Date(end);
        endInclusive.setHours(23, 59, 59, 999);
        return AppState.rawData.filter(r =>
            r.date >= start &&
            r.date <= endInclusive &&
            (malls.length === 0 || malls.includes(r.mall))
        );
    },

    reset() {
        Filter.setDateRange(1);
        const sel = Utils.$('mallFilter');
        Array.from(sel.options).forEach(o => o.selected = true);
        Utils.$$('.btn-period').forEach(b => b.classList.toggle('active', b.dataset.days === '1'));
        App.runAnalysis();
    }
};

/* ========================================================================
 * 6. Pivot (6종 피벗 + 렌더)
 * ====================================================================== */
const Pivot = {
    keyOf(row, key) {
        if (key === 'date') return Utils.fmtDate(row.date);
        if (key === 'year') return row.date.getFullYear();
        if (key === 'month') return row.date.getMonth() + 1;
        if (key === 'ym') return `${row.date.getFullYear()}-${String(row.date.getMonth() + 1).padStart(2, '0')}`;
        return row[key];
    },

    create(data, rowKey, colKey) {
        if (!data || !data.length) return { headers: [], rows: [], rowKey, colKey };
        const pivot = {};
        const colSet = new Set();
        for (const r of data) {
            const rk = Pivot.keyOf(r, rowKey);
            const ck = Pivot.keyOf(r, colKey);
            (pivot[rk] = pivot[rk] || {})[ck] = (pivot[rk][ck] || 0) + r.qty;
            colSet.add(ck);
        }
        // 컬럼별 합계 선계산
        const colTotals = {};
        for (const col of colSet) {
            colTotals[col] = Object.values(pivot).reduce((s, row) => s + (row[col] || 0), 0);
        }
        const cols = Array.from(colSet).sort((a, b) => {
            if (colKey === 'mall') return colTotals[b] - colTotals[a]; // 쇼핑몰 컬럼: 합계 수량 내림차순
            if (typeof a === 'number') return a - b;
            return String(a).localeCompare(String(b));
        });

        let rowsData = Object.keys(pivot).map(k => {
            const total = cols.reduce((s, c) => s + (pivot[k][c] || 0), 0);
            return { rowVal: k, total, data: pivot[k] };
        });

        if (rowKey === 'date') rowsData.sort((a, b) => a.rowVal.localeCompare(b.rowVal));
        else if (rowKey === 'year') rowsData.sort((a, b) => Number(b.rowVal) - Number(a.rowVal));
        else rowsData.sort((a, b) => b.total - a.total);

        const headers = ['합계', ...cols.map(String)];
        const rows = rowsData.map(({ rowVal, total, data }) => ({
            label: String(rowVal),
            total,
            values: cols.map(c => data[c] || 0)
        }));
        const totalRow = {
            label: '합계', isTotal: true,
            total: rows.reduce((s, r) => s + r.total, 0),
            values: cols.map(c => rowsData.reduce((s, r) => s + (r.data[c] || 0), 0))
        };
        return { headers, rows: [totalRow, ...rows], rowKey, colKey };
    },

    rowKeyLabel: { sku: '상품코드', date: '일자', mall: '쇼핑몰', year: '년도', month: '월', ym: '년월' },

    renderInto(container, pivot, searchTerm = '') {
        if (!pivot || !pivot.rows.length) {
            container.innerHTML = `<div class="empty"><div class="empty-icon">📊</div><h3>데이터 없음</h3></div>`;
            return;
        }

        const sortState = { key: null, order: 'desc' };

        const getSorted = () => {
            const totals = pivot.rows.filter(r => r.isTotal);
            let data = pivot.rows.filter(r => !r.isTotal);
            if (searchTerm) data = data.filter(r => String(r.label).toLowerCase().includes(searchTerm));
            if (sortState.key !== null) {
                data = [...data].sort((a, b) => {
                    const asc = sortState.order === 'asc';
                    if (sortState.key === 'label') {
                        return asc ? String(a.label).localeCompare(String(b.label))
                                   : String(b.label).localeCompare(String(a.label));
                    }
                    const av = sortState.key === 'total' ? a.total : (a.values[Number(sortState.key)] || 0);
                    const bv = sortState.key === 'total' ? b.total : (b.values[Number(sortState.key)] || 0);
                    return asc ? av - bv : bv - av;
                });
            }
            return [...totals, ...data];
        };

        const buildTr = (r) => {
            const tr = document.createElement('tr');
            if (r.isTotal) tr.className = 'total-row';
            const tdL = document.createElement('td'); tdL.textContent = r.label; tr.appendChild(tdL);
            const tdT = document.createElement('td'); tdT.textContent = Utils.fmt(r.total); tdT.className = 'number total-col'; tr.appendChild(tdT);
            r.values.forEach(v => {
                const td = document.createElement('td'); td.textContent = v > 0 ? Utils.fmt(v) : ''; td.className = 'number'; tr.appendChild(td);
            });
            return tr;
        };

        const wrap = document.createElement('div');
        wrap.className = 'table-wrap';
        const t = document.createElement('table');
        t.className = 'data-table';

        const thead = document.createElement('thead');
        const hr = document.createElement('tr');

        const makeTh = (text, key, extra = '') => {
            const th = document.createElement('th');
            th.innerHTML = `${text} <span class="sort-icon"></span>`;
            th.className = `th-sortable${extra ? ' ' + extra : ''}`;
            th.dataset.sortKey = key;
            hr.appendChild(th);
        };

        makeTh(Pivot.rowKeyLabel[pivot.rowKey] || pivot.rowKey, 'label');
        pivot.headers.forEach((h, i) => makeTh(h, i === 0 ? 'total' : String(i - 1), 'number'));

        thead.appendChild(hr);
        t.appendChild(thead);

        const tbody = document.createElement('tbody');
        getSorted().forEach(r => tbody.appendChild(buildTr(r)));
        t.appendChild(tbody);

        thead.addEventListener('click', (e) => {
            const th = e.target.closest('.th-sortable');
            if (!th) return;
            const key = th.dataset.sortKey;
            sortState.order = (sortState.key === key && sortState.order === 'desc') ? 'asc' : 'desc';
            sortState.key = key;
            thead.querySelectorAll('.th-sortable').forEach(h => h.removeAttribute('data-order'));
            th.setAttribute('data-order', sortState.order);
            tbody.innerHTML = '';
            getSorted().forEach(r => tbody.appendChild(buildTr(r)));
        });

        wrap.appendChild(t);
        container.innerHTML = '';
        container.appendChild(wrap);
    },

    buildAll() {
        const data = AppState.filteredData;
        AppState.pivots = {
            mall:         Pivot.create(data, 'sku', 'mall'),
            product:      Pivot.create(data, 'sku', 'date'),
            productMonth: Pivot.create(data, 'sku', 'ym'),
            date:         Pivot.create(data, 'date', 'mall')
        };
        // 연도별/연도×월: 전체 데이터 기준, 쇼핑몰 필터만 적용
        const malls = Filter.selectedMalls();
        const yearData = AppState.rawData.filter(r => malls.length === 0 || malls.includes(r.mall));
        AppState.pivots.year = Pivot.create(yearData, 'year', 'mall');
        AppState.pivots.yearMonth = Pivot.create(yearData, 'year', 'month');
    },

    renderCurrent(searchTerm = '') {
        const term = searchTerm || (Utils.$('pivotSearch')?.value.trim().toLowerCase() || '');
        const p = AppState.pivots[AppState.currentPivot];
        Pivot.renderInto(Utils.$('pivotContainer'), p, term);
    },

    setCurrent(name) {
        AppState.currentPivot = name;
        Utils.$$('#pivotSegment button').forEach(b => b.classList.toggle('active', b.dataset.pivot === name));
        Pivot.renderCurrent();
    }
};

/* ========================================================================
 * 7. KPI 계산
 * ====================================================================== */
const KPI = {
    compute() {
        const data = AppState.filteredData || [];
        const totalQty = data.reduce((s, r) => s + r.qty, 0);
        const { start, end } = Filter.getDateRange();
        const days = (start && end) ? (Utils.daysBetween(start, end) + 1) : 1;
        const dailyAvg = Utils.safeDiv(totalQty, days);

        // 이전 동기간과 비교 (성장률)
        let growthPct = null;
        if (start && end) {
            const span = Utils.daysBetween(start, end) + 1;
            const prevEnd = Utils.addDays(start, -1);
            const prevStart = Utils.addDays(prevEnd, -span + 1);
            const prevEndInc = new Date(prevEnd); prevEndInc.setHours(23,59,59,999);
            const malls = Filter.selectedMalls();
            const prev = (AppState.rawData || []).filter(r =>
                r.date >= prevStart && r.date <= prevEndInc &&
                (malls.length === 0 || malls.includes(r.mall))
            );
            const prevTotal = prev.reduce((s, r) => s + r.qty, 0);
            if (prevTotal > 0) growthPct = ((totalQty - prevTotal) / prevTotal) * 100;
        }

        return { totalQty, dailyAvg, days, growthPct };
    },

    render(forecastTotal) {
        const k = KPI.compute();
        Utils.$('kpiTotal').textContent = Utils.fmt(k.totalQty);
        Utils.$('kpiTotalMeta').textContent = `${k.days}일 합계`;

        Utils.$('kpiAvg').textContent = Utils.fmt(Math.round(k.dailyAvg));
        Utils.$('kpiAvgMeta').textContent = '하루 평균';

        Utils.$('kpiForecast').textContent = forecastTotal != null ? Utils.fmt(Math.round(forecastTotal)) : '—';
        Utils.$('kpiForecastMeta').textContent = `${AppState.forecast.horizon}일 예측 합계`;

        const g = Utils.$('kpiGrowth');
        if (k.growthPct == null) {
            g.textContent = '—';
            Utils.$('kpiGrowthMeta').textContent = '이전 데이터 없음';
        } else {
            const isUp   = k.growthPct > 0.5;
            const isDown = k.growthPct < -0.5;
            const cls    = isUp ? 'up' : isDown ? 'down' : 'flat';
            const arrow  = isUp ? '▲' : isDown ? '▼' : '─';
            g.innerHTML  = `<span class="delta ${cls}">${arrow} ${Math.abs(k.growthPct).toFixed(1)}%</span>`;
            Utils.$('kpiGrowthMeta').textContent = 'vs 이전 동기간';
        }
    }
};

/* ========================================================================
 * 8. Charts (Chart.js)
 * ====================================================================== */
const Charts = {
    palette: ['#4f46e5', '#0ea5e9', '#10b981', '#f59e0b', '#f43f5e', '#8b5cf6', '#ec4899', '#14b8a6'],

    destroy(name) {
        if (AppState.charts[name]) {
            AppState.charts[name].destroy();
            delete AppState.charts[name];
        }
    },

    /* 일자별 추세 + 예측 */
    renderTrend(forecastResult) {
        Charts.destroy('trend');
        const ctx = Utils.$('chartTrend').getContext('2d');
        const series = Forecast.dailySeries(AppState.filteredData);
        const labels = series.map(p => p.date);
        const actual = series.map(p => p.qty);

        const datasets = [{
            label: '실측 판매수량',
            data: actual,
            borderColor: '#4f46e5',
            backgroundColor: 'rgba(79, 70, 229, 0.1)',
            tension: 0.3,
            fill: true,
            pointRadius: 2,
            pointHoverRadius: 5
        }];

        if (forecastResult && forecastResult.forecast.length) {
            const fcLabels = forecastResult.forecast.map(p => p.date);
            const allLabels = labels.concat(fcLabels);
            datasets[0].data = actual.concat(new Array(fcLabels.length).fill(null));

            const fcLine = new Array(labels.length - 1).fill(null)
                .concat([actual[actual.length - 1]])
                .concat(forecastResult.forecast.map(p => p.yhat));
            const upper = new Array(labels.length).fill(null).concat(forecastResult.forecast.map(p => p.upper));
            const lower = new Array(labels.length).fill(null).concat(forecastResult.forecast.map(p => p.lower));

            datasets.push({
                label: '예측',
                data: fcLine,
                borderColor: '#8b5cf6',
                backgroundColor: 'rgba(139, 92, 246, 0.05)',
                borderDash: [6, 4],
                tension: 0.3,
                pointRadius: 2,
                fill: false
            });
            datasets.push({
                label: '신뢰 상한',
                data: upper,
                borderColor: 'rgba(139, 92, 246, 0.0)',
                backgroundColor: 'rgba(139, 92, 246, 0.18)',
                pointRadius: 0,
                fill: 3   // 절대 인덱스(신뢰 하한=3번째)로 지정 → '+1' 상대 인덱스는 Chart.js 버그 유발 가능
            });
            datasets.push({
                label: '신뢰 하한',
                data: lower,
                borderColor: 'rgba(139, 92, 246, 0.0)',
                backgroundColor: 'rgba(139, 92, 246, 0.18)',
                pointRadius: 0,
                fill: false
            });

            AppState.charts.trend = new Chart(ctx, Charts.lineConfig(allLabels, datasets));
        } else {
            AppState.charts.trend = new Chart(ctx, Charts.lineConfig(labels, datasets));
        }
    },

    lineConfig(labels, datasets) {
        return {
            type: 'line',
            data: { labels, datasets },
            options: {
                responsive: true, maintainAspectRatio: false,
                interaction: { intersect: false, mode: 'index' },
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        backgroundColor: '#0f172a',
                        titleFont: { size: 12, weight: 600 },
                        bodyFont: { size: 12 },
                        padding: 10,
                        callbacks: {
                            label: (ctx) => `${ctx.dataset.label}: ${Utils.fmt(Math.round(ctx.parsed.y || 0))}`
                        }
                    }
                },
                scales: {
                    x: { grid: { display: false }, ticks: { color: '#94a3b8', maxTicksLimit: 10 } },
                    y: { beginAtZero: true, grid: { color: '#f1f5f9' }, ticks: { color: '#94a3b8', callback: (v) => Utils.fmtCompact(v) } }
                }
            }
        };
    },

    renderMallShare() {
        Charts.destroy('mall');
        const map = {};
        AppState.filteredData.forEach(r => map[r.mall] = (map[r.mall] || 0) + r.qty);
        const entries = Object.entries(map).sort((a, b) => b[1] - a[1]);
        const labels = entries.map(e => e[0]);
        const data = entries.map(e => e[1]);
        const ctx = Utils.$('chartMallShare').getContext('2d');
        AppState.charts.mall = new Chart(ctx, {
            type: 'doughnut',
            data: {
                labels,
                datasets: [{
                    data,
                    backgroundColor: Charts.palette,
                    borderColor: '#fff',
                    borderWidth: 2
                }]
            },
            options: {
                responsive: true, maintainAspectRatio: false,
                cutout: '62%',
                plugins: {
                    legend: { position: 'right', labels: { boxWidth: 12, font: { size: 12 } } },
                    tooltip: {
                        callbacks: {
                            label: (ctx) => {
                                const total = data.reduce((s, v) => s + v, 0);
                                const pct = ((ctx.parsed / total) * 100).toFixed(1);
                                return `${ctx.label}: ${Utils.fmt(ctx.parsed)} (${pct}%)`;
                            }
                        }
                    }
                }
            }
        });
    },

    renderTopProducts() {
        Charts.destroy('top');
        const map = {};
        AppState.filteredData.forEach(r => map[r.sku] = (map[r.sku] || 0) + r.qty);
        const entries = Object.entries(map).sort((a, b) => b[1] - a[1]).slice(0, 10);
        const labels = entries.map(e => e[0]);
        const data = entries.map(e => e[1]);
        const ctx = Utils.$('chartTopProducts').getContext('2d');
        AppState.charts.top = new Chart(ctx, {
            type: 'bar',
            data: {
                labels,
                datasets: [{ data, backgroundColor: '#4f46e5', borderRadius: 6, barThickness: 16 }]
            },
            options: {
                responsive: true, maintainAspectRatio: false,
                indexAxis: 'y',
                plugins: { legend: { display: false }, tooltip: { callbacks: { label: ctx => Utils.fmt(ctx.parsed.x) } } },
                scales: {
                    x: { beginAtZero: true, grid: { color: '#f1f5f9' }, ticks: { color: '#94a3b8', callback: v => Utils.fmtCompact(v) } },
                    y: { grid: { display: false }, ticks: { color: '#475569' } }
                }
            }
        });
    },

    renderForecast(fc) {
        Charts.destroy('forecast');
        const ctx = Utils.$('chartForecast').getContext('2d');
        if (!fc || !fc.history || !fc.history.length) {
            AppState.charts.forecast = new Chart(ctx, Charts.lineConfig([], []));
            return;
        }
        const histLabels = fc.history.map(p => p.date);
        const histData   = fc.history.map(p => p.qty);
        const fcLabels   = fc.forecast.map(p => p.date);

        const labels = histLabels.concat(fcLabels);
        const actualSeries   = histData.concat(new Array(fcLabels.length).fill(null));
        const trendSeries    = fc.history.map(p => p.fitted).concat(fc.forecast.map(p => p.yhat));
        const fcLine = new Array(histLabels.length - 1).fill(null)
            .concat([histData[histData.length - 1]])
            .concat(fc.forecast.map(p => p.yhat));
        const upper = new Array(histLabels.length).fill(null).concat(fc.forecast.map(p => p.upper));
        const lower = new Array(histLabels.length).fill(null).concat(fc.forecast.map(p => p.lower));

        const datasets = [
            { label: '실측', data: actualSeries, borderColor: '#4f46e5', backgroundColor: 'rgba(79,70,229,0.1)', tension: 0.3, fill: true, pointRadius: 1.5 },
            { label: '회귀 추세', data: trendSeries, borderColor: '#0ea5e9', borderDash: [3, 3], tension: 0.3, fill: false, pointRadius: 0 },
            { label: '예측', data: fcLine, borderColor: '#8b5cf6', borderDash: [6, 4], tension: 0.3, pointRadius: 2, fill: false },
            { label: '신뢰 상한', data: upper, borderColor: 'rgba(139,92,246,0)', backgroundColor: 'rgba(139,92,246,0.18)', pointRadius: 0, fill: 4 },
            { label: '신뢰 하한', data: lower, borderColor: 'rgba(139,92,246,0)', backgroundColor: 'rgba(139,92,246,0.18)', pointRadius: 0, fill: false }
        ];
        AppState.charts.forecast = new Chart(ctx, Charts.lineConfig(labels, datasets));
    }
};

/* ========================================================================
 * 9. Heatmap (요일×상품, 상품×쇼핑몰)
 * ====================================================================== */
const Heatmap = {
    levelClass(v, max) {
        if (max === 0) return 'heat-0';
        const ratio = v / max;
        if (ratio === 0) return 'heat-0';
        if (ratio < 0.125) return 'heat-1';
        if (ratio < 0.25)  return 'heat-2';
        if (ratio < 0.375) return 'heat-3';
        if (ratio < 0.5)   return 'heat-4';
        if (ratio < 0.625) return 'heat-5';
        if (ratio < 0.75)  return 'heat-6';
        if (ratio < 0.875) return 'heat-7';
        return 'heat-8';
    },

    /* 요일(열) × 상품(행) - 평균 판매수량 */
    renderDayProduct() {
        const data = AppState.filteredData || [];
        if (!data.length) {
            Utils.$('heatmapDayProduct').innerHTML = '<div class="empty"><div class="empty-icon">🔥</div><h3>데이터 없음</h3></div>';
            return;
        }
        // sum[sku][weekday] = total qty, count[sku][weekday] = number of date occurrences
        const sumMap = {}, countMap = {};
        const dateBySku = {};  // sku -> Set(dateStr+weekday) for unique day count
        data.forEach(r => {
            const w = r.date.getDay();
            (sumMap[r.sku] = sumMap[r.sku] || {})[w] = (sumMap[r.sku][w] || 0) + r.qty;
            const dkey = `${Utils.fmtDate(r.date)}_${w}`;
            (dateBySku[r.sku] = dateBySku[r.sku] || new Set()).add(dkey);
        });
        // count days per (sku, weekday): we need unique dates
        const dayCountMap = {};
        Object.keys(dateBySku).forEach(sku => {
            dayCountMap[sku] = {};
            dateBySku[sku].forEach(dk => {
                const w = Number(dk.split('_')[1]);
                dayCountMap[sku][w] = (dayCountMap[sku][w] || 0) + 1;
            });
        });

        const skus = Object.keys(sumMap).sort((a, b) => {
            const ta = Object.values(sumMap[a]).reduce((s, v) => s + v, 0);
            const tb = Object.values(sumMap[b]).reduce((s, v) => s + v, 0);
            return tb - ta;
        }).slice(0, 15);

        let max = 0;
        const cells = {};
        skus.forEach(sku => {
            cells[sku] = [];
            for (let w = 0; w < 7; w++) {
                const sum = sumMap[sku][w] || 0;
                const cnt = dayCountMap[sku][w] || 0;
                const avg = cnt ? sum / cnt : 0;
                cells[sku].push(avg);
                if (avg > max) max = avg;
            }
        });

        let html = '<table class="heatmap"><thead><tr><th class="row-label">상품 \\ 요일</th>';
        for (let w = 0; w < 7; w++) html += `<th>${Utils.weekdayKR(w)}</th>`;
        html += '</tr></thead><tbody>';
        skus.forEach(sku => {
            html += `<tr><th class="row-label">${sku}</th>`;
            cells[sku].forEach(v => {
                const cls = Heatmap.levelClass(v, max);
                html += `<td class="${cls}" title="평균 ${v.toFixed(1)}">${v >= 1 ? v.toFixed(1) : v > 0 ? v.toFixed(2) : ''}</td>`;
            });
            html += '</tr>';
        });
        html += '</tbody></table>';
        Utils.$('heatmapDayProduct').innerHTML = html;
    },

    /* 상품(행) × 쇼핑몰(열) - 합계 */
    renderProductMall() {
        const data = AppState.filteredData || [];
        if (!data.length) {
            Utils.$('heatmapProductMall').innerHTML = '<div class="empty"><div class="empty-icon">🌡️</div><h3>데이터 없음</h3></div>';
            return;
        }
        const map = {};
        const malls = new Set();
        data.forEach(r => {
            (map[r.sku] = map[r.sku] || {})[r.mall] = (map[r.sku][r.mall] || 0) + r.qty;
            malls.add(r.mall);
        });
        const mallList = Array.from(malls).sort();
        const skuList = Object.keys(map)
            .sort((a, b) => Object.values(map[b]).reduce((s, v) => s + v, 0) - Object.values(map[a]).reduce((s, v) => s + v, 0))
            .slice(0, 15);

        let max = 0;
        skuList.forEach(s => mallList.forEach(m => { if ((map[s][m] || 0) > max) max = map[s][m]; }));

        let html = '<table class="heatmap"><thead><tr><th class="row-label">상품 \\ 쇼핑몰</th>';
        mallList.forEach(m => html += `<th>${m}</th>`);
        html += '</tr></thead><tbody>';
        skuList.forEach(sku => {
            html += `<tr><th class="row-label">${sku}</th>`;
            mallList.forEach(m => {
                const v = map[sku][m] || 0;
                html += `<td class="${Heatmap.levelClass(v, max)}" title="${Utils.fmt(v)}">${v > 0 ? Utils.fmtCompact(v) : ''}</td>`;
            });
            html += '</tr>';
        });
        html += '</tbody></table>';
        Utils.$('heatmapProductMall').innerHTML = html;
    },

    renderAll() {
        Heatmap.renderDayProduct();
        Heatmap.renderProductMall();
    }
};

/* ========================================================================
 * 10. Forecast 엔진
 *   - dailySeries: 일자별 합계 시계열
 *   - linearRegression: 최소제곱법으로 (slope, intercept, R²)
 *   - movingAverage: 단순이동평균
 *   - seasonalityWeights: 요일별 보정계수
 *   - hybrid: SMA로 평탄화 → 회귀 → 요일계절성 → 신뢰구간
 * ====================================================================== */
const Forecast = {
    /* 일자별 시계열 (빠진 날짜는 0으로 채움) */
    dailySeries(data) {
        if (!data || !data.length) return [];
        const map = {};
        data.forEach(r => { map[Utils.fmtDate(r.date)] = (map[Utils.fmtDate(r.date)] || 0) + r.qty; });
        const dates = Object.keys(map).sort();
        const start = new Date(dates[0]);
        const end = new Date(dates[dates.length - 1]);
        const series = [];
        for (let d = new Date(start); d <= end; d = Utils.addDays(d, 1)) {
            const k = Utils.fmtDate(d);
            series.push({ date: k, qty: map[k] || 0, weekday: d.getDay() });
        }
        return series;
    },

    /* 최소제곱법 선형회귀 */
    linearRegression(series) {
        const n = series.length;
        if (n < 2) return { slope: 0, intercept: series[0]?.qty || 0, r2: 0, residStd: 0, mape: null };
        let sumX = 0, sumY = 0, sumXY = 0, sumX2 = 0;
        for (let i = 0; i < n; i++) {
            const x = i, y = series[i].qty;
            sumX += x; sumY += y; sumXY += x * y; sumX2 += x * x;
        }
        const meanY = sumY / n;
        const slope = (n * sumXY - sumX * sumY) / (n * sumX2 - sumX * sumX || 1);
        const intercept = (sumY - slope * sumX) / n;
        let ssRes = 0, ssTot = 0, mapeSum = 0, mapeCnt = 0;
        for (let i = 0; i < n; i++) {
            const y = series[i].qty;
            const yhat = intercept + slope * i;
            ssRes += (y - yhat) ** 2;
            ssTot += (y - meanY) ** 2;
            if (y > 0) { mapeSum += Math.abs((y - yhat) / y); mapeCnt++; }
        }
        const r2   = ssTot === 0 ? 1 : Math.max(0, 1 - ssRes / ssTot);
        const mape = mapeCnt > 0 ? (mapeSum / mapeCnt) * 100 : null;
        return { slope, intercept, r2, residStd: Math.sqrt(ssRes / Math.max(1, n - 2)), mape };
    },

    movingAverage(series, window) {
        const out = new Array(series.length).fill(null);
        for (let i = 0; i < series.length; i++) {
            const lo = Math.max(0, i - window + 1);
            const slice = series.slice(lo, i + 1);
            const avg = slice.reduce((s, p) => s + p.qty, 0) / slice.length;
            out[i] = avg;
        }
        return out;
    },

    /* 요일별 가중치: 평균 = 1.0이 되도록 정규화 */
    seasonalityWeights(series) {
        const sumByDay = new Array(7).fill(0);
        const cntByDay = new Array(7).fill(0);
        series.forEach(p => { sumByDay[p.weekday] += p.qty; cntByDay[p.weekday] += 1; });
        const avgByDay = sumByDay.map((s, i) => cntByDay[i] ? s / cntByDay[i] : 0);
        const overallAvg = avgByDay.reduce((s, v) => s + v, 0) / 7 || 1;
        return avgByDay.map(v => overallAvg ? v / overallAvg : 1);
    },

    /* 메인 예측 함수 */
    run(data, opts) {
        const { horizon = 14, model = 'hybrid', window = 60 } = opts || {};
        const fullSeries = Forecast.dailySeries(data);
        if (!fullSeries.length) return null;
        // 학습 윈도우: 최근 N일만 사용 (과한 옛 데이터 영향 차단)
        const series = fullSeries.slice(-window);
        const reg = Forecast.linearRegression(series);
        const ma = Forecast.movingAverage(series, Math.min(7, series.length));
        const weights = Forecast.seasonalityWeights(series);

        // 적합값 (history fitted line)
        const fitted = series.map((p, i) => Math.max(0, reg.intercept + reg.slope * i));
        // 신뢰구간: ±1.96 * residStd (간이 95%)
        const ci = 1.96 * (reg.residStd || 1);

        // 예측치 생성
        const lastDate = new Date(series[series.length - 1].date);
        const forecast = [];
        const startIdx = series.length;
        const useSeasonal = (model === 'hybrid');
        const useReg = (model === 'hybrid' || model === 'linear');
        const useMA = (model === 'ma');
        const lastMA = ma[ma.length - 1];

        for (let i = 0; i < horizon; i++) {
            const d = Utils.addDays(lastDate, i + 1);
            const idx = startIdx + i;
            const w = d.getDay();

            let yhat;
            if (useReg) {
                yhat = reg.intercept + reg.slope * idx;
                if (useSeasonal) yhat *= (weights[w] || 1);
            } else {
                yhat = lastMA;
            }
            yhat = Math.max(0, yhat);

            forecast.push({
                date: Utils.fmtDate(d),
                yhat,
                upper: Math.max(0, yhat + ci),
                lower: Math.max(0, yhat - ci),
                weekday: w
            });
        }

        const history = series.map((p, i) => ({ ...p, fitted: fitted[i], ma: ma[i] }));
        const totalForecast = forecast.reduce((s, p) => s + p.yhat, 0);
        const avgForecast = totalForecast / horizon;

        return {
            history, forecast,
            stats: {
                slope: reg.slope, intercept: reg.intercept, r2: reg.r2, mape: reg.mape,
                weights, totalForecast, avgForecast,
                horizon, model, window
            }
        };
    },

    /* 상품별 예측 (Top N) - 각 SKU별로 hybrid 모델 적용 */
    perProduct(data, horizon, window, topN) {
        const skuMap = {};
        data.forEach(r => (skuMap[r.sku] = skuMap[r.sku] || []).push(r));
        const results = Object.keys(skuMap).map(sku => {
            const fc = Forecast.run(skuMap[sku], { horizon, model: 'hybrid', window });
            const recent = fc ? fc.history.reduce((s, p) => s + p.qty, 0) : 0;
            const future = fc ? fc.stats.totalForecast : 0;
            return { sku, recent, future, slope: fc?.stats.slope || 0, r2: fc?.stats.r2 || 0 };
        });
        results.sort((a, b) => b.future - a.future);
        return results.slice(0, topN);
    },

    /* 쇼핑몰별 예측 */
    perMall(data, horizon, window) {
        const mallMap = {};
        data.forEach(r => (mallMap[r.mall] = mallMap[r.mall] || []).push(r));
        const results = Object.keys(mallMap).map(mall => {
            const fc = Forecast.run(mallMap[mall], { horizon, model: 'hybrid', window });
            const recent = fc ? fc.history.reduce((s, p) => s + p.qty, 0) : 0;
            const future = fc ? fc.stats.totalForecast : 0;
            return { mall, recent, future, slope: fc?.stats.slope || 0, r2: fc?.stats.r2 || 0 };
        });
        results.sort((a, b) => b.future - a.future);
        return results;
    }
};

/* ========================================================================
 * 11. ForecastUI - 예측 페이지 렌더링
 * ====================================================================== */
const ForecastUI = {
    /* 핵심 예측 (KPI + 차트) - 매 분석 시 실행 */
    renderCore() {
        if (!AppState.rawData) return;
        const opts = AppState.forecast;
        const malls = Filter.selectedMalls();
        const data = AppState.rawData.filter(r => malls.length === 0 || malls.includes(r.mall));
        const fc = Forecast.run(data, opts);
        AppState.forecast.result = fc;
        if (!fc) return;

        Utils.$('fcKpiTotal').textContent    = Utils.fmt(Math.round(fc.stats.totalForecast));
        Utils.$('fcKpiTotalMeta').textContent = `${opts.horizon}일 예측 합`;
        Utils.$('fcKpiAvg').textContent      = Utils.fmt(Math.round(fc.stats.avgForecast));
        Utils.$('fcKpiSlope').textContent    = (fc.stats.slope >= 0 ? '+' : '') + fc.stats.slope.toFixed(2);
        Utils.$('fcKpiR2').textContent       = (fc.stats.r2 * 100).toFixed(1) + '%';
        if (fc.stats.mape != null) {
            Utils.$('fcKpiR2Meta').textContent = `R² / MAPE ${fc.stats.mape.toFixed(1)}%`;
        }
        // 예측 차트는 페이지가 보일 때만 렌더 (숨겨진 캔버스에 Chart.js 생성 시 스택 오버플로우 발생)
        if (AppState.currentPage === 'forecast') {
            Charts.renderForecast(fc);
        }
    },

    /* 상품별/쇼핑몰별 예측 테이블 + 차트 - 예측 페이지 진입/버튼 클릭 시만 실행 */
    renderTables() {
        if (!AppState.rawData) return;
        const opts = AppState.forecast;
        const malls = Filter.selectedMalls();
        const data = AppState.rawData.filter(r => malls.length === 0 || malls.includes(r.mall));
        // 차트 렌더 (이미 페이지가 보이는 상태에서 호출됨)
        if (AppState.forecast.result) Charts.renderForecast(AppState.forecast.result);
        ForecastUI.renderProductTable(Forecast.perProduct(data, opts.horizon, opts.window, 15));
        ForecastUI.renderMallTable(Forecast.perMall(data, opts.horizon, opts.window));
    },

    /* 전체 렌더 (예측 실행 버튼 클릭 시 - 이미 forecast 페이지에 있음) */
    render() {
        ForecastUI.renderCore();
        ForecastUI.renderTables();
    },

    renderProductTable(rows) {
        if (!rows.length) {
            Utils.$('forecastByProduct').innerHTML = '<div class="empty"><div class="empty-icon">📦</div><h3>데이터 없음</h3></div>';
            return;
        }
        const total = rows.reduce((s, r) => s + r.future, 0);
        const recentTotal = rows.reduce((s, r) => s + r.recent, 0);
        const html = `
            <table class="data-table">
                <thead>
                    <tr>
                        <th>순위</th>
                        <th>상품코드</th>
                        <th class="number">최근 ${AppState.forecast.window}일 실측</th>
                        <th class="number forecast-col-head">예측 ${AppState.forecast.horizon}일 합계</th>
                        <th class="number">하루 평균</th>
                        <th class="number">추세 기울기</th>
                        <th class="number">신뢰도(R²)</th>
                    </tr>
                </thead>
                <tbody>
                    <tr class="total-row">
                        <td>—</td><td>합계</td>
                        <td class="number">${Utils.fmt(recentTotal)}</td>
                        <td class="number forecast-col">${Utils.fmt(Math.round(total))}</td>
                        <td class="number">${Utils.fmt(Math.round(total / AppState.forecast.horizon))}</td>
                        <td class="number">—</td><td class="number">—</td>
                    </tr>
                    ${rows.map((r, i) => `
                        <tr>
                            <td>${i + 1}</td>
                            <td><strong>${r.sku}</strong></td>
                            <td class="number">${Utils.fmt(r.recent)}</td>
                            <td class="number forecast-col">${Utils.fmt(Math.round(r.future))}</td>
                            <td class="number">${Utils.fmt(Math.round(r.future / AppState.forecast.horizon))}</td>
                            <td class="number ${r.slope > 0.05 ? 'text-success' : r.slope < -0.05 ? 'text-danger' : ''}">${(r.slope >= 0 ? '+' : '') + r.slope.toFixed(2)}</td>
                            <td class="number">${(r.r2 * 100).toFixed(0)}%</td>
                        </tr>
                    `).join('')}
                </tbody>
            </table>`;
        Utils.$('forecastByProduct').innerHTML = html;
    },

    renderMallTable(rows) {
        if (!rows.length) {
            Utils.$('forecastByMall').innerHTML = '<div class="empty"><div class="empty-icon">🏪</div><h3>데이터 없음</h3></div>';
            return;
        }
        const totalRecent = rows.reduce((s, r) => s + r.recent, 0);
        const totalFuture = rows.reduce((s, r) => s + r.future, 0);
        const html = `
            <table class="data-table">
                <thead>
                    <tr>
                        <th>쇼핑몰</th>
                        <th class="number">최근 실측</th>
                        <th class="number forecast-col-head">예측 합계</th>
                        <th class="number">예측 하루 평균</th>
                        <th class="number">점유율 (예측)</th>
                        <th class="number">추세</th>
                    </tr>
                </thead>
                <tbody>
                    <tr class="total-row">
                        <td>합계</td>
                        <td class="number">${Utils.fmt(totalRecent)}</td>
                        <td class="number forecast-col">${Utils.fmt(Math.round(totalFuture))}</td>
                        <td class="number">${Utils.fmt(Math.round(totalFuture / AppState.forecast.horizon))}</td>
                        <td class="number">100%</td><td class="number">—</td>
                    </tr>
                    ${rows.map(r => `
                        <tr>
                            <td><strong>${r.mall}</strong></td>
                            <td class="number">${Utils.fmt(r.recent)}</td>
                            <td class="number forecast-col">${Utils.fmt(Math.round(r.future))}</td>
                            <td class="number">${Utils.fmt(Math.round(r.future / AppState.forecast.horizon))}</td>
                            <td class="number">${totalFuture > 0 ? ((r.future / totalFuture) * 100).toFixed(1) + '%' : '—'}</td>
                            <td class="number ${r.slope > 0.05 ? 'text-success' : r.slope < -0.05 ? 'text-danger' : ''}">${(r.slope >= 0 ? '+' : '') + r.slope.toFixed(2)}</td>
                        </tr>
                    `).join('')}
                </tbody>
            </table>`;
        Utils.$('forecastByMall').innerHTML = html;
    }
};

/* ========================================================================
 * 12. Exporter (Excel)
 * ====================================================================== */
const Exporter = {
    run() {
        if (!AppState.pivots || !Object.keys(AppState.pivots).length) {
            Toast.warning('분석 결과가 없습니다. 먼저 분석을 실행해주세요.');
            return;
        }
        UI.showLoading('엑셀 생성 중...', 50);
        try {
            const wb = XLSX.utils.book_new();

            // 피벗 시트
            const sheets = [
                { name: '상품x쇼핑몰', data: AppState.pivots.mall },
                { name: '상품x일자',    data: AppState.pivots.product },
                { name: '상품x월',      data: AppState.pivots.productMonth },
                { name: '일자x쇼핑몰',  data: AppState.pivots.date },
                { name: '년도x쇼핑몰',  data: AppState.pivots.year },
                { name: '년도x월',      data: AppState.pivots.yearMonth }
            ];
            sheets.forEach(({ name, data }) => {
                if (!data || !data.rows) return;
                const aoa = [[Pivot.rowKeyLabel[data.rowKey] || data.rowKey, ...data.headers]];
                data.rows.forEach(r => aoa.push([r.label, r.total, ...r.values]));
                XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), name);
            });

            // 예측 결과 시트
            const fc = AppState.forecast.result;
            if (fc) {
                const aoa = [['일자', '실측', '회귀적합', '예측치', '신뢰상한', '신뢰하한']];
                fc.history.forEach(p => aoa.push([p.date, p.qty, Math.round(p.fitted * 100) / 100, '', '', '']));
                fc.forecast.forEach(p => aoa.push([p.date, '', '', Math.round(p.yhat * 100) / 100, Math.round(p.upper * 100) / 100, Math.round(p.lower * 100) / 100]));
                XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), '예측결과');
            }

            const today = new Date();
            const fname = `판매분석_${today.getFullYear()}${String(today.getMonth() + 1).padStart(2, '0')}${String(today.getDate()).padStart(2, '0')}.xlsx`;
            XLSX.writeFile(wb, fname);
            UI.progress('완료', 100);
            setTimeout(() => {
                UI.hideLoading();
                UI.setStatus(`엑셀 다운로드: ${fname}`);
                Toast.success(`엑셀 저장 완료: ${fname}`);
            }, 400);
        } catch (e) {
            UI.hideLoading();
            Toast.error('엑셀 저장 오류: ' + e.message);
            console.error(e);
        }
    }
};

/* ========================================================================
 * 13. App (부트스트랩)
 * ====================================================================== */
const App = {
    init() {
        Toast.init();
        UI.initNav();
        App.bindEvents();
        Filter.setDateRange(1);
        // 다크모드 설정 복원
        try {
            if (localStorage.getItem('salesiq-dark') === '1') {
                document.documentElement.classList.add('dark');
                Utils.$('btnDarkMode').textContent = '☀️';
                Utils.$('btnDarkMode').title = '라이트모드 전환';
            }
        } catch {}
        DataLoader.loadDummy();
        console.log('🚀 SalesIQ Console v2.0 ready');
    },

    bindEvents() {
        // 파일 업로드
        Utils.$('fileInput').addEventListener('change', DataLoader.handleFileUpload);

        // 빠른 기간
        Utils.$$('.btn-period').forEach(btn => {
            btn.addEventListener('click', (e) => {
                Utils.$$('.btn-period').forEach(b => b.classList.remove('active'));
                e.target.classList.add('active');
                Filter.setDateRange(parseInt(e.target.dataset.days));
            });
        });

        // 쇼핑몰 전체/해제 버튼
        Utils.$('btnMallAll').addEventListener('click', () => {
            Array.from(Utils.$('mallFilter').options).forEach(o => o.selected = true);
        });
        Utils.$('btnMallNone').addEventListener('click', () => {
            Array.from(Utils.$('mallFilter').options).forEach(o => o.selected = false);
        });

        // 액션 버튼
        Utils.$('btnAnalyze').addEventListener('click', App.runAnalysis);
        Utils.$('btnReset').addEventListener('click', Filter.reset);
        Utils.$('btnExport').addEventListener('click', Exporter.run);

        // 피벗 검색
        const pivotSearchEl = Utils.$('pivotSearch');
        if (pivotSearchEl) {
            pivotSearchEl.addEventListener('input', Utils.throttle(() => {
                if (AppState.pivots[AppState.currentPivot]) Pivot.renderCurrent();
            }, 200));
        }

        // 피벗 세그먼트
        Utils.$$('#pivotSegment button').forEach(b => {
            b.addEventListener('click', () => Pivot.setCurrent(b.dataset.pivot));
        });

        // 다크모드 토글
        Utils.$('btnDarkMode').addEventListener('click', () => {
            const isDark = document.documentElement.classList.toggle('dark');
            Utils.$('btnDarkMode').textContent = isDark ? '☀️' : '🌙';
            Utils.$('btnDarkMode').title = isDark ? '라이트모드 전환' : '다크모드 전환';
            try { localStorage.setItem('salesiq-dark', isDark ? '1' : '0'); } catch {}
        });

        // 예측 옵션
        Utils.$$('#forecastHorizon button').forEach(b => {
            b.addEventListener('click', () => {
                Utils.$$('#forecastHorizon button').forEach(x => x.classList.remove('active'));
                b.classList.add('active');
                AppState.forecast.horizon = parseInt(b.dataset.h);
            });
        });
        Utils.$$('#forecastModel button').forEach(b => {
            b.addEventListener('click', () => {
                Utils.$$('#forecastModel button').forEach(x => x.classList.remove('active'));
                b.classList.add('active');
                AppState.forecast.model = b.dataset.m;
            });
        });
        Utils.$('forecastWindow').addEventListener('change', (e) => {
            const v = Math.max(14, Math.min(365, parseInt(e.target.value) || 60));
            AppState.forecast.window = v;
            e.target.value = v;
        });
        Utils.$('btnRunForecast').addEventListener('click', () => {
            UI.showLoading('예측 실행 중...', 30);
            setTimeout(() => {
                ForecastUI.render();
                UI.progress('완료', 100);
                UI.setStatus(`예측 완료 (모델=${AppState.forecast.model}, ${AppState.forecast.horizon}일)`);
                setTimeout(UI.hideLoading, 300);
            }, 50);
        });
    },

    /* 메인 분석 파이프라인 */
    runAnalysis() {
        if (!AppState.rawData) { Toast.warning('데이터를 먼저 로드해주세요'); return; }
        UI.showLoading('분석 처리 중...', 0);
        // 비동기로 처리하여 UI 블로킹 회피
        setTimeout(() => {
            try {
                UI.progress('필터링...', 20);
                AppState.filteredData = Filter.apply();

                if (!AppState.filteredData.length) {
                    UI.hideLoading();
                    Toast.warning('선택한 조건에 맞는 데이터가 없습니다');
                    return;
                }

                UI.progress('피벗 생성...', 40);
                Pivot.buildAll();

                UI.progress('예측 계산...', 60);
                ForecastUI.renderCore(); // 핵심만 (KPI + 차트), 테이블은 예측 탭 진입 시 지연 로딩

                UI.progress('차트 렌더링...', 80);
                Charts.renderTrend(AppState.forecast.result);
                Charts.renderMallShare();
                Charts.renderTopProducts();

                UI.progress('히트맵 렌더링...', 90);
                if (AppState.currentPage === 'heatmap')  Heatmap.renderAll();
                if (AppState.currentPage === 'pivot')    Pivot.renderCurrent();
                if (AppState.currentPage === 'data')     DataLoader.renderDataPage();
                if (AppState.currentPage === 'forecast') ForecastUI.renderTables();

                UI.progress('KPI 갱신...', 95);
                KPI.render(AppState.forecast.result?.stats?.totalForecast);

                UI.progress('완료', 100);
                UI.setStatus(`분석 완료 (${Utils.fmt(AppState.filteredData.length)}건 / 예측 ${AppState.forecast.horizon}일)`);
                setTimeout(UI.hideLoading, 300);
            } catch (e) {
                UI.hideLoading();
                Toast.error('분석 오류: ' + e.message);
                console.error(e);
            }
        }, 30);
    }
};

/* ========================================================================
 * 부트
 * ====================================================================== */
document.addEventListener('DOMContentLoaded', App.init);
console.log('✅ analyzing_sales_data.js v2.0 loaded');
