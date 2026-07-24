<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1,minimum-scale=1">
<title>자금일보</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.0/dist/chart.umd.min.js"></script>
<style>
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#fff;--surface:#f8f9fa;--border:#e9ecef;
  --text:#1a1d23;--muted:#6c757d;
  --accent:#2563eb;--accent-bg:#eff6ff;
  --green:#16a34a;--green-bg:#f0fdf4;
  --red:#dc2626;--red-bg:#fef2f2;
  --gold:#d97706;--gold-bg:#fffbeb;
  --purple:#7c3aed;--purple-bg:#f5f3ff;
  --radius:10px;--shadow:0 1px 3px rgba(0,0,0,.06),0 1px 2px rgba(0,0,0,.04);
}
body{font-family:'Apple SD Gothic Neo','Noto Sans KR',-apple-system,sans-serif;background:var(--bg);color:var(--text);font-size:15px;line-height:1.6}
/* 헤더 */
header{background:#fff;border-bottom:1px solid var(--border);padding:0 32px;display:flex;align-items:center;gap:28px;position:sticky;top:0;z-index:100;height:60px}
.logo{font-size:20px;font-weight:700;letter-spacing:-.5px;white-space:nowrap}
.logo span{color:var(--accent)}
nav{display:flex;gap:2px;overflow-x:auto}
.nav-btn{padding:7px 18px;border:none;background:none;color:var(--muted);font-size:14px;font-weight:500;cursor:pointer;border-radius:6px;transition:.15s;white-space:nowrap;font-family:inherit}
.nav-btn:hover{background:var(--surface);color:var(--text)}
.nav-btn.active{background:var(--accent-bg);color:var(--accent);font-weight:600}
/* 메인 */
main{width:100%;padding:28px 28px}
.page{display:none}.page.active{display:block}
/* 업로드 */
.upload-tabs{display:flex;gap:8px;margin-bottom:20px;border-bottom:1px solid var(--border);padding-bottom:0}
.utab{padding:8px 18px;border:none;background:none;font-size:13px;font-weight:500;color:var(--muted);cursor:pointer;border-bottom:2px solid transparent;margin-bottom:-1px;font-family:inherit;transition:.15s}
.utab:hover{color:var(--text)}
.utab.active{color:var(--accent);border-bottom-color:var(--accent);font-weight:600}
.upload-zone{border:2px dashed var(--border);border-radius:14px;padding:40px;text-align:center;cursor:pointer;transition:.2s;background:var(--bg);margin-bottom:16px}
.upload-zone:hover,.upload-zone.drag{border-color:var(--accent);background:var(--accent-bg)}
.upload-zone.done{border-color:var(--green);background:var(--green-bg);border-style:solid}
.uz-icon{font-size:36px;margin-bottom:10px}
.uz-title{font-size:15px;font-weight:600;margin-bottom:4px}
.uz-sub{font-size:12px;color:var(--muted)}
.upload-hint{display:flex;gap:6px;flex-wrap:wrap;justify-content:center;margin-top:10px}
.hint-tag{padding:3px 10px;background:var(--surface);border:1px solid var(--border);border-radius:20px;font-size:11px;color:var(--muted)}
.file-list{display:flex;flex-direction:column;gap:6px}
.file-item{display:flex;align-items:center;gap:10px;padding:10px 14px;background:var(--surface);border:1px solid var(--border);border-radius:8px;font-size:13px}
.fi-name{flex:1;font-weight:500}.fi-cnt{color:var(--green);font-weight:600;font-size:12px}
.fi-del{border:none;background:none;cursor:pointer;color:var(--muted);font-size:16px;line-height:1}
.fi-del:hover{color:var(--red)}
/* 매핑 모달 */
.modal-bg{display:none;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:200;align-items:flex-start;justify-content:center;padding:40px 20px;overflow-y:auto}
.modal-bg.open{display:flex}
.modal{background:#fff;border-radius:16px;width:100%;max-width:680px;box-shadow:0 20px 60px rgba(0,0,0,.15)}
.modal-head{padding:20px 24px 16px;border-bottom:1px solid var(--border);display:flex;align-items:center;justify-content:space-between}
.modal-head h2{font-size:16px;font-weight:700}
.modal-close{border:none;background:none;font-size:20px;cursor:pointer;color:var(--muted);line-height:1}
.modal-body{padding:20px 24px}
.modal-foot{padding:16px 24px;border-top:1px solid var(--border);display:flex;gap:8px;justify-content:flex-end}
.map-intro{font-size:13px;color:var(--muted);margin-bottom:16px;padding:10px 14px;background:var(--accent-bg);border-radius:8px;line-height:1.6}
.map-grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-bottom:16px}
.map-row{display:flex;flex-direction:column;gap:4px}
.map-label{font-size:11px;font-weight:600;color:var(--text);display:flex;align-items:center;gap:4px}
.req{color:var(--red);font-size:10px}
.map-sel{padding:8px 10px;border:1px solid var(--border);border-radius:7px;font-size:13px;background:#fff;color:var(--text);outline:none;width:100%;font-family:inherit}
.map-sel:focus{border-color:var(--accent)}
.preview-wrap{background:var(--surface);border-radius:8px;padding:12px 14px;font-size:12px;color:var(--muted);margin-bottom:4px;max-height:100px;overflow:auto}
.preview-wrap strong{color:var(--text);font-size:11px}
/* 필터바 */
.filter-bar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:20px;padding:12px 16px;background:var(--surface);border-radius:var(--radius);border:1px solid var(--border)}
.filter-bar select,.filter-bar input{height:36px;padding:0 12px;border:1px solid var(--border);border-radius:6px;font-size:13px;background:#fff;color:var(--text);outline:none;font-family:inherit}
.filter-bar select:focus,.filter-bar input:focus{border-color:var(--accent)}
.pill-group{display:flex;gap:2px}
.pill{padding:5px 14px;border:1px solid var(--border);border-radius:20px;font-size:12px;font-weight:500;cursor:pointer;background:#fff;color:var(--muted);transition:.15s;font-family:inherit}
.pill:hover{border-color:var(--accent);color:var(--accent)}
.pill.active{background:var(--accent);border-color:var(--accent);color:#fff}
/* 요약 카드 */
.stat-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(180px,1fr));gap:14px;margin-bottom:22px}
.stat-card{background:#fff;border:1px solid var(--border);border-radius:var(--radius);padding:20px 22px;box-shadow:var(--shadow)}
.sc-label{font-size:12px;color:var(--muted);font-weight:600;text-transform:uppercase;letter-spacing:.4px;margin-bottom:6px}
.sc-value{font-size:22px;font-weight:700;letter-spacing:-.5px}
.cv-in{color:var(--accent)}.cv-out{color:var(--red)}.cv-pos{color:var(--green)}.cv-neg{color:var(--red)}.cv-n{color:var(--text)}.cv-gold{color:var(--gold)}
/* 테이블 */
.tcard{background:#fff;border:1px solid var(--border);border-radius:var(--radius);overflow:hidden;box-shadow:var(--shadow);margin-bottom:16px}
.thead-bar{display:flex;align-items:center;justify-content:space-between;padding:14px 20px;border-bottom:1px solid var(--border)}
.thead-title{font-size:14px;font-weight:600;display:flex;align-items:center;gap:6px}
.dot{width:8px;height:8px;border-radius:50%;display:inline-block}
.dot-in{background:var(--accent)}.dot-out{background:var(--red)}.dot-purple{background:var(--purple)}.dot-gold{background:var(--gold)}
.thead-total{font-size:13px;font-weight:700}
.t-in{color:var(--accent)}.t-out{color:var(--red)}
table{width:100%;border-collapse:collapse}
thead th{padding:10px 16px;text-align:left;font-size:12px;font-weight:600;color:var(--muted);background:var(--surface);border-bottom:1px solid var(--border);white-space:nowrap;text-transform:uppercase;letter-spacing:.3px;min-width:60px}
tbody td{padding:11px 16px;border-bottom:1px solid #f3f4f6;font-size:14px;word-break:break-word;vertical-align:top}
tbody tr:last-child td{border-bottom:none}
tbody tr:hover td{background:var(--surface)}
.ra{text-align:right}.nowrap{white-space:nowrap}
.cb-wrap{width:36px;padding:0!important;text-align:center;vertical-align:middle}
input[type=checkbox]{width:15px;height:15px;cursor:pointer;accent-color:var(--accent);display:block;margin:0 auto}
thead th.cb-wrap,thead th:first-child:has(input[type=checkbox]){width:36px;padding:8px 0!important;text-align:center}
.bulk-bar{display:none;align-items:center;gap:10px;padding:8px 14px;background:#fef2f2;border:1px solid #fca5a5;border-radius:8px;margin-bottom:10px;font-size:13px}
.bulk-bar.show{display:flex}
.btn-del-sel{padding:5px 14px;border:1px solid #dc2626;border-radius:6px;font-size:12px;font-weight:600;cursor:pointer;background:#dc2626;color:#fff;font-family:inherit}
.btn-del-sel:hover{background:#b91c1c}.amt-in{color:var(--accent);font-weight:600}.amt-out{color:var(--red);font-weight:600}
.tag{display:inline-flex;align-items:center;padding:2px 8px;border-radius:4px;font-size:11px;font-weight:500;background:var(--surface);color:var(--muted);white-space:nowrap}
.tag-b{background:var(--accent-bg);color:var(--accent)}.tag-r{background:var(--red-bg);color:var(--red)}
.tag-g{background:var(--green-bg);color:var(--green)}.tag-gold{background:var(--gold-bg);color:var(--gold)}
.empty{padding:40px;text-align:center;color:var(--muted);font-size:13px}
/* 2열 레이아웃 */
.two-col{display:grid;grid-template-columns:1fr 1fr;gap:16px;min-width:0}
/* 은행 카드 */
.bank-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:12px;margin-bottom:20px}
.bank-card{background:#fff;border:1px solid var(--border);border-radius:var(--radius);padding:16px 18px;box-shadow:var(--shadow)}
.bank-name{font-size:13px;font-weight:600;margin-bottom:10px}
.bank-row{display:flex;justify-content:space-between;font-size:12px;padding:4px 0;border-bottom:1px solid #f3f4f6}
.bank-row:last-child{border:none;padding-top:8px;font-weight:700;font-size:13px}
/* 차트 */
.chart-grid{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-bottom:16px}
.chart-card{background:#fff;border:1px solid var(--border);border-radius:var(--radius);padding:20px;box-shadow:var(--shadow)}
.chart-card h3{font-size:13px;font-weight:600;margin-bottom:14px}
/* 버튼 */
.btn{display:inline-flex;align-items:center;gap:6px;padding:9px 18px;border:1px solid var(--border);border-radius:7px;font-size:14px;font-weight:500;cursor:pointer;background:#fff;color:var(--text);transition:.15s;font-family:inherit}
.btn:hover{border-color:var(--accent);color:var(--accent)}
.btn-p{background:var(--accent);border-color:var(--accent);color:#fff}
.btn-p:hover{background:#1d4ed8;color:#fff;border-color:#1d4ed8}
.btn-sm{padding:4px 12px;font-size:12px}
.btn-g{background:var(--green);border-color:var(--green);color:#fff}
.btn-g:hover{background:#15803d;border-color:#15803d;color:#fff}
.sec-title{font-size:15px;font-weight:700;margin-bottom:14px}
/* 세금계산서/법인카드/현금영수증 서브탭 */
.sub-tabs{display:flex;gap:4px;margin-bottom:16px}
.sub-tab{padding:6px 16px;border:1px solid var(--border);border-radius:20px;font-size:12px;font-weight:500;cursor:pointer;background:#fff;color:var(--muted);font-family:inherit;transition:.15s}
.sub-tab:hover{border-color:var(--accent);color:var(--accent)}
.sub-tab.active{background:var(--accent);border-color:var(--accent);color:#fff}
.ie-row td { background:#f0f7ff !important; vertical-align:middle; white-space:normal; overflow:visible; padding:6px 10px; }
.ie-wrap { display:flex; flex-direction:column; gap:3px; }
.ie-label { font-size:10px; font-weight:600; color:var(--muted); text-transform:uppercase; letter-spacing:.3px; }
.ie-input { width:100%; padding:6px 10px; border:1px solid #d1d5db; border-radius:7px; font-size:13px; font-family:inherit; outline:none; background:#fff; transition:.15s; }
.ie-input:focus { border-color:var(--accent); box-shadow:0 0 0 3px rgba(37,99,235,.08); }
.ie-actions { display:flex; gap:6px; align-items:center; padding:6px 10px; background:#e8f0fe; border-top:1px solid #c7d7fa; }
.ie-save { padding:6px 16px; border:none; border-radius:6px; font-size:12px; font-weight:600; cursor:pointer; background:var(--accent); color:#fff; font-family:inherit; transition:.15s; }
.ie-save:hover { background:#1d4ed8; }
.ie-cancel { padding:6px 12px; border:1px solid var(--border); border-radius:6px; font-size:12px; cursor:pointer; background:#fff; color:var(--muted); font-family:inherit; transition:.15s; }
.ie-cancel:hover { border-color:var(--accent); color:var(--accent); }
.ie-del { padding:6px 12px; border:1px solid #fca5a5; border-radius:6px; font-size:12px; cursor:pointer; background:#fff; color:var(--red); font-family:inherit; margin-left:auto; transition:.15s; }
.ie-del:hover { background:var(--red-bg); }
.ie-hint { font-size:11px; color:var(--muted); margin-left:auto; }
.edit-btn { padding:3px 10px; border:1px solid var(--border); border-radius:5px; font-size:11px; cursor:pointer; background:#fff; color:var(--muted); font-family:inherit; white-space:nowrap; transition:.15s; }
.edit-btn:hover { border-color:var(--accent); color:var(--accent); background:var(--accent-bg); }
@media(max-width:600px){
  main{padding:12px}header{padding:0 12px}
  .two-col,.chart-grid{grid-template-columns:1fr}
  .stat-grid{grid-template-columns:repeat(2,1fr)}
  .map-grid{grid-template-columns:1fr}
}
</style>
</head>
<body>

<header>
  <div class="logo">자금<span>일보</span></div>
  <nav>
    <button class="nav-btn active" onclick="showPage('upload')">📁 업로드</button>
    <button class="nav-btn" onclick="showPage('dash')">📊 자금일보</button>
    <button class="nav-btn" onclick="showPage('exp')">📝 지출결의</button>
    <button class="nav-btn" onclick="showPage('banks')">🏦 은행별</button>
    <button class="nav-btn" onclick="showPage('inv')">🧾 세금계산서</button>
    <button class="nav-btn" onclick="showPage('card')">💳 법인카드</button>
    <button class="nav-btn" onclick="showPage('rc')">🧾 현금영수증</button>
    <button class="nav-btn" onclick="showPage('pl')">📋 손익계산서</button>
  </nav>
</header>

<main>

<!-- 업로드 -->
<div id="page-upload" class="page active">
  <div class="upload-tabs">
    <button class="utab active" onclick="setUTab('tx',this)">🏦 거래내역</button>
    <button class="utab" onclick="setUTab('inv',this)">🧾 세금계산서</button>
    <button class="utab" onclick="setUTab('card',this)">💳 법인카드</button>
    <button class="utab" onclick="setUTab('rc',this)">🧾 현금영수증</button>
  </div>

  <div id="uz-tx">
    <label for="fi-tx">
      <div class="upload-zone" id="dz-tx">
        <div class="uz-icon">🏦</div>
        <div class="uz-title">은행 거래내역 엑셀 업로드</div>
        <div class="uz-sub">클릭하거나 파일을 끌어다 놓으세요 · 업로드 후 컬럼을 직접 매핑할 수 있어요</div>
        <div class="upload-hint">
          <span class="hint-tag">국민은행</span><span class="hint-tag">기업은행</span><span class="hint-tag">신한은행</span>
          <span class="hint-tag">하나은행</span><span class="hint-tag">우리은행</span><span class="hint-tag">농협</span>
          <span class="hint-tag">카카오뱅크</span><span class="hint-tag">토스뱅크</span><span class="hint-tag">기타은행</span>
        </div>
      </div>
    </label>
    <input type="file" id="fi-tx" accept=".xlsx,.xls,.csv" multiple style="display:none" onchange="prepareFile('tx',this)">
    <div id="fl-tx" class="file-list"></div>
  </div>

  <div id="uz-inv" style="display:none">
    <div style="background:var(--accent-bg);border:1px solid #bfdbfe;border-radius:10px;padding:16px 20px;margin-bottom:14px;display:flex;align-items:flex-start;gap:16px;flex-wrap:wrap">
      <div style="flex:1;min-width:200px">
        <div style="font-size:13px;font-weight:600;margin-bottom:4px">📥 양식 다운로드 후 업로드하면 자동 인식!</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.6">양식을 다운로드 → 데이터 입력 → 업로드하면 컬럼 매핑 없이 자동으로 처리됩니다.</div>
        <div style="font-size:11px;color:var(--muted);margin-top:6px">컬럼: 작성일자 · 구분(매출/매입) · 거래처명 · 사업자등록번호 · 품목 · 공급가액 · 세액 · 합계금액 · 비고</div>
      </div>
      <button class="btn btn-p" onclick="downloadTemplate('inv')" style="white-space:nowrap">📥 양식 다운로드</button>
    </div>
    <label for="fi-inv">
      <div class="upload-zone" id="dz-inv">
        <div class="uz-icon">🧾</div>
        <div class="uz-title">세금계산서 엑셀 업로드</div>
        <div class="uz-sub">양식 파일은 자동 인식 · 다른 형식은 컬럼 매핑 화면이 나타납니다</div>
      </div>
    </label>
    <input type="file" id="fi-inv" accept=".xlsx,.xls,.csv" multiple style="display:none" onchange="prepareFile('inv',this)">
    <div id="fl-inv" class="file-list"></div>
  </div>

  <div id="uz-card" style="display:none">
    <div style="background:var(--gold-bg);border:1px solid #fde68a;border-radius:10px;padding:16px 20px;margin-bottom:14px;display:flex;align-items:flex-start;gap:16px;flex-wrap:wrap">
      <div style="flex:1;min-width:200px">
        <div style="font-size:13px;font-weight:600;margin-bottom:4px">📥 양식 다운로드 후 업로드하면 자동 인식!</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.6">양식을 다운로드 → 데이터 입력 → 업로드하면 컬럼 매핑 없이 자동으로 처리됩니다.</div>
        <div style="font-size:11px;color:var(--muted);margin-top:6px">컬럼: 사용일자 · 카드사 · 카드번호뒤4자리 · 보유자 · 사용자 · 가맹점명 · 사업자등록번호 · 공급가액 · 세액 · 합계금액 · 메모</div>
      </div>
      <button class="btn btn-p" onclick="downloadTemplate('card')" style="white-space:nowrap">📥 양식 다운로드</button>
    </div>
    <label for="fi-card">
      <div class="upload-zone" id="dz-card">
        <div class="uz-icon">💳</div>
        <div class="uz-title">법인카드 엑셀 업로드</div>
        <div class="uz-sub">양식 파일은 자동 인식 · 다른 형식은 컬럼 매핑 화면이 나타납니다</div>
      </div>
    </label>
    <input type="file" id="fi-card" accept=".xlsx,.xls,.csv" multiple style="display:none" onchange="prepareFile('card',this)">
    <div id="fl-card" class="file-list"></div>
  </div>

  <div id="uz-rc" style="display:none">
    <div style="background:var(--green-bg);border:1px solid #bbf7d0;border-radius:10px;padding:16px 20px;margin-bottom:14px;display:flex;align-items:flex-start;gap:16px;flex-wrap:wrap">
      <div style="flex:1;min-width:200px">
        <div style="font-size:13px;font-weight:600;margin-bottom:4px">📥 양식 다운로드 후 업로드하면 자동 인식!</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.6">양식을 다운로드 → 데이터 입력 → 업로드하면 컬럼 매핑 없이 자동으로 처리됩니다.</div>
        <div style="font-size:11px;color:var(--muted);margin-top:6px">컬럼: 날짜 · 구분(매출/매입) · 거래처명 · 사업자등록번호 · 공급가액 · 세액 · 합계금액 · 비고</div>
      </div>
      <button class="btn btn-p" onclick="downloadTemplate('rc')" style="white-space:nowrap">📥 양식 다운로드</button>
    </div>
    <label for="fi-rc">
      <div class="upload-zone" id="dz-rc">
        <div class="uz-icon">🧾</div>
        <div class="uz-title">현금영수증 엑셀 업로드</div>
        <div class="uz-sub">양식 파일은 자동 인식 · 다른 형식은 컬럼 매핑 화면이 나타납니다</div>
      </div>
    </label>
    <input type="file" id="fi-rc" accept=".xlsx,.xls,.csv" multiple style="display:none" onchange="prepareFile('rc',this)">
    <div id="fl-rc" class="file-list"></div>
  </div>
</div>

<!-- 자금일보 -->
<div id="page-dash" class="page">
  <div class="filter-bar">
    <div class="pill-group">
      <button class="pill active" onclick="setP('monthly',this)">월별</button>
      <button class="pill" onclick="setP('custom',this)">기간지정</button>
    </div>
    <input type="month" id="fMonth">
    <div id="fCustom" style="display:none;gap:6px;align-items:center;display:none">
      <input type="date" id="fStart"><span style="color:var(--muted);font-size:12px">~</span><input type="date" id="fEnd">
    </div>
    <select id="fBank" style="min-width:120px" onchange="renderDash()"><option value="">전체 은행</option></select>
    <select id="fCat" style="min-width:130px" onchange="renderDash()"><option value="">전체 계정과목</option></select>
    <input type="text" id="fSearch" placeholder="거래처 검색..." style="width:140px" oninput="renderDash()">
    <button class="btn btn-sm" onclick="exportExcel('dash')" style="margin-left:auto">📥 엑셀 다운로드</button>
  </div>
  <div class="stat-grid" id="dashStats"></div>
  <div class="bulk-bar" id="bulk-tx">
    <span id="bulk-tx-cnt" style="font-weight:600;color:#dc2626"></span>
    <button class="btn-del-sel" style="background:#2563eb;border-color:#2563eb" onclick="openBulkEdit('tx')">✏️ 선택 편집</button>
    <button class="btn-del-sel" onclick="delSelected('tx')">🗑 선택 삭제</button>
    <button class="btn-del-sel" style="background:#374151;border-color:#374151" onclick="delAll('tx')">전체 삭제</button>
    <button onclick="clearSel('tx')" style="border:none;background:none;cursor:pointer;color:var(--muted);font-size:12px">취소</button>
  </div>
  <div class="two-col">
    <div class="tcard">
      <div class="thead-bar">
        <div class="thead-title"><span class="dot dot-in"></span>입금 내역</div>
        <div class="thead-total t-in" id="totIn">0원</div>
      </div>
      <table><thead><tr>
        <th class="cb-wrap" style="width:36px;padding:0"><input type="checkbox" id="chk-all-in" data-t="in" onclick="toggleAll(this.dataset.t,this)"></th><th style="width:84px">날짜</th><th>거래처명</th>
        <th style="width:80px">계정과목</th><th class="ra" style="width:96px">금액</th><th style="width:80px">은행</th><th>주요내용</th><th style="width:44px"></th>
      </tr></thead><tbody id="tbIn"></tbody></table>
    </div>
    <div class="tcard">
      <div class="thead-bar">
        <div class="thead-title"><span class="dot dot-out"></span>출금 내역</div>
        <div class="thead-total t-out" id="totOut">0원</div>
      </div>
      <table><thead><tr>
        <th class="cb-wrap" style="width:36px;padding:0"><input type="checkbox" id="chk-all-out" data-t="out" onclick="toggleAll(this.dataset.t,this)"></th><th style="width:84px">날짜</th><th>거래처명</th>
        <th style="width:80px">계정과목</th><th class="ra" style="width:96px">금액</th><th style="width:80px">은행</th><th>주요내용</th><th style="width:44px"></th>
      </tr></thead><tbody id="tbOut"></tbody></table>
    </div>
  </div>
</div>


<!-- 지출결의 -->
<div id="page-exp" class="page">
  <div class="filter-bar">
    <div class="pill-group">
      <button class="pill active" onclick="setExpP('daily',this)">일별</button>
      <button class="pill" onclick="setExpP('range',this)">기간지정</button>
    </div>
    <input type="date" id="expDate">
    <div id="expRange" style="display:none;gap:6px;align-items:center">
      <input type="date" id="expStart">
      <span style="color:var(--muted);font-size:12px">~</span>
      <input type="date" id="expEnd">
    </div>
    <select id="expBank" style="min-width:120px" onchange="renderExp()"><option value="">전체 은행</option></select>
    <button class="btn btn-p" onclick="downloadExpReport()" style="margin-left:auto">📥 지출결의서 다운로드</button>
  </div>

  <!-- 요약 -->
  <div class="stat-grid" id="expStats" style="margin-bottom:16px"></div>

  <!-- 미리보기 테이블 -->
  <div class="tcard">
    <div class="thead-bar">
      <div class="thead-title">📝 지출결의 내역 미리보기</div>
      <div style="font-size:12px;color:var(--muted)" id="expLabel"></div>
    </div>
    <table style="table-layout:fixed"><thead><tr>
      <th style="width:84px">날짜</th>
      <th style="width:110px">계정과목</th>
      <th style="width:120px">거래처/수단</th>
      <th class="ra" style="width:110px">금액</th>
      <th>주요내용</th>
      <th style="width:80px">은행</th>
    </tr></thead><tbody id="tbExp"></tbody></table>
    <div id="expTotal" style="display:none;padding:10px 16px;border-top:1px solid var(--border);background:#f8f9fa;font-size:13px;font-weight:700;text-align:right"></div>
  </div>

  <!-- 안내 -->
  <div style="margin-top:14px;padding:12px 16px;background:var(--accent-bg);border-radius:8px;font-size:12px;color:var(--muted);line-height:1.7">
    💡 <strong>비용 계정과목</strong>(판관비·영업외비용)으로 분류된 출금 내역만 불러옵니다.<br>
    계정과목이 미설정이거나 재무상태표 항목(외상매입금·선급금 등)은 제외됩니다.<br>
    날짜가 다른 거래는 시트를 분리하여 엑셀로 저장됩니다.
  </div>
</div>

<!-- 은행별 -->
<div id="page-banks" class="page">
  <div class="filter-bar">
    <div class="pill-group">
      <button class="pill active" onclick="setBP('monthly',this)">월별</button>
      <button class="pill" onclick="setBP('custom',this)">기간지정</button>
    </div>
    <input type="month" id="bMonth">
    <div id="bCustom" style="display:none;gap:6px;align-items:center">
      <input type="date" id="bStart"><span style="color:var(--muted);font-size:12px">~</span><input type="date" id="bEnd">
    </div>
    <select id="bBankFilter" onchange="renderBanks()" style="min-width:130px"><option value="">전체 은행</option></select>
    <select id="bTypeFilter" onchange="renderBanks()"><option value="">입출금 전체</option><option value="in">입금만</option><option value="out">출금만</option></select>
  </div>
  <div id="bankGrid" class="bank-grid"></div>
  <div class="tcard">
    <div class="thead-bar"><div class="thead-title" id="bankTableTitle">전체 거래 내역</div></div>
    <table><thead><tr>
      <th style="width:84px">날짜</th><th style="width:100px">은행</th>
      <th>거래처명</th><th style="width:64px">구분</th><th class="ra" style="width:110px">금액</th><th>주요내용</th>
    </tr></thead><tbody id="tbBanks"></tbody></table>
  </div>
</div>

<!-- 세금계산서 -->
<div id="page-inv" class="page">
  <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:16px;flex-wrap:wrap;gap:8px">
    <div class="sub-tabs">
      <button class="sub-tab active" id="inv-s-out" onclick="setInvSub('out',this)">📤 매출(발행)</button>
      <button class="sub-tab" id="inv-s-in" onclick="setInvSub('in',this)">📥 매입(수취)</button>
    </div>
    <label for="fi-inv" class="btn btn-sm">📂 추가 업로드</label>
  </div>
  <div style="display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap">
    <select id="invCat" style="height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;font-size:12px;background:#fff;outline:none;min-width:150px" onchange="renderInv()"><option value="">전체 계정과목</option></select>
    <input type="text" id="invSearch" placeholder="거래처 검색..." style="height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;font-size:12px;width:140px;outline:none" oninput="renderInv()">
    <button class="btn btn-sm" onclick="exportExcel('inv')" style="margin-left:auto">📥 엑셀 다운로드</button>
  </div>
  <div class="stat-grid" id="invStats"></div>
  <div class="bulk-bar" id="bulk-inv">
    <span id="bulk-inv-cnt" style="font-weight:600;color:#dc2626"></span>
    <button class="btn-del-sel" style="background:#2563eb;border-color:#2563eb" onclick="openBulkEdit('inv')">✏️ 선택 편집</button>
    <button class="btn-del-sel" onclick="delSelected('inv')">🗑 선택 삭제</button>
    <button class="btn-del-sel" style="background:#374151;border-color:#374151" onclick="delAll('inv')">전체 삭제</button>
    <button onclick="clearSel('inv')" style="border:none;background:none;cursor:pointer;color:var(--muted);font-size:12px">취소</button>
  </div>
  <div class="tcard">
    <table style="table-layout:fixed"><thead><tr>
      <th class="cb-wrap" style="width:36px;padding:0"><input type="checkbox" id="chk-all-inv" data-t="inv" onclick="toggleAll(this.dataset.t,this)"></th><th style="width:90px">작성일자</th><th>거래처명</th><th style="width:110px">사업자번호</th>
      <th>품목</th><th style="width:100px">계정과목</th>
      <th class="ra" style="width:110px">공급가액</th>
      <th class="ra" style="width:90px">세액</th><th class="ra" style="width:110px">합계</th><th style="width:80px">비고</th>
    </tr></thead><tbody id="tbInv"></tbody></table>
    <div id="sumInv" style="display:none;padding:10px 16px;border-top:1px solid var(--border);background:var(--surface);font-size:13px;display:none;gap:16px;font-weight:600"></div>
  </div>
</div>

<!-- 법인카드 -->
<div id="page-card" class="page">
  <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:16px;flex-wrap:wrap;gap:8px">
    <div class="sub-tabs">
      <button class="sub-tab active" id="card-s-in" onclick="setCardSub('in',this)">📥 매입(지출)</button>
      <button class="sub-tab" id="card-s-out" onclick="setCardSub('out',this)">📤 매출(수익)</button>
    </div>
    <label for="fi-card" class="btn btn-sm">📂 추가 업로드</label>
  </div>
  <div style="display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap">
    <select id="cardCat" style="height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;font-size:12px;background:#fff;outline:none;min-width:150px" onchange="renderCard()"><option value="">전체 계정과목</option></select>
    <input type="text" id="cardSearch" placeholder="가맹점 검색..." style="height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;font-size:12px;width:140px;outline:none" oninput="renderCard()">
    <button class="btn btn-sm" onclick="exportExcel('card')" style="margin-left:auto">📥 엑셀 다운로드</button>
  </div>
  <div class="stat-grid" id="cardStats"></div>
  <div class="bulk-bar" id="bulk-card">
    <span id="bulk-card-cnt" style="font-weight:600;color:#dc2626"></span>
    <button class="btn-del-sel" style="background:#2563eb;border-color:#2563eb" onclick="openBulkEdit('card')">✏️ 선택 편집</button>
    <button class="btn-del-sel" onclick="delSelected('card')">🗑 선택 삭제</button>
    <button class="btn-del-sel" style="background:#374151;border-color:#374151" onclick="delAll('card')">전체 삭제</button>
    <button onclick="clearSel('card')" style="border:none;background:none;cursor:pointer;color:var(--muted);font-size:12px">취소</button>
  </div>
  <div class="tcard">
    <table><thead><tr id="cardHead"></tr></thead><tbody id="tbCard"></tbody></table>
    <div id="sumCard" style="display:none;padding:10px 16px;border-top:1px solid var(--border);background:var(--surface);font-size:13px;font-weight:600"></div>
  </div>
</div>

<!-- 현금영수증 -->
<div id="page-rc" class="page">
  <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:16px;flex-wrap:wrap;gap:8px">
    <div class="sub-tabs">
      <button class="sub-tab active" id="rc-s-out" onclick="setRcSub('out',this)">📤 매출(발행)</button>
      <button class="sub-tab" id="rc-s-in" onclick="setRcSub('in',this)">📥 매입(수취)</button>
    </div>
    <label for="fi-rc" class="btn btn-sm">📂 추가 업로드</label>
  </div>
  <div style="display:flex;gap:8px;margin-bottom:12px;flex-wrap:wrap">
    <select id="rcCat" style="height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;font-size:12px;background:#fff;outline:none;min-width:150px" onchange="renderRc()"><option value="">전체 계정과목</option></select>
    <input type="text" id="rcSearch" placeholder="거래처 검색..." style="height:32px;padding:0 10px;border:1px solid var(--border);border-radius:6px;font-size:12px;width:140px;outline:none" oninput="renderRc()">
    <button class="btn btn-sm" onclick="exportExcel('rc')" style="margin-left:auto">📥 엑셀 다운로드</button>
  </div>
  <div class="stat-grid" id="rcStats"></div>
  <div class="bulk-bar" id="bulk-rc">
    <span id="bulk-rc-cnt" style="font-weight:600;color:#dc2626"></span>
    <button class="btn-del-sel" style="background:#2563eb;border-color:#2563eb" onclick="openBulkEdit('rc')">✏️ 선택 편집</button>
    <button class="btn-del-sel" onclick="delSelected('rc')">🗑 선택 삭제</button>
    <button class="btn-del-sel" style="background:#374151;border-color:#374151" onclick="delAll('rc')">전체 삭제</button>
    <button onclick="clearSel('rc')" style="border:none;background:none;cursor:pointer;color:var(--muted);font-size:12px">취소</button>
  </div>
  <div class="tcard">
    <table><thead><tr>
      <th class="cb-wrap" style="width:36px;padding:0"><input type="checkbox" id="chk-all-rc" data-t="rc" onclick="toggleAll(this.dataset.t,this)"></th><th style="width:84px">날짜</th><th>거래처명</th><th style="width:100px">사업자번호</th>
      <th style="width:90px">계정과목</th><th class="ra" style="width:100px">공급가액</th><th class="ra" style="width:80px">세액</th>
      <th class="ra" style="width:100px">합계</th><th>비고</th><th style="width:44px"></th>
    </tr></thead><tbody id="tbRc"></tbody></table>
  </div>
</div>


<!-- 손익계산서 -->
<div id="page-pl" class="page">
  <div class="filter-bar">
    <div class="pill-group">
      <button class="pill active" onclick="setPLP('monthly',this)">월별</button>
      <button class="pill" onclick="setPLP('daily',this)">일별</button>
      <button class="pill" onclick="setPLP('custom',this)">기간지정</button>
    </div>
    <input type="month" id="plMonth">
    <input type="date" id="plDate" style="display:none">
    <div id="plCustom" style="display:none;gap:6px;align-items:center">
      <input type="date" id="plStart"><span style="color:var(--muted);font-size:12px">~</span><input type="date" id="plEnd">
    </div>
    <button class="btn btn-sm" onclick="exportPL()" style="margin-left:auto">📥 엑셀 다운로드</button>
  </div>

  <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px;margin-bottom:20px" id="plStats"></div>

  <div class="tcard">
    <div class="thead-bar">
      <div class="thead-title">📋 손익계산서</div>
      <div style="font-size:12px;color:var(--muted)" id="plPeriodLabel"></div>
    </div>
    <table>
      <thead><tr>
        <th style="width:40%">항목</th>
        <th class="ra" style="width:20%">금액</th>
        <th class="ra" style="width:20%">구성비</th>
        <th style="width:20%">데이터 출처</th>
      </tr></thead>
      <tbody id="tbPL"></tbody>
    </table>
  </div>
</div>


</main>


<!-- 컬럼 매핑 모달 -->
<div class="modal-bg" id="mapModal">
  <div class="modal">
    <div class="modal-head"><h2 id="mapTitle">컬럼 매핑</h2><button class="modal-close" onclick="closeMap()">✕</button></div>
    <div class="modal-body">
      <div class="map-intro" id="mapIntro"></div>
      <div id="mapExtraField" style="margin-bottom:16px;display:none"></div>
      <div class="preview-wrap" id="mapPreview"></div>
      <div class="map-grid" id="mapFields"></div>
    </div>
    <div class="modal-foot">
      <button class="btn" onclick="closeMap()">취소</button>
      <button class="btn btn-g" id="mapSaveBtn">저장 · 적용</button>
    </div>
  </div>
</div>

<!-- 일괄 편집 모달 -->
<div class="modal-bg" id="bulkEditModal">
  <div class="modal" style="max-width:440px">
    <div class="modal-head"><h2>✏️ 선택 항목 일괄 편집</h2><button class="modal-close" onclick="closeBulkEdit()">✕</button></div>
    <div class="modal-body">
      <div id="bulkEditInfo" style="font-size:13px;color:var(--muted);margin-bottom:16px;padding:10px 14px;background:var(--accent-bg);border-radius:8px"></div>
      <div class="fr"><label>계정과목 변경 <span style="font-size:10px;color:var(--muted)">(비워두면 변경 안 함)</span></label><input id="be-cat" list="pl-catlist" placeholder="계정과목 선택 또는 입력..." class="map-sel"></div>
      <div id="be-tx-extra" style="display:none">
        <div class="fr" style="margin-top:12px"><label>거래처명 변경</label><input id="be-name" placeholder="거래처명..." class="map-sel"></div>
        <div class="fr" style="margin-top:12px"><label>주요내용 변경</label><input id="be-memo" placeholder="주요내용..." class="map-sel"></div>
      </div>
    </div>
    <div class="modal-foot">
      <button class="btn" onclick="closeBulkEdit()">취소</button>
      <button class="btn btn-p" onclick="applyBulkEdit()">✅ 선택 항목에 적용</button>
    </div>
  </div>
</div>

<!-- 거래 분할 모달 -->
<div class="modal-bg" id="splitModal">
  <div class="modal" style="max-width:560px">
    <div class="modal-head"><h2>✂️ 거래 분할 입력</h2><button class="modal-close" onclick="closeSplit()">✕</button></div>
    <div class="modal-body">
      <div id="splitOrigInfo" style="background:var(--surface);border:1px solid var(--border);border-radius:8px;padding:12px 14px;margin-bottom:16px;font-size:13px"></div>
      <div style="font-size:12px;color:var(--muted);margin-bottom:10px">아래 항목들의 금액 합계가 원래 금액과 같아야 저장됩니다.</div>
      <div id="splitRows" style="display:flex;flex-direction:column;gap:8px"></div>
      <button onclick="addSplitRow()" class="btn btn-sm" style="margin-top:10px;width:100%;justify-content:center">+ 항목 추가</button>
      <div id="splitRemain" style="margin-top:12px;padding:10px 14px;border-radius:8px;font-size:13px;font-weight:600;text-align:right"></div>
    </div>
    <div class="modal-foot">
      <button class="btn" onclick="closeSplit()">취소</button>
      <button class="btn btn-p" onclick="applySplit()">✅ 분할 저장</button>
    </div>
  </div>
</div>

<datalist id="pl-catlist">
<option value="상품매출"><option value="제품매출"><option value="수입수수료"><option value="수수료수익"><option value="이자수익">
<option value="외환차익"><option value="외화환산이익"><option value="잡이익"><option value="상품매출원가"><option value="제품매출원가">
<option value="직원급여"><option value="급여"><option value="상여금"><option value="퇴직급여"><option value="복리후생비">
<option value="여비교통비"><option value="접대비"><option value="통신비"><option value="수도광열비"><option value="전력비">
<option value="세금과공과금"><option value="감가상각비"><option value="지급임차료"><option value="임차료"><option value="렌트료">
<option value="수선비"><option value="보험료"><option value="차량유지비"><option value="운반비"><option value="교육훈련비">
<option value="도서인쇄비"><option value="소모품비"><option value="지급수수료"><option value="수수료비용"><option value="보관료">
<option value="광고선전비"><option value="대손상각비"><option value="건물관리비"><option value="판매수수료"><option value="이자비용">
<option value="외환차손"><option value="외화환산손실"><option value="유형자산처분손실"><option value="잡손실"><option value="기부금">
<option value="기타수익"><option value="기타비용"><option value="법인세비용">
</datalist>


<script>
'use strict';

// ── 스토어 ─────────────────────────────────────────────
const SK={tx:'jb-tx',inv:'jb-inv',card:'jb-card',rc:'jb-rc',map:'jb-map'};
let TXS=load(SK.tx,[]),INVS=load(SK.inv,[]),CARDS=load(SK.card,[]),RCS=load(SK.rc,[]),MAPS=load(SK.map,{});
function load(k,def){try{return JSON.parse(localStorage.getItem(k)||JSON.stringify(def));}catch{return def;}}
function save(k,v){localStorage.setItem(k,JSON.stringify(v));}

// ── 유틸 ───────────────────────────────────────────────
function pNum(v){if(v==null||v==='')return 0;const n=parseFloat(String(v).replace(/[^0-9.-]/g,''));return isNaN(n)?0:n;}
function pDate(v){if(!v)return'';if(v instanceof Date)return v.toISOString().slice(0,10);const s=String(v).replace(/T.*/,'').replace(/[./]/g,'-');const m=s.match(/(\d{4})-(\d{1,2})-(\d{1,2})/);return m?m[1]+'-'+m[2].padStart(2,'0')+'-'+m[3].padStart(2,'0'):'';}
function fmt(n){return Math.abs(Number(n)).toLocaleString('ko-KR')+'원';}
function today(){return new Date().toISOString().slice(0,10);}
function thisYM(){return new Date().toISOString().slice(0,7);}
function gc(row,idx){return idx>=0?String(row[idx]||'').trim():'';}
function gn(row,idx){return idx>=0?pNum(row[idx]):0;}
function gd(row,idx){return idx>=0?pDate(row[idx]):'';}

// ── 계정과목 자동분류 ───────────────────────────────────
const CAT=[['급여',['급여','월급','임금','인건비','salary','상여']],['임차료',['임차료','월세','렌트','임대료']],['복리후생비',['식대','경조사','야유회','회식','복리후생']],['여비교통비',['교통비','출장','택시','버스','주유','기차','항공']],['통신비',['통신','kt','skt','lgu','인터넷','핸드폰','전화']],['수도광열비',['전기','수도','가스','한전','도시가스','난방']],['세금과공과금',['세금','국세','지방세','재산세','자동차세']],['광고선전비',['광고','마케팅','홍보','네이버','카카오','구글']],['보험료',['보험료','보험']],['접대비',['접대','거래처접대']],['수선비',['수선','수리','유지보수']],['소모품비',['소모품','문구','사무용품']],['운반비',['택배','운송','배송','운반']],['수수료비용',['수수료','이체수수료']],['이자비용',['이자비용','대출이자']],['차량유지비',['주차','유류','차량유지']],['이자수익',['이자수익','예금이자']],['상품매출',['매출','판매','수금','납품','잔금']],['잡이익',['환불','기타수익','잡이익']],];
function autoCat(name,memo,type){const t=(name+' '+memo).toLowerCase();for(const[cat,kws]of CAT)if(kws.some(k=>t.includes(k)))return cat;return type==='in'?'기타수익':'기타비용';}

// ── 손익 분류 ───────────────────────────────────────────
const PL_MAP={'상품매출':'매출액','제품매출':'매출액','수입수수료':'매출액','수수료수익':'매출액','임대료수익':'매출액','이자수익':'영업외수익','배당금수익':'영업외수익','외환차익':'영업외수익','외화환산이익':'영업외수익','잡이익':'영업외수익','보험금수익':'영업외수익','유형자산처분이익':'영업외수익','상품매출원가':'매출원가','제품매출원가':'매출원가','당기상품매입액':'매출원가','직원급여':'판관비','급여':'판관비','상여금':'판관비','상여':'판관비','퇴직급여':'판관비','복리후생비':'판관비','여비교통비':'판관비','접대비':'판관비','통신비':'판관비','수도광열비':'판관비','전력비':'판관비','세금과공과금':'판관비','감가상각비':'판관비','지급임차료':'판관비','임차료':'판관비','렌트료':'판관비','수선비':'판관비','보험료':'판관비','차량유지비':'판관비','운반비':'판관비','교육훈련비':'판관비','도서인쇄비':'판관비','소모품비':'판관비','지급수수료':'판관비','수수료비용':'판관비','보관료':'판관비','광고선전비':'판관비','대손상각비':'판관비','건물관리비':'판관비','판매수수료':'판관비','견본비':'판관비','무형고정자산상각':'판관비','이자비용':'영업외비용','외환차손':'영업외비용','외화환산손실':'영업외비용','유형자산처분손실':'영업외비용','잡손실':'영업외비용','재해손실':'영업외비용','기부금':'영업외비용','법인세비용':'법인세','법인세등':'법인세'};
const PL_EXCLUDE=new Set(['미착품','외상매출금','외상매입금','자금이체','미착상품','받을어음','지급어음','가지급금','가수금','예수금','선수금','선급금','단기차입금','장기차입금','선급비용','선수수익','임차보증금','선납세금','부가세예수금','부가세대급금','미지급비용','미지급금']);
function plCat(cat,type){if(cat&&PL_MAP[cat])return PL_MAP[cat];if(cat==='기타수익')return'영업외수익';if(cat==='기타비용')return'영업외비용';return type==='in'?'매출액':'판관비';}

// ── 업로드 탭 ──────────────────────────────────────────
let uTab='tx';
function setUTab(t,el){uTab=t;document.querySelectorAll('.utab').forEach(b=>b.classList.remove('active'));el.classList.add('active');['tx','inv','card','rc'].forEach(id=>{document.getElementById('uz-'+id).style.display=id===t?'':'none';});}

// ── 파일 파싱 ───────────────────────────────────────────
const TEMPLATES={
  inv:{headers:['작성일자','구분(매출/매입)','거래처명','사업자등록번호','품목','공급가액','세액','합계금액','비고'],filename:'세금계산서_양식.xlsx',label:'세금계산서'},
  card:{headers:['사용일자','카드사','카드번호뒤4자리','보유자','사용자','가맹점명','사업자등록번호','공급가액','세액','합계금액','메모'],filename:'법인카드_양식.xlsx',label:'법인카드'},
  rc:{headers:['날짜','구분(매출/매입)','거래처명','사업자등록번호','공급가액','세액','합계금액','비고'],filename:'현금영수증_양식.xlsx',label:'현금영수증'},
};

function downloadTemplate(type){
  const t=TEMPLATES[type];if(!t)return;
  const ws=XLSX.utils.aoa_to_sheet([t.headers,[]]);
  ws['!cols']=t.headers.map(()=>({wch:16}));
  const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sheet1');
  XLSX.writeFile(wb,t.filename);
}

function detectTemplate(type,hdrs){
  const t=TEMPLATES[type];if(!t)return false;
  return t.headers.filter(h=>hdrs.includes(h)).length>=Math.ceil(t.headers.length*0.7);
}

function prepareFile(type,inp){
  const files=Array.from(inp.files);inp.value='';
  if(!files.length)return;
  files.forEach(file=>{
    const reader=new FileReader();
    reader.onload=e=>{
      try{
        const wb=XLSX.read(e.target.result,{type:'array',cellDates:true});
        const ws=wb.Sheets[wb.SheetNames[0]];
        const raw=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
        let hi=0;
        for(let i=0;i<Math.min(15,raw.length);i++){if(raw[i].filter(c=>String(c).trim()).length>=3){hi=i;break;}}
        const hdrs=raw[hi].map(h=>String(h||'').trim());
        const rows=raw.slice(hi+1).filter(r=>r.some(c=>String(c).trim()));
        if(type!=='tx'&&detectTemplate(type,hdrs)){
          const n=parseTemplate(type,rows,hdrs);
          addFileItem(type,file.name,n);
          alert('✅ '+TEMPLATES[type].label+' 양식 파일 인식! '+n+'건 추가됐습니다.');
        }else{openMap(type,file.name,hdrs,rows);}
      }catch(err){alert('파일 읽기 오류: '+err.message);}
    };
    reader.readAsArrayBuffer(file);
  });
}

function handleFiles(files){
  files.forEach(file=>{
    const reader=new FileReader();
    reader.onload=e=>{
      try{
        const wb=XLSX.read(e.target.result,{type:'array',cellDates:true});
        const ws=wb.Sheets[wb.SheetNames[0]];
        const raw=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
        let hi=0;
        for(let i=0;i<Math.min(15,raw.length);i++){if(raw[i].filter(c=>String(c).trim()).length>=3){hi=i;break;}}
        const hdrs=raw[hi].map(h=>String(h||'').trim());
        const rows=raw.slice(hi+1).filter(r=>r.some(c=>String(c).trim()));
        openMap('tx',file.name,hdrs,rows);
      }catch(err){alert('파일 읽기 오류: '+err.message);}
    };
    reader.readAsArrayBuffer(file);
  });
}

// 드래그앤드롭
['tx','inv','card','rc'].forEach(t=>{
  const dz=document.getElementById('dz-'+t);if(!dz)return;
  dz.addEventListener('dragover',e=>{e.preventDefault();dz.classList.add('drag');});
  dz.addEventListener('dragleave',()=>dz.classList.remove('drag'));
  dz.addEventListener('drop',e=>{
    e.preventDefault();dz.classList.remove('drag');
    Array.from(e.dataTransfer.files).forEach(file=>{
      const reader=new FileReader();
      reader.onload=ev=>{
        try{
          const wb=XLSX.read(ev.target.result,{type:'array',cellDates:true});
          const ws=wb.Sheets[wb.SheetNames[0]];
          const raw=XLSX.utils.sheet_to_json(ws,{header:1,defval:''});
          let hi=0;for(let i=0;i<Math.min(15,raw.length);i++){if(raw[i].filter(c=>String(c).trim()).length>=3){hi=i;break;}}
          const hdrs=raw[hi].map(h=>String(h||'').trim());
          const rows=raw.slice(hi+1).filter(r=>r.some(c=>String(c).trim()));
          if(t!=='tx'&&detectTemplate(t,hdrs)){const n=parseTemplate(t,rows,hdrs);addFileItem(t,file.name,n);alert('✅ '+TEMPLATES[t].label+' '+n+'건 추가됐습니다.');}
          else openMap(t,file.name,hdrs,rows);
        }catch(err){alert('오류: '+err.message);}
      };
      reader.readAsArrayBuffer(file);
    });
  });
});

// ── 컬럼 매핑 ─────────────────────────────────────────
const FIELDS={
  tx:[{id:'date',label:'날짜',req:true,hint:'거래일, 날짜, 거래일시'},{id:'in',label:'입금액',req:false,hint:'입금, 입금액 / 또는 금액(통합) 사용'},{id:'out',label:'출금액',req:false,hint:'출금, 출금액 / 또는 금액(통합) 사용'},{id:'amount',label:'금액(통합)',req:false,hint:'금액 (양수=입금, 음수=출금)'},{id:'name',label:'거래처명',req:false,hint:'거래처, 적요, 내용, 사용처'},{id:'memo',label:'주요내용',req:false,hint:'메모, 비고, 사유'},{id:'bank',label:'은행/계좌',req:false,hint:'거래수단, 계좌, 은행명'},{id:'cat',label:'계정과목',req:false,hint:'계정과목'},{id:'balance',label:'잔액',req:false,hint:'잔액, 잔고'}],
  inv:[{id:'date',label:'작성일자',req:true,hint:'날짜, 작성일'},{id:'type',label:'구분(매출/매입)',req:false,hint:'구분, 유형'},{id:'partner',label:'거래처명',req:false,hint:'거래처, 상호'},{id:'bizno',label:'사업자번호',req:false,hint:'사업자번호'},{id:'item',label:'품목',req:false,hint:'품목, 품명'},{id:'supply',label:'공급가액',req:false,hint:'공급가액'},{id:'tax',label:'세액',req:false,hint:'세액, 부가세'},{id:'total',label:'합계금액',req:false,hint:'합계, 총액'},{id:'memo',label:'비고',req:false,hint:'비고, 메모'}],
  card:[{id:'date',label:'사용일자',req:true,hint:'날짜, 사용일, 승인일'},{id:'type',label:'구분',req:false,hint:'구분'},{id:'company',label:'카드회사',req:false,hint:'카드사, 카드회사'},{id:'cardno',label:'카드번호(뒤4)',req:false,hint:'카드번호'},{id:'holder',label:'보유자',req:false,hint:'보유자'},{id:'user',label:'사용자',req:false,hint:'사용자, 사용직원'},{id:'merchant',label:'가맹점',req:false,hint:'가맹점, 거래처, 사용처'},{id:'bizno',label:'사업자번호',req:false,hint:'사업자번호'},{id:'supply',label:'공급가액',req:false,hint:'공급가액'},{id:'tax',label:'세액/부가세',req:false,hint:'세액, 부가세'},{id:'total',label:'합계/금액',req:false,hint:'합계, 금액'},{id:'memo',label:'메모',req:false,hint:'메모, 비고, 사유'}],
  rc:[{id:'date',label:'날짜',req:true,hint:'날짜, 사용일'},{id:'type',label:'구분',req:false,hint:'구분, 유형'},{id:'partner',label:'거래처명',req:false,hint:'거래처, 상호, 가맹점'},{id:'bizno',label:'사업자번호',req:false,hint:'사업자번호'},{id:'supply',label:'공급가액',req:false,hint:'공급가액'},{id:'tax',label:'세액',req:false,hint:'세액, 부가세'},{id:'total',label:'합계/금액',req:false,hint:'합계, 금액'},{id:'memo',label:'비고',req:false,hint:'비고, 메모'}],
};
const TYPE_LABELS={tx:'거래내역',inv:'세금계산서',card:'법인카드',rc:'현금영수증'};

function openMap(type,fname,hdrs,rows){
  const savedMap=MAPS[fname]||{};
  document.getElementById('mapTitle').textContent=TYPE_LABELS[type]+' 컬럼 매핑';
  document.getElementById('mapIntro').innerHTML='<strong>'+fname+'</strong><br>엑셀 파일의 컬럼이 어떤 항목인지 선택해주세요.';
  const prev=rows.slice(0,2).map(r=>hdrs.map((h,i)=>h+': '+String(r[i]||'')).slice(0,5).join(' | ')).join('\n');
  document.getElementById('mapPreview').innerHTML='<strong>미리보기</strong><pre style="margin-top:4px;font-size:11px;white-space:pre-wrap">'+prev+'</pre>';
  const opts='<option value="">— 선택 안함 —</option>'+hdrs.map((h,i)=>'<option value="'+i+'">'+h+(rows[0]?' (예: '+String(rows[0][i]||'').slice(0,10)+')':'')+'</option>').join('');
  const hints={date:/날짜|일자|일시|거래일|작성일|사용일|승인일/i,in:/^입금$|입금액|입금금액/i,out:/^출금$|출금액|출금금액/i,amount:/^금액$/i,name:/거래처|사용처|적요|내역|내용/i,memo:/메모|비고|사유|주요/i,bank:/거래수단|계좌|은행/i,cat:/계정과목/i,balance:/잔액|잔고/i,type:/구분|유형/i,partner:/거래처|상호|공급받는자/i,bizno:/사업자/i,item:/품목|품명/i,supply:/공급가액|공급액/i,tax:/^세액$|부가세/i,total:/합계|총액/i,company:/카드사|카드회사|카드명/i,cardno:/카드번호/i,holder:/보유자/i,user:/사용자|사용직원/i,merchant:/가맹점|거래처|사용처/i};
  function autoGuess(fid){const pat=hints[fid];if(!pat)return'';const i=hdrs.findIndex(h=>pat.test(h));return i!==-1?String(i):'';}
  const fields=FIELDS[type];
  document.getElementById('mapFields').innerHTML=fields.map(f=>{
    const sv=savedMap[f.id]!==undefined?String(savedMap[f.id]):autoGuess(f.id);
    return'<div class="map-row"><div class="map-label">'+f.label+(f.req?'<span class="req">필수</span>':'')+'</div><select class="map-sel" id="mf-'+f.id+'">'+opts+'</select><div style="font-size:11px;color:var(--muted);margin-top:2px">'+f.hint+'</div></div>';
  }).join('');
  fields.forEach(f=>{const sv=savedMap[f.id]!==undefined?String(savedMap[f.id]):autoGuess(f.id);if(sv!=='')document.getElementById('mf-'+f.id).value=sv;});

  const extraDiv=document.getElementById('mapExtraField');
  const savedBank=(MAPS[fname]&&MAPS[fname].__bank)||'';
  const savedCard=(MAPS[fname]&&MAPS[fname].__card)||'';
  const bankOpts=['국민은행','기업은행','신한은행','하나은행','우리은행','농협은행','카카오뱅크','토스뱅크','SC제일은행','전북은행','부산은행','경남은행'];
  const cardOpts=['KB국민카드','신한카드','삼성카드','현대카드','롯데카드','우리카드','하나카드','BC카드','NH농협카드'];

  if(type==='tx'){
    extraDiv.style.display='';
    const isCustom=savedBank&&!bankOpts.includes(savedBank);
    extraDiv.innerHTML='<div class="map-label" style="margin-bottom:6px;font-size:12px;font-weight:600">🏦 은행명 선택 <span style="color:var(--red);font-size:10px">필수</span></div>'+
      '<div style="display:flex;gap:8px;flex-wrap:wrap"><select id="mapBank" class="map-sel" style="width:180px"><option value="">— 은행 선택 —</option>'+bankOpts.map(b=>'<option'+(savedBank===b?' selected':'')+'>'+b+'</option>').join('')+'<option value="__custom__"'+(isCustom?' selected':'')+'>직접 입력</option></select>'+
      '<input id="mapBankCustom" class="map-sel" placeholder="은행명 직접 입력" style="width:180px;display:'+(isCustom?'':'none')+'" value="'+(isCustom?savedBank:'')+'"></div>';
    const mbSel=document.getElementById('mapBank');const mbCus=document.getElementById('mapBankCustom');
    mbSel.onchange=()=>{mbCus.style.display=mbSel.value==='__custom__'?'':'none';};
  }else if(type==='card'){
    extraDiv.style.display='';
    const isCustomCard=savedCard&&!cardOpts.includes(savedCard);
    extraDiv.innerHTML='<div class="map-label" style="margin-bottom:6px;font-size:12px;font-weight:600">💳 카드사 선택</div>'+
      '<div style="display:flex;gap:8px;flex-wrap:wrap"><select id="mapCardCo" class="map-sel" style="width:180px"><option value="">— 카드사 선택 —</option>'+cardOpts.map(b=>'<option'+(savedCard===b?' selected':'')+'>'+b+'</option>').join('')+'<option value="__custom__"'+(isCustomCard?' selected':'')+'>직접 입력</option></select>'+
      '<input id="mapCardCoCustom" class="map-sel" placeholder="카드사명" style="width:180px;display:'+(isCustomCard?'':'none')+'" value="'+(isCustomCard?savedCard:'')+'"></div>';
    const ccSel=document.getElementById('mapCardCo');const ccCus=document.getElementById('mapCardCoCustom');
    ccSel.onchange=()=>{ccCus.style.display=ccSel.value==='__custom__'?'':'none';};
  }else{extraDiv.style.display='none';extraDiv.innerHTML='';}

  document.getElementById('mapSaveBtn').onclick=()=>applyMap(type,fname,hdrs,rows,fields);
  document.getElementById('mapModal').classList.add('open');
}
function closeMap(){document.getElementById('mapModal').classList.remove('open');}

function applyMap(type,fname,hdrs,rows,fields){
  const mapping={};
  fields.forEach(f=>{const v=document.getElementById('mf-'+f.id).value;mapping[f.id]=v!==''?parseInt(v):-1;});
  if(mapping.date===-1){alert('날짜 컬럼은 필수입니다.');return;}
  if(type==='tx'){
    const bankSel=document.getElementById('mapBank');
    const bankName=bankSel&&bankSel.value==='__custom__'?document.getElementById('mapBankCustom').value.trim():(bankSel?bankSel.value:'');
    if(!bankName){alert('은행명을 선택해주세요.');return;}
    mapping.__bank=bankName;
  }else if(type==='card'){
    const ccSel=document.getElementById('mapCardCo');
    const cardCo=ccSel&&ccSel.value==='__custom__'?document.getElementById('mapCardCoCustom').value.trim():(ccSel?ccSel.value:'');
    mapping.__card=cardCo;
  }
  MAPS[fname]=mapping;save(SK.map,MAPS);
  closeMap();
  let added=0;
  if(type==='tx')added=parseTx(rows,mapping,fname);
  else if(type==='inv')added=parseInv(rows,mapping);
  else if(type==='card')added=parseCard(rows,mapping);
  else if(type==='rc')added=parseRc(rows,mapping);
  addFileItem(type,fname,added);
  alert('✅ '+added+'건 추가됐습니다.');
}

function parseTx(rows,m,fname){
  const existing=new Set(TXS.map(t=>t.date+'|'+t.amount+'|'+t.type+'|'+t.name));
  let n=0;
  rows.forEach(row=>{
    const date=gd(row,m.date);if(!date)return;
    const bankRaw=m.__bank||gc(row,m.bank)||fname.replace(/\.[^.]+$/,'').slice(0,10);
    const name=gc(row,m.name);const memo=gc(row,m.memo);const cat=gc(row,m.cat);
    let inAmt=0,outAmt=0;
    if(m.in>=0||m.out>=0){inAmt=gn(row,m.in);outAmt=gn(row,m.out);}
    else if(m.amount>=0){const v=gn(row,m.amount);if(v>0)inAmt=v;else outAmt=Math.abs(v);}
    if(!inAmt&&!outAmt)return;
    const addRow=(amount,type)=>{
      const key=date+'|'+amount+'|'+type+'|'+name;
      if(existing.has(key))return;existing.add(key);
      TXS.push({id:Date.now().toString(36)+(Math.random()*1e6|0)+n,date,type,amount,name,memo,bank:bankRaw,cat:cat||autoCat(name,memo,type)});n++;
    };
    if(inAmt)addRow(inAmt,'in');if(outAmt)addRow(outAmt,'out');
  });
  save(SK.tx,TXS);refreshBankSelects();return n;
}

function parseTemplate(type,rows,hdrs){
  const t=TEMPLATES[type];const h=t.headers;const fi=name=>h.indexOf(name);let n=0;
  if(type==='inv'){rows.forEach(row=>{const date=pDate(row[fi('작성일자')]);if(!date)return;const supply=pNum(row[fi('공급가액')]);const tax=pNum(row[fi('세액')]);const total=pNum(row[fi('합계금액')])||supply+tax;const typeRaw=String(row[fi('구분(매출/매입)')]||'').trim();INVS.push({id:Date.now().toString(36)+n,date,type:typeRaw.includes('매입')?'in':'out',partner:String(row[fi('거래처명')]||'').trim(),bizno:String(row[fi('사업자등록번호')]||'').trim(),item:String(row[fi('품목')]||'').trim(),supply,tax,total,cat:'',memo:String(row[fi('비고')]||'').trim()});n++;});save(SK.inv,INVS);}
  if(type==='card'){rows.forEach(row=>{const date=pDate(row[fi('사용일자')]);if(!date)return;const supply=pNum(row[fi('공급가액')]);const tax=pNum(row[fi('세액')]);const total=pNum(row[fi('합계금액')])||supply+tax;CARDS.push({id:Date.now().toString(36)+n,date,type:'in',company:String(row[fi('카드사')]||'').trim(),cardno:String(row[fi('카드번호뒤4자리')]||'').trim(),holder:String(row[fi('보유자')]||'').trim(),user:String(row[fi('사용자')]||'').trim(),merchant:String(row[fi('가맹점명')]||'').trim(),bizno:String(row[fi('사업자등록번호')]||'').trim(),supply,tax,total,cat:'',memo:String(row[fi('메모')]||'').trim()});n++;});save(SK.card,CARDS);}
  if(type==='rc'){rows.forEach(row=>{const date=pDate(row[fi('날짜')]);if(!date)return;const supply=pNum(row[fi('공급가액')]);const tax=pNum(row[fi('세액')]);const total=pNum(row[fi('합계금액')])||supply+tax;const typeRaw=String(row[fi('구분(매출/매입)')]||'').trim();RCS.push({id:Date.now().toString(36)+n,date,type:typeRaw.includes('매입')?'in':'out',partner:String(row[fi('거래처명')]||'').trim(),bizno:String(row[fi('사업자등록번호')]||'').trim(),supply,tax,total,cat:'',memo:String(row[fi('비고')]||'').trim()});n++;});save(SK.rc,RCS);}
  return n;
}

function parseInv(rows,m){let n=0;rows.forEach(row=>{const date=gd(row,m.date);if(!date)return;const supply=gn(row,m.supply);const tax=m.tax>=0?gn(row,m.tax):Math.round(supply*0.1);const total=m.total>=0?gn(row,m.total):supply+tax;const typeRaw=gc(row,m.type);INVS.push({id:Date.now().toString(36)+n,date,type:typeRaw.includes('매입')?'in':'out',partner:gc(row,m.partner),bizno:gc(row,m.bizno),item:gc(row,m.item),supply,tax,total,cat:'',memo:gc(row,m.memo)});n++;});save(SK.inv,INVS);return n;}
function parseCard(rows,m){let n=0;rows.forEach(row=>{const date=gd(row,m.date);if(!date)return;const total=gn(row,m.total);const tax=m.tax>=0?gn(row,m.tax):Math.round(total/11);const supply=m.supply>=0?gn(row,m.supply):total-tax;const typeRaw=gc(row,m.type);CARDS.push({id:Date.now().toString(36)+n,date,type:typeRaw.includes('매출')?'out':'in',company:gc(row,m.company)||m.__card||'',cardno:gc(row,m.cardno),holder:gc(row,m.holder),user:gc(row,m.user),merchant:gc(row,m.merchant),bizno:gc(row,m.bizno),supply,tax,total,cat:'',memo:gc(row,m.memo)});n++;});save(SK.card,CARDS);return n;}
function parseRc(rows,m){let n=0;rows.forEach(row=>{const date=gd(row,m.date);if(!date)return;const supply=gn(row,m.supply);const tax=m.tax>=0?gn(row,m.tax):Math.round(supply*0.1);const total=m.total>=0?gn(row,m.total):supply+tax;const typeRaw=gc(row,m.type);RCS.push({id:Date.now().toString(36)+n,date,type:typeRaw.includes('매입')?'in':'out',partner:gc(row,m.partner),bizno:gc(row,m.bizno),supply,tax,total,cat:'',memo:gc(row,m.memo)});n++;});save(SK.rc,RCS);return n;}

function addFileItem(type,fname,n){const fl=document.getElementById('fl-'+type);if(!fl)return;const el=document.createElement('div');el.className='file-item';el.innerHTML='<span>📄</span><span class="fi-name">'+fname+'</span><span class="fi-cnt">+'+n+'건</span>';fl.appendChild(el);}

// ── 은행/계정 셀렉트 갱신 ──────────────────────────────
function refreshBankSelects(){
  const banks=[...new Set(TXS.map(t=>t.bank).filter(Boolean))].sort();
  ['fBank','bBankFilter','expBank'].forEach(id=>{const el=document.getElementById(id);if(!el)return;const v=el.value;el.innerHTML='<option value="">전체 은행</option>'+banks.map(b=>'<option value="'+b+'"'+(v===b?' selected':'')+'>'+b+'</option>').join('');});
}
function refreshCatSelect(selId,data,catFn){
  const el=document.getElementById(selId);if(!el)return;
  const v=el.value;const cats=[...new Set(data.map(catFn).filter(Boolean))].sort();
  el.innerHTML='<option value="">전체 계정과목</option>'+cats.map(c=>'<option value="'+c+'"'+(v===c?' selected':'')+'>'+c+'</option>').join('');
}

// ── 페이지 전환 ───────────────────────────────────────
function showPage(id){
  document.querySelectorAll('.page').forEach(p=>p.classList.remove('active'));
  document.querySelectorAll('.nav-btn').forEach(b=>b.classList.remove('active'));
  document.getElementById('page-'+id).classList.add('active');
  const pages=['upload','dash','exp','banks','inv','card','rc','pl'];
  const i=pages.indexOf(id);if(i>=0)document.querySelectorAll('.nav-btn')[i].classList.add('active');
  if(id==='dash')renderDash();
  else if(id==='exp')renderExp();
  else if(id==='banks')renderBanks();
  else if(id==='inv')renderInv();
  else if(id==='card')renderCard();
  else if(id==='rc')renderRc();
  else if(id==='pl')renderPL();
}

// ── 기간 설정 ─────────────────────────────────────────
let pMode='monthly',bPMode='monthly';
function setP(mode,el){pMode=mode;document.querySelectorAll('#page-dash .pill').forEach(b=>b.classList.remove('active'));el.classList.add('active');document.getElementById('fMonth').style.display=mode==='monthly'?'':'none';document.getElementById('fCustom').style.display=mode==='custom'?'flex':'none';renderDash();}
function setBP(mode,el){bPMode=mode;document.querySelectorAll('#page-banks .pill').forEach(b=>b.classList.remove('active'));el.classList.add('active');document.getElementById('bMonth').style.display=mode==='monthly'?'':'none';document.getElementById('bCustom').style.display=mode==='custom'?'flex':'none';renderBanks();}
function getRange(){if(pMode==='monthly'){const m=document.getElementById('fMonth').value||thisYM();const last=new Date(+m.slice(0,4),+m.slice(5),0).getDate();return{s:m+'-01',e:m+'-'+String(last).padStart(2,'0')};}return{s:document.getElementById('fStart').value||thisYM()+'-01',e:document.getElementById('fEnd').value||today()};}
function getBRange(){if(bPMode==='monthly'){const m=document.getElementById('bMonth').value||thisYM();const last=new Date(+m.slice(0,4),+m.slice(5),0).getDate();return{s:m+'-01',e:m+'-'+String(last).padStart(2,'0')};}return{s:document.getElementById('bStart').value||thisYM()+'-01',e:document.getElementById('bEnd').value||today()};}

// ── 자금일보 ──────────────────────────────────────────
let editingId=null;
function startEdit(id){editingId=id;renderDash();setTimeout(()=>document.getElementById('ei-name-'+id)?.focus(),50);}
function cancelEdit(){editingId=null;renderDash();}
function saveEdit(id){
  const idx=TXS.findIndex(t=>t.id===id);if(idx===-1)return;
  const nEl=document.getElementById('ei-name-'+id);const cEl=document.getElementById('ei-cat-'+id);const aEl=document.getElementById('ei-amt-'+id);const mEl=document.getElementById('ei-memo-'+id);
  if(nEl)TXS[idx].name=nEl.value.trim();if(cEl)TXS[idx].cat=cEl.value.trim();if(aEl)TXS[idx].amount=Math.abs(parseFloat(aEl.value)||TXS[idx].amount);if(mEl)TXS[idx].memo=mEl.value.trim();
  save(SK.tx,TXS);editingId=null;renderDash();
}
function delTx(id){if(!confirm('삭제할까요?'))return;TXS=TXS.filter(t=>t.id!==id);save(SK.tx,TXS);editingId=null;renderDash();}
function ieKey(e){if(e.key==='Enter'){e.preventDefault();if(editingId)saveEdit(editingId);}if(e.key==='Escape')cancelEdit();}

function renderDash(){
  const{s,e}=getRange();
  const bank=document.getElementById('fBank').value;
  const fcat=document.getElementById('fCat').value;
  const q=document.getElementById('fSearch').value.toLowerCase();
  const all=TXS.filter(t=>t.date>=s&&t.date<=e).filter(t=>!bank||t.bank===bank).filter(t=>!fcat||t.cat===fcat).filter(t=>!q||(t.name+t.memo).toLowerCase().includes(q)).sort((a,b)=>b.date.localeCompare(a.date));
  const ins=all.filter(t=>t.type==='in'),outs=all.filter(t=>t.type==='out');
  const tIn=ins.reduce((s,t)=>s+t.amount,0),tOut=outs.reduce((s,t)=>s+t.amount,0),net=tIn-tOut;
  document.getElementById('dashStats').innerHTML=[['총 입금',fmt(tIn),'cv-in'],['총 출금',fmt(tOut),'cv-out'],['순 유동',(net>=0?'+':'')+fmt(net),net>=0?'cv-pos':'cv-neg'],['거래 건수',all.length+'건','cv-n']].map(([l,v,c])=>'<div class="stat-card"><div class="sc-label">'+l+'</div><div class="sc-value '+c+'">'+v+'</div></div>').join('');
  document.getElementById('totIn').textContent=fmt(tIn);document.getElementById('totOut').textContent=fmt(tOut);
  refreshBankSelects();
  refreshCatSelect('fCat',TXS.filter(t=>{const{s,e}=getRange();return t.date>=s&&t.date<=e;}),t=>t.cat);
  const catList=[...new Set(TXS.map(t=>t.cat).filter(Boolean))].sort();
  const makeRow=(t,type)=>{
    if(editingId===t.id){
      return'<tr class="ie-row" id="er-'+t.id+'" data-eid="'+t.id+'"><td class="cb-wrap" style="width:36px;min-width:36px;padding:4px 0"><input type="checkbox" class="chk-tx chk-tx-'+type+'" data-id="'+t.id+'" data-type="tx" onclick="onCheck(this.dataset.type,this.dataset.id,this)"></td>'+
        '<td class="nowrap" style="font-size:12px;color:var(--muted)">'+t.date+'</td>'+
        '<td><div class="ie-wrap"><div class="ie-label">거래처명</div><input class="ie-input" id="ei-name-'+t.id+'" value="'+t.name.replace(/"/g,'&quot;')+'" list="pl-catlist" onkeydown="ieKey(event)"></div></td>'+
        '<td><div class="ie-wrap"><div class="ie-label">계정과목</div><input class="ie-input" id="ei-cat-'+t.id+'" value="'+t.cat.replace(/"/g,'&quot;')+'" list="pl-catlist" onkeydown="ieKey(event)"></div></td>'+
        '<td><div class="ie-wrap"><div class="ie-label">금액</div><input class="ie-input" id="ei-amt-'+t.id+'" type="number" value="'+t.amount+'" style="text-align:right" onkeydown="ieKey(event)"></div></td>'+
        '<td><span class="tag" style="font-size:11px;background:#f1f5f9;color:#475569">'+t.bank+'</span></td>'+
        '<td><div class="ie-wrap"><div class="ie-label">주요내용</div><input class="ie-input" id="ei-memo-'+t.id+'" value="'+t.memo.replace(/"/g,'&quot;')+'" onkeydown="ieKey(event)"></div></td>'+
        '<td style="vertical-align:middle;white-space:nowrap"><button class="ie-save" data-id="'+t.id+'" onclick="saveEdit(this.dataset.id)">✓저장</button></td></tr>'+
        '<tr class="ie-row"><td colspan="8" style="padding:0"><div class="ie-actions"><span class="ie-hint">Enter저장 · Esc취소</span><button class="ie-cancel" onclick="cancelEdit()">취소</button><button class="ie-del" data-id="'+t.id+'" onclick="delTx(this.dataset.id)">🗑 삭제</button></div></td></tr>';
    }
    return'<tr id="r-'+t.id+'"><td class="cb-wrap" style="width:36px;min-width:36px;padding:4px 0"><input type="checkbox" class="chk-tx chk-tx-'+type+'" data-id="'+t.id+'" data-type="tx" onclick="onCheck(this.dataset.type,this.dataset.id,this)"></td>'+
      '<td class="nowrap" style="font-size:12px;color:var(--muted);min-width:80px">'+t.date+'</td>'+
      '<td style="min-width:100px">'+t.name+'</td>'+
      '<td style="min-width:80px"><span class="tag '+(type==='in'?'tag-b':'tag-r')+'">'+t.cat+'</span></td>'+
      '<td class="ra nowrap '+(type==='in'?'amt-in':'amt-out')+'" style="min-width:90px">'+fmt(t.amount)+'</td>'+
      '<td><span class="tag" style="font-size:11px;background:#f1f5f9;color:#475569">'+t.bank+'</span></td>'+
      '<td style="color:var(--muted);font-size:12px;min-width:100px">'+t.memo+'</td>'+
      '<td class="nowrap" style="display:flex;gap:3px"><button class="edit-btn" data-id="'+t.id+'" onclick="startEdit(this.dataset.id)">편집</button><button class="edit-btn" data-id="'+t.id+'" onclick="openSplit(this.dataset.id)" style="color:var(--accent)">분할</button></td></tr>';
  };
  document.getElementById('tbIn').innerHTML=ins.length?ins.map(t=>makeRow(t,'in')).join(''):'<tr><td colspan="8" class="empty">입금 내역 없음</td></tr>';
  document.getElementById('tbOut').innerHTML=outs.length?outs.map(t=>makeRow(t,'out')).join(''):'<tr><td colspan="8" class="empty">출금 내역 없음</td></tr>';
}

// ── 은행별 ────────────────────────────────────────────
function renderBanks(){
  const{s,e}=getBRange();
  refreshBankSelects();
  const bfVal=document.getElementById('bBankFilter')?.value||'';
  const typeFilter=document.getElementById('bTypeFilter')?.value||'';
  const allTx=TXS.filter(t=>t.date>=s&&t.date<=e);
  const all=allTx.filter(t=>!bfVal||t.bank===bfVal).filter(t=>!typeFilter||t.type===typeFilter).sort((a,b)=>b.date.localeCompare(a.date));
  const banks=bfVal?[bfVal]:[...new Set(allTx.map(t=>t.bank).filter(Boolean))].sort();
  const ttl=document.getElementById('bankTableTitle');if(ttl)ttl.textContent=(bfVal||'전체')+' 거래 내역 ('+all.length+'건)';
  document.getElementById('bankGrid').innerHTML=banks.map(b=>{
    const bt=allTx.filter(t=>t.bank===b);
    const bi=bt.filter(t=>t.type==='in').reduce((s,t)=>s+t.amount,0);
    const bo=bt.filter(t=>t.type==='out').reduce((s,t)=>s+t.amount,0);
    const net=bi-bo;
    return'<div class="bank-card"><div class="bank-name">🏦 '+b+'</div><div class="bank-row"><span>입금</span><span style="color:var(--accent);font-weight:600">+'+fmt(bi)+'</span></div><div class="bank-row"><span>출금</span><span style="color:var(--red);font-weight:600">-'+fmt(bo)+'</span></div><div class="bank-row"><span>순유동</span><span style="color:'+(net>=0?'var(--green)':'var(--red)')+';">'+(net>=0?'+':'')+fmt(net)+'</span></div></div>';
  }).join('')||'<div style="color:var(--muted);font-size:13px">데이터 없음</div>';
  document.getElementById('tbBanks').innerHTML=all.length?all.map(t=>
    '<tr><td class="nowrap" style="font-size:12px;color:var(--muted)">'+t.date+'</td><td class="nowrap"><span class="tag">'+t.bank+'</span></td><td>'+t.name+'</td><td class="nowrap"><span class="tag '+(t.type==='in'?'tag-b':'tag-r')+'">'+(t.type==='in'?'입금':'출금')+'</span></td><td class="ra nowrap '+(t.type==='in'?'amt-in':'amt-out')+'">'+fmt(t.amount)+'</td><td style="color:var(--muted);font-size:12px">'+t.memo+'</td></tr>'
  ).join(''):'<tr><td colspan="6" class="empty">데이터 없음</td></tr>';
}

// ── 세금계산서 ────────────────────────────────────────
let invSub='out',invEditId=null;
function setInvSub(t,el){invSub=t;document.querySelectorAll('.sub-tab[id^="inv-s"]').forEach(b=>b.classList.remove('active'));el.classList.add('active');const ic=document.getElementById('invCat');const is=document.getElementById('invSearch');if(ic)ic.value='';if(is)is.value='';renderInv();}
function startInvEdit(id){invEditId=id;renderInv();setTimeout(()=>document.getElementById('inv-cat-'+id)?.focus(),50);}
function cancelInvEdit(){invEditId=null;renderInv();}
function saveInvEdit(id){const idx=INVS.findIndex(r=>r.id===id);if(idx!==-1)INVS[idx].cat=document.getElementById('inv-cat-'+id)?.value?.trim()||'';save(SK.inv,INVS);invEditId=null;renderInv();}

function renderInv(){
  const catVal=document.getElementById('invCat')?.value||'';
  const sq=(document.getElementById('invSearch')?.value||'').toLowerCase();
  refreshCatSelect('invCat',INVS.filter(r=>r.type===invSub),r=>r.cat);
  const rows=INVS.filter(r=>r.type===invSub).filter(r=>!catVal||r.cat===catVal).filter(r=>!sq||(r.partner+r.item+r.memo).toLowerCase().includes(sq)).sort((a,b)=>b.date.localeCompare(a.date));
  const sup=rows.reduce((s,r)=>s+(r.supply||0),0),tax=rows.reduce((s,r)=>s+(r.tax||0),0),tot=rows.reduce((s,r)=>s+(r.total||0),0);
  document.getElementById('invStats').innerHTML=[['공급가액',fmt(sup),invSub==='out'?'cv-in':'cv-out'],['세액',fmt(tax),'cv-gold'],['합계금액',fmt(tot),'cv-n'],[invSub==='out'?'발행건수':'수취건수',rows.length+'건','cv-n']].map(([l,v,c])=>'<div class="stat-card"><div class="sc-label">'+l+'</div><div class="sc-value '+c+'">'+v+'</div></div>').join('');
  document.getElementById('tbInv').innerHTML=rows.length?rows.map(r=>{
    const catC=invEditId===r.id
      ?'<td style="padding:4px 8px"><div style="display:flex;gap:4px"><input id="inv-cat-'+r.id+'" value="'+(r.cat||'').replace(/"/g,'&quot;')+'" list="pl-catlist" class="ie-input" style="width:110px"><button class="ie-save" onclick="saveInvEdit(this.dataset.id)" data-id="'+r.id+'" style="padding:3px 8px">✓</button><button class="ie-cancel" onclick="cancelInvEdit()" style="padding:3px 6px">✕</button></div></td>'
      :'<td><div style="display:flex;align-items:center;gap:4px"><span class="tag" style="flex:1">'+(r.cat||'미설정')+'</span><button class="edit-btn" data-id="'+r.id+'" onclick="startInvEdit(this.dataset.id)" style="font-size:10px;padding:1px 6px">편집</button></div></td>';
    return'<tr><td class="cb-wrap" style="width:36px;min-width:36px;padding:4px 0"><input type="checkbox" class="chk-inv" data-id="'+r.id+'" data-type="inv" onclick="onCheck(this.dataset.type,this.dataset.id,this)"></td><td class="nowrap" style="font-size:12px;color:var(--muted)">'+r.date+'</td><td>'+r.partner+'</td><td style="font-size:11px">'+r.bizno+'</td><td>'+r.item+'</td>'+catC+'<td class="ra nowrap '+(invSub==='out'?'amt-in':'amt-out')+'">'+fmt(r.supply)+'</td><td class="ra nowrap" style="color:var(--gold)">'+fmt(r.tax)+'</td><td class="ra nowrap" style="font-weight:600">'+fmt(r.total)+'</td><td style="color:var(--muted);font-size:12px">'+r.memo+'</td></tr>';
  }).join(''):'<tr><td colspan="10" class="empty">내역 없음</td></tr>';
  const si=document.getElementById('sumInv');
  if(rows.length){si.style.display='flex';si.innerHTML='<span>'+rows.length+'건</span><span>공급가액 '+fmt(sup)+'</span><span style="color:var(--gold)">세액 '+fmt(tax)+'</span><strong>합계 '+fmt(tot)+'</strong>';}
  else si.style.display='none';
}

// ── 법인카드 ──────────────────────────────────────────
let cardSub='in',cardEditId=null;
function setCardSub(t,el){cardSub=t;document.querySelectorAll('.sub-tab[id^="card-s"]').forEach(b=>b.classList.remove('active'));el.classList.add('active');const cc=document.getElementById('cardCat');const cs=document.getElementById('cardSearch');if(cc)cc.value='';if(cs)cs.value='';renderCard();}
function startCardEdit(id){cardEditId=id;renderCard();setTimeout(()=>document.getElementById('card-cat-'+id)?.focus(),50);}
function cancelCardEdit(){cardEditId=null;renderCard();}
function saveCardEdit(id){const idx=CARDS.findIndex(r=>r.id===id);if(idx!==-1)CARDS[idx].cat=document.getElementById('card-cat-'+id)?.value?.trim()||'';save(SK.card,CARDS);cardEditId=null;renderCard();}

function renderCard(){
  const catVal=document.getElementById('cardCat')?.value||'';
  const sq=(document.getElementById('cardSearch')?.value||'').toLowerCase();
  refreshCatSelect('cardCat',CARDS.filter(r=>r.type===cardSub),r=>r.cat);
  const rows=CARDS.filter(r=>r.type===cardSub).filter(r=>!catVal||r.cat===catVal).filter(r=>!sq||(r.merchant+r.memo).toLowerCase().includes(sq)).sort((a,b)=>b.date.localeCompare(a.date));
  const sup=rows.reduce((s,r)=>s+(r.supply||0),0),tax=rows.reduce((s,r)=>s+(r.tax||0),0),tot=rows.reduce((s,r)=>s+(r.total||0),0);
  document.getElementById('cardStats').innerHTML=[['공급가액',fmt(sup),cardSub==='in'?'cv-out':'cv-in'],['세액',fmt(tax),'cv-gold'],['합계금액',fmt(tot),'cv-n'],['건수',rows.length+'건','cv-n']].map(([l,v,c])=>'<div class="stat-card"><div class="sc-label">'+l+'</div><div class="sc-value '+c+'">'+v+'</div></div>').join('');
  if(cardSub==='in'){
    document.getElementById('cardHead').innerHTML='<th class="cb-wrap" style="width:36px;padding:0"><input type="checkbox" id="chk-all-card" data-t="card" onclick="toggleAll(this.dataset.t,this)"></th><th style="width:84px">날짜</th><th style="width:80px">카드회사</th><th style="width:60px">뒤4자리</th><th>보유자</th><th>사용자</th><th>가맹점</th><th style="width:90px">사업자번호</th><th style="width:90px">계정과목</th><th class="ra" style="width:88px">공급가액</th><th class="ra" style="width:68px">세액</th><th class="ra" style="width:88px">합계</th><th>메모</th>';
    document.getElementById('tbCard').innerHTML=rows.length?rows.map(r=>{
      const catC=cardEditId===r.id
        ?'<td style="padding:4px 8px"><div style="display:flex;gap:4px"><input id="card-cat-'+r.id+'" value="'+(r.cat||'').replace(/"/g,'&quot;')+'" list="pl-catlist" class="ie-input" style="width:100px"><button class="ie-save" onclick="saveCardEdit(this.dataset.id)" data-id="'+r.id+'" style="padding:3px 8px">✓</button><button class="ie-cancel" onclick="cancelCardEdit()" style="padding:3px 6px">✕</button></div></td>'
        :'<td><div style="display:flex;align-items:center;gap:4px"><span class="tag" style="flex:1">'+(r.cat||'미설정')+'</span><button class="edit-btn" data-id="'+r.id+'" onclick="startCardEdit(this.dataset.id)" style="font-size:10px;padding:1px 6px">편집</button></div></td>';
      return'<tr><td class="cb-wrap" style="width:36px;min-width:36px;padding:4px 0"><input type="checkbox" class="chk-card" data-id="'+r.id+'" data-type="card" onclick="onCheck(this.dataset.type,this.dataset.id,this)"></td><td style="font-size:12px;color:var(--muted)">'+r.date+'</td><td>'+r.company+'</td><td style="font-size:11px">'+r.cardno+'</td><td>'+r.holder+'</td><td>'+r.user+'</td><td>'+r.merchant+'</td><td style="font-size:11px">'+r.bizno+'</td>'+catC+'<td class="ra nowrap amt-out">'+fmt(r.supply)+'</td><td class="ra nowrap" style="color:var(--gold)">'+fmt(r.tax)+'</td><td class="ra nowrap" style="font-weight:600">'+fmt(r.total)+'</td><td style="color:var(--muted);font-size:12px">'+r.memo+'</td></tr>';
    }).join(''):'<tr><td colspan="13" class="empty">내역 없음</td></tr>';
  }else{
    document.getElementById('cardHead').innerHTML='<th class="cb-wrap" style="width:36px;padding:0"><input type="checkbox" id="chk-all-card" data-t="card" onclick="toggleAll(this.dataset.t,this)"></th><th style="width:84px">날짜</th><th>가맹점/거래처</th><th style="width:100px">사업자번호</th><th style="width:90px">계정과목</th><th class="ra" style="width:100px">공급가액</th><th class="ra" style="width:80px">세액</th><th class="ra" style="width:100px">합계</th><th>메모</th>';
    document.getElementById('tbCard').innerHTML=rows.length?rows.map(r=>{
      const catC=cardEditId===r.id
        ?'<td style="padding:4px 8px"><div style="display:flex;gap:4px"><input id="card-cat-'+r.id+'" value="'+(r.cat||'').replace(/"/g,'&quot;')+'" list="pl-catlist" class="ie-input" style="width:100px"><button class="ie-save" onclick="saveCardEdit(this.dataset.id)" data-id="'+r.id+'" style="padding:3px 8px">✓</button><button class="ie-cancel" onclick="cancelCardEdit()" style="padding:3px 6px">✕</button></div></td>'
        :'<td><div style="display:flex;align-items:center;gap:4px"><span class="tag" style="flex:1">'+(r.cat||'미설정')+'</span><button class="edit-btn" data-id="'+r.id+'" onclick="startCardEdit(this.dataset.id)" style="font-size:10px;padding:1px 6px">편집</button></div></td>';
      return'<tr><td class="cb-wrap" style="width:36px;min-width:36px;padding:4px 0"><input type="checkbox" class="chk-card" data-id="'+r.id+'" data-type="card" onclick="onCheck(this.dataset.type,this.dataset.id,this)"></td><td style="font-size:12px;color:var(--muted)">'+r.date+'</td><td>'+r.merchant+'</td><td style="font-size:11px">'+r.bizno+'</td>'+catC+'<td class="ra nowrap amt-in">'+fmt(r.supply)+'</td><td class="ra nowrap" style="color:var(--gold)">'+fmt(r.tax)+'</td><td class="ra nowrap" style="font-weight:600">'+fmt(r.total)+'</td><td style="color:var(--muted);font-size:12px">'+r.memo+'</td></tr>';
    }).join(''):'<tr><td colspan="9" class="empty">내역 없음</td></tr>';
  }
  const sc=document.getElementById('sumCard');
  sc.style.display=rows.length?'':'none';
  sc.textContent=rows.length+'건 | 공급가액 '+fmt(sup)+' | 세액 '+fmt(tax)+' | 합계 '+fmt(tot);
}

// ── 현금영수증 ────────────────────────────────────────
let rcSub='out',rcEditId=null;
function setRcSub(t,el){rcSub=t;document.querySelectorAll('.sub-tab[id^="rc-s"]').forEach(b=>b.classList.remove('active'));el.classList.add('active');const rc=document.getElementById('rcCat');const rs=document.getElementById('rcSearch');if(rc)rc.value='';if(rs)rs.value='';renderRc();}
function startRcEdit(id){rcEditId=id;renderRc();setTimeout(()=>document.getElementById('rc-cat-'+id)?.focus(),50);}
function cancelRcEdit(){rcEditId=null;renderRc();}
function saveRcEdit(id){const idx=RCS.findIndex(r=>r.id===id);if(idx!==-1)RCS[idx].cat=document.getElementById('rc-cat-'+id)?.value?.trim()||'';save(SK.rc,RCS);rcEditId=null;renderRc();}

function renderRc(){
  const catVal=document.getElementById('rcCat')?.value||'';
  const sq=(document.getElementById('rcSearch')?.value||'').toLowerCase();
  refreshCatSelect('rcCat',RCS.filter(r=>r.type===rcSub),r=>r.cat);
  const rows=RCS.filter(r=>r.type===rcSub).filter(r=>!catVal||r.cat===catVal).filter(r=>!sq||(r.partner+r.memo).toLowerCase().includes(sq)).sort((a,b)=>b.date.localeCompare(a.date));
  const sup=rows.reduce((s,r)=>s+(r.supply||0),0),tax=rows.reduce((s,r)=>s+(r.tax||0),0),tot=rows.reduce((s,r)=>s+(r.total||0),0);
  document.getElementById('rcStats').innerHTML=[['공급가액',fmt(sup),rcSub==='out'?'cv-in':'cv-out'],['세액',fmt(tax),'cv-gold'],['합계금액',fmt(tot),'cv-n'],['건수',rows.length+'건','cv-n']].map(([l,v,c])=>'<div class="stat-card"><div class="sc-label">'+l+'</div><div class="sc-value '+c+'">'+v+'</div></div>').join('');
  document.getElementById('tbRc').innerHTML=rows.length?rows.map(r=>{
    const catC=rcEditId===r.id
      ?'<td style="padding:4px 8px"><div style="display:flex;gap:4px"><input id="rc-cat-'+r.id+'" value="'+(r.cat||'').replace(/"/g,'&quot;')+'" list="pl-catlist" class="ie-input" style="width:110px"><button class="ie-save" onclick="saveRcEdit(this.dataset.id)" data-id="'+r.id+'" style="padding:3px 8px">✓</button><button class="ie-cancel" onclick="cancelRcEdit()" style="padding:3px 6px">✕</button></div></td>'
      :'<td><div style="display:flex;align-items:center;gap:4px"><span class="tag" style="flex:1">'+(r.cat||'미설정')+'</span><button class="edit-btn" data-id="'+r.id+'" onclick="startRcEdit(this.dataset.id)" style="font-size:10px;padding:1px 6px">편집</button></div></td>';
    return'<tr><td class="cb-wrap" style="width:36px;min-width:36px;padding:4px 0"><input type="checkbox" class="chk-rc" data-id="'+r.id+'" data-type="rc" onclick="onCheck(this.dataset.type,this.dataset.id,this)"></td><td class="nowrap" style="font-size:12px;color:var(--muted)">'+r.date+'</td><td>'+r.partner+'</td><td style="font-size:11px">'+r.bizno+'</td>'+catC+'<td class="ra nowrap '+(rcSub==='out'?'amt-in':'amt-out')+'">'+fmt(r.supply)+'</td><td class="ra nowrap" style="color:var(--gold)">'+fmt(r.tax)+'</td><td class="ra nowrap" style="font-weight:600">'+fmt(r.total)+'</td><td style="color:var(--muted);font-size:12px">'+r.memo+'</td></tr>';
  }).join(''):'<tr><td colspan="9" class="empty">내역 없음</td></tr>';
}

// ── 손익계산서 ────────────────────────────────────────
let plMode='monthly';
function setPLP(mode,el){plMode=mode;document.querySelectorAll('#page-pl .pill').forEach(b=>b.classList.remove('active'));el.classList.add('active');document.getElementById('plMonth').style.display=mode==='monthly'?'':'none';document.getElementById('plDate').style.display=mode==='daily'?'':'none';document.getElementById('plCustom').style.display=mode==='custom'?'flex':'none';renderPL();}
function getPLRange(){if(plMode==='monthly'){const m=document.getElementById('plMonth').value||thisYM();const last=new Date(+m.slice(0,4),+m.slice(5),0).getDate();return{s:m+'-01',e:m+'-'+String(last).padStart(2,'0'),label:m.slice(0,4)+'년 '+m.slice(5)+'월'};}if(plMode==='daily'){const d=document.getElementById('plDate').value||today();return{s:d,e:d,label:d};}const s=document.getElementById('plStart').value||thisYM()+'-01';const e=document.getElementById('plEnd').value||today();return{s,e,label:s+' ~ '+e};}

function renderPL(){
  const{s,e,label}=getPLRange();
  document.getElementById('plPeriodLabel').textContent=label;
  const bk={매출액:{},매출원가:{},판관비:{},영업외수익:{},영업외비용:{},법인세:{}};
  const sr={매출액:{},매출원가:{},판관비:{},영업외수익:{},영업외비용:{},법인세:{}};
  function add(cat,amount,type,from){
    if(!amount||amount<=0)return;
    if(PL_EXCLUDE.has(cat))return;
    const b=plCat(cat,type);if(!bk[b])return;
    const k=cat||(type==='in'?'기타수익':'기타비용');
    bk[b][k]=(bk[b][k]||0)+amount;if(!sr[b][k])sr[b][k]=new Set();sr[b][k].add(from);
  }
  TXS.filter(t=>t.date>=s&&t.date<=e).forEach(t=>add(t.cat,t.amount,t.type,'자금일보'));
  INVS.filter(r=>r.date>=s&&r.date<=e).forEach(r=>add(r.cat||(r.type==='out'?'상품매출':'상품매출원가'),r.total||r.supply,r.type,'세금계산서'));
  CARDS.filter(r=>r.date>=s&&r.date<=e).forEach(r=>add(r.cat||'지급수수료',r.total||r.supply,r.type,'법인카드'));
  RCS.filter(r=>r.date>=s&&r.date<=e).forEach(r=>add(r.cat||(r.type==='out'?'상품매출':'소모품비'),r.total||r.supply,r.type,'현금영수증'));
  const sum=o=>Object.values(o).reduce((a,b)=>a+b,0);
  const 매출=sum(bk.매출액),원가=sum(bk.매출원가),판관=sum(bk.판관비),영수=sum(bk.영업외수익),영비=sum(bk.영업외비용),법세=sum(bk.법인세);
  const 매총=매출-원가,영업=매총-판관,세전=영업+영수-영비,순이=세전-법세;
  document.getElementById('plStats').innerHTML=[['매출액',fmt(매출),'cv-in'],['영업이익',(영업>=0?'+':'')+fmt(영업),영업>=0?'cv-pos':'cv-neg'],['당기순이익',(순이>=0?'+':'')+fmt(순이),순이>=0?'cv-pos':'cv-neg']].map(([l,v,c])=>'<div class="stat-card"><div class="sc-label">'+l+'</div><div class="sc-value '+c+'">'+v+'</div></div>').join('');
  const pct=v=>매출>0?(v/매출*100).toFixed(2):'0.00';
  const fmtN=v=>v===0?'0':v.toLocaleString('ko-KR');
  const rows=[];
  const sbadge=(b,k)=>{const ss=sr[b]?.[k];return ss?[...ss].map(s=>'<span class="tag" style="font-size:10px">'+s+'</span>').join(''):'';}; 
  const sec=(title,total,bucket,isNeg,clr)=>{
    rows.push('<tr style="background:#f8f9fa"><td colspan="4" style="padding:8px 14px;font-weight:700;font-size:13px;border-top:2px solid var(--border)">'+title+'</td></tr>');
    Object.entries(bk[bucket]).forEach(([k,v])=>rows.push('<tr><td style="padding:7px 14px 7px 28px;font-size:13px;color:var(--muted)">'+k+'</td><td class="ra" style="color:'+(isNeg?'var(--red)':'var(--accent)')+'">'+(isNeg?'-':'+')+fmtN(v)+'</td><td class="ra" style="font-size:12px;color:var(--muted)">('+pct(v)+'%)</td><td style="font-size:11px">'+sbadge(bucket,k)+'</td></tr>'));
    // 정의된 목록에 없는 항목도 표시
    const KNOWN={매출액:['상품매출','제품매출','수입수수료','수수료수익','임대료수익'],매출원가:['상품매출원가','제품매출원가','당기상품매입액'],판관비:['직원급여','급여','상여금','상여','퇴직급여','복리후생비','여비교통비','접대비','통신비','수도광열비','전력비','세금과공과금','감가상각비','지급임차료','임차료','렌트료','수선비','보험료','차량유지비','운반비','교육훈련비','도서인쇄비','소모품비','지급수수료','수수료비용','보관료','광고선전비','대손상각비','건물관리비','판매수수료','견본비','무형고정자산상각'],영업외수익:['이자수익','외환차익','외화환산이익','잡이익','보험금수익','유형자산처분이익','투자자산처분이익','기타수익'],영업외비용:['이자비용','외환차손','외화환산손실','유형자산처분손실','잡손실','재해손실','기부금','기타비용'],법인세:['법인세비용','법인세등']};
    rows.push('<tr style="border-top:1px solid var(--border)"><td style="padding:8px 14px;font-weight:600">소계</td><td class="ra" style="font-weight:700;color:'+clr+'">'+fmtN(total)+'</td><td class="ra" style="color:var(--muted)">'+pct(total)+'%</td><td></td></tr>');
  };
  const sub=(title,val,cls,big)=>{
    const titleNoSpace=title.replace(/ /g,'');
    let displayTitle=title;
    if(titleNoSpace.includes('영업이익'))displayTitle=val>=0?'Ⅴ. 영 업 이 익':'Ⅴ. 영 업 손 실';
    if(titleNoSpace.includes('매출총이익'))displayTitle=val>=0?'Ⅲ. 매 출 총 이 익':'Ⅲ. 매 출 총 손 실';
    if(titleNoSpace.includes('법인세차감전'))displayTitle=val>=0?'Ⅷ. 법인세차감전이익':'Ⅷ. 법인세차감전손실';
    rows.push('<tr style="background:'+(big?(val>=0?'#dbeafe':'#fee2e2'):(val>=0?'#f0fdf4':'#fff5f5'))+';border-top:'+(big?3:2)+'px solid '+(val>=0?'#16a34a':'#dc2626')+'"><td colspan="2" style="padding:'+(big?10:8)+'px 14px;font-size:'+(big?15:13)+'px;font-weight:700;color:'+(val>=0?'#16a34a':'#dc2626')+'">'+displayTitle+'<span style="margin-left:12px;font-size:'+(big?17:14)+'px">'+(val>=0?'':'-')+fmtN(Math.abs(val))+'</span></td><td class="ra" style="font-size:12px;font-weight:600;color:'+(val>=0?'#16a34a':'#dc2626')+'">'+(val>=0?'':'-')+pct(Math.abs(val))+'%</td><td></td></tr>');
  };
  // 당기순이익
  const finalSub=(val)=>{
    const displayTitle=val>=0?'Ⅹ. 당 기 순 이 익':'Ⅹ. 당 기 순 손 실';
    rows.push('<tr style="background:'+(val>=0?'#dcfce7':'#fee2e2')+';border-top:3px solid '+(val>=0?'#16a34a':'#dc2626')+';border-bottom:3px solid '+(val>=0?'#16a34a':'#dc2626')+'"><td colspan="2" style="padding:13px 14px;font-size:15px;font-weight:700;color:'+(val>=0?'#16a34a':'#dc2626')+'">'+displayTitle+'<span style="margin-left:12px;font-size:17px">'+(val>=0?'':'-')+fmtN(Math.abs(val))+'</span></td><td class="ra" style="font-size:13px;font-weight:700;color:'+(val>=0?'#16a34a':'#dc2626')+'">'+(val>=0?'':'-')+pct(Math.abs(val))+'%</td><td></td></tr>');
  };
  rows.push('<tr style="background:#1e2128;color:#fff"><th style="padding:10px 16px;text-align:left;font-size:12px">과 목</th><th style="padding:10px 16px;text-align:right;font-size:12px;width:160px">금 액</th><th style="padding:10px 16px;text-align:right;font-size:12px;width:80px">비율(%)</th><th style="padding:10px 16px;text-align:left;font-size:12px;width:120px">출처</th></tr>');
  sec('Ⅰ. 매 출 액',매출,'매출액',false,'var(--accent)');
  sec('Ⅱ. 매 출 원 가',원가,'매출원가',true,'var(--red)');
  sub('매출총이익',매총,'',false);
  sec('Ⅳ. 판매비와관리비',판관,'판관비',true,'var(--red)');
  sub('영업이익',영업,'',false);
  sec('Ⅵ. 영 업 외 수 익',영수,'영업외수익',false,'var(--accent)');
  sec('Ⅶ. 영 업 외 비 용',영비,'영업외비용',true,'var(--red)');
  sub('법인세차감전',세전,'',false);
  sec('Ⅸ. 법 인 세 등',법세,'법인세',true,'var(--red)');
  finalSub(순이);
  document.getElementById('tbPL').innerHTML=rows.join('');
}
function exportPL(){const{label}=getPLRange();const rows=[['항목','금액','비고']];document.querySelectorAll('#tbPL tr').forEach(tr=>{const tds=tr.querySelectorAll('td,th');if(tds.length>=2)rows.push([tds[0].textContent.trim(),tds[1].textContent.trim(),tds[3]?.textContent.trim()||'']);});const ws=XLSX.utils.aoa_to_sheet(rows);ws['!cols']=[{wch:30},{wch:20},{wch:20}];const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'손익계산서');XLSX.writeFile(wb,'손익계산서_'+label.replace(/[~\s]/g,'_')+'.xlsx');}

// ── 지출결의 ─────────────────────────────────────────
const EXP_CATS=new Set(Object.entries(PL_MAP).filter(([,v])=>v==='판관비'||v==='영업외비용').map(([k])=>k));
function isExpCat(cat){if(!cat||cat==='기타수익')return false;if(PL_EXCLUDE.has(cat))return false;if(EXP_CATS.has(cat)||cat==='기타비용')return true;return PL_MAP[cat]==='판관비'||PL_MAP[cat]==='영업외비용';}
let expMode='daily';
function setExpP(mode,el){expMode=mode;document.querySelectorAll('#page-exp .pill').forEach(b=>b.classList.remove('active'));el.classList.add('active');document.getElementById('expDate').style.display=mode==='daily'?'':'none';document.getElementById('expRange').style.display=mode==='range'?'flex':'none';renderExp();}
function getExpRange(){if(expMode==='daily'){const d=document.getElementById('expDate').value||today();return{s:d,e:d};}return{s:document.getElementById('expStart').value||today(),e:document.getElementById('expEnd').value||today()};}
function getExpRows(){const{s,e}=getExpRange();const bank=document.getElementById('expBank')?.value||'';return TXS.filter(t=>t.date>=s&&t.date<=e).filter(t=>t.type==='out').filter(t=>isExpCat(t.cat)||(!t.cat&&!PL_EXCLUDE.has(t.cat))).filter(t=>!bank||t.bank===bank).sort((a,b)=>a.date.localeCompare(b.date)||a.cat.localeCompare(b.cat||''));}
function renderExp(){
  refreshBankSelects();
  const rows=getExpRows();const total=rows.reduce((s,t)=>s+t.amount,0);const{s,e}=getExpRange();
  document.getElementById('expLabel').textContent=s===e?s:s+' ~ '+e;
  document.getElementById('expStats').innerHTML=[['지출 건수',rows.length+'건','cv-n'],['지출 합계',fmt(total),'cv-out'],['계정과목 수',[...new Set(rows.map(t=>t.cat).filter(Boolean))].length+'개','cv-n']].map(([l,v,c])=>'<div class="stat-card"><div class="sc-label">'+l+'</div><div class="sc-value '+c+'">'+v+'</div></div>').join('');
  if(!rows.length){document.getElementById('tbExp').innerHTML='<tr><td colspan="6" class="empty">해당 기간 비용 내역 없음</td></tr>';document.getElementById('expTotal').style.display='none';return;}
  document.getElementById('tbExp').innerHTML=rows.map(t=>'<tr><td class="nowrap" style="font-size:12px;color:var(--muted)">'+t.date+'</td><td><span class="tag tag-r">'+(t.cat||'미설정')+'</span></td><td style="font-size:12px">'+t.name+'</td><td class="ra amt-out">'+fmt(t.amount)+'</td><td style="color:var(--muted);font-size:12px">'+t.memo+'</td><td><span class="tag" style="font-size:11px">'+t.bank+'</span></td></tr>').join('');
  const tot=document.getElementById('expTotal');tot.style.display='';tot.textContent='합계: '+fmt(total);
}
const KO_DAYS=['일','월','화','수','목','금','토'];
function formatExpDate(dateStr){const d=new Date(dateStr+'T00:00:00');return dateStr.replace(/-/g,'.')+'('+KO_DAYS[d.getDay()]+')';}
function downloadExpReport(){
  const rows=getExpRows();if(!rows.length){alert('다운로드할 지출 내역이 없어요.');return;}
  const wb=XLSX.utils.book_new();
  const byDate={};rows.forEach(t=>{if(!byDate[t.date])byDate[t.date]=[];byDate[t.date].push(t);});
  Object.entries(byDate).forEach(([date,txs])=>{
    const sheetName=formatExpDate(date);const total=txs.reduce((s,t)=>s+t.amount,0);
    const ws={};const merges=[];
    const mr=(r1,c1,r2,c2)=>merges.push({s:{r:r1,c:c1},e:{r:r2,c:c2}});
    ws['A1']={v:'지  출  결  의  서',t:'s'};mr(0,0,2,3);
    ws['E1']={v:'결  재',t:'s'};mr(0,4,2,4);
    ws['F1']={v:'작 성 자',t:'s'};ws['G1']={v:'검  토',t:'s'};ws['H1']={v:'승  인',t:'s'};
    ws['F2']={v:'강동은',t:'s'};mr(1,5,2,5);mr(1,6,2,6);mr(1,7,2,7);
    ws['A5']={v:'  결  의  일 자  :',t:'s'};ws['B5']={v:sheetName,t:'s'};mr(4,1,4,4);
    ws['F5']={v:'결의부서 : 경영관리본부',t:'s'};mr(4,5,4,6);
    ws['A6']={v:' 금            액 : ',t:'s'};ws['B6']={v:'일금',t:'s'};
    ws['C6']={v:total,t:'n',z:'#,##0'};mr(5,2,5,3);ws['E6']={v:'원정',t:'s'};
    ws['F6']={v:total,t:'n',z:'#,##0'};mr(5,5,5,6);
    ws['A7']={v:'내            용 :',t:'s'};mr(6,1,6,7);
    ws['A8']={v:'     내                        역',t:'s'};mr(7,0,7,6);ws['H8']={v:'금          액',t:'s'};
    let r=8;
    txs.forEach(t=>{
      const ra=r+1;ws['A'+ra]={v:t.cat||'',t:'s'};ws['B'+ra]={v:t.name||'',t:'s'};
      ws['D'+ra]={v:t.memo||'',t:'s'};mr(r,3,r,6);ws['H'+ra]={v:t.amount,t:'n',z:'#,##0'};r++;
    });
    const totRow=r+1;ws['A'+totRow]={v:'합          계',t:'s'};mr(r,0,r,6);ws['H'+totRow]={v:total,t:'n',z:'#,##0'};r++;
    const etcRow=r+1;ws['A'+etcRow]={v:'  기타사항',t:'s'};mr(r,0,r,7);r++;
    for(let i=0;i<3;i++){mr(r,0,r,7);r++;}
    ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:r,c:7}});ws['!merges']=merges;
    ws['!cols']=[{wch:16.5},{wch:5.5},{wch:11.6},{wch:6},{wch:6},{wch:12.6},{wch:6},{wch:15}];
    ws['!rows']=[{hpt:20},{hpt:34},{hpt:34},{hpt:16},{hpt:34},{hpt:31},{hpt:31},{hpt:31},...Array(txs.length+5).fill({hpt:31})];
    XLSX.utils.book_append_sheet(wb,ws,sheetName.slice(0,31));
  });
  const{s,e}=getExpRange();XLSX.writeFile(wb,'지출결의서_'+s+(s!==e?'~'+e:'')+'.xlsx');
}

// ── 엑셀 다운로드 (화면 그대로) ──────────────────────
function exportExcel(type){
  const d=new Date(),ym=d.getFullYear()+('0'+(d.getMonth()+1)).slice(-2);
  const wb=XLSX.utils.book_new();
  if(type==='dash'){
    const tIn=document.querySelector('#tbIn')?.closest('table');const tOut=document.querySelector('#tbOut')?.closest('table');
    if(tIn)XLSX.utils.book_append_sheet(wb,tableToSheet(tIn),'입금내역');if(tOut)XLSX.utils.book_append_sheet(wb,tableToSheet(tOut),'출금내역');
    addSummarySheet(wb,'dashStats','요약');XLSX.writeFile(wb,'자금일보_'+ym+'.xlsx');
  }else if(type==='inv'){
    const tbl=document.querySelector('#tbInv')?.closest('table');if(!tbl){alert('데이터가 없어요.');return;}
    const sub=invSub==='out'?'매출':'매입';XLSX.utils.book_append_sheet(wb,tableToSheet(tbl),'세금계산서_'+sub);addSummarySheet(wb,'invStats','요약');XLSX.writeFile(wb,'세금계산서_'+sub+'_'+ym+'.xlsx');
  }else if(type==='card'){
    const tbl=document.querySelector('#tbCard')?.closest('table');if(!tbl){alert('데이터가 없어요.');return;}
    const sub=cardSub==='in'?'매입':'매출';XLSX.utils.book_append_sheet(wb,tableToSheet(tbl),'법인카드_'+sub);addSummarySheet(wb,'cardStats','요약');XLSX.writeFile(wb,'법인카드_'+sub+'_'+ym+'.xlsx');
  }else if(type==='rc'){
    const tbl=document.querySelector('#tbRc')?.closest('table');if(!tbl){alert('데이터가 없어요.');return;}
    const sub=rcSub==='out'?'매출':'매입';XLSX.utils.book_append_sheet(wb,tableToSheet(tbl),'현금영수증_'+sub);addSummarySheet(wb,'rcStats','요약');XLSX.writeFile(wb,'현금영수증_'+sub+'_'+ym+'.xlsx');
  }
}
function tableToSheet(tbl){
  const rows=[];
  tbl.querySelectorAll('tr').forEach(tr=>{
    const row=[];
    tr.querySelectorAll('th,td').forEach(cell=>{
      if(cell.classList.contains('cb-wrap'))return;
      if(cell.querySelector('.edit-btn,.ie-save,.ie-input,.ie-cancel,.ie-del'))return;
      const text=cell.textContent.trim().replace(/\s+/g,' ');
      const num=text.replace(/,/g,'').replace('원','').trim();
      row.push(!isNaN(num)&&num!==''?Number(num):text);
    });
    if(row.some(v=>v!==''))rows.push(row);
  });
  const ws=XLSX.utils.aoa_to_sheet(rows);
  if(rows[0])ws['!cols']=rows[0].map((_,ci)=>({wch:Math.min(40,Math.max(8,...rows.map(r=>String(r[ci]||'').length)))}));
  return ws;
}
function addSummarySheet(wb,statsId,sheetName){
  const stats=document.getElementById(statsId);if(!stats)return;
  const data=[['항목','금액']];
  stats.querySelectorAll('.stat-card').forEach(card=>data.push([card.querySelector('.sc-label')?.textContent.trim()||'',card.querySelector('.sc-value')?.textContent.trim()||'']));
  if(data.length>1)XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(data),sheetName);
}

// ── 체크박스 / 일괄삭제 ───────────────────────────────
const SEL={tx:new Set(),inv:new Set(),card:new Set(),rc:new Set()};
function updateBulkBar(type){const bar=document.getElementById('bulk-'+type);const cnt=document.getElementById('bulk-'+type+'-cnt');const n=SEL[type].size;if(bar)bar.classList.toggle('show',n>0);if(cnt)cnt.textContent=n+'건 선택됨';}
function onCheck(type,id,el){
  if(el.checked)SEL[type].add(id);else SEL[type].delete(id);
  ['in','out'].forEach(side=>{const sc=document.getElementById('chk-all-'+side);if(sc){const boxes=document.querySelectorAll('.chk-tx-'+side);sc.checked=boxes.length>0&&[...boxes].every(b=>b.checked);sc.indeterminate=[...boxes].some(b=>b.checked)&&!sc.checked;}});
  const allChk=document.getElementById('chk-all-'+type);
  if(allChk){const allBoxes=document.querySelectorAll('.chk-'+type);allChk.checked=allBoxes.length>0&&[...allBoxes].every(b=>b.checked);allChk.indeterminate=SEL[type].size>0&&!allChk.checked;}
  updateBulkBar(type);
}
function toggleAll(type,el){
  const checked=el.checked;
  if(type==='in'||type==='out'){document.querySelectorAll('.chk-tx-'+type).forEach(b=>{b.checked=checked;if(checked)SEL.tx.add(b.dataset.id);else SEL.tx.delete(b.dataset.id);});updateBulkBar('tx');}
  else{document.querySelectorAll('.chk-'+type).forEach(b=>{b.checked=checked;if(checked)SEL[type].add(b.dataset.id);else SEL[type].delete(b.dataset.id);});updateBulkBar(type);}
}
function clearSel(type){SEL[type].clear();document.querySelectorAll('.chk-'+type+',.chk-tx-in,.chk-tx-out').forEach(b=>b.checked=false);['chk-all-in','chk-all-out','chk-all-'+type].forEach(id=>{const el=document.getElementById(id);if(el){el.checked=false;el.indeterminate=false;}});updateBulkBar(type);}
function delSelected(type){const ids=SEL[type];if(!ids.size)return;if(!confirm(ids.size+'건을 삭제할까요?'))return;if(type==='tx'){TXS=TXS.filter(t=>!ids.has(t.id));save(SK.tx,TXS);}else if(type==='inv'){INVS=INVS.filter(r=>!ids.has(r.id));save(SK.inv,INVS);}else if(type==='card'){CARDS=CARDS.filter(r=>!ids.has(r.id));save(SK.card,CARDS);}else if(type==='rc'){RCS=RCS.filter(r=>!ids.has(r.id));save(SK.rc,RCS);}SEL[type].clear();updateBulkBar(type);if(type==='tx')renderDash();else if(type==='inv')renderInv();else if(type==='card')renderCard();else if(type==='rc')renderRc();}
function delAll(type){const labels={tx:'자금일보 거래내역',inv:'세금계산서',card:'법인카드',rc:'현금영수증'};if(!confirm(labels[type]+' 전체 데이터를 삭제할까요?\n이 작업은 되돌릴 수 없어요.'))return;if(type==='tx'){TXS=[];save(SK.tx,TXS);}else if(type==='inv'){INVS=[];save(SK.inv,INVS);}else if(type==='card'){CARDS=[];save(SK.card,CARDS);}else if(type==='rc'){RCS=[];save(SK.rc,RCS);}SEL[type].clear();updateBulkBar(type);if(type==='tx')renderDash();else if(type==='inv')renderInv();else if(type==='card')renderCard();else if(type==='rc')renderRc();}

// ── 일괄 편집 ─────────────────────────────────────────
let bulkEditType=null;
function openBulkEdit(type){const n=SEL[type].size;if(!n){alert('먼저 편집할 항목을 선택해주세요.');return;}bulkEditType=type;const labels={tx:'자금일보',inv:'세금계산서',card:'법인카드',rc:'현금영수증'};document.getElementById('bulkEditInfo').innerHTML='<strong>'+labels[type]+'</strong> 에서 선택한 <strong style="color:var(--accent)">'+n+'건</strong>을 일괄 수정합니다.<br><span style="font-size:11px">빈 칸으로 두면 해당 항목은 변경되지 않아요.</span>';document.getElementById('be-tx-extra').style.display=type==='tx'?'':'none';document.getElementById('be-cat').value='';if(type==='tx'){document.getElementById('be-name').value='';document.getElementById('be-memo').value='';}document.getElementById('bulkEditModal').classList.add('open');setTimeout(()=>document.getElementById('be-cat').focus(),100);}
function closeBulkEdit(){document.getElementById('bulkEditModal').classList.remove('open');bulkEditType=null;}
function applyBulkEdit(){
  const type=bulkEditType;if(!type)return;
  const cat=document.getElementById('be-cat').value.trim();const name=document.getElementById('be-name')?.value.trim()||'';const memo=document.getElementById('be-memo')?.value.trim()||'';
  if(!cat&&!name&&!memo){alert('변경할 내용을 하나 이상 입력해주세요.');return;}
  const ids=SEL[type];let updated=0;
  if(type==='tx'){TXS.forEach(t=>{if(!ids.has(t.id))return;if(cat)t.cat=cat;if(name)t.name=name;if(memo)t.memo=memo;updated++;});save(SK.tx,TXS);}
  else if(type==='inv'){INVS.forEach(r=>{if(!ids.has(r.id))return;if(cat)r.cat=cat;updated++;});save(SK.inv,INVS);}
  else if(type==='card'){CARDS.forEach(r=>{if(!ids.has(r.id))return;if(cat)r.cat=cat;updated++;});save(SK.card,CARDS);}
  else if(type==='rc'){RCS.forEach(r=>{if(!ids.has(r.id))return;if(cat)r.cat=cat;updated++;});save(SK.rc,RCS);}
  closeBulkEdit();clearSel(type);alert('✅ '+updated+'건이 수정됐습니다.');
  if(type==='tx')renderDash();else if(type==='inv')renderInv();else if(type==='card')renderCard();else if(type==='rc')renderRc();
}

// ── 거래 분할 ─────────────────────────────────────────
let splitTxId=null,splitRowIdx=0;
function openSplit(id){
  const t=TXS.find(t=>t.id===id);if(!t)return;splitTxId=id;
  document.getElementById('splitOrigInfo').innerHTML='<div style="display:flex;gap:16px;flex-wrap:wrap"><span>📅 <strong>'+t.date+'</strong></span><span>'+(t.type==='in'?'📥 입금':'📤 출금')+'</span><span>🏦 '+(t.bank||'-')+'</span><span>🏷️ '+(t.name||'-')+'</span><span style="color:'+(t.type==='in'?'var(--accent)':'var(--red)')+';font-weight:700">'+fmt(t.amount)+'</span></div>';
  const half=Math.floor(t.amount/2);const rest=t.amount-half;splitRowIdx=0;
  document.getElementById('splitRows').innerHTML='';addSplitRow(half,t.cat,t.name,t.memo);addSplitRow(rest,'','','');updateSplitRemain();
  document.getElementById('splitModal').classList.add('open');
}
function closeSplit(){document.getElementById('splitModal').classList.remove('open');splitTxId=null;}
function addSplitRow(amt,cat,name,memo){
  const i=splitRowIdx++;const row=document.createElement('div');row.id='split-row-'+i;
  row.style.cssText='display:grid;grid-template-columns:100px 1fr 1fr 1fr 32px;gap:6px;align-items:center;background:var(--surface);padding:10px 12px;border-radius:8px;border:1px solid var(--border)';
  row.innerHTML='<div><div style="font-size:10px;font-weight:600;color:var(--muted);margin-bottom:3px">금액</div><input type="number" class="ie-input split-amt" value="'+(amt||0)+'" oninput="updateSplitRemain()" style="text-align:right"></div><div><div style="font-size:10px;font-weight:600;color:var(--muted);margin-bottom:3px">계정과목</div><input class="ie-input split-cat" value="'+(cat||'')+'" list="pl-catlist" placeholder="계정과목"></div><div><div style="font-size:10px;font-weight:600;color:var(--muted);margin-bottom:3px">거래처명</div><input class="ie-input split-name" value="'+(name||'').replace(/"/g,'&quot;')+'" placeholder="거래처명"></div><div><div style="font-size:10px;font-weight:600;color:var(--muted);margin-bottom:3px">주요내용</div><input class="ie-input split-memo" value="'+(memo||'')+'" placeholder="주요내용"></div><button onclick="this.closest(\'[id^=split-row]\').remove();updateSplitRemain()" style="border:none;background:none;cursor:pointer;color:var(--muted);font-size:18px;line-height:1;padding:0;margin-top:14px">×</button>';
  document.getElementById('splitRows').appendChild(row);
}
function updateSplitRemain(){
  const orig=TXS.find(t=>t.id===splitTxId);if(!orig)return;
  const total=[...document.querySelectorAll('.split-amt')].reduce((s,el)=>s+(parseFloat(el.value)||0),0);
  const remain=orig.amount-total;const el=document.getElementById('splitRemain');
  if(Math.abs(remain)<1){el.style.background='#f0fdf4';el.style.color='var(--green)';el.textContent='✅ 합계 일치: '+fmt(total);}
  else if(remain>0){el.style.background='#fffbeb';el.style.color='var(--gold)';el.textContent='남은 금액: '+fmt(remain)+' (더 입력해야 해요)';}
  else{el.style.background='#fef2f2';el.style.color='var(--red)';el.textContent='초과: '+fmt(Math.abs(remain))+' (줄여야 해요)';}
}
function applySplit(){
  const orig=TXS.find(t=>t.id===splitTxId);if(!orig)return;
  const rows=document.getElementById('splitRows').children;const newItems=[];
  for(const row of rows){const amt=parseFloat(row.querySelector('.split-amt').value)||0;if(amt<=0){alert('금액은 0보다 커야 해요.');return;}newItems.push({amount:amt,cat:row.querySelector('.split-cat').value.trim(),name:row.querySelector('.split-name').value.trim()||orig.name,memo:row.querySelector('.split-memo').value.trim()||orig.memo});}
  const total=newItems.reduce((s,r)=>s+r.amount,0);
  if(Math.abs(total-orig.amount)>0.99){alert('금액 합계('+fmt(total)+')가 원래 금액('+fmt(orig.amount)+')과 달라요.');return;}
  if(newItems.length<2){alert('2개 이상으로 분할해야 해요.');return;}
  TXS=TXS.filter(t=>t.id!==splitTxId);
  newItems.forEach((item,idx)=>TXS.push({id:Date.now().toString(36)+idx+Math.random().toString(36).slice(2,5),date:orig.date,type:orig.type,bank:orig.bank,amount:item.amount,cat:item.cat,name:item.name,memo:item.memo}));
  save(SK.tx,TXS);closeSplit();renderDash();alert('✅ '+newItems.length+'개 항목으로 분할됐습니다.');
}

// ── 초기화 ────────────────────────────────────────────
(function init(){
  const ym=thisYM();
  document.getElementById('fMonth').value=ym;
  document.getElementById('bMonth').value=ym;
  document.getElementById('fStart').value=ym+'-01';document.getElementById('fEnd').value=today();
  document.getElementById('bStart').value=ym+'-01';document.getElementById('bEnd').value=today();
  document.getElementById('plMonth').value=ym;
  document.getElementById('plDate').value=today();
  document.getElementById('plStart').value=ym+'-01';document.getElementById('plEnd').value=today();
  document.getElementById('expDate').value=today();
  document.getElementById('expStart').value=ym+'-01';document.getElementById('expEnd').value=today();
  document.getElementById('fMonth').addEventListener('change',renderDash);
  document.getElementById('fStart').addEventListener('change',renderDash);
  document.getElementById('fEnd').addEventListener('change',renderDash);
  document.getElementById('bMonth').addEventListener('change',renderBanks);
  document.getElementById('bStart').addEventListener('change',renderBanks);
  document.getElementById('bEnd').addEventListener('change',renderBanks);
  document.getElementById('expDate').addEventListener('change',renderExp);
  document.getElementById('expStart').addEventListener('change',renderExp);
  document.getElementById('expEnd').addEventListener('change',renderExp);
  refreshBankSelects();
})();

</script>
</body>
</html># cashflow3
자금일보
