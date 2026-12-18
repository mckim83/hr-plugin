import argparse
import glob
import html
import json
import os
import re
import statistics
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict

NS = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def col_to_idx(col_str):
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch.upper()) - ord('A') + 1)
    return idx - 1


def read_xlsx(path):
    with zipfile.ZipFile(path, 'r') as z:
        shared_strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in root.findall('main:si', NS):
                texts = [t.text or '' for t in si.findall('.//main:t', NS)]
                shared_strings.append(''.join(texts))

        wb_root = ET.fromstring(z.read('xl/workbook.xml'))
        rels_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rel_map = {rel.attrib['Id']: rel.attrib['Target'] for rel in rels_root}

        sheets = {}
        for sheet in wb_root.findall('.//main:sheet', NS):
            name = sheet.attrib['name']
            rid = sheet.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
            target = rel_map[rid].lstrip('/')
            if not target.startswith('xl/'):
                target = 'xl/' + target
            s_root = ET.fromstring(z.read(target))
            rows = []
            for row_el in s_root.findall('.//main:sheetData/main:row', NS):
                row_vals = {}
                max_col = -1
                for c in row_el.findall('main:c', NS):
                    ref = c.attrib.get('r', '')
                    m = re.match(r'([A-Z]+)(\d+)', ref)
                    if not m:
                        continue
                    c_idx = col_to_idx(m.group(1))
                    max_col = max(max_col, c_idx)
                    t = c.attrib.get('t')
                    v_el = c.find('main:v', NS)
                    is_el = c.find('main:is', NS)
                    val = None
                    if t == 's' and v_el is not None and v_el.text is not None:
                        val = shared_strings[int(v_el.text)]
                    elif t == 'inlineStr' and is_el is not None:
                        val = ''.join(x.text or '' for x in is_el.findall('.//main:t', NS))
                    elif v_el is not None:
                        val = v_el.text
                    row_vals[c_idx] = val
                if max_col >= 0:
                    rows.append([row_vals.get(i, None) for i in range(max_col + 1)])
            sheets[name] = rows
        return sheets


def to_float(v):
    if v is None or str(v).strip() == '':
        return None
    try:
        return float(v)
    except ValueError:
        return None


def build_overtime_svg(monthly_ot):
    if not monthly_ot:
        return '<div class="empty-box">월간 야근 추이 데이터가 없어 표시하지 않습니다. (원본 엑셀의 월간 근태 시트 누락 또는 기준월 이전 기록 없음)</div>'

    width, height = 860, 240
    pad_l, pad_r, pad_t, pad_b = 52, 24, 24, 42
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b

    max_v = max(v for _, v in monthly_ot)
    y_max = max(10.0, (int(max_v // 5) + 1) * 5.0)
    n = len(monthly_ot)
    step_x = plot_w / max(1, n - 1)

    grid_lines = []
    for i in range(5):
        val = y_max * i / 4
        y = pad_t + plot_h - (val / y_max) * plot_h
        grid_lines.append(
            f'<line x1="{pad_l}" y1="{y:.1f}" x2="{width - pad_r}" y2="{y:.1f}" stroke="#2b313f" stroke-dasharray="3,3"/>'
            f'<text x="{pad_l - 8}" y="{y + 4:.1f}" text-anchor="end" fill="#9aa4b2" font-size="11">{val:.0f}h</text>'
        )

    points = []
    dots = []
    labels = []
    for i, (ym, avg_ot) in enumerate(monthly_ot):
        x = pad_l + i * step_x if n > 1 else pad_l + plot_w / 2
        y = pad_t + plot_h - (avg_ot / y_max) * plot_h
        points.append(f'{x:.1f},{y:.1f}')
        dots.append(
            f'<circle cx="{x:.1f}" cy="{y:.1f}" r="4.5" fill="#60a5fa" stroke="#111317" stroke-width="2"/>'
            f'<text x="{x:.1f}" y="{y - 10:.1f}" text-anchor="middle" fill="#e5e7eb" font-size="11">{avg_ot:.1f}</text>'
        )
        labels.append(
            f'<text x="{x:.1f}" y="{height - 14}" text-anchor="middle" fill="#9aa4b2" font-size="11">{html.escape(ym)}</text>'
        )

    poly = ' '.join(points)
    return f'''<svg viewBox="0 0 {width} {height}" class="ot-svg" role="img" aria-label="월간 평균 야근 시간 추이">
      {''.join(grid_lines)}
      <polyline fill="none" stroke="#60a5fa" stroke-width="2.5" points="{poly}"/>
      {''.join(dots)}
      {''.join(labels)}
    </svg>'''


def render_html(title, subtitle, yyyymm, cutoff_date, summary, employees, dept_stats, monthly_ot, share_mode=False):
    avg_score = summary['avg_score']
    badge_cls = {'상': 'badge-high', '중': 'badge-mid', '하': 'badge-low', '미분류': 'badge-na'}

    # Dept filter options
    dept_options = '\n'.join(
        f'<option value="{html.escape(d["dept"])}">{html.escape(d["dept"])}</option>'
        for d in dept_stats
    )

    # Employee rows (static HTML visible without JS)
    emp_rows_html = []
    for e in employees:
        g = e['grade']
        bcls = badge_cls.get(g, 'badge-na')
        sc_str = f"{e['score']:.0f}" if e['score'] is not None else '미분류'
        if e['score'] is not None and avg_score is not None:
            diff = e['score'] - avg_score
            diff_str = f"+{diff:.1f}" if diff >= 0 else f"{diff:.1f}"
            diff_cls = 'diff-pos' if diff > 0 else ('diff-neg' if diff < 0 else 'diff-zero')
        else:
            diff_str, diff_cls = '-', 'diff-zero'

        id_cell = html.escape(e['anon_id']) if share_mode else f"{html.escape(e['anon_id'])} <span class='sub-id'>({html.escape(e['emp_id'])} · {html.escape(e['name'])})</span>"
        memo_key = html.escape(e['anon_id'])
        emp_rows_html.append(
            f'<tr data-dept="{html.escape(e["dept"])}" data-grade="{html.escape(g)}">'
            f'<td>{id_cell}</td>'
            f'<td>{html.escape(e["dept"])}</td>'
            f'<td><span class="badge {bcls}">{html.escape(g)}</span></td>'
            f'<td class="num">{sc_str}</td>'
            f'<td class="num {diff_cls}">{diff_str}</td>'
            f'<td>{html.escape(e["signals"])}</td>'
            f'<td><input type="text" class="memo-input" data-memo-key="emp:{memo_key}" placeholder="검토 메모 입력..."/></td>'
            f'</tr>'
        )

    # Department heatmap rows (static HTML)
    dept_rows_html = []
    for d in dept_stats:
        tot = d['total']
        h_w = (d['상'] / tot * 100) if tot else 0
        m_w = (d['중'] / tot * 100) if tot else 0
        l_w = (d['하'] / tot * 100) if tot else 0
        n_w = (d['미분류'] / tot * 100) if tot else 0
        focus_cls = 'focus-row' if d['focus'] == '예' else ''
        focus_badge = '<span class="badge badge-high">집중관리</span>' if d['focus'] == '예' else '<span class="badge badge-low">일반</span>'
        dept_rows_html.append(
            f'<tr class="{focus_cls}" data-dept="{html.escape(d["dept"])}">'
            f'<td><strong>{html.escape(d["dept"])}</strong></td>'
            f'<td class="num">{tot}명</td>'
            f'<td class="num">{d["상"]}명 ({d["high_pct"]:.1f}%)</td>'
            f'<td class="num">{d["중"]}명</td>'
            f'<td class="num">{d["하"]}명</td>'
            f'<td class="num">{d["미분류"]}명</td>'
            f'<td>'
            f'<div class="bar-wrap" title="상 {d["상"]} / 중 {d["중"]} / 하 {d["하"]} / 미분류 {d["미분류"]}">'
            f'<div class="bar-seg seg-high" style="width:{h_w:.1f}%"></div>'
            f'<div class="bar-seg seg-mid" style="width:{m_w:.1f}%"></div>'
            f'<div class="bar-seg seg-low" style="width:{l_w:.1f}%"></div>'
            f'<div class="bar-seg seg-na" style="width:{n_w:.1f}%"></div>'
            f'</div>'
            f'</td>'
            f'<td>{focus_badge}</td>'
            f'<td>{html.escape(d["factors"])}</td>'
            f'</tr>'
        )

    ot_svg = build_overtime_svg(monthly_ot)
    mode_tag = '공유용 (개인식별정보 제거됨)' if share_mode else 'HR 본인 검토용'
    storage_key = f'hr_risk_memos_{yyyymm}_{"share" if share_mode else "private"}'

    return f'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>{html.escape(title)} ({yyyymm})</title>
<style>
  :root {{
    --bg: #111317;
    --panel: #181c23;
    --panel-2: #1f242e;
    --border: #2a3140;
    --text: #e6ebf2;
    --muted: #98a2b3;
    --high: #f87171;
    --mid: #fbbf24;
    --low: #34d399;
    --na: #94a3b8;
    --accent: #60a5fa;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0; padding: 24px;
    background: var(--bg); color: var(--text);
    font-family: "Malgun Gothic", "Apple SD Gothic Neo", system-ui, -apple-system, sans-serif;
    line-height: 1.5;
  }}
  .container {{ max-width: 1280px; margin: 0 auto; }}
  header {{
    display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-end;
    gap: 12px; border-bottom: 1px solid var(--border); padding-bottom: 16px; margin-bottom: 24px;
  }}
  h1 {{ margin: 0; font-size: 24px; }}
  .subtitle {{ color: var(--muted); font-size: 13px; margin-top: 4px; }}
  .mode-pill {{
    background: var(--panel-2); border: 1px solid var(--border);
    padding: 6px 12px; border-radius: 999px; font-size: 12px; color: var(--accent);
  }}
  .cards {{
    display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
    gap: 14px; margin-bottom: 24px;
  }}
  .card {{
    background: var(--panel); border: 1px solid var(--border);
    border-radius: 10px; padding: 16px;
  }}
  .card .label {{ font-size: 12px; color: var(--muted); }}
  .card .value {{ font-size: 28px; font-weight: 700; margin-top: 6px; }}
  .c-high {{ color: var(--high); }}
  .c-mid {{ color: var(--mid); }}
  .c-low {{ color: var(--low); }}
  .c-na {{ color: var(--na); }}
  .section {{
    background: var(--panel); border: 1px solid var(--border);
    border-radius: 10px; padding: 18px; margin-bottom: 22px;
  }}
  .section h2 {{ margin: 0 0 12px 0; font-size: 17px; }}
  .section-note {{ color: var(--muted); font-size: 12px; margin-bottom: 12px; }}
  .toolbar {{
    display: flex; flex-wrap: wrap; gap: 10px; align-items: center;
    margin-bottom: 14px; padding: 12px; background: var(--panel-2);
    border-radius: 8px; border: 1px solid var(--border);
  }}
  .toolbar label {{ font-size: 12px; color: var(--muted); }}
  select, button, input[type="text"] {{
    background: #12151b; color: var(--text); border: 1px solid var(--border);
    border-radius: 6px; padding: 6px 10px; font-size: 13px;
  }}
  button {{ cursor: pointer; }}
  button:hover {{ border-color: var(--accent); color: var(--accent); }}
  .table-wrap {{ overflow-x: auto; max-height: 460px; overflow-y: auto; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ padding: 9px 10px; border-bottom: 1px solid var(--border); text-align: left; }}
  th {{ background: var(--panel-2); position: sticky; top: 0; z-index: 1; font-weight: 600; }}
  td.num, th.num {{ text-align: right; white-space: nowrap; }}
  .sub-id {{ color: var(--muted); font-size: 11px; }}
  .badge {{
    display: inline-block; padding: 2px 8px; border-radius: 999px;
    font-size: 11px; font-weight: 700;
  }}
  .badge-high {{ background: rgba(248,113,113,0.16); color: var(--high); border: 1px solid rgba(248,113,113,0.4); }}
  .badge-mid {{ background: rgba(251,191,36,0.16); color: var(--mid); border: 1px solid rgba(251,191,36,0.4); }}
  .badge-low {{ background: rgba(52,211,153,0.16); color: var(--low); border: 1px solid rgba(52,211,153,0.4); }}
  .badge-na {{ background: rgba(148,163,184,0.16); color: var(--na); border: 1px solid rgba(148,163,184,0.4); }}
  .diff-pos {{ color: var(--high); }}
  .diff-neg {{ color: var(--low); }}
  .diff-zero {{ color: var(--muted); }}
  .focus-row {{ background: rgba(248,113,113,0.06); }}
  .bar-wrap {{
    display: flex; width: 140px; height: 12px; background: #0f1115;
    border-radius: 6px; overflow: hidden; border: 1px solid var(--border);
  }}
  .bar-seg {{ height: 100%; }}
  .seg-high {{ background: var(--high); }}
  .seg-mid {{ background: var(--mid); }}
  .seg-low {{ background: var(--low); }}
  .seg-na {{ background: var(--na); }}
  .memo-input {{ width: 180px; font-size: 12px; }}
  .ot-svg {{ width: 100%; max-width: 860px; height: auto; display: block; }}
  .empty-box {{
    padding: 16px; border: 1px dashed var(--border); border-radius: 8px;
    color: var(--muted); font-size: 13px;
  }}
  details {{
    background: var(--panel-2); border: 1px solid var(--border);
    border-radius: 8px; padding: 12px 14px;
  }}
  summary {{ cursor: pointer; font-weight: 600; font-size: 14px; }}
  details ul {{ margin: 10px 0 0 0; padding-left: 18px; color: var(--muted); font-size: 13px; }}
  details li {{ margin-bottom: 4px; }}
</style>
</head>
<body>
<div class="container">
  <header>
    <div>
      <h1>{html.escape(title)}</h1>
      <div class="subtitle">{html.escape(subtitle)} · 기준일 {html.escape(cutoff_date)} (기준연월 {yyyymm})</div>
    </div>
    <div class="mode-pill">{mode_tag}</div>
  </header>

  <!-- 1단계: 핵심 요약 지표 카드 -->
  <section class="cards" aria-label="핵심 요약 지표">
    <div class="card"><div class="label">전체 인원</div><div class="value">{summary['total']}명</div></div>
    <div class="card"><div class="label">상 등급 (우선 확인)</div><div class="value c-high">{summary['상']}명</div></div>
    <div class="card"><div class="label">중 등급</div><div class="value c-mid">{summary['중']}명</div></div>
    <div class="card"><div class="label">하 등급</div><div class="value c-low">{summary['하']}명</div></div>
    <div class="card"><div class="label">미분류 (결측)</div><div class="value c-na">{summary['미분류']}명</div></div>
    <div class="card"><div class="label">고위험 비율 (상 ÷ 전체)</div><div class="value c-high">{summary['high_pct']:.1f}%</div></div>
  </section>

  <!-- 공통 필터 & HR 로컬 메모 도구 -->
  <div class="toolbar">
    <label for="deptFilter">부서 필터:</label>
    <select id="deptFilter">
      <option value="ALL">전체 부서</option>
      {dept_options}
    </select>
    <label for="gradeFilter">위험 등급:</label>
    <select id="gradeFilter">
      <option value="ALL">전체 등급</option>
      <option value="상">상</option>
      <option value="중">중</option>
      <option value="하">하</option>
      <option value="미분류">미분류</option>
    </select>
    <span id="filterCount" style="font-size:12px;color:var(--muted);margin-left:auto;">표시 중: {summary['total']}명</span>
    <button type="button" id="exportMemoBtn">메모 JSON 내보내기</button>
    <button type="button" id="importMemoBtn">메모 JSON 불러오기</button>
    <input type="file" id="importMemoFile" accept=".json" style="display:none;"/>
  </div>

  <!-- 2단계: 직원별 현황 목록 vs 전체 평균 -->
  <section class="section">
    <h2>2. 직원별 현황 목록 vs 전체 평균 (평균 우선순위 점수: {avg_score:.1f}점)</h2>
    <div class="section-note">※ 확인 우선순위 점수는 퇴사 확률(%)이나 최종 유지 우선순위가 아니라 <strong>HR 담당자가 먼저 확인할 순서</strong>를 뜻합니다.</div>
    <div class="table-wrap">
      <table id="empTable">
        <thead>
          <tr>
            <th>{"익명 ID(원본 행)" if share_mode else "검토용 ID (원본 행 · 사번 · 이름)"}</th>
            <th>부서</th>
            <th>위험 등급</th>
            <th class="num">확인 우선순위 점수</th>
            <th class="num">전체 평균 대비</th>
            <th>주요 위험 신호</th>
            <th>HR 로컬 메모</th>
          </tr>
        </thead>
        <tbody>
          {''.join(emp_rows_html)}
        </tbody>
      </table>
    </div>
  </section>

  <!-- 3단계: 부서별 히트맵·분포 -->
  <section class="section">
    <h2>3. 부서별 히트맵 및 집중관리대상 분포</h2>
    <div class="table-wrap">
      <table id="deptTable">
        <thead>
          <tr>
            <th>부서명</th>
            <th class="num">전체 인원</th>
            <th class="num">상 등급 (비율)</th>
            <th class="num">중</th>
            <th class="num">하</th>
            <th class="num">미분류</th>
            <th>등급 분포</th>
            <th>구분</th>
            <th>주요 위험 요인</th>
          </tr>
        </thead>
        <tbody>
          {''.join(dept_rows_html)}
        </tbody>
      </table>
    </div>
  </section>

  <!-- 4단계: 월간 야근 추이 -->
  <section class="section">
    <h2>4. 월간 평균 야근 시간 추이 (기준일 이전)</h2>
    <div class="section-note">원본 엑셀 `v_attendance_monthly` 시트의 기준월({yyyymm}) 이하 월별 1인당 평균 야근 시간(시간)입니다.</div>
    {ot_svg}
  </section>

  <!-- 5단계: 상세 분석 정보 (접힘 영역) -->
  <section class="section">
    <details>
      <summary>5. 상세 분석 정보 (기준일 · 제외된 민감 속성 · 결측치 · 산정 원칙)</summary>
      <ul>
        <li><strong>기준일 및 데이터 범위</strong>: {html.escape(cutoff_date)} 기준 재직자 {summary['total']}명. 기준일 이후 미래 데이터(퇴사라벨, 2026-05 이후 근태, 기준일 이후 발령·평가)는 모두 차단했습니다.</li>
        <li><strong>제외된 민감·편향 속성</strong>: 병가 이력, 설문 미응답 여부, 성별, 나이는 위험 산정 기준에서 제외했습니다.</li>
        <li><strong>결측치 처리</strong>: 등급이 비어 있는 인원은 {summary['미분류']}명이며, 임의로 '하'로 채우지 않고 전체 인원에 포함한 뒤 '미분류'로 표기합니다.</li>
        <li><strong>점수 및 등급 원칙</strong>: 본 대시보드는 `hr-risk` 결과 엑셀의 등급·점수를 재계산하지 않고 그대로 반영합니다. 점수는 퇴사 확률(%)이 아니며 최종 면담·유지 우선순위는 HR 담당자의 현장 판단에 따릅니다.</li>
        <li><strong>개인정보 보호</strong>: `dashboard_share.html`에는 실명·사번 등 개인식별정보가 완전히 제거되어 있습니다.</li>
      </ul>
    </details>
  </section>
</div>

<script>
(function() {{
  const STORAGE_KEY = {json.dumps(storage_key)};
  const deptSel = document.getElementById('deptFilter');
  const gradeSel = document.getElementById('gradeFilter');
  const filterCount = document.getElementById('filterCount');
  const empRows = Array.from(document.querySelectorAll('#empTable tbody tr'));
  const deptRows = Array.from(document.querySelectorAll('#deptTable tbody tr'));

  function applyFilters() {{
    const d = deptSel.value;
    const g = gradeSel.value;
    let shown = 0;
    empRows.forEach(tr => {{
      const okD = (d === 'ALL' || tr.dataset.dept === d);
      const okG = (g === 'ALL' || tr.dataset.grade === g);
      tr.style.display = (okD && okG) ? '' : 'none';
      if (okD && okG) shown++;
    }});
    deptRows.forEach(tr => {{
      tr.style.display = (d === 'ALL' || tr.dataset.dept === d) ? '' : 'none';
    }});
    filterCount.textContent = '표시 중: ' + shown + '명';
  }}
  deptSel.addEventListener('change', applyFilters);
  gradeSel.addEventListener('change', applyFilters);

  // LocalStorage HR Memos
  function loadMemos() {{
    try {{ return JSON.parse(localStorage.getItem(STORAGE_KEY) || '{{}}'); }}
    catch (e) {{ return {{}}; }}
  }}
  function saveMemos(obj) {{
    try {{ localStorage.setItem(STORAGE_KEY, JSON.stringify(obj)); }} catch (e) {{}}
  }}
  const memos = loadMemos();
  const inputs = Array.from(document.querySelectorAll('.memo-input'));
  inputs.forEach(inp => {{
    const k = inp.dataset.memoKey;
    if (memos[k]) inp.value = memos[k];
    inp.addEventListener('input', () => {{
      memos[k] = inp.value;
      saveMemos(memos);
    }});
  }});

  document.getElementById('exportMemoBtn').addEventListener('click', () => {{
    const blob = new Blob([JSON.stringify(memos, null, 2)], {{type: 'application/json'}});
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = 'hr_risk_memos_{yyyymm}.json';
    a.click();
    URL.revokeObjectURL(a.href);
  }});

  const fileInp = document.getElementById('importMemoFile');
  document.getElementById('importMemoBtn').addEventListener('click', () => fileInp.click());
  fileInp.addEventListener('change', (ev) => {{
    const f = ev.target.files[0];
    if (!f) return;
    const reader = new FileReader();
    reader.onload = () => {{
      try {{
        const parsed = JSON.parse(reader.result);
        Object.assign(memos, parsed);
        saveMemos(memos);
        inputs.forEach(inp => {{
          const k = inp.dataset.memoKey;
          if (memos[k] !== undefined) inp.value = memos[k];
        }});
        alert('메모를 불러왔습니다.');
      }} catch (e) {{
        alert('올바른 JSON 파일이 아닙니다.');
      }}
    }};
    reader.readAsText(f, 'utf-8');
  }});
}})();
</script>
</body>
</html>'''


def main():
    parser = argparse.ArgumentParser(description='Build HR Risk Dashboards (dashboard.html & dashboard_share.html)')
    parser.add_argument('--result', help='Path to 퇴직위험_결과_YYYYMM.xlsx')
    parser.add_argument('--orig', help='Path to original HR Excel file (optional)')
    parser.add_argument('--out-dir', help='Output directory for dashboard.html and dashboard_share.html')
    args = parser.parse_args()

    root_dir = r'E:\Exelsior\hr_plugin'
    if args.result:
        res_path = os.path.abspath(args.result)
    else:
        res_files = glob.glob(os.path.join(root_dir, '퇴직위험_결과_*.xlsx'))
        if not res_files:
            raise FileNotFoundError('퇴직위험_결과_YYYYMM.xlsx 파일을 찾을 수 없습니다.')
        res_path = sorted(res_files)[-1]

    out_dir = os.path.abspath(args.out_dir) if args.out_dir else root_dir
    os.makedirs(out_dir, exist_ok=True)

    m = re.search(r'(\d{6})', os.path.basename(res_path))
    yyyymm = m.group(1) if m else '202604'
    cutoff_ym = f'{yyyymm[:4]}-{yyyymm[4:]}'
    cutoff_date = '2026-04-30'

    res_sheets = read_xlsx(res_path)
    s1 = res_sheets['직원별_리스크']
    s2 = res_sheets['부서별_집중관리']

    # Optional original file for monthly overtime & private review mapping
    orig_path = None
    if args.orig:
        orig_path = os.path.abspath(args.orig)
    else:
        orig_files = glob.glob(os.path.join(root_dir, '**', 'HR_합성데이터*.xlsx'), recursive=True)
        if orig_files:
            orig_path = orig_files[0]

    orig_row_map = {}
    all_pii = []
    monthly_ot = []
    if orig_path and os.path.exists(orig_path):
        orig_sheets = read_xlsx(orig_path)
        if '개요' in orig_sheets:
            for r in orig_sheets['개요'][1:]:
                if r and r[0] == '기준일' and len(r) > 1 and r[1]:
                    cutoff_date = str(r[1])
        if 'v_employees_current' in orig_sheets:
            eh = orig_sheets['v_employees_current'][0]
            id_i = eh.index('employee_id')
            name_i = eh.index('name')
            for idx, r in enumerate(orig_sheets['v_employees_current'][1:], start=1):
                emp_id_val = str(r[id_i])
                name_val = str(r[name_i])
                orig_row_map[f'ROW-{idx + 1:03d}'] = (emp_id_val, name_val)
                orig_row_map[f'EMP-{idx:03d}'] = (emp_id_val, name_val)
                orig_row_map[emp_id_val] = (emp_id_val, name_val)
                all_pii.append((emp_id_val, name_val))
        if 'v_attendance_monthly' in orig_sheets:
            ah = orig_sheets['v_attendance_monthly'][0]
            pm_i = ah.index('pay_month')
            ot_i = ah.index('overtime_hours')
            by_ym = defaultdict(list)
            for r in orig_sheets['v_attendance_monthly'][1:]:
                pm = str(r[pm_i])
                if pm <= cutoff_ym:
                    v = to_float(r[ot_i])
                    if v is not None:
                        by_ym[pm].append(v)
            monthly_ot = [(ym, statistics.mean(vals)) for ym, vals in sorted(by_ym.items())]

    # Parse Sheet 1 without recalculating grades or scores
    employees = []
    counts = {'상': 0, '중': 0, '하': 0, '미분류': 0}
    scores = []
    dept_grade_counts = defaultdict(lambda: {'상': 0, '중': 0, '하': 0, '미분류': 0, 'total': 0})

    for r in s1[1:]:
        anon_id = str(r[0] or '')
        dept = str(r[1] or '')
        raw_g = str(r[2] or '').strip()
        grade = raw_g if raw_g in ('상', '중', '하') else '미분류'
        score = to_float(r[3]) if len(r) > 3 else None
        signals = str(r[4] or '') if len(r) > 4 else ''

        counts[grade] += 1
        dept_grade_counts[dept][grade] += 1
        dept_grade_counts[dept]['total'] += 1
        if score is not None:
            scores.append(score)

        emp_id, name = orig_row_map.get(anon_id, ('-', '-'))
        employees.append({
            'anon_id': anon_id,
            'emp_id': emp_id,
            'name': name,
            'dept': dept,
            'grade': grade,
            'score': score,
            'signals': signals,
        })

    total = len(employees)
    high_pct = round((counts['상'] / total * 100), 1) if total > 0 else 0.0
    summary = {
        'total': total,
        '상': counts['상'],
        '중': counts['중'],
        '하': counts['하'],
        '미분류': counts['미분류'],
        'high_pct': high_pct,
        'avg_score': statistics.mean(scores) if scores else 0.0,
    }

    # Parse Sheet 2 for focus status & factors
    dept_meta = {}
    for r in s2[1:]:
        dname = str(r[0] or '')
        dept_meta[dname] = {
            'focus': str(r[4] or '아니오') if len(r) > 4 else '아니오',
            'factors': str(r[5] or '') if len(r) > 5 else '',
        }

    dept_stats = []
    for dname, dc in dept_grade_counts.items():
        tot = dc['total']
        hp = round((dc['상'] / tot * 100), 1) if tot > 0 else 0.0
        meta = dept_meta.get(dname, {'focus': '아니오', 'factors': ''})
        dept_stats.append({
            'dept': dname,
            'total': tot,
            '상': dc['상'],
            '중': dc['중'],
            '하': dc['하'],
            '미분류': dc['미분류'],
            'high_pct': hp,
            'focus': meta['focus'],
            'factors': meta['factors'],
        })
    dept_stats.sort(key=lambda x: (-x['high_pct'], -x['상'], x['dept']))

    # Write both HTML dashboards
    priv_html = render_html(
        'HR 퇴직 리스크 대시보드', 'HR 담당자 1차 검토용',
        yyyymm, cutoff_date, summary, employees, dept_stats, monthly_ot, share_mode=False
    )
    share_html = render_html(
        'HR 퇴직 리스크 대시보드 (공유용)', '개인식별정보 제거 버전',
        yyyymm, cutoff_date, summary, employees, dept_stats, monthly_ot, share_mode=True
    )

    priv_path = os.path.join(out_dir, 'dashboard.html')
    share_path = os.path.join(out_dir, 'dashboard_share.html')
    with open(priv_path, 'w', encoding='utf-8') as f:
        f.write(priv_html)
    with open(share_path, 'w', encoding='utf-8') as f:
        f.write(share_html)

    # Verify zero PII leakage in dashboard_share.html
    leaked = []
    for emp_id_val, name_val in all_pii:
        if emp_id_val and emp_id_val in share_html:
            leaked.append(emp_id_val)
        if name_val and name_val in share_html:
            leaked.append(name_val)
    if leaked:
        raise RuntimeError(f'PII leakage detected in dashboard_share.html: {leaked[:5]}')

    print(f'Generated: {priv_path}')
    print(f'Generated: {share_path}')
    print(f'PII check on dashboard_share.html: PASS (0 leaks)')
    print(f'Summary: total={total}, 상={counts["상"]}, 중={counts["중"]}, 하={counts["하"]}, 미분류={counts["미분류"]}, 고위험비율={high_pct}%, avg_score={summary["avg_score"]:.1f}, monthly_ot_months={len(monthly_ot)}')


if __name__ == '__main__':
    main()
