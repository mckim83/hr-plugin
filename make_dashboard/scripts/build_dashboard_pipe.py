import argparse
import html
import json
import os
import re
import statistics
from collections import defaultdict
import openpyxl


def to_float(v):
    if v is None or str(v).strip() == '':
        return None
    try:
        return float(v)
    except (ValueError, TypeError):
        return None


def norm_date_str(v):
    if v is None:
        return ''
    s = str(v).strip()
    m = re.match(r'(\d{4}-\d{2}-\d{2})', s)
    return m.group(1) if m else s


def build_overtime_svg(monthly_ot):
    if not monthly_ot:
        return (
            '<div class="empty-box">'
            '월간 야근 추이 데이터가 없어 표시하지 않습니다. '
            '(원본 엑셀의 월간 근태 시트 누락 또는 기준월 이전 기록 없음)'
            '</div>'
        )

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
            f'<line x1="{pad_l}" y1="{y:.1f}" x2="{width - pad_r}" y2="{y:.1f}" '
            f'stroke="#2b313f" stroke-dasharray="3,3"/>'
            f'<text x="{pad_l - 8}" y="{y + 4:.1f}" text-anchor="end" '
            f'fill="#9aa4b2" font-size="11">{val:.0f}h</text>'
        )

    points = []
    dots = []
    labels = []
    for i, (ym, avg_ot) in enumerate(monthly_ot):
        x = pad_l + i * step_x if n > 1 else pad_l + plot_w / 2
        y = pad_t + plot_h - (avg_ot / y_max) * plot_h
        points.append(f'{x:.1f},{y:.1f}')
        dots.append(
            f'<circle cx="{x:.1f}" cy="{y:.1f}" r="4.5" fill="#60a5fa" '
            f'stroke="#111317" stroke-width="2"/>'
            f'<text x="{x:.1f}" y="{y - 10:.1f}" text-anchor="middle" '
            f'fill="#e5e7eb" font-size="11">{avg_ot:.1f}</text>'
        )
        labels.append(
            f'<text x="{x:.1f}" y="{height - 14}" text-anchor="middle" '
            f'fill="#9aa4b2" font-size="11">{html.escape(ym)}</text>'
        )

    poly = ' '.join(points)
    return (
        f'<svg viewBox="0 0 {width} {height}" class="ot-svg" role="img" '
        f'aria-label="월간 평균 야근 시간 추이">\n'
        f'  {"".join(grid_lines)}\n'
        f'  <polyline fill="none" stroke="#60a5fa" stroke-width="2.5" points="{poly}"/>\n'
        f'  {"".join(dots)}\n'
        f'  {"".join(labels)}\n'
        f'</svg>'
    )


def render_html(
    title,
    subtitle,
    yyyymm,
    cutoff_date,
    summary,
    employees,
    dept_stats,
    monthly_ot,
    share_mode=False,
):
    avg_score = summary['avg_score']
    badge_cls = {
        '상': 'badge-high',
        '중': 'badge-mid',
        '하': 'badge-low',
        '미분류': 'badge-na',
    }

    dept_options = '\n'.join(
        f'<option value="{html.escape(d["dept"])}">{html.escape(d["dept"])}</option>'
        for d in dept_stats
    )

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

        if share_mode:
            id_cell = html.escape(e['anon_id'])
        else:
            if e['emp_id'] and e['name'] and e['emp_id'] != '-':
                id_cell = (
                    f"{html.escape(e['anon_id'])} "
                    f"<span class='sub-id'>({html.escape(e['emp_id'])} · {html.escape(e['name'])})</span>"
                )
            else:
                id_cell = html.escape(e['anon_id'])

        status_cls = 'status-leave' if e['status'] == '휴직' else 'status-active'
        memo_key = html.escape(e['anon_id'])
        emp_rows_html.append(
            f'<tr data-dept="{html.escape(e["dept"])}" data-grade="{html.escape(g)}">'
            f'<td>{id_cell}</td>'
            f'<td>{html.escape(e["dept"])}</td>'
            f'<td><span class="status-pill {status_cls}">{html.escape(e["status"])}</span></td>'
            f'<td><span class="badge {bcls}">{html.escape(g)}</span></td>'
            f'<td class="num">{sc_str}</td>'
            f'<td class="num {diff_cls}">{diff_str}</td>'
            f'<td>{html.escape(e["signals"])}</td>'
            f'<td><input type="text" class="memo-input" data-memo-key="emp:{memo_key}" placeholder="검토 메모 입력..."/></td>'
            f'</tr>'
        )

    dept_rows_html = []
    for d in dept_stats:
        tot = d['total']
        h_w = (d['상'] / tot * 100) if tot else 0
        m_w = (d['중'] / tot * 100) if tot else 0
        l_w = (d['하'] / tot * 100) if tot else 0
        n_w = (d['미분류'] / tot * 100) if tot else 0
        focus_cls = 'focus-row' if d['focus'] == '예' else ''
        focus_badge = (
            '<span class="badge badge-high">집중관리</span>'
            if d['focus'] == '예'
            else '<span class="badge badge-low">일반</span>'
        )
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
    id_col_header = '익명 ID' if share_mode else '검토용 ID (익명 ID · 사번 · 성명)'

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
  .card .sub {{ font-size: 11px; color: var(--muted); margin-top: 4px; }}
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
  .status-pill {{
    display: inline-block; padding: 2px 7px; border-radius: 4px; font-size: 11px;
  }}
  .status-active {{ background: rgba(96,165,250,0.12); color: var(--accent); }}
  .status-leave {{ background: rgba(251,191,36,0.16); color: var(--mid); }}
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
      <div class="subtitle">{html.escape(subtitle)} · 기준일 {html.escape(cutoff_date)} (기준연월 {yyyymm}) · 재직자·휴직자 전원 {summary['total']}명</div>
    </div>
    <div class="mode-pill">{mode_tag}</div>
  </header>

  <!-- 1단계: 핵심 요약 지표 카드 -->
  <section class="cards" aria-label="핵심 요약 지표">
    <div class="card">
      <div class="label">전체 인원</div>
      <div class="value">{summary['total']}명</div>
      <div class="sub">재직자·휴직자 전원 {summary['total']}명 (재직 {summary['active']} · 휴직 {summary['leave']})</div>
    </div>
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
    <div class="section-note">※ 확인 우선순위 점수는 확률 수치나 최종 유지 우선순위가 아니라 <strong>HR 담당자가 먼저 확인할 순서</strong>를 뜻합니다.</div>
    <div class="table-wrap">
      <table id="empTable">
        <thead>
          <tr>
            <th>{id_col_header}</th>
            <th>부서</th>
            <th>재직상태</th>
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
    <div class="section-note">원본 엑셀 v_attendance_monthly 시트의 기준월({yyyymm}) 이하 월별 1인당 평균 야근 시간(시간)입니다. 기준일 이후 기록은 제외되었습니다.</div>
    {ot_svg}
  </section>

  <!-- 5단계: 상세 분석 정보 (접힘 영역) -->
  <section class="section">
    <details>
      <summary>5. 상세 분석 정보 (기준일 · 제외된 민감 속성 · 결측치 · 산정 원칙)</summary>
      <ul>
        <li><strong>기준일 및 데이터 범위</strong>: {html.escape(cutoff_date)} 기준 재직자·휴직자 전원 {summary['total']}명 (재직 {summary['active']}명 + 휴직 {summary['leave']}명). 기준일 이후 미래 데이터(퇴사라벨 시트, 기준일 이후 근태·발령·평가)는 모두 차단했습니다.</li>
        <li><strong>제외된 민감·편향 속성</strong>: 병가 이력, 설문 미응답 여부, 성별, 나이는 위험 산정 기준에서 제외했습니다.</li>
        <li><strong>결측치 처리</strong>: 판단 근거가 부족하거나 등급이 비어 있는 인원은 {summary['미분류']}명이며, 임의로 등급을 채우지 않고 전체 인원에 포함한 뒤 '미분류'로 표기합니다.</li>
        <li><strong>점수 및 등급 원칙</strong>: 본 대시보드는 결과 엑셀의 등급·점수를 재계산하지 않고 그대로 반영합니다. 점수는 먼저 확인할 순서를 나타내는 지표이며, 최종 면담·유지 판단은 HR 담당자의 현장 판단에 따릅니다.</li>
        <li><strong>개인정보 보호</strong>: dashboard_share.html에는 성명·사번 등 개인식별정보가 완전히 제거되어 있습니다.</li>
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
    parser = argparse.ArgumentParser(description='Build HR Risk Dashboards for pipeline')
    parser.add_argument('--result', required=True, help='Path to 퇴직위험_결과_YYYYMM.xlsx')
    parser.add_argument('--orig', required=True, help='Path to original HR Excel file')
    parser.add_argument('--out-dir', required=True, help='Output directory')
    parser.add_argument('--analyst-json', required=True, help='Path to 01_analyst.json')
    parser.add_argument('--contract-out', required=True, help='Path to 02_dashboard.json')
    parser.add_argument('--rel-prefix', required=True, help='Relative path prefix for contract files')
    args = parser.parse_args()

    res_path = os.path.abspath(args.result)
    orig_path = os.path.abspath(args.orig)
    out_dir = os.path.abspath(args.out_dir)
    os.makedirs(out_dir, exist_ok=True)

    with open(args.analyst_json, 'r', encoding='utf-8') as f:
        analyst = json.load(f)

    # Load result workbook
    res_wb = openpyxl.load_workbook(res_path, data_only=True)
    ws_emp = res_wb['직원별_리스크']
    ws_dept = res_wb['부서별_집중관리']
    ws_ov = res_wb['분석_개요']

    res_as_of = ''
    for r in ws_ov.iter_rows(min_row=2, values_only=True):
        if r and str(r[0] or '').strip() == '기준일':
            res_as_of = norm_date_str(r[1])
            break

    # Load original workbook (skip 퇴사라벨 strictly per T7)
    orig_wb = openpyxl.load_workbook(orig_path, data_only=True)
    orig_as_of = ''
    if '개요' in orig_wb.sheetnames:
        for r in orig_wb['개요'].iter_rows(min_row=2, values_only=True):
            if r and str(r[0] or '').strip() == '기준일':
                orig_as_of = norm_date_str(r[1])
                break

    # T3: Check as_of consistency
    if not res_as_of or not orig_as_of or res_as_of != orig_as_of or res_as_of != analyst['as_of']:
        raise RuntimeError(
            f'T3 기준일 불일치: result={res_as_of}, orig={orig_as_of}, analyst={analyst["as_of"]}'
        )

    cutoff_date = res_as_of
    cutoff_ym = cutoff_date[:7]
    yyyymm = cutoff_ym.replace('-', '')

    # Read original employee PII & mapping (for internal dashboard + share PII check)
    orig_row_map = {}
    all_pii = []
    if 'v_employees_current' in orig_wb.sheetnames:
        ws_cur = orig_wb['v_employees_current']
        cur_rows = list(ws_cur.iter_rows(values_only=True))
        cur_h = [str(c or '').strip() for c in cur_rows[0]]
        id_i = cur_h.index('employee_id')
        name_i = cur_h.index('name')
        dept_i = cur_h.index('org_unit_name')
        for idx, r in enumerate(cur_rows[1:], start=1):
            emp_id_val = str(r[id_i] or '').strip()
            name_val = str(r[name_i] or '').strip()
            dept_val = str(r[dept_i] or '').strip()
            orig_row_map[f'EMP-{idx:03d}'] = (emp_id_val, name_val, dept_val)
            all_pii.append((emp_id_val, name_val))

    # Read monthly overtime (T7: strictly <= cutoff_ym)
    monthly_ot = []
    if 'v_attendance_monthly' in orig_wb.sheetnames:
        ws_att = orig_wb['v_attendance_monthly']
        att_rows = list(ws_att.iter_rows(values_only=True))
        att_h = [str(c or '').strip() for c in att_rows[0]]
        pm_i = att_h.index('pay_month')
        ot_i = att_h.index('overtime_hours')
        by_ym = defaultdict(list)
        for r in att_rows[1:]:
            pm = str(r[pm_i] or '').strip()
            if pm and pm <= cutoff_ym:
                v = to_float(r[ot_i])
                if v is not None:
                    by_ym[pm].append(v)
        monthly_ot = [(ym, statistics.mean(vals)) for ym, vals in sorted(by_ym.items())]

    # Parse 직원별_리스크 by header name (T4: no recalculation)
    emp_rows = list(ws_emp.iter_rows(values_only=True))
    eh = [str(c or '').strip() for c in emp_rows[0]]
    idx_anon = eh.index('익명 ID')
    idx_dept = eh.index('부서')
    idx_status = eh.index('재직상태') if '재직상태' in eh else None
    idx_grade = eh.index('위험 등급')
    idx_score = eh.index('확인 우선순위 점수')
    idx_sig = eh.index('주요 위험 신호')
    idx_asof = eh.index('기준일') if '기준일' in eh else None

    employees = []
    counts = {'상': 0, '중': 0, '하': 0, '미분류': 0}
    status_counts = {'재직': 0, '휴직': 0}
    scores = []

    for r in emp_rows[1:]:
        if all(v is None for v in r):
            continue
        if idx_asof is not None:
            row_asof = norm_date_str(r[idx_asof])
            if row_asof != cutoff_date:
                raise RuntimeError(f'T3 행 기준일 불일치: {row_asof} != {cutoff_date}')
        anon_id = str(r[idx_anon] or '').strip()
        dept = str(r[idx_dept] or '').strip()
        status = str(r[idx_status] or '재직').strip() if idx_status is not None else '재직'
        raw_g = str(r[idx_grade] or '').strip()
        grade = raw_g if raw_g in ('상', '중', '하') else '미분류'
        score = to_float(r[idx_score])
        signals = str(r[idx_sig] or '').strip()

        counts[grade] += 1
        if status in status_counts:
            status_counts[status] += 1
        if score is not None:
            scores.append(score)

        mapped = orig_row_map.get(anon_id)
        if mapped and mapped[2] == dept:
            emp_id, name = mapped[0], mapped[1]
        else:
            emp_id, name = '-', '-'

        employees.append({
            'anon_id': anon_id,
            'emp_id': emp_id,
            'name': name,
            'dept': dept,
            'status': status,
            'grade': grade,
            'score': score,
            'signals': signals,
        })

    total = len(employees)
    assert counts['상'] + counts['중'] + counts['하'] + counts['미분류'] == total, 'T2 합계 불일치'

    # Verify exact match with 01_analyst.json
    if (
        total != analyst['total']
        or counts['상'] != analyst['high']
        or counts['중'] != analyst['mid']
        or counts['하'] != analyst['low']
        or counts['미분류'] != analyst['unclassified']
    ):
        raise RuntimeError(
            f'01_analyst.json 불일치: excel=({total},{counts["상"]},{counts["중"]},{counts["하"]},{counts["미분류"]}) '
            f'vs analyst=({analyst["total"]},{analyst["high"]},{analyst["mid"]},{analyst["low"]},{analyst["unclassified"]})'
        )

    high_pct = round((counts['상'] / total * 100), 1) if total > 0 else 0.0
    summary = {
        'total': total,
        'active': status_counts['재직'],
        'leave': status_counts['휴직'],
        '상': counts['상'],
        '중': counts['중'],
        '하': counts['하'],
        '미분류': counts['미분류'],
        'high_pct': high_pct,
        'avg_score': statistics.mean(scores) if scores else 0.0,
    }

    # Parse 부서별_집중관리 directly from result Excel (T4)
    dept_rows = list(ws_dept.iter_rows(values_only=True))
    dh = [str(c or '').strip() for c in dept_rows[0]]
    d_name = dh.index('부서명')
    d_tot = dh.index('전체 인원')
    d_h = dh.index('상 등급 인원')
    d_m = dh.index('중 등급 인원')
    d_l = dh.index('하 등급 인원')
    d_u = dh.index('미분류 인원')
    d_pct = dh.index('고위험 비율(%)')
    d_foc = dh.index('집중관리대상 여부')
    d_fac = dh.index('주요 위험 요인')

    dept_stats = []
    for r in dept_rows[1:]:
        if all(v is None for v in r):
            continue
        dept_stats.append({
            'dept': str(r[d_name] or '').strip(),
            'total': int(r[d_tot] or 0),
            '상': int(r[d_h] or 0),
            '중': int(r[d_m] or 0),
            '하': int(r[d_l] or 0),
            '미분류': int(r[d_u] or 0),
            'high_pct': float(r[d_pct] or 0.0),
            'focus': str(r[d_foc] or '아니오').strip(),
            'factors': str(r[d_fac] or '').strip(),
        })

    # Render both HTML files
    priv_html = render_html(
        'HR 퇴직 리스크 대시보드',
        'HR 담당자 1차 검토용',
        yyyymm,
        cutoff_date,
        summary,
        employees,
        dept_stats,
        monthly_ot,
        share_mode=False,
    )
    share_html = render_html(
        'HR 퇴직 리스크 대시보드 (공유용)',
        '개인식별정보 제거 버전',
        yyyymm,
        cutoff_date,
        summary,
        employees,
        dept_stats,
        monthly_ot,
        share_mode=True,
    )

    # T5: Verify zero PII leakage in dashboard_share.html
    leaked = []
    for emp_id_val, name_val in all_pii:
        if emp_id_val and emp_id_val in share_html:
            leaked.append(emp_id_val)
        if name_val and name_val in share_html:
            leaked.append(name_val)
    if leaked:
        raise RuntimeError(f'T5 PII leakage in dashboard_share.html: {leaked[:5]}')

    # T6: Verify no probability wording
    for label, content in [('dashboard.html', priv_html), ('dashboard_share.html', share_html)]:
        if '퇴사 확률' in content or re.search(r'확률\s*\d+', content):
            raise RuntimeError(f'T6 확률 표기 위반 감지: {label}')
        if 'http://' in content or 'https://' in content:
            raise RuntimeError(f'외부 URL/CDN 감지: {label}')

    priv_path = os.path.join(out_dir, 'dashboard.html')
    share_path = os.path.join(out_dir, 'dashboard_share.html')
    with open(priv_path, 'w', encoding='utf-8') as f:
        f.write(priv_html)
    with open(share_path, 'w', encoding='utf-8') as f:
        f.write(share_html)

    # Write contract 02_dashboard.json
    prefix = args.rel_prefix.rstrip('/')
    contract = {
        'as_of': cutoff_date,
        'total': total,
        'high': counts['상'],
        'mid': counts['중'],
        'low': counts['하'],
        'unclassified': counts['미분류'],
        'files': {
            'internal': f'{prefix}/dashboard.html',
            'share': f'{prefix}/dashboard_share.html',
        },
    }
    with open(args.contract_out, 'w', encoding='utf-8') as f:
        json.dump(contract, f, ensure_ascii=False, indent=2)

    print(f'Generated: {priv_path}')
    print(f'Generated: {share_path}')
    print(f'Contract:  {args.contract_out}')
    print(f'T3 as_of={cutoff_date} (MATCH)')
    print(f'T1/T2/T4 total={total} (active={status_counts["재직"]}, leave={status_counts["휴직"]}), high={counts["상"]}, mid={counts["중"]}, low={counts["하"]}, unclassified={counts["미분류"]}, high_pct={high_pct}%')
    print(f'T5 PII check on dashboard_share.html: PASS (0 leaks across {len(all_pii)} employees)')
    print(f'T6/CDN check: PASS, monthly_ot_months={len(monthly_ot)} (max_ym={monthly_ot[-1][0] if monthly_ot else "N/A"})')


if __name__ == '__main__':
    main()
