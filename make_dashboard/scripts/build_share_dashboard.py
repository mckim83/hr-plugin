import argparse
import html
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


def read_first_sheet(path):
    with zipfile.ZipFile(path, 'r') as z:
        shared_strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            for si in root.findall('main:si', NS):
                shared_strings.append(''.join(t.text or '' for t in si.findall('.//main:t', NS)))

        wb_root = ET.fromstring(z.read('xl/workbook.xml'))
        rels_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rel_map = {rel.attrib['Id']: rel.attrib['Target'] for rel in rels_root}

        first_sheet = wb_root.findall('.//main:sheet', NS)[0]
        rid = first_sheet.attrib['{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id']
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
        return rows


def to_float(v):
    if v is None or str(v).strip() == '':
        return None
    try:
        return float(v)
    except ValueError:
        return None


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--input', required=True)
    parser.add_argument('--output', required=True)
    args = parser.parse_args()

    rows = read_first_sheet(args.input)
    headers = rows[0]
    data_rows = rows[1:]

    employees = []
    counts = {'상': 0, '중': 0, '하': 0, '미분류': 0}
    scores = []
    dept_counts = defaultdict(lambda: {'상': 0, '중': 0, '하': 0, '미분류': 0, 'total': 0})

    for r in data_rows:
        anon_id = str(r[0] or '') if len(r) > 0 else ''
        dept = str(r[1] or '') if len(r) > 1 else ''
        raw_g = str(r[2] or '').strip() if len(r) > 2 else ''
        grade = raw_g if raw_g in ('상', '중', '하') else '미분류'
        score = to_float(r[3]) if len(r) > 3 else None

        counts[grade] += 1
        dept_counts[dept][grade] += 1
        dept_counts[dept]['total'] += 1
        if score is not None:
            scores.append(score)

        employees.append({
            'anon_id': anon_id,
            'dept': dept,
            'grade': grade,
            'score': score,
        })

    total = len(employees)
    high_pct = round((counts['상'] / total * 100), 1) if total > 0 else 0.0
    avg_score = statistics.mean(scores) if scores else None
    badge_cls = {'상': 'badge-high', '중': 'badge-mid', '하': 'badge-low', '미분류': 'badge-na'}

    emp_html = []
    for e in employees:
        g = e['grade']
        sc_str = f"{e['score']:.0f}" if e['score'] is not None else '미분류'
        if e['score'] is not None and avg_score is not None:
            diff = e['score'] - avg_score
            diff_str = f"+{diff:.1f}" if diff >= 0 else f"{diff:.1f}"
        else:
            diff_str = '-'
        emp_html.append(
            f'<tr data-dept="{html.escape(e["dept"])}" data-grade="{html.escape(g)}">'
            f'<td>{html.escape(e["anon_id"])}</td>'
            f'<td>{html.escape(e["dept"])}</td>'
            f'<td><span class="badge {badge_cls[g]}">{html.escape(g)}</span></td>'
            f'<td class="num">{sc_str}</td>'
            f'<td class="num">{diff_str}</td>'
            f'</tr>'
        )

    dept_html = []
    for dname, dc in sorted(dept_counts.items(), key=lambda kv: (-kv[1]['상'], kv[0])):
        dt = dc['total']
        hp = round((dc['상'] / dt * 100), 1) if dt else 0.0
        dept_html.append(
            f'<tr>'
            f'<td><strong>{html.escape(dname)}</strong></td>'
            f'<td class="num">{dt}명</td>'
            f'<td class="num">{dc["상"]}명 ({hp:.1f}%)</td>'
            f'<td class="num">{dc["중"]}명</td>'
            f'<td class="num">{dc["하"]}명</td>'
            f'<td class="num">{dc["미분류"]}명</td>'
            f'</tr>'
        )

    avg_label = f'{avg_score:.1f}점' if avg_score is not None else '산정 불가 (점수 결측)'

    doc = f'''<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>HR 퇴직 리스크 대시보드 (공유용)</title>
<style>
  :root {{
    --bg: #111317; --panel: #181c23; --panel-2: #1f242e; --border: #2a3140;
    --text: #e6ebf2; --muted: #98a2b3; --high: #f87171; --mid: #fbbf24; --low: #34d399; --na: #94a3b8;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; padding: 24px; background: var(--bg); color: var(--text); font-family: "Malgun Gothic", system-ui, sans-serif; line-height: 1.5; }}
  .container {{ max-width: 1100px; margin: 0 auto; }}
  header {{ border-bottom: 1px solid var(--border); padding-bottom: 14px; margin-bottom: 22px; }}
  h1 {{ margin: 0; font-size: 22px; }}
  .sub {{ color: var(--muted); font-size: 13px; margin-top: 4px; }}
  .cards {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin-bottom: 22px; }}
  .card {{ background: var(--panel); border: 1px solid var(--border); border-radius: 10px; padding: 14px; }}
  .card .label {{ font-size: 12px; color: var(--muted); }}
  .card .value {{ font-size: 26px; font-weight: 700; margin-top: 6px; }}
  .c-high {{ color: var(--high); }} .c-mid {{ color: var(--mid); }} .c-low {{ color: var(--low); }} .c-na {{ color: var(--na); }}
  .section {{ background: var(--panel); border: 1px solid var(--border); border-radius: 10px; padding: 16px; margin-bottom: 18px; }}
  .section h2 {{ margin: 0 0 10px 0; font-size: 16px; }}
  .note {{ color: var(--muted); font-size: 12px; margin-bottom: 10px; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ padding: 8px 10px; border-bottom: 1px solid var(--border); text-align: left; }}
  th {{ background: var(--panel-2); font-weight: 600; }}
  th.num, td.num {{ text-align: right; }}
  .badge {{ display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 700; }}
  .badge-high {{ background: rgba(248,113,113,0.16); color: var(--high); border: 1px solid rgba(248,113,113,0.4); }}
  .badge-mid {{ background: rgba(251,191,36,0.16); color: var(--mid); border: 1px solid rgba(251,191,36,0.4); }}
  .badge-low {{ background: rgba(52,211,153,0.16); color: var(--low); border: 1px solid rgba(52,211,153,0.4); }}
  .badge-na {{ background: rgba(148,163,184,0.16); color: var(--na); border: 1px solid rgba(148,163,184,0.4); }}
  .empty-box {{ padding: 14px; border: 1px dashed var(--border); border-radius: 8px; color: var(--muted); font-size: 13px; }}
  details {{ background: var(--panel-2); border: 1px solid var(--border); border-radius: 8px; padding: 12px; }}
  summary {{ cursor: pointer; font-weight: 600; font-size: 14px; }}
  details ul {{ margin: 8px 0 0 0; padding-left: 18px; color: var(--muted); font-size: 13px; }}
</style>
</head>
<body>
<div class="container">
  <header>
    <h1>HR 퇴직 리스크 대시보드 (공유용)</h1>
    <div class="sub">개인식별정보(실명·사번) 제외 · 오프라인 정적 HTML</div>
  </header>

  <section class="cards">
    <div class="card"><div class="label">전체 인원</div><div class="value">{total}명</div></div>
    <div class="card"><div class="label">상 등급</div><div class="value c-high">{counts['상']}명</div></div>
    <div class="card"><div class="label">중 등급</div><div class="value c-mid">{counts['중']}명</div></div>
    <div class="card"><div class="label">하 등급</div><div class="value c-low">{counts['하']}명</div></div>
    <div class="card"><div class="label">미분류</div><div class="value c-na">{counts['미분류']}명</div></div>
    <div class="card"><div class="label">고위험 비율 (상 ÷ 전체)</div><div class="value c-high">{high_pct:.1f}%</div></div>
  </section>

  <section class="section">
    <h2>직원별 현황 목록 vs 전체 평균 ({avg_label})</h2>
    <div class="note">※ 확인 우선순위 점수는 퇴사 확률(%)이 아니라 HR 담당자가 먼저 확인할 순서를 뜻합니다.</div>
    <table>
      <thead>
        <tr><th>익명ID</th><th>부서</th><th>위험등급</th><th class="num">확인 우선순위 점수</th><th class="num">전체 평균 대비</th></tr>
      </thead>
      <tbody>
        {''.join(emp_html)}
      </tbody>
    </table>
  </section>

  <section class="section">
    <h2>부서별 위험 등급 분포</h2>
    <table>
      <thead>
        <tr><th>부서</th><th class="num">전체</th><th class="num">상 (비율)</th><th class="num">중</th><th class="num">하</th><th class="num">미분류</th></tr>
      </thead>
      <tbody>
        {''.join(dept_html)}
      </tbody>
    </table>
  </section>

  <section class="section">
    <h2>월간 야근 추이</h2>
    <div class="empty-box">월간 야근 데이터가 포함된 원본 엑셀이 제공되지 않아 추이를 표시하지 않습니다.</div>
  </section>

  <section class="section">
    <details>
      <summary>상세 분석 정보</summary>
      <ul>
        <li>전체 인원은 입력 행 수({total}명) 기준이며, 등급이 비어 있는 {counts['미분류']}명은 '미분류'로 표시했습니다.</li>
        <li>고위험 비율은 (상 등급 인원 ÷ 전체 인원) × 100 = {high_pct:.1f}%입니다.</li>
        <li>입력 파일의 위험등급과 우선순위 점수를 재계산하지 않고 그대로 반영했습니다.</li>
        <li>공유용 파일로 실명 및 사번을 포함하지 않았습니다.</li>
      </ul>
    </details>
  </section>
</div>
</body>
</html>'''

    os.makedirs(os.path.dirname(args.output), exist_ok=True)
    with open(args.output, 'w', encoding='utf-8') as f:
        f.write(doc)
    print(f'Saved: {args.output} | total={total}, 상={counts["상"]}, 중={counts["중"]}, 하={counts["하"]}, 미분류={counts["미분류"]}, 고위험비율={high_pct:.1f}%')


if __name__ == '__main__':
    main()
