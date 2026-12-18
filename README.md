# hr-plugin

HR 퇴직 위험 예측(`hr-risk`)과 오프라인 차콜 블랙 HTML 대시보드 생성(`make_dashboard`)을 하나로 묶은 Claude Code 플러그인입니다.

## 주요 기능
- **`hr-risk`**: 최신 인사 데이터 엑셀(`.xlsx`)에서 기준일 이후 미래 데이터와 민감·편향 속성을 제외한 뒤, 직원별·부서별 퇴직 위험(`상`/`중`/`하`)과 부서별 집중관리대상, 핵심 요약 3줄 및 `퇴직위험_결과_YYYYMM.xlsx`를 생성합니다.
- **`make_dashboard`**: `hr-risk` 결과 엑셀과 원본 엑셀을 바탕으로 외부 CDN 없이 오프라인에서 열리는 차콜 블랙 단일 HTML 대시보드(`dashboard.html`, 개인정보 제거 공유용 `dashboard_share.html`)를 생성합니다.

## 폴더 구조
```text
hr-plugin/
├── .claude-plugin/
│   ├── plugin.json
│   └── marketplace.json
├── hr-risk/
│   └── SKILL.md
├── make_dashboard/
│   ├── DASHBOARD_PLAN.md
│   ├── SKILL.md
│   └── scripts/
│       └── build_dashboard.py
├── PLAN.md
├── README.md
└── .gitignore
```

## 팀원 설치 방법
Claude Code 대화창에서 아래 순서대로 실행합니다.

```text
/plugin marketplace add [GitHub아이디]/hr-plugin
/plugin install hr-plugin@hr-team
```

## 사용 명령
1. **퇴직 위험 분석 실행**
   ```text
   /hr-plugin:hr-risk 인사데이터_YYYYMM.xlsx 분석해줘
   ```
2. **오프라인 HTML 대시보드 생성**
   ```text
   /hr-plugin:make_dashboard 퇴직위험_결과_YYYYMM.xlsx 로 대시보드 만들어줘. 원본은 인사데이터_YYYYMM.xlsx 야.
   ```

## 보안 및 개인정보 안내
- `.gitignore`에 `*.xlsx`, `dashboard.html`, `dashboard_share.html`, `*.zip`이 등록되어 있어 민감 인사 데이터와 생성물이 Git에 커밋되지 않도록 차단합니다.
- 외부 공유 시에는 실명·사번이 제거된 `dashboard_share.html`만 사용하세요.
