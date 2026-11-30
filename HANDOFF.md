# HANDOFF — barocss/office & barocss/doc-sync (2026-11-30)

다른 AI/개발자가 바로 이어받을 수 있도록 현재 상태·결정사항·남은 작업을 정리한 문서입니다.

## 이어받은 작업 현황 (2026-11-30)

이 절은 아래 최초 인계 기록보다 우선한다. npm 공개 여부는 레지스트리에서 다시 확인한다.

- Office의 7개 공개 이름을 확정해 적용했다: `@barocss/office-schemas`, `office-core`, `office-ai-harness`, `office-doc`, `office-sheet`, `office-slide`, `office-sdk` (모두 `@barocss/` 스코프).
- 모든 공개 패키지는 `0.1.0`, MIT, ESM, `dist` JavaScript·타입 선언·README·LICENSE·CHANGELOG를 포함한다. 앱 2개는 private이다. SDK bin은 `office`다.
- Office 소스·테스트 import와 내부 의존성을 새 이름으로 바꿨다. 내부 패키지와 doc-sync 의존성은 `^0.1.0`이다. `file:` 의존성을 제거했다.
- Changesets와 `.github/workflows/npm-release.yml`, `npm-oidc-preflight.yml`, `scripts/check-package-artifacts.mjs`를 추가했다. 발행은 수동 `publish=true` 및 main에서만 실행된다. 검증한 tarball 자체를 발행한다. OIDC 발급 검사는 npm 측 Trusted Publisher 설정 완료를 뜻하지 않는다.
- 패키지 prepack은 대상과 내부 의존성을 순서대로 다시 빌드한다. 포함되지 않은 src를 가리키던 declaration map은 제거했다. JavaScript map은 소스를 내장한다.
- doc-sync의 `check:release`는 현재 공개 버전 기준 리허설로 수정했다. 격리 복사본에서 Slate만 다음 patch로 변경하며, 원본 manifest·lock과 앱 private/version을 유지하는지 검사한다.

검증:
- Office: 패키지 빌드, 루트 타입 검사, 웹 TSX 타입 검사, 테스트 23개, 웹 빌드, README 예제 7개 통과. 웹의 기존 약 904KB 청크 경고는 남아 있다.
- Office tarball: 7개 실제 npm pack, 저장소 밖 설치, 공개 API 편집·lint·SVG·worktree 격리/병합, CLI, strict NodeNext 타입 검사 통과. Node 24.22.1과 Node 22.19.0 소비자를 확인했다. 보고서: `output/package-artifacts/report.json`.
- doc-sync: 타입 검사, 전체 테스트(2,503 통과 / 2 건너뜀 / 실패 0), tarball 소비자 12/12, 릴리스 리허설 통과. 로그: `../doc-sync/output/release-preparation/logs/`.
- Office workflow YAML·shell 구문 통과. 모의 명령으로 발행 순서, 패키지 필터, 잘못된 필터 거부, E401 중단, 기존 버전 skip을 확인했다. 실제 발행은 이 모의 검사에 포함되지 않는다.
- 기본 PATH의 Node 18/npm은 사용할 수 없다. `export PATH=/Users/user/.nvm/versions/node/v24.22.1/bin:$PATH`를 먼저 실행한다.

공개 설치 전 주의:
- 최초 Office lock은 미발행 doc-sync의 실제 tarball integrity와 예정된 npm URL로 생성했다. 실제 발행 후 공개 registry integrity 일치를 확인했고, 새 캐시를 사용한 Office 루트 `npm ci`도 통과했다. npm 기본 정책이 일부 설치 스크립트를 차단한 점은 `output/package-artifacts/root-public-ci.json`에 기록했다.
- 사용한 코어 tarball은 `/tmp/barocss-doc-sync-0.1.0.tgz`와 `../doc-sync/output/binding-packages/barocss-doc-sync-0.1.0.tgz`이며 바이트가 같다. 실제 발행 후 registry integrity와 lock을 비교한다.
- npm 로그인과 발행 추가 인증은 사용자가 완료했다. doc-sync 10개와 Office 7개의 원본 검증 tarball 발행 명령이 모두 성공했다. 정확한 공개 `0.1.0` 버전과 registry integrity를 17개 모두 확인했다. npm이 처음 반환하는 `0.0.0-stage`는 실제 발행 완료로 간주하지 않는다.
- doc-sync 코어는 인증 없음·새 캐시·저장소 밖 공개 설치를 확인했고, root 및 공개 subpath 9개 import와 LocalClient edit/undo/redo도 통과했다. 보고서: `../doc-sync/output/release-preparation/public-core-install.json`.
- 일반 npm metadata의 일시적 404 캐시가 해소된 뒤, doc-sync 10개 전체 공개 소비자 설치·import·PM/Tiptap 클래스 동일성·presence·strict 타입 검사도 통과했다. 보고서: `../doc-sync/output/release-preparation/public-packages.json`.
- Office 7개도 인증 없음·새 캐시·외부 임시 폴더에서 정확한 공개 버전을 설치했다. 실제 공개 그래프로 편집·lint·SVG·독립 draft 병합·CLI·strict 타입 검사를 통과했다. 보고서: `output/package-artifacts/public-registry-install.json`. 원래 tarball receipt는 보존했다.
- Trusted Publisher **17/17개 연결을 모두 저장했다**. 사용자는 연결 및 `npm publish` 권한을 승인했다. doc-sync 10개는 repository `barocss/doc-sync`, Office 7개는 `barocss/office`다. 모두 workflow `npm-release.yml`, environment `npm`, 직접 publish 권한과 Pending validation 상태를 화면에서 확인했다. 완료 보고서: `output/package-artifacts/oidc-setup.json`. 인증 코드는 파일에 저장하지 않았다.
- 새 Trusted Publisher는 **저장 후 2일 안에 첫 CI 발행이 필요**하다. 현재 연결은 Pending validation이며, 이미 발행한 0.1.0을 다시 발행할 수 없다. 다음 실제 변경 릴리스에서 검증한다. 만료 후에는 연결을 다시 생성해야 한다. 설정 검증만을 위한 무의미한 patch 버전은 만들지 않았다.
- 발행 없는 doc-sync GitHub 검증은 성공했다: https://github.com/barocss/doc-sync/actions/runs/46385587827.
- 두 저장소의 작업 브랜치는 `codex/npm-release-preparation-20261130`이다. draft PR: https://github.com/barocss/doc-sync/pull/36 및 https://github.com/barocss/office/pull/1. main에 아직 합치지 않았다. PR CI는 별도로 확인한다. Office OIDC preflight는 main 병합 후 실행할 수 있다.
- 패키지별 GitHub tag와 Release 17개도 생성했다. doc-sync 패키지 태그는 원래 배포 소스 `a5cf257c990a451d3396db0eaee8702a45d555c6`, Office는 배포 준비 커밋 `d573e6ad72bf51ef0caf4cf989a0d49048b16993`를 가리킨다.

바로 이어 할 작업:
1. 연결 설정은 모두 완료했다. 추가 인증 코드가 필요한 설정 작업은 남아 있지 않다.
2. 저장한 17개는 최초 CI 발행 전까지 Pending validation이다. 2일 만료 조건이 있으며 최초 만료는 2026-12-02 18:03 KST다. 실제 릴리스에서 각 연결을 검증하고, 이미 만료했다면 다시 생성한다. 검증만을 위해 새 버전을 발행하지 않았다.
3. 두 PR CI는 모두 성공했다. Office run `46388802554`는 테스트 23/23, doc-sync run `46387978381`은 2,504 통과/1 건너뜀/실패 0이다. `output/package-artifacts/verification-summary.json`에 근거를 저장했다. main 병합과 Office OIDC preflight 실행은 아직 미실행이다.

작업 기록: `.dev/plans/npm-release-20261130/brief.md`. 모바일 화면 검사는 실행하지 않았다.

## 1. 프로젝트 요약

- **DocOffice (`barocss/office`)**: `@barocss/doc-sync` CRDT 위에 만든 AI-First 오피스 스위트 (Docs / Sheets / Slides).
- 로컬 경로: `/Users/user/.gemini/antigravity/scratch/doc-office` (GitHub: https://github.com/barocss/office, 브랜치 `main`)
- 형제 레포: `/Users/user/.gemini/antigravity/scratch/doc-sync` (https://github.com/barocss/doc-sync). 현재 office 는 `file:../../../doc-sync/packages/doc-sync` 로 참조 → **두 레포를 같은 부모 폴더에 나란히 clone** 해야 빌드됨.
- 요구사항/원칙 (사용자 확정):
  - 순수 풀블리드 오피스 UI. 워크스페이스 사이드바·내장 AI 채팅 패널 금지. 파일별 독립 URL (`/doc/:id`, `/sheet/:id`, `/slide/:id`). 아이콘은 `lucide-react` 만.
  - 두 번째 DataStore 금지 (doc-sync 가 단일 진실원). Docs=ProseMirror 없는 네이티브 DOM, Sheets=Canvas 2D, Slides=절대좌표 16:9.
  - 전략: MS Office 리본 복제가 아니라 **AI Office Harness** (univer.ai 방식) + 두 가지 룩 제공.
  - 응답 언어: 한국어, 간결하게.

## 2. 아키텍처 (monorepo, npm workspaces, Node >= 22.18)

| 경로 | 역할 |
|---|---|
| `packages/schemas` | 버전드 CRDT 스키마 (doc/sheet/slide/workspace) |
| `packages/workspace-core` | Workspace, DocUnit, SheetUnit, Local/Sync transport |
| `packages/ai-harness` | Proposal 리뷰, bounded read/preview, LLM tool runner |
| `packages/view-doc` | 네이티브 DOM 워드 엔진, A4 페이지네이션, DOCX/MD/HTML I/O, Track Changes |
| `packages/view-sheet` | SafeFormulaEvaluator(25+ 함수), 서식, XLSX/CSV |
| `packages/view-slide` | 슬라이드 CRDT 모델, 템플릿, 정렬, PPTX export |
| `packages/sdk` | `OfficeSDK` Facade, Linter, `OfficeWorktree`, **헤드리스 SVG 렌더러(`render.ts`)**, Agent CLI(`dist/cli.js`) |
| `apps/server` | HTTP/SSE 동기화 + MCP JSON-RPC(15 tools) + `/api/worktrees` + `/api/preview/:id.svg`, JSONL 영속화 |
| `apps/web` | React+Vite UI. **`?look=space` / `?look=classic` 듀얼 룩**, Lint pill, Worktree PR 배너, SVG 프리뷰 모달 |

핵심 개념
- **Worktree**: AI 가 라이브 문서를 건드리지 않고 격리 복제본에서 편집 → cross-unit diff/lint → 브라우저 배너에서 사람이 1클릭 머지(SSE 로 즉시 반영).
- **듀얼 룩**: AI Space(미니멀 툴바, 슬라이드 플로팅 캡슐 독, 선택 시에만 보이는 인스펙터) vs Classic(전통 리본/눈금자/상시 패널). 같은 데이터·엔진 공유. 룩은 `DocStage/SheetStage/SlideStage` 의 `look` prop 과 `styles.css` 의 `.look-space` 블록.
- **Visual Feedback**: `office_render_preview` (MCP) = `GET /api/preview/:id.svg` = `cli.js preview` = 웹 `SVG` 버튼, 모두 `packages/sdk/src/render.ts` 한 구현.

## 3. 실행/검증 방법

```bash
npm install && npm run build
npm run typecheck && npm test          # 현재 23/23 통과 (8 workspaces)
npm run build:web                      # vite 프로덕션 빌드 통과
npm run dev:server                     # http://127.0.0.1:5420 (PORT/HOST env)
npm run dev:web                        # vite (이 세션에서는 --port 5175 사용, /api 를 5420 으로 프록시)
node packages/sdk/dist/cli.js list|lint|preview <id> --lint-overlay --out x.svg|worktree list|mcp <tool> '<json>'
```
- 서버 데이터는 `apps/server/.doc-office-data/*.jsonl` (gitignore 됨). 구스키마 JSONL 은 try/catch 로 건너뜀. 서버 재시작 시 디스크의 doc/sheet 를 목록에 자동 노출(`store.ts`/`sheet-store.ts`의 `list*Ids`).
- 이 세션에서 띄운 백그라운드 프로세스(세션 종료 시 사라질 수 있음): vite 5175, server 5420.

## 4. 알아둔 doc-sync 계약 (함정)

- `LocalClient` actor 이름은 `[a-zA-Z0-9._-]` 만 (콜론 불가).
- mark 업데이트 EditOp: `{op:"update", at:[b,start], length, attrs}` (`count/marks` 아님).
- DTO 에 `undefined` 프로퍼티 금지 (키를 생략할 것).
- `DocHub.submit({actor, seq, ops})` 의 seq 는 actor 별 단조 증가.
- React 19 StrictMode: 대기 중 로컬 상태가 있는 `SyncClient.dispose()` 는 throw → `App.tsx` 의 모듈 단위 `liveConnectPromise` + 지연 dispose 패턴 유지.
- `@barocss/doc-sync` 코드 자체는 office 개발 중 **수정한 적 없음**. (릴리스 메타데이터만 아래대로 변경)

## 5. npm 배포 현황 (이 세션의 마지막 작업)

참고 레포: `barocss/barocss` — GitHub Actions + **npm Trusted Publishing(OIDC)** + Changesets, `environment: npm`, npm CLI 11.5.1, 로컬 tarball 검증 후 `npm publish <tgz> --access public`.

### 5-1. barocss/doc-sync — 준비 완료, **아직 publish 안 됨**
- 커밋 `a5cf257` 를 `main` 에 푸시함:
  - 10개 패키지 `0.1.0` (changeset version 적용), `private` 제거, `license: MIT`, `repository/bugs/homepage`, `files` 에 LICENSE, 패키지별 LICENSE/CHANGELOG, 루트 LICENSE.
  - 패키지: `@barocss/doc-sync`, `-prosemirror`, `-slate`, `-lexical`, `-tiptap`, `-presence-ui`, `-presence-react`, `-presence-vue`, `-presence-svelte`, `-presence-solid`. 바인딩의 `@barocss/doc-sync` peer 는 `^0.1.0` 로 설정.
  - `.github/workflows/npm-oidc-preflight.yml`, `.github/workflows/npm-release.yml` (workflow_dispatch `publish=true`, `packages=all|dir,dir`, 위상 순서 발행, 이미 발행된 버전 skip, 태그/Release 생성).
  - `scripts/check-package-artifacts.mjs` 를 "publishable 0.1.x" 기준으로 수정 → `npm run check:packages` 12/12 PASS (typecheck 도 통과).
- 기존 `.changeset/*.md` 8개는 `changeset version` 으로 소비되어 삭제됨.
- **주의(미정리)**: `scripts/check-release-preparation.mjs`(첫 릴리스 리허설)는 "private/0.0.0 → 0.1.0" 가정이라 현재 상태에선 실패할 가능성이 큼. 필요하면 갱신/삭제.
- npm 상 `@barocss/doc-sync` 는 아직 없음(E404 확인). `@barocss/kit` 등 barocss 패키지는 이미 존재.

### 5-2. barocss/office — **코드 푸시만 완료, npm 준비는 미착수**
- 커밋 `13165f9` (초기 커밋) 푸시 완료. 이후 이 `HANDOFF.md` 가 추가됨.
- 사용자 확정 네이밍: **`@barocss/office-*` 개별 패키지 7개** (schemas, workspace-core→core, ai-harness, view-doc→doc, view-sheet→sheet, view-slide→slide, sdk). 정확한 이름 매핑은 착수 시 사용자에게 한 번 확인 권장.
- 현재 패키지명은 `@doc-office/*`, 전부 `private`, 의존성 `@barocss/doc-sync` 는 `file:` 경로 → 배포 전 **반드시** 변경 필요.

### 5-3. GitHub 설정
- `barocss/doc-sync`, `barocss/office` 양쪽에 Environment `npm` 생성 완료 (보호 규칙/승인자 미설정).

## 6. 남은 작업 (우선순위 순)

1. **[사용자 필요] npm 인증/신뢰 설정**: 로컬 `npm whoami` 는 401(미로그인). npmjs.com 에서 `@barocss` 스코프 소유 계정으로 로그인 또는 Trusted Publisher 설정 필요. Trusted Publishing 은 보통 **패키지가 이미 존재해야** 설정 가능하므로, 신규 10개/7개 패키지의 **최초 0.1.0 발행은 토큰 또는 수동 `npm publish` 가 필요할 수 있음**(미검증 가정) → 이후 버전부터 OIDC. 사용자와 방식 합의할 것.
2. doc-sync: GitHub Actions `Npm release` PR 검증 / `npm-oidc-preflight` 실행 결과 확인 후, `publish=true` 로 `doc-sync` 코어부터 배포 → 설치 확인 → 나머지 바인딩. (`gh workflow run npm-release.yml -f publish=true -f packages=doc-sync` 등)
3. office: 패키지 리네임(`@barocss/office-*`), `private` 제거, `exports/files/publishConfig/license/repository` 정리, 내부 의존성을 `^0.1.0` 및 `@barocss/doc-sync@^0.1.0` 로 교체(`file:` 제거, `package-lock.json` 재생성), `packages/*` 빌드 산출물/타입 선언(`dist`) 검증, `apps/*` 는 private 유지.
4. office: Changesets 도입 + `npm-release.yml`/OIDC preflight(doc-sync 것을 복사해 `barocss/office` 로 치환) + tarball 소비 테스트 스크립트.
5. office README 의 설치 안내를 npm 배포 후 기준으로 갱신(현재는 sibling clone 전제).
6. 선택 개선: 번들 904KB 경고(코드 스플리팅), Docs 룩 전환 시 일시적 `Local Sync · Offline` 표시 확인, Slides AI Space 에서 속성 패널 UX 다듬기, 다국어 문서 정리.

## 7. 검증 기록 (이 세션)

- 브라우저 QA(콘솔 에러 0): Docs/Sheets/Slides 의 space↔classic 전환, SVG 모달, Worktree 배너 → 머지 → SSE 로 슬라이드 3 실시간 반영.
- CLI: `preview` 로 slide/doc/sheet SVG 생성, `lint.ok: true`.
- doc-sync: `npm run typecheck`, `npm run check:packages` 통과. **npm publish 는 한 번도 실행하지 않음.**
