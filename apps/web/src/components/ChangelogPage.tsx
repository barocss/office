import {useState} from "react";
import {ArrowUpRight, Globe} from "lucide-react";
import {renderRichText} from "./DocsVisuals.tsx";
import {useLocale} from "../lib/i18n.ts";

interface ChangelogPageProps {
    onOpenDocs: (slug?: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onNavigateHome: () => void;
    onLaunchEditor: (kind: "doc" | "sheet" | "slide" | "board" | "form") => void;
}

type ChangeTag = "Feat" | "Perf" | "MCP" | "Infra";
type ChangeFilter = "all" | "editor" | "mcp" | "infra";

interface ReleaseEntry {
    version: string;
    date: string;
    titleKo: string;
    titleEn: string;
    changes: Array<{tag: ChangeTag; group: Exclude<ChangeFilter, "all">; ko: string; en: string}>;
}

const RELEASES: ReleaseEntry[] = [
    {
        version: "3.0.0",
        date: "2026-12-08",
        titleKo: "Cloud SaaS Launch — Fly.io · Cloudflare R2 SigV4 · OAuth + Resend · 공개 공유 OG 카드 · Polar/Lemon Squeezy 결제 · MCP O(1) 스냅샷",
        titleEn: "Cloud SaaS Launch — Fly.io · Cloudflare R2 SigV4 · OAuth + Resend · Public Share OG Cards · Polar/Lemon Squeezy Billing · O(1) MCP Snapshots",
        changes: [
            {
                tag: "Infra",
                group: "infra",
                ko: "**Fly.io 프로덕션 배포 + 보안 하드닝 + Cloudflare R2/S3 SigV4 (`#50`, `#52`, `#4`)** — `fly.toml`(도쿄 `nrt`, 10GB 볼륨, Litestream R2 WAL 백업), 슬라이딩 윈도우 레이트 리미터(`/api/auth/*`, `/api/mcp`), `TRUST_PROXY=1`, 엄격한 `CORS_ALLOWED_ORIGINS` CSRF 가드, GDPR 계정 JSON 내보내기·영구 삭제 UI, 그리고 제로 의존성 AWS SigV4 R2/S3 Blob 스토리지 어댑터를 구축했습니다.",
                en: "**Fly.io Deployment + Security Hardening + Cloudflare R2/S3 SigV4 (`#50`, `#52`, `#4`)** — `fly.toml` (Tokyo `nrt`, 10GB volume, Litestream R2 replication), sliding-window rate limiter, `TRUST_PROXY=1`, strict CORS/Origin CSRF guard, GDPR account export/delete UI, and zero-dependency SigV4 R2/S3 blob storage.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**공개 읽기 전용 공유 링크 (`/share/:token`) + 라이브 1200×630 OpenGraph SVG 카드 (`#54`)** — `office.renderPreview()` 기반 실시간 벡터 프리뷰 뷰어와 Slack·X·Discord 언펄링용 서버 렌더링 OG 메타/카드, 만료일·즉시 취소·Company `allowExternalShare` 거버넌스 정책 연동을 출시했습니다.",
                en: "**Public Read-Only Share Links (`/share/:token`) + Live 1200×630 OpenGraph SVG Cards (`#54`)** — live vector preview viewer powered by `office.renderPreview()`, server-rendered OG metadata & branded SVG cards for Slack/X/Discord, expiration/revocation, and Company `allowExternalShare` policy enforcement.",
            },
            {
                tag: "Feat",
                group: "infra",
                ko: "**Google/GitHub OAuth 2.0 + Resend 이메일 + Polar.sh/Lemon Squeezy 구독 결제 (`#51`, `#53`)** — 소셜 로그인 및 자동 계정 연결, 이메일 인증·비밀번호 재설정·초대장 발송, HMAC 서명 검증 결제 웹훅, 월간 MCP/스토리지/좌석 쿼터 강제 및 `결제 & 사용량` 설정 탭을 추가했습니다.",
                en: "**Google/GitHub OAuth 2.0 + Resend Email + Polar.sh/Lemon Squeezy Billing (`#51`, `#53`)** — OAuth SSO with automatic identity linking, verification/reset/invite emails, HMAC-verified MoR webhooks, monthly MCP/blob/seat quota enforcement, and the Billing & Usage settings UI.",
            },
            {
                tag: "Perf",
                group: "mcp",
                ko: "**Stdio/HTTP MCP 100% 패리티 + O(1) Lazy Unit-Scoped 스냅샷 + 운영 런북 (`#6`, `#2`)** — `@barocss/office-sdk` 공용 카탈로그로 `automation_*` 툴 드리프트를 제거하고 34개 단일 유닛 MCP 핸들러를 지연 스코프 스냅샷으로 전환했으며, `npm run ops:preflight` 및 `/docs/ops-runbook` 운영 런북을 완비했습니다.",
                en: "**100% Stdio/HTTP MCP Parity + O(1) Lazy Unit-Scoped Snapshots + Ops Runbook (`#6`, `#2`)** — unified `automation_*` catalog in `@barocss/office-sdk`, O(1) unit-scoped snapshotting across 34 single-unit MCP handlers, `npm run ops:preflight` validator, and `/docs/ops-runbook`.",
            },
        ],
    },
    {
        version: "2.2.0",
        date: "2026-12-06",
        titleKo: "9개 비문서 협업 CRDT 도메인 확장 — Workflow · Feature Flags · OpenAPI 3.1 · Timeline · Diagram · Live Dashboard · Design · Issue Tracker · Schedule",
        titleEn: "9 Non-Document Collaborative CRDT Domains — Workflow · Feature Flags · OpenAPI 3.1 · Timeline · Diagram · Live Dashboard · Design · Issue Tracker · Schedule",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**개발·운영 3대 에디터 (`Workflow` · `Feature Flags` · `OpenAPI 3.1`)** — 위상 정렬·사이클 감지·Pipeline YAML 내보내기를 지원하는 `WorkflowStage`, 환경별 오버라이드와 결정론적 해시 버킷 시뮬레이터가 내장된 `FlagsStage`, 그리고 중복 라우트 검증 및 OpenAPI 3.1.0 JSON을 즉시 생성하는 `ApiSpecStage`를 출시했습니다.",
                en: "**3 Dev & Ops Collaborative Editors (`Workflow`, `Feature Flags`, `OpenAPI 3.1`)** — DAG pipelines with cycle linting & YAML export (`WorkflowStage`), deterministic hash-bucket flag evaluator with per-env overrides (`FlagsStage`), and OpenAPI 3.1.0 endpoint designer with auth/duplicate-route linting (`ApiSpecStage`).",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**미디어·아키텍처·분석 3대 에디터 (`Timeline` · `Diagram` · `Live Dashboard`)** — 멀티트랙 영상/자막 편집 및 SRT 내보내기(`TimelineStage`), SVG 다이어그램↔Mermaid 실시간 동기화(`DiagramStage`), 그리고 `sheet-q4-rev!B5` 등 라이브 시트 셀 바인딩 12컬럼 대시보드(`DashboardStage`)를 추가했습니다.",
                en: "**3 Media, Architecture & Analytics Editors (`Timeline`, `Diagram`, `Live Dashboard`)** — multi-track video/subtitle timeline with SRT export (`TimelineStage`), SVG-to-Mermaid architecture diagrams (`DiagramStage`), and 12-column dashboards bound to live Sheet cells (`DashboardStage`).",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**디자인·이슈·일정 3대 에디터 (`Design` · `Issue Tracker` · `Schedule`) + 6종 스타터 템플릿** — 프레임·레이어·CSS 토큰 캔버스(`DesignStage`), 5컬럼 스프린트 칸반(`IssueTrackerStage`), 간트·마일스톤·`.ics` 내보내기 일정표(`ScheduleStage`), 그리고 `/showcase` 6종 스타터 템플릿과 `⌘K` 빠른 이동을 통합했습니다.",
                en: "**3 Design, Issue & Schedule Editors (`Design`, `Issue Tracker`, `Schedule`) + 6 Starter Templates** — frames/layers/CSS tokens canvas (`DesignStage`), 5-column sprint Kanban (`IssueTrackerStage`), Gantt/milestone/ICS schedule (`ScheduleStage`), plus 6 new `/showcase` templates and `⌘K` quick navigation.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "**9개 도메인 통합 MCP·서버 영속화·Playwright E2E** — Stdio/HTTP MCP 전용 도구·`office://` 리소스·한국어/영어 Progressive Disclosure 라우팅, `DurableHubStore` 9종 스키마 정식 등록, SQLite Company Worktree PR 정책 검증, 그리고 9개 비문서 에디터 전체 Playwright E2E CI 파이프라인을 완성했습니다.",
                en: "**Full MCP Parity, Server Persistence & Playwright E2E** — dedicated Stdio/HTTP MCP tools, `office://` resources, EN/KO Progressive Disclosure discovery, all 9 CRDT schemas registered in `DurableHubStore`, SQLite Worktree PR policy enforcement, and full Playwright E2E coverage across all 9 editors.",
            },
        ],
    },
    {
        version: "2.1.0",
        date: "2026-12-02",
        titleKo: "Self-Hosting 프로덕션 백엔드 — 이메일·비밀번호 인증 · 서버 강제 RBAC · 초대 링크 · DB MCP 토큰 · Docker 1줄 배포",
        titleEn: "Production Self-Hosting Backend — Email/Password Auth · Server-Enforced RBAC · Invite Links · DB MCP Tokens · 1-Command Docker",
        changes: [
            {
                tag: "Infra",
                group: "infra",
                ko: "**Cloud-Ready 어댑터 구조 & SQLite 정규화 (`apps/server/src/adapters/`)** — `DatabaseAdapter`·`BlobStorageAdapter` 인터페이스로 비즈니스 로직을 분리하고, Node 24 내장 `node:sqlite`에 `users`·`auth_identities`·`sessions`·`workspace_members`·`invitations`·`agent_tokens`·`unit_acl` 정규화 테이블과 `LocalBlobStorageAdapter` 바이너리 에셋 스토리지를 구축했습니다.",
                en: "**Cloud-Ready Adapter Architecture & Normalized SQLite (`apps/server/src/adapters/`)** — clean `DatabaseAdapter` and `BlobStorageAdapter` ports with normalized `users`, `auth_identities`, `sessions`, `workspace_members`, `invitations`, `agent_tokens`, `unit_acl` tables and local binary asset storage.",
            },
            {
                tag: "Feat",
                group: "infra",
                ko: "**실제 계정 인증 (`scrypt` + `HttpOnly` 세션 쿠키) & 서버 강제 RBAC** — `/api/auth/*`(최초 관리자 설정 · 로그인 · 로그아웃), 초대 링크(`/api/w/:id/invitations`, `/api/invitations/:token/accept`), 워크스페이스 소속/역할(`owner/admin/editor/viewer`)·`restricted` 단위 ACL 서버 검증, 인증된 바이너리 에셋 업로드(`/api/w/:id/assets`)를 구현했습니다.",
                en: "**Real Account Auth (`scrypt` + `HttpOnly` Session Cookies) & Server-Enforced RBAC** — `/api/auth/*` first-run admin setup/login/logout, workspace invitation links, strict per-workspace membership & `restricted` unit ACL enforcement, and authenticated binary asset uploads.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "**DB 발급 AI 에이전트 스코프 토큰 (`bo_live_...`) & 웹 Auth 연동** — `WorkspaceSettingsModal`에서 워크스페이스 한정 MCP 토큰 발급(1회 원문 표시 + Claude/Codex 설정 복사) 및 즉시 폐기, 웹 `AuthModal` 최초 관리자 설정/로그인/초대 수락 연동, 그리고 `docker compose up -d` 1줄 셀프호스팅 및 `/docs/self-hosting` 문서를 출시했습니다.",
                en: "**DB-Issued Scoped AI Agent MCP Tokens (`bo_live_...`), Web `AuthModal` & 1-Command Docker** — issue/revoke tenant-scoped MCP tokens directly in `WorkspaceSettingsModal` (enforcing Worktree PR & Restricted policies), full `AuthModal` first-run/login/invite flow, `docker compose up -d` self-hosting, and `/docs/self-hosting` guide.",
            },
        ],
    },
    {
        version: "2.0.0",
        date: "2026-12-02",
        titleKo: "3단 워크스페이스 아키텍처 (개인 · 팀 · 회사) — 부서 격리 · 기밀 등급 · AI 거버넌스 · 감사 로그 · MCP 정책 강제",
        titleEn: "3-Tier Workspace Architecture (Personal · Team · Company) — Teamspaces · Unit Classification · AI Governance · Audit Logs · MCP Policy Enforcement",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**3종 격리 멀티 워크스페이스 & 상단 Switcher** — 브라우저와 서버 모두에서 **개인용(`personal`) · 팀용(`team`) · 회사용(`company`)** 워크스페이스를 완전히 격리해 운영합니다. 좌측 상단 컴팩트 Switcher에서 1클릭 전환과 **새 워크스페이스 생성 마법사**(티어별 스타터 팩 자동 구성)를 제공합니다.",
                en: "**3-Tier Isolated Multi-Workspace Runtime & Topbar Switcher** — run isolated **Personal**, **Team**, and **Company** workspaces in both browser local mode and SQLite server mode, with a single-line topbar Switcher and a 3-tier Create Workspace Wizard.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**티어 적응형 UI & 거버넌스 설정 콘솔** — 개인용에서는 멤버·승인·공유 UI를 숨겨 마찰 제로 환경을 제공하고, 팀/회사용에서는 `WorkspaceSettingsModal`(일반·부서·멤버 & AI 스코프·거버넌스 정책·감사 로그 CSV), 파일 매니저 부서 필터·기밀 등급(`Internal`/`Confidential`/`Restricted`), 외부 공유 차단, 그리고 **Spec Studio 전사 `ORG` Constitution 자동 상속**을 지원합니다.",
                en: "**Tier-Adaptive UX & Governance Console** — friction-free Personal UI, Team/Company `WorkspaceSettingsModal` (General, Teamspaces, Members & Scoped AI Agents, Governance toggles & Org Constitution, Audit Log CSV), File Manager Teamspace filters & Confidentiality badges, external share blocking, and automatic `ORG` Constitution inheritance in Spec Studio.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "**서버 SQLite 영속화 & MCP 정책 실시간 강제** — `workspaces(tier, profile_json)` 및 `audit_logs` SQLite 무손실 마이그레이션, `GET/POST/PATCH /api/workspaces`·`GET /api/w/:id/audit` API, 그리고 회사용 워크스페이스에서 직접 AI 쓰기 차단(`-32004 POLICY_WORKTREE_REQUIRED`) 및 `Restricted` 기밀 문서 접근 차단(`-32005 POLICY_RESTRICTED_UNIT`)을 MCP 레벨에서 강제합니다.",
                en: "**SQLite Tenant Persistence & Live MCP Policy Enforcement** — lossless SQLite migrations for `tier`/`profile_json`/`audit_logs`, `GET/POST/PATCH /api/workspaces` & `GET /api/w/:id/audit`, and real MCP enforcement blocking direct writes (`-32004 POLICY_WORKTREE_REQUIRED`) and restricted units (`-32005 POLICY_RESTRICTED_UNIT`).",
            },
        ],
    },
    {
        version: "1.9.0",
        date: "2026-12-02",
        titleKo: "8대 에디터 전면 Design System v1 통일 · 다크 모드 · 분할 화면 반응형 · /docs/design-system 라이브 가이드",
        titleEn: "All 8 Editors Unified on Design System v1 · Dark Mode · Split-Screen Auto-Collapse · Live /docs/design-system Guide",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**8대 에디터 & 공용 모달 3종 디자인 시스템 전면 이식** — `SlideStage` 하단 플로팅 독 19개 버튼 → 8개 핵심 컨트롤(`삽입 ▾`·`디자인 ▾`·`내보내기 ▾` 상향 팝오버 + 단일 `▶ 발표` CTA) 다이어트, `BoardStage`·`DocStage`·`SheetStage` 구형 웜/인디고 컬러 완전 제거, `FormStage`·`DatabaseStage` `<SegmentedControl>` 통일 및 `NotebookStage`·`WorkspaceFilesModal`·`WorktreeReviewModal`·`MultiAgentPopover`·`⌘K` 토큰화 완료.",
                en: "**Full Design System Adoption Across All 8 Editors & 3 Modals** — slimmed `SlideStage` floating dock from 19 buttons to 8 calm controls with upward popovers (`Insert ▾`, `Design ▾`, `Export ▾`), eliminated legacy warm/indigo colors in `BoardStage`/`DocStage`/`SheetStage`, standardized `<SegmentedControl>` in `FormStage`/`DatabaseStage`, and tokenized `NotebookStage`, all 3 shared modals, and `⌘K`.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**기본 시드 콘텐츠(`slide-exec` · `board-strategy`) 스위스 미니멀 개편** — 처음 진입하는 임원 보고 덱(`slide-exec`)과 전략 마인드맵(`board-strategy`)을 좌측 정렬 타이포·실시간 시트 KPI 카드·절제된 모노크롬/헤어라인 팔레트로 전면 정돈했습니다.",
                en: "**Swiss-Minimal Default Seeds (`slide-exec` & `board-strategy`)** — upgraded the default Executive Deck and Strategy Mindmap to crisp left-aligned typography, live Sheet KPI cards, and restrained monochrome/hairline accents.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**다크 모드(`Light / Dark`) & 분할 화면(`768~1024px`) 자동 접기** — Zinc 950 다크 토큰(`[data-theme=\"dark\"]`)과 탑바 `⋯` 메뉴·`⌘K` 테마 전환(WYSIWYG A4/슬라이드 캔버스 유지), 좁은 분할 화면에서 `SpecStage`·`DocStage`·`NotebookStage`·`SlideStage` 사이드 레일 자동 접기 지원.",
                en: "**Dark Mode (`Light / Dark`) & Split-Screen Auto-Collapse** — Zinc 950 dark theme tokens (`[data-theme=\"dark\"]`) toggleable from `⋯` and `⌘K` (keeping A4 & 16:9 canvases true WYSIWYG paper), plus automatic side-rail collapsing on narrow viewports (`< 960px`).",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "**공식 디자인 시스템 문서 (`/docs/design-system`)** — 라이브 라이트/다크 전환 샌드박스, 클릭 복사 토큰 스와치, 9종 프리미티브 및 42px 툴바 표본을 문서 사이트에 내장했습니다.",
                en: "**Official Design System Documentation (`/docs/design-system`)** — interactive Light/Dark sandbox, click-to-copy `--ds-*` token swatches, 9-primitive catalog, and a live 42px toolbar specimen.",
            },
        ],
    },
    {
        version: "1.8.1",
        date: "2026-12-02",
        titleKo: "BaroCSS Office Design System v1 — 공용 UI 프리미티브 · 탑바 다이어트 · Spec Studio 크롬 & 슬라이드 타이포 전면 통일",
        titleEn: "BaroCSS Office Design System v1 — Shared UI Primitives · Topbar Diet · Unified Spec Studio Chrome & Executive Slide Typography",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**BaroCSS Office Design System v1 (`apps/web/src/ui/`)** — 단일 Neutral Zinc 토큰(`tokens.css`), 공용 프리미티브 9종(`Button`·`IconButton`·`Badge`·`SegmentedControl`·`Toolbar`·`DropdownMenu`·`Select`·`Input`), 8개 앱 공통 쉘 통일 레이어(`shell-unify.css`) 구축으로 반경·높이·여백·색상 체계를 단일화했습니다.",
                en: "**BaroCSS Office Design System v1 (`apps/web/src/ui/`)** — unified Zinc token scale (`tokens.css`), 9 reusable UI primitives (`Button`, `IconButton`, `Badge`, `SegmentedControl`, `Toolbar`, `DropdownMenu`, `Select`, `Input`), and cross-app shell unification (`shell-unify.css`).",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**글로벌 탑바 & Spec Studio 툴바 다이어트** — 13개 요소가 겹치던 상단 바를 핵심 5~6개(`앱 전환·제목 말줄임·파일·기획서·에이전트·공유·⌘K·⋯ 오버플로우 메뉴`)로 정리해 `1024px` 좁은 화면에서도 줄바꿈을 원천 차단했고, Spec Studio 툴바 12개 버튼을 `생성·동기화 ▾` + 단일 Primary `Agent SDD` + 무테두리 인라인 속성 바로 정돈했습니다.",
                en: "**Global Topbar & Spec Studio Toolbar Diet** — distilled 13 crowded header pills into 5–6 single-line controls plus a `⋯` workspace menu (zero text wrapping down to `1024px`), and streamlined Spec Studio's 12 toolbar buttons into `Generate & Sync ▾`, a single primary `Agent SDD` CTA, and a borderless inline properties strip.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**`Spec → Deck` 경영진 슬라이드 타이포 & 캔버스 개편** — 중앙 정렬된 컬러 박스 대신 좌측 정렬(`word-break: keep-all`) 텍스트 박스·모노크롬 Zinc 카드·4px 상단 포인트 바로 재설계하고, `SlideStage` 캔버스/썸네일/하단 플로팅 독 반응형을 통일했습니다.",
                en: "**Executive `Spec → Deck` Slide Layout & `SlideStage` Polish** — replaced centered pastel shape walls with left-aligned executive typography (`word-break: keep-all`), monochrome Zinc structural cards, crisp active thumbnail rings, and responsive floating dock scrolling.",
            },
        ],
    },
    {
        version: "1.8.0",
        date: "2026-12-02",
        titleKo: "Spec Studio Pro — 프로젝트 Constitution · 모호성 해소 큐 · UX Spec & Flow→Board · 양방향 6-App Backlinks · AI Agent SDD 루프",
        titleEn: "Spec Studio Pro — Project Constitution · Clarification Queue · UX Spec & Flow→Board · Bidirectional 6-App Backlinks · AI Agent SDD Loop",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**프로젝트 Constitution & 프로젝트 홈 대시보드** — 프로젝트별 불변 원칙(`constitution`)·비목표(`nonGoals`)를 CRDT로 관리하고, 좌측 `프로젝트 홈`에서 전체 기획서 Readiness·`REQ` 완료율·연결된 6대 앱 자산을 한눈에 조망합니다.",
                en: "**Project Constitution & Project Overview Hub** — CRDT-backed project guardrails (`constitution`) and `nonGoals`, plus a Project Overview dashboard aggregating all project Specs, Readiness Scores, `REQ` completion rates, and linked 6-app assets.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**모호성 Linter & 인터랙티브 Clarification Queue (`Given/When/Then`)** — `빠르게`·`적절히`·`추후`·`TBD` 등 모호한 표현(`SPEC_AMBIGUOUS_LANGUAGE`)을 자동 탐지하고, 우측 `모호성 해소` 큐에서 답변을 입력하면 본문/AC에 즉시 반영되어 Readiness 점수가 실시간 상승합니다. `REQ-xxx`에 `Given / When / Then` 인수 조건 도우미도 추가되었습니다.",
                en: "**Ambiguity Linter & Interactive Clarification Queue (`Given/When/Then`)** — automatically flags vague terms (`SPEC_AMBIGUOUS_LANGUAGE`) and generates prioritized clarification questions that write concrete answers back into the Spec CRDT while raising Readiness Score live, alongside a `Given / When / Then` AC builder on every requirement.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**5번째 공식 템플릿 `UX Spec` + `Flow → Board` 자동 합성 & 리뷰 모드(`?mode=review`)** — IA·유저 플로우·화면 상태(`Default/Empty/Loading/Error`)·접근성 규격을 갖춘 `UX Spec` 템플릿과, 1클릭 `Flow → Board` 순서도 생성+SVG 임베드, 이해관계자 전용 `?mode=review` 읽기·승인 모드를 제공합니다.",
                en: "**5th Official Template `UX Spec`, 1-Click `Flow → Board` Synthesis & `?mode=review` Sign-off Mode** — dedicated `ux_spec` blueprint (IA, User Flows, Screen States, Interactions, Accessibility), 1-click flowchart generation into Boards with live SVG embed, and a clean executive `?mode=review` view with direct Sign-off actions.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**전 앱 양방향 `🔗 기획서 (N)` Backlinks 배지** — Sheets·Database·Notebook·Slides·Boards·Forms·Docs 어느 앱을 열더라도 해당 문서를 참조 중인 기획서 목록을 상단 바 배지에서 바로 확인하고 1클릭으로 Spec Studio로 왕복합니다.",
                en: "**Bidirectional `🔗 Specs (N)` Backlinks Across All Apps** — every Sheet, Database, Notebook, Slide, Board, Form, or Doc referenced by a Spec shows a monochrome top-bar Backlinks pill with 1-click jump straight back to the owning Spec.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "**AI Coding Agent SDD 번들 · MCP 3종 & `SKILL.md` v1.8.0** — `Agent SDD` 프롬프트 원클릭 복사, `spec_clarify`/`spec_generate_flow_board`/`spec_agent_bundle` MCP 도구(Stdio & HTTP 패리티), `office://project/<projectId>/bundle` 리소스 및 8개 앱 통합 `SKILL.md` v1.8.0 출시.",
                en: "**AI Coding Agent SDD Bundle, 3 New MCP Tools & `SKILL.md` v1.8.0** — 1-click `Agent SDD` prompt bundle copy, `spec_clarify`/`spec_generate_flow_board`/`spec_agent_bundle` across Stdio & HTTP MCP, `office://project/<projectId>/bundle` resource, and refreshed 8-app `SKILL.md` v1.8.0.",
            },
        ],
    },
    {
        version: "1.7.0",
        date: "2026-12-02",
        titleKo: "제8 앱 Spec Studio(프로젝트 기획서 허브) · 7대 에디터 전면 파워유저 업그레이드",
        titleEn: "8th App Spec Studio (Project Planning Hub) · All 7 Editors Power-User Upgrade",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**8th App: Spec Studio (`OFFICE_SPEC_SCHEMA`, `/spec/:id`)** — 프로젝트별 표준 기획서(PRD · Tech RFC · 사업 기획서 · 출시 계획서), `REQ-xxx` 요구사항+AC 체크리스트, `DEC-xx` 의사결정(ADR), 역할별 `Sign-off`(리비전 Stale 감지), **6대 앱(Sheets/DB/Notebook/Slides/Boards/Forms) 실시간 라이브 임베드**, 결정론적 **Readiness Linter(0~100%)**, `REQ→DB` 양방향 동기화 및 `Spec→Exec Deck` 1클릭 생성.",
                en: "**8th App: Spec Studio (`OFFICE_SPEC_SCHEMA`, `/spec/:id`)** — project-scoped standardized specs (PRD, Tech RFC, Proposal, GTM), `REQ-xxx` + AC checklists, `DEC-xx` ADRs, revision-aware Sign-offs, **live 6-app embeds**, deterministic **0–100% Readiness Linter**, bidirectional `REQ→DB` sync & 1-click `Spec→Deck` synthesis.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**Notebook & Database Pro v2** — Notebook 인터랙티브 파라미터 위젯(Slider/Select/Text → SQL `{{param}}`·JS `params` 실시간 반응) + DAG 하위 셀 자동 연쇄 실행 + 코드 접기; Database **5번째 Gallery 카드 뷰** + 자동 타입 추론 **CSV 가져오기** + 테이블 `Group By` + 컬럼 너비 드래그 리사이즈.",
                en: "**Notebook & Database Pro v2** — Notebook interactive parameter controls (`{{param}}` / `params`) with live App Mode reactivity, DAG downstream auto-run & code folding; Database **5th Gallery view**, smart type-inferring **CSV Import**, Table Group-By & column width drag-resize.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**Sheets · Docs · Boards · Forms · Slides 전면 업그레이드** — Sheets **68개 함수 100% 패리티 수식 자동완성 팝업** + 서식 복사 붓(`Format Painter`); Docs 블록 드래그 핸들(`⋮⋮`)·집중 모드·A4 머리글/바닥글·`⌘V` 이미지 붙여넣기; Boards 워크숍 타이머·스티키 도트 투표·색상 자동 클러스터·`⌘F` 검색; Forms 멀티 페이지 스텝 폼·4종 템플릿·필드 드래그·URL 사전 입력; Slides 썸네일 드래그 재정렬·레이어 패널·마스터 바닥글/번호.",
                en: "**All 5 Core Editors Pro v2** — Sheets 68-function formula autocomplete & Format Painter; Docs block drag handles, Focus Mode, A4 header/footer & clipboard image paste; Boards workshop timer, dot voting, color auto-clustering & `⌘F` search; Forms multi-page stepper, 4 templates, field DnD & URL pre-fill; Slides thumbnail drag-reorder, Layers panel & master footer/numbers.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "**Spec-Driven Development MCP 도구 10종 + 리소스** — `project_list`/`project_create`/`spec_get`/`spec_create_from_template`/`spec_upsert_requirement`/`spec_link_artifact`/`spec_lint`/`spec_signoff`/`spec_sync_to_database`/`spec_generate_deck` 및 `office://spec/<id>` 리소스 지원(총 **63+개 도구**를 5-Tool Compact 모드로 즉시 탐색).",
                en: "**Spec-Driven Development MCP Tools (10 tools + resources)** — `project_*` & `spec_*` across Stdio and durable HTTP `/api/mcp` plus `office://spec/<id>` resources (**63+ discoverable capabilities** in 5-Tool Compact Mode).",
            },
        ],
    },
    {
        version: "1.6.0",
        date: "2026-12-02",
        titleKo: "7대 앱 프로 인터랙션 · SQL JOIN/대시보드 앱 모드 · 자동화 엔진 · SQLite 멀티 워크스페이스 서버",
        titleEn: "7 Apps Pro Interactions · SQL JOIN & App Mode · Workspace Automations · Zero-Dep SQLite Multi-Workspace Server",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**Database Pro & Form→DB 직접 적재** — 칸반 카드 드래그 앤 드롭, 타임라인 바 포인터 드래그/기간 리사이즈, 표 하단 요약행(`합계`/`평균`/`완료율`), 시각적 필터 빌더·CRDT 커스텀 저장 뷰, `Relation`/`Rollup` 컬럼, 그리고 Forms 응답을 Database 칸반 레코드로 직접 적재하는 연동 추가.",
                en: "**Database Pro & Form→DB Routing** — Kanban drag-and-drop, Timeline bar drag/resize, Table summary footer (`sum`/`avg`/`done%`), visual filter builder + CRDT saved views, `Relation`/`Rollup` columns, and direct Form-to-Database record intake.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**Notebook Pro** — 2단 스튜디오 UI(데이터 소스 컬럼 탐색기 + 줄번호 거터 + SQL/JS 경량 구문 하이라이팅), **SQL `INNER JOIN` / `LEFT JOIN`** 교차 테이블 쿼리, **대시보드 앱 모드(`?mode=app`)**, 도넛/파이 차트, 결과 표→Sheet 저장 및 차트→Slide 원클릭 삽입.",
                en: "**Notebook Pro** — 2-pane Studio UI (schema explorer, line-number gutter & SQL/JS syntax highlighting), **SQL `INNER/LEFT JOIN`** across Sheets & Databases, **Dashboard App Mode (`?mode=app`)**, Donut/Pie charts, and 1-click Export to Sheet / Send to Slide.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "**자동화 엔진(`office.automations`) · HTTP MCP 패리티 · Worktree PR 리뷰 인박스** — 이벤트 트리거(`form.submitted`/`db.record_updated`/`sheet.cell_changed`) 기반 멀티 액션 자동화, `automation_*` 도구 3종 + 원격 HTTP `/api/mcp`의 `db_*`/`notebook_*` 7종 패리티, 2단 Before/After Diff 리뷰 모달 추가.",
                en: "**Automations Engine, HTTP MCP Parity & Worktree PR Review Inbox** — declarative event triggers & actions (`office.automations`), `automation_*` MCP tools, full HTTP `/api/mcp` parity for `db_*`/`notebook_*`, and a 2-pane GitHub-PR-style Worktree Review Inbox modal.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**기존 5대 에디터 프로 업그레이드** — Docs `{{` 라이브 바인딩 자동완성 피커·2단 컬럼 UI, Sheets `틀 고정`(1행/A열)·조건부 서식 팝오버·하단 멀티 시트 탭 바, Slides 4종 레이아웃 프리셋·정렬/균등 분배 툴바, Boards 섹션 프레임 발표 투어·Mermaid 텍스트→자동 다이어그램 생성.",
                en: "**5 Core Editors Upgrade** — Docs `{{` live binding autocomplete & 2-column blocks; Sheets Freeze Panes, conditional formatting popover & bottom multi-sheet tabs; Slides 4 layout presets & align/distribute toolbar; Boards Frame Presentation Tour & Mermaid-to-Diagram generator.",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "**제로 의존성 SQLite 멀티 워크스페이스 서버 (`--storage sqlite`)** — Node 24 내장 `node:sqlite` 영속 저장소(`office.sqlite`)와 격리된 멀티 테넌트 API(`/api/workspaces`, `/api/w/:workspaceId/*`) 추가.",
                en: "**Zero-Dependency SQLite Multi-Workspace Server (`--storage sqlite`)** — Node 24 built-in `node:sqlite` persistence (`office.sqlite`) and isolated multi-tenant workspace APIs (`/api/workspaces`, `/api/w/:workspaceId/*`).",
            },
        ],
    },
    {
        version: "1.5.0",
        date: "2026-12-02",
        titleKo: "7대 오피스 앱 완성 — 6th App 관계형 Database · 7th App 실행형 SQL/JS Notebook · Phase 0 서버/SVG 고도화",
        titleEn: "7 Integrated Office Apps — 6th App Relational Database · 7th App Executable SQL/JS Notebook · Phase 0 Hardening",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "**6th App: 관계형 Database (`OFFICE_DATABASE_SCHEMA`, `/database/:id`)** — 9종 타입 컬럼(`text`/`number`/`select`/`multi_select`/`date`/`checkbox`/`person`/`url`/`rating`), **4대 뷰(Table · Kanban · Timeline · Calendar)**, 레코드 상세 드로어, 검색·필터·정렬 및 CSV 내보내기, `office.db(id)` Facade 및 `db_*` MCP 도구 4종 출시.",
                en: "**6th App: Relational Database (`OFFICE_DATABASE_SCHEMA`, `/database/:id`)** — 9 typed column types, **4 native views (Table · Kanban · Timeline · Calendar)**, record detail drawer, query/sort/CSV export, `office.db(id)` Facade, and 4 `db_*` MCP tools.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**7th App: 실행형 Notebook (`OFFICE_NOTEBOOK_SCHEMA`, `/notebook/:id`)** — 제로 의존성 **SQL-over-Sheets/Database** 엔진 + 샌드박스 **JavaScript** 계산 셀 + Markdown 셀, KPI 스칼라/표/SVG 차트 출력, **`{{nb-id!cellName}}` 크로스유닛 라이브 바인딩** 및 `notebook_*` MCP 도구 3종 출시.",
                en: "**7th App: Executable Notebook (`OFFICE_NOTEBOOK_SCHEMA`, `/notebook/:id`)** — zero-dependency **SQL-over-Sheets/Database** + sandboxed **JavaScript** + Markdown cells, KPI/Table/SVG chart outputs, live **`{{nb-id!cellName}}` cross-unit bindings**, and 3 `notebook_*` MCP tools.",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "**Phase 0 구조 정합성 강화** — 서버 `SCHEMA_BY_VERSION`에 `Form`/`Database`/`Notebook` 스키마 정식 등록, 원자적 `POST /api/forms/:id/submit`, HTTP MCP `collab_*`·`form_*`·`sheet_set_validation` 패리티 완성, Worktree 7유닛 전체 지원, Board 무한 캔버스 Lint 오탐 제거, Headless SVG Slide `chart`/`table`·Doc `embed`/`columns` 렌더링 추가.",
                en: "**Phase 0 Structural Hardening** — registered `Form`/`Database`/`Notebook` schemas on server, atomic `POST /api/forms/:id/submit`, full HTTP MCP `collab_*`/`form_*`/`sheet_set_validation` parity, 7-unit Worktree support, Board infinite-canvas lint bypass, and headless SVG rendering for Slide `chart`/`table` & Doc `embed`/`columns`.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "5-Tool Compact MCP (`--toolset compact`)가 이제 **50+개 내장 도구(`db_*` + `notebook_*` 포함)**를 `office_discover_tools` 한/영 검색으로 즉시 탐색·호출하며, `⌘O` 파일 매니저 및 Playwright E2E가 7대 에디터 전체를 검증합니다.",
                en: "5-Tool Compact MCP (`--toolset compact`) now discovers and invokes **50+ built-in capabilities** (including `db_*` & `notebook_*`) via EN/KO search, backed by Playwright E2E coverage across all 7 editors.",
            },
        ],
    },
    {
        version: "1.4.0",
        date: "2026-12-02",
        titleKo: "Schema v1.4 코어 업그레이드 · Forms Pro · Slides 라이브 시트 차트 · Docs/Sheets 고도화",
        titleEn: "Schema v1.4 Core Upgrade · Forms Pro · Live Slide Charts · Docs & Sheets Pro",
        changes: [
            {
                tag: "Infra",
                group: "infra",
                ko: "`OFFICE_FORM_SCHEMA` 정식 CRDT 스키마화(`form-header` + `form-field` 필드 단위 동시 편집), `Doc` 인라인 `binding`/`commentId`/`columns`/`embed[sheet]`, `Sheet` 확장 서식+AI 출처(`updatedBy`/`provenance`), 그리고 선언적 `migrateWorkspaceSnapshot()` 자동 마이그레이션 추가.",
                en: "Promoted `OFFICE_FORM_SCHEMA` to a native field-level CRDT schema, added Doc `binding`/`commentId`/`columns`/`embed[sheet]`, Sheet `underline`/`strike`/`valign`/`hyperlink`/`updatedBy`/`provenance`, and declarative `migrateWorkspaceSnapshot()`.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**Forms Pro** — 조건부 질문 분기(`equals`/`lte`/`gte`/`contains`), 정규식 검증(`pattern`), 응답자 전용 링크(`/form/:id?mode=fill`), 별점·선택지 분포 막대 차트, UTF-8 CSV 내보내기.",
                en: "**Forms Pro** — conditional question branching (`equals`/`lte`/`gte`/`contains`), regex `pattern` validation, standalone respondent fill mode (`?mode=fill`), rating/choice bar charts, and CSV export.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**Slides 라이브 시트 차트 연동** — 차트에 `sourceUnitId`·`sourceRange`(`A2:B4`)를 연결하면 시트 수식 값이 바뀔 때 `syncBindings()` 한 번으로 막대·선·도넛 차트가 자동 갱신.",
                en: "**Slides Live Sheet Charts** — bind any slide chart to `sourceUnitId` + `sourceRange` (`A2:B4`) so bar, line, and pie series stay synchronized with evaluated Sheet formulas.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**Docs & Sheets 고도화** — Docs 텍스트 선택 시 CRDT `commentId` 마크 앵커링·`@agent` 핸드오프 칩·라이브 시트 표 임베드, Sheets 밑줄·취소선·수직정렬·하이퍼링크·AI 출처(`🤖 actor`) 코너 마커 및 수식 바 배지 추가.",
                en: "**Docs & Sheets Pro** — CRDT `commentId` inline comment anchoring, `@agent` handoff chips, and live Sheet table embeds in Docs; underline, strikethrough, valign, hyperlinks, and AI provenance badges (`🤖 actor`) in Sheets.",
            },
        ],
    },
    {
        version: "1.3.1",
        date: "2026-12-01",
        titleKo: "Progressive Disclosure MCP (5-Tool Compact) · /api/collab SSE · Sheets 잠금 오버레이",
        titleEn: "Progressive Disclosure MCP (5-Tool Compact) · /api/collab SSE · Live Sheets Lease Overlays",
        changes: [
            {
                tag: "MCP",
                group: "mcp",
                ko: "`office_discover_tools`(한/영 키워드·카테고리·플러그인 검색) + `office_invoke` 추가. 기본 `--toolset compact` 모드에서 `tools/list`를 **43개 → 5개 핵심 도구**로 축소해 초기 프롬프트 토큰을 ~88% 절감.",
                en: "Added `office_discover_tools` (EN/KO keyword, category & plugin search) and `office_invoke`. Default `--toolset compact` shrinks `tools/list` from **43 → 5 core tools** (~88% fewer prompt tokens).",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "`--toolset compact | full | sheets,collab` 프로파일을 Stdio CLI, `setup` 생성기, 그리고 HTTP `/api/mcp?toolset=...`에 통합 지원해 멀티 에이전트 역할별 도메인 슬라이싱 지원.",
                en: "Unified `--toolset compact | full | sheets,collab` across Stdio CLI, `setup` config generator, and HTTP `/api/mcp?toolset=...` for role-scoped multi-agent workers.",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "멀티 프로세스 영속 협업 엔드포인트(`/api/collab/stream` SSE, `/api/collab/leases/claim` `409 Conflict`, `/api/collab/comments`)와 `collab-state.json` 저장소 추가.",
                en: "Added durable multi-process `/api/collab/*` endpoints (`/api/collab/stream` SSE, `/api/collab/leases/claim` with `409 Conflict`, `/api/collab/comments`) persisted to `collab-state.json`.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "Sheets Canvas 2D 위에 활성 에이전트 영역 잠금(`range:B2:B5`)을 점선 프레임과 배지로 실시간 렌더링하고, `/docs/ai/multi-agent`에 인터랙티브 멀티 에이전트 샌드박스 위젯 추가.",
                en: "Rendered live agent region leases (`range:B2:B5`) directly onto the Sheets Canvas 2D grid and embedded an interactive Multi-Agent Sandbox widget on `/docs/ai/multi-agent`.",
            },
        ],
    },
    {
        version: "1.3.0",
        date: "2026-12-01",
        titleKo: "멀티 에이전트 동시 편집 — 영역 잠금(Leases) · @핸드오프 · 에이전트별 롤백",
        titleEn: "Multi-Agent Collaborative Editing — Leases · @Handoffs · Selective Rollback",
        changes: [
            {
                tag: "Feat",
                group: "mcp",
                ko: "`office.collab` (`MultiAgentCoordinator`) 출시 — 2D 셀 범위·블록 겹침을 차단하는 TTL **영역 잠금(Leases)**, `@agent` 핸드오프 코멘트 스레드, 에이전트 단위 **선택적 롤백(`rollbackEdit`)** 지원.",
                en: "Shipped `office.collab` (`MultiAgentCoordinator`) with 2D range/block **Region Leases**, `@agent` handoff threads, and per-agent **Selective Rollback (`rollbackEdit`)**.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "멀티 에이전트 전용 MCP 도구 7종(`collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_list_comments`, `collab_resolve_comment`, `collab_audit_log`) 추가로 **43 MCP Tools** 지원.",
                en: "Added 7 multi-agent MCP tools (`collab_claim_lease`, `collab_release_lease`, `collab_list_leases`, `collab_add_comment`, `collab_list_comments`, `collab_resolve_comment`, `collab_audit_log`), reaching **43 MCP Tools**.",
            },
            {
                tag: "Perf",
                group: "infra",
                ko: "`OfficeWorktree` 시트 3-Way 충돌 검사를 **셀 단위**로 고도화해 서로 다른 셀을 편집한 병렬 에이전트 Worktree가 거짓 충돌 없이 자동 병합.",
                en: "Upgraded `OfficeWorktree` Sheet 3-way conflict checks to **cell granularity**, letting parallel agents editing disjoint cells auto-merge cleanly.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "에디터 상단 **에이전트** 팝오버, 실시간 활성 잠금 플로팅 배지, `⌘K` 및 `/playground` **3-에이전트 동시 편집 라이브 데모** 추가.",
                en: "Added topbar **Agents** popover, floating live lease badges, and a 1-click **3-Agent Collaborative Editing Demo** in `⌘K` and `/playground`.",
            },
        ],
    },
    {
        version: "1.2.0",
        date: "2026-12-01",
        titleKo: "5번째 앱 Forms · 워크스페이스 파일 매니저(⌘O) · 문서 100% 영문(EN)",
        titleEn: "5th App Forms · Workspace File Manager (⌘O) · Full EN Docs",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "5번째 오피스 앱 **Forms (`/form/:id`)** 출시 — 7종 입력 필드 빌더, 실시간 응답 제출 시 연결된 `SheetUnit` 자동 행 추가, 응답 통계 요약 및 교차 바인딩 자동 갱신.",
                en: "Launched 5th app **Forms (`/form/:id`)** — 7-field builder, live submissions appended straight into linked `SheetUnit`, response analytics, and automatic binding refresh.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "**워크스페이스 파일 매니저 (`⌘O`)** 추가 — 5대 앱 파일 생성·이름 변경·복제·삭제·검색을 모든 에디터에서 즉시 실행.",
                en: "Added **Workspace File Manager (`⌘O`)** to create, rename, duplicate, search, and delete files across all 5 apps.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "Forms 전용 MCP 도구 3종(`form_get`, `form_configure`, `form_submit_response`) 추가로 총 **36 MCP Tools** 지원.",
                en: "Added 3 Forms MCP tools (`form_get`, `form_configure`, `form_submit_response`), expanding the MCP surface to **36 tools**.",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "문서 사이트 14개 페이지(아키텍처 SVG, 인터랙티브 위젯, `⌘K` 검색)와 템플릿·변경 이력의 **100% 한국어/영어(KO/EN)** 전환 완성.",
                en: "Completed **100% KO / EN localization** across all 14 Docs pages (SVG diagrams, interactive widgets, `⌘K` search), Templates, and Changelog.",
            },
        ],
    },
    {
        version: "1.1.0",
        date: "2026-12-01",
        titleKo: "Sheets 1,000×52 가상 스크롤 · KO/EN 전환 · Docker 자가 호스팅",
        titleEn: "Sheets 1,000×52 Virtual Scroll · KO/EN Toggle · Docker Self-Host",
        changes: [
            {
                tag: "Perf",
                group: "editor",
                ko: "Sheets 캔버스를 `1,000 × 52 (A..AZ)` 뷰포트 가상 스크롤로 재설계 (`O(log N)` 이진 탐색 히트 테스트, 스티키 헤더, 틀 고정).",
                en: "Rebuilt Sheets canvas with `1,000 × 52 (A..AZ)` viewport virtualization (`O(log N)` binary-search hit testing, sticky headers, freeze panes).",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "전역 `KO / EN` 언어 전환 (`localStorage` 및 `?lang=en|ko` 지원) 및 `⌘K` 500행 대용량 데모 데이터 추가.",
                en: "Added global `KO / EN` switcher (`localStorage` + `?lang=en|ko`) and a 500-row virtual-scroll `⌘K` demo dataset.",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "`Dockerfile`, `docker-compose.yml`, `STATIC_DIR` SPA 정적 서빙, 그리고 Push/PR 자동 검증 `.github/workflows/ci.yml` 추가.",
                en: "Added single-container `Dockerfile`, `docker-compose.yml`, `STATIC_DIR` SPA serving, and `.github/workflows/ci.yml`.",
            },
        ],
    },
    {
        version: "1.0.0",
        date: "2026-12-01",
        titleKo: "1.0 GA — 서버 실시간 Presence · PPTX 가져오기 · ⌘K AI 명령 팔레트",
        titleEn: "1.0 GA — Server Presence · Native PPTX Import · ⌘K AI Palette",
        changes: [
            {
                tag: "Feat",
                group: "infra",
                ko: "`/api/presence/:unitId` (GET/POST/SSE) 서버 엔드포인트와 상단 **공유** 팝오버(표시 이름 변경, 링크 복사, 새 탭 동시 편집) 출시.",
                en: "Shipped `/api/presence/:unitId` (GET/POST/SSE) with a topbar **Share** popover for display names, link sharing, and live peer presence.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "네이티브 OpenXML PPTX 가져오기(`pptxBytesToSlideNodes`, `SlideFacade.importPptxBytes`)로 DOCX·XLSX·PPTX 3대 포맷 양방향 완성.",
                en: "Completed native OpenXML PPTX import (`pptxBytesToSlideNodes`, `SlideFacade.importPptxBytes`) for full DOCX · XLSX · PPTX round-trip.",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "`⌘K` 통합 AI 명령 팔레트 — 컨텍스트 요약 콜아웃, 데이터 막대, 테마 적용, 마인드맵 정렬, Context Pack 및 MCP 설정 1클릭 복사.",
                en: "Added context-aware `⌘K` AI actions across all editors plus 1-click Context Pack and Claude/Codex MCP setup copy.",
            },
        ],
    },
    {
        version: "0.9.0",
        date: "2026-12-01",
        titleKo: "Docs 마크다운 입력 규칙 · [[ 위키 자동완성 · Slides 발표자 콘솔",
        titleEn: "Docs Markdown Rules · [[ Wikilink Autocomplete · Presenter Console",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "Docs 마크다운 즉시 변환(`#`, `##`, `-`, `1.`, `[]`, `>`, `` ``` ``, `---`) 및 실시간 `[[` 위키링크 자동완성·인라인 칩 구현.",
                en: "Added instant Markdown input rules and real-time `[[` wikilink autocomplete with clickable inline chips in Docs.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "Slides 분할 발표자 콘솔(`P` 키: 다음 슬라이드 미리보기, 경과 타이머, `A-`/`A+` 발표자 노트) 및 4종 테마·2× PNG·PDF 인쇄 지원.",
                en: "Added split-screen Presenter Console (`P` key), 4 one-click deck themes, 2× PNG export, and PDF print.",
            },
        ],
    },
    {
        version: "0.8.0",
        date: "2026-12-01",
        titleKo: "Boards Pro v2 · Sheets 엑셀급 서식 & 열별 체크박스 필터",
        titleEn: "Boards Pro v2 · Excel-Grade Sheet Formatting & Column Filters",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "Boards 도구 모드(`V`/`H`/`P`/`C`), 마키 다중 선택, 섹션 프레임, 자유 펜 드로잉, 인터랙티브 연결선 라벨 및 2× PNG 내보내기.",
                en: "Added Select/Pan/Pen/Connect tools, marquee multi-select, container section frames, interactive edge labels, and 2× PNG export.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "Sheets 테두리·줄바꿈(Wrap)·소수점 자릿수(`.0←`/`.00→`), 열별 체크박스 필터(`▼`), 찾기/바꾸기(`⌘H`), 13종 우클릭 메뉴.",
                en: "Added cell borders, wrap text, decimal precision, per-column checkbox filters (`▼`), Find & Replace (`⌘H`), and context menu.",
            },
        ],
    },
    {
        version: "0.7.0",
        date: "2026-12-01",
        titleKo: "Bases 타임라인(간트) · Office Wiki · Claude/Codex 33-Tool MCP",
        titleEn: "Bases Gantt Timeline · Office Wiki · Native Claude/Codex MCP",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "Sheets `그리드 | 칸반 | 타임라인` 3중 뷰 전환, 간트 일정 시프트(`±1일`), 우측 레코드 상세 편집 드로어 추가.",
                en: "Added 3-way Grid / Kanban / Gantt Timeline switching with ±1-day shifts and a right-hand record detail drawer.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "Docs `목차 | 위키` 사이드 패널, 계층형 페이지 트리, 실시간 양방향 백링크(`office.wikiGraph()`) 추가.",
                en: "Added hierarchical Wiki page tree and real-time bidirectional backlinks (`office.wikiGraph()`).",
            },
            {
                tag: "MCP",
                group: "mcp",
                ko: "MCP 33개 도구, 4종 Resources(`office://wiki/graph`, `office://bases/<id>`), 5종 Prompts 및 `office setup --client claude|codex` CLI.",
                en: "Expanded MCP to 33 tools, 4 Resources, 5 Prompts, and `office setup --client claude|codex` one-line CLI.",
            },
        ],
    },
    {
        version: "0.6.0",
        date: "2026-12-01",
        titleKo: "라이브 SDK 플레이그라운드 · 마인드맵 Auto-Layout · 멀티탭 Presence",
        titleEn: "Live SDK Playground · Mindmap Auto-Layout · Multi-Tab Presence",
        changes: [
            {
                tag: "Feat",
                group: "infra",
                ko: "브라우저 내 실시간 SDK 실행 환경(`/playground`)과 SVG·JSON·Lint 즉시 검증 뷰어 출시.",
                en: "Launched in-browser `/playground` executing `@barocss/office-sdk` live with SVG, JSON, and Lint output.",
            },
            {
                tag: "Feat",
                group: "editor",
                ko: "Boards `Tab`/`Enter`/`⌘D` 단축키, `BoardFacade.autoLayout()` 트리 정렬, SVG 내보내기, 미니맵, 멀티탭 원격 커서 동기화.",
                en: "Added `BoardFacade.autoLayout()`, SVG export, minimap, and real-time multi-tab remote cursors.",
            },
        ],
    },
    {
        version: "0.5.0",
        date: "2026-12-01",
        titleKo: "64개 수식 엔진 · 멀티페이지 문서 허브 · 28 MCP 도구",
        titleEn: "64 Formula Functions · Multi-Page Docs Hub · 28 MCP Tools",
        changes: [
            {
                tag: "Feat",
                group: "editor",
                ko: "`XLOOKUP`, `IFS`, `SWITCH`, `SUMPRODUCT`, `COUNTIFS`, `AVERAGEIFS`, `TEXTJOIN`, 날짜 함수 등 64개 수식 확장.",
                en: "Expanded safe AST formula engine to 64 functions including `XLOOKUP`, `IFS`, `SUMPRODUCT`, `COUNTIFS`, and date math.",
            },
            {
                tag: "Infra",
                group: "infra",
                ko: "`/docs/*` 문서 허브, `/showcase` 실무 템플릿, `/changelog` 페이지 및 Docs 슬래시(`/`) 메뉴 추가.",
                en: "Launched `/docs/*`, `/showcase`, `/changelog`, and Docs `/` slash block menu.",
            },
        ],
    },
    {
        version: "0.1.0",
        date: "2026-11-29",
        titleKo: "BaroCSS Office 초기 공개 릴리스 (0.1 → 0.4 기반 구축)",
        titleEn: "Initial Public Release (0.1 – 0.4 Foundation)",
        changes: [
            {
                tag: "Infra",
                group: "infra",
                ko: "7개 `@barocss/office-*` 패키지 OIDC 배포 — 단일 CRDT 워크스페이스, AI Worktree 격리 병합, Live Bindings, Plugin API(`office.use`), Boards 및 Agent Skills CLI.",
                en: "Published 7 `@barocss/office-*` packages via OIDC with shared CRDT Workspace, AI Worktrees, Live Bindings, `office.use()` plugins, Boards, and Agent Skills CLI.",
            },
        ],
    },
];

function BrandMark() {
    return (
        <svg width="22" height="22" viewBox="0 0 22 22" fill="none" aria-hidden="true">
            <rect x="1" y="1" width="20" height="20" rx="4.5" stroke="#09090b" strokeWidth="1.6" />
            <rect x="4.5" y="4.5" width="5.5" height="5.5" rx="1" fill="#09090b" />
            <rect x="12" y="4.5" width="5.5" height="5.5" rx="1" fill="#09090b" fillOpacity="0.28" />
            <rect x="4.5" y="12" width="5.5" height="5.5" rx="1" fill="#09090b" fillOpacity="0.28" />
            <rect x="12" y="12" width="5.5" height="5.5" rx="1" fill="#09090b" />
        </svg>
    );
}

const FILTERS: Array<{id: ChangeFilter; labelKo: string; labelEn: string}> = [
    {id: "all", labelKo: "전체", labelEn: "All"},
    {id: "editor", labelKo: "에디터", labelEn: "Editors"},
    {id: "mcp", labelKo: "AI · MCP", labelEn: "AI & MCP"},
    {id: "infra", labelKo: "인프라 · SDK", labelEn: "Infra & SDK"},
];

export default function ChangelogPage({
    onOpenDocs,
    onOpenShowcase,
    onOpenPlayground,
    onNavigateHome,
    onLaunchEditor,
}: ChangelogPageProps) {
    const {locale, toggleLocale, t} = useLocale();
    const [filter, setFilter] = useState<ChangeFilter>("all");

    const visibleReleases = RELEASES.map(rel => ({
        ...rel,
        changes: filter === "all" ? rel.changes : rel.changes.filter(c => c.group === filter),
    })).filter(rel => rel.changes.length > 0);

    return (
        <div className="site-shell">
            <header className="site-nav">
                <div className="site-nav-inner">
                    <button type="button" className="site-brand docs-brand-btn" onClick={onNavigateHome}>
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">Changelog</span>
                    </button>
                    <nav className="site-nav-links" aria-label={t("사이트 탐색", "Navigation")}>
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>{t("홈", "Home")}</button>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>{t("문서", "Docs")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>{t("템플릿", "Templates")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>{t("플레이그라운드", "Playground")}</button>
                        <button type="button" className="docs-nav-btn active">{t("변경 이력", "Changelog")}</button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>
                    <div className="site-nav-actions">
                        <button
                            type="button"
                            className="site-btn-ghost"
                            onClick={toggleLocale}
                            style={{display: "inline-flex", alignItems: "center", gap: 5}}
                        >
                            <Globe size={13} />
                            <span>{locale === "ko" ? "EN" : "한국어"}</span>
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            {t("에디터 열기", "Launch App")}
                        </button>
                    </div>
                </div>
            </header>

            <main className="site-main" style={{paddingTop: 52, gap: 32, maxWidth: 880}}>
                <section className="site-section-head">
                    <span className="site-section-tag">CHANGELOG · SEMVER</span>
                    <h1 style={{margin: "0 0 10px", fontSize: 36, fontWeight: 700, letterSpacing: "-0.03em", color: "#09090b"}}>
                        {t("릴리스 변경 이력", "Release Changelog")}
                    </h1>
                    <p>
                        {t(
                            "7개 @barocss/office-* npm 패키지와 웹 에디터의 버전별 주요 변경 내역.",
                            "Versioned releases across all 7 @barocss/office-* npm packages and the web workspace.",
                        )}
                    </p>
                </section>

                <div className="showcase-filters" role="tablist" aria-label={t("변경 이력 필터", "Filter releases")}>
                    {FILTERS.map(f => (
                        <button
                            key={f.id}
                            type="button"
                            role="tab"
                            aria-selected={filter === f.id}
                            className={`showcase-filter-btn ${filter === f.id ? "active" : ""}`}
                            onClick={() => setFilter(f.id)}
                        >
                            {locale === "en" ? f.labelEn : f.labelKo}
                        </button>
                    ))}
                </div>

                <div className="changelog-list">
                    {visibleReleases.map(rel => (
                        <article key={rel.version} className="changelog-entry">
                            <div className="changelog-meta">
                                <span className="site-mono-tag">v{rel.version}</span>
                                <time>{rel.date}</time>
                                <a
                                    href={`https://github.com/barocss/office/releases/tag/%40barocss%2Foffice-sdk%40${rel.version}`}
                                    target="_blank"
                                    rel="noreferrer"
                                    className="changelog-gh-link"
                                >
                                    Release <ArrowUpRight size={12} />
                                </a>
                            </div>
                            <div className="changelog-body">
                                <h2>{locale === "en" ? rel.titleEn : rel.titleKo}</h2>
                                <ul className="changelog-items">
                                    {rel.changes.map((c, idx) => (
                                        <li key={idx}>
                                            <span className={`changelog-tag tag-${c.tag.toLowerCase()}`}>{c.tag}</span>
                                            <span>{renderRichText(locale === "en" ? c.en : c.ko)}</span>
                                        </li>
                                    ))}
                                </ul>
                            </div>
                        </article>
                    ))}
                </div>
            </main>
        </div>
    );
}
