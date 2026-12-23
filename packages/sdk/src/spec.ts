import type {EditOp, NodeJSON} from "@barocss/doc-sync";
import {DocUnit, SheetUnit, Workspace} from "@barocss/office-core";
import type {OfficeUnitKind, ProjectRecord} from "@barocss/office-schemas";
import {SafeFormulaEvaluator, colIndexToLabel, formatCellValue, parseCellRef} from "@barocss/office-sheet";
import {appendSlide, createShapeNode, createTextBoxNode, extractSlideDeck} from "@barocss/office-slide";
import {BINDING_TOKEN_RE, formatBindingDisplay, listCrossUnitBindings, syncCrossUnitBindings} from "./binding.js";
import {DatabaseFacade} from "./database.js";
import type {DatabaseColumn} from "./database.js";
import {BoardFacade} from "./facade.js";

export type SpecTemplateKind = "prd" | "ux_spec" | "rfc" | "proposal" | "gtm" | "brief" | "postmortem" | "custom";
export type SpecStandardTemplateKind = "prd" | "ux_spec" | "rfc" | "proposal" | "gtm";
export type SpecStatus = "draft" | "in_review" | "approved" | "in_progress" | "shipped" | "archived";
export type SpecPriority = "P0" | "P1" | "P2" | "P3";
export type SpecReqPriority = "P0" | "P1" | "P2";
export type SpecReqStatus = "draft" | "ready" | "in_progress" | "implemented" | "verified" | "cut";
export type SpecEmbedTargetKind = "sheet" | "database" | "notebook" | "slide" | "board" | "form" | "doc";
export type SpecEmbedViewMode =
    | "summary"
    | "kpi_card"
    | "range_table"
    | "kanban"
    | "table"
    | "timeline"
    | "chart"
    | "strip"
    | "svg";
export type SpecDecisionStatus = "proposed" | "accepted" | "superseded" | "rejected";
export type SpecSignoffRole = "PM" | "Design" | "Eng" | "QA" | "Security" | "Finance" | "Marketing" | "Exec";
export type SpecSignoffStatus = "pending" | "approved" | "changes_requested" | "waived";

export interface SpecAcceptanceCriterion {
    id: string;
    text: string;
    done: boolean;
    verifiedBy?: string;
    verifiedAt?: string;
}

export interface SpecHeader {
    projectId: string;
    specKey: string;
    title: string;
    summary: string;
    templateKind: SpecTemplateKind;
    status: SpecStatus;
    priority: SpecPriority;
    owner: string;
    targetRelease: string;
    reviewers: string[];
    linkedDbUnitId: string;
    linkedDeckUnitId: string;
    linkedSheetUnitId: string;
    tags: string[];
}

export interface SpecSection {
    sectionId: string;
    sectionKey: string;
    title: string;
    body: string;
    guidance: string;
    required: boolean;
    collapsed: boolean;
    order: number;
}

export interface SpecRequirement {
    reqId: string;
    sectionId: string;
    title: string;
    userStory: string;
    priority: SpecReqPriority;
    status: SpecReqStatus;
    acceptanceCriteria: SpecAcceptanceCriterion[];
    linkedDbUnitId: string;
    linkedDbRecordId: string;
    linkedKpiRef: string;
    owner: string;
    verifiedBy: string;
    verifiedAt: string;
    evidenceUrl: string;
}

export interface SpecEmbed {
    embedId: string;
    sectionId: string;
    targetKind: SpecEmbedTargetKind;
    targetUnitId: string;
    viewMode: SpecEmbedViewMode;
    title: string;
    caption: string;
    config: Record<string, unknown>;
    cachedSnapshot?: unknown;
    syncedAt: string;
}

export interface SpecDecision {
    decisionId: string;
    sectionId: string;
    title: string;
    context: string;
    decision: string;
    alternatives: string[];
    consequences: string;
    owner: string;
    status: SpecDecisionStatus;
    decidedAt: string;
}

export interface SpecSignoff {
    signoffId: string;
    role: SpecSignoffRole;
    reviewer: string;
    status: SpecSignoffStatus;
    required: boolean;
    comment: string;
    signedAt: string;
    signedRevision: number;
}

export interface SpecDocument {
    unitId: string;
    revision: number;
    header: SpecHeader;
    sections: SpecSection[];
    requirements: SpecRequirement[];
    embeds: SpecEmbed[];
    decisions: SpecDecision[];
    signoffs: SpecSignoff[];
}

export type SpecLintCode =
    | "SPEC_MISSING_META"
    | "SPEC_MISSING_REQUIRED_SECTION"
    | "SPEC_EMPTY_SECTION"
    | "SPEC_EMPTY_KPI_TARGET"
    | "SPEC_REQ_NO_AC"
    | "SPEC_REQ_UNLINKED_TASK"
    | "SPEC_STALE_BINDING"
    | "SPEC_BROKEN_EMBED"
    | "SPEC_UNRESOLVED_DECISION"
    | "SPEC_PENDING_SIGNOFF"
    | "SPEC_STALE_SIGNOFF"
    | "SPEC_AMBIGUOUS_LANGUAGE";

export type SpecLintDomain = "structure" | "metrics" | "requirements" | "traceability" | "governance";

export interface SpecLintIssue {
    code: SpecLintCode;
    severity: "error" | "warning" | "info";
    domain: SpecLintDomain;
    message: string;
    location: string;
    autoFixable?: boolean;
    targetId?: string;
    suggestion?: string;
    term?: string;
}

export interface SpecReadinessBreakdown {
    structure: number;
    metrics: number;
    requirements: number;
    traceability: number;
    governance: number;
}

export interface SpecLintReport {
    unitId: string;
    ok: boolean;
    readinessScore: number;
    breakdown: SpecReadinessBreakdown;
    issues: SpecLintIssue[];
    staleSignoffIds: string[];
    errorCount: number;
    warningCount: number;
    constitutionCount?: number;
}

export type SpecClarificationCategory =
    | "ambiguity"
    | "missing_section"
    | "missing_ac"
    | "missing_kpi"
    | "missing_signoff";

export interface SpecClarificationQuestion {
    id: string;
    category: SpecClarificationCategory;
    severity: "error" | "warning" | "info";
    targetId?: string;
    targetTitle?: string;
    term?: string;
    question: string;
    suggestedFormat: string;
    impactPoints: number;
}

export interface SpecClarificationAnswerResult {
    ok: boolean;
    updatedTarget: string;
    readinessBefore: number;
    readinessAfter: number;
    lint: SpecLintReport;
}

export interface SpecFlowBoardResult {
    boardUnitId: string;
    nodeCount: number;
    edgeCount: number;
    embedId: string;
    svg: string;
}

export interface SpecEmbedRefreshResult {
    refreshedCount: number;
    embeds: SpecEmbed[];
}

export interface SpecAgentPromptBundle {
    markdown: string;
    json: Record<string, unknown>;
}

export interface ProjectContextSpecSummary {
    unitId: string;
    specKey: string;
    title: string;
    templateKind: string;
    status: string;
    readinessScore: number;
    reqTotal: number;
    reqVerified: number;
}

export interface ProjectContextLinkedAsset {
    unitId: string;
    kind: string;
    title: string;
}

export interface ProjectContextBundle {
    project: ProjectRecord | null;
    specs: ProjectContextSpecSummary[];
    linkedAssets: ProjectContextLinkedAsset[];
    aggregateReqCompletion: number;
    markdown: string;
}

export type TraceabilityRelation =
    | "project_member"
    | "spec_embed"
    | "req_db_record"
    | "live_binding"
    | "linked_deck"
    | "linked_db"
    | "linked_sheet";

export interface TraceabilityEdge {
    fromUnitId: string;
    fromKind: OfficeUnitKind;
    toUnitId: string;
    toKind: OfficeUnitKind | "unknown";
    relation: TraceabilityRelation;
    label: string;
    projectId?: string;
    sourceEntityId?: string;
    targetEntityId?: string;
}

export interface TraceabilityGraph {
    edges: TraceabilityEdge[];
    backlinksByUnitId: Record<string, TraceabilityEdge[]>;
}

export interface SpecTemplateSectionBlueprint {
    sectionKey: string;
    title: string;
    guidance: string;
    required: boolean;
    defaultBody?: string;
}

export interface SpecTemplateBlueprint {
    kind: SpecStandardTemplateKind;
    nameKo: string;
    nameEn: string;
    description: string;
    defaultSpecKeyPrefix: string;
    sections: SpecTemplateSectionBlueprint[];
    defaultSignoffRoles: Array<{role: SpecSignoffRole; required: boolean}>;
}

export const SPEC_TEMPLATES: Record<SpecStandardTemplateKind, SpecTemplateBlueprint> = {
    prd: {
        kind: "prd",
        nameKo: "PRD · 제품 요구사항 정의서",
        nameEn: "Product Requirements Document (PRD)",
        description: "문제 정의, 목표 KPI, 사용자 시나리오, 기능 요구사항(AC), 출시 리스크 및 승인을 표준화합니다.",
        defaultSpecKeyPrefix: "PRD",
        sections: [
            {
                sectionKey: "overview",
                title: "1. 배경 및 문제 정의 (Problem & Context)",
                guidance: "해결하려는 고객 문제, 현재 지표의 한계, 지금 이 문제를 풀어야 하는 이유를 정리하세요.",
                required: true,
            },
            {
                sectionKey: "goals_kpis",
                title: "2. 목표 및 성공 지표 (Goals & KPIs)",
                guidance: "정량 목표(예: 전환율 +15%, 응답시간 <200ms)와 실시간 시트/노트북 바인딩({{sheet!...}})을 연결하세요.",
                required: true,
            },
            {
                sectionKey: "user_scenarios",
                title: "3. 대상 사용자 및 핵심 시나리오 (Users & Scenarios)",
                guidance: "핵심 페르소나별 사용 흐름(Happy Path 및 예외 케이스)을 기술하세요.",
                required: true,
            },
            {
                sectionKey: "requirements",
                title: "4. 기능 요구사항 및 범위 (Requirements & Scope)",
                guidance: "아래 요구사항 목록(REQ-xxx)에 우선순위·인수 기준(AC)·담당자를 등록하고 로드맵 DB와 동기화하세요.",
                required: true,
            },
            {
                sectionKey: "rollout_risks",
                title: "5. 출시 일정 및 리스크 대응 (Rollout & Risks)",
                guidance: "단계적 배포(Feature Flag/Beta/GA), 모니터링 지표 및 롤백 전략을 명시하세요.",
                required: true,
            },
            {
                sectionKey: "non_goals",
                title: "6. 비목표 (Non-Goals)",
                guidance: "이번 릴리즈에서 의도적으로 제외하는 범위를 명확히 기록하세요.",
                required: false,
            },
        ],
        defaultSignoffRoles: [
            {role: "PM", required: true},
            {role: "Design", required: true},
            {role: "Eng", required: true},
            {role: "QA", required: true},
        ],
    },
    rfc: {
        kind: "rfc",
        nameKo: "RFC · 기술 설계 제안서",
        nameEn: "Technical Design Document (RFC)",
        description: "아키텍처, 스키마·API 명세, 대안 트레이드오프, 보안·성능 및 마이그레이션 계획을 검토합니다.",
        defaultSpecKeyPrefix: "RFC",
        sections: [
            {
                sectionKey: "context",
                title: "1. 기술적 배경 및 동기 (Context & Motivation)",
                guidance: "현재 시스템의 병목·제약과 제안된 설계가 해결하는 기술적 과제를 설명하세요.",
                required: true,
            },
            {
                sectionKey: "architecture",
                title: "2. 시스템 아키텍처 및 데이터 모델 (Architecture & Data Model)",
                guidance: "컴포넌트 경계, CRDT/스토리지 구조, 데이터 흐름을 정리하고 아키텍처 보드를 임베드하세요.",
                required: true,
            },
            {
                sectionKey: "api_schema",
                title: "3. API · 스키마 · 인터페이스 명세 (API & Schema)",
                guidance: "공개 API 시그니처, 스키마 버전 호환성, 에러 처리 규약을 작성하세요.",
                required: true,
            },
            {
                sectionKey: "alternatives",
                title: "4. 대안 비교 및 트레이드오프 (Alternatives & Trade-offs)",
                guidance: "검토한 대안들과 선택 근거를 아래 의사결정 로그(DEC-xx)와 함께 기록하세요.",
                required: true,
            },
            {
                sectionKey: "security_perf",
                title: "5. 보안 · 성능 · 관측성 (Security, Performance & Observability)",
                guidance: "권한 검증, P95 지연시간 목표(ms), 메모리 예산, 핵심 메트릭 및 알람 기준을 명시하세요.",
                required: true,
            },
            {
                sectionKey: "migration",
                title: "6. 마이그레이션 및 롤백 계획 (Migration & Rollback)",
                guidance: "무중단 배포 절차, 기존 데이터 마이그레이션 및 장애 시 복구 단계를 정의하세요.",
                required: false,
            },
        ],
        defaultSignoffRoles: [
            {role: "Eng", required: true},
            {role: "Security", required: true},
            {role: "QA", required: true},
            {role: "PM", required: false},
        ],
    },
    proposal: {
        kind: "proposal",
        nameKo: "Proposal · 사업/프로젝트 기획안",
        nameEn: "Business & Project Proposal",
        description: "경영진 의사결정을 위한 시장 기회, 실행 전략, 기대 ROI, 예산 및 마일스톤을 정리합니다.",
        defaultSpecKeyPrefix: "PROP",
        sections: [
            {
                sectionKey: "executive_summary",
                title: "1. 요약 및 제안 목적 (Executive Summary)",
                guidance: "경영진이 1분 안에 파악할 수 있도록 핵심 제안, 필요 예산, 기대 효과를 요약하세요.",
                required: true,
            },
            {
                sectionKey: "market_opportunity",
                title: "2. 현황 분석 및 기회 요인 (Market & Opportunity)",
                guidance: "시장 규모, 고객 피드백, 경쟁 현황 및 데이터 근거를 정리하세요.",
                required: true,
            },
            {
                sectionKey: "solution_plan",
                title: "3. 실행 전략 및 솔루션 (Solution & Execution Plan)",
                guidance: "핵심 추진 과제, 단계별 실행 방안, 협업 조직 구성을 작성하세요.",
                required: true,
            },
            {
                sectionKey: "goals_kpis",
                title: "4. 기대 효과 및 투자 대비 수익 (Expected ROI & KPIs)",
                guidance: "매출/비용 절감 목표와 실시간 재무 시트({{sheet!...}}) 지표를 연결하세요.",
                required: true,
            },
            {
                sectionKey: "budget_timeline",
                title: "5. 예산 · 리소스 및 마일스톤 (Budget & Timeline)",
                guidance: "필요 인력, 분기별 예산 집행 계획 및 주요 마일스톤을 명시하세요.",
                required: true,
            },
        ],
        defaultSignoffRoles: [
            {role: "PM", required: true},
            {role: "Finance", required: true},
            {role: "Exec", required: true},
        ],
    },
    gtm: {
        kind: "gtm",
        nameKo: "GTM · 출시 및 고투마켓 전략",
        nameEn: "Go-To-Market (GTM) Plan",
        description: "타겟 포지셔닝, 핵심 메시징, 런칭 채널, 퍼널 KPI 및 영업/CS 지원 계획을 수립합니다.",
        defaultSpecKeyPrefix: "GTM",
        sections: [
            {
                sectionKey: "positioning",
                title: "1. 타겟 세그먼트 및 포지셔닝 (Target & Positioning)",
                guidance: "핵심 ICP(Ideal Customer Profile), 경쟁 대비 차별점, 가격/패키징 전략을 정리하세요.",
                required: true,
            },
            {
                sectionKey: "messaging",
                title: "2. 핵심 가치 제안 및 메시징 (Value Prop & Messaging)",
                guidance: "세그먼트별 헤드라인, 핵심 소구점(Proof Points), FAQ를 작성하세요.",
                required: true,
            },
            {
                sectionKey: "channels",
                title: "3. 런칭 채널 및 캠페인 실행 (Channels & Campaigns)",
                guidance: "블로그, 웨비나, 파트너십, 이메일/SNS 캠페인 일정과 담당자를 정의하세요.",
                required: true,
            },
            {
                sectionKey: "goals_kpis",
                title: "4. 런칭 목표 지표 및 퍼널 KPI (Launch KPIs & Funnel)",
                guidance: "리드 수, 활성화율, 전환율, 파이프라인 목표를 수치와 라이브 바인딩으로 명시하세요.",
                required: true,
            },
            {
                sectionKey: "enablement",
                title: "5. 영업/CS 지원 및 런칭 체크리스트 (Enablement & Checklist)",
                guidance: "세일즈 덱, 데모 시나리오, 고객 가이드 및 런칭 D-Day 체크리스트를 준비하세요.",
                required: true,
            },
        ],
        defaultSignoffRoles: [
            {role: "Marketing", required: true},
            {role: "PM", required: true},
            {role: "Exec", required: false},
        ],
    },
    ux_spec: {
        kind: "ux_spec",
        nameKo: "UX Spec · 화면·플로우 설계서",
        nameEn: "UX Specification (Flows & Screen States)",
        description:
            "정보 구조(IA), 단계별 유저 플로우, 4대 화면 상태(Default/Empty/Loading/Error), 인터랙션 규칙 및 접근성 기준을 명세합니다.",
        defaultSpecKeyPrefix: "UX",
        sections: [
            {
                sectionKey: "ia",
                title: "1. 정보 구조 (IA) 및 내비게이션",
                guidance: "화면 계층 구조, 메뉴·탭 내비게이션, 진입 경로(Entry Points)와 권한별 노출 규칙을 정리하세요.",
                required: true,
            },
            {
                sectionKey: "user_flows",
                title: "2. 핵심 유저 플로우 (Step-by-Step)",
                guidance: "단계별 사용자 행동(1. ... 2. ...), 분기 조건 및 예외 흐름을 작성하고 Flow → Board로 시각화하세요.",
                required: true,
            },
            {
                sectionKey: "screen_states",
                title: "3. 화면별 상태 명세 (Default / Empty / Loading / Error)",
                guidance: "각 화면의 Default, Empty(빈 상태 CTA), Loading(스켈레톤/스피너), Error(복구 액션) UI와 카피를 정의하세요.",
                required: true,
            },
            {
                sectionKey: "interactions",
                title: "4. 인터랙션 및 피드백 규칙",
                guidance: "버튼/폼 유효성 검사, 토스트·모달 피드백, 단축키 및 마이크로 인터랙션 전환 조건(ms)을 명시하세요.",
                required: true,
            },
            {
                sectionKey: "accessibility",
                title: "5. 접근성(WCAG) 및 반응형 브레이크포인트",
                guidance: "WCAG AA 명도 대비(4.5:1), 키보드 포커스 순서, ARIA 라벨 및 Mobile/Tablet/Desktop 브레이크포인트(px)를 정리하세요.",
                required: false,
            },
            {
                sectionKey: "signoff",
                title: "6. 디자인·개발 승인",
                guidance: "디자인 토큰·컴포넌트 핸드오프 체크리스트 및 구현 착수 전 합의 사항을 기록하세요.",
                required: false,
            },
        ],
        defaultSignoffRoles: [
            {role: "PM", required: true},
            {role: "Design", required: true},
            {role: "Eng", required: true},
            {role: "QA", required: true},
        ],
    },
};

export const AMBIGUOUS_TERMS_KO = [
    "빠르게",
    "적절히",
    "적당히",
    "추후",
    "미정",
    "가능하면",
    "충분히",
    "깔끔하게",
    "예쁘게",
    "등등",
    "알아서",
] as const;

export const AMBIGUOUS_TERMS_EN = [
    "TBD",
    "TBA",
    "TODO",
    "FIXME",
    "fast",
    "soon",
    "maybe",
    "appropriate",
    "properly",
    "adequately",
    "cleanly",
    "[NEEDS CLARIFICATION]",
] as const;

const VALID_TEMPLATE_KINDS = new Set<SpecTemplateKind>([
    "prd",
    "ux_spec",
    "rfc",
    "proposal",
    "gtm",
    "brief",
    "postmortem",
    "custom",
]);
const VALID_SPEC_STATUSES = new Set<SpecStatus>(["draft", "in_review", "approved", "in_progress", "shipped", "archived"]);
const VALID_SPEC_PRIORITIES = new Set<SpecPriority>(["P0", "P1", "P2", "P3"]);
const VALID_REQ_PRIORITIES = new Set<SpecReqPriority>(["P0", "P1", "P2"]);
const VALID_REQ_STATUSES = new Set<SpecReqStatus>(["draft", "ready", "in_progress", "implemented", "verified", "cut"]);
const VALID_EMBED_KINDS = new Set<SpecEmbedTargetKind>(["sheet", "database", "notebook", "slide", "board", "form", "doc"]);
const VALID_EMBED_MODES = new Set<SpecEmbedViewMode>([
    "summary",
    "kpi_card",
    "range_table",
    "kanban",
    "table",
    "timeline",
    "chart",
    "strip",
    "svg",
]);
const VALID_DECISION_STATUSES = new Set<SpecDecisionStatus>(["proposed", "accepted", "superseded", "rejected"]);
const VALID_SIGNOFF_ROLES = new Set<SpecSignoffRole>([
    "PM",
    "Design",
    "Eng",
    "QA",
    "Security",
    "Finance",
    "Marketing",
    "Exec",
]);
const VALID_SIGNOFF_STATUSES = new Set<SpecSignoffStatus>(["pending", "approved", "changes_requested", "waived"]);

const MAX_SIGNED_REVISION = 10_000_000;

function safeParseJson<T>(raw: unknown, fallback: T): T {
    if (typeof raw !== "string" || !raw.trim()) return fallback;
    try {
        return JSON.parse(raw) as T;
    } catch {
        return fallback;
    }
}

function clampOrder(order: number | undefined, fallback = 0): number {
    if (typeof order !== "number" || !Number.isFinite(order)) return Math.max(0, Math.min(500, Math.round(fallback)));
    return Math.max(0, Math.min(500, Math.round(order)));
}

function clampRevision(rev: number | undefined): number {
    if (typeof rev !== "number" || !Number.isFinite(rev)) return 0;
    return Math.max(0, Math.min(MAX_SIGNED_REVISION, Math.round(rev)));
}

function normalizeTemplateKind(raw: unknown): SpecTemplateKind {
    return typeof raw === "string" && VALID_TEMPLATE_KINDS.has(raw as SpecTemplateKind)
        ? (raw as SpecTemplateKind)
        : "prd";
}

function normalizeSpecStatus(raw: unknown): SpecStatus {
    return typeof raw === "string" && VALID_SPEC_STATUSES.has(raw as SpecStatus) ? (raw as SpecStatus) : "draft";
}

function normalizeSpecPriority(raw: unknown): SpecPriority {
    return typeof raw === "string" && VALID_SPEC_PRIORITIES.has(raw as SpecPriority) ? (raw as SpecPriority) : "P1";
}

function normalizeReqPriority(raw: unknown): SpecReqPriority {
    return typeof raw === "string" && VALID_REQ_PRIORITIES.has(raw as SpecReqPriority) ? (raw as SpecReqPriority) : "P1";
}

function normalizeReqStatus(raw: unknown): SpecReqStatus {
    return typeof raw === "string" && VALID_REQ_STATUSES.has(raw as SpecReqStatus) ? (raw as SpecReqStatus) : "draft";
}

function normalizeEmbedKind(raw: unknown): SpecEmbedTargetKind {
    return typeof raw === "string" && VALID_EMBED_KINDS.has(raw as SpecEmbedTargetKind)
        ? (raw as SpecEmbedTargetKind)
        : "sheet";
}

function normalizeEmbedMode(raw: unknown): SpecEmbedViewMode {
    return typeof raw === "string" && VALID_EMBED_MODES.has(raw as SpecEmbedViewMode)
        ? (raw as SpecEmbedViewMode)
        : "summary";
}

function normalizeDecisionStatus(raw: unknown): SpecDecisionStatus {
    return typeof raw === "string" && VALID_DECISION_STATUSES.has(raw as SpecDecisionStatus)
        ? (raw as SpecDecisionStatus)
        : "proposed";
}

function normalizeSignoffRole(raw: unknown): SpecSignoffRole {
    return typeof raw === "string" && VALID_SIGNOFF_ROLES.has(raw as SpecSignoffRole) ? (raw as SpecSignoffRole) : "PM";
}

function normalizeSignoffStatus(raw: unknown): SpecSignoffStatus {
    return typeof raw === "string" && VALID_SIGNOFF_STATUSES.has(raw as SpecSignoffStatus)
        ? (raw as SpecSignoffStatus)
        : "pending";
}

function extractRunsText(node: NodeJSON | undefined): string {
    if (!node || !Array.isArray(node.runs)) return "";
    const parts: string[] = [];
    for (const run of node.runs as Array<Record<string, unknown>>) {
        if (!run) continue;
        if (typeof run.text === "string") {
            parts.push(run.text);
        } else if (run.type === "binding" && run.attrs && typeof run.attrs === "object") {
            const a = run.attrs as Record<string, unknown>;
            const unitId = typeof a.unitId === "string" ? a.unitId : "";
            const ref = typeof a.ref === "string" ? a.ref : "";
            const fmt = typeof a.format === "string" && a.format ? `:${a.format}` : "";
            const cached = typeof a.cachedValue === "string" && a.cachedValue ? ` => ${a.cachedValue}` : "";
            if (unitId && ref) parts.push(`{{${unitId}!${ref}${fmt}${cached}}}`);
        } else if (run.type === "mention" && run.attrs && typeof run.attrs === "object") {
            const a = run.attrs as Record<string, unknown>;
            const label = typeof a.label === "string" ? a.label : typeof a.id === "string" ? a.id : "";
            if (label) parts.push(`@${label}`);
        }
    }
    return parts.join("");
}

function isStandardTemplateKind(kind: SpecTemplateKind): kind is SpecStandardTemplateKind {
    return kind === "prd" || kind === "ux_spec" || kind === "rfc" || kind === "proposal" || kind === "gtm";
}

function getBlueprintFor(kind: SpecTemplateKind): SpecTemplateBlueprint {
    if (isStandardTemplateKind(kind)) {
        return SPEC_TEMPLATES[kind];
    }
    return SPEC_TEMPLATES.prd;
}

interface SpecAmbiguityFinding {
    targetKind: "header" | "section" | "req";
    targetId: string;
    targetTitle: string;
    location: string;
    term: string;
    canonicalTerm: string;
}

function escapeRegExp(str: string): string {
    return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function buildAmbiguousTermRegex(term: string, global = true): RegExp {
    const flags = global ? "gi" : "i";
    if (term === "[NEEDS CLARIFICATION]") {
        return new RegExp(escapeRegExp(term), flags);
    }
    if (/^[A-Za-z0-9_]+$/.test(term)) {
        return new RegExp(`\\b${escapeRegExp(term)}\\b`, flags);
    }
    return new RegExp(escapeRegExp(term), global ? "g" : "");
}

function findAmbiguousTermsInText(text: string): Array<{term: string; canonicalTerm: string}> {
    if (!text.trim()) return [];
    const found: Array<{term: string; canonicalTerm: string}> = [];
    const seen = new Set<string>();

    for (const term of AMBIGUOUS_TERMS_KO) {
        if (text.includes(term) && !seen.has(term)) {
            seen.add(term);
            found.push({term, canonicalTerm: term});
        }
    }
    for (const term of AMBIGUOUS_TERMS_EN) {
        const re = buildAmbiguousTermRegex(term, false);
        const match = re.exec(text);
        const key = term.toLowerCase();
        if (match && !seen.has(key)) {
            seen.add(key);
            found.push({term: match[0], canonicalTerm: term});
        }
    }
    return found;
}

function collectAmbiguityFindings(spec: SpecDocument): SpecAmbiguityFinding[] {
    const findings: SpecAmbiguityFinding[] = [];
    const seen = new Set<string>();

    const pushFindings = (
        targetKind: "header" | "section" | "req",
        targetId: string,
        targetTitle: string,
        location: string,
        text: string,
    ) => {
        for (const hit of findAmbiguousTermsInText(text)) {
            const dedupKey = `${targetId}|${hit.canonicalTerm.toLowerCase()}`;
            if (seen.has(dedupKey)) continue;
            seen.add(dedupKey);
            findings.push({
                targetKind,
                targetId,
                targetTitle,
                location,
                term: hit.term,
                canonicalTerm: hit.canonicalTerm,
            });
        }
    };

    if (spec.header.summary.trim()) {
        pushFindings("header", "spec-header", "기획서 요약 (Summary)", "spec-header", spec.header.summary);
    }

    for (const sec of spec.sections) {
        if (sec.body.trim()) {
            pushFindings("section", sec.sectionId, sec.title, `section:${sec.sectionId}`, sec.body);
        }
    }

    for (const req of spec.requirements) {
        if (req.status === "cut") continue;
        const combined = [req.title, req.userStory, ...req.acceptanceCriteria.map(ac => ac.text)].join("\n");
        if (combined.trim()) {
            pushFindings("req", req.reqId, `${req.reqId} · ${req.title}`, `req:${req.reqId}`, combined);
        }
    }

    return findings;
}

function replaceAmbiguousTermInText(text: string, term: string, replacement: string): {text: string; replaced: boolean} {
    if (!text || !term) return {text, replaced: false};
    const re = buildAmbiguousTermRegex(term, true);
    if (!re.test(text)) {
        return {text, replaced: false};
    }
    const next = text.replace(buildAmbiguousTermRegex(term, true), replacement);
    return {text: next, replaced: next !== text};
}

function slugifyClarificationToken(raw: string): string {
    const cleaned = raw
        .toLowerCase()
        .replace(/[^a-z0-9가-힣]+/g, "-")
        .replace(/^-+|-+$/g, "");
    return cleaned || "term";
}

function extractFlowStepsFromSpec(spec: SpecDocument): {steps: string[]; sourceSectionId: string} {
    const flowKeys = new Set(["user_flows", "flows", "flow", "architecture", "design"]);
    const flowSection = spec.sections.find(s => flowKeys.has(s.sectionKey) && s.body.trim().length > 0);

    if (flowSection) {
        const rawLines = flowSection.body
            .split(/\r?\n/)
            .map(line => line.trim())
            .filter(Boolean);
        const bulletOrNumbered = rawLines.filter(line =>
            /^(?:[-*•▪▸]|\d+[.)]|step\s*\d+[:.)\-]?|\[\d+\])/i.test(line),
        );
        const candidates = bulletOrNumbered.length > 0 ? bulletOrNumbered : rawLines;
        const cleaned = candidates
            .map(line =>
                line
                    .replace(/^(?:[-*•▪▸]\s*|\d+[.)]\s*|step\s*\d+[:.)\-]?\s*|\[\d+\]\s*)/i, "")
                    .trim(),
            )
            .filter(Boolean)
            .map(line => (line.length > 64 ? `${line.slice(0, 61)}...` : line))
            .slice(0, 8);
        if (cleaned.length > 0) {
            return {steps: cleaned, sourceSectionId: flowSection.sectionId};
        }
    }

    const activeReqs = spec.requirements.filter(r => r.status !== "cut");
    if (activeReqs.length > 0) {
        const reqSec = spec.sections.find(s => s.sectionKey === "requirements" || s.sectionKey === "user_flows");
        return {
            steps: activeReqs
                .slice(0, 8)
                .map(r => {
                    const label = `${r.reqId} · ${r.title}`;
                    return label.length > 64 ? `${label.slice(0, 61)}...` : label;
                }),
            sourceSectionId: reqSec?.sectionId ?? spec.sections[0]?.sectionId ?? "",
        };
    }

    const nonEmptySections = spec.sections.filter(s => s.body.trim().length > 0);
    const fallbackSections = nonEmptySections.length > 0 ? nonEmptySections : spec.sections;
    if (fallbackSections.length > 0) {
        return {
            steps: fallbackSections
                .slice(0, 8)
                .map(s => (s.title.length > 64 ? `${s.title.slice(0, 61)}...` : s.title)),
            sourceSectionId: fallbackSections[0].sectionId,
        };
    }

    return {
        steps: [spec.header.title || "Flow Step 1"],
        sourceSectionId: "",
    };
}

function headerToNode(header: SpecHeader): NodeJSON {
    return {
        type: "spec-header",
        attrs: {
            projectId: header.projectId,
            specKey: header.specKey || "SPEC-001",
            title: header.title || "새 기획서",
            summary: header.summary,
            templateKind: normalizeTemplateKind(header.templateKind),
            status: normalizeSpecStatus(header.status),
            priority: normalizeSpecPriority(header.priority),
            owner: header.owner,
            targetRelease: header.targetRelease,
            reviewersJson: JSON.stringify(header.reviewers ?? []),
            linkedDbUnitId: header.linkedDbUnitId,
            linkedDeckUnitId: header.linkedDeckUnitId,
            linkedSheetUnitId: header.linkedSheetUnitId,
            tagsJson: JSON.stringify(header.tags ?? []),
        },
        runs: header.title ? [{text: header.title, marks: {}}] : [],
    };
}

function sectionToNode(sec: SpecSection): NodeJSON {
    return {
        type: "spec-section",
        attrs: {
            sectionId: sec.sectionId,
            sectionKey: sec.sectionKey || "custom",
            title: sec.title || "섹션",
            guidance: sec.guidance || "",
            required: Boolean(sec.required),
            collapsed: Boolean(sec.collapsed),
            order: clampOrder(sec.order, 0),
        },
        runs: sec.body ? [{text: sec.body, marks: {}}] : [],
    };
}

function reqToNode(req: SpecRequirement): NodeJSON {
    return {
        type: "spec-req",
        attrs: {
            reqId: req.reqId,
            sectionId: req.sectionId,
            title: req.title || "새 요구사항",
            userStory: req.userStory,
            priority: normalizeReqPriority(req.priority),
            status: normalizeReqStatus(req.status),
            acceptanceCriteriaJson: JSON.stringify(req.acceptanceCriteria ?? []),
            linkedDbUnitId: req.linkedDbUnitId,
            linkedDbRecordId: req.linkedDbRecordId,
            linkedKpiRef: req.linkedKpiRef,
            owner: req.owner,
            verifiedBy: req.verifiedBy,
            verifiedAt: req.verifiedAt,
            evidenceUrl: req.evidenceUrl,
        },
    };
}

function embedToNode(embed: SpecEmbed): NodeJSON {
    return {
        type: "spec-embed",
        attrs: {
            embedId: embed.embedId,
            sectionId: embed.sectionId,
            targetKind: normalizeEmbedKind(embed.targetKind),
            targetUnitId: embed.targetUnitId,
            viewMode: normalizeEmbedMode(embed.viewMode),
            title: embed.title,
            caption: embed.caption,
            configJson: JSON.stringify(embed.config ?? {}),
            cachedSnapshotJson: embed.cachedSnapshot !== undefined ? JSON.stringify(embed.cachedSnapshot) : "",
            syncedAt: embed.syncedAt,
        },
    };
}

function decisionToNode(dec: SpecDecision): NodeJSON {
    return {
        type: "spec-decision",
        attrs: {
            decisionId: dec.decisionId,
            sectionId: dec.sectionId,
            title: dec.title || "의사결정 항목",
            context: dec.context,
            decision: dec.decision,
            alternativesJson: JSON.stringify(dec.alternatives ?? []),
            consequences: dec.consequences,
            owner: dec.owner,
            status: normalizeDecisionStatus(dec.status),
            decidedAt: dec.decidedAt,
        },
    };
}

function signoffToNode(signoff: SpecSignoff): NodeJSON {
    return {
        type: "spec-signoff",
        attrs: {
            signoffId: signoff.signoffId,
            role: normalizeSignoffRole(signoff.role),
            reviewer: signoff.reviewer,
            status: normalizeSignoffStatus(signoff.status),
            required: Boolean(signoff.required),
            comment: signoff.comment,
            signedAt: signoff.signedAt,
            signedRevision: clampRevision(signoff.signedRevision),
        },
    };
}

function parseHeaderNode(node: NodeJSON | undefined, fallbackTitle: string): SpecHeader {
    const a = (node?.attrs ?? {}) as Record<string, unknown>;
    const rawTitle = typeof a.title === "string" ? a.title : "";
    const title = rawTitle && rawTitle !== "새 기획서" ? rawTitle : fallbackTitle || rawTitle || "새 기획서";
    const reviewers = safeParseJson<unknown>(a.reviewersJson, []);
    const tags = safeParseJson<unknown>(a.tagsJson, []);
    return {
        projectId: typeof a.projectId === "string" ? a.projectId : "",
        specKey: typeof a.specKey === "string" && a.specKey ? a.specKey : "SPEC-001",
        title,
        summary: typeof a.summary === "string" ? a.summary : "",
        templateKind: normalizeTemplateKind(a.templateKind),
        status: normalizeSpecStatus(a.status),
        priority: normalizeSpecPriority(a.priority),
        owner: typeof a.owner === "string" ? a.owner : "",
        targetRelease: typeof a.targetRelease === "string" ? a.targetRelease : "",
        reviewers: Array.isArray(reviewers) ? reviewers.map(String).filter(Boolean) : [],
        linkedDbUnitId: typeof a.linkedDbUnitId === "string" ? a.linkedDbUnitId : "",
        linkedDeckUnitId: typeof a.linkedDeckUnitId === "string" ? a.linkedDeckUnitId : "",
        linkedSheetUnitId: typeof a.linkedSheetUnitId === "string" ? a.linkedSheetUnitId : "",
        tags: Array.isArray(tags) ? tags.map(String).filter(Boolean) : [],
    };
}

function parseSectionNode(node: NodeJSON, idx: number): SpecSection {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    return {
        sectionId: typeof a.sectionId === "string" && a.sectionId ? a.sectionId : `sec-${idx + 1}`,
        sectionKey: typeof a.sectionKey === "string" && a.sectionKey ? a.sectionKey : "custom",
        title: typeof a.title === "string" && a.title ? a.title : `섹션 ${idx + 1}`,
        body: extractRunsText(node),
        guidance: typeof a.guidance === "string" ? a.guidance : "",
        required: a.required === true,
        collapsed: a.collapsed === true,
        order: clampOrder(typeof a.order === "number" ? a.order : Number(a.order), idx),
    };
}

function parseRequirementNode(node: NodeJSON, idx: number): SpecRequirement {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const rawAc = safeParseJson<unknown>(a.acceptanceCriteriaJson, []);
    const acceptanceCriteria: SpecAcceptanceCriterion[] = Array.isArray(rawAc)
        ? rawAc.map((item, acIdx) => {
              const obj = item && typeof item === "object" ? (item as Record<string, unknown>) : {};
              return {
                  id: typeof obj.id === "string" && obj.id ? obj.id : `ac-${acIdx + 1}`,
                  text: typeof obj.text === "string" ? obj.text : String(item ?? ""),
                  done: Boolean(obj.done),
                  ...(typeof obj.verifiedBy === "string" && obj.verifiedBy ? {verifiedBy: obj.verifiedBy} : {}),
                  ...(typeof obj.verifiedAt === "string" && obj.verifiedAt ? {verifiedAt: obj.verifiedAt} : {}),
              };
          })
        : [];
    return {
        reqId: typeof a.reqId === "string" && a.reqId ? a.reqId : `REQ-${String(idx + 1).padStart(3, "0")}`,
        sectionId: typeof a.sectionId === "string" ? a.sectionId : "",
        title: typeof a.title === "string" ? a.title : "새 요구사항",
        userStory: typeof a.userStory === "string" ? a.userStory : "",
        priority: normalizeReqPriority(a.priority),
        status: normalizeReqStatus(a.status),
        acceptanceCriteria,
        linkedDbUnitId: typeof a.linkedDbUnitId === "string" ? a.linkedDbUnitId : "",
        linkedDbRecordId: typeof a.linkedDbRecordId === "string" ? a.linkedDbRecordId : "",
        linkedKpiRef: typeof a.linkedKpiRef === "string" ? a.linkedKpiRef : "",
        owner: typeof a.owner === "string" ? a.owner : "",
        verifiedBy: typeof a.verifiedBy === "string" ? a.verifiedBy : "",
        verifiedAt: typeof a.verifiedAt === "string" ? a.verifiedAt : "",
        evidenceUrl: typeof a.evidenceUrl === "string" ? a.evidenceUrl : "",
    };
}

function parseEmbedNode(node: NodeJSON, idx: number): SpecEmbed {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const config = safeParseJson<Record<string, unknown>>(a.configJson, {});
    const cachedSnapshot =
        typeof a.cachedSnapshotJson === "string" && a.cachedSnapshotJson.trim()
            ? safeParseJson<unknown>(a.cachedSnapshotJson, undefined)
            : undefined;
    return {
        embedId: typeof a.embedId === "string" && a.embedId ? a.embedId : `emb-${idx + 1}`,
        sectionId: typeof a.sectionId === "string" ? a.sectionId : "",
        targetKind: normalizeEmbedKind(a.targetKind),
        targetUnitId: typeof a.targetUnitId === "string" ? a.targetUnitId : "",
        viewMode: normalizeEmbedMode(a.viewMode),
        title: typeof a.title === "string" ? a.title : "",
        caption: typeof a.caption === "string" ? a.caption : "",
        config: config && typeof config === "object" && !Array.isArray(config) ? config : {},
        ...(cachedSnapshot !== undefined ? {cachedSnapshot} : {}),
        syncedAt: typeof a.syncedAt === "string" ? a.syncedAt : "",
    };
}

function parseDecisionNode(node: NodeJSON, idx: number): SpecDecision {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    const alts = safeParseJson<unknown>(a.alternativesJson, []);
    return {
        decisionId: typeof a.decisionId === "string" && a.decisionId ? a.decisionId : `DEC-${String(idx + 1).padStart(2, "0")}`,
        sectionId: typeof a.sectionId === "string" ? a.sectionId : "",
        title: typeof a.title === "string" ? a.title : "의사결정 항목",
        context: typeof a.context === "string" ? a.context : "",
        decision: typeof a.decision === "string" ? a.decision : "",
        alternatives: Array.isArray(alts) ? alts.map(String).filter(Boolean) : [],
        consequences: typeof a.consequences === "string" ? a.consequences : "",
        owner: typeof a.owner === "string" ? a.owner : "",
        status: normalizeDecisionStatus(a.status),
        decidedAt: typeof a.decidedAt === "string" ? a.decidedAt : "",
    };
}

function parseSignoffNode(node: NodeJSON, idx: number): SpecSignoff {
    const a = (node.attrs ?? {}) as Record<string, unknown>;
    return {
        signoffId: typeof a.signoffId === "string" && a.signoffId ? a.signoffId : `signoff-${idx + 1}`,
        role: normalizeSignoffRole(a.role),
        reviewer: typeof a.reviewer === "string" ? a.reviewer : "",
        status: normalizeSignoffStatus(a.status),
        required: a.required !== false,
        comment: typeof a.comment === "string" ? a.comment : "",
        signedAt: typeof a.signedAt === "string" ? a.signedAt : "",
        signedRevision: clampRevision(typeof a.signedRevision === "number" ? a.signedRevision : Number(a.signedRevision)),
    };
}

function readSpecDocumentRaw(workspace: Workspace, unit: DocUnit): SpecDocument {
    const meta = workspace.getUnitMeta(unit.id);
    const children = unit.readModel().children ?? [];
    const headerNode = children.find(c => c.type === "spec-header");
    const sectionNodes = children.filter(c => c.type === "spec-section");
    const reqNodes = children.filter(c => c.type === "spec-req");
    const embedNodes = children.filter(c => c.type === "spec-embed");
    const decisionNodes = children.filter(c => c.type === "spec-decision");
    const signoffNodes = children.filter(c => c.type === "spec-signoff");

    const sections = sectionNodes.map((n, idx) => parseSectionNode(n, idx)).sort((a, b) => a.order - b.order);
    return {
        unitId: unit.id,
        revision: unit.revisionBase().revision,
        header: parseHeaderNode(headerNode, meta?.title ?? ""),
        sections,
        requirements: reqNodes.map((n, idx) => parseRequirementNode(n, idx)),
        embeds: embedNodes.map((n, idx) => parseEmbedNode(n, idx)),
        decisions: decisionNodes.map((n, idx) => parseDecisionNode(n, idx)),
        signoffs: signoffNodes.map((n, idx) => parseSignoffNode(n, idx)),
    };
}

function nextReqId(existing: SpecRequirement[]): string {
    let maxNum = 0;
    for (const r of existing) {
        const m = /^REQ-(\d+)$/i.exec(r.reqId.trim());
        if (m) maxNum = Math.max(maxNum, Number(m[1]));
    }
    return `REQ-${String(maxNum + 1).padStart(3, "0")}`;
}

function nextDecisionId(existing: SpecDecision[]): string {
    let maxNum = 0;
    for (const d of existing) {
        const m = /^DEC-(\d+)$/i.exec(d.decisionId.trim());
        if (m) maxNum = Math.max(maxNum, Number(m[1]));
    }
    return `DEC-${String(maxNum + 1).padStart(2, "0")}`;
}

function reqStatusToDbStatus(status: SpecReqStatus): string {
    switch (status) {
        case "draft":
        case "ready":
            return "대기";
        case "in_progress":
            return "진행 중";
        case "implemented":
            return "검토";
        case "verified":
            return "완료";
        case "cut":
            return "대기";
    }
}

function dbStatusToReqStatus(raw: unknown, fallback: SpecReqStatus): SpecReqStatus {
    const s = String(raw ?? "").trim().toLowerCase();
    if (!s) return fallback;
    if (s === "완료" || s === "done" || s === "completed" || s === "verified") return "verified";
    if (s === "검토" || s === "review" || s === "in_review" || s === "implemented") return "implemented";
    if (s === "진행 중" || s === "in_progress" || s === "doing" || s === "active") return "in_progress";
    if (s === "대기" || s === "todo" || s === "backlog" || s === "ready") {
        return fallback === "draft" ? "draft" : "ready";
    }
    return fallback;
}

function reqPriorityToDbValue(priority: SpecReqPriority, col: DatabaseColumn | undefined): string | number {
    if (!col || col.type === "rating") {
        return priority === "P0" ? 5 : priority === "P1" ? 4 : 3;
    }
    return priority;
}

const KPI_QUANT_RE =
    /(\d+(?:[.,]\d+)?\s*(?:%|ms|초|분|배|원|만|억|명|건|점|x|X|k|K|M|B)|[₩$€£]\s*\d+|\{\{[^}]+![^}]+\}\})/;

/**
 * High-level semantic Facade for BaroCSS Office Spec Studio (`kind: "spec"`, v1.7.0).
 * Reads and writes native `OFFICE_SPEC_SCHEMA` CRDT nodes (`spec-header`, `spec-section`,
 * `spec-req`, `spec-embed`, `spec-decision`, `spec-signoff`), computes deterministic 0..100
 * readiness lint scores, syncs requirements bidirectionally with Database units, and synthesizes
 * executive Slide decks.
 */
export class SpecFacade {
    readonly workspace: Workspace;
    readonly unit: DocUnit;

    constructor(workspace: Workspace, unit: DocUnit) {
        this.workspace = workspace;
        this.unit = unit;
    }

    get id(): string {
        return this.unit.id;
    }

    get isNativeSpecSchema(): boolean {
        return this.unit.kind === "spec";
    }

    private isUninitialized(): boolean {
        const children = this.unit.readModel().children ?? [];
        if (children.length === 0) return true;
        if (children.some(c => c.type !== "spec-header")) return false;
        const header = children[0];
        const a = (header?.attrs ?? {}) as Record<string, unknown>;
        const hasMeta =
            (typeof a.summary === "string" && a.summary.trim().length > 0) ||
            (typeof a.owner === "string" && a.owner.trim().length > 0) ||
            (typeof a.projectId === "string" && a.projectId.trim().length > 0);
        return !hasMeta;
    }

    ensureInitialized(): void {
        if (!this.isUninitialized()) return;
        const meta = this.workspace.getUnitMeta(this.unit.id);
        const rawHeader = (this.unit.readModel().children ?? []).find(c => c.type === "spec-header");
        const ha = (rawHeader?.attrs ?? {}) as Record<string, unknown>;
        const existingTitle =
            typeof ha.title === "string" && ha.title.trim() && ha.title !== "새 기획서"
                ? ha.title.trim()
                : meta?.title && meta.title !== this.unit.id
                  ? meta.title
                  : SPEC_TEMPLATES.prd.nameKo;
        const templateKind = normalizeTemplateKind(ha.templateKind);
        this.applyTemplate(templateKind, {title: existingTitle});
    }

    getSpec(): SpecDocument {
        this.ensureInitialized();
        return readSpecDocumentRaw(this.workspace, this.unit);
    }

    applyTemplate(
        templateKind: SpecTemplateKind,
        options: {
            projectId?: string;
            specKey?: string;
            title?: string;
            owner?: string;
            targetRelease?: string;
        } = {},
    ): SpecDocument {
        const normalizedKind = normalizeTemplateKind(templateKind);
        const blueprint = getBlueprintFor(normalizedKind);
        const meta = this.workspace.getUnitMeta(this.unit.id);
        const existingChildren = this.unit.readModel().children ?? [];
        const prevHeader = parseHeaderNode(
            existingChildren.find(c => c.type === "spec-header"),
            meta?.title ?? "",
        );

        const nextHeader: SpecHeader = {
            ...prevHeader,
            projectId: options.projectId !== undefined ? options.projectId : prevHeader.projectId,
            specKey:
                options.specKey?.trim() ||
                (prevHeader.specKey && prevHeader.specKey !== "SPEC-001"
                    ? prevHeader.specKey
                    : `${blueprint.defaultSpecKeyPrefix}-001`),
            title:
                options.title?.trim() ||
                (meta?.title && meta.title !== this.unit.id ? meta.title : blueprint.nameKo),
            templateKind: normalizedKind,
            owner: options.owner !== undefined ? options.owner : prevHeader.owner,
            targetRelease: options.targetRelease !== undefined ? options.targetRelease : prevHeader.targetRelease,
        };

        const sectionNodes: NodeJSON[] = blueprint.sections.map((sec, idx) =>
            sectionToNode({
                sectionId: `sec-${sec.sectionKey}`,
                sectionKey: sec.sectionKey,
                title: sec.title,
                body: sec.defaultBody ?? "",
                guidance: sec.guidance,
                required: sec.required,
                collapsed: false,
                order: idx,
            }),
        );

        const signoffNodes: NodeJSON[] = blueprint.defaultSignoffRoles.map(sr =>
            signoffToNode({
                signoffId: `signoff-${sr.role.toLowerCase()}`,
                role: sr.role,
                reviewer: "",
                status: "pending",
                required: sr.required,
                comment: "",
                signedAt: "",
                signedRevision: 0,
            }),
        );

        const nextNodes: NodeJSON[] = [headerToNode(nextHeader), ...sectionNodes, ...signoffNodes];

        // CRDT invariant: insert before delete so root container is never empty.
        const ops: EditOp[] = [{op: "insert", at: [0], content: nextNodes}];
        if (existingChildren.length > 0) {
            ops.push({op: "delete", at: [nextNodes.length], count: existingChildren.length});
        }
        this.unit.edit(ops);

        if (options.title?.trim() && this.workspace.getUnitMeta(this.unit.id)) {
            this.workspace.renameUnit(this.unit.id, options.title.trim());
        }
        if (nextHeader.projectId && this.workspace.getProject(nextHeader.projectId)) {
            const proj = this.workspace.linkUnitToProject(nextHeader.projectId, this.unit.id);
            if (!proj.primarySpecId) {
                this.workspace.updateProject(nextHeader.projectId, {primarySpecId: this.unit.id});
            }
        }

        return readSpecDocumentRaw(this.workspace, this.unit);
    }

    setHeader(patch: Partial<SpecHeader>): SpecHeader {
        this.ensureInitialized();
        const rawDoc = readSpecDocumentRaw(this.workspace, this.unit);
        const current = rawDoc.header;
        const preRev = clampRevision(this.unit.revisionBase().revision);
        const next: SpecHeader = {
            ...current,
            ...patch,
            templateKind:
                patch.templateKind !== undefined ? normalizeTemplateKind(patch.templateKind) : current.templateKind,
            status: patch.status !== undefined ? normalizeSpecStatus(patch.status) : current.status,
            priority: patch.priority !== undefined ? normalizeSpecPriority(patch.priority) : current.priority,
            reviewers: patch.reviewers !== undefined ? [...patch.reviewers] : current.reviewers,
            tags: patch.tags !== undefined ? [...patch.tags] : current.tags,
        };

        const gatedStatuses = new Set<SpecStatus>(["approved", "in_progress", "shipped"]);
        const enforceSignoff = Boolean(this.workspace.getWorkspaceProfile()?.policy.enforceSpecSignoff);
        if (enforceSignoff && next.status !== current.status && gatedStatuses.has(next.status)) {
            const requiredSignoffs = rawDoc.signoffs.filter(s => s.required);
            const blockingRoles: string[] = [];
            if (requiredSignoffs.length === 0) {
                blockingRoles.push("No required sign-offs configured");
            } else {
                for (const s of requiredSignoffs) {
                    const isStale = s.status === "approved" && s.signedRevision > 0 && s.signedRevision < preRev;
                    if (isStale) {
                        blockingRoles.push(`${s.role} (stale r${s.signedRevision} < r${preRev})`);
                    } else if (s.status !== "approved" && s.status !== "waived") {
                        blockingRoles.push(`${s.role} (${s.status})`);
                    }
                }
            }
            if (blockingRoles.length > 0) {
                const detail = `Blocked Spec status transition "${current.status}" -> "${next.status}" on "${next.title || this.unit.id}": pending/stale required sign-offs [${blockingRoles.join(", ")}]`;
                this.workspace.recordAudit({
                    action: "spec.signoff_blocked",
                    targetId: this.unit.id,
                    detail,
                    outcome: "blocked",
                });
                throw new Error(`[POLICY_SIGNOFF_REQUIRED] ${detail}`);
            }
        }

        const children = this.unit.readModel().children ?? [];
        const headerIdx = children.findIndex(c => c.type === "spec-header");
        const node = headerToNode(next);

        const nonContentKeys = new Set(["status", "linkedDbUnitId", "linkedDeckUnitId"]);
        const patchedKeys = Object.keys(patch).filter(k => (patch as Record<string, unknown>)[k] !== undefined);
        const preserveFreshSignoffs =
            headerIdx >= 0 && patchedKeys.length > 0 && patchedKeys.every(k => nonContentKeys.has(k));

        const freshSignoffIndices: number[] = [];
        if (preserveFreshSignoffs) {
            for (let i = 0; i < children.length; i++) {
                if (children[i].type !== "spec-signoff") continue;
                const parsed = parseSignoffNode(children[i], i);
                if (parsed.status === "approved" && parsed.signedRevision > 0 && parsed.signedRevision >= preRev) {
                    freshSignoffIndices.push(i);
                }
            }
        }

        if (headerIdx >= 0 && freshSignoffIndices.length > 0) {
            const buildEdits = (stampRev: number): EditOp[] => [
                {op: "update", at: [headerIdx], attrs: node.attrs ?? {}},
                ...freshSignoffIndices.map(
                    idx => ({op: "update", at: [idx], attrs: {signedRevision: clampRevision(stampRev)}}) as EditOp,
                ),
            ];
            const preview = this.unit.previewEdits(buildEdits(MAX_SIGNED_REVISION - 1));
            const postRev = clampRevision(preRev + Math.max(1, preview.ops.length));
            this.unit.edit(buildEdits(postRev));
        } else if (headerIdx >= 0) {
            this.unit.edit([{op: "update", at: [headerIdx], attrs: node.attrs ?? {}}]);
        } else {
            this.unit.edit([{op: "insert", at: [0], content: [node]}]);
        }

        if (patch.title !== undefined && patch.title.trim() && this.workspace.getUnitMeta(this.unit.id)) {
            this.workspace.renameUnit(this.unit.id, patch.title.trim());
        }
        if (next.projectId && this.workspace.getProject(next.projectId)) {
            this.workspace.linkUnitToProject(next.projectId, this.unit.id);
        }

        return readSpecDocumentRaw(this.workspace, this.unit).header;
    }

    upsertSection(input: {
        sectionId?: string;
        sectionKey?: string;
        title?: string;
        body?: string;
        guidance?: string;
        required?: boolean;
        collapsed?: boolean;
        order?: number;
    }): SpecSection {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        let existingIdx = -1;
        if (input.sectionId) {
            existingIdx = children.findIndex(c => c.type === "spec-section" && c.attrs?.sectionId === input.sectionId);
        }
        if (existingIdx < 0 && input.sectionKey && input.sectionKey !== "custom") {
            existingIdx = children.findIndex(c => c.type === "spec-section" && c.attrs?.sectionKey === input.sectionKey);
        }

        if (existingIdx >= 0) {
            const existing = parseSectionNode(children[existingIdx], existingIdx);
            const merged: SpecSection = {
                sectionId: existing.sectionId,
                sectionKey: input.sectionKey ?? existing.sectionKey,
                title: input.title !== undefined ? input.title : existing.title,
                body: input.body !== undefined ? input.body : existing.body,
                guidance: input.guidance !== undefined ? input.guidance : existing.guidance,
                required: input.required !== undefined ? Boolean(input.required) : existing.required,
                collapsed: input.collapsed !== undefined ? Boolean(input.collapsed) : existing.collapsed,
                order: input.order !== undefined ? clampOrder(input.order, existing.order) : existing.order,
            };
            const node = sectionToNode(merged);
            if (input.body !== undefined) {
                // Atomic replace (insert before delete) to update runs + attrs cleanly
                this.unit.edit([
                    {op: "insert", at: [existingIdx], content: [node]},
                    {op: "delete", at: [existingIdx + 1], count: 1},
                ]);
            } else {
                this.unit.edit([{op: "update", at: [existingIdx], attrs: node.attrs ?? {}}]);
            }
            return merged;
        }

        const existingSections = children.filter(c => c.type === "spec-section");
        const sectionKey = input.sectionKey?.trim() || "custom";
        const sectionId =
            input.sectionId?.trim() ||
            (sectionKey !== "custom"
                ? `sec-${sectionKey}`
                : `sec-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`);
        const created: SpecSection = {
            sectionId,
            sectionKey,
            title: input.title?.trim() || "새 섹션",
            body: input.body ?? "",
            guidance: input.guidance ?? "",
            required: Boolean(input.required),
            collapsed: Boolean(input.collapsed),
            order: clampOrder(input.order, existingSections.length),
        };

        let insertAt = children.length;
        let lastSectionIdx = -1;
        for (let i = 0; i < children.length; i++) {
            if (children[i].type === "spec-section") lastSectionIdx = i;
        }
        if (lastSectionIdx >= 0) {
            insertAt = lastSectionIdx + 1;
        } else {
            const headerIdx = children.findIndex(c => c.type === "spec-header");
            if (headerIdx >= 0) insertAt = headerIdx + 1;
        }

        this.unit.edit([{op: "insert", at: [insertAt], content: [sectionToNode(created)]}]);
        return created;
    }

    removeSection(sectionId: string): boolean {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "spec-section" && c.attrs?.sectionId === sectionId);
        if (idx < 0 || children.length <= 1) return false;
        this.unit.edit([{op: "delete", at: [idx], count: 1}]);
        return true;
    }

    upsertRequirement(input: Partial<SpecRequirement> & {title?: string}): SpecRequirement {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const existingIdx = input.reqId
            ? children.findIndex(c => c.type === "spec-req" && c.attrs?.reqId === input.reqId)
            : -1;

        const normalizeAc = (acs: SpecAcceptanceCriterion[] | undefined): SpecAcceptanceCriterion[] =>
            (acs ?? []).map((ac, i) => ({
                id: ac.id?.trim() || `ac-${i + 1}`,
                text: ac.text ?? "",
                done: Boolean(ac.done),
                ...(ac.verifiedBy ? {verifiedBy: ac.verifiedBy} : {}),
                ...(ac.verifiedAt ? {verifiedAt: ac.verifiedAt} : {}),
            }));

        if (existingIdx >= 0) {
            const existing = parseRequirementNode(children[existingIdx], existingIdx);
            const merged: SpecRequirement = {
                ...existing,
                ...input,
                reqId: existing.reqId,
                priority: input.priority !== undefined ? normalizeReqPriority(input.priority) : existing.priority,
                status: input.status !== undefined ? normalizeReqStatus(input.status) : existing.status,
                acceptanceCriteria:
                    input.acceptanceCriteria !== undefined
                        ? normalizeAc(input.acceptanceCriteria)
                        : existing.acceptanceCriteria,
            };
            this.unit.edit([{op: "update", at: [existingIdx], attrs: reqToNode(merged).attrs ?? {}}]);
            return merged;
        }

        const existingReqs = children
            .filter(c => c.type === "spec-req")
            .map((n, idx) => parseRequirementNode(n, idx));
        const reqId = input.reqId?.trim() || nextReqId(existingReqs);
        const created: SpecRequirement = {
            reqId,
            sectionId: input.sectionId ?? "",
            title: input.title?.trim() || "새 요구사항",
            userStory: input.userStory ?? "",
            priority: normalizeReqPriority(input.priority),
            status: normalizeReqStatus(input.status),
            acceptanceCriteria: normalizeAc(input.acceptanceCriteria),
            linkedDbUnitId: input.linkedDbUnitId ?? "",
            linkedDbRecordId: input.linkedDbRecordId ?? "",
            linkedKpiRef: input.linkedKpiRef ?? "",
            owner: input.owner ?? "",
            verifiedBy: input.verifiedBy ?? "",
            verifiedAt: input.verifiedAt ?? "",
            evidenceUrl: input.evidenceUrl ?? "",
        };

        let insertAt = children.length;
        let lastReqIdx = -1;
        let lastSectionIdx = -1;
        for (let i = 0; i < children.length; i++) {
            if (children[i].type === "spec-req") lastReqIdx = i;
            if (children[i].type === "spec-section") lastSectionIdx = i;
        }
        if (lastReqIdx >= 0) insertAt = lastReqIdx + 1;
        else if (lastSectionIdx >= 0) insertAt = lastSectionIdx + 1;

        this.unit.edit([{op: "insert", at: [insertAt], content: [reqToNode(created)]}]);
        return created;
    }

    removeRequirement(reqId: string): boolean {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "spec-req" && c.attrs?.reqId === reqId);
        if (idx < 0 || children.length <= 1) return false;
        this.unit.edit([{op: "delete", at: [idx], count: 1}]);
        return true;
    }

    addEmbed(
        input: Partial<Omit<SpecEmbed, "embedId" | "syncedAt" | "targetKind" | "targetUnitId">> & {
            embedId?: string;
            targetKind: SpecEmbedTargetKind;
            targetUnitId: string;
        },
    ): SpecEmbed {
        this.ensureInitialized();
        const targetUnitId = input.targetUnitId.trim();
        const targetMeta = targetUnitId ? this.workspace.getUnitMeta(targetUnitId) : null;
        const embed: SpecEmbed = {
            embedId:
                input.embedId?.trim() || `emb-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
            sectionId: input.sectionId ?? "",
            targetKind: normalizeEmbedKind(input.targetKind),
            targetUnitId,
            viewMode: normalizeEmbedMode(input.viewMode),
            title: input.title?.trim() || targetMeta?.title || targetUnitId,
            caption: input.caption ?? "",
            config: input.config ? {...input.config} : {},
            ...(input.cachedSnapshot !== undefined ? {cachedSnapshot: input.cachedSnapshot} : {}),
            syncedAt: new Date().toISOString(),
        };

        const children = this.unit.readModel().children ?? [];
        let insertAt = children.length;
        let lastEmbedIdx = -1;
        for (let i = 0; i < children.length; i++) {
            if (children[i].type === "spec-embed") lastEmbedIdx = i;
        }
        if (lastEmbedIdx >= 0) insertAt = lastEmbedIdx + 1;
        this.unit.edit([{op: "insert", at: [insertAt], content: [embedToNode(embed)]}]);

        const header = readSpecDocumentRaw(this.workspace, this.unit).header;
        if (header.projectId && targetUnitId && this.workspace.getProject(header.projectId)) {
            this.workspace.linkUnitToProject(header.projectId, targetUnitId);
        }

        return embed;
    }

    updateEmbed(embedId: string, patch: Partial<Omit<SpecEmbed, "embedId">>): SpecEmbed | null {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "spec-embed" && c.attrs?.embedId === embedId);
        if (idx < 0) return null;

        const existing = parseEmbedNode(children[idx], idx);
        const merged: SpecEmbed = {
            ...existing,
            ...patch,
            embedId: existing.embedId,
            targetKind: patch.targetKind !== undefined ? normalizeEmbedKind(patch.targetKind) : existing.targetKind,
            viewMode: patch.viewMode !== undefined ? normalizeEmbedMode(patch.viewMode) : existing.viewMode,
            config: patch.config !== undefined ? {...patch.config} : existing.config,
            syncedAt: patch.syncedAt ?? new Date().toISOString(),
        };
        this.unit.edit([{op: "update", at: [idx], attrs: embedToNode(merged).attrs ?? {}}]);

        const header = readSpecDocumentRaw(this.workspace, this.unit).header;
        if (header.projectId && merged.targetUnitId && this.workspace.getProject(header.projectId)) {
            this.workspace.linkUnitToProject(header.projectId, merged.targetUnitId);
        }

        return merged;
    }

    removeEmbed(embedId: string): boolean {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "spec-embed" && c.attrs?.embedId === embedId);
        if (idx < 0 || children.length <= 1) return false;
        this.unit.edit([{op: "delete", at: [idx], count: 1}]);
        return true;
    }

    upsertDecision(input: Partial<SpecDecision> & {title?: string}): SpecDecision {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const existingIdx = input.decisionId
            ? children.findIndex(c => c.type === "spec-decision" && c.attrs?.decisionId === input.decisionId)
            : -1;

        if (existingIdx >= 0) {
            const existing = parseDecisionNode(children[existingIdx], existingIdx);
            const nextStatus = input.status !== undefined ? normalizeDecisionStatus(input.status) : existing.status;
            const decidedAt =
                input.decidedAt !== undefined
                    ? input.decidedAt
                    : nextStatus === "accepted" && !existing.decidedAt
                      ? new Date().toISOString()
                      : existing.decidedAt;
            const merged: SpecDecision = {
                ...existing,
                ...input,
                decisionId: existing.decisionId,
                status: nextStatus,
                alternatives: input.alternatives !== undefined ? [...input.alternatives] : existing.alternatives,
                decidedAt,
            };
            this.unit.edit([{op: "update", at: [existingIdx], attrs: decisionToNode(merged).attrs ?? {}}]);
            return merged;
        }

        const existingDecisions = children
            .filter(c => c.type === "spec-decision")
            .map((n, idx) => parseDecisionNode(n, idx));
        const decisionId = input.decisionId?.trim() || nextDecisionId(existingDecisions);
        const status = normalizeDecisionStatus(input.status);
        const created: SpecDecision = {
            decisionId,
            sectionId: input.sectionId ?? "",
            title: input.title?.trim() || "의사결정 항목",
            context: input.context ?? "",
            decision: input.decision ?? "",
            alternatives: input.alternatives ? [...input.alternatives] : [],
            consequences: input.consequences ?? "",
            owner: input.owner ?? "",
            status,
            decidedAt: input.decidedAt ?? (status === "accepted" ? new Date().toISOString() : ""),
        };

        let insertAt = children.length;
        let lastDecIdx = -1;
        for (let i = 0; i < children.length; i++) {
            if (children[i].type === "spec-decision") lastDecIdx = i;
        }
        if (lastDecIdx >= 0) insertAt = lastDecIdx + 1;
        this.unit.edit([{op: "insert", at: [insertAt], content: [decisionToNode(created)]}]);
        return created;
    }

    removeDecision(decisionId: string): boolean {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const idx = children.findIndex(c => c.type === "spec-decision" && c.attrs?.decisionId === decisionId);
        if (idx < 0 || children.length <= 1) return false;
        this.unit.edit([{op: "delete", at: [idx], count: 1}]);
        return true;
    }

    setSignoff(input: {
        signoffId?: string;
        role: SpecSignoff["role"];
        reviewer?: string;
        status: SpecSignoff["status"];
        required?: boolean;
        comment?: string;
    }): SpecSignoff {
        this.ensureInitialized();
        const children = this.unit.readModel().children ?? [];
        const role = normalizeSignoffRole(input.role);
        const status = normalizeSignoffStatus(input.status);

        let targetIdx = -1;
        if (input.signoffId) {
            targetIdx = children.findIndex(c => c.type === "spec-signoff" && c.attrs?.signoffId === input.signoffId);
        }
        if (targetIdx < 0) {
            targetIdx = children.findIndex(c => c.type === "spec-signoff" && c.attrs?.role === role);
        }

        const preRev = this.unit.revisionBase().revision;
        const now = new Date().toISOString();

        // Collect already-fresh approved sibling signoffs (signedRevision >= preRev means no content edits occurred since they approved)
        // so sequential multi-reviewer signoffs don't falsely mark earlier reviewers stale.
        const freshSiblingIndices: number[] = [];
        for (let i = 0; i < children.length; i++) {
            if (i === targetIdx) continue;
            const node = children[i];
            if (node.type !== "spec-signoff") continue;
            const parsed = parseSignoffNode(node, i);
            if (parsed.status === "approved" && parsed.signedRevision > 0 && parsed.signedRevision >= preRev) {
                freshSiblingIndices.push(i);
            }
        }

        const existing = targetIdx >= 0 ? parseSignoffNode(children[targetIdx], targetIdx) : null;
        const signoffId = existing?.signoffId ?? input.signoffId?.trim() ?? `signoff-${role.toLowerCase()}`;
        const baseSignoff: SpecSignoff = {
            signoffId,
            role,
            reviewer: input.reviewer !== undefined ? input.reviewer : existing?.reviewer ?? "",
            status,
            required: input.required !== undefined ? Boolean(input.required) : existing?.required ?? true,
            comment: input.comment !== undefined ? input.comment : existing?.comment ?? "",
            signedAt: status === "approved" || status === "waived" ? now : "",
            signedRevision: status === "approved" ? clampRevision(preRev) : 0,
        };

        const buildEdits = (stampRev: number): EditOp[] => {
            const ops: EditOp[] = [];
            const payload: SpecSignoff = {
                ...baseSignoff,
                signedRevision: status === "approved" ? clampRevision(stampRev) : 0,
            };
            if (targetIdx >= 0) {
                ops.push({op: "update", at: [targetIdx], attrs: signoffToNode(payload).attrs ?? {}});
            } else {
                ops.push({op: "insert", at: [children.length], content: [signoffToNode(payload)]});
            }
            for (const sibIdx of freshSiblingIndices) {
                ops.push({op: "update", at: [sibIdx], attrs: {signedRevision: clampRevision(stampRev)}});
            }
            return ops;
        };

        // Predict exact post-edit CRDT revision using previewEdits so `signedRevision === unit.revisionBase().revision`
        // right after approval, and any subsequent content edit bumps revision strictly above `signedRevision`.
        const sentinelRev = existing?.signedRevision === MAX_SIGNED_REVISION ? MAX_SIGNED_REVISION - 1 : MAX_SIGNED_REVISION;
        const preview = this.unit.previewEdits(buildEdits(sentinelRev));
        const postRev = clampRevision(preRev + Math.max(1, preview.ops.length));
        this.unit.edit(buildEdits(postRev));

        const updated = readSpecDocumentRaw(this.workspace, this.unit).signoffs.find(s => s.signoffId === signoffId);
        return updated ?? {...baseSignoff, signedRevision: status === "approved" ? postRev : 0};
    }

    lint(): SpecLintReport {
        const spec = this.getSpec();
        const issues: SpecLintIssue[] = [];
        const staleSignoffIds: string[] = [];

        // 1. Structure domain (0..25)
        let metaScore = 0;
        if (spec.header.title.trim()) metaScore += 2;
        if (spec.header.summary.trim()) metaScore += 2;
        if (spec.header.owner.trim()) metaScore += 2;
        if (spec.header.targetRelease.trim()) metaScore += 1;

        const missingMetaFields: string[] = [];
        if (!spec.header.title.trim()) missingMetaFields.push("title");
        if (!spec.header.summary.trim()) missingMetaFields.push("summary");
        if (!spec.header.owner.trim()) missingMetaFields.push("owner");
        if (!spec.header.targetRelease.trim()) missingMetaFields.push("targetRelease");
        if (missingMetaFields.length > 0) {
            issues.push({
                code: "SPEC_MISSING_META",
                severity: "warning",
                domain: "structure",
                message: `기획서 헤더 필수 메타데이터 누락: ${missingMetaFields.join(", ")}`,
                location: "spec-header",
            });
        }

        const blueprint = isStandardTemplateKind(spec.header.templateKind)
            ? SPEC_TEMPLATES[spec.header.templateKind]
            : null;
        const requiredKeys = blueprint ? blueprint.sections.filter(s => s.required) : [];
        const presentKeys = new Set(spec.sections.map(s => s.sectionKey));
        let presentRequiredCount = 0;
        for (const reqSec of requiredKeys) {
            if (presentKeys.has(reqSec.sectionKey)) {
                presentRequiredCount++;
            } else {
                issues.push({
                    code: "SPEC_MISSING_REQUIRED_SECTION",
                    severity: "error",
                    domain: "structure",
                    message: `필수 섹션 누락: "${reqSec.title}" (${reqSec.sectionKey})`,
                    location: `section:${reqSec.sectionKey}`,
                    autoFixable: true,
                });
            }
        }
        const requiredPresentScore =
            requiredKeys.length > 0 ? Math.round((9 * presentRequiredCount) / requiredKeys.length) : spec.sections.length > 0 ? 9 : 0;

        const sectionsToCheck = spec.sections.filter(s => s.required);
        const effectiveSections = sectionsToCheck.length > 0 ? sectionsToCheck : spec.sections;
        let filledCount = 0;
        for (const sec of spec.sections) {
            const hasBody = sec.body.trim().length > 0;
            if (!hasBody && (sec.required || sectionsToCheck.length === 0)) {
                issues.push({
                    code: "SPEC_EMPTY_SECTION",
                    severity: "warning",
                    domain: "structure",
                    message: `섹션 본문이 비어 있습니다: "${sec.title}"`,
                    location: `section:${sec.sectionId}`,
                });
            }
        }
        for (const sec of effectiveSections) {
            if (sec.body.trim().length > 0) filledCount++;
        }
        const filledScore = effectiveSections.length > 0 ? Math.round((9 * filledCount) / effectiveSections.length) : 0;
        const structure = Math.max(0, Math.min(25, metaScore + requiredPresentScore + filledScore));

        // 2. Metrics domain (0..20)
        const bindingReport = listCrossUnitBindings(this.workspace, this.unit.id);
        for (const b of bindingReport.bindings) {
            if (b.stale || b.error) {
                issues.push({
                    code: "SPEC_STALE_BINDING",
                    severity: "warning",
                    domain: "metrics",
                    message: b.error
                        ? `라이브 바인딩 오류 (${b.sourceSheetId}!${b.cellRef}): ${b.error}`
                        : `라이브 바인딩 동기화 필요 (${b.sourceSheetId}!${b.cellRef}: ${b.previousValue ?? "(미동기화)"} → ${b.currentValue})`,
                    location: b.location,
                    autoFixable: !b.error,
                });
            }
        }

        const allSectionBodies = spec.sections.map(s => s.body).join("\n");
        const hasQuantKpi =
            KPI_QUANT_RE.test(allSectionBodies) || spec.requirements.some(r => r.linkedKpiRef.trim().length > 0);
        const hasLiveDataLink =
            bindingReport.totalBindings > 0 ||
            spec.embeds.some(e => (e.targetKind === "sheet" || e.targetKind === "notebook") && Boolean(this.workspace.getUnitMeta(e.targetUnitId))) ||
            Boolean(spec.header.linkedSheetUnitId && this.workspace.getUnitMeta(spec.header.linkedSheetUnitId));

        if (!hasQuantKpi) {
            issues.push({
                code: "SPEC_EMPTY_KPI_TARGET",
                severity: "warning",
                domain: "metrics",
                message: "정량 KPI 목표 수치 또는 실시간 시트/노트북 지표 바인딩이 정의되지 않았습니다.",
                location: "section:goals_kpis",
            });
        }

        const staleOrErrorBindings = bindingReport.bindings.filter(b => b.stale || Boolean(b.error)).length;
        const kpiScore = hasQuantKpi ? 10 : 0;
        const liveDataScore = hasLiveDataLink ? 5 : 0;
        const freshnessScore =
            bindingReport.totalBindings > 0
                ? staleOrErrorBindings === 0
                    ? 5
                    : Math.max(0, Math.round((5 * (bindingReport.totalBindings - staleOrErrorBindings)) / bindingReport.totalBindings))
                : hasQuantKpi
                  ? 5
                  : 0;
        const metrics = Math.max(0, Math.min(20, kpiScore + liveDataScore + freshnessScore));

        // 3. Requirements domain (0..25)
        const activeReqs = spec.requirements.filter(r => r.status !== "cut");
        let requirements = 0;
        if (activeReqs.length > 0) {
            let withAcCount = 0;
            let withDetailCount = 0;
            for (const req of activeReqs) {
                if (req.acceptanceCriteria.length > 0) {
                    withAcCount++;
                } else {
                    issues.push({
                        code: "SPEC_REQ_NO_AC",
                        severity: "warning",
                        domain: "requirements",
                        message: `요구사항 ${req.reqId} ("${req.title}")에 인수 기준(Acceptance Criteria)이 없습니다.`,
                        location: `req:${req.reqId}`,
                    });
                }
                if (req.userStory.trim() || req.owner.trim()) {
                    withDetailCount++;
                }
            }
            const baseReqPts = 8;
            const acPts = Math.round((12 * withAcCount) / activeReqs.length);
            const detailPts = Math.round((5 * withDetailCount) / activeReqs.length);
            requirements = Math.max(0, Math.min(25, baseReqPts + acPts + detailPts));
        }

        // 4. Traceability domain (0..15)
        let brokenEmbedCount = 0;
        let validEmbedCount = 0;
        for (const emb of spec.embeds) {
            if (!emb.targetUnitId || !this.workspace.getUnitMeta(emb.targetUnitId)) {
                brokenEmbedCount++;
                issues.push({
                    code: "SPEC_BROKEN_EMBED",
                    severity: "error",
                    domain: "traceability",
                    message: `임베드 대상 유닛을 찾을 수 없습니다: "${emb.targetUnitId || "(빈 ID)"}" (${emb.targetKind})`,
                    location: `embed:${emb.embedId}`,
                });
            } else {
                validEmbedCount++;
            }
        }

        let linkedReqCount = 0;
        for (const req of activeReqs) {
            const dbExists = Boolean(req.linkedDbUnitId && this.workspace.getUnitMeta(req.linkedDbUnitId));
            if (dbExists && req.linkedDbRecordId.trim()) {
                linkedReqCount++;
            } else {
                issues.push({
                    code: "SPEC_REQ_UNLINKED_TASK",
                    severity: "warning",
                    domain: "traceability",
                    message: `요구사항 ${req.reqId} ("${req.title}")가 실행 Database 태스크에 연결되지 않았습니다.`,
                    location: `req:${req.reqId}`,
                    autoFixable: true,
                });
            }
        }

        const hasHeaderLinks = Boolean(
            (spec.header.linkedDbUnitId && this.workspace.getUnitMeta(spec.header.linkedDbUnitId)) ||
                (spec.header.linkedSheetUnitId && this.workspace.getUnitMeta(spec.header.linkedSheetUnitId)) ||
                (spec.header.linkedDeckUnitId && this.workspace.getUnitMeta(spec.header.linkedDeckUnitId)),
        );
        const rawEmbedPts = validEmbedCount >= 2 ? 7 : validEmbedCount === 1 ? 5 : hasHeaderLinks ? 4 : 0;
        const embedPts = Math.max(0, rawEmbedPts - brokenEmbedCount * 4);
        const reqLinkPts = activeReqs.length > 0 ? Math.round((8 * linkedReqCount) / activeReqs.length) : 0;
        const traceability = Math.max(0, Math.min(15, embedPts + reqLinkPts));

        // 5. Governance domain (0..15)
        const unresolvedDecisions = spec.decisions.filter(d => d.status === "proposed");
        for (const dec of unresolvedDecisions) {
            issues.push({
                code: "SPEC_UNRESOLVED_DECISION",
                severity: "warning",
                domain: "governance",
                message: `미확정 의사결정 항목 ${dec.decisionId}: "${dec.title}"`,
                location: `decision:${dec.decisionId}`,
            });
        }
        const decisionPts =
            spec.decisions.length === 0
                ? 5
                : Math.round((5 * (spec.decisions.length - unresolvedDecisions.length)) / spec.decisions.length);

        const currentRev = this.unit.revisionBase().revision;
        const staleSet = new Set<string>();
        for (const s of spec.signoffs) {
            if (s.status === "approved" && s.signedRevision > 0 && s.signedRevision < currentRev) {
                staleSet.add(s.signoffId);
                staleSignoffIds.push(s.signoffId);
                issues.push({
                    code: "SPEC_STALE_SIGNOFF",
                    severity: "error",
                    domain: "governance",
                    message: `${s.role} 승인(${s.reviewer || s.signoffId}) 이후 기획서가 수정되었습니다 (승인 r${s.signedRevision} < 현재 r${currentRev}). 재승인이 필요합니다.`,
                    location: `signoff:${s.signoffId}`,
                });
            }
            if (s.required && (s.status === "pending" || s.status === "changes_requested")) {
                issues.push({
                    code: "SPEC_PENDING_SIGNOFF",
                    severity: "warning",
                    domain: "governance",
                    message: `필수 승인 대기 중: ${s.role} (${s.status})`,
                    location: `signoff:${s.signoffId}`,
                });
            }
        }

        const reqSignoffs = spec.signoffs.filter(s => s.required);
        let signoffPts: number;
        if (reqSignoffs.length === 0) {
            signoffPts = staleSignoffIds.length === 0 ? 5 : 0;
        } else {
            const satisfiedCount = reqSignoffs.filter(
                s => (s.status === "approved" && !staleSet.has(s.signoffId)) || s.status === "waived",
            ).length;
            signoffPts = Math.max(0, Math.round((10 * satisfiedCount) / reqSignoffs.length) - staleSignoffIds.length * 3);
        }
        const governance = Math.max(0, Math.min(15, decisionPts + signoffPts));

        // 6. Ambiguity Linter (v1.8.0): detect vague/unmeasurable terms across summary, sections, and active requirements
        const ambiguityFindings = collectAmbiguityFindings(spec);
        for (const finding of ambiguityFindings) {
            issues.push({
                code: "SPEC_AMBIGUOUS_LANGUAGE",
                severity: "warning",
                domain: finding.targetKind === "req" ? "requirements" : "structure",
                message: `모호한 표현 "${finding.term}" 발견 (${finding.targetTitle}): 구체적인 수치·기준 또는 예외 조건으로 명확화해 주세요.`,
                location: finding.location,
                targetId: finding.targetId,
                term: finding.term,
                suggestion: "구체적인 수치 목표(예: P95 < 400ms, 최대 3회 재시도) 또는 명시적 동작 규칙으로 치환하세요.",
            });
        }
        const ambiguityPenalty = Math.min(16, ambiguityFindings.length * 4);

        const project = spec.header.projectId ? this.workspace.getProject(spec.header.projectId) : null;
        const constitutionCount = Array.isArray(project?.constitution) ? project.constitution.length : 0;

        const readinessScore = Math.max(
            0,
            Math.min(100, structure + metrics + requirements + traceability + governance - ambiguityPenalty),
        );
        const errorCount = issues.filter(i => i.severity === "error").length;
        const warningCount = issues.filter(i => i.severity === "warning").length;

        return {
            unitId: this.unit.id,
            ok: errorCount === 0,
            readinessScore,
            breakdown: {
                structure,
                metrics,
                requirements,
                traceability,
                governance,
            },
            issues,
            staleSignoffIds,
            errorCount,
            warningCount,
            constitutionCount,
        };
    }

    getClarificationQuestions(): SpecClarificationQuestion[] {
        const spec = this.getSpec();
        const questions: SpecClarificationQuestion[] = [];

        // 1. Ambiguous language findings
        const ambiguityFindings = collectAmbiguityFindings(spec);
        for (const f of ambiguityFindings) {
            const prefix =
                f.targetKind === "req"
                    ? `clarify-amb-req-${f.targetId}`
                    : f.targetKind === "section"
                      ? `clarify-amb-sec-${f.targetId}`
                      : "clarify-amb-header";
            questions.push({
                id: `${prefix}-${slugifyClarificationToken(f.canonicalTerm)}`,
                category: "ambiguity",
                severity: "warning",
                targetId: f.targetId,
                targetTitle: f.targetTitle,
                term: f.term,
                question: `'${f.term}' 표현이 '${f.targetTitle}'에 포함되어 있습니다. 구체적인 수치·기준 또는 예외 조건은 무엇인가요?`,
                suggestedFormat: "예: P95 < 400ms, 최대 3회 재시도, 실패 시 인라인 오류 배너 노출",
                impactPoints: 4,
            });
        }

        // 2. Missing or empty required sections
        const blueprint = isStandardTemplateKind(spec.header.templateKind)
            ? SPEC_TEMPLATES[spec.header.templateKind]
            : null;
        const presentKeys = new Set(spec.sections.map(s => s.sectionKey));
        if (blueprint) {
            for (const reqSec of blueprint.sections) {
                if (!reqSec.required || presentKeys.has(reqSec.sectionKey)) continue;
                questions.push({
                    id: `clarify-missing-sec-${reqSec.sectionKey}`,
                    category: "missing_section",
                    severity: "error",
                    targetId: `sec-${reqSec.sectionKey}`,
                    targetTitle: reqSec.title,
                    question: `필수 섹션 '${reqSec.title}'이 누락되었습니다. 핵심 내용이나 제약 조건을 입력해 주세요.`,
                    suggestedFormat: reqSec.guidance || "핵심 목표, 제약 조건 및 정량 기준을 2~3문장으로 작성",
                    impactPoints: 5,
                });
            }
        }
        for (const sec of spec.sections) {
            if (!sec.required || sec.body.trim().length > 0) continue;
            questions.push({
                id: `clarify-sec-${sec.sectionId}`,
                category: "missing_section",
                severity: "error",
                targetId: sec.sectionId,
                targetTitle: sec.title,
                question: `필수 섹션 '${sec.title}'이 비어 있습니다. 핵심 내용이나 제약 조건을 입력해 주세요.`,
                suggestedFormat: sec.guidance || "핵심 목표, 제약 조건 및 정량 기준을 2~3문장으로 작성",
                impactPoints: 4,
            });
        }

        // 3. Active requirements with 0 Acceptance Criteria
        for (const req of spec.requirements) {
            if (req.status === "cut" || req.acceptanceCriteria.length > 0) continue;
            questions.push({
                id: `clarify-ac-${req.reqId}`,
                category: "missing_ac",
                severity: "error",
                targetId: req.reqId,
                targetTitle: `${req.reqId} · ${req.title}`,
                question: `요구사항 '${req.reqId} · ${req.title}'의 인수 조건(Given/When/Then)이 비어 있습니다.`,
                suggestedFormat: "Given [전제] / When [행동] / Then [기대 결과]",
                impactPoints: 6,
            });
        }

        // 4. Specs with 0 Sheet KPI / Notebook analysis embeds
        const hasSheetOrNotebookEmbed = spec.embeds.some(
            e => (e.targetKind === "sheet" || e.targetKind === "notebook") && Boolean(this.workspace.getUnitMeta(e.targetUnitId)),
        );
        if (!hasSheetOrNotebookEmbed) {
            const allBodies = spec.sections.map(s => s.body).join("\n");
            const hasQuantKpi =
                KPI_QUANT_RE.test(allBodies) || spec.requirements.some(r => r.linkedKpiRef.trim().length > 0);
            const kpiSection =
                spec.sections.find(s => s.sectionKey === "goals_kpis" || s.sectionKey === "security_perf") ??
                spec.sections[0];
            questions.push({
                id: "clarify-kpi-embed",
                category: "missing_kpi",
                severity: hasQuantKpi ? "info" : "warning",
                targetId: kpiSection?.sectionId ?? "sec-goals_kpis",
                targetTitle: kpiSection?.title ?? "목표 및 성공 지표 (KPI)",
                question: "성공 지표를 검증할 Sheet KPI 또는 Notebook 분석 임베드가 없습니다.",
                suggestedFormat: "예: 전환율 +15%, P95 < 250ms 또는 {{sheet-kpi!B2}} 바인딩 추가",
                impactPoints: hasQuantKpi ? 5 : 10,
            });
        }

        // 5. Pending required signoffs
        for (const s of spec.signoffs) {
            if (!s.required) continue;
            if (s.status === "pending" || s.status === "changes_requested") {
                questions.push({
                    id: `clarify-signoff-${s.signoffId}`,
                    category: "missing_signoff",
                    severity: "info",
                    targetId: s.signoffId,
                    targetTitle: `${s.role} 승인`,
                    question: `필수 승인자 '${s.role}'의 검토가 아직 완료되지 않았습니다.`,
                    suggestedFormat: "승인자 이름 및 검토 코멘트 입력",
                    impactPoints: 3,
                });
            }
        }

        const severityRank: Record<SpecClarificationQuestion["severity"], number> = {
            error: 0,
            warning: 1,
            info: 2,
        };
        questions.sort((a, b) => {
            const sevDiff = severityRank[a.severity] - severityRank[b.severity];
            if (sevDiff !== 0) return sevDiff;
            const impactDiff = b.impactPoints - a.impactPoints;
            if (impactDiff !== 0) return impactDiff;
            return a.id.localeCompare(b.id);
        });
        return questions;
    }

    answerClarification(input: {
        questionId: string;
        answer: string;
        targetId?: string;
        term?: string;
    }): SpecClarificationAnswerResult {
        const beforeLint = this.lint();
        const readinessBefore = beforeLint.readinessScore;
        const answer = input.answer.trim();
        if (!answer) {
            return {
                ok: false,
                updatedTarget: "",
                readinessBefore,
                readinessAfter: readinessBefore,
                lint: beforeLint,
            };
        }

        const spec = this.getSpec();
        const questions = this.getClarificationQuestions();
        const matched =
            questions.find(q => q.id === input.questionId) ??
            (input.targetId
                ? questions.find(
                      q => q.targetId === input.targetId && (!input.term || q.term === input.term),
                  )
                : undefined);

        const targetId = input.targetId?.trim() || matched?.targetId || "";
        const term = input.term?.trim() || matched?.term;
        const category = matched?.category;

        let updatedTarget = "";

        // Case 1: Header summary ambiguity
        if (targetId === "spec-header" || input.questionId.startsWith("clarify-amb-header-")) {
            let nextSummary = spec.header.summary;
            if (term) {
                const res = replaceAmbiguousTermInText(nextSummary, term, answer);
                nextSummary = res.replaced ? res.text : nextSummary ? `${nextSummary} (${answer})` : answer;
            } else {
                nextSummary = nextSummary ? `${nextSummary}\n${answer}` : answer;
            }
            this.setHeader({summary: nextSummary});
            updatedTarget = "spec-header";
        }

        // Case 2: Requirement target (missing AC or ambiguous language in req)
        if (
            !updatedTarget &&
            (input.questionId.startsWith("clarify-ac-") ||
                input.questionId.startsWith("clarify-amb-req-") ||
                spec.requirements.some(r => r.reqId === targetId))
        ) {
            const derivedReqId =
                targetId ||
                (input.questionId.startsWith("clarify-ac-")
                    ? input.questionId.slice("clarify-ac-".length)
                    : "");
            const req = spec.requirements.find(r => r.reqId === derivedReqId);
            if (req) {
                let nextTitle = req.title;
                let nextStory = req.userStory;
                let nextAcs = req.acceptanceCriteria.map(ac => ({...ac}));
                let anyReplaced = false;

                if (term) {
                    const rTitle = replaceAmbiguousTermInText(nextTitle, term, answer);
                    if (rTitle.replaced) {
                        nextTitle = rTitle.text;
                        anyReplaced = true;
                    }
                    const rStory = replaceAmbiguousTermInText(nextStory, term, answer);
                    if (rStory.replaced) {
                        nextStory = rStory.text;
                        anyReplaced = true;
                    }
                    nextAcs = nextAcs.map(ac => {
                        const rAc = replaceAmbiguousTermInText(ac.text, term, answer);
                        if (rAc.replaced) {
                            anyReplaced = true;
                            return {...ac, text: rAc.text};
                        }
                        return ac;
                    });
                    if (nextAcs.length === 0 || !anyReplaced) {
                        nextAcs.push({
                            id: `ac-${nextAcs.length + 1}`,
                            text: answer,
                            done: false,
                        });
                    }
                } else {
                    const acLines = answer
                        .split(/\r?\n/)
                        .map(l => l.replace(/^[-*•]\s*/, "").trim())
                        .filter(Boolean);
                    for (const line of acLines.length > 0 ? acLines : [answer]) {
                        nextAcs.push({
                            id: `ac-${nextAcs.length + 1}`,
                            text: line,
                            done: false,
                        });
                    }
                }

                this.upsertRequirement({
                    reqId: req.reqId,
                    title: nextTitle,
                    userStory: nextStory,
                    acceptanceCriteria: nextAcs,
                });
                updatedTarget = req.reqId;
            }
        }

        // Case 3: Signoff target
        if (
            !updatedTarget &&
            (category === "missing_signoff" ||
                input.questionId.startsWith("clarify-signoff-") ||
                spec.signoffs.some(s => s.signoffId === targetId))
        ) {
            const signoff = spec.signoffs.find(s => s.signoffId === targetId);
            if (signoff) {
                this.setSignoff({
                    signoffId: signoff.signoffId,
                    role: signoff.role,
                    reviewer: signoff.reviewer || answer,
                    status: "approved",
                    comment: answer,
                });
                updatedTarget = signoff.signoffId;
            }
        }

        // Case 4: Section target (ambiguity, empty section, missing required section, or KPI section)
        if (!updatedTarget) {
            const existingSec =
                spec.sections.find(s => s.sectionId === targetId) ??
                (targetId ? spec.sections.find(s => s.sectionKey === targetId.replace(/^sec-/, "")) : undefined) ??
                (category === "missing_kpi" || input.questionId === "clarify-kpi-embed"
                    ? spec.sections.find(s => s.sectionKey === "goals_kpis" || s.sectionKey === "security_perf") ??
                      spec.sections[0]
                    : undefined);

            if (existingSec) {
                let nextBody = existingSec.body;
                if (!nextBody.trim()) {
                    nextBody = answer;
                } else if (term) {
                    const res = replaceAmbiguousTermInText(nextBody, term, answer);
                    if (res.replaced) {
                        nextBody = res.text;
                    } else {
                        nextBody = `${nextBody}\n- [명확화 확정] ${answer}`;
                    }
                } else {
                    nextBody = `${nextBody}\n- ${answer}`;
                }
                this.upsertSection({sectionId: existingSec.sectionId, body: nextBody});
                updatedTarget = existingSec.sectionId;
            } else if (category === "missing_section" || input.questionId.startsWith("clarify-missing-sec-")) {
                const sectionKey = targetId
                    ? targetId.replace(/^sec-/, "")
                    : input.questionId.slice("clarify-missing-sec-".length);
                const blueprint = getBlueprintFor(spec.header.templateKind);
                const tplIdx = blueprint.sections.findIndex(s => s.sectionKey === sectionKey);
                const tplSec = tplIdx >= 0 ? blueprint.sections[tplIdx] : undefined;
                const created = this.upsertSection({
                    sectionId: `sec-${sectionKey}`,
                    sectionKey,
                    title: tplSec?.title ?? sectionKey,
                    guidance: tplSec?.guidance ?? "",
                    required: tplSec?.required ?? true,
                    order: tplIdx >= 0 ? tplIdx : spec.sections.length,
                    body: answer,
                });
                updatedTarget = created.sectionId;
            }
        }

        const afterLint = this.lint();
        return {
            ok: Boolean(updatedTarget),
            updatedTarget,
            readinessBefore,
            readinessAfter: afterLint.readinessScore,
            lint: afterLint,
        };
    }

    refreshEmbeds(): SpecEmbedRefreshResult {
        const spec = this.getSpec();
        let refreshedCount = 0;

        for (const emb of spec.embeds) {
            if (!emb.targetUnitId || !this.workspace.getUnitMeta(emb.targetUnitId)) continue;
            try {
                const opened = this.workspace.openUnit(emb.targetUnitId);
                let cachedSnapshot: unknown;

                if (emb.targetKind === "board" && opened instanceof DocUnit && (opened.kind === "slide" || opened.kind === "board")) {
                    const board = new BoardFacade(opened);
                    const svg = board.exportSvg();
                    const cards = board.listCards();
                    cachedSnapshot = {
                        kind: "board",
                        cardCount: cards.length,
                        svg,
                    };
                } else if (emb.targetKind === "sheet" && opened instanceof SheetUnit) {
                    const ev = new SafeFormulaEvaluator(opened);
                    const rangeCfg = typeof emb.config.range === "string" && emb.config.range.trim() ? emb.config.range.trim() : "A1:D6";
                    const [a, b] = rangeCfg.split(":");
                    const s = parseCellRef(a ?? "A1") ?? {row: 0, col: 0};
                    const e = parseCellRef(b ?? a ?? "D6") ?? {row: 5, col: 3};
                    const r0 = Math.min(s.row, e.row);
                    const r1 = Math.min(r0 + 10, Math.max(s.row, e.row));
                    const c0 = Math.min(s.col, e.col);
                    const c1 = Math.min(c0 + 8, Math.max(s.col, e.col));
                    const cells: Array<{ref: string; value: string}> = [];
                    for (let r = r0; r <= r1; r++) {
                        for (let c = c0; c <= c1; c++) {
                            const cell = opened.getCell(r, c);
                            const rawVal = ev.evaluateCell(r, c);
                            if (rawVal === null || rawVal === "") continue;
                            const nf = typeof cell.numberFormat === "string" ? cell.numberFormat : "";
                            cells.push({
                                ref: `${colIndexToLabel(c)}${r + 1}`,
                                value: formatCellValue(rawVal, nf),
                            });
                        }
                    }
                    cachedSnapshot = {
                        kind: "sheet",
                        range: rangeCfg,
                        nonEmptyCount: cells.length,
                        preview: cells.slice(0, 8),
                    };
                } else if (emb.targetKind === "database" && opened instanceof DocUnit && opened.kind === "database") {
                    const dbSpec = new DatabaseFacade(this.workspace, opened).getSpec();
                    cachedSnapshot = {
                        kind: "database",
                        title: dbSpec.title,
                        recordCount: dbSpec.records.length,
                        columnCount: dbSpec.columns.length,
                    };
                } else if (emb.targetKind === "slide" && opened instanceof DocUnit && opened.kind === "slide") {
                    const deck = extractSlideDeck(opened);
                    cachedSnapshot = {
                        kind: "slide",
                        slideCount: deck.length,
                        titles: deck.map(sl => sl.title),
                    };
                } else if (emb.targetKind === "notebook" && opened instanceof DocUnit) {
                    const children = opened.readModel().children ?? [];
                    const cells = children.filter(c => c.type === "nb-cell");
                    cachedSnapshot = {
                        kind: "notebook",
                        cellCount: cells.length,
                    };
                } else if (emb.targetKind === "form" && opened instanceof DocUnit) {
                    const children = opened.readModel().children ?? [];
                    const fields = children.filter(c => c.type === "form-field");
                    cachedSnapshot = {
                        kind: "form",
                        fieldCount: fields.length,
                    };
                }

                if (cachedSnapshot !== undefined) {
                    this.updateEmbed(emb.embedId, {
                        cachedSnapshot,
                        syncedAt: new Date().toISOString(),
                    });
                    refreshedCount++;
                }
            } catch {
                // Skip embeds whose target unit cannot be snapshotted
            }
        }

        return {
            refreshedCount,
            embeds: this.getSpec().embeds,
        };
    }

    generateFlowBoard(options: {
        boardUnitId?: string;
        title?: string;
        embedInSectionId?: string;
    } = {}): SpecFlowBoardResult {
        const spec = this.getSpec();
        const {steps, sourceSectionId} = extractFlowStepsFromSpec(spec);

        const defaultBoardId = `board-flow-${this.unit.id.replace(/^spec-/, "")}`;
        const targetBoardId = options.boardUnitId?.trim() || defaultBoardId;
        const boardTitle = options.title?.trim() || `${spec.header.title} · Flow Diagram`;

        if (!this.workspace.getUnitMeta(targetBoardId)) {
            // BaroCSS Office Boards use DocUnit("slide") with "board-" ID prefix so BoardFacade,
            // Worktree, and SVG previews share the full OFFICE_SLIDE_SCHEMA canvas.
            this.workspace.createUnit({
                id: targetBoardId,
                kind: "slide",
                title: boardTitle,
            });
        }
        const boardUnit = this.workspace.openUnit(targetBoardId);
        if (!(boardUnit instanceof DocUnit) || boardUnit.kind !== "slide") {
            throw new Error(`Target unit ${targetBoardId} is not a Board/Slide DocUnit("slide")`);
        }

        // Reset canvas slide cleanly while preserving CRDT non-empty root invariant
        const existingChildrenCount = boardUnit.readModel().children?.length ?? 0;
        appendSlide(boardUnit, {title: boardTitle, background: "#f8fafc"});
        if (existingChildrenCount > 0) {
            boardUnit.edit([{op: "delete", at: [0], count: existingChildrenCount}]);
        }

        const board = new BoardFacade(boardUnit);
        const startLabel = `${spec.header.specKey}\n${(spec.header.title || "Flow").slice(0, 36)}`;
        const startNode = board.addMindmapNode({
            label: startLabel,
            x: 64,
            y: 120,
            fill: "#e0e7ff",
            stroke: "#4338ca",
        });

        let prevId = startNode.id;
        let edgeCount = 0;
        const palette = [
            {fill: "#eff6ff", stroke: "#2563eb"},
            {fill: "#f0fdf4", stroke: "#16a34a"},
            {fill: "#faf5ff", stroke: "#7c3aed"},
            {fill: "#fffbeb", stroke: "#d97706"},
        ];
        for (let i = 0; i < steps.length; i++) {
            const isLast = i === steps.length - 1;
            const style = isLast ? {fill: "#ecfdf5", stroke: "#059669"} : palette[i % palette.length];
            const node = board.addMindmapNode({
                label: `${i + 1}. ${steps[i]}`,
                parentId: prevId,
                fill: style.fill,
                stroke: style.stroke,
            });
            if (node.connectorPath) edgeCount++;
            prevId = node.id;
        }

        board.autoLayout({horizontalGap: 84, verticalGap: 32, startX: 64, startY: 80});
        const svg = board.exportSvg();
        const nodeCount = 1 + steps.length;

        if (spec.header.projectId && this.workspace.getProject(spec.header.projectId)) {
            this.workspace.linkUnitToProject(spec.header.projectId, targetBoardId);
        }

        const embedSectionId =
            options.embedInSectionId?.trim() || sourceSectionId || spec.sections[0]?.sectionId || "";
        const existingEmbed = spec.embeds.find(e => e.targetKind === "board" && e.targetUnitId === targetBoardId);

        let embedId: string;
        if (existingEmbed) {
            this.updateEmbed(existingEmbed.embedId, {
                sectionId: embedSectionId || existingEmbed.sectionId,
                viewMode: "svg",
                title: boardTitle,
                caption: `${nodeCount} nodes · ${edgeCount} edges`,
                cachedSnapshot: {kind: "board", cardCount: nodeCount, edgeCount, svg},
            });
            embedId = existingEmbed.embedId;
        } else {
            const created = this.addEmbed({
                sectionId: embedSectionId,
                targetKind: "board",
                targetUnitId: targetBoardId,
                viewMode: "svg",
                title: boardTitle,
                caption: `${nodeCount} nodes · ${edgeCount} edges`,
                cachedSnapshot: {kind: "board", cardCount: nodeCount, edgeCount, svg},
            });
            embedId = created.embedId;
        }

        this.refreshEmbeds();

        return {
            boardUnitId: targetBoardId,
            nodeCount,
            edgeCount,
            embedId,
            svg,
        };
    }

    buildAgentPromptBundle(options: {includeMcpInstructions?: boolean} = {}): SpecAgentPromptBundle {
        const spec = this.getSpec();
        const lint = this.lint();
        const clarifications = this.getClarificationQuestions();
        const project = spec.header.projectId ? this.workspace.getProject(spec.header.projectId) : null;
        const includeMcp = options.includeMcpInstructions !== false;

        const constitution = Array.isArray(project?.constitution) ? project.constitution.filter(Boolean) : [];
        const projectNonGoals = Array.isArray(project?.nonGoals) ? project.nonGoals.filter(Boolean) : [];
        const nonGoalsSection = spec.sections.find(s => s.sectionKey === "non_goals" && s.body.trim().length > 0);

        // Collect all linked live 6-app assets (embeds + header links)
        const assetMap = new Map<
            string,
            {unitId: string; kind: string; title: string; viewMode: string; cachedSnapshot?: unknown}
        >();
        for (const emb of spec.embeds) {
            if (!emb.targetUnitId) continue;
            assetMap.set(emb.targetUnitId, {
                unitId: emb.targetUnitId,
                kind: emb.targetKind,
                title: emb.title || this.workspace.getUnitMeta(emb.targetUnitId)?.title || emb.targetUnitId,
                viewMode: emb.viewMode,
                ...(emb.cachedSnapshot !== undefined ? {cachedSnapshot: emb.cachedSnapshot} : {}),
            });
        }
        const addHeaderLink = (unitId: string, fallbackKind: string, defaultMode: string) => {
            if (!unitId || assetMap.has(unitId)) return;
            const meta = this.workspace.getUnitMeta(unitId);
            assetMap.set(unitId, {
                unitId,
                kind: meta?.kind === "slide" && unitId.startsWith("board-") ? "board" : meta?.kind ?? fallbackKind,
                title: meta?.title || unitId,
                viewMode: defaultMode,
            });
        };
        addHeaderLink(spec.header.linkedSheetUnitId, "sheet", "kpi_card");
        addHeaderLink(spec.header.linkedDbUnitId, "database", "kanban");
        addHeaderLink(spec.header.linkedDeckUnitId, "slide", "strip");
        const linkedAssets = [...assetMap.values()];

        const lines: string[] = [];
        lines.push(`# SDD Agent Implementation Bundle: ${spec.header.specKey} — ${spec.header.title}`);
        lines.push("");

        if (project) {
            lines.push(`## Project Context: ${project.name} (\`${project.key}\`)`);
            lines.push(
                `- **Status**: \`${project.status}\` · **Owner**: ${project.owner || "Unassigned"} · **Target Release**: ${project.targetRelease || "TBD"}`,
            );
            if (project.description.trim()) {
                lines.push(`- **Description**: ${project.description.trim()}`);
            }
            lines.push("");

            if (constitution.length > 0) {
                lines.push("### Project Constitution (Non-Negotiable Guardrails)");
                for (const rule of constitution) {
                    lines.push(`- [MUST] ${rule}`);
                }
                lines.push("");
            }
        }

        if (projectNonGoals.length > 0 || nonGoalsSection) {
            lines.push("### Non-Goals (Out of Scope)");
            for (const ng of projectNonGoals) {
                lines.push(`- ${ng}`);
            }
            if (nonGoalsSection) {
                lines.push(formatBindingDisplay(nonGoalsSection.body.trim()));
            }
            lines.push("");
        }

        lines.push("## Spec Header");
        lines.push(
            `- **Spec Key**: \`${spec.header.specKey}\` · **Unit ID**: \`${this.unit.id}\` · **Template**: \`${spec.header.templateKind}\``,
        );
        lines.push(
            `- **Status**: \`${spec.header.status}\` · **Priority**: \`${spec.header.priority}\` · **Readiness Score**: **${lint.readinessScore}/100**`,
        );
        if (spec.header.owner || spec.header.targetRelease) {
            lines.push(
                `- **Owner**: ${spec.header.owner || "Unassigned"} · **Target Release**: ${spec.header.targetRelease || "Unset"}`,
            );
        }
        if (spec.header.summary.trim()) {
            lines.push(`- **Summary**: ${formatBindingDisplay(spec.header.summary.trim())}`);
        }
        lines.push("");

        const filledSections = spec.sections.filter(s => s.body.trim().length > 0 && s.sectionKey !== "non_goals");
        if (filledSections.length > 0) {
            lines.push("## Specification Sections");
            for (const sec of filledSections) {
                lines.push(`### ${sec.title}`);
                lines.push(formatBindingDisplay(sec.body.trim()));
                lines.push("");
            }
        }

        const activeReqs = spec.requirements.filter(r => r.status !== "cut");
        lines.push(`## Requirements (${activeReqs.length} active)`);
        if (activeReqs.length === 0) {
            lines.push("_(No active requirements defined yet.)_");
        } else {
            for (const req of activeReqs) {
                lines.push(`### ${req.reqId} [${req.priority}] ${req.title} (\`${req.status}\`)`);
                if (req.userStory.trim()) lines.push(`- **User Story**: ${req.userStory.trim()}`);
                if (req.owner.trim()) lines.push(`- **Owner**: ${req.owner.trim()}`);
                if (req.linkedDbUnitId && req.linkedDbRecordId) {
                    lines.push(`- **Execution Task**: \`${req.linkedDbUnitId}#${req.linkedDbRecordId}\``);
                }
                if (req.linkedKpiRef.trim()) lines.push(`- **KPI Ref**: \`${req.linkedKpiRef.trim()}\``);
                if (req.acceptanceCriteria.length > 0) {
                    lines.push("- **Acceptance Criteria (Given / When / Then)**:");
                    for (const ac of req.acceptanceCriteria) {
                        lines.push(`  - [${ac.done ? "x" : " "}] ${ac.text}`);
                    }
                } else {
                    lines.push("- **Acceptance Criteria**: _(Missing — clarify before implementation)_");
                }
            }
        }
        lines.push("");

        const relevantDecisions = spec.decisions.filter(d => d.status === "accepted" || d.status === "proposed");
        if (relevantDecisions.length > 0) {
            lines.push("## Architecture & Key Decisions");
            for (const dec of relevantDecisions) {
                lines.push(`- **${dec.decisionId} [${dec.status}] ${dec.title}**: ${dec.decision || dec.context || "(pending)"}`);
                if (dec.consequences.trim()) lines.push(`  - Consequences: ${dec.consequences.trim()}`);
            }
            lines.push("");
        }

        if (linkedAssets.length > 0) {
            lines.push("## Linked Live 6-App Workspace Assets");
            for (const asset of linkedAssets) {
                let snapSummary = "";
                if (asset.cachedSnapshot && typeof asset.cachedSnapshot === "object") {
                    const snap = asset.cachedSnapshot as Record<string, unknown>;
                    if (snap.kind === "sheet" && Array.isArray(snap.preview) && snap.preview.length > 0) {
                        const kpis = (snap.preview as Array<{ref: string; value: string}>)
                            .slice(0, 4)
                            .map(c => `${c.ref}=${c.value}`)
                            .join(", ");
                        snapSummary = ` — KPIs: ${kpis}`;
                    } else if (snap.kind === "database") {
                        snapSummary = ` — ${snap.recordCount ?? 0} records`;
                    } else if (snap.kind === "board") {
                        snapSummary = ` — ${snap.cardCount ?? 0} diagram nodes (SVG cached)`;
                    } else if (snap.kind === "slide") {
                        snapSummary = ` — ${snap.slideCount ?? 0} slides`;
                    } else if (snap.kind === "notebook") {
                        snapSummary = ` — ${snap.cellCount ?? 0} cells`;
                    }
                }
                lines.push(`- **[${asset.kind}]** \`${asset.unitId}\` — ${asset.title} (\`${asset.viewMode}\`)${snapSummary}`);
            }
            lines.push("");
        }

        if (clarifications.length > 0 || lint.issues.length > 0) {
            lines.push("## Open Clarifications & Lint Warnings");
            for (const q of clarifications.slice(0, 10)) {
                lines.push(`- **[${q.severity.toUpperCase()} · ${q.category}]** (${q.id}): ${q.question}`);
            }
            const extraIssues = lint.issues.filter(
                i => i.code === "SPEC_STALE_SIGNOFF" || i.code === "SPEC_BROKEN_EMBED" || i.code === "SPEC_STALE_BINDING",
            );
            for (const iss of extraIssues) {
                lines.push(`- **[LINT · ${iss.code}]** ${iss.message}`);
            }
            lines.push("");
        }

        const mcpSteps = [
            `Call \`office_connect\` and \`spec_read\` with \`unitId: "${this.unit.id}"\` to verify the latest CRDT spec revision before editing.`,
            `After implementing or updating any \`REQ-xxx\`, run \`spec_req_sync_db\` to sync status back to the linked execution Database.`,
            `Use \`worktree_propose\` to stage workspace mutations in an isolated Office Worktree, inspect diffs/lint, and merge cleanly.`,
        ];

        if (includeMcp) {
            lines.push("## MCP Verification Loop");
            for (let i = 0; i < mcpSteps.length; i++) {
                lines.push(`${i + 1}. ${mcpSteps[i]}`);
            }
            lines.push("");
        }

        const json: Record<string, unknown> = {
            project: project
                ? {
                      id: project.id,
                      key: project.key,
                      name: project.name,
                      status: project.status,
                      owner: project.owner,
                      targetRelease: project.targetRelease,
                      constitution,
                      nonGoals: projectNonGoals,
                  }
                : null,
            spec: {
                unitId: this.unit.id,
                specKey: spec.header.specKey,
                title: spec.header.title,
                summary: spec.header.summary,
                templateKind: spec.header.templateKind,
                status: spec.header.status,
                priority: spec.header.priority,
                owner: spec.header.owner,
                targetRelease: spec.header.targetRelease,
                readinessScore: lint.readinessScore,
                breakdown: lint.breakdown,
            },
            sections: spec.sections.map(s => ({
                sectionId: s.sectionId,
                sectionKey: s.sectionKey,
                title: s.title,
                body: s.body,
                required: s.required,
            })),
            requirements: activeReqs,
            decisions: relevantDecisions,
            linkedAssets,
            openClarifications: clarifications,
            lintIssues: lint.issues,
            ...(includeMcp ? {mcpVerificationLoop: mcpSteps} : {}),
        };

        return {
            markdown: lines.join("\n").trim(),
            json,
        };
    }

    autoFixMissingSections(): number {
        const spec = this.getSpec();
        const blueprint = getBlueprintFor(spec.header.templateKind);
        const existingKeys = new Set(spec.sections.map(s => s.sectionKey));
        let added = 0;

        for (let idx = 0; idx < blueprint.sections.length; idx++) {
            const tplSec = blueprint.sections[idx];
            if (!tplSec.required || existingKeys.has(tplSec.sectionKey)) continue;
            this.upsertSection({
                sectionId: `sec-${tplSec.sectionKey}`,
                sectionKey: tplSec.sectionKey,
                title: tplSec.title,
                body: tplSec.defaultBody ?? "",
                guidance: tplSec.guidance,
                required: true,
                collapsed: false,
                order: idx,
            });
            added++;
        }
        return added;
    }

    syncToDatabase(dbUnitId?: string): {
        dbUnitId: string;
        createdCount: number;
        updatedCount: number;
        syncedReqIds: string[];
    } {
        const spec = this.getSpec();
        const project = spec.header.projectId ? this.workspace.getProject(spec.header.projectId) : null;
        const targetDbId =
            dbUnitId?.trim() ||
            spec.header.linkedDbUnitId.trim() ||
            project?.defaultDbUnitId?.trim() ||
            `db-${this.unit.id.replace(/^spec-/, "")}`;

        if (!this.workspace.getUnitMeta(targetDbId)) {
            this.workspace.createUnit({
                id: targetDbId,
                kind: "database",
                title: `${spec.header.title} · 실행 태스크`,
            });
        }
        const dbUnit = this.workspace.openUnit(targetDbId);
        if (!(dbUnit instanceof DocUnit) || dbUnit.kind !== "database") {
            throw new Error(`Target unit ${targetDbId} is not a Database unit`);
        }

        const db = new DatabaseFacade(this.workspace, dbUnit);
        db.ensureInitialized();
        let dbSpec = db.getSpec();

        // Ensure traceability columns exist in the target Database
        const ensureCol = (id: string, name: string, type: DatabaseColumn["type"], width = 130) => {
            if (!dbSpec.columns.some(c => c.id === id)) {
                db.addColumn({id, name, type, width, required: false});
                dbSpec = db.getSpec();
            }
        };
        ensureCol("c-spec-id", "기획서 ID", "text", 140);
        ensureCol("c-req-id", "요구사항 ID", "text", 120);
        ensureCol("c-project-id", "프로젝트 ID", "text", 140);

        const titleCol = dbSpec.columns.find(c => c.id === "c-title") ?? dbSpec.columns.find(c => c.type === "text");
        const statusCol = dbSpec.columns.find(c => c.id === "c-status") ?? dbSpec.columns.find(c => c.type === "select");
        const ownerCol = dbSpec.columns.find(c => c.id === "c-owner") ?? dbSpec.columns.find(c => c.type === "person");
        const priorityCol = dbSpec.columns.find(c => c.id === "c-priority");

        let createdCount = 0;
        let updatedCount = 0;
        const syncedReqIds: string[] = [];

        for (const req of spec.requirements) {
            if (req.status === "cut") continue;
            dbSpec = db.getSpec();

            const existingRec =
                (req.linkedDbUnitId === targetDbId && req.linkedDbRecordId
                    ? dbSpec.records.find(r => r.id === req.linkedDbRecordId)
                    : undefined) ??
                dbSpec.records.find(
                    r => r.values["c-spec-id"] === this.unit.id && r.values["c-req-id"] === req.reqId,
                );

            let effectiveReqStatus: SpecReqStatus = req.status;
            let effectiveDbStatus = reqStatusToDbStatus(req.status);

            if (existingRec && statusCol) {
                const currentDbStatus = String(existingRec.values[statusCol.id] ?? "").trim();
                const lastSyncedDbStatus = String(existingRec.values["_specSyncedDbStatus"] ?? "").trim();
                const lastSyncedReqStatus = String(existingRec.values["_specSyncedReqStatus"] ?? "").trim();

                const dbChanged = Boolean(currentDbStatus && lastSyncedDbStatus && currentDbStatus !== lastSyncedDbStatus);
                const specChanged = Boolean(lastSyncedReqStatus && req.status !== lastSyncedReqStatus);

                if (dbChanged && !specChanged) {
                    // Pull DB status change back into Spec requirement
                    effectiveReqStatus = dbStatusToReqStatus(currentDbStatus, req.status);
                    effectiveDbStatus = currentDbStatus;
                } else {
                    // Push Spec status into DB
                    effectiveDbStatus = reqStatusToDbStatus(req.status);
                }
            }

            const values: Record<string, unknown> = {
                "c-spec-id": this.unit.id,
                "c-req-id": req.reqId,
                "c-project-id": spec.header.projectId,
                _specSyncedDbStatus: effectiveDbStatus,
                _specSyncedReqStatus: effectiveReqStatus,
            };
            if (titleCol) values[titleCol.id] = `[${req.reqId}] ${req.title}`;
            if (statusCol) values[statusCol.id] = effectiveDbStatus;
            if (ownerCol && req.owner) values[ownerCol.id] = req.owner;
            if (priorityCol) values[priorityCol.id] = reqPriorityToDbValue(req.priority, priorityCol);

            let recordId: string;
            if (existingRec) {
                const updatedRec = db.updateRecord(existingRec.id, values);
                recordId = updatedRec.id;
                updatedCount++;
            } else {
                const createdRec = db.addRecord(values);
                recordId = createdRec.id;
                createdCount++;
            }

            if (
                req.linkedDbUnitId !== targetDbId ||
                req.linkedDbRecordId !== recordId ||
                req.status !== effectiveReqStatus
            ) {
                this.upsertRequirement({
                    reqId: req.reqId,
                    linkedDbUnitId: targetDbId,
                    linkedDbRecordId: recordId,
                    status: effectiveReqStatus,
                });
            }
            syncedReqIds.push(req.reqId);
        }

        if (spec.header.linkedDbUnitId !== targetDbId) {
            this.setHeader({linkedDbUnitId: targetDbId});
        }
        if (spec.header.projectId && this.workspace.getProject(spec.header.projectId)) {
            this.workspace.linkUnitToProject(spec.header.projectId, targetDbId);
        }

        return {
            dbUnitId: targetDbId,
            createdCount,
            updatedCount,
            syncedReqIds,
        };
    }

    generateDeck(
        slideUnitId?: string,
        options: {replace?: boolean} = {},
    ): {slideUnitId: string; slideCount: number} {
        const spec = this.getSpec();
        const lintReport = this.lint();
        const project = spec.header.projectId ? this.workspace.getProject(spec.header.projectId) : null;
        const targetSlideId =
            slideUnitId?.trim() ||
            spec.header.linkedDeckUnitId.trim() ||
            project?.defaultSlideUnitId?.trim() ||
            `slide-${this.unit.id.replace(/^spec-/, "")}`;

        if (!this.workspace.getUnitMeta(targetSlideId)) {
            this.workspace.createUnit({
                id: targetSlideId,
                kind: "slide",
                title: `${spec.header.title} · 요약 덱`,
            });
        }
        const slideUnit = this.workspace.openUnit(targetSlideId);
        if (!(slideUnit instanceof DocUnit) || slideUnit.kind !== "slide") {
            throw new Error(`Target unit ${targetSlideId} is not a Slide unit`);
        }

        const oldChildCount = slideUnit.readModel().children?.length ?? 0;

        // Local Swiss-Minimal deck helpers (strictly within OFFICE_SLIDE_SCHEMA)
        const createDeckTextBox = (cfg: {
            text: string;
            frame: {x: number; y: number; width: number; height: number; z?: number};
            fontSize: number;
            textColor?: string;
            textAlign?: "left" | "center" | "right";
            bold?: boolean;
        }): NodeJSON => {
            const node = createTextBoxNode({
                text: cfg.text,
                frame: cfg.frame,
                bold: cfg.bold,
            });
            node.attrs = {
                ...(node.attrs ?? {}),
                fontSize: cfg.fontSize,
                textAlign: cfg.textAlign ?? "left",
                textColor: cfg.textColor ?? "#18181b",
            };
            return node;
        };

        const truncateDeckText = (raw: string, maxChars: number): string => {
            const normalized = raw.replace(/\r\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
            if (normalized.length <= maxChars) return normalized;
            // Avoid truncating in the middle of a {{...}} live binding token
            const cut = normalized.slice(0, maxChars - 1);
            const openIdx = cut.lastIndexOf("{{");
            const closeIdx = cut.lastIndexOf("}}");
            if (openIdx > closeIdx) {
                const tokenEnd = normalized.indexOf("}}", openIdx);
                if (tokenEnd !== -1 && tokenEnd < maxChars + 48) {
                    return `${normalized.slice(0, tokenEnd + 2)}…`;
                }
            }
            return `${cut.trimEnd()}…`;
        };

        const specStatusLabels: Record<SpecStatus, string> = {
            draft: "초안",
            in_review: "검토 중",
            approved: "승인 완료",
            in_progress: "진행 중",
            shipped: "출시 완료",
            archived: "보관",
        };
        const reqStatusLabels: Record<SpecReqStatus, string> = {
            draft: "초안",
            ready: "준비 완료",
            in_progress: "개발 중",
            implemented: "구현 완료",
            verified: "검증 완료",
            cut: "제외",
        };
        const decisionStatusLabels: Record<SpecDecisionStatus, string> = {
            proposed: "제안됨",
            accepted: "확정",
            superseded: "대체됨",
            rejected: "반려",
        };
        const signoffStatusLabels: Record<SpecSignoffStatus, string> = {
            approved: "승인 완료",
            pending: "검토 대기",
            changes_requested: "수정 요청",
            waived: "면제",
        };

        // Slide 1: Executive Cover
        const coverMetaColumns: Array<{label: string; value: string; accent?: string}> = [
            {label: "담당 오너", value: spec.header.owner || "미지정"},
            {label: "목표 릴리즈", value: spec.header.targetRelease || "미정"},
            {label: "문서 상태", value: specStatusLabels[spec.header.status] ?? spec.header.status},
            {
                label: "Readiness Score",
                value: `${lintReport.readinessScore}%`,
                accent: lintReport.readinessScore >= 80 ? "#16a34a" : "#18181b",
            },
        ];

        const coverObjects: NodeJSON[] = [
            createShapeNode({
                kind: "rectangle",
                frame: {x: 0, y: 0, width: 1280, height: 6, z: 1},
                fill: "#18181b",
                stroke: "#18181b",
                strokeWidth: 0,
                radius: 0,
                label: "",
            }),
            createDeckTextBox({
                text: `${spec.header.specKey}  ·  ${spec.header.templateKind.toUpperCase()}  ·  ${spec.header.priority}`,
                frame: {x: 80, y: 96, width: 820, height: 36, z: 10},
                fontSize: 14,
                textColor: "#71717a",
                bold: true,
            }),
            createDeckTextBox({
                text: truncateDeckText(spec.header.title, 70),
                frame: {x: 80, y: 152, width: 1120, height: 116, z: 11},
                fontSize: 42,
                textColor: "#18181b",
                bold: true,
            }),
            createDeckTextBox({
                text: truncateDeckText(
                    spec.header.summary ||
                        `담당 오너: ${spec.header.owner || "미지정"} · 목표 릴리즈: ${spec.header.targetRelease || "미정"}`,
                    220,
                ),
                frame: {x: 80, y: 288, width: 1040, height: 120, z: 12},
                fontSize: 19,
                textColor: "#52525b",
            }),
            createShapeNode({
                kind: "rectangle",
                frame: {x: 80, y: 520, width: 1120, height: 108, z: 4},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
                label: "",
            }),
        ];

        coverMetaColumns.forEach((col, idx) => {
            const colX = 108 + idx * 272;
            coverObjects.push(
                createDeckTextBox({
                    text: col.label,
                    frame: {x: colX, y: 536, width: 248, height: 30, z: 13 + idx * 2},
                    fontSize: 13,
                    textColor: "#71717a",
                }),
                createDeckTextBox({
                    text: truncateDeckText(col.value, 22),
                    frame: {x: colX, y: 568, width: 248, height: 44, z: 14 + idx * 2},
                    fontSize: 20,
                    textColor: col.accent ?? "#18181b",
                    bold: true,
                }),
            );
        });

        appendSlide(slideUnit, {
            title: spec.header.title,
            background: "#ffffff",
            notes: `Spec Studio (${this.unit.id} · ${spec.header.specKey})에서 자동 생성된 표지 슬라이드`,
            objects: coverObjects,
        });

        // Slide 2: Problem & KPIs
        const problemSec =
            spec.sections.find(
                s =>
                    s.sectionKey === "overview" ||
                    s.sectionKey === "context" ||
                    s.sectionKey === "executive_summary" ||
                    s.sectionKey === "positioning",
            ) ?? spec.sections[0];
        const kpiSec =
            spec.sections.find(s => s.sectionKey === "goals_kpis" || s.sectionKey === "security_perf") ??
            spec.sections[1];

        const problemBody = truncateDeckText(problemSec?.body || "내용을 입력해 주세요.", 320);
        const kpiBody = truncateDeckText(kpiSec?.body || "KPI 목표를 입력해 주세요.", 320);
        const kpiBindingTokens = (kpiSec?.body ?? "").match(new RegExp(BINDING_TOKEN_RE.source, "g")) ?? [];

        const slide2Objects: NodeJSON[] = [
            createDeckTextBox({
                text: "문제 정의 및 핵심 KPI",
                frame: {x: 80, y: 52, width: 1120, height: 56, z: 10},
                fontSize: 28,
                textColor: "#18181b",
                bold: true,
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 80, y: 118, width: 1120, height: 4, z: 2},
                fill: "#e4e4e7",
                stroke: "#e4e4e7",
                strokeWidth: 2,
                label: "",
            }),
            // Left card (Problem)
            createShapeNode({
                kind: "rectangle",
                frame: {x: 80, y: 152, width: 540, height: 484, z: 2},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
                label: "",
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 80, y: 152, width: 540, height: 6, z: 5},
                fill: "#18181b",
                stroke: "#18181b",
                strokeWidth: 4,
                label: "",
            }),
            createDeckTextBox({
                text: truncateDeckText(problemSec?.title ?? "문제 정의", 42),
                frame: {x: 108, y: 180, width: 484, height: 42, z: 11},
                fontSize: 20,
                textColor: "#18181b",
                bold: true,
            }),
            createDeckTextBox({
                text: problemBody,
                frame: {x: 108, y: 236, width: 484, height: 372, z: 12},
                fontSize: 16,
                textColor: "#3f3f46",
            }),
            // Right card (KPIs)
            createShapeNode({
                kind: "rectangle",
                frame: {x: 660, y: 152, width: 540, height: 484, z: 3},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 1,
                radius: 10,
                label: "",
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 660, y: 152, width: 540, height: 6, z: 6},
                fill: "#2563eb",
                stroke: "#2563eb",
                strokeWidth: 4,
                label: "",
            }),
            createDeckTextBox({
                text: truncateDeckText(kpiSec?.title ?? "핵심 KPI", 42),
                frame: {x: 688, y: 180, width: 484, height: 42, z: 13},
                fontSize: 20,
                textColor: "#18181b",
                bold: true,
            }),
            createDeckTextBox({
                text: kpiBody,
                frame: {x: 688, y: 236, width: 484, height: 372, z: 14},
                fontSize: 16,
                textColor: "#3f3f46",
            }),
        ];

        // Non-visual live-binding index shape for backward compatibility with shape-label binding queries
        if (kpiBindingTokens.length > 0) {
            const bindingIndexShape = createShapeNode({
                kind: "rectangle",
                frame: {x: 660, y: 152, width: 540, height: 484, z: 1},
                fill: "#fafafa",
                stroke: "#e4e4e7",
                strokeWidth: 0,
                label: kpiBindingTokens.join(" · "),
            });
            bindingIndexShape.attrs = {
                ...(bindingIndexShape.attrs ?? {}),
                hidden: true,
                locked: true,
            };
            slide2Objects.push(bindingIndexShape);
        }

        appendSlide(slideUnit, {
            title: "문제 정의 및 핵심 KPI",
            background: "#ffffff",
            notes: "기획서 배경 및 정량 KPI 요약",
            objects: slide2Objects,
        });

        // Slide 3: Core Requirements
        const activeReqs = spec.requirements
            .filter(r => r.status !== "cut")
            .sort((a, b) => a.priority.localeCompare(b.priority));
        const topReqs = activeReqs.slice(0, 4);
        const reqObjects: NodeJSON[] = [
            createDeckTextBox({
                text: `핵심 요구사항 (${activeReqs.length}건)`,
                frame: {x: 80, y: 52, width: 1120, height: 56, z: 10},
                fontSize: 28,
                textColor: "#18181b",
                bold: true,
            }),
            createShapeNode({
                kind: "line",
                frame: {x: 80, y: 118, width: 1120, height: 4, z: 2},
                fill: "#e4e4e7",
                stroke: "#e4e4e7",
                strokeWidth: 2,
                label: "",
            }),
        ];

        if (topReqs.length > 0) {
            const count = topReqs.length;
            const gap = 20;
            const cardW = Math.floor((1120 - gap * (count - 1)) / count);
            const padX = 20;
            const innerW = Math.max(120, cardW - padX * 2);
            topReqs.forEach((req, idx) => {
                const cardX = 80 + idx * (cardW + gap);
                const doneAc = req.acceptanceCriteria.filter(ac => ac.done).length;
                const stripeColor = req.priority === "P0" ? "#18181b" : "#71717a";
                const reqStatusLabel = reqStatusLabels[req.status] ?? req.status;

                reqObjects.push(
                    createShapeNode({
                        kind: "rectangle",
                        frame: {x: cardX, y: 152, width: cardW, height: 484, z: 2 + idx},
                        fill: "#fafafa",
                        stroke: "#e4e4e7",
                        strokeWidth: 1,
                        radius: 10,
                        label: "",
                    }),
                    createShapeNode({
                        kind: "line",
                        frame: {x: cardX, y: 152, width: cardW, height: 6, z: 6 + idx},
                        fill: stripeColor,
                        stroke: stripeColor,
                        strokeWidth: 4,
                        label: "",
                    }),
                    createDeckTextBox({
                        text: `${req.reqId}  ·  ${req.priority}`,
                        frame: {x: cardX + padX, y: 178, width: innerW, height: 32, z: 12 + idx * 3},
                        fontSize: 13,
                        textColor: "#71717a",
                        bold: true,
                    }),
                    createDeckTextBox({
                        text: truncateDeckText(req.title, count >= 4 ? 54 : 76),
                        frame: {x: cardX + padX, y: 218, width: innerW, height: 112, z: 13 + idx * 3},
                        fontSize: count >= 4 ? 17 : 19,
                        textColor: "#18181b",
                        bold: true,
                    }),
                    createDeckTextBox({
                        text: `상태: ${reqStatusLabel}\n인수 조건: ${doneAc}/${req.acceptanceCriteria.length}\n담당: ${req.owner || "미지정"}`,
                        frame: {x: cardX + padX, y: 356, width: innerW, height: 244, z: 14 + idx * 3},
                        fontSize: 14,
                        textColor: "#52525b",
                    }),
                );
            });
        } else {
            reqObjects.push(
                createShapeNode({
                    kind: "rectangle",
                    frame: {x: 80, y: 152, width: 1120, height: 220, z: 2},
                    fill: "#fafafa",
                    stroke: "#e4e4e7",
                    strokeWidth: 1,
                    radius: 10,
                    label: "",
                }),
                createDeckTextBox({
                    text: "등록된 요구사항이 없습니다. Spec Studio에서 REQ 항목을 추가해 주세요.",
                    frame: {x: 112, y: 232, width: 1056, height: 64, z: 11},
                    fontSize: 18,
                    textColor: "#71717a",
                }),
            );
        }

        appendSlide(slideUnit, {
            title: "핵심 요구사항",
            background: "#ffffff",
            notes: `총 ${activeReqs.length}개 활성 요구사항 중 상위 ${topReqs.length}건 요약`,
            objects: reqObjects,
        });

        // Slide 4: Decisions & Sign-offs
        const decisionJoiner = spec.decisions.length >= 4 ? "\n" : "\n\n";
        const decisionLines =
            spec.decisions.length > 0
                ? spec.decisions
                      .slice(0, 5)
                      .map(d => {
                          const st = decisionStatusLabels[d.status] ?? d.status;
                          const title = truncateDeckText(d.title, 44);
                          const detail = d.decision ? truncateDeckText(d.decision, 56) : "";
                          return `• ${d.decisionId} [${st}] ${title}${detail ? `\n   ${detail}` : ""}`;
                      })
                      .join(decisionJoiner)
                : "등록된 의사결정 로그가 없습니다.";

        const allApproved =
            spec.signoffs.length > 0 &&
            spec.signoffs.every(s => s.status === "approved" || s.status === "waived");
        const signoffJoiner = spec.signoffs.length > 5 ? "\n" : "\n\n";
        const signoffLines =
            spec.signoffs.length > 0
                ? spec.signoffs
                      .map(s => {
                          const st = signoffStatusLabels[s.status] ?? s.status;
                          const mark =
                              s.status === "approved" ? "✓" : s.status === "changes_requested" ? "!" : "○";
                          return `${mark} ${s.role} · ${st}${s.reviewer ? ` (${s.reviewer})` : ""}`;
                      })
                      .join(signoffJoiner)
                : "승인자 슬롯이 없습니다.";

        appendSlide(slideUnit, {
            title: "의사결정 및 승인 현황",
            background: "#ffffff",
            notes: `Readiness ${lintReport.readinessScore}% · Decisions ${spec.decisions.length} · Signoffs ${spec.signoffs.length}`,
            objects: [
                createDeckTextBox({
                    text: `의사결정 및 승인 현황 · Readiness ${lintReport.readinessScore}%`,
                    frame: {x: 80, y: 52, width: 1120, height: 56, z: 10},
                    fontSize: 28,
                    textColor: "#18181b",
                    bold: true,
                }),
                createShapeNode({
                    kind: "line",
                    frame: {x: 80, y: 118, width: 1120, height: 4, z: 2},
                    fill: "#e4e4e7",
                    stroke: "#e4e4e7",
                    strokeWidth: 2,
                    label: "",
                }),
                // Left card: ADR Decisions
                createShapeNode({
                    kind: "rectangle",
                    frame: {x: 80, y: 152, width: 640, height: 484, z: 2},
                    fill: "#fafafa",
                    stroke: "#e4e4e7",
                    strokeWidth: 1,
                    radius: 10,
                    label: "",
                }),
                createShapeNode({
                    kind: "line",
                    frame: {x: 80, y: 152, width: 640, height: 6, z: 5},
                    fill: "#18181b",
                    stroke: "#18181b",
                    strokeWidth: 4,
                    label: "",
                }),
                createDeckTextBox({
                    text: "주요 의사결정 (ADR)",
                    frame: {x: 108, y: 180, width: 584, height: 42, z: 11},
                    fontSize: 20,
                    textColor: "#18181b",
                    bold: true,
                }),
                createDeckTextBox({
                    text: decisionLines,
                    frame: {x: 108, y: 236, width: 584, height: 372, z: 12},
                    fontSize: 15,
                    textColor: "#3f3f46",
                }),
                // Right card: Sign-offs
                createShapeNode({
                    kind: "rectangle",
                    frame: {x: 756, y: 152, width: 444, height: 484, z: 3},
                    fill: "#fafafa",
                    stroke: "#e4e4e7",
                    strokeWidth: 1,
                    radius: 10,
                    label: "",
                }),
                createShapeNode({
                    kind: "line",
                    frame: {x: 756, y: 152, width: 444, height: 6, z: 6},
                    fill: allApproved ? "#16a34a" : "#18181b",
                    stroke: allApproved ? "#16a34a" : "#18181b",
                    strokeWidth: 4,
                    label: "",
                }),
                createDeckTextBox({
                    text: "승인 게이트 (Sign-offs)",
                    frame: {x: 784, y: 180, width: 388, height: 42, z: 13},
                    fontSize: 20,
                    textColor: "#18181b",
                    bold: true,
                }),
                createDeckTextBox({
                    text: signoffLines,
                    frame: {x: 784, y: 236, width: 388, height: 372, z: 14},
                    fontSize: 16,
                    textColor: "#3f3f46",
                }),
            ],
        });

        if (options.replace && oldChildCount > 0) {
            slideUnit.edit([{op: "delete", at: [0], count: oldChildCount}]);
        }

        // Resolve any live {{sheet!...}} / {{nb!...}} bindings copied into the deck
        syncCrossUnitBindings(this.workspace, targetSlideId);

        if (spec.header.linkedDeckUnitId !== targetSlideId) {
            this.setHeader({linkedDeckUnitId: targetSlideId});
        }
        if (spec.header.projectId && this.workspace.getProject(spec.header.projectId)) {
            this.workspace.linkUnitToProject(spec.header.projectId, targetSlideId);
        }

        return {
            slideUnitId: targetSlideId,
            slideCount: extractSlideDeck(slideUnit).length,
        };
    }

    exportMarkdown(): string {
        const spec = this.getSpec();
        const lines: string[] = [];

        lines.push(`# ${spec.header.title}`);
        lines.push("");
        lines.push(
            `> **${spec.header.specKey}** · Template: \`${spec.header.templateKind}\` · Status: \`${spec.header.status}\` · Priority: \`${spec.header.priority}\` · Owner: ${spec.header.owner || "미지정"} · Release: ${spec.header.targetRelease || "미정"}`,
        );
        if (spec.header.summary.trim()) {
            lines.push("");
            lines.push(spec.header.summary.trim());
        }
        if (spec.header.tags.length > 0) {
            lines.push("");
            lines.push(`Tags: ${spec.header.tags.map(t => `\`#${t}\``).join(" ")}`);
        }

        for (const sec of spec.sections) {
            lines.push("");
            lines.push(`## ${sec.title}`);
            lines.push("");
            lines.push(sec.body.trim() ? formatBindingDisplay(sec.body.trim()) : "_(작성 예정)_");
        }

        if (spec.requirements.length > 0) {
            lines.push("");
            lines.push("## 요구사항 목록 (Requirements)");
            for (const req of spec.requirements) {
                lines.push("");
                lines.push(`### ${req.reqId} [${req.priority}] ${req.title} (${req.status})`);
                if (req.userStory.trim()) lines.push(`- **User Story**: ${req.userStory.trim()}`);
                if (req.owner.trim()) lines.push(`- **Owner**: ${req.owner.trim()}`);
                if (req.linkedDbUnitId && req.linkedDbRecordId) {
                    lines.push(`- **Linked Task**: \`${req.linkedDbUnitId}#${req.linkedDbRecordId}\``);
                }
                if (req.linkedKpiRef.trim()) lines.push(`- **KPI Ref**: \`${req.linkedKpiRef.trim()}\``);
                if (req.acceptanceCriteria.length > 0) {
                    lines.push("- **Acceptance Criteria**:");
                    for (const ac of req.acceptanceCriteria) {
                        lines.push(`  - [${ac.done ? "x" : " "}] ${ac.text}`);
                    }
                }
            }
        }

        if (spec.embeds.length > 0) {
            lines.push("");
            lines.push("## 연결된 워크스페이스 자산 (Embedded Units)");
            lines.push("");
            lines.push("| Kind | Unit ID | Title | View Mode |");
            lines.push("| --- | --- | --- | --- |");
            for (const emb of spec.embeds) {
                lines.push(`| ${emb.targetKind} | \`${emb.targetUnitId}\` | ${emb.title || emb.targetUnitId} | ${emb.viewMode} |`);
            }
        }

        if (spec.decisions.length > 0) {
            lines.push("");
            lines.push("## 의사결정 로그 (Decisions)");
            for (const dec of spec.decisions) {
                lines.push("");
                lines.push(`### ${dec.decisionId} [${dec.status}] ${dec.title}`);
                if (dec.context.trim()) lines.push(`- **Context**: ${dec.context.trim()}`);
                if (dec.decision.trim()) lines.push(`- **Decision**: ${dec.decision.trim()}`);
                if (dec.alternatives.length > 0) lines.push(`- **Alternatives**: ${dec.alternatives.join(" / ")}`);
                if (dec.consequences.trim()) lines.push(`- **Consequences**: ${dec.consequences.trim()}`);
            }
        }

        if (spec.signoffs.length > 0) {
            lines.push("");
            lines.push("## 승인 현황 (Sign-offs)");
            lines.push("");
            lines.push("| Role | Reviewer | Status | Required | Revision | Comment |");
            lines.push("| --- | --- | --- | --- | --- | --- |");
            for (const s of spec.signoffs) {
                lines.push(
                    `| ${s.role} | ${s.reviewer || "-"} | ${s.status} | ${s.required ? "Yes" : "No"} | r${s.signedRevision} | ${s.comment || "-"} |`,
                );
            }
        }

        return lines.join("\n");
    }

    seedSamplePrd(projectId?: string): SpecDocument {
        const resolvedProjectId = projectId?.trim() || "proj-q4-ai-search";
        if (!this.workspace.getProject(resolvedProjectId)) {
            this.workspace.createProject({
                id: resolvedProjectId,
                key: "Q4-HUB",
                name: "Q4 AI 검색 및 멀티앱 기획 허브 고도화",
                description: "BaroCSS Office 8개 네이티브 앱을 하나의 프로젝트 기획서로 통합하는 Q4 핵심 이니셔티브",
                status: "in_progress",
                owner: "김지훈 (PM)",
                targetRelease: "2026-Q4 (v1.7)",
                color: "#2563eb",
                primarySpecId: this.unit.id,
                defaultDbUnitId: "db-roadmap",
                defaultSheetUnitId: "sheet-q4-rev",
                defaultSlideUnitId: "slide-exec",
                defaultBoardUnitId: "board-strategy",
                linkedUnitIds: [
                    this.unit.id,
                    "sheet-q4-rev",
                    "db-roadmap",
                    "nb-q4-analysis",
                    "board-strategy",
                    "slide-exec",
                    "form-q4-feedback",
                ],
            });
        }

        this.applyTemplate("prd", {
            projectId: resolvedProjectId,
            specKey: "PRD-2026-Q4",
            title: "Q4 AI 검색 및 멀티앱 기획 허브 고도화",
            owner: "김지훈 (PM)",
            targetRelease: "2026-Q4 (v1.7)",
        });

        this.setHeader({
            projectId: resolvedProjectId,
            specKey: "PRD-2026-Q4",
            title: "Q4 AI 검색 및 멀티앱 기획 허브 고도화",
            summary:
                "Docs·Sheets·Slides·Board·Form·Database·Notebook을 하나의 프로젝트 기획서(Spec Studio)로 통합해, KPI 실시간 바인딩·REQ↔DB 양방향 동기화·경영진 덱 자동 합성을 구현합니다.",
            status: "in_review",
            priority: "P0",
            owner: "김지훈 (PM)",
            targetRelease: "2026-Q4 (v1.7)",
            reviewers: ["이서연 (Design)", "박도윤 (Eng)", "최민지 (QA)"],
            linkedDbUnitId: "db-roadmap",
            linkedDeckUnitId: "slide-exec",
            linkedSheetUnitId: "sheet-q4-rev",
            tags: ["Q4", "SpecStudio", "AI-Search", "Multi-App"],
        });

        this.upsertSection({
            sectionKey: "overview",
            body: "현재 제품 기획팀은 요구사항(Docs), 매출 모델(Sheets), 로드맵(Database), 분석(Notebook), 아키텍처(Board), 경영진 보고(Slides), 고객 설문(Forms)이 파편화되어 매주 수작업 복사·붙여넣기에 평균 4.5시간을 소모하고 있습니다. Spec Studio를 통해 모든 산출물을 단일 CRDT 기획서로 통합합니다.",
        });
        this.upsertSection({
            sectionKey: "goals_kpis",
            body: [
                "- Q4 목표 매출 달성 현황: {{sheet-q4-rev!B5}} (노트북 분석 기준: {{nb-q4-analysis!q4_products}})",
                "- 기획서 작성→승인 리드타임 40% 단축 (평균 5일 → 3일 이하)",
                "- 요구사항 대비 로드맵 DB 추적성(Traceability) 100% 확보 및 승인 후 변경 자동 감지",
                "- AI 검색 응답 속도 P95 180ms 이내 유지",
            ].join("\n"),
        });
        this.upsertSection({
            sectionKey: "user_scenarios",
            body: "1) PM이 PRD 템플릿으로 기획서를 생성하고 Sheets KPI와 Notebook 차트를 라이브 임베드합니다.\n2) 요구사항(REQ-001~004)에 인수 기준(AC)을 작성한 뒤 원클릭으로 db-roadmap에 태스크를 동기화합니다.\n3) Design/Eng/QA 승인 후 경영진 보고용 slide-exec 덱을 자동 합성합니다.",
        });
        this.upsertSection({
            sectionKey: "requirements",
            body: "핵심 요구사항 4건(P0 2건, P1 2건)을 아래 CRDT 구조화 요구사항 카드와 db-roadmap으로 추적합니다.",
        });
        this.upsertSection({
            sectionKey: "rollout_risks",
            body: "1주차 내부 도그푸딩(Readiness 85% 게이트) → 2주차 프로 고객사 20% 점진 배포 → 4주차 GA 출시. 리스크: 승인 후 긴급 스펙 변경 시 SPEC_STALE_SIGNOFF 경고로 재승인을 강제합니다.",
        });
        this.upsertSection({
            sectionKey: "non_goals",
            body: "외부 Jira/Linear 양방향 웹훅 동기화 및 PDF 전자서명 인증서 연동은 v1.8 이후 마일스톤으로 이관합니다.",
        });

        this.upsertRequirement({
            reqId: "REQ-001",
            sectionId: "sec-requirements",
            title: "표준 4종 기획 템플릿(PRD/RFC/Proposal/GTM) 및 CRDT 섹션 편집",
            userStory: "PM으로서 4종의 표준 템플릿으로 기획서를 즉시 생성하고 팀원·AI와 충돌 없이 동시 편집하고 싶다.",
            priority: "P0",
            status: "implemented",
            owner: "김지훈",
            linkedKpiRef: "sheet-q4-rev!B5",
            acceptanceCriteria: [
                {id: "ac-1", text: "PRD/RFC/Proposal/GTM 템플릿 전환 시 필수 섹션과 승인 역할이 자동 생성된다", done: true},
                {id: "ac-2", text: "동시 편집 시 flat 1D CRDT 노드 ID 기반으로 인덱스 충돌이 발생하지 않는다", done: true},
            ],
        });
        this.upsertRequirement({
            reqId: "REQ-002",
            sectionId: "sec-requirements",
            title: "REQ ↔ Database 양방향 태스크 동기화 및 상태 추적",
            userStory: "엔지니어링 리드로서 기획서 요구사항이 로드맵 DB 칸반 보드와 자동으로 동기화되길 원한다.",
            priority: "P0",
            status: "in_progress",
            owner: "박도윤",
            linkedKpiRef: "sheet-q4-rev!B5",
            acceptanceCriteria: [
                {id: "ac-1", text: "syncToDatabase() 호출 시 cut 제외 모든 REQ가 db-roadmap 레코드로 upsert된다", done: true},
                {id: "ac-2", text: "DB 칸반에서 완료로 변경 시 기획서 요구사항 상태도 verified로 반영된다", done: false},
            ],
        });
        this.upsertRequirement({
            reqId: "REQ-003",
            sectionId: "sec-requirements",
            title: "실시간 Readiness 100% 린터 및 Stale Sign-off 감지",
            userStory: "QA 리드로서 승인 이후 기획서가 수정되면 즉시 재승인 필요 경고를 확인하고 싶다.",
            priority: "P1",
            status: "ready",
            owner: "최민지",
            acceptanceCriteria: [
                {id: "ac-1", text: "5대 도메인(Structure/Metrics/Reqs/Traceability/Governance) 0~100% 점수를 산출한다", done: true},
                {id: "ac-2", text: "승인 시점 CRDT revision 이후 수정 시 SPEC_STALE_SIGNOFF 오류를 반환한다", done: true},
            ],
        });
        this.upsertRequirement({
            reqId: "REQ-004",
            sectionId: "sec-requirements",
            title: "Spec → Executive Slide Deck 원클릭 합성",
            userStory: "PM으로서 작성 완료된 PRD에서 4장 구성의 경영진 보고 슬라이드를 자동 생성하고 싶다.",
            priority: "P1",
            status: "ready",
            owner: "이서연",
            acceptanceCriteria: [
                {id: "ac-1", text: "Cover · Problem/KPI · Core Requirements · Decisions/Signoffs 4장이 생성된다", done: false},
            ],
        });

        // Link all 6 companion workspace apps as live embeds
        this.addEmbed({
            embedId: "emb-sheet-kpi",
            sectionId: "sec-goals_kpis",
            targetKind: "sheet",
            targetUnitId: "sheet-q4-rev",
            viewMode: "kpi_card",
            title: "Q4 매출 KPI 모델",
            caption: "실시간 시트 수식 연동",
            config: {range: "A1:D6"},
        });
        this.addEmbed({
            embedId: "emb-db-roadmap",
            sectionId: "sec-requirements",
            targetKind: "database",
            targetUnitId: "db-roadmap",
            viewMode: "kanban",
            title: "Q4 실행 로드맵 칸반",
            caption: "REQ-001~004 양방향 동기화 대상",
        });
        this.addEmbed({
            embedId: "emb-nb-analysis",
            sectionId: "sec-goals_kpis",
            targetKind: "notebook",
            targetUnitId: "nb-q4-analysis",
            viewMode: "chart",
            title: "Q4 제품군별 매출 분석 노트북",
            caption: "SQL/JS 실행 결과 차트",
        });
        this.addEmbed({
            embedId: "emb-board-strategy",
            sectionId: "sec-overview",
            targetKind: "board",
            targetUnitId: "board-strategy",
            viewMode: "svg",
            title: "멀티앱 통합 전략 아키텍처 보드",
            caption: "화이트보드 전략 다이어그램",
        });
        this.addEmbed({
            embedId: "emb-slide-exec",
            sectionId: "sec-rollout_risks",
            targetKind: "slide",
            targetUnitId: "slide-exec",
            viewMode: "strip",
            title: "경영진 보고 슬라이드 덱",
            caption: "Spec에서 자동 합성된 요약 덱",
        });
        this.addEmbed({
            embedId: "emb-form-feedback",
            sectionId: "sec-user_scenarios",
            targetKind: "form",
            targetUnitId: "form-q4-feedback",
            viewMode: "summary",
            title: "Q4 베타 고객 피드백 설문",
            caption: "고객 VoC 응답 요약",
        });

        this.upsertDecision({
            decisionId: "DEC-01",
            sectionId: "sec-requirements",
            title: "Flat 1D CRDT 노드 리스트 기반 기획서 스키마 채택",
            context: "중첩 트리 구조에서는 사람과 AI 에이전트가 동시 편집 시 위치 인덱스 충돌이 빈번합니다.",
            decision: "안정적 엔티티 ID(sectionId/reqId/embedId/decisionId/signoffId) 기반 Flat 1D 스키마를 채택합니다.",
            alternatives: ["Markdown 단일 블록 저장", "중첩 섹션 트리 스키마"],
            consequences: "동시 편집 충돌이 제거되고 개별 요구사항·승인 단위 추적이 가능해집니다.",
            owner: "박도윤 (Eng)",
            status: "accepted",
        });
        this.upsertDecision({
            decisionId: "DEC-02",
            sectionId: "sec-rollout_risks",
            title: "CRDT Revision 스탬프 기반 Stale Sign-off 강제 정책",
            context: "승인 완료 후 몰래 변경된 요구사항으로 인한 QA/배포 사고를 방지해야 합니다.",
            decision: "승인 시점의 CRDT revision을 기록하고, 이후 본문/요구사항 수정 시 자동으로 재승인 경고를 노출합니다.",
            alternatives: ["수동 변경 이력 작성", "승인 후 문서 전체 잠금"],
            consequences: "편집 유연성을 유지하면서도 거버넌스 신뢰도를 100% 보장합니다.",
            owner: "김지훈 (PM)",
            status: "accepted",
        });

        this.setSignoff({role: "PM", reviewer: "김지훈", status: "approved", required: true, comment: "Q4 핵심 목표 및 범위 확정"});
        this.setSignoff({role: "Design", reviewer: "이서연", status: "approved", required: true, comment: "멀티앱 임베드 UX 검토 완료"});
        this.setSignoff({role: "Eng", reviewer: "박도윤", status: "pending", required: true, comment: ""});
        this.setSignoff({role: "QA", reviewer: "최민지", status: "pending", required: true, comment: ""});

        return readSpecDocumentRaw(this.workspace, this.unit);
    }
}

/**
 * Builds a complete bidirectional Traceability Graph across all units and projects in a Workspace
 * (Spec embeds, REQ↔DB records, header links, live {{sheet!/nb!}} bindings, Form targets, and Project links).
 */
export function buildTraceabilityGraph(workspace: Workspace): TraceabilityGraph {
    const edges: TraceabilityEdge[] = [];
    const seen = new Set<string>();
    const backlinksByUnitId: Record<string, TraceabilityEdge[]> = {};

    const units = workspace.listUnits();
    const kindByUnitId = new Map<string, OfficeUnitKind>();
    for (const meta of units) {
        kindByUnitId.set(meta.id, meta.kind);
        backlinksByUnitId[meta.id] = [];
    }

    const addEdge = (edge: TraceabilityEdge) => {
        if (!edge.fromUnitId || !edge.toUnitId || edge.fromUnitId === edge.toUnitId) return;
        const dedupKey = [
            edge.fromUnitId,
            edge.toUnitId,
            edge.relation,
            edge.sourceEntityId ?? "",
            edge.targetEntityId ?? "",
        ].join("|");
        if (seen.has(dedupKey)) return;
        seen.add(dedupKey);
        edges.push(edge);
        if (!backlinksByUnitId[edge.toUnitId]) {
            backlinksByUnitId[edge.toUnitId] = [];
        }
        backlinksByUnitId[edge.toUnitId].push(edge);
    };

    const resolveKind = (unitId: string, fallback: OfficeUnitKind | "unknown" = "unknown"): OfficeUnitKind | "unknown" =>
        kindByUnitId.get(unitId) ?? fallback;

    // 1. Scan Spec units (embeds, REQ↔DB links, header links) without mutating empty units
    for (const meta of units) {
        if (meta.kind === "spec") {
            const unit = workspace.openUnit(meta.id);
            if (!(unit instanceof DocUnit)) continue;
            const doc = readSpecDocumentRaw(workspace, unit);
            const projectId = doc.header.projectId || undefined;

            if (doc.header.linkedDbUnitId) {
                addEdge({
                    fromUnitId: meta.id,
                    fromKind: "spec",
                    toUnitId: doc.header.linkedDbUnitId,
                    toKind: resolveKind(doc.header.linkedDbUnitId, "database"),
                    relation: "linked_db",
                    label: `${doc.header.specKey} → 실행 DB`,
                    ...(projectId ? {projectId} : {}),
                });
            }
            if (doc.header.linkedDeckUnitId) {
                addEdge({
                    fromUnitId: meta.id,
                    fromKind: "spec",
                    toUnitId: doc.header.linkedDeckUnitId,
                    toKind: resolveKind(doc.header.linkedDeckUnitId, "slide"),
                    relation: "linked_deck",
                    label: `${doc.header.specKey} → 요약 덱`,
                    ...(projectId ? {projectId} : {}),
                });
            }
            if (doc.header.linkedSheetUnitId) {
                addEdge({
                    fromUnitId: meta.id,
                    fromKind: "spec",
                    toUnitId: doc.header.linkedSheetUnitId,
                    toKind: resolveKind(doc.header.linkedSheetUnitId, "sheet"),
                    relation: "linked_sheet",
                    label: `${doc.header.specKey} → KPI 시트`,
                    ...(projectId ? {projectId} : {}),
                });
            }

            for (const emb of doc.embeds) {
                if (!emb.targetUnitId) continue;
                addEdge({
                    fromUnitId: meta.id,
                    fromKind: "spec",
                    toUnitId: emb.targetUnitId,
                    toKind: resolveKind(emb.targetUnitId, emb.targetKind),
                    relation: "spec_embed",
                    label: emb.title || `${emb.targetKind}:${emb.viewMode}`,
                    ...(projectId ? {projectId} : {}),
                    sourceEntityId: emb.embedId,
                });
            }

            for (const req of doc.requirements) {
                if (!req.linkedDbUnitId) continue;
                addEdge({
                    fromUnitId: meta.id,
                    fromKind: "spec",
                    toUnitId: req.linkedDbUnitId,
                    toKind: resolveKind(req.linkedDbUnitId, "database"),
                    relation: "req_db_record",
                    label: `${req.reqId}: ${req.title}`,
                    ...(projectId ? {projectId} : {}),
                    sourceEntityId: req.reqId,
                    ...(req.linkedDbRecordId ? {targetEntityId: req.linkedDbRecordId} : {}),
                });
            }
        } else if (meta.kind === "form") {
            const unit = workspace.openUnit(meta.id);
            if (!(unit instanceof DocUnit)) continue;
            const headerNode = (unit.readModel().children ?? []).find(c => c.type === "form-header");
            const targetId = typeof headerNode?.attrs?.targetSheetId === "string" ? headerNode.attrs.targetSheetId.trim() : "";
            if (targetId) {
                const tKind = resolveKind(targetId, targetId.startsWith("db-") ? "database" : "sheet");
                addEdge({
                    fromUnitId: meta.id,
                    fromKind: "form",
                    toUnitId: targetId,
                    toKind: tKind,
                    relation: tKind === "database" ? "linked_db" : "linked_sheet",
                    label: `Form 응답 대상 → ${targetId}`,
                });
            }
        }
    }

    // 2. Scan live {{sheet!...}} / {{nb!...}} bindings across Docs, Slides, and Specs
    const bindings = listCrossUnitBindings(workspace);
    for (const b of bindings.bindings) {
        addEdge({
            fromUnitId: b.targetUnitId,
            fromKind: b.targetKind,
            toUnitId: b.sourceSheetId,
            toKind: resolveKind(b.sourceSheetId),
            relation: "live_binding",
            label: `${b.sourceSheetId}!${b.cellRef}`,
            sourceEntityId: b.location,
            targetEntityId: b.cellRef,
        });
    }

    // 3. Scan Project memberships (link primarySpecId -> each linked unit in the project)
    for (const proj of workspace.listProjects()) {
        const anchorId = proj.primarySpecId && kindByUnitId.has(proj.primarySpecId) ? proj.primarySpecId : proj.linkedUnitIds[0];
        if (!anchorId) continue;
        const anchorKind = kindByUnitId.get(anchorId) ?? "spec";
        for (const memberId of proj.linkedUnitIds) {
            if (memberId === anchorId) continue;
            addEdge({
                fromUnitId: anchorId,
                fromKind: anchorKind,
                toUnitId: memberId,
                toKind: resolveKind(memberId),
                relation: "project_member",
                label: `${proj.key}: ${proj.name}`,
                projectId: proj.id,
            });
        }
    }

    return {edges, backlinksByUnitId};
}

/**
 * Aggregates an entire Project (Constitution, Non-Goals, all Specs with Readiness Scores,
 * aggregate REQ completion %, and linked 6-app assets) into a concise Markdown + structured bundle
 * for AI coding agents and executive cross-spec visibility (v1.8.0).
 */
export function buildProjectContextBundle(workspace: Workspace, projectId: string): ProjectContextBundle {
    const project = workspace.getProject(projectId);
    if (!project) {
        return {
            project: null,
            specs: [],
            linkedAssets: [],
            aggregateReqCompletion: 0,
            markdown: `# Project Not Found: \`${projectId}\``,
        };
    }

    const allUnits = workspace.listUnits();
    const metaById = new Map(allUnits.map(u => [u.id, u]));
    const linkedSet = new Set<string>(project.linkedUnitIds);
    if (project.primarySpecId) linkedSet.add(project.primarySpecId);
    if (project.defaultDbUnitId) linkedSet.add(project.defaultDbUnitId);
    if (project.defaultSheetUnitId) linkedSet.add(project.defaultSheetUnitId);
    if (project.defaultSlideUnitId) linkedSet.add(project.defaultSlideUnitId);
    if (project.defaultBoardUnitId) linkedSet.add(project.defaultBoardUnitId);

    const specs: ProjectContextSpecSummary[] = [];
    const seenSpecIds = new Set<string>();
    let totalReqs = 0;
    let verifiedReqs = 0;

    for (const meta of allUnits) {
        if (meta.kind !== "spec") continue;
        const unit = workspace.openUnit(meta.id);
        if (!(unit instanceof DocUnit)) continue;
        const rawDoc = readSpecDocumentRaw(workspace, unit);
        const belongs =
            rawDoc.header.projectId === projectId ||
            linkedSet.has(meta.id) ||
            project.primarySpecId === meta.id;
        if (!belongs || seenSpecIds.has(meta.id)) continue;
        seenSpecIds.add(meta.id);

        const facade = new SpecFacade(workspace, unit);
        const doc = facade.getSpec();
        const report = facade.lint();
        const activeReqs = doc.requirements.filter(r => r.status !== "cut");
        const reqTotal = activeReqs.length;
        const reqVerified = activeReqs.filter(r => r.status === "verified").length;
        totalReqs += reqTotal;
        verifiedReqs += reqVerified;

        specs.push({
            unitId: meta.id,
            specKey: doc.header.specKey,
            title: doc.header.title,
            templateKind: doc.header.templateKind,
            status: doc.header.status,
            readinessScore: report.readinessScore,
            reqTotal,
            reqVerified,
        });

        for (const emb of doc.embeds) {
            if (emb.targetUnitId) linkedSet.add(emb.targetUnitId);
        }
        if (doc.header.linkedDbUnitId) linkedSet.add(doc.header.linkedDbUnitId);
        if (doc.header.linkedSheetUnitId) linkedSet.add(doc.header.linkedSheetUnitId);
        if (doc.header.linkedDeckUnitId) linkedSet.add(doc.header.linkedDeckUnitId);
    }

    const linkedAssets: ProjectContextLinkedAsset[] = [];
    for (const unitId of linkedSet) {
        if (seenSpecIds.has(unitId)) continue;
        const meta = metaById.get(unitId);
        if (!meta) continue;
        const classifiedKind = meta.kind === "slide" && unitId.startsWith("board-") ? "board" : meta.kind;
        linkedAssets.push({
            unitId,
            kind: classifiedKind,
            title: meta.title || unitId,
        });
    }

    const aggregateReqCompletion = totalReqs > 0 ? Math.round((verifiedReqs / totalReqs) * 100) : 0;
    const constitution = Array.isArray(project.constitution) ? project.constitution.filter(Boolean) : [];
    const nonGoals = Array.isArray(project.nonGoals) ? project.nonGoals.filter(Boolean) : [];

    const lines: string[] = [];
    lines.push(`# Project Context Bundle: ${project.name} (\`${project.key}\`)`);
    lines.push("");
    lines.push(
        `> **Status**: \`${project.status}\` · **Owner**: ${project.owner || "Unassigned"} · **Release**: ${project.targetRelease || "TBD"} · **Specs**: ${specs.length} · **REQ Completion**: **${aggregateReqCompletion}%** (${verifiedReqs}/${totalReqs})`,
    );
    if (project.description.trim()) {
        lines.push("");
        lines.push(project.description.trim());
    }

    if (constitution.length > 0) {
        lines.push("");
        lines.push("## Project Constitution (Non-Negotiable Guardrails)");
        for (const rule of constitution) {
            lines.push(`- [MUST] ${rule}`);
        }
    }

    if (nonGoals.length > 0) {
        lines.push("");
        lines.push("## Non-Goals");
        for (const ng of nonGoals) {
            lines.push(`- ${ng}`);
        }
    }

    lines.push("");
    lines.push("## Project Specs");
    if (specs.length === 0) {
        lines.push("_(No specs linked to this project yet.)_");
    } else {
        lines.push("| Spec Key | Title | Template | Status | Readiness | REQs Verified |");
        lines.push("| --- | --- | --- | --- | --- | --- |");
        for (const s of specs) {
            lines.push(
                `| \`${s.specKey}\` | ${s.title} | \`${s.templateKind}\` | \`${s.status}\` | ${s.readinessScore}/100 | ${s.reqVerified}/${s.reqTotal} |`,
            );
        }
    }

    lines.push("");
    lines.push("## Linked 6-App Assets");
    if (linkedAssets.length === 0) {
        lines.push("_(No linked companion assets.)_");
    } else {
        lines.push("| Kind | Unit ID | Title |");
        lines.push("| --- | --- | --- |");
        for (const a of linkedAssets) {
            lines.push(`| ${a.kind} | \`${a.unitId}\` | ${a.title} |`);
        }
    }

    return {
        project,
        specs,
        linkedAssets,
        aggregateReqCompletion,
        markdown: lines.join("\n"),
    };
}
