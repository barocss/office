import {useMemo, useState} from "react";
import {ArrowRight, ArrowUpRight, Check, Copy, Globe, Play, RotateCcw} from "lucide-react";
import {Workspace} from "@barocss/office-core";
import {createOffice, createOfficeWorktree} from "@barocss/office-sdk";
import type {OfficePlugin, WorkspaceLintReport} from "@barocss/office-sdk";
import {renderHighlightedCode} from "./DocsVisuals.tsx";
import {useLocale} from "../lib/i18n.ts";
import {
    NON_DOC_PRESETS,
    runNonDocPresetLive,
} from "./playground-non-doc-presets.ts";
import type {NonDocEditorKind, NonDocPresetId} from "./playground-non-doc-presets.ts";

type CorePresetId = "multi-agent-collab" | "formula-sync" | "worktree-pr" | "plugin-api" | "board-mindmap";
type PresetId = CorePresetId | NonDocPresetId;
type PresetCategory = "all" | "core" | "domains";
type OutputTab = "svg" | "export" | "json" | "lint";
type PlaygroundEditorKind = "doc" | "sheet" | "slide" | "board" | "form" | NonDocEditorKind;

interface PlaygroundPageProps {
    onOpenDocs: (slug?: string) => void;
    onOpenShowcase: () => void;
    onOpenChangelog: () => void;
    onNavigateHome: () => void;
    onLaunchEditor: (kind: PlaygroundEditorKind) => void;
}

interface PresetDef {
    id: PresetId;
    category: "core" | "domains";
    label: string;
    labelEn?: string;
    editorKind: PlaygroundEditorKind;
    exportFormat?: string;
    paramLabel: string;
    paramLabelEn?: string;
    paramMin: number;
    paramMax: number;
    paramStep: number;
    paramDefault: number;
    formatParam: (v: number) => string;
    code: (param: number) => string;
}

const CORE_PRESETS: PresetDef[] = [
    {
        id: "multi-agent-collab",
        category: "core",
        label: "멀티 에이전트 동시 편집 (Leases · Rollback)",
        labelEn: "Multi-Agent Collab (Leases · Rollback)",
        editorKind: "doc",
        paramLabel: "Analyst 매출 수정 (₩)",
        paramMin: 45_000_000,
        paramMax: 85_000_000,
        paramStep: 5_000_000,
        paramDefault: 60_000_000,
        formatParam: v => `₩${v.toLocaleString("ko-KR")}`,
        code: v => `const ws = new Workspace({ actor: "human-owner" });
ws.createUnit({ id: "sheet-q4", kind: "sheet", title: "Q4 매출" });
ws.createUnit({ id: "doc-q4", kind: "doc", title: "Q4 보고서" });
const office = createOffice(ws);
office.sheet("sheet-q4").setTable("A1", ["제품", "매출"], [["Docs", 48000000], ["Sync", 62000000], ["합계", "=SUM(B2:B3)"]]);
office.doc("doc-q4").appendSection({ heading: "Q4 보고서", body: "총 매출: {{sheet-q4!B4:currency}}" });

// 1. Finance Agent 선점(range:B2:B4) & 중복 영역 요청 차단 확인
const lease = office.collab.claimLease({ unitId: "sheet-q4", scope: "range:B2:B4", actor: "finance-agent", intent: "Q4 확정치 반영" });
const blocked = office.collab.claimLease({ unitId: "sheet-q4", scope: "range:B2:B2", actor: "rogue-bot", intent: "임의 덮어쓰기" });
// blocked.ok === false (finance-agent와 충돌 차단!)
if (lease.ok) office.collab.releaseLease(lease.lease.leaseId);

// 2. Finance & Writer 각자 영역 편집 + 핸드오프 코멘트
office.collab.runAsAgent({ unitId: "sheet-q4", actor: "finance-agent", scope: "range:B2:B4", intent: "Docs 실적 상향" }, () => {
  office.sheet("sheet-q4").setCell("B2", ${v}, { numberFormat: "currency" });
});
office.collab.runAsAgent({ unitId: "doc-q4", actor: "writer-agent", scope: "section:2", intent: "요약 추가" }, () => {
  office.doc("doc-q4").appendSection({ heading: "AI 요약", body: "확정 총 매출: {{sheet-q4!B4:currency}}" });
});
office.syncBindings();
office.collab.addComment({ unitId: "doc-q4", target: "section:2", author: "writer-agent", body: "@reviewer-agent 최종 검토 완료 요청" });`,
    },
    {
        id: "formula-sync",
        category: "core",
        label: "수식 & 보고서 자동 연동",
        labelEn: "Formula & Report Binding",
        editorKind: "sheet",
        paramLabel: "Docs 매출 (B2)",
        paramMin: 30_000_000,
        paramMax: 90_000_000,
        paramStep: 5_000_000,
        paramDefault: 55_000_000,
        formatParam: v => `₩${v.toLocaleString("ko-KR")}`,
        code: v => `const ws = new Workspace({ actor: "playground" });
ws.createUnit({ id: "sheet-q4", kind: "sheet", title: "Q4 매출" });
ws.createUnit({ id: "doc-q4", kind: "doc", title: "Q4 보고서" });

const office = createOffice(ws);
const sheet = office.sheet("sheet-q4");
sheet.setTable("A1", ["제품", "단가", "계약수", "매출"], [
  ["Docs", ${v}, 1, "=B2*C2"],
  ["Sheets", 35000000, 1, "=B3*C3"],
  ["Enterprise", 62000000, 1, "=B4*C4"],
  ["합계", "", "", "=SUMPRODUCT(B2:B4, C2:C4)"],
]);
sheet.range("D2:D5").setNumberFormat("currency");

office.doc("doc-q4").appendSection({
  heading: "Q4 실시간 매출 요약",
  body: "SUMPRODUCT 총 매출은 {{sheet-q4!D5:currency}}이며, XLOOKUP(Docs)은 {{sheet-q4!D2:currency}}입니다.",
});

office.syncBindings();
office.renderPreview("doc-q4");`,
    },
    {
        id: "worktree-pr",
        category: "core",
        label: "AI 초안 격리 (Worktree)",
        labelEn: "AI Worktree Isolation",
        editorKind: "doc",
        paramLabel: "목표 증액 (+₩)",
        paramMin: 5_000_000,
        paramMax: 40_000_000,
        paramStep: 5_000_000,
        paramDefault: 15_000_000,
        formatParam: v => `+₩${v.toLocaleString("ko-KR")}`,
        code: v => `const ws = new Workspace({ actor: "human" });
ws.createUnit({ id: "sheet-rev", kind: "sheet", title: "매출" });
ws.createUnit({ id: "doc-exec", kind: "doc", title: "임원 보고" });
const office = createOffice(ws);
office.sheet("sheet-rev").setCell("B2", 48000000, { numberFormat: "currency" });
office.doc("doc-exec").appendSection({ heading: "보고서", body: "예상 실적: {{sheet-rev!B2:currency}}" });
office.syncBindings();

// AI가 원본과 분리된 Worktree에서 시트와 보고서를 함께 수정
const wt = createOfficeWorktree(ws, { title: "실적 상향 반영", author: "ai-agent" });
wt.sdk.sheet("sheet-rev").setCell("B2", ${48_000_000 + v}, { numberFormat: "currency" });
wt.sdk.syncBindings();

const diff = wt.diff();
if (diff.lint.ok) wt.mergeInto(ws);`,
    },
    {
        id: "plugin-api",
        category: "core",
        label: "플러그인 확장 (office.use)",
        labelEn: "Plugin API (office.use)",
        editorKind: "sheet",
        paramLabel: "원가 (C2)",
        paramMin: 30_000_000,
        paramMax: 85_000_000,
        paramStep: 5_000_000,
        paramDefault: 55_000_000,
        formatParam: v => `₩${v.toLocaleString("ko-KR")}`,
        code: v => `const financePlugin: OfficePlugin = {
  name: "acme-finance",
  formulas: {
    MARGIN: ([rev, cost]) =>
      Math.round(((Number(rev) - Number(cost)) / Number(rev)) * 1000) / 10,
  },
  lintRules: [({ kind, unitId, office }) =>
    kind === "sheet" && Number(office.sheet(unitId).evaluateCell("D2")) < 25
      ? [{ unitId, kind, severity: "warning", code: "LOW_MARGIN", message: "마진율 25% 미만 주의", location: "D2" }]
      : [],
  ],
};

const office = createOffice(ws).use(financePlugin);
office.sheet("sheet-fin").setTable("A1", ["상품", "매출", "원가", "마진율(%)"], [
  ["Enterprise", 100000000, ${v}, "=MARGIN(B2, C2)"],
]);
office.lintAll();`,
    },
    {
        id: "board-mindmap",
        category: "core",
        label: "마인드맵 자동 생성 & 정렬",
        labelEn: "Auto Mindmap & Layout",
        editorKind: "board",
        paramLabel: "하위 분기 수",
        paramMin: 2,
        paramMax: 6,
        paramStep: 1,
        paramDefault: 4,
        formatParam: v => `${v}개 노드`,
        code: v => `const ws = new Workspace({ actor: "board-bot" });
ws.createUnit({ id: "board-auto", kind: "slide", title: "자동 마인드맵" });

const board = createOffice(ws).board("board-auto");
const root = board.addMindmapNode({ label: "2026 Growth Plan" });
for (let i = 1; i <= ${v}; i++) {
  const b = board.addMindmapNode({ label: "전략 과제 " + i, parentId: root.id });
  if (i === 1) board.addMindmapNode({ label: "실행 액션 1-A", parentId: b.id });
}
board.addStickyNote({ label: "💡 자동 정렬로 겹침 0건 배치" });
board.autoLayout();
board.exportSvg();`,
    },
];

const PRESETS: PresetDef[] = [
    ...CORE_PRESETS,
    ...NON_DOC_PRESETS.map<PresetDef>(p => ({
        id: p.id,
        category: "domains",
        label: p.labelKo,
        labelEn: p.labelEn,
        editorKind: p.editorKind,
        exportFormat: p.exportFormat,
        paramLabel: p.paramLabelKo,
        paramLabelEn: p.paramLabelEn,
        paramMin: p.paramMin,
        paramMax: p.paramMax,
        paramStep: p.paramStep,
        paramDefault: p.paramDefault,
        formatParam: p.formatParam,
        code: p.code,
    })),
];

function isNonDocPreset(id: PresetId): id is NonDocPresetId {
    return id.startsWith("non-doc-");
}

function runPresetLive(presetId: PresetId, param: number): {
    durationMs: number;
    output: Record<string, unknown>;
    lint: WorkspaceLintReport;
    svg: string;
    exportFormat?: string;
    exportBody?: string;
} {
    if (isNonDocPreset(presetId)) {
        return runNonDocPresetLive(presetId, param);
    }
    const t0 = performance.now();
    const ws = new Workspace({actor: "playground"});

    try {
        if (presetId === "multi-agent-collab") {
            ws.createUnit({id: "sheet-q4", kind: "sheet", title: "Q4 매출"});
            ws.createUnit({id: "doc-q4", kind: "doc", title: "Q4 보고서"});
            const office = createOffice(ws);
            office.sheet("sheet-q4").setTable("A1", ["제품", "매출"], [
                ["Docs", 48_000_000],
                ["Sync", 62_000_000],
                ["합계", "=SUM(B2:B3)"],
            ]);
            office.sheet("sheet-q4").range("B2:B4").setNumberFormat("currency");
            office.doc("doc-q4").appendSection({
                heading: "Q4 보고서",
                body: "실시간 Q4 총 매출: {{sheet-q4!B4:currency}}",
            });

            const lease = office.collab.claimLease({
                unitId: "sheet-q4",
                scope: "range:B2:B4",
                actor: "finance-agent",
                intent: "Q4 확정치 반영",
            });
            const blocked = office.collab.claimLease({
                unitId: "sheet-q4",
                scope: "range:B2:B2",
                actor: "rogue-bot",
                intent: "임의 덮어쓰기",
            });
            if (lease.ok) office.collab.releaseLease(lease.lease.leaseId);

            office.collab.runAsAgent(
                {unitId: "sheet-q4", actor: "finance-agent", scope: "range:B2:B4", intent: "Docs 실적 상향"},
                () => {
                    office.sheet("sheet-q4").setCell("B2", param, {numberFormat: "currency"});
                },
            );
            office.collab.runAsAgent(
                {unitId: "doc-q4", actor: "writer-agent", scope: "section:2", intent: "요약 섹션 추가"},
                () => {
                    office.doc("doc-q4").appendSection({
                        heading: "AI 요약 (Writer Agent)",
                        body: "Finance Agent 확정치 기준 Q4 총 매출은 {{sheet-q4!B4:currency}}입니다.",
                    });
                },
            );
            office.syncBindings();
            const handoff = office.collab.addComment({
                unitId: "doc-q4",
                target: "section:2",
                author: "writer-agent",
                body: "@reviewer-agent 바인딩 동기화 완료 — 최종 승인 요청",
            });
            office.collab.resolveComment(handoff.id, "reviewer-agent");

            const lint = office.lintAll();
            const svg = office.renderPreview("doc-q4", {showLintOverlay: false}).svg;
            return {
                durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
                output: {
                    overlapConflictBlocked: !blocked.ok,
                    conflictReason: !blocked.ok ? blocked.message : null,
                    totalRevenue: office.sheet("sheet-q4").evaluateCell("B4"),
                    auditLog: office.collab.listAudit().map(a => `${a.actor} [${a.scope}]: ${a.summary}`),
                    handoffStatus: office.collab.listComments()[0]?.status,
                },
                lint,
                svg,
            };
        }

        if (presetId === "formula-sync") {
            ws.createUnit({id: "sheet-q4", kind: "sheet", title: "Q4 매출"});
            ws.createUnit({id: "doc-q4", kind: "doc", title: "Q4 보고서"});
            const office = createOffice(ws);
            const sheet = office.sheet("sheet-q4");
            sheet.setTable("A1", ["제품", "단가", "계약수", "매출"], [
                ["Docs", param, 1, "=B2*C2"],
                ["Sheets", 35_000_000, 1, "=B3*C3"],
                ["Enterprise", 62_000_000, 1, "=B4*C4"],
                ["합계", "", "", "=SUMPRODUCT(B2:B4, C2:C4)"],
            ]);
            sheet.range("D2:D5").setNumberFormat("currency");
            office.doc("doc-q4").appendSection({
                heading: "Q4 실시간 매출 요약",
                body: "SUMPRODUCT 총 매출은 {{sheet-q4!D5:currency}}이며, Docs 매출은 {{sheet-q4!D2:currency}}입니다.",
            });
            const syncReport = office.syncBindings();
            const lint = office.lintAll();
            const svg = office.renderPreview("doc-q4", {showLintOverlay: false}).svg;
            return {
                durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
                output: {
                    totalRevenue: sheet.evaluateCell("D5"),
                    docsRevenue: sheet.evaluateCell("D2"),
                    bindingsSynced: syncReport.updatedCount,
                    docText: office.doc("doc-q4").readText(),
                },
                lint,
                svg,
            };
        }

        if (presetId === "worktree-pr") {
            ws.createUnit({id: "sheet-rev", kind: "sheet", title: "매출"});
            ws.createUnit({id: "doc-exec", kind: "doc", title: "임원 보고"});
            const office = createOffice(ws);
            office.sheet("sheet-rev").setCell("A1", "항목", {bold: true});
            office.sheet("sheet-rev").setCell("B1", "매출", {bold: true});
            office.sheet("sheet-rev").setCell("A2", "Docs");
            office.sheet("sheet-rev").setCell("B2", 48_000_000, {numberFormat: "currency"});
            office.doc("doc-exec").appendSection({heading: "임원 보고서", body: "예상 실적: {{sheet-rev!B2:currency}}"});
            office.syncBindings();

            const wt = createOfficeWorktree(ws, {title: "실적 상향 반영", author: "ai-agent"});
            wt.sdk.sheet("sheet-rev").setCell("B2", 48_000_000 + param, {numberFormat: "currency"});
            wt.sdk.syncBindings();
            const diff = wt.diff();
            const merged = diff.lint.ok ? wt.mergeInto(ws) : null;
            const lint = office.lintAll();
            const svg = office.renderPreview("doc-exec", {showLintOverlay: false}).svg;
            wt.dispose();
            return {
                durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
                output: {
                    worktreeId: diff.worktreeId,
                    changedUnits: diff.unitDiffs.map(u => `${u.unitId}: ${u.summary}`),
                    merged: Boolean(merged),
                    finalDocText: office.doc("doc-exec").readText(),
                },
                lint,
                svg,
            };
        }

        if (presetId === "plugin-api") {
            ws.createUnit({id: "sheet-fin", kind: "sheet", title: "재무 마진"});
            const financePlugin: OfficePlugin = {
                name: "acme-finance",
                version: "1.0.0",
                formulas: {
                    MARGIN: ([rev, cost]) => {
                        const r = Number(rev ?? 0);
                        const c = Number(cost ?? 0);
                        return r ? Math.round(((r - c) / r) * 1000) / 10 : 0;
                    },
                },
                lintRules: [
                    ({kind, unitId, office: sdk}) => {
                        if (kind !== "sheet") return [];
                        const m = Number(sdk.sheet(unitId).evaluateCell("D2"));
                        if (m >= 25) return [];
                        return [
                            {
                                unitId,
                                kind: "sheet",
                                severity: "warning",
                                code: "LOW_MARGIN",
                                message: `마진율이 ${m}%로 권장 기준(25%) 미만입니다.`,
                                location: "D2",
                            },
                        ];
                    },
                ],
            };
            const office = createOffice(ws).use(financePlugin);
            office.sheet("sheet-fin").setTable("A1", ["상품", "매출", "원가", "마진율(%)"], [
                ["Enterprise", 100_000_000, param, "=MARGIN(B2, C2)"],
            ]);
            office.sheet("sheet-fin").range("B2:C2").setNumberFormat("currency");
            const lint = office.lintAll();
            const svg = office.renderPreview("sheet-fin", {showLintOverlay: false}).svg;
            return {
                durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
                output: {
                    plugins: office.listPlugins(),
                    revenue: 100_000_000,
                    cost: param,
                    evaluatedMarginPct: office.sheet("sheet-fin").evaluateCell("D2"),
                },
                lint,
                svg,
            };
        }

        // board-mindmap
        ws.createUnit({id: "board-auto", kind: "slide", title: "자동 마인드맵"});
        const office = createOffice(ws);
        const board = office.board("board-auto");
        const colors = [
            {fill: "#eff6ff", stroke: "#2563eb"},
            {fill: "#ecfdf5", stroke: "#059669"},
            {fill: "#fffbeb", stroke: "#d97706"},
            {fill: "#f5f3ff", stroke: "#7c3aed"},
            {fill: "#fdf2f8", stroke: "#db2777"},
            {fill: "#ecfeff", stroke: "#0891b2"},
        ];
        const root = board.addMindmapNode({label: "2026 Growth Plan", fill: "#f4f4f5", stroke: "#18181b"});
        for (let i = 1; i <= param; i++) {
            const c = colors[(i - 1) % colors.length];
            const b = board.addMindmapNode({label: `전략 과제 ${i}`, parentId: root.id, fill: c.fill, stroke: c.stroke});
            if (i === 1) {
                board.addMindmapNode({label: "실행 액션 1-A", parentId: b.id, fill: c.fill, stroke: c.stroke});
            }
        }
        board.addStickyNote({label: "💡 자동 정렬로 겹침 0건 배치"});
        const moved = board.autoLayout();
        const svg = board.exportSvg();
        return {
            durationMs: Math.max(0.1, Math.round((performance.now() - t0) * 10) / 10),
            output: {
                cardCount: board.listCards().length,
                repositionedByAutoLayout: moved,
                cards: board.listCards().map(c => ({label: c.label, x: c.x, y: c.y})),
            },
            lint: {ok: true, totalErrors: 0, totalWarnings: 0, reports: []},
            svg,
        };
    } finally {
        try {
            ws.dispose({discardHistory: true});
        } catch {
            // Safe cleanup
        }
    }
}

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

export default function PlaygroundPage({
    onOpenDocs,
    onOpenShowcase,
    onOpenChangelog,
    onNavigateHome,
    onLaunchEditor,
}: PlaygroundPageProps) {
    const {locale, toggleLocale, t} = useLocale();
    const [category, setCategory] = useState<PresetCategory>("all");
    const [presetId, setPresetId] = useState<PresetId>("multi-agent-collab");
    const [params, setParams] = useState<Record<PresetId, number>>(() => {
        const init = {} as Record<PresetId, number>;
        for (const p of PRESETS) init[p.id] = p.paramDefault;
        return init;
    });
    const [outputTab, setOutputTab] = useState<OutputTab>("svg");
    const [runTick, setRunTick] = useState(0);
    const [copiedExport, setCopiedExport] = useState(false);

    const visiblePresets = useMemo(
        () => (category === "all" ? PRESETS : PRESETS.filter(p => p.category === category)),
        [category],
    );
    const preset = PRESETS.find(p => p.id === presetId) ?? PRESETS[0];
    const currentParam = params[preset.id];

    const result = useMemo(
        () => runPresetLive(preset.id, currentParam),
        [preset.id, currentParam, runTick],
    );

    const handleSelectCategory = (nextCat: PresetCategory) => {
        setCategory(nextCat);
        const list = nextCat === "all" ? PRESETS : PRESETS.filter(p => p.category === nextCat);
        if (list.length > 0 && !list.some(p => p.id === presetId)) {
            setPresetId(list[0].id);
        }
    };

    const handleCopyExport = () => {
        const text = result.exportBody ?? JSON.stringify(result.output, null, 2);
        navigator.clipboard?.writeText(text).catch(() => {});
        setCopiedExport(true);
        setTimeout(() => setCopiedExport(false), 1600);
    };

    return (
        <div className="site-shell">
            <header className="site-nav">
                <div className="site-nav-inner">
                    <button type="button" className="site-brand docs-brand-btn" onClick={onNavigateHome}>
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">Playground</span>
                    </button>
                    <nav className="site-nav-links" aria-label="사이트 탐색">
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>{t("홈", "Home")}</button>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>{t("문서", "Docs")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>{t("템플릿", "Templates")}</button>
                        <button type="button" className="docs-nav-btn active">{t("플레이그라운드", "Playground")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenChangelog}>{t("변경 이력", "Changelog")}</button>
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
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor(preset.editorKind)}>
                            {t("에디터 열기", "Launch App")}
                        </button>
                    </div>
                </div>
            </header>

            <main className="site-main" style={{paddingTop: 44, gap: 28}}>
                <section className="site-section-head" style={{maxWidth: 740}}>
                    <span className="site-section-tag">LIVE SDK PLAYGROUND</span>
                    <h1 style={{margin: "0 0 10px", fontSize: 34, fontWeight: 700, letterSpacing: "-0.03em", color: "#09090b"}}>
                        {t("브라우저에서 SDK를 바로 실행해 보세요", "Run @barocss/office-sdk live in your browser")}
                    </h1>
                    <p>
                        {t(
                            "서버 없이 실제 @barocss/office-sdk가 브라우저 메모리에서 즉시 실행되어 수식 계산, Worktree 병합, 플러그인 Lint, 마인드맵 자동 정렬 SVG 결과를 바로 보여줍니다.",
                            "Executes the real @barocss/office-sdk in browser memory with zero backend — inspect live formula bindings, Worktree diffs, plugin lint, and SVG output.",
                        )}
                    </p>
                </section>

                {/* Category Filter + Preset Selector Tabs */}
                <div style={{display: "flex", flexDirection: "column", gap: 10}}>
                    <div style={{display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap"}}>
                        {([
                            {id: "all", labelKo: `전체 (${PRESETS.length})`, labelEn: `All (${PRESETS.length})`},
                            {id: "core", labelKo: `Core Office (${CORE_PRESETS.length})`, labelEn: `Core Office (${CORE_PRESETS.length})`},
                            {id: "domains", labelKo: `v2.2 협업 도메인 (${NON_DOC_PRESETS.length})`, labelEn: `v2.2 Domains (${NON_DOC_PRESETS.length})`},
                        ] as const).map(cat => (
                            <button
                                key={cat.id}
                                type="button"
                                data-testid={`playground-cat-${cat.id}`}
                                className={`showcase-filter-btn ${category === cat.id ? "active" : ""}`}
                                onClick={() => handleSelectCategory(cat.id)}
                                style={{fontSize: 12, padding: "5px 11px"}}
                            >
                                {t(cat.labelKo, cat.labelEn)}
                            </button>
                        ))}
                    </div>
                    <div className="showcase-filters" role="tablist" aria-label={t("플레이그라운드 예제", "Playground presets")}>
                        {visiblePresets.map(p => (
                            <button
                                key={p.id}
                                type="button"
                                role="tab"
                                data-testid={`playground-preset-${p.id}`}
                                aria-selected={presetId === p.id}
                                className={`showcase-filter-btn ${presetId === p.id ? "active" : ""}`}
                                onClick={() => setPresetId(p.id)}
                            >
                                {locale === "en" && p.labelEn ? p.labelEn : p.label}
                            </button>
                        ))}
                    </div>
                </div>

                {/* Split Code + Live Output Workbench */}
                <section className="playground-grid">
                    {/* Left: Parameter Control + Live Code */}
                    <div className="playground-pane">
                        <div className="playground-pane-bar">
                            <div className="playground-param-ctrl">
                                <span className="site-mono-tag">
                                    {locale === "en" && preset.paramLabelEn ? preset.paramLabelEn : preset.paramLabel}
                                </span>
                                <strong>{preset.formatParam(currentParam)}</strong>
                                <input
                                    type="range"
                                    min={preset.paramMin}
                                    max={preset.paramMax}
                                    step={preset.paramStep}
                                    value={currentParam}
                                    onChange={e =>
                                        setParams(prev => ({...prev, [preset.id]: Number(e.target.value)}))
                                    }
                                    className="site-demo-slider"
                                    style={{width: 140}}
                                />
                            </div>
                            <div style={{display: "inline-flex", gap: 6}}>
                                <button
                                    type="button"
                                    className="site-btn-ghost"
                                    style={{height: 28, padding: "0 9px", fontSize: 12, display: "inline-flex", alignItems: "center", gap: 4}}
                                    onClick={() =>
                                        setParams(prev => ({...prev, [preset.id]: preset.paramDefault}))
                                    }
                                >
                                    <RotateCcw size={12} /> 초기화
                                </button>
                                <button
                                    type="button"
                                    className="site-btn-primary"
                                    style={{height: 28, padding: "0 10px", fontSize: 12, display: "inline-flex", alignItems: "center", gap: 4}}
                                    onClick={() => setRunTick(t => t + 1)}
                                >
                                    <Play size={11} /> 실행
                                </button>
                            </div>
                        </div>
                        <div className="playground-code">
                            <pre><code>{renderHighlightedCode(preset.code(currentParam), "typescript")}</code></pre>
                        </div>
                    </div>

                    {/* Right: Real-Time Output (SVG / JSON / Lint) */}
                    <div className="playground-pane">
                        <div className="playground-pane-bar">
                            <div className="site-wb-tabs" role="tablist">
                                <button
                                    type="button"
                                    role="tab"
                                    aria-selected={outputTab === "svg"}
                                    className={`site-wb-tab ${outputTab === "svg" ? "active" : ""}`}
                                    style={{padding: "9px 11px"}}
                                    onClick={() => setOutputTab("svg")}
                                >
                                    {t("SVG 프리뷰", "SVG Preview")}
                                </button>
                                {result.exportBody !== undefined && (
                                    <button
                                        type="button"
                                        role="tab"
                                        data-testid="playground-tab-export"
                                        aria-selected={outputTab === "export"}
                                        className={`site-wb-tab ${outputTab === "export" ? "active" : ""}`}
                                        style={{padding: "9px 11px"}}
                                        onClick={() => setOutputTab("export")}
                                    >
                                        Export ({result.exportFormat ?? "Text"})
                                    </button>
                                )}
                                <button
                                    type="button"
                                    role="tab"
                                    aria-selected={outputTab === "json"}
                                    className={`site-wb-tab ${outputTab === "json" ? "active" : ""}`}
                                    style={{padding: "9px 11px"}}
                                    onClick={() => setOutputTab("json")}
                                >
                                    {t("실행 결과 (JSON)", "Output (JSON)")}
                                </button>
                                <button
                                    type="button"
                                    role="tab"
                                    aria-selected={outputTab === "lint"}
                                    className={`site-wb-tab ${outputTab === "lint" ? "active" : ""}`}
                                    style={{padding: "9px 11px"}}
                                    onClick={() => setOutputTab("lint")}
                                >
                                    Lint ({result.lint.totalErrors + result.lint.totalWarnings})
                                </button>
                            </div>
                            <span className="site-mono-tag">{result.durationMs}ms</span>
                        </div>

                        <div className="playground-output">
                            {outputTab === "svg" && (
                                <div className="playground-svg-wrap">
                                    <img
                                        src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(result.svg)}`}
                                        alt={`${preset.label} 실행 SVG 결과`}
                                    />
                                </div>
                            )}
                            {outputTab === "export" && (
                                <div style={{display: "flex", flexDirection: "column", height: "100%"}}>
                                    <div
                                        style={{
                                            display: "flex",
                                            alignItems: "center",
                                            justifyContent: "space-between",
                                            padding: "8px 12px",
                                            borderBottom: "1px solid #e4e4e7",
                                            background: "#fafafa",
                                            fontSize: 12,
                                        }}
                                    >
                                        <span className="site-mono-tag">{result.exportFormat ?? "Export"}</span>
                                        <button
                                            type="button"
                                            className="site-btn-ghost"
                                            style={{height: 24, padding: "0 8px", fontSize: 11.5, display: "inline-flex", alignItems: "center", gap: 4}}
                                            onClick={handleCopyExport}
                                        >
                                            {copiedExport ? <Check size={11} /> : <Copy size={11} />}
                                            {copiedExport ? t("복사됨", "Copied") : t("복사", "Copy")}
                                        </button>
                                    </div>
                                    <pre className="playground-json" data-testid="playground-export-output">
                                        <code>{result.exportBody ?? JSON.stringify(result.output, null, 2)}</code>
                                    </pre>
                                </div>
                            )}
                            {outputTab === "json" && (
                                <pre className="playground-json">
                                    <code>{JSON.stringify(result.output, null, 2)}</code>
                                </pre>
                            )}
                            {outputTab === "lint" && (
                                <div className="playground-lint-box">
                                    <div className="playground-lint-summary">
                                        <strong>{result.lint.ok ? "✓ 오류 없음 (Lint OK)" : `오류 ${result.lint.totalErrors}건`}</strong>
                                        <span>경고 {result.lint.totalWarnings}건</span>
                                    </div>
                                    {result.lint.reports.flatMap(r => r.issues).length === 0 ? (
                                        <p className="site-muted" style={{margin: 0}}>
                                            수식 오류, 입력 검증 위반, 레이아웃 겹침이 감지되지 않았습니다.
                                        </p>
                                    ) : (
                                        result.lint.reports.flatMap(r => r.issues).map((iss, idx) => (
                                            <div key={idx} className="playground-lint-issue">
                                                <span className="site-mono-tag">{iss.code}</span>
                                                <strong>{iss.location}</strong>
                                                <span>{iss.message}</span>
                                            </div>
                                        ))
                                    )}
                                </div>
                            )}
                        </div>

                        <div className="playground-footer-bar">
                            <span className="site-muted">동일한 코드를 Node.js·CLI·MCP에서도 그대로 실행할 수 있습니다.</span>
                            <button
                                type="button"
                                className="site-cell-link"
                                onClick={() => onLaunchEditor(preset.editorKind)}
                            >
                                실제 에디터 열기 <ArrowRight size={13} />
                            </button>
                        </div>
                    </div>
                </section>
            </main>
        </div>
    );
}
