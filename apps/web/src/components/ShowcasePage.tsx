import {useState} from "react";
import {ArrowRight, ArrowUpRight, BarChart3, ClipboardList, Code2, FileSpreadsheet, FileText, Globe, Presentation, Workflow} from "lucide-react";
import {renderRichText} from "./DocsVisuals.tsx";
import {useLocale} from "../lib/i18n.ts";

export type TemplateId =
    | "tpl-saas-pnl"
    | "tpl-sprint-kanban"
    | "tpl-prd-spec"
    | "tpl-meeting-notes"
    | "tpl-pitch-deck"
    | "tpl-product-roadmap"
    | "tpl-customer-form"
    | "tpl-cicd-workflow"
    | "tpl-feature-flags"
    | "tpl-openapi-gateway"
    | "tpl-live-dashboard"
    | "tpl-system-diagram"
    | "tpl-sprint-issues";

type TemplateCategory = "all" | "doc" | "sheet" | "slide" | "board" | "form" | "dev" | "analytics";

export interface ShowcaseTemplate {
    id: TemplateId;
    kind: Exclude<TemplateCategory, "all">;
    categoryKo: string;
    categoryEn: string;
    titleKo: string;
    titleEn: string;
    summaryKo: string;
    summaryEn: string;
    tags: string[];
}

export const SHOWCASE_TEMPLATES: ShowcaseTemplate[] = [
    {
        id: "tpl-saas-pnl",
        kind: "sheet",
        categoryKo: "시트 & 칸반",
        categoryEn: "Sheets & Bases",
        titleKo: "SaaS 월간 손익·마진 모델",
        titleEn: "SaaS Monthly P&L & Margin Model",
        summaryKo: "플랜별 단가·구독자·원가를 `SUMPRODUCT`와 조건부 데이터 막대로 실시간 집계하는 재무 시트.",
        summaryEn: "Compute MRR and margins across pricing tiers with `SUMPRODUCT`, data bars, and validation rules.",
        tags: ["SUMPRODUCT", "Data Bars", "XLSX"],
    },
    {
        id: "tpl-sprint-kanban",
        kind: "sheet",
        categoryKo: "시트 & 칸반",
        categoryEn: "Sheets & Bases",
        titleKo: "제품 스프린트 이슈 트래커",
        titleEn: "Product Sprint Issue Tracker",
        summaryKo: "단일 시트 데이터를 그리드·칸반·간트 타임라인 3종 뷰로 전환해 일정을 관리하는 Bases 템플릿.",
        summaryEn: "Flip one spreadsheet across Grid, Kanban, and Gantt Timeline views with a live record drawer.",
        tags: ["Grid ↔ Kanban", "Gantt", "Record Drawer"],
    },
    {
        id: "tpl-customer-form",
        kind: "form",
        categoryKo: "입력 폼",
        categoryEn: "Forms",
        titleKo: "고객 피드백 · 리드 접수 폼",
        titleEn: "Customer Feedback & Lead Intake Form",
        summaryKo: "응답을 제출하면 연결된 `sheet-q4-feedback` 시트에 즉시 행이 쌓이고 평균 평점이 자동 집계되는 폼.",
        summaryEn: "Collect structured intake entries that append directly into `sheet-q4-feedback` with live rating stats.",
        tags: ["Form → Sheet", "Rating Stats", "MCP"],
    },
    {
        id: "tpl-prd-spec",
        kind: "doc",
        categoryKo: "문서",
        categoryEn: "Docs & Wiki",
        titleKo: "제품 기능 기획서 (PRD)",
        titleEn: "Product Requirements Doc (PRD)",
        summaryKo: "H1~H3 목차, 목표 지표 콜아웃, 요구사항 표, 마일스톤 체크리스트가 구성된 실무 스펙 문서.",
        summaryEn: "Structured spec template with H1–H3 outline, KPI callouts, requirement tables, and checklists.",
        tags: ["Outline", "Tables", "DOCX"],
    },
    {
        id: "tpl-meeting-notes",
        kind: "doc",
        categoryKo: "문서",
        categoryEn: "Docs & Wiki",
        titleKo: "주간 임원 회의록",
        titleEn: "Weekly Executive Brief",
        summaryKo: "시트 매출 셀을 본문에 바인딩해 숫자를 복사하지 않고 최신 실적으로 자동 갱신하는 보고 양식.",
        summaryEn: "Bind live revenue cells directly into narrative paragraphs so weekly numbers never go stale.",
        tags: ["Live Bindings", "Track Changes", "Wiki"],
    },
    {
        id: "tpl-pitch-deck",
        kind: "slide",
        categoryKo: "프레젠테이션",
        categoryEn: "Slides",
        titleKo: "분기 실적 & 제품 피치 덱",
        titleEn: "Quarterly Results & Pitch Deck",
        summaryKo: "표지, 인라인 편집 표, 실시간 막대 차트, 발표자 노트가 포함된 4슬라이드 실행 덱.",
        summaryEn: "Executive deck with inline editable tables, live bar charts, speaker notes, and PPTX export.",
        tags: ["Editable Table", "Bar Chart", "PPTX"],
    },
    {
        id: "tpl-product-roadmap",
        kind: "board",
        categoryKo: "화이트보드",
        categoryEn: "Boards",
        titleKo: "2026 제품 로드맵 마인드맵",
        titleEn: "2026 Product Roadmap Mindmap",
        summaryKo: "분기별 목표를 무한 캔버스 트리로 배치하고 자동 정렬·하위 분기로 확장하는 전략 보드.",
        summaryEn: "Map quarterly initiatives on an infinite canvas with section frames and one-click Auto-Layout.",
        tags: ["Auto-Layout", "Section Frames", "SVG / PNG"],
    },
    {
        id: "tpl-cicd-workflow",
        kind: "dev",
        categoryKo: "개발",
        categoryEn: "Development",
        titleKo: "CI/CD 카나리 배포 파이프라인",
        titleEn: "CI/CD Canary Deployment Pipeline",
        summaryKo: "빌드, 테스트, 카나리 검증과 프로덕션 배포를 연결한 워크플로우.",
        summaryEn: "Connect build, test, canary validation, and production deployment in a workflow.",
        tags: ["DAG", "CI/CD", "YAML"],
    },
    {
        id: "tpl-feature-flags",
        kind: "dev",
        categoryKo: "개발",
        categoryEn: "Development",
        titleKo: "릴리즈 Feature Flags",
        titleEn: "Release Feature Flags",
        summaryKo: "기능별 활성화 상태와 롤아웃 비율을 관리하는 릴리즈 플래그.",
        summaryEn: "Manage feature activation and rollout percentages for your releases.",
        tags: ["Flags", "Rollout", "Environments"],
    },
    {
        id: "tpl-openapi-gateway",
        kind: "dev",
        categoryKo: "개발",
        categoryEn: "Development",
        titleKo: "Core API 스펙 (OpenAPI 3.1)",
        titleEn: "Core API Specification (OpenAPI 3.1)",
        summaryKo: "인증과 엔드포인트를 정의한 API 게이트웨이 스펙.",
        summaryEn: "Define gateway endpoints and authentication in an API specification.",
        tags: ["OpenAPI 3.1", "REST", "Auth"],
    },
    {
        id: "tpl-live-dashboard",
        kind: "analytics",
        categoryKo: "분석",
        categoryEn: "Analytics",
        titleKo: "실시간 KPI 대시보드",
        titleEn: "Live KPI Dashboard",
        summaryKo: "시트에 연결된 매출 지표와 성장 추이를 한눈에 확인하는 대시보드.",
        summaryEn: "Track sheet-linked revenue metrics and growth trends in one dashboard.",
        tags: ["Live Sheet", "KPI", "Charts"],
    },
    {
        id: "tpl-system-diagram",
        kind: "dev",
        categoryKo: "개발",
        categoryEn: "Development",
        titleKo: "시스템 아키텍처 다이어그램",
        titleEn: "System Architecture Diagram",
        summaryKo: "웹 앱, 동기화 허브와 저장소의 연결을 표현하는 아키텍처 다이어그램.",
        summaryEn: "Map connections between the web app, sync hub, and storage.",
        tags: ["Architecture", "Mermaid", "Diagram"],
    },
    {
        id: "tpl-sprint-issues",
        kind: "dev",
        categoryKo: "개발",
        categoryEn: "Development",
        titleKo: "Q4 스프린트 이슈 트래커",
        titleEn: "Q4 Sprint Issue Tracker",
        summaryKo: "스프린트 목표와 이슈 상태, 우선순위를 관리하는 칸반 트래커.",
        summaryEn: "Track sprint goals, issue status, and priorities on a Kanban board.",
        tags: ["Sprint", "Kanban", "Issues"],
    },
];

function TemplateWireframe({id}: {id: TemplateId}) {
    return (
        <div className="showcase-wireframe" aria-hidden="true">
            {id === "tpl-saas-pnl" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="8" y="8" width="284" height="80" rx="5" fill="#ffffff" stroke="#e4e4e7" />
                    <rect x="8" y="8" width="284" height="18" rx="4" fill="#f4f4f5" />
                    <line x1="8" y1="26" x2="292" y2="26" stroke="#e4e4e7" />
                    <line x1="94" y1="8" x2="94" y2="88" stroke="#f4f4f5" />
                    <line x1="176" y1="8" x2="176" y2="88" stroke="#f4f4f5" />
                    <line x1="236" y1="8" x2="236" y2="88" stroke="#f4f4f5" />
                    <rect x="102" y="32" width="54" height="8" rx="2" fill="#e4e4e7" />
                    <rect x="102" y="48" width="38" height="8" rx="2" fill="#d4d4d8" />
                    <rect x="102" y="64" width="66" height="8" rx="2" fill="#18181b" />
                    <text x="16" y="20" fontSize="8" fontWeight="700" fill="#52525b" fontFamily="ui-monospace, monospace">PLAN</text>
                    <text x="102" y="20" fontSize="8" fontWeight="700" fill="#52525b" fontFamily="ui-monospace, monospace">MRR</text>
                    <text x="184" y="20" fontSize="8" fontWeight="700" fill="#52525b" fontFamily="ui-monospace, monospace">MARGIN</text>
                    <text x="244" y="20" fontSize="8" fontWeight="700" fill="#52525b" fontFamily="ui-monospace, monospace">STATUS</text>
                    <text x="16" y="39" fontSize="8" fill="#18181b" fontFamily="Inter, sans-serif">Starter</text>
                    <text x="16" y="55" fontSize="8" fill="#18181b" fontFamily="Inter, sans-serif">Team</text>
                    <text x="16" y="71" fontSize="8" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">Enterprise</text>
                    <text x="184" y="39" fontSize="8" fill="#059669" fontFamily="ui-monospace, monospace">74.2%</text>
                    <text x="184" y="55" fontSize="8" fill="#059669" fontFamily="ui-monospace, monospace">81.5%</text>
                    <text x="184" y="71" fontSize="8" fontWeight="700" fill="#059669" fontFamily="ui-monospace, monospace">86.0%</text>
                </svg>
            )}
            {id === "tpl-sprint-kanban" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    {[
                        {x: 8, label: "BACKLOG", n: 2},
                        {x: 106, label: "IN PROGRESS", n: 2},
                        {x: 204, label: "DONE", n: 1},
                    ].map(col => (
                        <g key={col.label}>
                            <rect x={col.x} y="8" width="88" height="80" rx="5" fill="#f4f4f5" stroke="#e4e4e7" />
                            <text x={col.x + 8} y="21" fontSize="7.5" fontWeight="700" fill="#52525b" fontFamily="ui-monospace, monospace">
                                {col.label}
                            </text>
                            {Array.from({length: col.n}).map((_, i) => (
                                <g key={i}>
                                    <rect x={col.x + 6} y={28 + i * 27} width="76" height="22" rx="3.5" fill="#ffffff" stroke="#d4d4d8" />
                                    <rect x={col.x + 12} y={35 + i * 27} width="46" height="4" rx="1.5" fill="#18181b" />
                                    <rect x={col.x + 12} y={42 + i * 27} width="28" height="3" rx="1.5" fill="#a1a1aa" />
                                </g>
                            ))}
                        </g>
                    ))}
                </svg>
            )}
            {id === "tpl-customer-form" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="20" y="8" width="126" height="80" rx="5" fill="#ffffff" stroke="#18181b" strokeWidth="1.1" />
                    <rect x="30" y="18" width="70" height="5" rx="1.5" fill="#09090b" />
                    <rect x="30" y="29" width="104" height="12" rx="3" fill="#fafafa" stroke="#d4d4d8" />
                    <rect x="30" y="47" width="104" height="12" rx="3" fill="#fafafa" stroke="#d4d4d8" />
                    <rect x="92" y="66" width="42" height="14" rx="3" fill="#09090b" />
                    <text x="113" y="75.5" textAnchor="middle" fontSize="7" fontWeight="700" fill="#ffffff" fontFamily="Inter, sans-serif">Submit</text>
                    <line x1="148" y1="48" x2="174" y2="48" stroke="#52525b" strokeWidth="1.3" />
                    <rect x="176" y="16" width="104" height="64" rx="5" fill="#fafafa" stroke="#e4e4e7" />
                    <text x="184" y="30" fontSize="7.5" fontWeight="700" fill="#059669" fontFamily="ui-monospace, monospace">sheet-feedback</text>
                    <rect x="184" y="38" width="88" height="9" rx="2" fill="#ffffff" stroke="#e4e4e7" />
                    <rect x="184" y="51" width="88" height="9" rx="2" fill="#ffffff" stroke="#e4e4e7" />
                    <rect x="184" y="64" width="88" height="9" rx="2" fill="#ecfdf5" stroke="#a7f3d0" />
                </svg>
            )}
            {id === "tpl-prd-spec" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="34" y="6" width="232" height="84" rx="4" fill="#ffffff" stroke="#e4e4e7" />
                    <rect x="48" y="16" width="98" height="7" rx="2" fill="#09090b" />
                    <rect x="48" y="29" width="198" height="3.5" rx="1.5" fill="#a1a1aa" />
                    <rect x="48" y="36" width="174" height="3.5" rx="1.5" fill="#d4d4d8" />
                    <rect x="48" y="46" width="200" height="16" rx="3" fill="#fafafa" stroke="#e4e4e7" />
                    <rect x="55" y="52" width="120" height="4" rx="1.5" fill="#52525b" />
                    <rect x="48" y="69" width="8" height="8" rx="2" fill="#09090b" />
                    <rect x="62" y="71" width="110" height="4" rx="1.5" fill="#71717a" />
                </svg>
            )}
            {id === "tpl-meeting-notes" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="24" y="8" width="252" height="80" rx="5" fill="#ffffff" stroke="#e4e4e7" />
                    <text x="38" y="25" fontSize="9.5" fontWeight="700" fill="#09090b" fontFamily="Inter, sans-serif">
                        Q4 Executive Weekly Sync
                    </text>
                    <rect x="38" y="34" width="66" height="4" rx="1.5" fill="#71717a" />
                    <rect x="110" y="30" width="84" height="14" rx="4" fill="#f4f4f5" stroke="#18181b" strokeWidth="0.9" />
                    <text x="152" y="40" textAnchor="middle" fontSize="7.5" fontWeight="700" fill="#09090b" fontFamily="ui-monospace, monospace">
                        ₩145,000,000
                    </text>
                    <rect x="38" y="54" width="218" height="3.5" rx="1.5" fill="#d4d4d8" />
                    <rect x="38" y="64" width="184" height="3.5" rx="1.5" fill="#d4d4d8" />
                    <rect x="38" y="74" width="124" height="3.5" rx="1.5" fill="#a1a1aa" />
                </svg>
            )}
            {id === "tpl-pitch-deck" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="22" y="8" width="256" height="80" rx="5" fill="#09090b" />
                    <text x="38" y="28" fontSize="8" fontWeight="600" fill="#a1a1aa" fontFamily="ui-monospace, monospace">
                        Q4 EXECUTIVE DECK
                    </text>
                    <text x="38" y="46" fontSize="13" fontWeight="700" fill="#ffffff" fontFamily="Inter, sans-serif">
                        ₩145.0M
                    </text>
                    <text x="38" y="60" fontSize="7.5" fill="#86efac" fontFamily="ui-monospace, monospace">
                        +21% vs Target
                    </text>
                    <rect x="164" y="54" width="18" height="22" rx="2" fill="#3f3f46" />
                    <rect x="190" y="42" width="18" height="34" rx="2" fill="#71717a" />
                    <rect x="216" y="28" width="18" height="48" rx="2" fill="#ffffff" />
                    <rect x="242" y="20" width="18" height="56" rx="2" fill="#86efac" />
                </svg>
            )}
            {id === "tpl-product-roadmap" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="8" y="8" width="284" height="80" rx="5" fill="#fafafa" stroke="#e4e4e7" />
                    <path d="M 104 48 C 132 48, 132 26, 166 26" fill="none" stroke="#52525b" strokeWidth="1.25" />
                    <path d="M 104 48 L 166 48" fill="none" stroke="#52525b" strokeWidth="1.25" />
                    <path d="M 104 48 C 132 48, 132 70, 166 70" fill="none" stroke="#52525b" strokeWidth="1.25" />
                    <rect x="24" y="36" width="80" height="24" rx="4" fill="#09090b" />
                    <text x="64" y="51" textAnchor="middle" fontSize="8" fontWeight="700" fill="#ffffff" fontFamily="Inter, sans-serif">
                        2026 Plan
                    </text>
                    {[
                        {y: 17, label: "Q1 · Core Engine"},
                        {y: 39, label: "Q2 · MCP & AI"},
                        {y: 61, label: "Q3 · Enterprise"},
                    ].map(n => (
                        <g key={n.label}>
                            <rect x="166" y={n.y} width="104" height="18" rx="3.5" fill="#ffffff" stroke="#18181b" strokeWidth="1" />
                            <text x="176" y={n.y + 12} fontSize="7.5" fontWeight="600" fill="#18181b" fontFamily="ui-monospace, monospace">
                                {n.label}
                            </text>
                        </g>
                    ))}
                </svg>
            )}
            {id === "tpl-cicd-workflow" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <path d="M75 48H98 M158 48H181 M241 48H260" stroke="#71717a" strokeWidth="1.5" />
                    {["Push", "Build", "Canary", "Deploy"].map((label, i) => (
                        <g key={label}>
                            <rect x={15 + i * 70} y="35" width="60" height="26" rx="4" fill={i === 3 ? "#18181b" : "#ffffff"} stroke="#18181b" />
                            <text x={45 + i * 70} y="51" textAnchor="middle" fontSize="8" fill={i === 3 ? "#ffffff" : "#18181b"}>{label}</text>
                        </g>
                    ))}
                </svg>
            )}
            {id === "tpl-feature-flags" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="20" y="8" width="260" height="80" rx="5" fill="#ffffff" stroke="#e4e4e7" />
                    {["ai.search.v2", "sync.crdt.edge", "billing.usage.alerts"].map((label, i) => (
                        <g key={label}>
                            <text x="32" y={28 + i * 22} fontSize="8" fill="#18181b" fontFamily="ui-monospace, monospace">{label}</text>
                            <rect x="222" y={17 + i * 22} width="38" height="14" rx="7" fill={i === 2 ? "#d4d4d8" : "#059669"} />
                            <circle cx={i === 2 ? 229 : 253} cy={24 + i * 22} r="5" fill="#ffffff" />
                        </g>
                    ))}
                </svg>
            )}
            {id === "tpl-openapi-gateway" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="20" y="8" width="260" height="80" rx="5" fill="#ffffff" stroke="#e4e4e7" />
                    {["/v1/health", "/v1/workspaces", "/v1/mcp/tools/call"].map((path, i) => (
                        <g key={path}>
                            <rect x="30" y={16 + i * 23} width="36" height="16" rx="3" fill={i === 2 ? "#eff6ff" : "#ecfdf5"} />
                            <text x="48" y={27 + i * 23} textAnchor="middle" fontSize="7" fontWeight="700" fill={i === 2 ? "#2563eb" : "#059669"}>{i === 2 ? "POST" : "GET"}</text>
                            <text x="76" y={27 + i * 23} fontSize="8" fill="#18181b" fontFamily="ui-monospace, monospace">{path}</text>
                        </g>
                    ))}
                </svg>
            )}
            {id === "tpl-live-dashboard" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <rect x="12" y="8" width="84" height="80" rx="5" fill="#ffffff" stroke="#e4e4e7" />
                    <text x="22" y="28" fontSize="8" fill="#71717a">Revenue</text>
                    <text x="22" y="48" fontSize="12" fontWeight="700" fill="#18181b">₩145M</text>
                    <text x="22" y="64" fontSize="8" fill="#059669">+42% YoY</text>
                    <rect x="104" y="8" width="184" height="80" rx="5" fill="#ffffff" stroke="#e4e4e7" />
                    {[24, 34, 46, 60].map((height, i) => (
                        <rect key={height} x={124 + i * 37} y={78 - height} width="22" height={height} rx="2" fill={i === 3 ? "#059669" : "#d4d4d8"} />
                    ))}
                </svg>
            )}
            {id === "tpl-system-diagram" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    <path d="M90 48H115 M185 48H210" stroke="#71717a" strokeWidth="1.5" />
                    {["Web SPA", "Sync Hub", "Store"].map((label, i) => (
                        <g key={label}>
                            <rect x={20 + i * 95} y="32" width="70" height="32" rx="5" fill="#ffffff" stroke="#18181b" />
                            <text x={55 + i * 95} y="51" textAnchor="middle" fontSize="8" fill="#18181b">{label}</text>
                        </g>
                    ))}
                </svg>
            )}
            {id === "tpl-sprint-issues" && (
                <svg viewBox="0 0 300 96" width="100%" height="96">
                    {["TODO", "IN PROGRESS", "DONE"].map((label, i) => (
                        <g key={label}>
                            <rect x={8 + i * 98} y="8" width="88" height="80" rx="5" fill="#f4f4f5" stroke="#e4e4e7" />
                            <text x={16 + i * 98} y="22" fontSize="7" fontWeight="700" fill="#52525b">{label}</text>
                            <rect x={14 + i * 98} y="30" width="76" height="24" rx="3" fill="#ffffff" stroke="#d4d4d8" />
                            <rect x={20 + i * 98} y="37" width="52" height="4" rx="2" fill="#18181b" />
                            <rect x={20 + i * 98} y="45" width="30" height="3" rx="1.5" fill="#a1a1aa" />
                        </g>
                    ))}
                </svg>
            )}
        </div>
    );
}

interface ShowcasePageProps {
    onLaunchTemplate: (templateId: TemplateId) => void;
    onOpenDocs: (slug?: string) => void;
    onOpenPlayground: () => void;
    onOpenChangelog: () => void;
    onNavigateHome: () => void;
    onLaunchEditor: (kind: "doc" | "sheet" | "slide" | "board" | "form") => void;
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

const CATEGORIES: Array<{id: TemplateCategory; ko: string; en: string}> = [
    {id: "all", ko: "전체", en: "All"},
    {id: "doc", ko: "문서", en: "Docs"},
    {id: "sheet", ko: "시트 & 칸반", en: "Sheets"},
    {id: "slide", ko: "프레젠테이션", en: "Slides"},
    {id: "board", ko: "화이트보드", en: "Boards"},
    {id: "form", ko: "입력 폼", en: "Forms"},
    {id: "dev", ko: "개발", en: "Development"},
    {id: "analytics", ko: "분석", en: "Analytics"},
];

export default function ShowcasePage({
    onLaunchTemplate,
    onOpenDocs,
    onOpenPlayground,
    onOpenChangelog,
    onNavigateHome,
    onLaunchEditor,
}: ShowcasePageProps) {
    const {locale, toggleLocale, t} = useLocale();
    const [activeCat, setActiveCat] = useState<TemplateCategory>("all");
    const items = activeCat === "all" ? SHOWCASE_TEMPLATES : SHOWCASE_TEMPLATES.filter(item => item.kind === activeCat);

    return (
        <div className="site-shell">
            <header className="site-nav">
                <div className="site-nav-inner">
                    <button type="button" className="site-brand docs-brand-btn" onClick={onNavigateHome}>
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">Templates</span>
                    </button>
                    <nav className="site-nav-links" aria-label={t("사이트 탐색", "Navigation")}>
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>{t("홈", "Home")}</button>
                        <button type="button" className="docs-nav-btn" onClick={() => onOpenDocs("getting-started")}>{t("문서", "Docs")}</button>
                        <button type="button" className="docs-nav-btn active">{t("템플릿", "Templates")}</button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>{t("플레이그라운드", "Playground")}</button>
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
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor("doc")}>
                            {t("에디터 열기", "Launch App")}
                        </button>
                    </div>
                </div>
            </header>

            <main className="site-main" style={{paddingTop: 52, gap: 36}}>
                <section className="site-section-head" style={{maxWidth: 700}}>
                    <span className="site-section-tag">TEMPLATES · ZERO SETUP</span>
                    <h1 style={{margin: "0 0 10px", fontSize: 36, fontWeight: 700, letterSpacing: "-0.03em", color: "#09090b"}}>
                        {t("즉시 실행 가능한 실무 템플릿", "Production-ready starter templates")}
                    </h1>
                    <p>
                        {t(
                            "클릭 즉시 실제 수식·바인딩·레이아웃이 채워진 워크스페이스 유닛을 브라우저에서 엽니다.",
                            "Open pre-wired documents, development tools, and dashboards directly in your browser workspace.",
                        )}
                    </p>
                </section>

                <div className="showcase-filters" role="tablist" aria-label={t("템플릿 분류", "Template categories")}>
                    {CATEGORIES.map(cat => (
                        <button
                            key={cat.id}
                            type="button"
                            role="tab"
                            aria-selected={activeCat === cat.id}
                            className={`showcase-filter-btn ${activeCat === cat.id ? "active" : ""}`}
                            onClick={() => setActiveCat(cat.id)}
                        >
                            {locale === "en" ? cat.en : cat.ko}
                        </button>
                    ))}
                </div>

                <section className="site-editor-grid">
                    {items.map((tpl, idx) => {
                        const Icon =
                            tpl.kind === "doc"
                                ? FileText
                                : tpl.kind === "sheet"
                                  ? FileSpreadsheet
                                  : tpl.kind === "slide"
                                    ? Presentation
                                    : tpl.kind === "form"
                                      ? ClipboardList
                                      : tpl.kind === "dev"
                                        ? Code2
                                        : tpl.kind === "analytics"
                                          ? BarChart3
                                      : Workflow;
                        return (
                            <article key={tpl.id} className="site-editor-cell showcase-card">
                                <TemplateWireframe id={tpl.id} />
                                <div className="site-editor-cell-top">
                                    <span className="site-editor-num">
                                        {String(idx + 1).padStart(2, "0")} · {locale === "en" ? tpl.categoryEn : tpl.categoryKo}
                                    </span>
                                    <Icon size={16} strokeWidth={1.6} color="#52525b" />
                                </div>
                                <h3>{locale === "en" ? tpl.titleEn : tpl.titleKo}</h3>
                                <p>{renderRichText(locale === "en" ? tpl.summaryEn : tpl.summaryKo)}</p>
                                <div className="showcase-tag-row">
                                    {tpl.tags.map(tag => (
                                        <code key={tag} className="docs-spec-meta">{tag}</code>
                                    ))}
                                </div>
                                <button
                                    type="button"
                                    className="site-cell-link"
                                    onClick={() => onLaunchTemplate(tpl.id)}
                                >
                                    {t("워크스페이스에서 열기", "Open template")} <ArrowRight size={13} />
                                </button>
                            </article>
                        );
                    })}
                </section>
            </main>
        </div>
    );
}
