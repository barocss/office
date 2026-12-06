import {useEffect, useMemo, useRef, useState} from "react";
import {
    AlertTriangle,
    ArrowLeft,
    ArrowRight,
    ArrowUpRight,
    Check,
    Copy,
    Globe,
    Hash,
    Info,
    Lightbulb,
    Search,
    X,
} from "lucide-react";
import {findDocPage, getDocGroups, getDocPages} from "./docs-data.ts";
import type {DocCodeBlock, DocCodeTab, DocEditorTarget} from "./docs-data.ts";
import {DocsDiagram, DocsInteractiveWidget, renderHighlightedCode, renderRichText} from "./DocsVisuals.tsx";
import {useLocale} from "../lib/i18n.ts";

interface DocsSiteProps {
    slug: string;
    onSelectSlug: (slug: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onOpenChangelog: () => void;
    onLaunchEditor: (kind: DocEditorTarget) => void;
    onNavigateHome: () => void;
}

const EDITOR_LABELS: Record<DocEditorTarget, {ko: string; en: string}> = {
    doc: {ko: "Docs 에디터에서 체험", en: "Open in Docs"},
    sheet: {ko: "Sheets 에디터에서 체험", en: "Open in Sheets"},
    slide: {ko: "Slides 에디터에서 체험", en: "Open in Slides"},
    board: {ko: "Boards 캔버스에서 체험", en: "Open in Boards"},
    form: {ko: "Forms 빌더에서 체험", en: "Open in Forms"},
    workflow: {ko: "Workflow 에디터에서 체험", en: "Open in Workflow"},
    flags: {ko: "Feature Flags에서 체험", en: "Open in Feature Flags"},
    api: {ko: "API Spec에서 체험", en: "Open in API Spec"},
    timeline: {ko: "Timeline에서 체험", en: "Open in Timeline"},
    diagram: {ko: "Diagram에서 체험", en: "Open in Diagram"},
    dashboard: {ko: "Dashboard에서 체험", en: "Open in Dashboard"},
    design: {ko: "Design에서 체험", en: "Open in Design"},
    issue: {ko: "Issue Tracker에서 체험", en: "Open in Issue Tracker"},
    schedule: {ko: "Schedule에서 체험", en: "Open in Schedule"},
};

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

function CodeBlockView({
    block,
    copyKey,
    copiedKey,
    onCopy,
}: {
    block: DocCodeBlock;
    copyKey: string;
    copiedKey: string | null;
    onCopy: (key: string, text: string) => void;
}) {
    return (
        <div className="docs-code-block">
            <div className="docs-code-head">
                <span className="docs-code-title">{block.title ?? block.lang}</span>
                <button type="button" className="site-code-copy" onClick={() => onCopy(copyKey, block.body)}>
                    {copiedKey === copyKey ? (
                        <><Check size={12} /> 복사됨</>
                    ) : (
                        <><Copy size={12} /> 복사</>
                    )}
                </button>
            </div>
            <pre>
                <code>{renderHighlightedCode(block.body, block.lang)}</code>
            </pre>
        </div>
    );
}

function CodeTabsView({
    tabs,
    copyKeyPrefix,
    copiedKey,
    onCopy,
}: {
    tabs: DocCodeTab[];
    copyKeyPrefix: string;
    copiedKey: string | null;
    onCopy: (key: string, text: string) => void;
}) {
    const [activeIdx, setActiveIdx] = useState(0);
    const active = tabs[activeIdx] ?? tabs[0];
    const copyKey = `${copyKeyPrefix}:${active.label}`;

    return (
        <div className="docs-code-block">
            <div className="docs-code-head docs-code-head-tabs" role="tablist">
                <div className="docs-code-tab-list">
                    {tabs.map((tab, idx) => (
                        <button
                            key={tab.label}
                            type="button"
                            role="tab"
                            aria-selected={idx === activeIdx}
                            className={`docs-code-tab-btn ${idx === activeIdx ? "active" : ""}`}
                            onClick={() => setActiveIdx(idx)}
                        >
                            {tab.label}
                        </button>
                    ))}
                </div>
                <button type="button" className="site-code-copy" onClick={() => onCopy(copyKey, active.body)}>
                    {copiedKey === copyKey ? (
                        <><Check size={12} /> 복사됨</>
                    ) : (
                        <><Copy size={12} /> 복사</>
                    )}
                </button>
            </div>
            <pre>
                <code>{renderHighlightedCode(active.body, active.lang)}</code>
            </pre>
        </div>
    );
}

export default function DocsSite({
    slug,
    onSelectSlug,
    onOpenShowcase,
    onOpenPlayground,
    onOpenChangelog,
    onLaunchEditor,
    onNavigateHome,
}: DocsSiteProps) {
    const {locale, toggleLocale, t} = useLocale();
    const [query, setQuery] = useState("");
    const [searchModalOpen, setSearchModalOpen] = useState(false);
    const [modalQuery, setModalQuery] = useState("");
    const [modalIdx, setModalIdx] = useState(0);
    const modalInputRef = useRef<HTMLInputElement | null>(null);
    const [copiedKey, setCopiedKey] = useState<string | null>(null);
    const [activeSectionId, setActiveSectionId] = useState<string>("");

    const docGroups = useMemo(() => getDocGroups(locale), [locale]);
    const docPages = useMemo(() => getDocPages(locale), [locale]);
    const page = useMemo(() => findDocPage(slug, locale), [slug, locale]);
    const pageIndex = useMemo(() => docPages.findIndex(p => p.slug === page.slug), [docPages, page.slug]);
    const prevPage = pageIndex > 0 ? docPages[pageIndex - 1] : null;
    const nextPage = pageIndex >= 0 && pageIndex < docPages.length - 1 ? docPages[pageIndex + 1] : null;

    useEffect(() => {
        document.title = `${page.title} — BaroCSS Office Docs`;
    }, [page.title]);

    useEffect(() => {
        const onKey = (e: KeyboardEvent) => {
            if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
                e.preventDefault();
                setSearchModalOpen(prev => {
                    const next = !prev;
                    if (next) {
                        setModalQuery("");
                        setModalIdx(0);
                        setTimeout(() => modalInputRef.current?.focus(), 0);
                    }
                    return next;
                });
            } else if (e.key === "Escape" && searchModalOpen) {
                setSearchModalOpen(false);
            }
        };
        window.addEventListener("keydown", onKey);
        return () => window.removeEventListener("keydown", onKey);
    }, [searchModalOpen]);

    const searchIndex = useMemo(() => {
        const entries: Array<{slug: string; anchor?: string; title: string; group: string; snippet: string}> = [];
        for (const p of docPages) {
            entries.push({slug: p.slug, title: p.title, group: p.group, snippet: p.description});
            for (const s of p.sections) {
                entries.push({
                    slug: p.slug,
                    anchor: s.id,
                    title: `${p.title} › ${s.heading}`,
                    group: p.group,
                    snippet:
                        s.paragraphs?.[0] ??
                        s.cards?.[0]?.body ??
                        s.api?.[0]?.signature ??
                        s.steps?.[0]?.body ??
                        p.description,
                });
            }
        }
        return entries;
    }, [docPages]);

    const modalResults = useMemo(() => {
        const q = modalQuery.trim().toLowerCase();
        if (!q) return searchIndex.filter(e => !e.anchor).slice(0, 8);
        return searchIndex
            .filter(e => `${e.title} ${e.group} ${e.snippet}`.toLowerCase().includes(q))
            .slice(0, 10);
    }, [modalQuery, searchIndex]);

    // Scrollspy for right-rail TOC
    useEffect(() => {
        setActiveSectionId(page.sections[0]?.id ?? "");
        if (typeof IntersectionObserver === "undefined") return;
        const els = page.sections
            .map(s => document.getElementById(s.id))
            .filter((el): el is HTMLElement => el !== null);
        if (els.length === 0) return;

        const io = new IntersectionObserver(
            entries => {
                const visible = entries.find(e => e.isIntersecting);
                if (visible?.target.id) setActiveSectionId(visible.target.id);
            },
            {rootMargin: "-80px 0px -65% 0px", threshold: 0},
        );
        els.forEach(el => io.observe(el));
        return () => io.disconnect();
    }, [page]);

    const filteredPages = useMemo(() => {
        const q = query.trim().toLowerCase();
        if (!q) return docPages;
        return docPages.filter(p => {
            const hay = [
                p.title,
                p.description,
                p.group,
                p.badge,
                ...p.sections.map(
                    s =>
                        `${s.heading} ${(s.paragraphs ?? []).join(" ")} ${(s.bullets ?? []).join(" ")} ${(s.cards ?? []).map(c => `${c.title} ${c.body}`).join(" ")} ${(s.api ?? []).map(a => `${a.signature} ${a.summary}`).join(" ")}`,
                ),
            ]
                .join(" ")
                .toLowerCase();
            return hay.includes(q);
        });
    }, [query, docPages]);

    const handleCopy = (key: string, text: string) => {
        if (typeof navigator !== "undefined" && navigator.clipboard?.writeText) {
            void navigator.clipboard.writeText(text);
        }
        setCopiedKey(key);
        window.setTimeout(() => setCopiedKey(prev => (prev === key ? null : prev)), 1600);
    };

    const goPage = (nextSlug: string) => {
        onSelectSlug(nextSlug);
        window.scrollTo({top: 0, behavior: "instant"});
    };

    return (
        <div className="site-shell">
            {/* Shared Minimal Top Navigation */}
            <header className="site-nav">
                <div className="docs-nav-inner">
                    <button type="button" className="site-brand docs-brand-btn" onClick={onNavigateHome}>
                        <BrandMark />
                        <span className="site-brand-name">BaroCSS Office</span>
                        <span className="site-version-pill">Docs</span>
                    </button>

                    <nav className="site-nav-links" aria-label={t("문서 상단 탐색", "Documentation navigation")}>
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>
                            {t("홈", "Home")}
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.slug === "getting-started" || page.slug === "concepts" ? "active" : ""}`}
                            onClick={() => goPage("getting-started")}
                        >
                            {t("시작하기", "Get Started")}
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.slug.startsWith("editors/") ? "active" : ""}`}
                            onClick={() => goPage("editors/docs")}
                        >
                            {t("에디터", "Editors")}
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.slug.startsWith("ai/") ? "active" : ""}`}
                            onClick={() => goPage("ai/mcp")}
                        >
                            AI &amp; MCP
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.slug.startsWith("sdk/") ? "active" : ""}`}
                            onClick={() => goPage("sdk/facade")}
                        >
                            SDK
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>
                            {t("템플릿", "Templates")}
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>
                            {t("플레이그라운드", "Playground")}
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenChangelog}>
                            {t("변경 이력", "Changelog")}
                        </button>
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
                            title={t("언어 전환", "Switch language")}
                        >
                            <Globe size={13} />
                            <span>{locale === "ko" ? "EN" : "한국어"}</span>
                        </button>
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor(page.editorTarget ?? "doc")}>
                            {t("에디터 열기", "Launch App")}
                        </button>
                    </div>
                </div>
            </header>

            <div className="docs-layout">
                {/* Left Sidebar Navigation */}
                <aside className="docs-sidebar" aria-label="문서 목차">
                    <div className="docs-search-box">
                        <Search size={13} color="#71717a" />
                        <input
                            type="search"
                            value={query}
                            onChange={e => setQuery(e.target.value)}
                            placeholder={t("문서·API 검색...", "Filter docs & API...")}
                            aria-label="문서 필터링"
                        />
                        <button
                            type="button"
                            className="docs-search-kbd-btn"
                            onClick={() => {
                                setSearchModalOpen(true);
                                setModalQuery("");
                                setModalIdx(0);
                                setTimeout(() => modalInputRef.current?.focus(), 0);
                            }}
                            title={t("빠른 문서 검색 열기 (⌘K)", "Quick search (⌘K)")}
                        >
                            ⌘K
                        </button>
                    </div>

                    <div className="docs-sidebar-groups">
                        {docGroups.map(group => {
                            const items = filteredPages.filter(p => p.group === group);
                            if (items.length === 0) return null;
                            return (
                                <div key={group} className="docs-sidebar-group">
                                    <div className="docs-sidebar-group-title">{group}</div>
                                    <ul>
                                        {items.map(item => (
                                            <li key={item.slug}>
                                                <button
                                                    type="button"
                                                    className={`docs-sidebar-link ${item.slug === page.slug ? "active" : ""}`}
                                                    onClick={() => goPage(item.slug)}
                                                >
                                                    {item.title}
                                                </button>
                                            </li>
                                        ))}
                                    </ul>
                                </div>
                            );
                        })}
                        {filteredPages.length === 0 && (
                            <div className="docs-sidebar-empty">{t("일치하는 문서가 없습니다.", "No matching docs.")}</div>
                        )}
                    </div>
                </aside>

                {/* Center Documentation Content */}
                <article className="docs-article">
                    <div className="docs-breadcrumb">
                        <button type="button" onClick={() => goPage("getting-started")}>{t("문서", "Docs")}</button>
                        <span>/</span>
                        <span>{page.group}</span>
                        <span>/</span>
                        <strong>{page.title}</strong>
                    </div>

                    <header className="docs-article-header">
                        <div className="docs-article-meta">
                            <span className="docs-badge-pill">{page.badge}</span>
                            <span className="docs-version-tag">v2.2.0</span>
                        </div>
                        <h1>{page.title}</h1>
                        <p>{renderRichText(page.description)}</p>
                        {page.editorTarget && (
                            <div className="docs-article-cta-row">
                                <button
                                    type="button"
                                    className="site-cta-sec"
                                    onClick={() => onLaunchEditor(page.editorTarget!)}
                                >
                                    {locale === "en" ? EDITOR_LABELS[page.editorTarget].en : EDITOR_LABELS[page.editorTarget].ko}
                                    <ArrowUpRight size={14} />
                                </button>
                            </div>
                        )}
                    </header>

                    <div className="docs-sections">
                        {page.sections.map(sec => (
                            <section key={sec.id} id={sec.id} className="docs-sec">
                                <h2 className="docs-sec-heading">
                                    <span>{sec.heading}</span>
                                    <a href={`#${sec.id}`} className="docs-heading-anchor" aria-label={`${sec.heading} 링크`}>
                                        <Hash size={14} />
                                    </a>
                                </h2>

                                {sec.paragraphs?.map((para, idx) => (
                                    <p key={idx}>{renderRichText(para)}</p>
                                ))}

                                {sec.diagram && <DocsDiagram id={sec.diagram.id} caption={sec.diagram.caption} />}

                                {sec.interactive && <DocsInteractiveWidget id={sec.interactive} />}

                                {sec.steps && (
                                    <ol className="docs-steps">
                                        {sec.steps.map((step, sIdx) => (
                                            <li key={step.title} className="docs-step-item">
                                                <div className="docs-step-rail" aria-hidden="true">
                                                    <span className="docs-step-num">{String(sIdx + 1).padStart(2, "0")}</span>
                                                    {sIdx < sec.steps!.length - 1 && <span className="docs-step-line" />}
                                                </div>
                                                <div className="docs-step-body">
                                                    <h3>{step.title}</h3>
                                                    <p>{renderRichText(step.body)}</p>
                                                    {step.code && (
                                                        <CodeBlockView
                                                            block={step.code}
                                                            copyKey={`${page.slug}:${sec.id}:step:${sIdx}`}
                                                            copiedKey={copiedKey}
                                                            onCopy={handleCopy}
                                                        />
                                                    )}
                                                </div>
                                            </li>
                                        ))}
                                    </ol>
                                )}

                                {sec.cards && (
                                    <div className="docs-spec-grid">
                                        {sec.cards.map(card => (
                                            <div key={card.title} className="docs-spec-card">
                                                <div className="docs-spec-card-top">
                                                    <span className="docs-spec-label">{card.label}</span>
                                                    {card.meta && <code className="docs-spec-meta">{card.meta}</code>}
                                                </div>
                                                <h3>{renderRichText(card.title)}</h3>
                                                <p>{renderRichText(card.body)}</p>
                                            </div>
                                        ))}
                                    </div>
                                )}

                                {sec.api && (
                                    <div className="docs-api-list">
                                        {sec.api.map(item => (
                                            <div key={item.signature} className="docs-api-row">
                                                <div className="docs-api-sig-row">
                                                    <code className="docs-api-sig">{item.signature}</code>
                                                    {item.returns && (
                                                        <span className="docs-api-ret">
                                                            → <code>{item.returns}</code>
                                                        </span>
                                                    )}
                                                </div>
                                                <p>{renderRichText(item.summary)}</p>
                                            </div>
                                        ))}
                                    </div>
                                )}

                                {sec.shortcuts && (
                                    <div className="docs-shortcut-wrap">
                                        <table className="docs-shortcut-table">
                                            <thead>
                                                <tr>
                                                    <th>{t("입력 / 단축키", "Input / Shortcut")}</th>
                                                    <th>{t("동작", "Action")}</th>
                                                    <th>{t("적용 위치", "Context")}</th>
                                                </tr>
                                            </thead>
                                            <tbody>
                                                {sec.shortcuts.map((sc, scIdx) => (
                                                    <tr key={scIdx}>
                                                        <td className="docs-shortcut-keys">
                                                            {sc.keys.map((k, kIdx) =>
                                                                k === "/" ? (
                                                                    <span key={kIdx} className="docs-kbd-sep">/</span>
                                                                ) : (
                                                                    <kbd key={kIdx} className="docs-kbd">{k}</kbd>
                                                                ),
                                                            )}
                                                        </td>
                                                        <td>{renderRichText(sc.action)}</td>
                                                        <td className="docs-shortcut-ctx">{sc.context ?? "—"}</td>
                                                    </tr>
                                                ))}
                                            </tbody>
                                        </table>
                                    </div>
                                )}

                                {sec.bullets && (
                                    <ul className="docs-bullets">
                                        {sec.bullets.map((b, idx) => (
                                            <li key={idx}>
                                                <span className="site-bullet-dash" aria-hidden="true">—</span>
                                                <span>{renderRichText(b)}</span>
                                            </li>
                                        ))}
                                    </ul>
                                )}

                                {sec.table && (
                                    <div className="site-compare-wrap">
                                        <table className="site-compare-table">
                                            <thead>
                                                <tr>
                                                    {sec.table.headers.map(h => (
                                                        <th key={h}>{h}</th>
                                                    ))}
                                                </tr>
                                            </thead>
                                            <tbody>
                                                {sec.table.rows.map((row, rIdx) => (
                                                    <tr key={rIdx}>
                                                        {row.map((cell, cIdx) => (
                                                            <td key={cIdx} className={cIdx === 0 ? "primary-col" : undefined}>
                                                                {renderRichText(cell)}
                                                            </td>
                                                        ))}
                                                    </tr>
                                                ))}
                                            </tbody>
                                        </table>
                                    </div>
                                )}

                                {sec.codeTabs && (
                                    <CodeTabsView
                                        tabs={sec.codeTabs}
                                        copyKeyPrefix={`${page.slug}:${sec.id}`}
                                        copiedKey={copiedKey}
                                        onCopy={handleCopy}
                                    />
                                )}

                                {sec.code && (
                                    <CodeBlockView
                                        block={sec.code}
                                        copyKey={`${page.slug}:${sec.id}`}
                                        copiedKey={copiedKey}
                                        onCopy={handleCopy}
                                    />
                                )}

                                {sec.callout && (
                                    <div className={`docs-callout tone-${sec.callout.tone ?? "note"}`}>
                                        <div className="docs-callout-head">
                                            {sec.callout.tone === "warning" ? (
                                                <AlertTriangle size={14} />
                                            ) : sec.callout.tone === "tip" ? (
                                                <Lightbulb size={14} />
                                            ) : (
                                                <Info size={14} />
                                            )}
                                            <strong>{sec.callout.title}</strong>
                                        </div>
                                        <p>{renderRichText(sec.callout.body)}</p>
                                    </div>
                                )}
                            </section>
                        ))}
                    </div>

                    {/* Prev / Next Navigation */}
                    <nav className="docs-pager" aria-label="이전 및 다음 문서">
                        {prevPage ? (
                            <button type="button" className="docs-pager-card" onClick={() => goPage(prevPage.slug)}>
                                <span className="docs-pager-label"><ArrowLeft size={12} /> {t("이전 문서", "Previous")}</span>
                                <strong>{prevPage.title}</strong>
                            </button>
                        ) : (
                            <div />
                        )}
                        {nextPage ? (
                            <button type="button" className="docs-pager-card next" onClick={() => goPage(nextPage.slug)}>
                                <span className="docs-pager-label">{t("다음 문서", "Next")} <ArrowRight size={12} /></span>
                                <strong>{nextPage.title}</strong>
                            </button>
                        ) : (
                            <div />
                        )}
                    </nav>
                </article>

                {/* Right On-This-Page TOC */}
                <aside className="docs-toc" aria-label="이 페이지 목차">
                    <div className="docs-toc-title">{t("이 페이지 목차", "On this page")}</div>
                    <ul>
                        {page.sections.map(sec => (
                            <li key={sec.id}>
                                <a
                                    href={`#${sec.id}`}
                                    className={activeSectionId === sec.id ? "active" : undefined}
                                >
                                    {sec.heading}
                                </a>
                            </li>
                        ))}
                    </ul>
                </aside>
            </div>

            {searchModalOpen && (
                <div className="docs-search-backdrop" onClick={() => setSearchModalOpen(false)}>
                    <div className="docs-search-modal" onClick={e => e.stopPropagation()} role="dialog" aria-label="문서 빠른 검색">
                        <div className="docs-search-modal-head">
                            <Search size={15} color="#71717a" />
                            <input
                                ref={modalInputRef}
                                type="search"
                                value={modalQuery}
                                onChange={e => {
                                    setModalQuery(e.target.value);
                                    setModalIdx(0);
                                }}
                                onKeyDown={e => {
                                    if (e.key === "ArrowDown") {
                                        e.preventDefault();
                                        setModalIdx(i => Math.min(modalResults.length - 1, i + 1));
                                    } else if (e.key === "ArrowUp") {
                                        e.preventDefault();
                                        setModalIdx(i => Math.max(0, i - 1));
                                    } else if (e.key === "Enter" && modalResults[modalIdx]) {
                                        e.preventDefault();
                                        const hit = modalResults[modalIdx];
                                        goPage(hit.slug);
                                        setSearchModalOpen(false);
                                        if (hit.anchor) {
                                            setTimeout(() => document.getElementById(hit.anchor!)?.scrollIntoView({behavior: "smooth"}), 40);
                                        }
                                    }
                                }}
                                placeholder={t("페이지, API 메서드, MCP 도구 검색...", "Search docs, API methods, MCP tools...")}
                            />
                            <button type="button" className="docs-search-close" onClick={() => setSearchModalOpen(false)}>
                                <X size={14} />
                            </button>
                        </div>
                        <div className="docs-search-results">
                            {modalResults.length === 0 ? (
                                <div className="docs-search-empty">{t("검색 결과가 없습니다.", "No matching entries.")}</div>
                            ) : (
                                modalResults.map((hit, idx) => (
                                    <button
                                        key={`${hit.slug}#${hit.anchor ?? "top"}`}
                                        type="button"
                                        className={`docs-search-hit ${idx === modalIdx ? "active" : ""}`}
                                        onMouseEnter={() => setModalIdx(idx)}
                                        onClick={() => {
                                            goPage(hit.slug);
                                            setSearchModalOpen(false);
                                            if (hit.anchor) {
                                                setTimeout(() => document.getElementById(hit.anchor!)?.scrollIntoView({behavior: "smooth"}), 40);
                                            }
                                        }}
                                    >
                                        <div className="docs-search-hit-top">
                                            <strong>{hit.title}</strong>
                                            <span>{hit.group}</span>
                                        </div>
                                        <p>{hit.snippet.replace(/`|\*\*|\[kbd:|\]/g, "")}</p>
                                    </button>
                                ))
                            )}
                        </div>
                    </div>
                </div>
            )}
        </div>
    );
}
