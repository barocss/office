import {useMemo, useState} from "react";
import {
    ArrowLeft,
    ArrowRight,
    ArrowUpRight,
    Check,
    Copy,
    Search,
} from "lucide-react";
import {DOC_GROUPS, DOC_PAGES, findDocPage} from "./docs-data.ts";
import type {DocEditorTarget} from "./docs-data.ts";

interface DocsSiteProps {
    slug: string;
    onSelectSlug: (slug: string) => void;
    onOpenShowcase: () => void;
    onOpenPlayground: () => void;
    onOpenChangelog: () => void;
    onLaunchEditor: (kind: DocEditorTarget) => void;
    onNavigateHome: () => void;
}

const EDITOR_LABELS: Record<DocEditorTarget, string> = {
    doc: "Docs 에디터 열기",
    sheet: "Sheets 에디터 열기",
    slide: "Slides 에디터 열기",
    board: "Boards 화이트보드 열기",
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

export default function DocsSite({slug, onSelectSlug, onOpenShowcase, onOpenPlayground, onOpenChangelog, onLaunchEditor, onNavigateHome}: DocsSiteProps) {
    const [query, setQuery] = useState("");
    const [copiedKey, setCopiedKey] = useState<string | null>(null);

    const page = useMemo(() => findDocPage(slug), [slug]);
    const pageIndex = useMemo(() => DOC_PAGES.findIndex(p => p.slug === page.slug), [page.slug]);
    const prevPage = pageIndex > 0 ? DOC_PAGES[pageIndex - 1] : null;
    const nextPage = pageIndex >= 0 && pageIndex < DOC_PAGES.length - 1 ? DOC_PAGES[pageIndex + 1] : null;

    const filteredPages = useMemo(() => {
        const q = query.trim().toLowerCase();
        if (!q) return DOC_PAGES;
        return DOC_PAGES.filter(p => {
            const hay = [
                p.title,
                p.description,
                p.group,
                ...p.sections.map(s => `${s.heading} ${(s.paragraphs ?? []).join(" ")} ${(s.bullets ?? []).join(" ")}`),
            ]
                .join(" ")
                .toLowerCase();
            return hay.includes(q);
        });
    }, [query]);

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

                    <nav className="site-nav-links" aria-label="문서 상단 탐색">
                        <button type="button" className="docs-nav-btn" onClick={onNavigateHome}>
                            홈
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.group === "시작하기" ? "active" : ""}`}
                            onClick={() => goPage("getting-started")}
                        >
                            시작하기
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.group === "에디터 가이드" ? "active" : ""}`}
                            onClick={() => goPage("editors/docs")}
                        >
                            에디터
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.group === "AI 에이전트 & MCP" ? "active" : ""}`}
                            onClick={() => goPage("ai/mcp")}
                        >
                            AI &amp; MCP
                        </button>
                        <button
                            type="button"
                            className={`docs-nav-btn ${page.group === "SDK & 확장" ? "active" : ""}`}
                            onClick={() => goPage("sdk/facade")}
                        >
                            SDK
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenShowcase}>
                            템플릿
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenPlayground}>
                            플레이그라운드
                        </button>
                        <button type="button" className="docs-nav-btn" onClick={onOpenChangelog}>
                            변경 이력
                        </button>
                        <a href="https://github.com/barocss/office" target="_blank" rel="noreferrer">
                            GitHub <ArrowUpRight size={12} />
                        </a>
                    </nav>

                    <div className="site-nav-actions">
                        <button type="button" className="site-btn-primary" onClick={() => onLaunchEditor(page.editorTarget ?? "doc")}>
                            에디터 열기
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
                            placeholder="문서 필터링..."
                            aria-label="문서 필터링"
                        />
                    </div>

                    <div className="docs-sidebar-groups">
                        {DOC_GROUPS.map(group => {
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
                            <div className="docs-sidebar-empty">일치하는 문서가 없습니다.</div>
                        )}
                    </div>
                </aside>

                {/* Center Documentation Content */}
                <article className="docs-article">
                    <div className="docs-breadcrumb">
                        <button type="button" onClick={() => goPage("getting-started")}>문서</button>
                        <span>/</span>
                        <span>{page.group}</span>
                        <span>/</span>
                        <strong>{page.title}</strong>
                    </div>

                    <header className="docs-article-header">
                        <h1>{page.title}</h1>
                        <p>{page.description}</p>
                        {page.editorTarget && (
                            <div className="docs-article-cta-row">
                                <button
                                    type="button"
                                    className="site-cta-sec"
                                    onClick={() => onLaunchEditor(page.editorTarget!)}
                                >
                                    {EDITOR_LABELS[page.editorTarget]} <ArrowUpRight size={14} />
                                </button>
                            </div>
                        )}
                    </header>

                    <div className="docs-sections">
                        {page.sections.map(sec => (
                            <section key={sec.id} id={sec.id} className="docs-sec">
                                <h2>{sec.heading}</h2>
                                {sec.paragraphs?.map((para, idx) => (
                                    <p key={idx}>{para}</p>
                                ))}
                                {sec.bullets && (
                                    <ul className="docs-bullets">
                                        {sec.bullets.map((b, idx) => (
                                            <li key={idx}>
                                                <span className="site-bullet-dash" aria-hidden="true">—</span>
                                                <span>{b}</span>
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
                                                                {cell}
                                                            </td>
                                                        ))}
                                                    </tr>
                                                ))}
                                            </tbody>
                                        </table>
                                    </div>
                                )}
                                {sec.code && (
                                    <div className="docs-code-block">
                                        <div className="docs-code-head">
                                            <span>{sec.code.title ?? sec.code.lang}</span>
                                            <button
                                                type="button"
                                                className="site-code-copy"
                                                onClick={() => handleCopy(`${page.slug}:${sec.id}`, sec.code!.body)}
                                            >
                                                {copiedKey === `${page.slug}:${sec.id}` ? (
                                                    <><Check size={12} /> 복사됨</>
                                                ) : (
                                                    <><Copy size={12} /> 복사</>
                                                )}
                                            </button>
                                        </div>
                                        <pre><code>{sec.code.body}</code></pre>
                                    </div>
                                )}
                                {sec.callout && (
                                    <div className="docs-callout">
                                        <strong>{sec.callout.title}</strong>
                                        <p>{sec.callout.body}</p>
                                    </div>
                                )}
                            </section>
                        ))}
                    </div>

                    {/* Prev / Next Navigation */}
                    <nav className="docs-pager" aria-label="이전 및 다음 문서">
                        {prevPage ? (
                            <button type="button" className="docs-pager-card" onClick={() => goPage(prevPage.slug)}>
                                <span className="docs-pager-label"><ArrowLeft size={12} /> 이전 문서</span>
                                <strong>{prevPage.title}</strong>
                            </button>
                        ) : (
                            <div />
                        )}
                        {nextPage ? (
                            <button type="button" className="docs-pager-card next" onClick={() => goPage(nextPage.slug)}>
                                <span className="docs-pager-label">다음 문서 <ArrowRight size={12} /></span>
                                <strong>{nextPage.title}</strong>
                            </button>
                        ) : (
                            <div />
                        )}
                    </nav>
                </article>

                {/* Right On-This-Page TOC */}
                <aside className="docs-toc" aria-label="이 페이지 목차">
                    <div className="docs-toc-title">이 페이지</div>
                    <ul>
                        {page.sections.map(sec => (
                            <li key={sec.id}>
                                <a href={`#${sec.id}`}>{sec.heading}</a>
                            </li>
                        ))}
                    </ul>
                </aside>
            </div>
        </div>
    );
}
