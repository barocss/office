import {useEffect, useMemo, useState} from "react";
import {Check, Copy, Download, Eye, X} from "lucide-react";
import type {Workspace} from "@barocss/office-core";
import {createOffice} from "@barocss/office-sdk";

export interface NonDocStageActionsProps {
    workspace: Workspace;
    unitId: string;
    exportLabel?: string;
    exportFilename?: string;
    exportMime?: string;
    getExportText?: () => string;
}

function triggerDownload(filename: string, content: string, mime: string) {
    const blob = new Blob([content], {type: mime});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
}

export function NonDocStageActions({
    workspace,
    unitId,
    exportLabel,
    exportFilename,
    exportMime = "text/plain;charset=utf-8",
    getExportText,
}: NonDocStageActionsProps) {
    const [previewOpen, setPreviewOpen] = useState(false);
    const [copiedExport, setCopiedExport] = useState(false);
    const [copiedSvg, setCopiedSvg] = useState(false);

    useEffect(() => {
        if (!previewOpen) return;
        const onKey = (e: KeyboardEvent) => {
            if (e.key === "Escape") setPreviewOpen(false);
        };
        window.addEventListener("keydown", onKey);
        return () => window.removeEventListener("keydown", onKey);
    }, [previewOpen]);

    const previewSvg = useMemo(() => {
        if (!previewOpen) return "";
        try {
            return createOffice(workspace).renderPreview(unitId, {showLintOverlay: false}).svg;
        } catch {
            return "";
        }
    }, [workspace, unitId, previewOpen]);

    const handleCopyExport = () => {
        if (!getExportText) return;
        const text = getExportText();
        navigator.clipboard?.writeText(text).catch(() => {});
        setCopiedExport(true);
        setTimeout(() => setCopiedExport(false), 1600);
    };

    const handleDownloadExport = () => {
        if (!getExportText || !exportFilename) return;
        triggerDownload(exportFilename, getExportText(), exportMime);
    };

    const handleCopySvg = () => {
        if (!previewSvg) return;
        navigator.clipboard?.writeText(previewSvg).catch(() => {});
        setCopiedSvg(true);
        setTimeout(() => setCopiedSvg(false), 1600);
    };

    const handleDownloadSvg = () => {
        if (!previewSvg) return;
        triggerDownload(`${unitId}.svg`, previewSvg, "image/svg+xml;charset=utf-8");
    };

    const btnStyle = {
        display: "inline-flex",
        alignItems: "center",
        gap: 5,
        padding: "4px 9px",
        borderRadius: 6,
        border: "1px solid var(--ds-border)",
        background: "var(--ds-bg-canvas)",
        color: "var(--ds-text)",
        fontSize: 12,
        fontWeight: 500,
        cursor: "pointer",
    } as const;

    return (
        <>
            <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                {getExportText && exportLabel && (
                    <>
                        <button
                            type="button"
                            data-testid="nondoc-export-copy-btn"
                            style={btnStyle}
                            onClick={handleCopyExport}
                            title={`Copy ${exportLabel}`}
                        >
                            {copiedExport ? <Check size={12} /> : <Copy size={12} />}
                            {copiedExport ? "Copied" : `Copy ${exportLabel}`}
                        </button>
                        {exportFilename && (
                            <button
                                type="button"
                                data-testid="nondoc-export-download-btn"
                                style={btnStyle}
                                onClick={handleDownloadExport}
                                title={`Download ${exportFilename}`}
                            >
                                <Download size={12} />
                                {exportLabel}
                            </button>
                        )}
                    </>
                )}
                <button
                    type="button"
                    data-testid="nondoc-svg-preview-btn"
                    style={btnStyle}
                    onClick={() => setPreviewOpen(true)}
                    title="Open Headless SVG Preview"
                >
                    <Eye size={12} />
                    SVG Preview
                </button>
            </div>

            {previewOpen && (
                <div
                    style={{
                        position: "fixed",
                        inset: 0,
                        zIndex: 9600,
                        background: "rgba(9, 9, 11, 0.52)",
                        backdropFilter: "blur(2px)",
                        display: "flex",
                        alignItems: "center",
                        justifyContent: "center",
                        padding: 24,
                    }}
                    onClick={() => setPreviewOpen(false)}
                >
                    <div
                        role="dialog"
                        aria-modal="true"
                        aria-label="Headless SVG Preview"
                        data-testid="nondoc-svg-preview-modal"
                        onClick={e => e.stopPropagation()}
                        style={{
                            width: "100%",
                            maxWidth: 920,
                            maxHeight: "calc(100vh - 48px)",
                            background: "var(--ds-bg-surface)",
                            border: "1px solid var(--ds-border)",
                            borderRadius: 12,
                            boxShadow: "0 20px 50px rgba(0, 0, 0, 0.25)",
                            display: "flex",
                            flexDirection: "column",
                            overflow: "hidden",
                        }}
                    >
                        <div
                            style={{
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "space-between",
                                padding: "12px 16px",
                                borderBottom: "1px solid var(--ds-border)",
                                gap: 10,
                            }}
                        >
                            <div style={{display: "flex", alignItems: "center", gap: 8}}>
                                <Eye size={15} />
                                <strong style={{fontSize: 13.5}}>Headless SVG Preview</strong>
                                <span style={{fontSize: 11.5, color: "var(--ds-text-muted)", fontFamily: "monospace"}}>
                                    {unitId}.svg
                                </span>
                            </div>
                            <div style={{display: "inline-flex", alignItems: "center", gap: 6}}>
                                <button
                                    type="button"
                                    data-testid="nondoc-svg-copy-btn"
                                    style={btnStyle}
                                    onClick={handleCopySvg}
                                >
                                    {copiedSvg ? <Check size={12} /> : <Copy size={12} />}
                                    {copiedSvg ? "Copied SVG" : "Copy SVG"}
                                </button>
                                <button
                                    type="button"
                                    data-testid="nondoc-svg-download-btn"
                                    style={{
                                        ...btnStyle,
                                        background: "var(--ds-primary, #09090b)",
                                        color: "var(--ds-primary-fg, #ffffff)",
                                        border: "1px solid var(--ds-primary, #09090b)",
                                    }}
                                    onClick={handleDownloadSvg}
                                >
                                    <Download size={12} />
                                    Download .svg
                                </button>
                                <button
                                    type="button"
                                    aria-label="Close SVG Preview"
                                    style={btnStyle}
                                    onClick={() => setPreviewOpen(false)}
                                >
                                    <X size={13} />
                                </button>
                            </div>
                        </div>

                        <div
                            style={{
                                flex: 1,
                                overflow: "auto",
                                padding: 20,
                                background: "#f8fafc",
                                display: "flex",
                                alignItems: "center",
                                justifyContent: "center",
                            }}
                        >
                            {previewSvg ? (
                                <img
                                    src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(previewSvg)}`}
                                    alt={`${unitId} headless SVG preview`}
                                    style={{
                                        maxWidth: "100%",
                                        height: "auto",
                                        borderRadius: 8,
                                        boxShadow: "0 2px 12px rgba(0,0,0,0.08)",
                                        background: "#ffffff",
                                    }}
                                />
                            ) : (
                                <span style={{fontSize: 13, color: "var(--ds-text-muted)"}}>
                                    Unable to render SVG preview for this unit.
                                </span>
                            )}
                        </div>
                    </div>
                </div>
            )}
        </>
    );
}
