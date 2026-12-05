import {checkSchema, schemaVersion} from "@barocss/doc-sync";
import type {DocumentSchema} from "@barocss/doc-sync";

/**
 * Native CRDT Real-Time KPI & Analytics Dashboard Schema.
 * Supports grid-positioned KPI cards, bar/line charts, status indicators, and live
 * cross-unit Sheet/Database/Notebook bindings.
 */
export const OFFICE_DASHBOARD_SCHEMA: DocumentSchema = {
    domain: "document",
    root: "office-dashboard",
    marks: ["bold", "italic", "code"],
    nodes: {
        "office-dashboard": {
            shape: "flow",
            children: ["dash-header", "dash-widget"],
            default: "dash-header",
        },
        "dash-header": {
            shape: "text",
            attrs: {
                title: {default: "새 실시간 대시보드"},
                description: {default: "KPI · 차트 · 라이브 시트 연동 실시간 협업 대시보드"},
                refreshSec: {default: 30, min: 0, max: 3600},
            },
        },
        "dash-widget": {
            shape: "atom",
            attrs: {
                widgetId: {default: ""},
                kind: {default: "kpi", values: ["kpi", "bar_chart", "line_chart", "table", "status"]},
                title: {default: "Metric"},
                colSpan: {default: 4, min: 1, max: 12},
                value: {default: ""},
                delta: {default: ""},
                sourceUnitId: {default: ""},
                sourceRef: {default: ""},
                dataJson: {default: "[]"},
                statusTone: {default: "ok", values: ["ok", "warn", "danger", "neutral"]},
            },
        },
    },
};

checkSchema(OFFICE_DASHBOARD_SCHEMA);

export const OFFICE_DASHBOARD_SCHEMA_VERSION = schemaVersion(OFFICE_DASHBOARD_SCHEMA);
