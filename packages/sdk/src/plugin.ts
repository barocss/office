import type {DocUnit, SheetUnit} from "@barocss/office-core";
import type {OfficeUnitKind} from "@barocss/office-schemas";
import type {CustomFormulaFn} from "@barocss/office-sheet";
import type {OfficeSDK} from "./facade.js";
import type {LintIssue} from "./lint.js";

export interface OfficePluginLintContext {
    unit: DocUnit | SheetUnit;
    unitId: string;
    kind: OfficeUnitKind;
    office: OfficeSDK;
}

export type OfficePluginLintRule = (context: OfficePluginLintContext) => LintIssue[];

export interface OfficePluginTool {
    name: string;
    description: string;
    inputSchema: Record<string, unknown>;
    execute: (args: Record<string, unknown>, office: OfficeSDK) => unknown | Promise<unknown>;
}

/**
 * Univer-style Extension / Plugin descriptor for BaroCSS OfficeSDK.
 * Lets teams and AI agents extend formulas, lint rules, custom MCP/agent tools,
 * and workspace lifecycle hooks via `office.use(plugin)`.
 */
export interface OfficePlugin {
    name: string;
    version?: string;
    description?: string;
    /** Lifecycle hook invoked immediately when registered with `office.use(plugin)`. */
    setup?: (office: OfficeSDK) => void;
    /** Custom spreadsheet formula functions (e.g. `{ MARGIN: ([rev, cost]) => ... }`). */
    formulas?: Record<string, CustomFormulaFn>;
    /** Additional lint rules evaluated during `office.lintUnit()` / `office.lintAll()`. */
    lintRules?: OfficePluginLintRule[];
    /** Custom domain tools exposed via `office.listPluginTools()` & `office.invokePluginTool()`. */
    tools?: OfficePluginTool[];
}

export interface OfficePluginSummary {
    name: string;
    version: string;
    description: string;
    formulaCount: number;
    lintRuleCount: number;
    toolCount: number;
}

export interface OfficePluginToolDescriptor {
    name: string;
    description: string;
    inputSchema: Record<string, unknown>;
    plugin: string;
}
