import type {
    DocumentSlice,
    EditOp,
    ModelPath,
    SliceQuery,
    SparseRange,
    SparseRangeEntry,
} from "@barocss/doc-sync";
import type {OfficeUnitMeta} from "@doc-office/schemas";
import {DocUnit, SheetUnit} from "@doc-office/workspace-core";
import type {
    PreviewEditsResult,
    SheetCellPreview,
    UnitRevisionBase,
    Workspace,
} from "@doc-office/workspace-core";
import {AgentPresenceController} from "./presence.js";
import type {AgentProfile} from "./presence.js";
import {ProposalManager} from "./proposal.js";
import type {
    AcceptProposalResult,
    AutonomyMode,
    EditProposal,
    SheetPatchInput,
} from "./proposal.js";

export interface AIAnnotation {
    id: string;
    unitId: string;
    authorActor: string;
    note: string;
    createdAt: string;
    anchorKey?: string | null;
    focusKey?: string | null;
    cell?: {row: number; column: number};
}

export interface AIHarnessOptions {
    workspace: Workspace;
    autonomy?: AutonomyMode;
    proposals?: ProposalManager;
    profile?: Partial<AgentProfile>;
    /** Optional scope guard for scoped_auto mode (allowed top-level block indexes per unit). */
    allowedDocBlocks?: Map<string, Set<number>>;
}

export type UnitSliceResult =
    | {kind: "tree"; base: UnitRevisionBase; slice: DocumentSlice}
    | {kind: "sheet"; base: UnitRevisionBase; entries: SparseRangeEntry[]; rows: number; columns: number};

export type UnitPreviewResult =
    | {kind: "tree"; preview: PreviewEditsResult}
    | {kind: "sheet"; base: UnitRevisionBase; changes: SheetCellPreview[]};

/**
 * Standard 6-tool schema definitions ready for OpenAI / Anthropic / Gemini / MCP registration.
 */
export const AI_TOOL_DEFINITIONS = Object.freeze([
    {
        name: "workspace_list",
        description: "List all documents, sheets, slides, and boards in the workspace.",
        inputSchema: {type: "object", properties: {}, additionalProperties: false},
    },
    {
        name: "unit_read_slice",
        description: "Read a bounded slice of a document/slide (model children) or spreadsheet (cell range).",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                docQuery: {type: "object"},
                sheetRange: {type: "object"},
            },
        },
    },
    {
        name: "unit_preview_edits",
        description: "Preview document edits or sheet cell patches on a detached copy without mutating live state.",
        inputSchema: {
            type: "object",
            required: ["unitId"],
            properties: {
                unitId: {type: "string"},
                docEdits: {type: "array"},
                sheetPatches: {type: "array"},
            },
        },
    },
    {
        name: "unit_propose_edits",
        description: "Create a revision-checked edit proposal for human inline review and approval.",
        inputSchema: {
            type: "object",
            required: ["unitId", "rationale"],
            properties: {
                unitId: {type: "string"},
                rationale: {type: "string"},
                docEdits: {type: "array"},
                sheetPatches: {type: "array"},
            },
        },
    },
    {
        name: "unit_apply_edits",
        description: "Apply edits directly when autonomy allows (scoped_auto or live) and base revision matches.",
        inputSchema: {
            type: "object",
            required: ["unitId", "expectedRevision"],
            properties: {
                unitId: {type: "string"},
                expectedRevision: {type: "number"},
                docEdits: {type: "array"},
                sheetPatches: {type: "array"},
            },
        },
    },
    {
        name: "unit_annotate",
        description: "Attach an anchored AI note or citation to a document range or spreadsheet cell.",
        inputSchema: {
            type: "object",
            required: ["unitId", "note"],
            properties: {
                unitId: {type: "string"},
                note: {type: "string"},
                anchorPath: {type: "array"},
                focusPath: {type: "array"},
                cell: {type: "object"},
            },
        },
    },
] as const);

/**
 * Unified AI Workspace Harness implementing the 6 standard cross-domain tools
 * over any Workspace (local standalone OR multi-actor sync).
 */
export class AIWorkspaceHarness {
    readonly workspace: Workspace;
    readonly proposals: ProposalManager;
    readonly presence: AgentPresenceController;
    autonomy: AutonomyMode;
    private readonly allowedDocBlocks?: Map<string, Set<number>>;
    private readonly notes = new Map<string, AIAnnotation>();

    constructor(options: AIHarnessOptions) {
        this.workspace = options.workspace;
        this.autonomy = options.autonomy ?? "proposal";
        this.proposals = options.proposals ?? new ProposalManager();
        this.presence = new AgentPresenceController(options.profile);
        this.allowedDocBlocks = options.allowedDocBlocks;
    }

    /** Tool 1: workspace_list */
    workspaceList(): OfficeUnitMeta[] {
        return this.workspace.listUnits();
    }

    /** Tool 2: unit_read_slice */
    unitReadSlice(input: {
        unitId: string;
        docQuery?: SliceQuery;
        sheetRange?: SparseRange;
    }): UnitSliceResult {
        const unit = this.workspace.openUnit(input.unitId);
        if (unit instanceof DocUnit) {
            this.presence.report(unit, "reading");
            const base = unit.revisionBase();
            const slice = unit.readSlice(input.docQuery ?? {start: 0, limit: 20});
            return {kind: "tree", base, slice};
        }
        const base = unit.revisionBase();
        const range = input.sheetRange ?? {row: 0, column: 0, rowCount: 50, columnCount: 26, limit: 500};
        const entries = unit.readRange(range);
        return {kind: "sheet", base, entries, rows: unit.rows, columns: unit.columns};
    }

    /** Tool 3: unit_preview_edits */
    unitPreviewEdits(input: {
        unitId: string;
        docEdits?: EditOp[];
        sheetPatches?: SheetPatchInput[];
    }): UnitPreviewResult {
        const unit = this.workspace.openUnit(input.unitId);
        if (unit instanceof DocUnit) {
            if (!input.docEdits?.length) throw new Error("docEdits is required for document/slide units");
            this.presence.report(unit, "thinking");
            return {kind: "tree", preview: unit.previewEdits(input.docEdits)};
        }
        if (!input.sheetPatches?.length) throw new Error("sheetPatches is required for sheet units");
        const preview = unit.previewCellPatches(input.sheetPatches);
        return {kind: "sheet", base: preview.base, changes: preview.changes};
    }

    /** Tool 4: unit_propose_edits */
    unitProposeEdits(input: {
        unitId: string;
        rationale: string;
        docEdits?: EditOp[];
        sheetPatches?: SheetPatchInput[];
    }): EditProposal {
        const unit = this.workspace.openUnit(input.unitId);
        if (unit instanceof DocUnit) {
            if (!input.docEdits?.length) throw new Error("docEdits is required for document/slide units");
            this.presence.report(unit, "thinking");
            const proposal = this.proposals.createDocProposal(unit, input.docEdits, {
                proposerActor: this.workspace.actor,
                rationale: input.rationale,
            });
            this.presence.report(unit, "done");
            return proposal;
        }
        if (!input.sheetPatches?.length) throw new Error("sheetPatches is required for sheet units");
        return this.proposals.createSheetProposal(unit, input.sheetPatches, {
            proposerActor: this.workspace.actor,
            rationale: input.rationale,
        });
    }

    /** Tool 5: unit_apply_edits */
    unitApplyEdits(input: {
        unitId: string;
        expectedRevision: number;
        docEdits?: EditOp[];
        sheetPatches?: SheetPatchInput[];
    }): {applied: true; base: UnitRevisionBase} {
        if (this.autonomy === "proposal") {
            throw new Error("Direct edits are disabled in proposal autonomy mode; call unitProposeEdits instead");
        }
        const unit = this.workspace.openUnit(input.unitId);
        const currentBase = unit.revisionBase();
        if (currentBase.revision !== input.expectedRevision) {
            throw new Error(
                `Stale revision for ${input.unitId}: expected ${input.expectedRevision}, actual ${currentBase.revision}`,
            );
        }

        if (unit instanceof DocUnit) {
            if (!input.docEdits?.length) throw new Error("docEdits is required for document/slide units");
            if (this.autonomy === "scoped_auto") {
                const allowed = this.allowedDocBlocks?.get(unit.id);
                if (!allowed) throw new Error(`No allowed block scope configured for ${unit.id}`);
                for (const edit of input.docEdits) {
                    const topIndex = edit.at[0] ?? -1;
                    if (!allowed.has(topIndex)) {
                        throw new Error(`Edit targets block ${topIndex} outside allowed scope`);
                    }
                }
            }
            this.presence.report(unit, "editing");
            unit.edit(input.docEdits);
            this.presence.report(unit, "done");
            return {applied: true, base: unit.revisionBase()};
        }

        if (!input.sheetPatches?.length) throw new Error("sheetPatches is required for sheet units");
        for (const item of input.sheetPatches) {
            unit.setCell(item.row, item.column, item.patch);
        }
        return {applied: true, base: unit.revisionBase()};
    }

    /** Tool 6: unit_annotate */
    unitAnnotate(input: {
        unitId: string;
        note: string;
        anchorPath?: ModelPath;
        focusPath?: ModelPath;
        cell?: {row: number; column: number};
    }): AIAnnotation {
        const unit = this.workspace.openUnit(input.unitId);
        const id = `note-${crypto.randomUUID().slice(0, 12)}`;
        if (unit instanceof SheetUnit) {
            if (!input.cell) throw new Error("cell coordinates are required to annotate a sheet");
            unit.setCell(input.cell.row, input.cell.column, {note: input.note});
            const annotation: AIAnnotation = {
                id,
                unitId: unit.id,
                authorActor: this.workspace.actor,
                note: input.note,
                createdAt: new Date().toISOString(),
                cell: {...input.cell},
            };
            this.notes.set(id, annotation);
            return annotation;
        }

        const anchorKey = input.anchorPath ? unit.client.captureAnchor(input.anchorPath) : null;
        const focusKey = input.focusPath ? unit.client.captureAnchor(input.focusPath) : anchorKey;
        const annotation: AIAnnotation = {
            id,
            unitId: unit.id,
            authorActor: this.workspace.actor,
            note: input.note,
            createdAt: new Date().toISOString(),
            anchorKey,
            focusKey,
        };
        this.notes.set(id, annotation);
        return annotation;
    }

    resolveAnnotationLocation(annotationId: string): {anchor: ModelPath | null; focus: ModelPath | null} | null {
        const record = this.notes.get(annotationId);
        if (!record) return null;
        const unit = this.workspace.openUnit(record.unitId);
        if (!(unit instanceof DocUnit)) return null;
        return {
            anchor: record.anchorKey ? unit.client.locateAnchor(record.anchorKey) : null,
            focus: record.focusKey ? unit.client.locateAnchor(record.focusKey) : null,
        };
    }

    acceptProposal(
        proposalId: string,
        decidedBy: string,
        ownerWorkspace?: Workspace,
    ): AcceptProposalResult {
        return this.proposals.accept(proposalId, ownerWorkspace ?? this.workspace, {
            decidedBy,
            executorWorkspace: this.workspace,
        });
    }
}
