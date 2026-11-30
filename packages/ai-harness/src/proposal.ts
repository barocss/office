import type {EditOp, NodeJSON, SparseCellPatch} from "@barocss/doc-sync";
import {DocUnit, SheetUnit} from "@doc-office/workspace-core";
import type {
    SheetCellPreview,
    UnitRevisionBase,
    Workspace,
} from "@doc-office/workspace-core";

export type AutonomyMode = "proposal" | "scoped_auto" | "live";
export type ProposalStatus = "pending" | "applied" | "rejected" | "stale";

export interface SheetPatchInput {
    row: number;
    column: number;
    patch: SparseCellPatch;
}

export interface EditProposal {
    readonly id: string;
    readonly unitId: string;
    readonly unitKind: UnitRevisionBase["kind"];
    readonly proposerActor: string;
    readonly rationale: string;
    readonly createdAt: string;
    readonly base: UnitRevisionBase;
    readonly docEdits?: readonly EditOp[];
    readonly sheetPatches?: readonly SheetPatchInput[];
    readonly preview:
        | {kind: "tree"; before: NodeJSON; after: NodeJSON}
        | {kind: "sheet"; changes: readonly SheetCellPreview[]};
    status: ProposalStatus;
    decidedBy?: string;
    decidedAt?: string;
    rejectionReason?: string;
}

export type AcceptProposalResult =
    | {status: "applied"; proposal: EditProposal}
    | {status: "stale"; proposal: EditProposal; currentBase: UnitRevisionBase};

function baseMatches(expected: UnitRevisionBase, actual: UnitRevisionBase): boolean {
    return (
        expected.unitId === actual.unitId &&
        expected.kind === actual.kind &&
        expected.schemaVersion === actual.schemaVersion &&
        expected.generation === actual.generation &&
        expected.revision === actual.revision
    );
}

/**
 * Manages AI-generated proposals with strict base-revision verification.
 * Guarantees stale proposals never silently overwrite concurrent human edits.
 */
export class ProposalManager {
    private readonly records = new Map<string, EditProposal>();

    createDocProposal(
        unit: DocUnit,
        edits: EditOp[],
        meta: {proposerActor: string; rationale: string},
    ): EditProposal {
        const preview = unit.previewEdits(edits);
        const proposal: EditProposal = {
            id: `prop-${crypto.randomUUID().slice(0, 12)}`,
            unitId: unit.id,
            unitKind: unit.kind,
            proposerActor: meta.proposerActor,
            rationale: meta.rationale,
            createdAt: new Date().toISOString(),
            base: preview.base,
            docEdits: structuredClone(edits),
            preview: {kind: "tree", before: preview.before, after: preview.after},
            status: "pending",
        };
        this.records.set(proposal.id, proposal);
        return proposal;
    }

    createSheetProposal(
        unit: SheetUnit,
        patches: SheetPatchInput[],
        meta: {proposerActor: string; rationale: string},
    ): EditProposal {
        const preview = unit.previewCellPatches(patches);
        const proposal: EditProposal = {
            id: `prop-${crypto.randomUUID().slice(0, 12)}`,
            unitId: unit.id,
            unitKind: "sheet",
            proposerActor: meta.proposerActor,
            rationale: meta.rationale,
            createdAt: new Date().toISOString(),
            base: preview.base,
            sheetPatches: structuredClone(patches),
            preview: {kind: "sheet", changes: preview.changes},
            status: "pending",
        };
        this.records.set(proposal.id, proposal);
        return proposal;
    }

    get(id: string): EditProposal | undefined {
        return this.records.get(id);
    }

    list(filter?: {unitId?: string; status?: ProposalStatus}): EditProposal[] {
        return [...this.records.values()].filter(p => {
            if (filter?.unitId && p.unitId !== filter.unitId) return false;
            if (filter?.status && p.status !== filter.status) return false;
            return true;
        });
    }

    /**
     * Explicit owner acceptance. Checks revision base atomically before applying.
     * Passing `executorWorkspace` (the AI agent's workspace in sync mode) keeps AI edits
     * inside the AI actor's own CRDT History stack.
     */
    accept(
        proposalId: string,
        workspace: Workspace,
        options: {decidedBy: string; executorWorkspace?: Workspace},
    ): AcceptProposalResult {
        const proposal = this.records.get(proposalId);
        if (!proposal) throw new Error(`Unknown proposal: ${proposalId}`);
        if (proposal.status !== "pending") {
            throw new Error(`Proposal ${proposalId} is already ${proposal.status}`);
        }

        const targetWorkspace = options.executorWorkspace ?? workspace;
        const unit = targetWorkspace.openUnit(proposal.unitId);
        const currentBase = unit.revisionBase();

        if (!baseMatches(proposal.base, currentBase)) {
            proposal.status = "stale";
            proposal.decidedBy = options.decidedBy;
            proposal.decidedAt = new Date().toISOString();
            return {status: "stale", proposal, currentBase};
        }

        if (proposal.docEdits && unit instanceof DocUnit) {
            unit.edit(structuredClone([...proposal.docEdits]));
        } else if (proposal.sheetPatches && unit instanceof SheetUnit) {
            for (const item of proposal.sheetPatches) {
                unit.setCell(item.row, item.column, structuredClone(item.patch));
            }
        } else {
            throw new Error(`Proposal ${proposalId} does not match unit kind ${unit.kind}`);
        }

        proposal.status = "applied";
        proposal.decidedBy = options.decidedBy;
        proposal.decidedAt = new Date().toISOString();
        return {status: "applied", proposal};
    }

    reject(proposalId: string, options: {decidedBy: string; reason?: string}): EditProposal {
        const proposal = this.records.get(proposalId);
        if (!proposal) throw new Error(`Unknown proposal: ${proposalId}`);
        if (proposal.status !== "pending") {
            throw new Error(`Proposal ${proposalId} is already ${proposal.status}`);
        }
        proposal.status = "rejected";
        proposal.decidedBy = options.decidedBy;
        proposal.decidedAt = new Date().toISOString();
        proposal.rejectionReason = options.reason;
        return proposal;
    }
}
