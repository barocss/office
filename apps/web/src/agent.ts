import {AIWorkspaceHarness} from "@barocss/office-ai-harness";
import type {EditProposal} from "@barocss/office-ai-harness";
import {extractNodeText} from "@barocss/office-doc";

export interface AgentTraceEntry {
    id: string;
    timestamp: string;
    tool: string;
    summary: string;
    proposalId?: string;
}

export interface RunMissionResult {
    reply: string;
    traces: AgentTraceEntry[];
    proposal?: EditProposal;
}

function nowTime(): string {
    return new Date().toLocaleTimeString("ko-KR", {hour12: false});
}

function trace(tool: string, summary: string, proposalId?: string): AgentTraceEntry {
    return {id: crypto.randomUUID().slice(0, 8), timestamp: nowTime(), tool, summary, proposalId};
}

/**
 * Deterministic AI Co-Author runner operating strictly through AIWorkspaceHarness's 6 standard tools.
 * Works out-of-the-box with zero API key; respects autonomy mode ("proposal" vs "live").
 */
export async function runLocalAIMission(
    harness: AIWorkspaceHarness,
    activeUnitId: string,
    prompt: string,
): Promise<RunMissionResult> {
    const traces: AgentTraceEntry[] = [];
    const units = harness.workspaceList();
    traces.push(trace("workspace_list", `워크스페이스 유닛 ${units.length}개 스캔 완료`));

    const activeMeta = units.find(u => u.id === activeUnitId);
    if (!activeMeta) {
        return {reply: "활성화된 문서/시트를 찾지 못했습니다.", traces};
    }

    const lower = prompt.toLowerCase();

    // 1. Cross-Domain Mission: Read Sheet metrics -> Propose/Apply summary into active Doc!
    if (
        (lower.includes("시트") || lower.includes("매출") || lower.includes("sheet") || lower.includes("cross")) &&
        activeMeta.kind === "doc"
    ) {
        const sheetMeta = units.find(u => u.kind === "sheet");
        if (!sheetMeta) {
            return {reply: "분석할 스프레드시트 유닛이 없습니다. 좌측에서 시트를 먼저 만들어주세요.", traces};
        }

        const sheetSlice = harness.unitReadSlice({unitId: sheetMeta.id});
        if (sheetSlice.kind !== "sheet") {
            return {reply: "시트 읽기에 실패했습니다.", traces};
        }
        traces.push(trace("unit_read_slice", `${sheetMeta.title} 셀 ${sheetSlice.entries.length}개 읽음`));

        // Sum numeric values in column 1 (B열)
        let total = 0;
        let count = 0;
        const details: string[] = [];
        const byRow = new Map<number, {label?: string; val?: number}>();
        for (const entry of sheetSlice.entries) {
            const rowObj = byRow.get(entry.row) ?? {};
            if (entry.column === 0 && typeof entry.cell.value === "string") rowObj.label = entry.cell.value;
            if (entry.column === 1 && typeof entry.cell.value === "number") rowObj.val = entry.cell.value;
            byRow.set(entry.row, rowObj);
        }
        for (const [r, item] of [...byRow.entries()].sort((a, b) => a[0] - b[0])) {
            if (r === 0 || item.val === undefined) continue;
            total += item.val;
            count += 1;
            details.push(`${item.label ?? `항목 ${r}`}: ${item.val.toLocaleString("ko-KR")}`);
        }

        const docSlice = harness.unitReadSlice({unitId: activeUnitId});
        if (docSlice.kind !== "tree") return {reply: "문서 읽기에 실패했습니다.", traces};
        traces.push(trace("unit_read_slice", `${activeMeta.title} 블록 ${docSlice.slice.total}개 읽음 (rev ${docSlice.base.revision})`));

        const lastIdx = Math.max(0, docSlice.slice.children.length - 1);
        const lastLen = docSlice.slice.children[lastIdx]
            ? extractNodeText(docSlice.slice.children[lastIdx].node).length
            : 0;
        const summaryText = count > 0
            ? `[AI 시트 분석 요약] ${sheetMeta.title} 기준 ${count}개 항목 합계는 ${total.toLocaleString("ko-KR")}입니다 (${details.join(", ")}).`
            : `[AI 시트 분석] ${sheetMeta.title}에 숫자 데이터가 아직 없습니다.`;

        const docEdits = [
            {op: "split" as const, at: [lastIdx, lastLen]},
            {op: "insert" as const, at: [lastIdx + 1, 0], content: summaryText},
        ];

        if (harness.autonomy === "live") {
            const res = harness.unitApplyEdits({
                unitId: activeUnitId,
                expectedRevision: docSlice.base.revision,
                docEdits,
            });
            traces.push(trace("unit_apply_edits", `Live 모드로 문서에 직접 반영 완료 (rev ${res.base.revision})`));
            return {reply: `시트(${sheetMeta.title}) 데이터를 분석해 문서에 바로 반영했습니다.`, traces};
        }

        const proposal = harness.unitProposeEdits({
            unitId: activeUnitId,
            rationale: `${sheetMeta.title} 시트 데이터를 집계해 문서 하단에 분석 요약 문단을 제안합니다.`,
            docEdits,
        });
        traces.push(trace("unit_propose_edits", `Proposal ${proposal.id} 생성 (승인 대기)`, proposal.id));
        return {
            reply: `시트 분석 결과를 인라인 Proposal(${proposal.id})로 생성했습니다. 상단 Diff 배너에서 검토 후 승인해 주세요.`,
            traces,
            proposal,
        };
    }

    // 2. Sheet KPI / Note Mission
    if (activeMeta.kind === "sheet") {
        const sheetSlice = harness.unitReadSlice({unitId: activeUnitId});
        if (sheetSlice.kind !== "sheet") return {reply: "시트 읽기 실패", traces};
        traces.push(trace("unit_read_slice", `${activeMeta.title} 범위 스캔 (rev ${sheetSlice.base.revision})`));

        let maxRow = 0;
        let sum = 0;
        for (const e of sheetSlice.entries) {
            if (e.row > maxRow) maxRow = e.row;
            if (e.row > 0 && e.column === 1 && typeof e.cell.value === "number") sum += e.cell.value;
        }
        const targetRow = maxRow + 1;
        const patches = [
            {row: targetRow, column: 0, patch: {value: "AI 합계 (Total)", bold: true, fill: "#eef2ff"}},
            {row: targetRow, column: 1, patch: {value: sum, bold: true, fill: "#eef2ff", note: `AI 검증 합계 (${nowTime()})`}},
        ];

        if (harness.autonomy === "live") {
            harness.unitApplyEdits({
                unitId: activeUnitId,
                expectedRevision: sheetSlice.base.revision,
                sheetPatches: patches,
            });
            traces.push(trace("unit_apply_edits", `행 ${targetRow + 1}에 합계 셀 직접 반영`));
            return {reply: `${targetRow + 1}행에 AI 합계(${sum.toLocaleString("ko-KR")})를 바로 반영했습니다.`, traces};
        }

        const proposal = harness.unitProposeEdits({
            unitId: activeUnitId,
            rationale: `B열 숫자 항목의 합계 행(Row ${targetRow + 1}) 추가를 제안합니다.`,
            sheetPatches: patches,
        });
        traces.push(trace("unit_propose_edits", `시트 Proposal ${proposal.id} 생성`, proposal.id));
        return {reply: `합계 행 추가 제안을 생성했습니다. 시트 상단에서 승인해 주세요.`, traces, proposal};
    }

    // 3. Doc Polish / Refine first paragraph OR append AI insight
    const docSlice = harness.unitReadSlice({unitId: activeUnitId});
    if (docSlice.kind !== "tree") return {reply: "문서 읽기 실패", traces};
    traces.push(trace("unit_read_slice", `${activeMeta.title} 블록 ${docSlice.slice.total}개 읽음 (rev ${docSlice.base.revision})`));

    const isPolish = lower.includes("다듬") || lower.includes("polish") || lower.includes("수정");
    const firstBlockText = docSlice.slice.children[0] ? extractNodeText(docSlice.slice.children[0].node) : "";
    const lastIdx = Math.max(0, docSlice.slice.children.length - 1);
    const lastLen = docSlice.slice.children[lastIdx]
        ? extractNodeText(docSlice.slice.children[lastIdx].node).length
        : 0;

    const docEdits = isPolish && firstBlockText.length > 0
        ? [{op: "insert" as const, at: [0, firstBlockText.length], content: " — AI 협업 검증 완료"}]
        : [
            {op: "split" as const, at: [lastIdx, lastLen]},
            {
                op: "insert" as const,
                at: [lastIdx + 1, 0],
                content: lower.includes("요약") || lower.includes("summary")
                    ? `[AI 요약] 총 ${docSlice.slice.total}개 블록을 검토했으며, 핵심 실행 항목과 협업 검토 기준이 정리되어 있습니다.`
                    : `[AI 제안] "${prompt}" 요청을 반영한 초안 문단입니다. 검토 후 승인하거나 바로 수정해 보세요.`,
            },
        ];

    const rationale = isPolish
        ? "첫 문단의 표현을 명확히 보강하는 인라인 수정을 제안합니다."
        : `"${prompt}" 요청에 따라 새 문단을 추가합니다.`;

    if (harness.autonomy === "live") {
        const res = harness.unitApplyEdits({
            unitId: activeUnitId,
            expectedRevision: docSlice.base.revision,
            docEdits,
        });
        traces.push(trace("unit_apply_edits", `Live 모드로 문서에 직접 적용 (rev ${res.base.revision})`));
        return {reply: `Live Co-Author 모드로 문서에 바로 작성했습니다. (AI 전용 Undo 스택에 기록됨)`, traces};
    }

    const proposal = harness.unitProposeEdits({
        unitId: activeUnitId,
        rationale,
        docEdits,
    });
    traces.push(trace("unit_propose_edits", `문서 Proposal ${proposal.id} 생성 (rev ${docSlice.base.revision} 기준)`, proposal.id));
    return {
        reply: `인라인 검토용 Proposal(${proposal.id})을 생성했습니다. 문서 상단의 Diff를 확인하고 승인해 주세요.`,
        traces,
        proposal,
    };
}
