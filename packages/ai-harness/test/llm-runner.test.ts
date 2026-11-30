import assert from "node:assert/strict";
import test from "node:test";
import {AIWorkspaceHarness, runLLMToolLoop} from "@barocss/office-ai-harness";
import type {LLMTransport} from "@barocss/office-ai-harness";
import {DocUnit, Workspace} from "@barocss/office-core";

test("runLLMToolLoop executes multi-turn tool calls (list -> read -> propose) and stops cleanly", async () => {
    const ws = new Workspace({actor: "llm-test-actor"});
    const doc = ws.createUnit({id: "doc-llm", kind: "doc", title: "AI Spec"}) as DocUnit;
    doc.edit([{op: "insert", at: [0, 0], content: "Initial specification"}]);

    const harness = new AIWorkspaceHarness({workspace: ws, autonomy: "proposal"});

    let turn = 0;
    const mockTransport: LLMTransport = async messages => {
        turn += 1;
        if (turn === 1) {
            return {
                text: "",
                toolCalls: [
                    {id: "call-1", name: "workspace_list", arguments: {}},
                    {id: "call-2", name: "unit_read_slice", arguments: {unitId: "doc-llm"}},
                ],
            };
        }
        if (turn === 2) {
            assert(messages.some(m => m.role === "tool" && m.content.includes("Initial specification")));
            return {
                text: "",
                toolCalls: [
                    {
                        id: "call-3",
                        name: "unit_propose_edits",
                        arguments: {
                            unitId: "doc-llm",
                            rationale: "Add v2 milestone",
                            docEdits: [{op: "insert", at: [0, 21], content: " — v2 Ready"}],
                        },
                    },
                ],
            };
        }
        return {
            text: "Proposal을 생성했습니다. 승인해 주세요.",
            toolCalls: [],
        };
    };

    const result = await runLLMToolLoop({
        harness,
        activeUnitId: "doc-llm",
        prompt: "v2 준비 문구를 제안해줘",
        config: {provider: "openai", apiKey: "mock", model: "gpt-4o-mini"},
        transport: mockTransport,
    });

    assert.equal(result.steps, 3);
    assert.equal(result.traces.length, 3);
    assert.equal(result.proposals.length, 1);
    assert.equal(result.proposals[0].status, "pending");
    assert.equal(result.reply, "Proposal을 생성했습니다. 승인해 주세요.");

    // Approve the LLM-generated proposal and confirm CRDT update
    const accepted = harness.acceptProposal(result.proposals[0].id, "owner");
    assert.equal(accepted.status, "applied");
    const run = doc.readModel().children?.[0]?.runs?.[0];
    assert(run && "text" in run);
    assert.equal(run.text, "Initial specification — v2 Ready");

    ws.dispose();
});
