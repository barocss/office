import type {EditOp, ModelPath, SliceQuery, SparseRange} from "@barocss/doc-sync";
import {AI_TOOL_DEFINITIONS, AIWorkspaceHarness} from "./harness.js";
import type {EditProposal, SheetPatchInput} from "./proposal.js";

export type LLMProvider = "openai" | "gemini" | "anthropic";

export interface LLMConfig {
    provider: LLMProvider;
    apiKey: string;
    model: string;
    baseUrl?: string;
    maxSteps?: number;
}

export const DEFAULT_LLM_MODELS: Record<LLMProvider, {model: string; baseUrl: string}> = {
    openai: {model: "gpt-4o-mini", baseUrl: "https://api.openai.com/v1"},
    gemini: {model: "gemini-2.5-flash", baseUrl: "https://generativelanguage.googleapis.com/v1beta"},
    anthropic: {model: "claude-3-5-sonnet-latest", baseUrl: "https://api.anthropic.com/v1"},
};

export interface LLMToolCall {
    id: string;
    name: string;
    arguments: Record<string, unknown>;
}

export interface LLMTurnResponse {
    text: string;
    toolCalls: LLMToolCall[];
}

export interface LLMMessage {
    role: "system" | "user" | "assistant" | "tool";
    content: string;
    toolCalls?: LLMToolCall[];
    toolCallId?: string;
    toolName?: string;
}

export type LLMTransport = (
    messages: readonly LLMMessage[],
    config: LLMConfig,
) => Promise<LLMTurnResponse>;

export interface ToolDispatchResult {
    ok: boolean;
    output: unknown;
    proposal?: EditProposal;
}

export interface LLMRunTrace {
    tool: string;
    summary: string;
    proposalId?: string;
}

export interface LLMRunResult {
    reply: string;
    steps: number;
    traces: LLMRunTrace[];
    proposals: EditProposal[];
}

const SYSTEM_PROMPT = `You are Mori, an AI-First collaborative workspace co-author operating on a CRDT office suite (Docs, Sheets, Slides).
Always inspect units first with workspace_list and unit_read_slice before editing.
In "proposal" autonomy mode, use unit_propose_edits with clear rationale so the human owner can review an inline diff.
In "live" autonomy mode, you may use unit_apply_edits with the exact expectedRevision returned by unit_read_slice.
EditOp format for docEdits:
- {"op":"insert","at":[blockIndex,offset],"content":"text"}
- {"op":"delete","at":[blockIndex,offset],"count":N}
- {"op":"split","at":[blockIndex,offset]}
- {"op":"update","at":[blockIndex],"attrs":{"type":"heading2"}}
- {"op":"update","at":[blockIndex,offset],"length":N,"attrs":{"bold":true}}
SheetPatchInput format for sheetPatches:
- {"row":0,"column":1,"patch":{"value":123,"formula":"=SUM(B2:B4)","bold":true,"note":"..."}}
Respond concisely in the user's language.`;

/**
 * Safely dispatches any of the 6 standard AI_TOOL_DEFINITIONS against an AIWorkspaceHarness.
 */
export function dispatchHarnessTool(
    harness: AIWorkspaceHarness,
    name: string,
    rawArgs: Record<string, unknown> = {},
): ToolDispatchResult {
    try {
        switch (name) {
            case "workspace_list":
                return {ok: true, output: harness.workspaceList()};

            case "unit_read_slice": {
                const unitId = String(rawArgs.unitId ?? "");
                if (!unitId) throw new Error("unitId is required");
                const output = harness.unitReadSlice({
                    unitId,
                    docQuery: rawArgs.docQuery as SliceQuery | undefined,
                    sheetRange: rawArgs.sheetRange as SparseRange | undefined,
                });
                return {ok: true, output};
            }

            case "unit_preview_edits": {
                const unitId = String(rawArgs.unitId ?? "");
                if (!unitId) throw new Error("unitId is required");
                const output = harness.unitPreviewEdits({
                    unitId,
                    docEdits: rawArgs.docEdits as EditOp[] | undefined,
                    sheetPatches: rawArgs.sheetPatches as SheetPatchInput[] | undefined,
                });
                return {ok: true, output};
            }

            case "unit_propose_edits": {
                const unitId = String(rawArgs.unitId ?? "");
                const rationale = String(rawArgs.rationale ?? "AI suggested edit");
                if (!unitId) throw new Error("unitId is required");
                const proposal = harness.unitProposeEdits({
                    unitId,
                    rationale,
                    docEdits: rawArgs.docEdits as EditOp[] | undefined,
                    sheetPatches: rawArgs.sheetPatches as SheetPatchInput[] | undefined,
                });
                return {
                    ok: true,
                    output: {
                        proposalId: proposal.id,
                        status: proposal.status,
                        base: proposal.base,
                        rationale: proposal.rationale,
                    },
                    proposal,
                };
            }

            case "unit_apply_edits": {
                const unitId = String(rawArgs.unitId ?? "");
                const expectedRevision = Number(rawArgs.expectedRevision);
                if (!unitId || !Number.isFinite(expectedRevision)) {
                    throw new Error("unitId and numeric expectedRevision are required");
                }
                const output = harness.unitApplyEdits({
                    unitId,
                    expectedRevision,
                    docEdits: rawArgs.docEdits as EditOp[] | undefined,
                    sheetPatches: rawArgs.sheetPatches as SheetPatchInput[] | undefined,
                });
                return {ok: true, output};
            }

            case "unit_annotate": {
                const unitId = String(rawArgs.unitId ?? "");
                const note = String(rawArgs.note ?? "");
                if (!unitId || !note) throw new Error("unitId and note are required");
                const output = harness.unitAnnotate({
                    unitId,
                    note,
                    anchorPath: rawArgs.anchorPath as ModelPath | undefined,
                    focusPath: rawArgs.focusPath as ModelPath | undefined,
                    cell: rawArgs.cell as {row: number; column: number} | undefined,
                });
                return {ok: true, output};
            }

            default:
                return {ok: false, output: {error: `Unknown tool: ${name}`}};
        }
    } catch (error) {
        return {
            ok: false,
            output: {error: error instanceof Error ? error.message : String(error)},
        };
    }
}

async function callOpenAI(messages: readonly LLMMessage[], config: LLMConfig): Promise<LLMTurnResponse> {
    const base = (config.baseUrl || DEFAULT_LLM_MODELS.openai.baseUrl).replace(/\/$/, "");
    const payload = {
        model: config.model || DEFAULT_LLM_MODELS.openai.model,
        messages: messages.map(m => {
            if (m.role === "assistant" && m.toolCalls?.length) {
                return {
                    role: "assistant",
                    content: m.content || null,
                    tool_calls: m.toolCalls.map(tc => ({
                        id: tc.id,
                        type: "function",
                        function: {name: tc.name, arguments: JSON.stringify(tc.arguments)},
                    })),
                };
            }
            if (m.role === "tool") {
                return {role: "tool", tool_call_id: m.toolCallId, content: m.content};
            }
            return {role: m.role, content: m.content};
        }),
        tools: AI_TOOL_DEFINITIONS.map(t => ({
            type: "function",
            function: {name: t.name, description: t.description, parameters: t.inputSchema},
        })),
    };

    const res = await fetch(`${base}/chat/completions`, {
        method: "POST",
        headers: {
            "content-type": "application/json",
            authorization: `Bearer ${config.apiKey}`,
        },
        body: JSON.stringify(payload),
    });
    if (!res.ok) throw new Error(`OpenAI API error ${res.status}: ${await res.text()}`);
    const data = (await res.json()) as {
        choices?: Array<{
            message?: {
                content?: string | null;
                tool_calls?: Array<{id: string; function: {name: string; arguments: string}}>;
            };
        }>;
    };
    const msg = data.choices?.[0]?.message;
    const toolCalls: LLMToolCall[] = (msg?.tool_calls ?? []).map(tc => ({
        id: tc.id,
        name: tc.function.name,
        arguments: tc.function.arguments ? (JSON.parse(tc.function.arguments) as Record<string, unknown>) : {},
    }));
    return {text: msg?.content ?? "", toolCalls};
}

async function callGemini(messages: readonly LLMMessage[], config: LLMConfig): Promise<LLMTurnResponse> {
    const base = (config.baseUrl || DEFAULT_LLM_MODELS.gemini.baseUrl).replace(/\/$/, "");
    const model = config.model || DEFAULT_LLM_MODELS.gemini.model;
    const systemText = messages.filter(m => m.role === "system").map(m => m.content).join("\n");
    const contents = messages
        .filter(m => m.role !== "system")
        .map(m => {
            if (m.role === "tool") {
                return {
                    role: "user",
                    parts: [{functionResponse: {name: m.toolName ?? "tool", response: JSON.parse(m.content)}}],
                };
            }
            if (m.role === "assistant" && m.toolCalls?.length) {
                return {
                    role: "model",
                    parts: m.toolCalls.map(tc => ({functionCall: {name: tc.name, args: tc.arguments}})),
                };
            }
            return {role: m.role === "assistant" ? "model" : "user", parts: [{text: m.content}]};
        });

    const res = await fetch(`${base}/models/${encodeURIComponent(model)}:generateContent?key=${encodeURIComponent(config.apiKey)}`, {
        method: "POST",
        headers: {"content-type": "application/json"},
        body: JSON.stringify({
            systemInstruction: {parts: [{text: systemText}]},
            contents,
            tools: [{
                functionDeclarations: AI_TOOL_DEFINITIONS.map(t => ({
                    name: t.name,
                    description: t.description,
                    parameters: t.inputSchema,
                })),
            }],
        }),
    });
    if (!res.ok) throw new Error(`Gemini API error ${res.status}: ${await res.text()}`);
    const data = (await res.json()) as {
        candidates?: Array<{
            content?: {
                parts?: Array<{text?: string; functionCall?: {name: string; args?: Record<string, unknown>}}>;
            };
        }>;
    };
    const parts = data.candidates?.[0]?.content?.parts ?? [];
    const text = parts.map(p => p.text ?? "").join("");
    const toolCalls: LLMToolCall[] = parts
        .filter(p => Boolean(p.functionCall))
        .map((p, idx) => ({
            id: `gem-${idx}-${Date.now()}`,
            name: p.functionCall!.name,
            arguments: p.functionCall!.args ?? {},
        }));
    return {text, toolCalls};
}

async function callAnthropic(messages: readonly LLMMessage[], config: LLMConfig): Promise<LLMTurnResponse> {
    const base = (config.baseUrl || DEFAULT_LLM_MODELS.anthropic.baseUrl).replace(/\/$/, "");
    const systemText = messages.filter(m => m.role === "system").map(m => m.content).join("\n");
    const anthropicMessages = messages
        .filter(m => m.role !== "system")
        .map(m => {
            if (m.role === "tool") {
                return {
                    role: "user",
                    content: [{type: "tool_result", tool_use_id: m.toolCallId, content: m.content}],
                };
            }
            if (m.role === "assistant" && m.toolCalls?.length) {
                return {
                    role: "assistant",
                    content: [
                        ...(m.content ? [{type: "text", text: m.content}] : []),
                        ...m.toolCalls.map(tc => ({type: "tool_use", id: tc.id, name: tc.name, input: tc.arguments})),
                    ],
                };
            }
            return {role: m.role, content: m.content};
        });

    const res = await fetch(`${base}/messages`, {
        method: "POST",
        headers: {
            "content-type": "application/json",
            "x-api-key": config.apiKey,
            "anthropic-version": "2023-06-01",
            "anthropic-dangerous-direct-browser-access": "true",
        },
        body: JSON.stringify({
            model: config.model || DEFAULT_LLM_MODELS.anthropic.model,
            max_tokens: 2048,
            system: systemText,
            messages: anthropicMessages,
            tools: AI_TOOL_DEFINITIONS.map(t => ({
                name: t.name,
                description: t.description,
                input_schema: t.inputSchema,
            })),
        }),
    });
    if (!res.ok) throw new Error(`Anthropic API error ${res.status}: ${await res.text()}`);
    const data = (await res.json()) as {
        content?: Array<{type: string; text?: string; id?: string; name?: string; input?: Record<string, unknown>}>;
    };
    const blocks = data.content ?? [];
    const text = blocks.filter(b => b.type === "text").map(b => b.text ?? "").join("");
    const toolCalls: LLMToolCall[] = blocks
        .filter(b => b.type === "tool_use" && b.name)
        .map(b => ({
            id: b.id ?? `ant-${Date.now()}`,
            name: b.name!,
            arguments: b.input ?? {},
        }));
    return {text, toolCalls};
}

export const defaultLLMTransport: LLMTransport = (messages, config) => {
    if (config.provider === "gemini") return callGemini(messages, config);
    if (config.provider === "anthropic") return callAnthropic(messages, config);
    return callOpenAI(messages, config);
};

/**
 * Multi-turn tool-calling agent loop wired directly to AIWorkspaceHarness.
 */
export async function runLLMToolLoop(options: {
    harness: AIWorkspaceHarness;
    activeUnitId: string;
    prompt: string;
    config: LLMConfig;
    transport?: LLMTransport;
    onTrace?: (trace: LLMRunTrace) => void;
}): Promise<LLMRunResult> {
    const maxSteps = Math.max(1, Math.min(options.config.maxSteps ?? 6, 12));
    const transport = options.transport ?? defaultLLMTransport;
    const traces: LLMRunTrace[] = [];
    const proposals: EditProposal[] = [];

    const messages: LLMMessage[] = [
        {
            role: "system",
            content: `${SYSTEM_PROMPT}\nCurrent activeUnitId: ${options.activeUnitId}\nAutonomy mode: ${options.harness.autonomy}`,
        },
        {role: "user", content: options.prompt},
    ];

    for (let step = 1; step <= maxSteps; step++) {
        const turn = await transport(messages, options.config);
        if (!turn.toolCalls.length) {
            return {
                reply: turn.text || "작업을 완료했습니다.",
                steps: step,
                traces,
                proposals,
            };
        }

        messages.push({role: "assistant", content: turn.text, toolCalls: turn.toolCalls});

        for (const call of turn.toolCalls) {
            const dispatched = dispatchHarnessTool(options.harness, call.name, call.arguments);
            if (dispatched.proposal) proposals.push(dispatched.proposal);
            const entry: LLMRunTrace = {
                tool: call.name,
                summary: dispatched.ok
                    ? dispatched.proposal
                        ? `Proposal ${dispatched.proposal.id} 생성 (${dispatched.proposal.rationale})`
                        : `실행 성공 (${JSON.stringify(call.arguments).slice(0, 80)})`
                    : `오류: ${JSON.stringify(dispatched.output)}`,
                proposalId: dispatched.proposal?.id,
            };
            traces.push(entry);
            options.onTrace?.(entry);

            messages.push({
                role: "tool",
                toolCallId: call.id,
                toolName: call.name,
                content: JSON.stringify(dispatched.output),
            });
        }
    }

    return {
        reply: `최대 단계(${maxSteps})에 도달해 작업을 안전하게 중단했습니다. 생성된 Proposal을 검토해 주세요.`,
        steps: maxSteps,
        traces,
        proposals,
    };
}
