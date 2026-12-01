import assert from "node:assert/strict";
import {execFileSync} from "node:child_process";
import {dirname, resolve} from "node:path";
import {fileURLToPath} from "node:url";
import test from "node:test";
import {SheetUnit, Workspace} from "@barocss/office-core";
import {createOffice} from "../dist/index.js";
import {OfficeStdioMcpHandler} from "../dist/mcp-stdio.js";

test("v0.7.0: Claude/Codex MCP (resources, prompts, 33 tools, setup CLI) + Wiki Graph + Bases Timeline", async () => {
    const ws = new Workspace({actor: "v07-tester"});
    ws.createUnit({id: "doc-home", kind: "doc", title: "팀 위키 홈"});
    ws.createUnit({id: "doc-ops", kind: "doc", title: "운영 가이드"});
    const sprint = ws.createUnit({id: "sheet-sprint", kind: "sheet", title: "스프린트 트래커"}) as SheetUnit;

    const office = createOffice(ws);
    office.doc("doc-home").appendSection({
        heading: "팀 위키 홈",
        body: "핵심 문서는 [[운영 가이드]]와 [[없는 페이지]]를 참고하세요.",
    });
    office.doc("doc-ops").appendSection({
        heading: "운영 가이드",
        body: "상위: [[팀 위키 홈]]\n배포 체크리스트를 관리합니다.",
    });

    sprint.setCell(0, 0, {value: "작업 항목", bold: true});
    sprint.setCell(0, 1, {value: "담당자", bold: true});
    sprint.setCell(0, 2, {value: "상태", bold: true});
    sprint.setCell(0, 3, {value: "시작일", bold: true});
    sprint.setCell(0, 4, {value: "마감일", bold: true});

    sprint.setCell(1, 0, {value: "MCP Resources 구현"});
    sprint.setCell(1, 1, {value: "민수"});
    sprint.setCell(1, 2, {value: "진행 중", validation: "list:대기|진행 중|리뷰|완료"});
    sprint.setCell(1, 3, {value: "2026-12-01"});
    sprint.setCell(1, 4, {value: "2026-12-04"});

    // 1. Wiki Graph
    const graph = office.wikiGraph();
    assert.equal(graph.totalPages, 2);
    assert.equal(graph.brokenLinks.length, 1);
    assert.equal(graph.brokenLinks[0].targetRaw, "없는 페이지");
    const opsPage = graph.pages.find(p => p.unitId === "doc-ops")!;
    assert.equal(opsPage.parentId, "doc-home");
    assert.equal(opsPage.backlinks.length, 1);
    assert.equal(opsPage.backlinks[0].fromUnitId, "doc-home");

    // 2. Bases Timeline / Record Extractor
    const bases = office.bases("sheet-sprint");
    assert.equal(bases.records.length, 1);
    assert.equal(bases.records[0].durationDays, 4);
    assert.equal(bases.records[0].owner, "민수");
    assert.equal(bases.records[0].status, "진행 중");

    // 3. Claude / Codex MCP Protocol: initialize, resources, prompts, 33 tools
    const mcp = new OfficeStdioMcpHandler({workspace: ws});
    const init = await mcp.handle({jsonrpc: "2.0", id: 1, method: "initialize"});
    const caps = (init?.result as {capabilities: Record<string, unknown>}).capabilities;
    assert.ok(caps.tools && caps.resources && caps.prompts);

    const toolsRes = await mcp.handle({jsonrpc: "2.0", id: 2, method: "tools/list"});
    const tools = (toolsRes?.result as {tools: Array<{name: string}>}).tools;
    assert.ok(tools.length >= 33, `Expected >= 33 MCP tools, got ${tools.length}`);

    const resList = await mcp.handle({jsonrpc: "2.0", id: 3, method: "resources/list"});
    const resources = (resList?.result as {resources: Array<{uri: string}>}).resources;
    assert.ok(resources.some(r => r.uri === "office://wiki/graph"));
    assert.ok(resources.some(r => r.uri === "office://bases/sheet-sprint"));

    const resRead = await mcp.handle({
        jsonrpc: "2.0",
        id: 4,
        method: "resources/read",
        params: {uri: "office://wiki/graph"},
    });
    assert.ok(JSON.stringify(resRead?.result).includes("doc-ops"));

    const promptsRes = await mcp.handle({jsonrpc: "2.0", id: 5, method: "prompts/list"});
    const prompts = (promptsRes?.result as {prompts: Array<{name: string}>}).prompts;
    assert.ok(prompts.length >= 5);

    const promptGet = await mcp.handle({
        jsonrpc: "2.0",
        id: 6,
        method: "prompts/get",
        params: {name: "office-sprint-plan", arguments: {unitId: "sheet-sprint"}},
    });
    assert.ok(JSON.stringify(promptGet?.result).includes("bases_list_records"));

    // 4. bases_update_record & wiki_create_page tools
    const upd = await mcp.handle({
        jsonrpc: "2.0",
        id: 7,
        method: "tools/call",
        params: {
            name: "bases_update_record",
            arguments: {unitId: "sheet-sprint", rowIndex: 1, status: "완료", endDate: "2026-12-06"},
        },
    });
    assert.equal(upd?.error, undefined);
    assert.equal(office.bases("sheet-sprint").records[0].status, "완료");
    assert.equal(office.bases("sheet-sprint").records[0].durationDays, 6);

    const created = await mcp.handle({
        jsonrpc: "2.0",
        id: 8,
        method: "tools/call",
        params: {
            name: "wiki_create_page",
            arguments: {unitId: "doc-missing", title: "없는 페이지", parentTitle: "팀 위키 홈", body: "이제 연결되었습니다."},
        },
    });
    assert.equal(created?.error, undefined);
    assert.equal(office.wikiGraph().brokenLinks.length, 0);

    // 5. CLI `setup --client claude` & `setup --client codex`
    const cliPath = resolve(dirname(fileURLToPath(import.meta.url)), "../dist/cli.js");
    const claudeOut = JSON.parse(execFileSync(process.execPath, [cliPath, "setup", "--client", "claude"], {encoding: "utf8"}));
    assert.equal(claudeOut.client, "claude");
    assert.equal(claudeOut.configPath, ".mcp.json");
    assert.equal(claudeOut.toolset, "compact");
    assert.equal(claudeOut.exposedToolsCount, 5);
    assert.ok(claudeOut.mcpToolsCount >= 43);

    const codexOut = JSON.parse(execFileSync(process.execPath, [cliPath, "setup", "--client", "codex"], {encoding: "utf8"}));
    assert.equal(codexOut.client, "codex");
    assert.equal(codexOut.configFormat, "toml");
    assert.ok(String(codexOut.config).includes("[mcp_servers.barocss_office]"));
});
