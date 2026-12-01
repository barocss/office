import assert from "node:assert/strict";
import test from "node:test";
import {Workspace} from "@barocss/office-core";
import {adjustNumberFormatDecimals, formatCellValue} from "@barocss/office-sheet";
import {createOffice} from "../dist/index.js";

test("v0.8.0: Boards Pro v2 (frames, freehand, text labels, connector styles & SVG export) + Sheets Excel-Grade formatting", () => {
    const ws = new Workspace({actor: "v08-tester"});
    ws.createUnit({id: "board-pro", kind: "slide", title: "Pro Board"});
    ws.createUnit({id: "sheet-pro", kind: "sheet", title: "Pro Sheet"});

    const office = createOffice(ws);
    const board = office.board("board-pro");

    // 1. Add Section Frame, Mindmap Nodes, Text Label, Freehand Pen Stroke & Styled Connector
    const fr = board.addFrame({label: "Q1 기획 영역", x: 40, y: 40, width: 540, height: 340});
    const root = board.addMindmapNode({label: "Core Engine", x: 80, y: 120});
    const child = board.addMindmapNode({label: "Boards Pro", parentId: root.id});
    const txt = board.addTextLabel({label: "핵심 아키텍처 메모", x: 80, y: 64});
    const stroke = board.addFreehand({
        points: [
            {x: 100, y: 260},
            {x: 160, y: 290},
            {x: 240, y: 270},
        ],
        stroke: "#2563eb",
        strokeWidth: 4,
    });
    assert.ok(fr.id && root.id && child.id && txt.id && stroke.id);
    assert.ok(child.connectorPath, "child mindmap node should create a connector");

    const connId = child.connectorPath!.join(".");
    board.updateConnector(connId, {label: "Phase 1", dashed: true, connectorStyle: "elbow"});

    // autoLayout should arrange mindmap cards without throwing or displacing frames/freehands
    const moved = board.autoLayout();
    assert.equal(typeof moved, "number");

    const svg = board.exportSvg();
    assert.ok(svg.includes("Q1 기획 영역"), "SVG should include Section Frame label");
    assert.ok(svg.includes("Phase 1"), "SVG should include Connector label pill");
    assert.ok(svg.includes('stroke-dasharray="7 5"'), "SVG should render dashed connector");
    assert.ok(svg.includes("<polyline"), "SVG should render freehand pen polyline");
    assert.ok(svg.includes("핵심 아키텍처 메모"), "SVG should include frameless text label");

    // 2. Sheets Excel-Grade: decimal precision override, border, wrapText in CRDT SheetUnit
    assert.equal(formatCellValue(1234.5, "currency"), "₩1,235");
    assert.equal(formatCellValue(1234.5, "currency:2"), "₩1,234.50");
    assert.equal(formatCellValue(0.1234, "percent:2"), "12.34%");
    assert.equal(formatCellValue(1234.567, "number:0"), "1,235");
    assert.equal(adjustNumberFormatDecimals("currency", 1), "currency:1");
    assert.equal(adjustNumberFormatDecimals("currency:1", 1), "currency:2");
    assert.equal(adjustNumberFormatDecimals("percent", -1), "percent:0");
    assert.equal(adjustNumberFormatDecimals("", 1), "number:1");

    const sheet = office.sheet("sheet-pro");
    sheet.unit.setCell(0, 0, {
        value: "긴 설명 텍스트 줄바꿈 테스트",
        border: "all",
        wrapText: true,
        bold: true,
    });
    sheet.unit.setCell(1, 0, {
        value: 48500000.25,
        numberFormat: "currency:2",
        border: "bottom-double",
    });

    const headerCell = sheet.unit.getCell(0, 0);
    assert.equal(headerCell.border, "all");
    assert.equal(headerCell.wrapText, true);

    const valCell = sheet.unit.getCell(1, 0);
    assert.equal(valCell.border, "bottom-double");
    assert.equal(formatCellValue(sheet.evaluateCell("A2"), String(valCell.numberFormat)), "₩48,500,000.25");

    ws.dispose({discardHistory: true});
});
