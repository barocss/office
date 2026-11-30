import assert from "node:assert/strict";
import test from "node:test";
import {
    addImage,
    addShape,
    addTextBox,
    alignObjects,
    appendSlide,
    bringToFront,
    connectSlideObjects,
    deleteSlideObject,
    deleteSlideObjects,
    duplicateSlide,
    duplicateSlideObjects,
    extractSlideDeck,
    sendToBack,
    snapFrameToGuides,
    syncSlideConnectors,
    updateObjectFrame,
    updateShapeStyle,
    updateTextBoxContent,
    updateTextBoxStyle,
} from "@barocss/office-slide";
import {DocUnit, Workspace} from "@barocss/office-core";

test("view-slide CRDT helpers manage slides, absolute frames, shapes, text boxes, and undo cleanly", () => {
    const ws = new Workspace({actor: "slide-designer"});
    const unit = ws.createUnit({id: "slide-test", kind: "slide", title: "Design Deck"}) as DocUnit;

    const slideIdx = appendSlide(unit, {title: "Cover Slide", background: "#f8fafc"});
    const rectPath = addShape(unit, slideIdx, {
        kind: "rectangle",
        frame: {x: 100, y: 120, width: 300, height: 180, z: 1},
        fill: "#eff6ff",
        stroke: "#2563eb",
    });
    const textPath = addTextBox(unit, slideIdx, {
        text: "DocOffice Slides",
        frame: {x: 140, y: 160, width: 420, height: 90, z: 5},
        bold: true,
    });

    let deck = extractSlideDeck(unit);
    assert.equal(deck.length, 1);
    assert.equal(deck[0].canvas.background, "#f8fafc");
    assert.equal(deck[0].objects.length, 2);
    assert.equal(deck[0].objects[0].type, "shape");
    assert.equal(deck[0].objects[1].type, "text-box");
    assert.equal(deck[0].objects[1].text, "DocOffice Slides");

    // Drag, resize, rotate, and re-style via CRDT nested field registers
    updateObjectFrame(unit, rectPath, {x: 220, y: 200, rotation: 15});
    updateShapeStyle(unit, rectPath, {fill: "#ecfdf5"});
    updateTextBoxContent(unit, textPath, "Updated Title\nSecond Line");

    deck = extractSlideDeck(unit);
    const rect = deck[0].objects.find(o => o.type === "shape")!;
    const box = deck[0].objects.find(o => o.type === "text-box")!;
    assert.equal(rect.frame.x, 220);
    assert.equal(rect.frame.y, 200);
    assert.equal(rect.frame.rotation, 15);
    assert.equal(rect.fill, "#ecfdf5");
    assert.equal(box.text, "Updated Title\nSecond Line");

    // Smart alignment snapping to slide center (640, 360)
    const snapped = snapFrameToGuides(
        {x: 542, y: 313, width: 200, height: 100},
        [],
        1280,
        720,
        8,
    );
    assert.equal(snapped.x, 540); // center = 640
    assert.equal(snapped.y, 310); // center = 360
    assert.deepEqual(snapped.guidesX, [640]);
    assert.deepEqual(snapped.guidesY, [360]);

    // Delete object and Undo restores it cleanly
    deleteSlideObject(unit, rectPath);
    assert.equal(extractSlideDeck(unit)[0].objects.length, 1);
    unit.undo();
    assert.equal(extractSlideDeck(unit)[0].objects.length, 2);

    ws.dispose();
});

test("Slides v2: diamond/triangle shapes, opacity/radius, image, typography, multi-duplicate, align & distribute", () => {
    const ws = new Workspace({actor: "slide-v2-tester"});
    const unit = ws.createUnit({id: "slide-v2", kind: "slide", title: "Slides v2"}) as DocUnit;

    const s0 = appendSlide(unit, {title: "Studio Slide", background: "#ffffff"});
    const p1 = addShape(unit, s0, {
        kind: "diamond",
        frame: {x: 100, y: 200, width: 140, height: 140, z: 2},
        fill: "#ede9fe",
        stroke: "#7c3aed",
        opacity: 85,
        radius: 20,
    });
    const p2 = addShape(unit, s0, {
        kind: "triangle",
        frame: {x: 400, y: 260, width: 140, height: 140, z: 3},
        fill: "#ecfdf5",
        stroke: "#059669",
    });
    const p3 = addImage(unit, s0, {
        src: "data:image/svg+xml;utf8,<svg/>",
        alt: "Banner",
        frame: {x: 800, y: 180, width: 140, height: 140, z: 4},
    });
    const tPath = addTextBox(unit, s0, {text: "Headline", frame: {x: 80, y: 60, width: 500, height: 80, z: 5}});
    updateTextBoxStyle(unit, tPath, {fontSize: 48, textAlign: "center", textColor: "#2563eb"});

    let deck = extractSlideDeck(unit);
    assert.equal(deck[0].objects.length, 4);
    const diamond = deck[0].objects.find(o => o.shapeKind === "diamond")!;
    assert.equal(diamond.opacity, 85);
    const textBox = deck[0].objects.find(o => o.type === "text-box")!;
    assert.equal(textBox.fontSize, 48);
    assert.equal(textBox.textAlign, "center");
    assert.equal(textBox.textColor, "#2563eb");

    // Align top + distribute horizontally across 3 shapes/image
    const three = deck[0].objects.filter(o => o.type !== "text-box");
    alignObjects(unit, three, "top", 1280, 720);
    alignObjects(unit, three, "distribute-h", 1280, 720);
    deck = extractSlideDeck(unit);
    const alignedThree = deck[0].objects.filter(o => o.type !== "text-box").sort((a, b) => a.frame.x - b.frame.x);
    assert.equal(alignedThree[0].frame.y, 180);
    assert.equal(alignedThree[1].frame.y, 180);
    assert.equal(alignedThree[2].frame.y, 180);
    assert.equal(alignedThree[1].frame.x, 450); // Exact midpoint between 100 and 800!

    // Bring to front / send to back
    bringToFront(unit, alignedThree[0], deck[0].objects);
    assert(extractSlideDeck(unit)[0].objects.find(o => o.id === alignedThree[0].id)!.frame.z > 5);
    sendToBack(unit, alignedThree[0], extractSlideDeck(unit)[0].objects);
    assert(extractSlideDeck(unit)[0].objects.find(o => o.id === alignedThree[0].id)!.frame.z < 0);

    // Duplicate objects & delete multiple objects
    const dupPaths = duplicateSlideObjects(unit, s0, [p1, p2]);
    assert.equal(dupPaths.length, 2);
    assert.equal(extractSlideDeck(unit)[0].objects.length, 6);
    deleteSlideObjects(unit, dupPaths);
    assert.equal(extractSlideDeck(unit)[0].objects.length, 4);

    // Duplicate entire slide
    duplicateSlide(unit, s0);
    assert.equal(extractSlideDeck(unit).length, 2);
    assert.equal(extractSlideDeck(unit)[1].objects.length, 4);

    assert.ok(p3.length === 2);
    ws.dispose();
});

test("Slides v4: Smart Connectors link two shapes and dynamically follow moved endpoints", () => {
    const ws = new Workspace({actor: "slide_v4"});
    const unit = ws.createUnit({id: "slide-v4", kind: "slide", title: "Connectors"}) as DocUnit;
    const s0 = appendSlide(unit, {title: "Flow", background: "#ffffff"});

    addShape(unit, s0, {kind: "rectangle", frame: {x: 100, y: 200, width: 160, height: 100, z: 2}});
    addShape(unit, s0, {kind: "rectangle", frame: {x: 500, y: 200, width: 160, height: 100, z: 2}});

    let slide = extractSlideDeck(unit)[0];
    const [a, b] = slide.objects;
    connectSlideObjects(unit, s0, a, b);

    slide = extractSlideDeck(unit)[0];
    const conn = slide.objects.find(o => o.fromId === a.id && o.toId === b.id)!;
    assert(conn, "Smart connector should be created");
    assert.equal(conn.frame.rotation, 0);

    // Move target shape B downward -> syncSlideConnectors must update connector angle > 0!
    updateObjectFrame(unit, b.path, {y: 450});
    const updatedCount = syncSlideConnectors(unit, extractSlideDeck(unit)[0]);
    assert.equal(updatedCount, 1);

    const movedConn = extractSlideDeck(unit)[0].objects.find(o => o.fromId === a.id && o.toId === b.id)!;
    assert(movedConn.frame.rotation > 20, `Expected positive diagonal rotation, got ${movedConn.frame.rotation}`);

    ws.dispose();
});
