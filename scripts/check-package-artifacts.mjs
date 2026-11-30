import assert from 'node:assert/strict';
import {execFileSync, spawnSync} from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import {createRequire} from 'node:module';
import path from 'node:path';
import {fileURLToPath} from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const output = path.join(root, 'output/package-artifacts');
const directories = ['schemas', 'workspace-core', 'ai-harness', 'view-doc', 'view-sheet', 'view-slide', 'sdk'];
const names = ['schemas', 'core', 'ai-harness', 'doc', 'sheet', 'slide', 'sdk'].map(name => `@barocss/office-${name}`);
const require = createRequire(import.meta.url);
const semver = createRequire(require.resolve('@changesets/cli/package.json'))('semver');
const manifests = directories.map(directory => JSON.parse(fs.readFileSync(path.join(root, 'packages', directory, 'package.json'), 'utf8')));
const versions = new Map(manifests.map(manifest => [manifest.name, manifest.version]));
const docSyncRange = manifests[0].dependencies['@barocss/doc-sync'];
assert(semver.validRange(docSyncRange), 'Invalid doc-sync dependency range');
const npm = process.platform === 'win32' ? 'npm.cmd' : 'npm';
const report = {ok: false, checkedAt: new Date().toISOString(), node: process.version, registryPackage: `@barocss/doc-sync@${docSyncRange}`, registryPublished: null, consumerSource: null, packages: [], checks: []};
fs.mkdirSync(output, {recursive: true});
let consumer;
function run(command, args, cwd = root) {
    try {
        return execFileSync(command, args, {cwd, encoding: 'utf8', maxBuffer: 16 * 1024 * 1024, env: {...process.env, NODE_PATH: ''}});
    } catch (error) {
        throw new Error(`${command} ${args.join(' ')} failed\n${error.stdout ?? ''}${error.stderr ?? error.message}`);
    }
}
function readJson(file) { return JSON.parse(fs.readFileSync(file, 'utf8')); }
function check(name, fn) {
    fn();
    report.checks.push(name);
    console.log(`[check:packages] PASS ${name}`);
}
function validateManifest(manifest, files, tarball) {
    assert.equal(manifest.version, versions.get(manifest.name));
    assert(semver.valid(manifest.version), `${manifest.name}: invalid version`);
    assert.notEqual(manifest.private, true);
    assert.equal(manifest.license, 'MIT');
    assert.equal(manifest.type, 'module');
    assert.equal(manifest.publishConfig?.access, 'public');
    for (const file of ['package.json', 'LICENSE', 'README.md', 'dist/index.js', 'dist/index.d.ts']) assert(files.has(file), `${manifest.name}: missing ${file}`);
    assert(![...files].some(file => /^(src|test|node_modules)\//.test(file)), `${manifest.name}: source/test/dependency leak`);
    for (const field of ['dependencies', 'optionalDependencies', 'peerDependencies', 'devDependencies']) {
        for (const [name, version] of Object.entries(manifest[field] ?? {})) {
            assert(!name.startsWith('@doc-office/'), `${manifest.name}: old dependency ${name}`);
            assert(!/(?:file:|workspace:|link:|\/Users\/)/.test(version), `${manifest.name}: local dependency ${name}@${version}`);
            if (names.includes(name)) assert(semver.satisfies(versions.get(name), version), `${manifest.name}: ${name} range excludes packed version`);
            if (name === '@barocss/doc-sync') assert(semver.validRange(version), `${manifest.name}: invalid doc-sync range`);
        }
    }
    function exported(value) {
        if (typeof value === 'string') {
            assert(value.startsWith('./dist/'), `${manifest.name}: export outside dist ${value}`);
            assert(files.has(value.slice(2)), `${manifest.name}: missing export ${value}`);
        } else if (value && typeof value === 'object') Object.values(value).forEach(exported);
    }
    assert(manifest.exports?.['.']?.types, `${manifest.name}: missing public types`);
    exported(manifest.exports);
    for (const file of files) {
        if (!/\.(?:js|d\.ts|map)$/.test(file)) continue;
        const content = run('tar', ['-xOf', tarball, `package/${file}`]);
        assert(!content.includes('@doc-office/'), `${manifest.name}: old package reference in ${file}`);
        assert(!/(?:\bfrom\s*|\bimport\s*(?:\(\s*)?|\brequire\s*\(\s*)[\"'](?:file:|workspace:)|\/Users\//.test(content), `${manifest.name}: local reference in ${file}`);
        if (file.endsWith('.map')) {
            const map = JSON.parse(content);
            assert.equal(map.version, 3);
            assert(Array.isArray(map.sources) && map.sources.length > 0, `${manifest.name}: empty source map`);
            assert.equal(map.sourcesContent?.length, map.sources.length, `${manifest.name}: incomplete source map`);
        }
        if (file.endsWith('.js')) {
            for (const match of content.matchAll(/sourceMappingURL=(\S+)/g)) {
                const target = path.posix.normalize(path.posix.join(path.posix.dirname(file), match[1]));
                assert(files.has(target), `${manifest.name}: missing source map ${target}`);
            }
        }
    }
    for (const value of Object.values(manifest.bin ?? {})) assert(files.has(value.replace(/^\.\//, '')), `${manifest.name}: missing bin ${value}`);
}

const runtime = `
import assert from 'node:assert/strict';
import * as schemas from '@barocss/office-schemas';
import {Workspace} from '@barocss/office-core';
import * as harness from '@barocss/office-ai-harness';
import {extractNodeText} from '@barocss/office-doc';
import {SafeFormulaEvaluator} from '@barocss/office-sheet';
import {extractSlideDeck} from '@barocss/office-slide';
import {createOffice, createOfficeWorktree} from '@barocss/office-sdk';
assert(schemas.OFFICE_DOC_SCHEMA);
assert.equal(typeof harness.AIWorkspaceHarness, 'function');
assert.equal(typeof extractNodeText, 'function');
assert.equal(typeof SafeFormulaEvaluator, 'function');
assert.equal(typeof extractSlideDeck, 'function');
const live = new Workspace({actor: 'packed-consumer'});
try {
    for (const kind of ['doc', 'sheet', 'slide']) live.createUnit({id: kind, kind, title: kind});
    const office = createOffice(live);
    office.doc('doc').appendSection({heading: 'Baseline', level: 1, body: 'Original'});
    office.sheet('sheet').setTable('A1', ['Item', 'Amount'], [['A', 40], ['B', 30], ['Total', '=SUM(B2:B3)']]);
    office.slide('slide').addKpiSlide({title: 'Baseline KPI', cards: [{metric: '70', label: 'Revenue'}]});
    assert.equal(office.sheet('sheet').evaluateCell('B4'), 70);
    assert.equal(office.lintAll().ok, true);
    const draftA = createOfficeWorktree(live, {id: 'draft-a', title: 'Draft A', author: 'consumer'});
    const draftB = createOfficeWorktree(live, {id: 'draft-b', title: 'Draft B', author: 'consumer'});
    try {
        draftA.sdk.doc('doc').appendSection({heading: 'Packed change', body: 'Draft A only'});
        draftA.sdk.sheet('sheet').setCell('C2', '=B2/0');
        assert.equal(draftA.sdk.sheet('sheet').lint().ok, false);
        draftA.sdk.sheet('sheet').setCell('C2', '=B2+B3');
        assert.equal(draftA.sdk.slide('slide').updateTextByMatch(0, 'Baseline KPI', 'Packed KPI'), true);
        assert(!office.doc('doc').readText().includes('Packed change'));
        assert.equal(office.sheet('sheet').evaluateCell('C2'), null);
        assert(!draftB.sdk.doc('doc').readText().includes('Packed change'));
        assert.equal(draftB.sdk.sheet('sheet').evaluateCell('C2'), null);
        assert.equal(draftA.diff().lint.ok, true);
        assert.equal(draftA.diff().unitDiffs.length, 3);
        assert.deepEqual(draftA.mergeInto(live).mergedUnits.sort(), ['doc', 'sheet', 'slide']);
        assert(office.doc('doc').readText().includes('Packed change'));
        assert.equal(office.sheet('sheet').evaluateCell('C2'), 70);
        assert(!draftB.sdk.doc('doc').readText().includes('Packed change'));
        for (const kind of ['doc', 'sheet', 'slide']) {
            assert.equal(office.lintUnit(kind).ok, true);
            const preview = office.renderPreview(kind, {showLintOverlay: true});
            assert.equal(preview.kind, kind);
            assert(preview.svg.includes('<svg'));
            assert(preview.svg.includes(kind === 'doc' ? 'Packed change' : kind === 'slide' ? 'Packed KPI' : '70'));
        }
        assert.throws(() => draftA.mergeInto(live), /finalized/);
    } finally { draftA.dispose(); draftB.discard(); }
} finally { live.dispose({discardHistory: true}); }
console.log('Public imports, doc/sheet/slide editing, formula lint, SVG rendering, independent drafts and merge passed');
`;
const types = `
import * as schemas from '@barocss/office-schemas';
import {Workspace, type OfficeUnit} from '@barocss/office-core';
import {AIWorkspaceHarness} from '@barocss/office-ai-harness';
import {extractNodeText, type TextCursor} from '@barocss/office-doc';
import {SafeFormulaEvaluator, type EvalValue} from '@barocss/office-sheet';
import {extractSlideDeck, type SlideView} from '@barocss/office-slide';
import {createOffice, createOfficeWorktree, type UnitVisualPreview, type WorkspaceLintReport} from '@barocss/office-sdk';
const workspace = new Workspace({actor: 'typed-consumer'});
const unit: OfficeUnit = workspace.createUnit({id: 'doc', kind: 'doc', title: 'Types'});
const office = createOffice(workspace);
office.doc('doc').appendSection({heading: 'Typed heading', level: 1});
const preview: UnitVisualPreview = office.renderPreview('doc');
const lint: WorkspaceLintReport = office.lintAll();
const worktree = createOfficeWorktree(workspace, {title: 'Typed draft'});
const value: EvalValue = office.sheet('sheet').evaluateCell('A1');
const slide: SlideView | undefined = office.slide('slide').listSlides()[0];
const cursor: TextCursor = {blockIndex: 0, offset: 0};
void [schemas, AIWorkspaceHarness, extractNodeText, SafeFormulaEvaluator, extractSlideDeck, unit, preview, lint, worktree, value, slide, cursor];
`;

try {
    assert(semver.satisfies(process.versions.node, '>=22.18.0'), 'Use Node >=22.18 for the package consumer check');
    for (const [index, directory] of directories.entries()) {
        const packOutput = run(npm, ['pack', '--json', '--pack-destination', output], path.join(root, 'packages', directory));
        // Lifecycle scripts can write build messages before npm's JSON receipt.
        const jsonStart = packOutput.lastIndexOf('\n[');
        const packed = JSON.parse(jsonStart >= 0 ? packOutput.slice(jsonStart + 1) : packOutput);
        assert.equal(packed.length, 1);
        const item = packed[0];
        const tarball = path.join(output, item.filename);
        const manifest = JSON.parse(run('tar', ['-xOf', tarball, 'package/package.json']));
        const files = new Set(run('tar', ['-tzf', tarball]).trim().split('\n').map(file => file.replace(/^package\//, '')));
        assert.equal(manifest.name, names[index]);
        validateManifest(manifest, files, tarball);
        report.packages.push({name: manifest.name, version: manifest.version, tarball, integrity: item.integrity, fileCount: files.size});
        check(`packed ${manifest.name}`, () => {});
    }
    const published = spawnSync(npm, ['view', `@barocss/doc-sync@${docSyncRange}`, 'version', '--json'], {encoding: 'utf8', timeout: 60_000});
    const publishedVersions = published.status === 0 ? [JSON.parse(published.stdout)].flat() : [];
    report.registryPublished = published.status === 0 ? publishedVersions.some(version => semver.satisfies(version, docSyncRange)) : /E404|ETARGET/.test(`${published.stdout}${published.stderr}`) ? false : null;
    if (report.registryPublished === null) report.registryError = `${published.error?.message ?? ''}${published.stderr}`.slice(0, 3000);
    let docSync;
    if (process.env.DOC_SYNC_TARBALL) {
        docSync = path.resolve(process.env.DOC_SYNC_TARBALL);
        const manifest = JSON.parse(run('tar', ['-xOf', docSync, 'package/package.json']));
        assert.equal(manifest.name, '@barocss/doc-sync');
        assert(semver.satisfies(manifest.version, docSyncRange), `Local doc-sync version does not satisfy ${docSyncRange}`);
        report.docSyncVersion = manifest.version;
        report.consumerSource = 'local-tarball';
        report.docSyncTarball = docSync;
    } else {
        report.consumerSource = 'registry';
        assert.equal(report.registryPublished, true, `doc-sync@${docSyncRange} is not confirmed on npm; provide DOC_SYNC_TARBALL for a local consumer rehearsal`);
        docSync = docSyncRange;
    }
    consumer = fs.mkdtempSync(path.join(os.tmpdir(), 'office-package-consumer-'));
    assert(!consumer.startsWith(`${root}${path.sep}`));
    const dependencies = Object.fromEntries(report.packages.map(pkg => [pkg.name, `file:${pkg.tarball}`]));
    dependencies['@barocss/doc-sync'] = report.consumerSource === 'registry' ? docSync : `file:${docSync}`;
    const tsVersion = readJson(path.join(root, 'node_modules/typescript/package.json')).version;
    fs.writeFileSync(path.join(consumer, 'package.json'), JSON.stringify({name: 'office-tarball-consumer', version: '1.0.0', private: true, type: 'module', dependencies, devDependencies: {typescript: tsVersion, '@types/node': '^24.0.0'}}, null, 2));
    run(npm, ['install', '--ignore-scripts', '--no-audit', '--no-fund', '--workspaces=false'], consumer);
    check('isolated install without workspace symlinks', () => {
        for (const name of [...names, '@barocss/doc-sync']) {
            const installed = path.join(consumer, 'node_modules', name);
            assert(!fs.lstatSync(installed).isSymbolicLink(), `${name}: workspace symlink`);
            assert(fs.realpathSync(installed).startsWith(`${fs.realpathSync(consumer)}${path.sep}`));
            const version = readJson(path.join(installed, 'package.json')).version;
            if (name === '@barocss/doc-sync') {
                assert(semver.satisfies(version, docSyncRange));
                for (const manifest of manifests) {
                    const range = manifest.dependencies?.[name];
                    if (range) assert(semver.satisfies(version, range), `${manifest.name}: installed doc-sync does not satisfy ${range}`);
                }
                report.docSyncVersion = version;
            } else assert.equal(version, versions.get(name));
        }
    });
    fs.writeFileSync(path.join(consumer, 'runtime.mjs'), runtime);
    check('public runtime and isolated draft merge', () => { console.log(run(process.execPath, ['runtime.mjs'], consumer).trim()); });
    const sdkManifest = readJson(path.join(consumer, 'node_modules/@barocss/office-sdk/package.json'));
    const binName = Object.keys(sdkManifest.bin ?? {})[0];
    assert(binName, 'SDK must expose a CLI bin');
    check('installed SDK bin --help', () => {
        const help = run(path.join(consumer, 'node_modules/.bin', binName), ['--help'], consumer);
        assert(help.includes('preview') && help.includes('worktree'), 'CLI help missing commands');
    });
    fs.writeFileSync(path.join(consumer, 'consumer.ts'), types);
    fs.writeFileSync(path.join(consumer, 'tsconfig.json'), JSON.stringify({compilerOptions: {target: 'ES2023', module: 'NodeNext', moduleResolution: 'NodeNext', strict: true, skipLibCheck: false, noEmit: true, lib: ['ES2023', 'DOM', 'DOM.Iterable']}, include: ['consumer.ts']}, null, 2));
    check('strict NodeNext consumer types (skipLibCheck=false)', () => { run(process.execPath, ['node_modules/typescript/bin/tsc', '-p', 'tsconfig.json'], consumer); });
    report.ok = true;
} catch (error) {
    report.error = error.stack ?? String(error);
    console.error(report.error);
    process.exitCode = 1;
} finally {
    if (consumer) fs.rmSync(consumer, {recursive: true, force: true});
    fs.writeFileSync(path.join(output, 'report.json'), `${JSON.stringify(report, null, 2)}\n`);
    console.log(`[check:packages] report: ${path.join(output, 'report.json')}`);
}
