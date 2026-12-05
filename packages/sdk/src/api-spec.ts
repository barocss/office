import type {NodeJSON} from "@barocss/doc-sync";
import {DocUnit} from "@barocss/office-core";
import type {Workspace} from "@barocss/office-core";
import type {LintIssue, UnitLintReport} from "./lint.js";

export type ApiHttpMethod = "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
export type ApiAuthScheme = "none" | "bearer" | "apiKey" | "oauth2";

export interface ApiSpecHeader {
    title: string;
    version: string;
    baseUrl: string;
    description: string;
}

export interface ApiEndpointRecord {
    id: string;
    method: ApiHttpMethod;
    path: string;
    summary: string;
    auth: ApiAuthScheme;
    requestSchema: Record<string, unknown>;
    responseSchema: Record<string, unknown>;
    deprecated: boolean;
}

export interface ApiSchemaField {
    name: string;
    type: "string" | "number" | "integer" | "boolean" | "object" | "array";
    required?: boolean;
    description?: string;
}

export interface ApiComponentSchemaRecord {
    id: string;
    name: string;
    fields: ApiSchemaField[];
}

export interface ApiSpecDocument {
    header: ApiSpecHeader;
    endpoints: ApiEndpointRecord[];
    schemas: ApiComponentSchemaRecord[];
}

function parseJsonSafe<T>(raw: unknown, fallback: T): T {
    if (typeof raw !== "string" || !raw.trim()) return fallback;
    try {
        return JSON.parse(raw) as T;
    } catch {
        return fallback;
    }
}

/**
 * Collaborative CRDT Facade for OpenAPI 3.1 API Spec Editing & Linting.
 */
export class ApiSpecFacade {
    readonly unit: DocUnit;
    private readonly workspace: Workspace;

    constructor(workspace: Workspace, unitId: string) {
        this.workspace = workspace;
        const meta = workspace.getUnitMeta(unitId);
        if (!meta) {
            this.unit = workspace.createUnit({id: unitId, kind: "api", title: unitId}) as DocUnit;
        } else {
            this.unit = workspace.requireDocUnit(unitId);
        }
    }

    private readChildren(): NodeJSON[] {
        return structuredClone(this.unit.readModel().children ?? []);
    }

    private replaceChildren(next: NodeJSON[]): void {
        const curLen = this.unit.readModel().children?.length ?? 0;
        this.unit.edit([
            ...(next.length > 0 ? [{op: "insert" as const, at: [0], content: next as never}] : []),
            ...(curLen > 0 ? [{op: "delete" as const, at: [next.length], count: curLen}] : []),
        ]);
    }

    private ensureHeader(children: NodeJSON[]): NodeJSON {
        let hdr = children.find(n => n.type === "api-header");
        if (!hdr) {
            hdr = {
                type: "api-header",
                attrs: {
                    title: this.workspace.getUnitMeta(this.unit.id)?.title ?? this.unit.id,
                    version: "1.0.0",
                    baseUrl: "https://api.example.com",
                    description: "",
                },
                runs: [{text: this.unit.id, marks: {}}],
            };
            children.unshift(hdr);
        }
        return hdr;
    }

    getSpec(): ApiSpecDocument {
        const children = this.readChildren();
        const hdr = children.find(n => n.type === "api-header");
        const ha = (hdr?.attrs ?? {}) as Record<string, unknown>;
        const endpoints: ApiEndpointRecord[] = [];
        const schemas: ApiComponentSchemaRecord[] = [];

        for (const node of children) {
            const a = (node.attrs ?? {}) as Record<string, unknown>;
            if (node.type === "api-endpoint") {
                const id = String(a.endpointId ?? "").trim();
                if (!id) continue;
                endpoints.push({
                    id,
                    method: (typeof a.method === "string" ? a.method : "GET") as ApiHttpMethod,
                    path: typeof a.path === "string" ? a.path : "/",
                    summary: typeof a.summary === "string" ? a.summary : "",
                    auth: (typeof a.auth === "string" ? a.auth : "bearer") as ApiAuthScheme,
                    requestSchema: parseJsonSafe<Record<string, unknown>>(a.requestSchemaJson, {}),
                    responseSchema: parseJsonSafe<Record<string, unknown>>(a.responseSchemaJson, {}),
                    deprecated: Boolean(a.deprecated),
                });
            } else if (node.type === "api-schema") {
                const id = String(a.schemaId ?? "").trim();
                if (!id) continue;
                schemas.push({
                    id,
                    name: typeof a.name === "string" && a.name ? a.name : id,
                    fields: parseJsonSafe<ApiSchemaField[]>(a.fieldsJson, []),
                });
            }
        }

        return {
            header: {
                title: typeof ha.title === "string" && ha.title ? ha.title : this.unit.id,
                version: typeof ha.version === "string" && ha.version ? ha.version : "1.0.0",
                baseUrl: typeof ha.baseUrl === "string" && ha.baseUrl ? ha.baseUrl : "https://api.example.com",
                description: typeof ha.description === "string" ? ha.description : "",
            },
            endpoints,
            schemas,
        };
    }

    setHeader(patch: Partial<ApiSpecHeader>): ApiSpecHeader {
        const children = this.readChildren();
        const hdr = this.ensureHeader(children);
        hdr.attrs = {
            ...(hdr.attrs ?? {}),
            ...(patch.title !== undefined ? {title: patch.title} : {}),
            ...(patch.version !== undefined ? {version: patch.version} : {}),
            ...(patch.baseUrl !== undefined ? {baseUrl: patch.baseUrl} : {}),
            ...(patch.description !== undefined ? {description: patch.description} : {}),
        };
        this.replaceChildren(children);
        return this.getSpec().header;
    }

    upsertEndpoint(input: {
        id?: string;
        method: ApiHttpMethod;
        path: string;
        summary?: string;
        auth?: ApiAuthScheme;
        requestSchema?: Record<string, unknown>;
        responseSchema?: Record<string, unknown>;
        deprecated?: boolean;
    }): ApiEndpointRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const count = children.filter(n => n.type === "api-endpoint").length;
        const id = input.id?.trim() || `ep-${count + 1}`;
        const existingIdx = children.findIndex(
            n => n.type === "api-endpoint" && String((n.attrs as Record<string, unknown> | undefined)?.endpointId ?? "") === id,
        );
        const epJson: NodeJSON = {
            type: "api-endpoint",
            attrs: {
                endpointId: id,
                method: input.method,
                path: input.path,
                summary: input.summary ?? "",
                auth: input.auth ?? "bearer",
                requestSchemaJson: JSON.stringify(input.requestSchema ?? {}),
                responseSchemaJson: JSON.stringify(input.responseSchema ?? {}),
                deprecated: Boolean(input.deprecated),
            },
        };
        if (existingIdx >= 0) children[existingIdx] = epJson;
        else children.push(epJson);
        this.replaceChildren(children);
        return this.getSpec().endpoints.find(e => e.id === id)!;
    }

    upsertSchema(input: {id?: string; name: string; fields: ApiSchemaField[]}): ApiComponentSchemaRecord {
        const children = this.readChildren();
        this.ensureHeader(children);
        const id = input.id?.trim() || `schema-${input.name}`;
        const existingIdx = children.findIndex(
            n => n.type === "api-schema" && String((n.attrs as Record<string, unknown> | undefined)?.schemaId ?? "") === id,
        );
        const schemaJson: NodeJSON = {
            type: "api-schema",
            attrs: {
                schemaId: id,
                name: input.name,
                fieldsJson: JSON.stringify(input.fields),
            },
        };
        if (existingIdx >= 0) children[existingIdx] = schemaJson;
        else children.push(schemaJson);
        this.replaceChildren(children);
        return this.getSpec().schemas.find(s => s.id === id)!;
    }

    lint(): UnitLintReport {
        const spec = this.getSpec();
        const issues: LintIssue[] = [];
        const seenRoutes = new Set<string>();

        for (const ep of spec.endpoints) {
            if (!ep.path.startsWith("/")) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "API_INVALID_PATH",
                    location: ep.id,
                    message: `Endpoint path "${ep.path}" must start with "/".`,
                });
            }
            const routeKey = `${ep.method} ${ep.path}`;
            if (seenRoutes.has(routeKey)) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "error",
                    code: "API_DUPLICATE_ROUTE",
                    location: ep.id,
                    message: `Duplicate API route: ${routeKey}.`,
                });
            }
            seenRoutes.add(routeKey);

            if (!ep.summary.trim()) {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "API_MISSING_SUMMARY",
                    location: ep.id,
                    message: `Endpoint ${routeKey} is missing a summary.`,
                });
            }
            if (ep.method !== "GET" && ep.auth === "none") {
                issues.push({
                    unitId: this.unit.id,
                    kind: "doc",
                    severity: "warning",
                    code: "API_UNAUTHENTICATED_MUTATION",
                    location: ep.id,
                    message: `Mutating endpoint ${routeKey} has auth="none".`,
                });
            }
        }

        const errorCount = issues.filter(i => i.severity === "error").length;
        const warningCount = issues.filter(i => i.severity === "warning").length;
        return {
            unitId: this.unit.id,
            kind: "doc",
            ok: errorCount === 0,
            errorCount,
            warningCount,
            issues,
        };
    }

    exportOpenApi(): Record<string, unknown> {
        const spec = this.getSpec();
        const paths: Record<string, Record<string, unknown>> = {};
        for (const ep of spec.endpoints) {
            if (!paths[ep.path]) paths[ep.path] = {};
            paths[ep.path][ep.method.toLowerCase()] = {
                operationId: ep.id,
                summary: ep.summary || `${ep.method} ${ep.path}`,
                ...(ep.deprecated ? {deprecated: true} : {}),
                ...(ep.auth !== "none" ? {security: [{[ep.auth]: []}]} : {}),
                ...(Object.keys(ep.requestSchema).length > 0
                    ? {requestBody: {content: {"application/json": {schema: ep.requestSchema}}}}
                    : {}),
                responses: {
                    "200": {
                        description: "Success",
                        ...(Object.keys(ep.responseSchema).length > 0
                            ? {content: {"application/json": {schema: ep.responseSchema}}}
                            : {}),
                    },
                },
            };
        }

        const schemas: Record<string, unknown> = {};
        for (const s of spec.schemas) {
            const properties: Record<string, unknown> = {};
            const required: string[] = [];
            for (const f of s.fields) {
                properties[f.name] = {
                    type: f.type,
                    ...(f.description ? {description: f.description} : {}),
                };
                if (f.required) required.push(f.name);
            }
            schemas[s.name] = {
                type: "object",
                properties,
                ...(required.length > 0 ? {required} : {}),
            };
        }

        return {
            openapi: "3.1.0",
            info: {
                title: spec.header.title,
                version: spec.header.version,
                ...(spec.header.description ? {description: spec.header.description} : {}),
            },
            servers: [{url: spec.header.baseUrl}],
            paths,
            components: {schemas},
        };
    }
}
