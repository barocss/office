import {DocHub, createDataHub} from "@barocss/doc-sync/server";
import type {Schema} from "@barocss/doc-sync";
import type {Outbound, Presence, ServerEvent, Transport} from "@barocss/doc-sync/sync";
import {WORKSPACE_META_SCHEMA} from "@barocss/office-schemas";

/**
 * In-memory Transport bridging a SyncClient directly to a DocHub.
 * Ideal for local multi-actor AI co-authoring, desktop single-process mode, and tests.
 */
export class HubTransport implements Transport {
    private readonly hub: DocHub;
    private readonly actor: string;

    constructor(hub: DocHub, actor: string) {
        this.hub = hub;
        this.actor = actor;
    }

    subscribe(
        since: number,
        onEvent: (event: ServerEvent) => void,
        epoch?: string,
    ): () => void {
        const hello = this.hub.hello(since, epoch);
        const catchup = hello.type === "hello" && hello.snapshot === null ? this.hub.since(since) : [];
        let active = true;
        const unlisten = this.hub.listen(event => {
            if (!active) return;
            onEvent(structuredClone(event));
        });

        queueMicrotask(() => {
            if (!active) return;
            onEvent(structuredClone(hello));
            for (const envelope of catchup) {
                if (!active) return;
                onEvent({type: "change", envelope: structuredClone(envelope)});
            }
        });

        return () => {
            active = false;
            unlisten();
            this.hub.dropPresence(this.actor);
        };
    }

    async send(message: Outbound): Promise<void> {
        if (message.kind === "change") {
            this.hub.submit(message.change);
        } else {
            this.hub.ack(message.ack);
        }
    }

    sendPresence(presence: Presence): void {
        this.hub.setPresence(presence);
    }
}

export interface SyncHubProvider {
    transportFor(unitId: string, actor: string, schema: Schema): Transport;
    hubFor?(unitId: string): DocHub | undefined;
}

/**
 * In-memory hub registry managing one DocHub per unit (plus a DataHub for workspace metadata).
 */
export class InMemoryHubRegistry implements SyncHubProvider {
    private readonly hubs = new Map<string, DocHub>();

    getOrCreateHub(unitId: string, schema: Schema): DocHub {
        let hub = this.hubs.get(unitId);
        if (!hub) {
            hub = schema === WORKSPACE_META_SCHEMA
                ? createDataHub({generation: `gen-${unitId}`})
                : new DocHub({schema, generation: `gen-${unitId}`});
            this.hubs.set(unitId, hub);
        }
        return hub;
    }

    hubFor(unitId: string): DocHub | undefined {
        return this.hubs.get(unitId);
    }

    transportFor(unitId: string, actor: string, schema: Schema): Transport {
        const hub = this.getOrCreateHub(unitId, schema);
        return new HubTransport(hub, actor);
    }
}

export interface PollingHttpTransportOptions {
    /** Optional workspace ID for multi-tenant routing (`/api/w/:wsId/docs/:id/*`). Defaults to `"default"` (`/api/docs/:id/*`). */
    workspaceId?: string;
}

export interface HttpHubProviderOptions {
    /** Optional workspace ID for multi-tenant routing (`/api/w/:wsId/docs/:id/*`). */
    workspaceId?: string;
}

/**
 * HTTP/1.1-safe zero-permanent-socket Transport connecting directly to apps/server
 * (`/api/docs/:id/*` or `/api/w/:wsId/docs/:id/*`).
 * Uses one-shot GET /events + immediate POST /changes + BroadcastChannel cross-tab wakeups so opening
 * dozens of browser tabs never exhausts Chromium's shared 6-connection-per-origin HTTP/1.1 socket pool.
 */
export class PollingHttpTransport implements Transport {
    private readonly unitId: string;
    private readonly actor: string;
    private readonly origin: string;
    readonly workspaceId: string | undefined;
    private currentEpoch: string | undefined;
    private triggerPull: (() => void) | null = null;
    private channel: BroadcastChannel | null = null;

    constructor(
        unitId: string,
        actor: string,
        origin = "",
        options: PollingHttpTransportOptions = {},
    ) {
        this.unitId = unitId;
        this.actor = actor;
        this.origin = origin.replace(/\/+$/, "");
        const trimmedWs = options.workspaceId?.trim();
        this.workspaceId = trimmedWs && trimmedWs !== "default" ? trimmedWs : undefined;
    }

    getEndpointUrl(action: string): string {
        const wsPrefix = this.workspaceId ? `/api/w/${encodeURIComponent(this.workspaceId)}` : "/api";
        return `${this.origin}${wsPrefix}/docs/${encodeURIComponent(this.unitId)}/${action}`;
    }

    private endpoint(action: string): string {
        return this.getEndpointUrl(action);
    }

    subscribe(
        since: number,
        onEvent: (event: ServerEvent) => void,
        epoch?: string,
        schemaVersion?: string,
    ): () => void {
        let active = true;
        let lastSeq = since;
        let initialized = false;
        let inflight = false;
        let pendingPull = false;
        this.currentEpoch = epoch;

        const pull = async (includeHello: boolean): Promise<void> => {
            if (!active) return;
            if (inflight) {
                pendingPull = true;
                return;
            }
            inflight = true;
            try {
                const params = new URLSearchParams();
                params.set("since", String(lastSeq));
                if (includeHello) params.set("hello", "1");
                if (this.currentEpoch) params.set("epoch", this.currentEpoch);
                if (schemaVersion) params.set("schemaVersion", schemaVersion);
                const res = await fetch(`${this.endpoint("events")}?${params.toString()}`, {
                    credentials: "include",
                    cache: "no-store",
                });
                if (!res.ok || !active) return;
                const data = (await res.json()) as {epoch?: string; events?: ServerEvent[]};
                if (!active) return;
                if (data.epoch) this.currentEpoch = data.epoch;
                const events = Array.isArray(data.events) ? data.events : [];
                for (const ev of events) {
                    if (!active) return;
                    if (ev.type === "hello") {
                        initialized = true;
                        if (ev.epoch) this.currentEpoch = ev.epoch;
                        if (ev.snapshot !== null) {
                            lastSeq = Math.max(lastSeq, ev.serverSeq);
                        }
                    } else if (ev.type === "change") {
                        lastSeq = Math.max(lastSeq, ev.envelope.serverSeq);
                    }
                    onEvent(ev);
                }
            } catch {
                // Retry on next poll cycle
            } finally {
                inflight = false;
                if (pendingPull && active) {
                    pendingPull = false;
                    void pull(!initialized);
                }
            }
        };

        this.triggerPull = () => {
            void pull(!initialized);
        };

        if (typeof BroadcastChannel !== "undefined") {
            try {
                const wsScope = this.workspaceId ?? "default";
                const ch = new BroadcastChannel(`barocss-office-sync:${this.origin}:${wsScope}:${this.unitId}`);
                ch.onmessage = () => {
                    if (active) void pull(!initialized);
                };
                this.channel = ch;
            } catch {
                // Ignore unsupported channel environments
            }
        }

        void pull(true);

        const pollMs = 1500;
        const timer = setInterval(() => {
            if (!active) return;
            if (typeof document !== "undefined" && document.visibilityState === "hidden") return;
            void pull(!initialized);
        }, pollMs);

        const onVis = () => {
            if (active && typeof document !== "undefined" && document.visibilityState === "visible") {
                void pull(!initialized);
            }
        };
        if (typeof document !== "undefined") {
            document.addEventListener("visibilitychange", onVis);
        }

        return () => {
            active = false;
            this.triggerPull = null;
            clearInterval(timer);
            if (typeof document !== "undefined") {
                document.removeEventListener("visibilitychange", onVis);
            }
            if (this.channel) {
                try {
                    this.channel.close();
                } catch {
                    // Ignore
                }
                this.channel = null;
            }
        };
    }

    async send(message: Outbound): Promise<void> {
        const action = message.kind === "change" ? "changes" : "ack";
        const body = message.kind === "change" ? message.change : message.ack;
        const headers: Record<string, string> = {"content-type": "application/json"};
        if (this.currentEpoch) headers["x-doc-sync-epoch"] = this.currentEpoch;
        const res = await fetch(this.endpoint(action), {
            method: "POST",
            credentials: "include",
            headers,
            body: JSON.stringify(body),
        });
        if (res.status === 409) {
            this.currentEpoch = undefined;
            this.triggerPull?.();
            return;
        }
        if (res.ok && message.kind === "change") {
            this.triggerPull?.();
            try {
                this.channel?.postMessage({type: "changed", actor: this.actor});
            } catch {
                // Ignore
            }
        }
    }

    sendPresence(presence: Presence): void {
        void fetch(this.endpoint("presence"), {
            method: "POST",
            credentials: "include",
            headers: {"content-type": "application/json"},
            body: JSON.stringify(presence),
        }).catch(() => {});
    }
}

/**
 * Browser HTTP hub provider connecting directly to apps/server (/api/docs/:id/*)
 * with zero persistent SSE socket usage so multi-tab HTTP/1.1 never deadlocks.
 */
export class HttpHubProvider implements SyncHubProvider {
    private readonly origin: string;
    private readonly workspaceId?: string;

    constructor(origin = "", options: HttpHubProviderOptions = {}) {
        this.origin = origin;
        this.workspaceId = options.workspaceId;
    }

    transportFor(unitId: string, actor: string, _schema: Schema): Transport {
        return new PollingHttpTransport(unitId, actor, this.origin, {
            workspaceId: this.workspaceId,
        });
    }
}
