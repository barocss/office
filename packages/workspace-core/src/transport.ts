import {DocHub, createDataHub} from "@barocss/doc-sync/server";
import type {Schema} from "@barocss/doc-sync";
import {HttpTransport} from "@barocss/doc-sync/sync";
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

/**
 * Browser HTTP/SSE hub provider connecting directly to apps/server (/api/docs/:id/*).
 */
export class HttpHubProvider implements SyncHubProvider {
    private readonly origin: string;

    constructor(origin = "") {
        this.origin = origin;
    }

    transportFor(unitId: string, actor: string, _schema: Schema): Transport {
        return new HttpTransport(unitId, actor, this.origin);
    }
}
