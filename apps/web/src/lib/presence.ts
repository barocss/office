import {useCallback, useEffect, useMemo, useRef, useState} from "react";

export interface PeerPresence {
    peerId: string;
    name: string;
    color: string;
    unitId: string;
    cursor?: {x: number; y: number};
    cell?: {row: number; col: number; ref: string};
    lastSeen: number;
}

const PEER_COLORS = ["#2563eb", "#059669", "#d97706", "#7c3aed", "#db2777", "#0891b2"];
const PEER_NAMES = ["민수", "지연", "현우", "서연", "준호", "유진"];

function createLocalIdentity(): {peerId: string; name: string; color: string} {
    const key = "barocss-office-peer-id";
    let peerId = "";
    try {
        peerId = window.sessionStorage.getItem(key) ?? "";
        if (!peerId) {
            peerId = `peer_${Math.random().toString(36).slice(2, 8)}`;
            window.sessionStorage.setItem(key, peerId);
        }
    } catch {
        peerId = `peer_${Math.random().toString(36).slice(2, 8)}`;
    }
    let hash = 0;
    for (let i = 0; i < peerId.length; i++) hash = (hash * 31 + peerId.charCodeAt(i)) >>> 0;
    return {
        peerId,
        name: PEER_NAMES[hash % PEER_NAMES.length],
        color: PEER_COLORS[hash % PEER_COLORS.length],
    };
}

/**
 * Zero-config real-time collaborator presence across browser tabs on the same origin
 * using BroadcastChannel (automatically cleans up disconnected/stale tabs).
 */
export function useUnitPresence(unitId: string) {
    const identity = useMemo(() => createLocalIdentity(), []);
    const [peersMap, setPeersMap] = useState<Record<string, PeerPresence>>({});
    const channelRef = useRef<BroadcastChannel | null>(null);
    const lastStateRef = useRef<Partial<PeerPresence>>({});
    const lastSentAtRef = useRef(0);

    const postPresence = useCallback(
        (patch: Partial<PeerPresence>, force = false) => {
            const now = Date.now();
            if (!force && now - lastSentAtRef.current < 32) return;
            lastSentAtRef.current = now;
            lastStateRef.current = {...lastStateRef.current, ...patch};
            const payload: PeerPresence = {
                peerId: identity.peerId,
                name: identity.name,
                color: identity.color,
                unitId,
                cursor: lastStateRef.current.cursor,
                cell: lastStateRef.current.cell,
                lastSeen: now,
            };
            try {
                channelRef.current?.postMessage({type: "presence", payload});
            } catch {
                // Ignore closed channel
            }
        },
        [identity, unitId],
    );

    useEffect(() => {
        if (typeof BroadcastChannel === "undefined") return;
        const ch = new BroadcastChannel("barocss-office-presence-v1");
        channelRef.current = ch;

        const onMsg = (ev: MessageEvent) => {
            const data = ev.data as {type?: string; payload?: PeerPresence; peerId?: string} | null;
            if (!data) return;
            if (data.type === "presence" && data.payload && data.payload.peerId !== identity.peerId) {
                const p = data.payload;
                setPeersMap(prev => ({...prev, [p.peerId]: {...p, lastSeen: Date.now()}}));
            } else if (data.type === "leave" && data.peerId) {
                setPeersMap(prev => {
                    const copy = {...prev};
                    delete copy[data.peerId!];
                    return copy;
                });
            } else if (data.type === "hello" && data.peerId !== identity.peerId) {
                postPresence({}, true);
            }
        };

        ch.addEventListener("message", onMsg);
        ch.postMessage({type: "hello", peerId: identity.peerId});
        postPresence({}, true);

        const heartbeat = window.setInterval(() => {
            postPresence({}, true);
            const cutoff = Date.now() - 8000;
            setPeersMap(prev => {
                let changed = false;
                const next: Record<string, PeerPresence> = {};
                for (const [id, p] of Object.entries(prev)) {
                    if (p.lastSeen >= cutoff) next[id] = p;
                    else changed = true;
                }
                return changed ? next : prev;
            });
        }, 2500);

        const onUnload = () => {
            try {
                ch.postMessage({type: "leave", peerId: identity.peerId});
            } catch {
                // Ignore
            }
        };
        window.addEventListener("beforeunload", onUnload);

        return () => {
            window.clearInterval(heartbeat);
            window.removeEventListener("beforeunload", onUnload);
            try {
                ch.postMessage({type: "leave", peerId: identity.peerId});
            } catch {
                // Ignore
            }
            ch.removeEventListener("message", onMsg);
            ch.close();
            channelRef.current = null;
        };
    }, [identity.peerId, postPresence]);

    const broadcastCursor = useCallback(
        (x: number, y: number) => {
            postPresence({cursor: {x, y}});
        },
        [postPresence],
    );

    const broadcastCell = useCallback(
        (row: number, col: number, ref: string) => {
            postPresence({cell: {row, col, ref}}, true);
        },
        [postPresence],
    );

    const peers = useMemo(
        () => Object.values(peersMap).filter(p => p.unitId === unitId),
        [peersMap, unitId],
    );

    const allPeers = useMemo(() => Object.values(peersMap), [peersMap]);

    return {
        self: identity,
        peers,
        allPeers,
        broadcastCursor,
        broadcastCell,
    };
}
