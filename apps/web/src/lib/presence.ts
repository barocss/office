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
const CUSTOM_NAME_KEY = "barocss-office-peer-name";

function createLocalIdentity(): {peerId: string; name: string; color: string} {
    const key = "barocss-office-peer-id";
    let peerId = "";
    let customName = "";
    try {
        peerId = window.sessionStorage.getItem(key) ?? "";
        if (!peerId) {
            peerId = `peer_${Math.random().toString(36).slice(2, 8)}`;
            window.sessionStorage.setItem(key, peerId);
        }
        customName = window.localStorage.getItem(CUSTOM_NAME_KEY)?.trim() ?? "";
    } catch {
        peerId = `peer_${Math.random().toString(36).slice(2, 8)}`;
    }
    let hash = 0;
    for (let i = 0; i < peerId.length; i++) hash = (hash * 31 + peerId.charCodeAt(i)) >>> 0;
    return {
        peerId,
        name: customName || PEER_NAMES[hash % PEER_NAMES.length],
        color: PEER_COLORS[hash % PEER_COLORS.length],
    };
}

/**
 * Dual-transport real-time collaborator presence:
 * 1. Instant zero-config BroadcastChannel across same-origin tabs
 * 2. Live HTTP/SSE `/api/presence/:unitId` bridge across browsers & devices when connected to sync server
 */
export function useUnitPresence(unitId: string, serverConnected = false, workspaceId?: string) {
    const presenceBase = workspaceId
        ? `/api/w/${encodeURIComponent(workspaceId)}/presence/${encodeURIComponent(unitId)}`
        : `/api/presence/${encodeURIComponent(unitId)}`;
    const baseIdentity = useMemo(() => createLocalIdentity(), []);
    const [displayName, setDisplayNameState] = useState(baseIdentity.name);
    const identity = useMemo(
        () => ({...baseIdentity, name: displayName}),
        [baseIdentity, displayName],
    );

    const [peersMap, setPeersMap] = useState<Record<string, PeerPresence>>({});
    const channelRef = useRef<BroadcastChannel | null>(null);
    const lastStateRef = useRef<Partial<PeerPresence>>({});
    const lastSentAtRef = useRef(0);
    const lastServerPostRef = useRef(0);

    const setDisplayName = useCallback((next: string) => {
        const clean = next.trim().slice(0, 24);
        if (!clean) return;
        setDisplayNameState(clean);
        try {
            window.localStorage.setItem(CUSTOM_NAME_KEY, clean);
        } catch {
            // Ignore storage errors
        }
    }, []);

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
            if (serverConnected && (force || now - lastServerPostRef.current >= 140)) {
                lastServerPostRef.current = now;
                void fetch(presenceBase, {
                    method: "POST",
                    credentials: "include",
                    headers: {"content-type": "application/json"},
                    body: JSON.stringify(payload),
                })
                    .then(r => (r.ok ? r.json() : null))
                    .then((msg: {peers?: PeerPresence[]} | null) => {
                        if (msg && Array.isArray(msg.peers)) {
                            setPeersMap(prev => {
                                const next = {...prev};
                                for (const p of msg.peers!) {
                                    if (p.peerId === identity.peerId) continue;
                                    next[p.peerId] = {...p, lastSeen: Date.now()};
                                }
                                return next;
                            });
                        }
                    })
                    .catch(() => {});
            }
        },
        [identity, unitId, serverConnected, presenceBase],
    );

    // Local same-origin BroadcastChannel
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
            if (serverConnected && typeof navigator.sendBeacon === "function") {
                navigator.sendBeacon(
                    presenceBase,
                    new Blob([JSON.stringify({peerId: identity.peerId, leave: true})], {type: "application/json"}),
                );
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
    }, [identity.peerId, unitId, serverConnected, postPresence]);

    const serverConnectedRef = useRef(serverConnected);
    serverConnectedRef.current = serverConnected;

    // Leave notification on unit switch while still connected (skips post-logout 401 when serverConnected drops to false)
    useEffect(() => {
        if (!serverConnected) return;
        return () => {
            if (!serverConnectedRef.current) return;
            void fetch(presenceBase, {
                method: "POST",
                credentials: "include",
                headers: {"content-type": "application/json"},
                body: JSON.stringify({peerId: identity.peerId, leave: true}),
            }).catch(() => {});
        };
    }, [unitId, serverConnected, identity.peerId, presenceBase]);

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
        setDisplayName,
        broadcastCursor,
        broadcastCell,
    };
}
