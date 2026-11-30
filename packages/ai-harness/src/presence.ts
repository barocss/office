import type {ModelPath} from "@barocss/doc-sync";
import type {BotActivity, BotCharacter, BotExpression} from "@barocss/doc-sync/sync";
import type {DocUnit} from "@doc-office/workspace-core";

export interface AgentProfile {
    name: string;
    color: string;
    character: BotCharacter;
}

const DEFAULT_AGENT_PROFILE: AgentProfile = {
    name: "AI Co-Author",
    color: "#6366f1",
    character: "fox",
};

const EXPRESSION_FOR_ACTIVITY: Record<BotActivity, BotExpression> = {
    reading: "curious",
    thinking: "thinking",
    editing: "editing",
    done: "happy",
    needs_attention: "concerned",
};

/**
 * Publishes AI agent working state and optional document anchor into doc-sync Presence.
 * Safe in both local mode (no-op) and sync mode (broadcasts to all connected peers).
 */
export class AgentPresenceController {
    private readonly profile: AgentProfile;

    constructor(profile: Partial<AgentProfile> = {}) {
        this.profile = {...DEFAULT_AGENT_PROFILE, ...profile};
    }

    report(
        unit: DocUnit,
        activity: BotActivity,
        options: {path?: ModelPath; focusPath?: ModelPath; expression?: BotExpression} = {},
    ): void {
        if (unit.mode !== "sync") return;
        const anchor = options.path ? unit.client.captureAnchor(options.path) : null;
        const focus = options.focusPath ? unit.client.captureAnchor(options.focusPath) : anchor;
        unit.setPresence({
            name: this.profile.name,
            color: this.profile.color,
            anchor,
            focus,
            character: this.profile.character,
            expression: options.expression ?? EXPRESSION_FOR_ACTIVITY[activity],
            activity,
        });
    }
}
