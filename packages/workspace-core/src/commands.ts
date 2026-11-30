export interface CommandContext {
    actor: string;
    source: "user" | "ai" | "system";
    metadata?: Record<string, unknown>;
}

export type CommandHandler<P = unknown, R = unknown> = (
    payload: P,
    ctx: CommandContext,
) => R | Promise<R>;

export type CommandHook = (
    commandId: string,
    payload: unknown,
    ctx: CommandContext,
) => void | Promise<void>;

/**
 * Lightweight CommandBus (Univer-inspired command coordination without heavy DI boilerplate).
 * Both human UI actions and AI Harness executions flow through registered commands.
 */
export class CommandBus {
    private readonly handlers = new Map<string, CommandHandler>();
    private readonly beforeHooks = new Set<CommandHook>();
    private readonly afterHooks = new Set<CommandHook>();

    register<P = unknown, R = unknown>(id: string, handler: CommandHandler<P, R>): () => void {
        if (this.handlers.has(id)) {
            throw new Error(`Command already registered: ${id}`);
        }
        this.handlers.set(id, handler as CommandHandler);
        return () => {
            if (this.handlers.get(id) === (handler as CommandHandler)) {
                this.handlers.delete(id);
            }
        };
    }

    has(id: string): boolean {
        return this.handlers.has(id);
    }

    list(): string[] {
        return [...this.handlers.keys()].sort();
    }

    onBefore(hook: CommandHook): () => void {
        this.beforeHooks.add(hook);
        return () => this.beforeHooks.delete(hook);
    }

    onAfter(hook: CommandHook): () => void {
        this.afterHooks.add(hook);
        return () => this.afterHooks.delete(hook);
    }

    async execute<P = unknown, R = unknown>(
        id: string,
        payload: P,
        ctx: CommandContext,
    ): Promise<R> {
        const handler = this.handlers.get(id);
        if (!handler) {
            throw new Error(`Unknown command: ${id}`);
        }
        for (const hook of this.beforeHooks) {
            await hook(id, payload, ctx);
        }
        const result = (await handler(payload, ctx)) as R;
        for (const hook of this.afterHooks) {
            await hook(id, payload, ctx);
        }
        return result;
    }
}
