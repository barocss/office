# BaroCSS Office Desktop (Tauri 2.0)

Offline-first desktop shell wrapping `apps/web` (`VITE_APP_MODE=app`) with a lightweight Tauri 2.0 Rust backend for native filesystem persistence (`TauriFsStorageAdapter`) and FIFO offline mutation queuing (`OfflineSyncQueue`).

## Prerequisites
- Node.js `>= 22.18`
- Rust toolchain (`rustup`, `cargo`) + Tauri 2.0 CLI (`cargo install tauri-cli --version "^2"`)

## Development
```bash
# 1. Build packages & web app bundle
npm run build && npm run build:web --workspace @doc-office/desktop

# 2. Run desktop unit tests (no Rust toolchain required)
npm run test --workspace @doc-office/desktop

# 3. Launch native Tauri 2.0 desktop window
npm run tauri:dev --workspace @doc-office/desktop
```

## Architecture
- **Frontend**: Reuses `apps/web` (`dist/`) with `VITE_APP_MODE=app`.
- **Local Storage**: `TauriFsStorageAdapter` implements `@barocss/office-core`'s `StorageAdapter` over Tauri IPC commands (`office_kv_get`, `office_kv_set`, `office_kv_delete`, `office_kv_list_keys`), storing workspace snapshots under `$APP_DATA_DIR/workspaces/`.
- **Offline Sync**: `OfflineSyncQueue` durably queues pending edits while offline and replays them in strict FIFO order on reconnect.
