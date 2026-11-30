import {defineConfig} from "vite";
import react from "@vitejs/plugin-react";

export default defineConfig({
    base: process.env.VITE_BASE_PATH || "/",
    plugins: [react()],
    server: {
        port: 5175,
        host: "127.0.0.1",
        proxy: {
            "/api": "http://127.0.0.1:5420",
        },
    },
    build: {
        rollupOptions: {
            output: {
                manualChunks(id) {
                    if (id.includes("node_modules/react") || id.includes("node_modules/react-dom") || id.includes("node_modules/scheduler")) {
                        return "vendor-react";
                    }
                    if (id.includes("node_modules/lucide-react")) {
                        return "vendor-icons";
                    }
                    if (id.includes("@barocss/doc-sync")) {
                        return "doc-sync";
                    }
                    if (id.includes("packages/view-doc") || id.includes("@barocss/office-doc")) {
                        return "office-doc";
                    }
                    if (id.includes("packages/view-sheet") || id.includes("@barocss/office-sheet")) {
                        return "office-sheet";
                    }
                    if (id.includes("packages/view-slide") || id.includes("@barocss/office-slide")) {
                        return "office-slide";
                    }
                    if (id.includes("packages/sdk") || id.includes("@barocss/office-sdk")) {
                        return "office-sdk";
                    }
                    return undefined;
                },
            },
        },
    },
});
