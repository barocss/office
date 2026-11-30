import path from "node:path";
import {startOfficeServer} from "./server.ts";

const port = Number(process.env.PORT ?? "5420");
const host = process.env.HOST ?? "127.0.0.1";
const dataDir = process.env.DOC_OFFICE_DATA_DIR
    ? path.resolve(process.env.DOC_OFFICE_DATA_DIR)
    : path.resolve(process.cwd(), ".doc-office-data");

const handle = await startOfficeServer({host, port, dataDir});
console.log(`[doc-office/server] listening on ${handle.url} (data: ${dataDir})`);

const shutdown = async () => {
    await handle.close();
    process.exit(0);
};
process.on("SIGINT", shutdown);
process.on("SIGTERM", shutdown);
