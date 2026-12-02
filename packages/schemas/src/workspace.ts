import {createDataSchema} from "@barocss/doc-sync/data";
import {schemaVersion} from "@barocss/doc-sync";
import type {Schema} from "@barocss/doc-sync";

export type OfficeUnitKind = "doc" | "sheet" | "slide" | "board" | "form" | "database" | "notebook" | "spec";

export type ProjectStatus = "discovery" | "planning" | "in_progress" | "launched" | "archived";

export interface ProjectRecord {
    id: string;
    key: string;
    name: string;
    description: string;
    status: ProjectStatus;
    owner: string;
    targetRelease: string;
    color: string;
    primarySpecId?: string;
    defaultDbUnitId?: string;
    defaultSheetUnitId?: string;
    defaultSlideUnitId?: string;
    defaultBoardUnitId?: string;
    constitution?: string[];
    nonGoals?: string[];
    linkedUnitIds: string[];
    createdAt: string;
    updatedAt: string;
}

export interface OfficeUnitMeta {
    id: string;
    kind: OfficeUnitKind;
    title: string;
    folderId: string | null;
    createdAt: string;
    updatedAt: string;
    schemaVersion: string;
}

/**
 * Workspace directory/metadata schema powered by @barocss/doc-sync/data (Client.data).
 * Keeps unit registry, folders, cross-unit links, and AI mission records in CRDT SharedMap/SharedList.
 */
export const WORKSPACE_META_SCHEMA: Schema = createDataSchema();
export const WORKSPACE_META_SCHEMA_VERSION = schemaVersion(WORKSPACE_META_SCHEMA);
