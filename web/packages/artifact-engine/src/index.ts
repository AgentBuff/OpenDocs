/** Transport adapter for the canonical Rust engines, with no JS command interpreter. */
import { parseSnapshot, parseCommitResult, type SnapshotEnvelope, type CommandRecord, type Invalidation } from "@open-office/schema/artifact";
import { parseSpreadsheetGridProjection, type SpreadsheetProjectionRequest, type SpreadsheetGridProjection } from "@open-office/schema/api";
import { loadWasmMindmapEngine } from "@open-office/mindmap-engine";

interface ArtifactEngineBinding {
  applyCommands(snapshotJson: string, commandsJson: string): string;
  projectSpreadsheet(snapshotJson: string, requestJson: string): string;
}
export interface ArtifactEngineChangeSet { revision: number; invalidation: Invalidation; mutations: unknown[]; }
export interface ArtifactEngineResult { changed: boolean; snapshot: SnapshotEnvelope; changeSet: ArtifactEngineChangeSet; }
export type ArtifactEngineCommand = Pick<CommandRecord, "typeId" | "payload"> & Partial<Pick<CommandRecord, "commandId">>;
let bindingPromise: Promise<ArtifactEngineBinding> | null = null;
export function loadArtifactEngine(): Promise<ArtifactEngineBinding> {
  if (!bindingPromise) {
    bindingPromise = import("../wasm/oo_artifact_wasm.js").then(async module => {
      await module.default({ module_or_path: new URL("../wasm/oo_artifact_wasm_bg.wasm", import.meta.url) });
      return module;
    }).catch(error => { bindingPromise = null; throw error; });
  }
  return bindingPromise;
}

function result(value: unknown, original: SnapshotEnvelope): ArtifactEngineResult {
  if (!value || typeof value !== "object") throw new Error("引擎返回无效结果");
  const raw = value as Record<string, unknown>;
  const snapshot = parseSnapshot(raw.snapshot);
  if (snapshot.artifact.artifactId !== original.artifact.artifactId || snapshot.artifact.kind !== original.artifact.kind) throw new Error("引擎返回不同的Artifact");
  const change = raw.changeSet as Record<string, unknown>;
  if (!change || change.revision !== snapshot.artifact.revision || !Array.isArray(change.mutations)) throw new Error("引擎ChangeSet不匹配快照");
  const parsed = parseCommitResult({ protocolVersion: 1, artifactId: snapshot.artifact.artifactId, transactionId: "local-engine-validation", revision: change.revision, invalidation: change.invalidation, mutations: [], events: [] });
  return { changed: raw.changed !== false, snapshot, changeSet: { revision: parsed.revision, invalidation: parsed.invalidation, mutations: change.mutations } };
}

export async function applyArtifactCommands(snapshot: SnapshotEnvelope, commands: readonly ArtifactEngineCommand[]): Promise<ArtifactEngineResult> {
  const validated = parseSnapshot(snapshot);
  const records = commands.map((command, index) => ({ ...command, commandId: command.commandId ?? `local-${index}` }));
  if (validated.artifact.kind === "mindmap") {
    for (const record of records) {
      if (!record.payload || typeof record.payload !== "object" || record.typeId !== `mindmap.${(record.payload as { type?: unknown }).type}`) throw new Error("脑图命令typeId与payload不一致");
    }
    const binding = await loadWasmMindmapEngine();
    const session = binding.loadSnapshot(JSON.stringify(validated));
    try {
      const changeSet: unknown = JSON.parse(session.dispatch(JSON.stringify({ baseRevision: validated.artifact.revision, commands: records.map(record => record.payload) })));
      return result({ snapshot: JSON.parse(session.readSnapshot()), changeSet }, validated);
    } finally { session.free?.(); }
  }
  const binding = await loadArtifactEngine();
  return result(JSON.parse(binding.applyCommands(JSON.stringify(validated), JSON.stringify(records))), validated);
}

export async function projectSpreadsheet(snapshot: SnapshotEnvelope, request: SpreadsheetProjectionRequest): Promise<SpreadsheetGridProjection> {
  const binding = await loadArtifactEngine();
  return parseSpreadsheetGridProjection(JSON.parse(binding.projectSpreadsheet(JSON.stringify(parseSnapshot(snapshot)), JSON.stringify(request))));
}
