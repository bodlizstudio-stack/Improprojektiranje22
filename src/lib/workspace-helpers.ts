import {
  DEFAULT_QUEUE_SPEED,
  QUEUE_SPEED_MIGRATION_VERSION,
  type QueueSpeedMode,
} from "@/lib/ai/types";

export interface DeskDocumentOrderItem {
  uid: string;
  status: string;
  archivedOffDesk?: boolean;
}

/**
 * Po potrditvi dokumenta izbere naslednji že pregledan (nepotrjen) dokument navzdol
 * po seznamu, pri čemer preskoči dokumente v čakalni vrsti (`queued` / `processing`).
 */
export function findNextDocumentUidAfterConfirm(
  documents: ReadonlyArray<DeskDocumentOrderItem>,
  confirmedUid: string
): string | null {
  const deskDocs = documents.filter((d) => !d.archivedOffDesk);
  const currentIdx = deskDocs.findIndex((d) => d.uid === confirmedUid);

  const isAnalyzedUnconfirmed = (d: DeskDocumentOrderItem) =>
    d.uid !== confirmedUid &&
    d.status !== "confirmed" &&
    d.status !== "queued" &&
    d.status !== "processing";

  for (let i = Math.max(0, currentIdx + 1); i < deskDocs.length; i++) {
    const candidate = deskDocs[i]!;
    if (isAnalyzedUnconfirmed(candidate)) {
      return candidate.uid;
    }
  }

  for (let i = 0; i < Math.max(0, currentIdx); i++) {
    const candidate = deskDocs[i]!;
    if (isAnalyzedUnconfirmed(candidate)) {
      return candidate.uid;
    }
  }

  // Rezervna izbira šele, ko na mizi ni več nobenega že pregledanega nepotrjenega dokumenta
  const isAnyUnconfirmed = (d: DeskDocumentOrderItem) =>
    d.uid !== confirmedUid && d.status !== "confirmed";

  for (let i = Math.max(0, currentIdx + 1); i < deskDocs.length; i++) {
    const candidate = deskDocs[i]!;
    if (isAnyUnconfirmed(candidate)) {
      return candidate.uid;
    }
  }

  for (let i = 0; i < Math.max(0, currentIdx); i++) {
    const candidate = deskDocs[i]!;
    if (isAnyUnconfirmed(candidate)) {
      return candidate.uid;
    }
  }

  return null;
}

/**
 * Oblikuje pretečeni čas obdelave v berljivo obliko (npr. `12 s` ali `1:05`).
 */
export function formatElapsedSeconds(
  startedAt: number,
  now = Date.now()
): string {
  const secs = Math.max(0, Math.floor((now - startedAt) / 1000));
  if (secs < 60) {
    return `${secs} s`;
  }
  const mins = Math.floor(secs / 60);
  const rem = secs % 60;
  return `${mins}:${String(rem).padStart(2, "0")}`;
}

export type BatchTimerStatus = "idle" | "running" | "paused" | "completed";

export interface BatchTimerState {
  status: BatchTimerStatus;
  accumulatedMs: number;
  runningSince: number | null;
  totalDocs: number;
  completedDocs: number;
}

export const INITIAL_BATCH_TIMER_STATE: BatchTimerState = {
  status: "idle",
  accumulatedMs: 0,
  runningSince: null,
  totalDocs: 0,
  completedDocs: 0,
};

/**
 * Izračuna skupni pretečeni čas obdelave paketa v milisekundah.
 */
export function computeBatchElapsedMs(
  state: Pick<BatchTimerState, "status" | "accumulatedMs" | "runningSince">,
  now = Date.now()
): number {
  if (state.status === "running" && state.runningSince !== null) {
    return Math.max(
      0,
      state.accumulatedMs + Math.max(0, now - state.runningSince)
    );
  }
  return Math.max(0, state.accumulatedMs);
}

/**
 * Oblikuje trajanje paketa v berljiv zapis: `42 s`, `3 min 18 s` ali `1 h 02 min 15 s`.
 */
export function formatBatchDuration(ms: number): string {
  const totalSeconds = Math.max(0, Math.floor(ms / 1000));
  if (totalSeconds < 60) {
    return `${totalSeconds} s`;
  }
  if (totalSeconds < 3600) {
    const mins = Math.floor(totalSeconds / 60);
    const secs = totalSeconds % 60;
    return `${mins} min ${secs} s`;
  }
  const hours = Math.floor(totalSeconds / 3600);
  const mins = Math.floor((totalSeconds % 3600) / 60);
  const secs = totalSeconds % 60;
  return `${hours} h ${String(mins).padStart(2, "0")} min ${String(secs).padStart(2, "0")} s`;
}

export function startBatchTimer(
  prev: BatchTimerState,
  now: number,
  totalDocs: number,
  completedDocs: number,
  resetFromZero: boolean
): BatchTimerState {
  if (resetFromZero) {
    return {
      status: "running",
      accumulatedMs: 0,
      runningSince: now,
      totalDocs,
      completedDocs,
    };
  }
  if (prev.status === "running") {
    return {
      ...prev,
      totalDocs,
      completedDocs,
    };
  }
  return {
    status: "running",
    accumulatedMs: prev.accumulatedMs,
    runningSince: now,
    totalDocs,
    completedDocs,
  };
}

export function pauseBatchTimer(
  prev: BatchTimerState,
  now: number
): BatchTimerState {
  if (prev.status !== "running") return prev;
  return {
    ...prev,
    status: "paused",
    accumulatedMs: computeBatchElapsedMs(prev, now),
    runningSince: null,
  };
}

export function resumeBatchTimer(
  prev: BatchTimerState,
  now: number
): BatchTimerState {
  if (prev.status !== "paused") return prev;
  return {
    ...prev,
    status: "running",
    runningSince: now,
  };
}

export function completeBatchTimer(
  prev: BatchTimerState,
  now: number,
  totalDocs?: number,
  completedDocs?: number
): BatchTimerState {
  if (prev.status === "idle") return prev;
  return {
    status: "completed",
    accumulatedMs: computeBatchElapsedMs(prev, now),
    runningSince: null,
    totalDocs: totalDocs ?? prev.totalDocs,
    completedDocs: completedDocs ?? prev.completedDocs,
  };
}

export function resetBatchTimer(): BatchTimerState {
  return { ...INITIAL_BATCH_TIMER_STATE };
}

/**
 * Migrira obstoječo nastavitev hitrosti čakalne vrste iz localStorage na privzeti
 * hitri način za plačljivi API (Tier 1), kadar shranjena nastavitev še nima
 * aktualne različice migracije. Kasnejše ročne izbire uporabnika ostanejo nedotaknjene.
 */
export function migrateWorkspaceQueueSpeed(
  saved:
    | {
        queueSpeed?: unknown;
        queueSpeedMigrationVersion?: unknown;
      }
    | null
    | undefined
): { queueSpeed: QueueSpeedMode; migrated: boolean } {
  const isKnownSpeed = (v: unknown): v is QueueSpeedMode =>
    v === "auto" || v === "fast" || v === "free_safe";

  if (saved?.queueSpeedMigrationVersion === QUEUE_SPEED_MIGRATION_VERSION) {
    if (isKnownSpeed(saved.queueSpeed)) {
      return { queueSpeed: saved.queueSpeed, migrated: false };
    }
    return { queueSpeed: DEFAULT_QUEUE_SPEED, migrated: true };
  }

  if (saved?.queueSpeed === "fast") {
    return { queueSpeed: "fast", migrated: true };
  }

  return { queueSpeed: DEFAULT_QUEUE_SPEED, migrated: true };
}

/**
 * Deterministično dodeli zaporedne, strogo naraščajoče in nepodvojene ID-je
 * za celoten bulk izbor dokumentov brez trkov z obstoječimi dokumenti.
 */
/**
 * Izbere najvišji veljavni `nextId`. Nikoli ne dovoli tihega znižanja na privzetih 70001,
 * kadar ima odjemalec, strežnik ali evidenca že višjo vrednost.
 */
export function resolvePersistentNextId(
  ...candidates: Array<number | null | undefined>
): number {
  let resolved = 1;
  for (const candidate of candidates) {
    if (
      typeof candidate === "number" &&
      Number.isInteger(candidate) &&
      candidate >= 1
    ) {
      resolved = Math.max(resolved, candidate);
    }
  }
  return resolved;
}

export function allocateSequentialBulkIds(
  startNextId: number,
  existingIds: Iterable<number>,
  count: number
): { ids: number[]; nextIdAfter: number } {
  const safeCount = Math.max(0, Math.floor(count));
  const used = new Set<number>();
  let maxExisting = 0;
  for (const id of existingIds) {
    if (Number.isInteger(id) && id >= 1) {
      used.add(id);
      if (id > maxExisting) maxExisting = id;
    }
  }
  const baseStart =
    Number.isInteger(startNextId) && startNextId >= 1 ? startNextId : 70001;
  let candidate = Math.max(baseStart, maxExisting + 1);
  const ids: number[] = [];

  for (let i = 0; i < safeCount; i++) {
    while (used.has(candidate)) {
      candidate += 1;
    }
    ids.push(candidate);
    used.add(candidate);
    candidate += 1;
  }

  return {
    ids,
    nextIdAfter: candidate,
  };
}
