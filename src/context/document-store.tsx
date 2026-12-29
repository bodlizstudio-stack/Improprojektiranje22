"use client";

import React, {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import {
  DEFAULT_GEMINI_MODEL,
  DEFAULT_QUEUE_SPEED,
  HANDWRITING_PRECISION_MODEL,
  isAllowedGeminiModel,
  QUEUE_DELAY_BY_SPEED,
  QUEUE_SPEED_MIGRATION_VERSION,
  type AiProviderMode,
  type AiRuntimeInfo,
  type AiUsageSnapshot,
  type AllowedGeminiModel,
  type ExtractionResult,
  type FieldConfidenceMap,
  type QueueSpeedMode,
} from "@/lib/ai/types";
import {
  checkInvoiceMath,
  computeDatumA,
  computeMesecObracuna,
  DEFAULT_COMPANIES,
  MAIN_COMPANY_CODE,
  remapLegacyCompanyAssignment,
  DEFAULT_FILENAME_RULE,
  deriveDateFields,
  DocumentMetadataSchema,
  FilenameRuleConfigSchema,
  findSuspiciousYearInDescription,
  formatSuspiciousYearWarning,
  GENERIC_HANDWRITING_DESCRIPTION_WARNING,
  getActiveFilenameOptions,
  getCurrencySymbol,
  getTodayIsoDate,
  getTodaySlovenianDate,
  isGenericHandwritingDescription,
  isInvoiceType,
  isoDateToSlovenianDate,
  isOwnCompanyName,
  isValidSlovenianDate,
  migrateCompaniesRegistry,
  normalizeCurrencyCode,
  OWN_COMPANY_RECIPIENT_WARNING,
  replaceUnderscoresWithSpaces,
  sanitizeCompaniesRegistry,
  type CompanyOption,
  type DocumentMetadata,
  type FilenameRuleConfig,
} from "@/lib/schemas/document";
import {
  extractSafeFileExtension,
  getMimeTypeForFileName,
  isAllowedUploadExtension,
  isImageFileName,
  isPdfFileName,
  isTextExtractableFileName,
  MAX_PDF_SIZE_BYTES,
  MAX_PDF_SIZE_MB,
  validateUploadedDocumentBuffer,
} from "@/lib/security/pdf-validator";
import { ZipLimitError } from "@/lib/security/zip-guard";
import { MAX_XLSX_SIZE_BYTES } from "@/lib/security/xlsx-validator";
import type { AuthMode, StorageMode } from "@/lib/runtime-mode";
import {
  clearBrowserTemporaryWorkspaceData,
  clearLinkedExcelFromBrowser,
  deleteBrowserFileBytes,
  getBrowserFileBytes,
  loadLinkedExcelFromBrowser,
  readBrowserLedger,
  readPersistentSettings,
  saveBrowserFileBytes,
  saveBrowserFilesBatch,
  saveLinkedExcelInBrowser,
  writeBrowserLedger,
  writePersistentSettings,
  type BrowserLedgerRecord,
  type PersistentWorkspaceSettings,
} from "@/lib/storage/browser-storage";
import {
  appendRowsToExistingExcelInBrowser,
  formatExcelSizeMb,
  readExistingExcelMetaInBrowser,
  type AppendExcelMethod,
} from "@/lib/client-excel";
import {
  buildRenamedZipArchive,
  type ZipDocumentEntry,
} from "@/lib/zip-builder";
import {
  expandZipArchiveDetailed,
  readFileBytesReliably,
} from "@/lib/upload-reader";
import {
  buildClientLightweightExtractPayload,
  VERCEL_SAFE_UPLOAD_BYTES,
} from "@/lib/client-extract-payload";
import { renderPdfPagesForVision } from "@/lib/pdf-vision-pages";
import { useToast } from "@/context/toast-store";
import {
  allocateSequentialBulkIds,
  resolvePersistentNextId,
  completeBatchTimer,
  computeBatchElapsedMs,
  findNextDocumentUidAfterConfirm,
  formatBatchDuration,
  formatElapsedSeconds,
  INITIAL_BATCH_TIMER_STATE,
  migrateWorkspaceQueueSpeed,
  pauseBatchTimer,
  resetBatchTimer,
  resumeBatchTimer,
  startBatchTimer,
  type BatchTimerState,
  type BatchTimerStatus,
} from "@/lib/workspace-helpers";

export {
  computeBatchElapsedMs,
  findNextDocumentUidAfterConfirm,
  formatBatchDuration,
  formatElapsedSeconds,
  type BatchTimerState,
  type BatchTimerStatus,
};

export type DocumentStatus =
  | "queued"
  | "processing"
  | "review"
  | "warning"
  | "error"
  | "manual"
  | "confirmed";

export interface BulkConfirmErrorItem {
  id: number;
  fileName: string;
  reason: string;
}

export interface BulkConfirmState {
  running: boolean;
  current: number;
  total: number;
  succeeded: number;
  failed: number;
  errors: BulkConfirmErrorItem[];
}

export interface LinkedExcelState {
  file: File | null;
  fileName: string;
  fileSizeBytes: number;
  sheetName: string;
  existingRows: number;
  maxId: number | null;
  nextId: number;
  hasIssueDateColumn?: boolean;
  issueDateColumnHeader?: string | null;
  issueDateColumnLetter?: string | null;
  willAddIssueDateColumn?: boolean;
}

export interface WorkspaceDocument {
  uid: string;
  originalFileName: string;
  file: File | null;
  fileBytes?: Uint8Array | null;
  fileSizeBytes?: number | null;
  previewUrl: string;
  status: DocumentStatus;
  metadata: DocumentMetadata;
  confidence: FieldConfidenceMap;
  missingFields: Array<keyof DocumentMetadata>;
  warnings: string[];
  provider?: AiProviderMode;
  providerLabel?: string;
  extractedTextPreview?: string | null;
  error?: string;
  dbId?: string | null;
  localArchiveRelPath?: string | null;
  archiveState?: "idle" | "saving" | "saved" | "warning";
  archiveSummary?: string;
  archiveWarnings?: string[];
  hasHandwriting?: boolean;
  handwritingNote?: string | null;
  uncertainFields?: Array<keyof DocumentMetadata>;
  processingStartedAt?: number | null;
  processingLabel?: string | null;
  /**
   * Označuje dokument, ki je že potrjen in arhiviran ter skrit z Delovne mize za sprostitev RAM-a,
   * a ostaja na voljo v zavihku Tabela & Izvoz (/evidenca).
   */
  archivedOffDesk?: boolean;
}

export interface ArchiveClearResponse {
  ok: boolean;
  clearedCount?: number;
  nextId?: number;
  backupFileName?: string;
  backupRelPath?: string;
  error?: string;
}

const COMPANIES_MIGRATION_VERSION = 2;

interface SettingsState {
  startingId: number;
  companies: CompanyOption[];
  geminiModel: AllowedGeminiModel;
  queueSpeed: QueueSpeedMode;
  queueSpeedMigrationVersion?: number;
  companiesMigrationVersion?: number;
  renumberUnconfirmed?: boolean;
}

const SETTINGS_STORAGE_KEY = "inpro22_workspace_settings_v1";
const FILENAME_RULE_STORAGE_KEY = "inpro22_filename_rule_v1";

const DEFAULT_CONFIDENCE: FieldConfidenceMap = {
  datumPrejema: "medium",
  datumDokumenta: "medium",
  mesecObracuna: "medium",
  vrstaDokumenta: "medium",
  podjetje: "medium",
  sifraPodjetja: "medium",
  stInterneFakture: "high",
  stDobaviteljeveFakture: "high",
  naslovnik: "low",
  vrstaStoritve: "low",
  neto: "medium",
  ddv: "medium",
  bruto: "medium",
  valuta: "high",
  placano: "high",
  zalozenaSredstva: "high",
};

export interface ArchiveInfo {
  configuredValue: string;
  resolvedPath: string;
  envVar: "DRIVE_ARCHIVE_DIR" | "LOCAL_ARCHIVE_DIR" | "default";
  driveArchiveActive: boolean;
  ledgerPath: string;
}

export interface QueueProgressState {
  active: boolean;
  total: number;
  completed: number;
  pending: number;
  paused: boolean;
  cooldownSeconds: number;
  currentDelayMs: number;
  currentFileName: string | null;
  currentProcessingStartedAt: number | null;
  batchTimer: BatchTimerState;
  batchSummaryDismissed: boolean;
}

interface DocumentStoreContextValue {
  documents: WorkspaceDocument[];
  selectedUid: string | null;
  selectedDocument: WorkspaceDocument | null;
  confirmedDocuments: WorkspaceDocument[];
  startingId: number;
  nextId: number;
  companies: CompanyOption[];
  geminiModel: AllowedGeminiModel;
  queueSpeed: QueueSpeedMode;
  aiInfo: AiRuntimeInfo;
  aiUsage: AiUsageSnapshot | null;
  refreshAiUsage: (modelOverride?: AllowedGeminiModel) => Promise<void>;
  updateAiUsageSettings: (patch: {
    dailyRequestLimit?: number | null;
    resetToday?: boolean;
  }) => Promise<void>;
  archiveInfo: ArchiveInfo | null;
  storageMode: StorageMode;
  authMode: AuthMode;
  maxUploadMb: number;
  userEmail: string;
  uploadError: string | null;
  setUploadError: (msg: string | null) => void;
  linkedExcel: LinkedExcelState | null;
  linkingExcel: boolean;
  linkedExcelError: string | null;
  setLinkedExcelError: (msg: string | null) => void;
  importExistingExcel: (file: File) => Promise<number | null>;
  clearLinkedExcel: () => void;
  appendingToLinkedExcel: boolean;
  excelOperationLabel: string | null;
  exportDocumentsToLinkedExcel: (targetDocs?: WorkspaceDocument[]) => Promise<{
    ok: boolean;
    error?: string;
    count?: number;
    fileName?: string;
    method?: AppendExcelMethod;
    warning?: string;
  }>;
  appendConfirmedRowsToLinkedExcel: () => Promise<{
    ok: boolean;
    error?: string;
    count?: number;
    fileName?: string;
    method?: AppendExcelMethod;
    warning?: string;
  }>;
  batchReceiptDateIso: string;
  batchReceiptDateSlovenian: string;
  useUniformBatchDate: boolean;
  setBatchReceiptDateIso: (isoDate: string) => void;
  setUseUniformBatchDate: (enabled: boolean) => void;
  applyBatchDateToUnconfirmed: () => number;
  selectDocument: (uid: string) => void;
  uploadFiles: (files: File[]) => Promise<void>;
  reanalyzeDocument: (
    uid: string,
    options?: {
      modelOverride?: AllowedGeminiModel;
      handwritingMode?: boolean;
      forceVision?: boolean;
    }
  ) => Promise<void>;
  updateDocumentMetadata: (uid: string, patch: Partial<DocumentMetadata>) => void;
  confirmDocument: (uid: string) => { ok: boolean; error?: string };
  saveConfirmedDocumentChanges: (
    uid: string,
    nextMetadata: DocumentMetadata
  ) => Promise<{ ok: boolean; error?: string; warnings?: string[] }>;
  bulkConfirmState: BulkConfirmState | null;
  confirmAllDocuments: (options?: { onlyComplete?: boolean }) => Promise<void>;
  dismissBulkConfirmSummary: () => void;
  zipExporting: boolean;
  zipExportError: string | null;
  setZipExportError: (msg: string | null) => void;
  downloadWorkspaceZip: () => Promise<{
    ok: boolean;
    fileName?: string;
    count?: number;
    error?: string;
  }>;
  removeDocument: (uid: string) => void;
  clearConfirmedFromDesk: () => number;
  clearAllDocuments: () => void;
  clearBrowserWorkspaceOnLogout: () => Promise<void>;
  archiveClearLedger: () => Promise<ArchiveClearResponse>;
  updateSettings: (next: SettingsState) => number;
  updateCompaniesRegistry: (nextCompanies: CompanyOption[]) => void;
  importWorkspaceBackup: (payload: {
    startingId?: number;
    nextId?: number;
    companies?: CompanyOption[];
    geminiModel?: AllowedGeminiModel;
    queueSpeed?: QueueSpeedMode;
    filenameRule?: FilenameRuleConfig;
    confirmedDocuments?: Array<{
      id?: string;
      originalFileName: string;
      metadata: DocumentMetadata;
      fileSizeBytes?: number | null;
    }>;
  }) => { ok: boolean; importedDocs: number };
  filenameRule: FilenameRuleConfig;
  updateFilenameRule: (next: FilenameRuleConfig) => void;
  resetFilenameRule: () => void;
  queueProgress: QueueProgressState;
  pauseQueue: () => void;
  resumeQueue: () => void;
  dismissBatchTimerSummary: () => void;
}

const DocumentStoreContext = createContext<DocumentStoreContextValue | null>(
  null
);

export function getDocumentAttentionReason(
  doc: WorkspaceDocument,
  companies?: CompanyOption[]
): string | null {
  if (doc.status === "error") {
    return doc.error || "Napaka pri AI obdelavi";
  }
  if (doc.status === "manual") {
    return "Ročni vnos";
  }
  if (isOwnCompanyName(doc.metadata.naslovnik, companies)) {
    return "V polju Naslovnik je lastno podjetje";
  }
  if (doc.metadata.naslovnik.trim().toUpperCase() === "NEZNANO") {
    return "Naslovnik je NEZNANO";
  }
  const suspiciousYear = findSuspiciousYearInDescription(
    doc.metadata.vrstaStoritve,
    doc.metadata.datumPrejema
  );
  if (suspiciousYear !== null) {
    return formatSuspiciousYearWarning(suspiciousYear);
  }
  if (
    isGenericHandwritingDescription(
      doc.metadata.vrstaDokumenta,
      doc.metadata.vrstaStoritve
    )
  ) {
    return GENERIC_HANDWRITING_DESCRIPTION_WARNING;
  }
  if (doc.missingFields.length > 0) {
    return "Manjkajoče obvezno polje";
  }
  const syncedDates = deriveDateFields(doc.metadata.datumPrejema);
  const parsed = DocumentMetadataSchema.safeParse({
    ...doc.metadata,
    ...syncedDates,
    naslovnik: doc.metadata.naslovnik.trim().toUpperCase(),
    vrstaStoritve: doc.metadata.vrstaStoritve.trim().toUpperCase(),
  });
  if (!parsed.success) {
    return parsed.error.issues[0]?.message ?? "Manjkajoče obvezno polje";
  }
  return null;
}

function evaluateDocumentStatus(
  metadata: DocumentMetadata,
  missingFields: Array<keyof DocumentMetadata>,
  warnings: string[],
  alreadyConfirmed: boolean,
  uncertainFields: Array<keyof DocumentMetadata> = [],
  isManualFile = false
): DocumentStatus {
  const mathCheck = checkInvoiceMath(metadata.neto, metadata.ddv, metadata.bruto);
  const parsed = DocumentMetadataSchema.safeParse(metadata);

  if (alreadyConfirmed && parsed.success && mathCheck.valid) {
    return "confirmed";
  }
  if (isManualFile) {
    return parsed.success && mathCheck.valid ? "review" : "manual";
  }
  if (
    !mathCheck.valid ||
    missingFields.length > 0 ||
    uncertainFields.length > 0 ||
    warnings.length > 0 ||
    !parsed.success
  ) {
    return "warning";
  }
  return "review";
}

export function DocumentStoreProvider({
  children,
  initialStorageMode = "local",
  initialAuthMode = "password",
  initialMaxUploadMb = MAX_PDF_SIZE_MB,
}: {
  children: React.ReactNode;
  initialStorageMode?: StorageMode;
  initialAuthMode?: AuthMode;
  initialMaxUploadMb?: number;
}) {
  const { showToast } = useToast();
  const [allDocuments, setAllDocuments] = useState<WorkspaceDocument[]>([]);
  const [selectedUid, setSelectedUid] = useState<string | null>(null);
  const [startingId, setStartingId] = useState<number>(70001);
  const [nextId, setNextId] = useState<number>(70001);
  const [companies, setCompanies] = useState<CompanyOption[]>(DEFAULT_COMPANIES);
  const [geminiModel, setGeminiModel] =
    useState<AllowedGeminiModel>(DEFAULT_GEMINI_MODEL);
  const [queueSpeed, setQueueSpeed] = useState<QueueSpeedMode>(DEFAULT_QUEUE_SPEED);
  const [queueProgress, setQueueProgress] = useState<QueueProgressState>({
    active: false,
    total: 0,
    completed: 0,
    pending: 0,
    paused: false,
    cooldownSeconds: 0,
    currentDelayMs: QUEUE_DELAY_BY_SPEED.auto,
    currentFileName: null,
    currentProcessingStartedAt: null,
    batchTimer: INITIAL_BATCH_TIMER_STATE,
    batchSummaryDismissed: false,
  });
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [linkedExcel, setLinkedExcel] = useState<LinkedExcelState | null>(null);
  const [linkingExcel, setLinkingExcel] = useState<boolean>(false);
  const [linkedExcelError, setLinkedExcelError] = useState<string | null>(null);
  const [appendingToLinkedExcel, setAppendingToLinkedExcel] = useState(false);
  const [excelOperationLabel, setExcelOperationLabel] = useState<string | null>(
    null
  );
  const linkedExcelBytesRef = useRef<Uint8Array | null>(null);
  const [batchReceiptDateIso, setBatchReceiptDateIsoState] = useState<string>(
    () => getTodayIsoDate()
  );
  const [useUniformBatchDate, setUseUniformBatchDateState] =
    useState<boolean>(true);
  const [userEmail, setUserEmail] = useState<string>("");
  const [archiveInfo, setArchiveInfo] = useState<ArchiveInfo | null>(null);
  const [storageMode, setStorageMode] = useState<StorageMode>(initialStorageMode);
  const [authMode, setAuthMode] = useState<AuthMode>(initialAuthMode);
  const [maxUploadMb, setMaxUploadMb] = useState<number>(initialMaxUploadMb);
  const [filenameRule, setFilenameRule] = useState<FilenameRuleConfig>(
    DEFAULT_FILENAME_RULE
  );
  const [aiInfo, setAiInfo] = useState<AiRuntimeInfo>({
    mode: "mock",
    configuredMode: "mock",
    label: "Testni način",
  });
  const [aiUsage, setAiUsage] = useState<AiUsageSnapshot | null>(null);
  const [bulkConfirmState, setBulkConfirmState] =
    useState<BulkConfirmState | null>(null);
  const [zipExporting, setZipExporting] = useState<boolean>(false);
  const [zipExportError, setZipExportError] = useState<string | null>(null);

  const bulkConfirmLockRef = useRef<boolean>(false);
  const nextIdRef = useRef<number>(70001);
  const persistedNextIdRef = useRef<number>(70001);
  const urlsRef = useRef<Set<string>>(new Set());
  const queueRef = useRef<
    Array<{
      uid: string;
      file: File;
      fileBytes?: Uint8Array;
      modelOverride?: AllowedGeminiModel;
      retryCount?: number;
      handwritingMode?: boolean;
      forceVision?: boolean;
      pageImages?: Array<{ mimeType: string; bytes: Uint8Array; fileName: string }>;
      processingLabel?: string;
    }>
  >([]);
  const queueRunningRef = useRef<boolean>(false);
  const queuePausedRef = useRef<boolean>(false);
  const adaptiveDelayMsRef = useRef<number>(QUEUE_DELAY_BY_SPEED.auto);
  const consecutiveSuccessRef = useRef<number>(0);
  const batchTotalRef = useRef<number>(0);
  const batchCompletedRef = useRef<number>(0);
  const cooldownSecondsRef = useRef<number>(0);
  const currentFileNameRef = useRef<string | null>(null);
  const currentProcessingStartedAtRef = useRef<number | null>(null);
  const batchTimerRef = useRef<BatchTimerState>({
    ...INITIAL_BATCH_TIMER_STATE,
  });
  const batchSummaryDismissedRef = useRef<boolean>(false);
  const cancelledUidsRef = useRef<Set<string>>(new Set());
  const companiesRef = useRef<CompanyOption[]>(DEFAULT_COMPANIES);
  const geminiModelRef = useRef<AllowedGeminiModel>(DEFAULT_GEMINI_MODEL);
  const queueSpeedRef = useRef<QueueSpeedMode>(DEFAULT_QUEUE_SPEED);
  const allDocumentsRef = useRef<WorkspaceDocument[]>([]);
  const batchReceiptDateIsoRef = useRef<string>(batchReceiptDateIso);
  const useUniformBatchDateRef = useRef<boolean>(true);
  const filenameRuleRef = useRef<FilenameRuleConfig>(DEFAULT_FILENAME_RULE);
  const storageModeRef = useRef<StorageMode>(initialStorageMode);
  const maxUploadMbRef = useRef<number>(initialMaxUploadMb);
  const hasHydratedSettingsRef = useRef<boolean>(false);

  const persistSettingsSnapshot = useCallback(
    (
      patch?: Partial<
        Omit<PersistentWorkspaceSettings, "version" | "updatedAt">
      >,
      options?: { syncServer?: boolean }
    ): PersistentWorkspaceSettings | null => {
      if (!hasHydratedSettingsRef.current) return null;
      const merged = {
        nextId: patch?.nextId ?? nextIdRef.current,
        companies: patch?.companies ?? companiesRef.current,
        geminiModel: patch?.geminiModel ?? geminiModelRef.current,
        queueSpeed: patch?.queueSpeed ?? queueSpeedRef.current,
        namingRule: patch?.namingRule ?? filenameRuleRef.current,
      };
      const saved = writePersistentSettings(merged);
      if (
        options?.syncServer !== false &&
        storageModeRef.current === "local"
      ) {
        void fetch("/api/settings", {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(merged),
        }).catch(() => {});
      }
      return saved;
    },
    []
  );

  useEffect(() => {
    companiesRef.current = companies;
  }, [companies]);

  useEffect(() => {
    geminiModelRef.current = geminiModel;
  }, [geminiModel]);

  useEffect(() => {
    queueSpeedRef.current = queueSpeed;
  }, [queueSpeed]);

  useEffect(() => {
    allDocumentsRef.current = allDocuments;
  }, [allDocuments]);

  useEffect(() => {
    batchReceiptDateIsoRef.current = batchReceiptDateIso;
  }, [batchReceiptDateIso]);

  useEffect(() => {
    useUniformBatchDateRef.current = useUniformBatchDate;
  }, [useUniformBatchDate]);

  useEffect(() => {
    filenameRuleRef.current = filenameRule;
  }, [filenameRule]);

  useEffect(() => {
    let hasSavedGeminiModel = false;
    const {
      settings: hydratedSettings,
      foundInStorage,
    } = readPersistentSettings();

    // Najprej sinhrono napolni vse ref-e in React state iz trajnega ključa `inpro_persistent_settings_v1`
    nextIdRef.current = hydratedSettings.nextId;
    persistedNextIdRef.current = hydratedSettings.nextId;
    setStartingId(hydratedSettings.nextId);
    setNextId(hydratedSettings.nextId);

    companiesRef.current = hydratedSettings.companies;
    setCompanies(hydratedSettings.companies);

    geminiModelRef.current = hydratedSettings.geminiModel;
    setGeminiModel(hydratedSettings.geminiModel);
    if (foundInStorage) {
      hasSavedGeminiModel = true;
    }

    queueSpeedRef.current = hydratedSettings.queueSpeed;
    setQueueSpeed(hydratedSettings.queueSpeed);
    adaptiveDelayMsRef.current =
      QUEUE_DELAY_BY_SPEED[hydratedSettings.queueSpeed] ??
      QUEUE_DELAY_BY_SPEED.auto;

    filenameRuleRef.current = hydratedSettings.namingRule;
    setFilenameRule(hydratedSettings.namingRule);

    // Šele zdaj je dovoljeno pisanje v `localStorage` (nikoli ne zapiši začetnega `70001` pred branjem!)
    hasHydratedSettingsRef.current = true;

    let cancelled = false;

    fetch("/api/auth/me")
      .then((res) => (res.ok ? res.json() : null))
      .then((data) => {
        if (cancelled) return;
        if (data?.user?.email) setUserEmail(data.user.email);
        if (data?.archive) setArchiveInfo(data.archive);
        if (data?.aiUsage) setAiUsage(data.aiUsage as AiUsageSnapshot);
        if (data?.ai) {
          setAiInfo(data.ai);
          if (
            !hasSavedGeminiModel &&
            typeof data.ai.model === "string" &&
            isAllowedGeminiModel(data.ai.model)
          ) {
            setGeminiModel(data.ai.model);
            geminiModelRef.current = data.ai.model;
          } else if (hasSavedGeminiModel) {
            fetch(
              `/api/ai-usage?model=${encodeURIComponent(
                geminiModelRef.current
              )}`
            )
              .then((r) => (r.ok ? r.json() : null))
              .then((u) => {
                if (!cancelled && u?.usage) {
                  setAiUsage(u.usage as AiUsageSnapshot);
                }
              })
              .catch(() => {});
          }
        }
      })
      .catch(() => {});

    const hydrateLocalModeDocuments = () => {
      Promise.all([
        fetch("/api/settings")
          .then((res) => (res.ok ? res.json() : null))
          .catch(() => null),
        fetch("/api/documents")
          .then((res) => (res.ok ? res.json() : null))
          .catch(() => null),
      ]).then(
        ([settingsRes, data]: [
          {
            storageMode?: StorageMode;
            exists?: boolean;
            settings?: PersistentWorkspaceSettings | null;
          } | null,
          {
            documents?: unknown[];
            nextId?: number | null;
          } | null,
        ]) => {
          if (cancelled) return;

          const docsArray = Array.isArray(data?.documents)
            ? (data!.documents as Array<{
                id: string;
                docId: number;
                datumA: string;
                datumPrejema: string;
                datumDokumenta?: string;
                mesecObracuna: string;
                vrstaDokumenta: DocumentMetadata["vrstaDokumenta"];
                podjetje: string;
                sifraPodjetja: string;
                stInterneFakture: string;
                stDobaviteljeveFakture: string;
                naslovnik: string;
                vrstaStoritve: string;
                neto: number | null;
                ddv: number | null;
                bruto: number | null;
                valuta?: DocumentMetadata["valuta"];
                placano: DocumentMetadata["placano"];
                zalozenaSredstva: DocumentMetadata["zalozenaSredstva"];
                vkljuciVTerminskiPlan?: boolean;
                imeDatotekePoMeri?: string;
                originalFileName: string;
                fileExtension?: string;
                fileSizeBytes?: number | null;
                localArchiveRelPath: string | null;
              }>)
            : [];

          const maxConfirmedDocId = docsArray.reduce(
            (max, rec) =>
              Number.isInteger(rec.docId) ? Math.max(max, rec.docId) : max,
            0
          );

          if (settingsRes?.exists && settingsRes.settings) {
            const srv = settingsRes.settings;
            // Nikoli ne znižaj `nextId`: odjemalec (localStorage) ima prednost, če je višji od strežnika.
            const resolvedNextId = resolvePersistentNextId(
              nextIdRef.current,
              persistedNextIdRef.current,
              srv.nextId,
              maxConfirmedDocId >= 1 ? maxConfirmedDocId + 1 : 0
            );
            nextIdRef.current = resolvedNextId;
            persistedNextIdRef.current = resolvedNextId;
            setStartingId(resolvedNextId);
            setNextId(resolvedNextId);

            const clientCompanies = companiesRef.current;
            const serverCompanies =
              Array.isArray(srv.companies) && srv.companies.length > 0
                ? sanitizeCompaniesRegistry(srv.companies)
                : [];
            const mergedCompanies = sanitizeCompaniesRegistry([
              ...serverCompanies,
              ...clientCompanies.filter(
                (clientCompany) =>
                  !serverCompanies.some(
                    (serverCompany) =>
                      serverCompany.code.trim().toUpperCase() ===
                      clientCompany.code.trim().toUpperCase()
                  )
              ),
            ]);
            if (mergedCompanies.length > 0) {
              companiesRef.current = mergedCompanies;
              setCompanies(mergedCompanies);
            }
            if (isAllowedGeminiModel(srv.geminiModel)) {
              geminiModelRef.current = srv.geminiModel;
              setGeminiModel(srv.geminiModel);
            }
            queueSpeedRef.current = srv.queueSpeed;
            setQueueSpeed(srv.queueSpeed);
            adaptiveDelayMsRef.current =
              QUEUE_DELAY_BY_SPEED[srv.queueSpeed] ?? QUEUE_DELAY_BY_SPEED.auto;
            if (srv.namingRule) {
              const parsedRule = FilenameRuleConfigSchema.safeParse(
                srv.namingRule
              );
              if (parsedRule.success) {
                filenameRuleRef.current = parsedRule.data;
                setFilenameRule(parsedRule.data);
              }
            }
            persistSettingsSnapshot(
              {
                nextId: resolvedNextId,
                companies: companiesRef.current,
                geminiModel: geminiModelRef.current,
                queueSpeed: queueSpeedRef.current,
                namingRule: filenameRuleRef.current,
              },
              { syncServer: resolvedNextId > srv.nextId }
            );
          } else {
            const serverLedgerNext =
              typeof data?.nextId === "number" && data.nextId >= 1
                ? data.nextId
                : 0;
            const resolvedNextId = resolvePersistentNextId(
              nextIdRef.current,
              persistedNextIdRef.current,
              serverLedgerNext,
              maxConfirmedDocId >= 1 ? maxConfirmedDocId + 1 : 0
            );
            nextIdRef.current = resolvedNextId;
            persistedNextIdRef.current = resolvedNextId;
            setStartingId(resolvedNextId);
            setNextId(resolvedNextId);
            persistSettingsSnapshot(
              { nextId: resolvedNextId },
              { syncServer: true }
            );
          }

          if (docsArray.length > 0) {
            const hydrated: WorkspaceDocument[] = docsArray.map((rec) => ({
              uid: rec.id,
              originalFileName: rec.originalFileName,
              file: null,
              fileSizeBytes: rec.fileSizeBytes ?? null,
              previewUrl: `/api/documents/${encodeURIComponent(rec.id)}/pdf`,
              status: "confirmed",
              metadata: {
                id: rec.docId,
                datumA: rec.datumA,
                datumPrejema: rec.datumPrejema,
                datumDokumenta: rec.datumDokumenta ?? "",
                mesecObracuna: rec.mesecObracuna,
                vrstaDokumenta: rec.vrstaDokumenta,
                podjetje: rec.podjetje,
                sifraPodjetja: rec.sifraPodjetja,
                stInterneFakture: rec.stInterneFakture,
                stDobaviteljeveFakture: rec.stDobaviteljeveFakture,
                naslovnik: rec.naslovnik,
                vrstaStoritve: rec.vrstaStoritve,
                neto: rec.neto,
                ddv: rec.ddv,
                bruto: rec.bruto,
                valuta: normalizeCurrencyCode(rec.valuta),
                placano: rec.placano,
                zalozenaSredstva: rec.zalozenaSredstva,
                vkljuciVTerminskiPlan: Boolean(rec.vkljuciVTerminskiPlan),
                imeDatotekePoMeri: rec.imeDatotekePoMeri ?? "",
                fileExtension:
                  rec.fileExtension ||
                  extractSafeFileExtension(rec.originalFileName) ||
                  ".pdf",
              },
              confidence: {
                datumPrejema: "high",
                datumDokumenta: "high",
                mesecObracuna: "high",
                vrstaDokumenta: "high",
                podjetje: "high",
                sifraPodjetja: "high",
                stInterneFakture: "high",
                stDobaviteljeveFakture: "high",
                naslovnik: "high",
                vrstaStoritve: "high",
                neto: "high",
                ddv: "high",
                bruto: "high",
                valuta: "high",
                placano: "high",
                zalozenaSredstva: "high",
              },
              missingFields: [],
              warnings: [],
              dbId: rec.id,
              localArchiveRelPath: rec.localArchiveRelPath,
              archiveState: "saved",
              archiveSummary: "Shranjeno lokalno",
              archiveWarnings: [],
              archivedOffDesk: true,
            }));

            setAllDocuments((prev) => {
              const existingIds = new Set(prev.map((d) => d.metadata.id));
              const toPrepend = hydrated.filter(
                (h) => !existingIds.has(h.metadata.id)
              );
              return [...toPrepend, ...prev];
            });
          }
        }
      );
    };

    const hydrateBrowserModeDocuments = () => {
      void (async () => {
        const storedExcel = await loadLinkedExcelFromBrowser();
        if (cancelled || !storedExcel) return;
        linkedExcelBytesRef.current = storedExcel.bytes;
        const restoredFile = new File(
          [storedExcel.bytes.slice()],
          storedExcel.meta.fileName,
          {
            type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          }
        );
        const restoredNextId = Math.max(
          nextIdRef.current,
          storedExcel.meta.nextId
        );
        setLinkedExcel({
          file: restoredFile,
          fileName: storedExcel.meta.fileName,
          fileSizeBytes: storedExcel.bytes.byteLength,
          sheetName: storedExcel.meta.sheetName,
          existingRows: storedExcel.meta.existingRows,
          maxId: storedExcel.meta.maxId,
          nextId: restoredNextId,
          hasIssueDateColumn: storedExcel.meta.hasIssueDateColumn,
          issueDateColumnHeader: storedExcel.meta.issueDateColumnHeader,
          issueDateColumnLetter: storedExcel.meta.issueDateColumnLetter,
          willAddIssueDateColumn: storedExcel.meta.willAddIssueDateColumn,
        });
      })();

      const ledger = readBrowserLedger();
      // V načinu `browser` nikoli ne znižaj ali prepiši `nextId` iz `inpro_persistent_settings_v1`;
      // povečaj ga samo, če v `ledger.documents` obstajajo dokumenti z višjim ID-jem.
      if (ledger.documents.length > 0) {
        const maxDocId = ledger.documents.reduce(
          (max, rec) =>
            Number.isInteger(rec.docId) ? Math.max(max, rec.docId) : max,
          0
        );
        if (maxDocId >= 1 && maxDocId + 1 > nextIdRef.current) {
          const bumped = maxDocId + 1;
          nextIdRef.current = bumped;
          persistedNextIdRef.current = bumped;
          setStartingId(bumped);
          setNextId(bumped);
          persistSettingsSnapshot({ nextId: bumped }, { syncServer: false });
        }
      }

      if (ledger.documents.length === 0) return;

      const hydrated: WorkspaceDocument[] = ledger.documents.map((rec) => ({
        uid: rec.id,
        originalFileName: rec.originalFileName,
        file: null,
        fileBytes: null,
        fileSizeBytes: rec.fileSizeBytes ?? null,
        previewUrl: "",
        status: "confirmed",
        metadata: {
          ...rec.metadata,
          id: rec.docId,
          datumDokumenta: rec.metadata.datumDokumenta ?? "",
          valuta: normalizeCurrencyCode(rec.metadata.valuta),
          vkljuciVTerminskiPlan: Boolean(rec.metadata.vkljuciVTerminskiPlan),
          fileExtension:
            rec.metadata.fileExtension ||
            extractSafeFileExtension(rec.originalFileName) ||
            ".pdf",
        },
        confidence: {
          datumPrejema: "high",
          datumDokumenta: "high",
          mesecObracuna: "high",
          vrstaDokumenta: "high",
          podjetje: "high",
          sifraPodjetja: "high",
          stInterneFakture: "high",
          stDobaviteljeveFakture: "high",
          naslovnik: "high",
          vrstaStoritve: "high",
          neto: "high",
          ddv: "high",
          bruto: "high",
          valuta: "high",
          placano: "high",
          zalozenaSredstva: "high",
        },
        missingFields: [],
        warnings: [],
        extractedTextPreview: rec.extractedTextPreview ?? null,
        dbId: null,
        localArchiveRelPath: null,
        archiveState: "saved",
        archiveSummary: "Shranjeno v brskalniku",
        archiveWarnings: [],
        archivedOffDesk: rec.archivedOffDesk ?? true,
      }));

      setAllDocuments((prev) => {
        const existingUids = new Set(prev.map((d) => d.uid));
        const toPrepend = hydrated.filter((h) => !existingUids.has(h.uid));
        return [...toPrepend, ...prev];
      });

      void (async () => {
        for (const rec of ledger.documents) {
          if (cancelled) return;
          const stored = await getBrowserFileBytes(rec.id);
          if (cancelled || !stored) continue;
          const restoredFile = new File([stored.bytes.slice()], stored.fileName, {
            type:
              stored.mimeType || getMimeTypeForFileName(stored.fileName),
          });
          const restoredUrl = URL.createObjectURL(restoredFile);
          urlsRef.current.add(restoredUrl);
          setAllDocuments((prev) =>
            prev.map((doc) => {
              if (doc.uid !== rec.id) return doc;
              if (doc.previewUrl.startsWith("blob:")) {
                URL.revokeObjectURL(doc.previewUrl);
                urlsRef.current.delete(doc.previewUrl);
              }
              return {
                ...doc,
                file: restoredFile,
                fileBytes: stored.bytes,
                fileSizeBytes: stored.bytes.byteLength,
                previewUrl: restoredUrl,
              };
            })
          );
        }
      })();
    };

    fetch("/api/auth/mode", { cache: "no-store" })
      .then((res) => (res.ok ? res.json() : null))
      .then(
        (
          modeData: {
            authMode?: AuthMode;
            storageMode?: StorageMode;
            maxUploadMb?: number;
          } | null
        ) => {
          if (cancelled) return;
          const resolvedAuth: AuthMode =
            modeData?.authMode === "code" ? "code" : "password";
          const resolvedStorage: StorageMode =
            modeData?.storageMode === "browser" ? "browser" : "local";
          const resolvedMaxMb =
            typeof modeData?.maxUploadMb === "number" &&
            modeData.maxUploadMb > 0
              ? modeData.maxUploadMb
              : MAX_PDF_SIZE_MB;

          setAuthMode(resolvedAuth);
          setStorageMode(resolvedStorage);
          storageModeRef.current = resolvedStorage;
          setMaxUploadMb(resolvedMaxMb);
          maxUploadMbRef.current = resolvedMaxMb;

          if (resolvedStorage === "browser") {
            hydrateBrowserModeDocuments();
          } else {
            hydrateLocalModeDocuments();
          }
        }
      )
      .catch(() => {
        if (cancelled) return;
        // Ob omrežni napaki ohrani lokalno hidratirani `nextId` brez prepisovanja s `70001`
        if (storageModeRef.current === "browser") {
          hydrateBrowserModeDocuments();
        }
      });

    const activeUrls = urlsRef.current;
    return () => {
      cancelled = true;
      for (const url of activeUrls) {
        if (url.startsWith("blob:")) {
          URL.revokeObjectURL(url);
        }
      }
      activeUrls.clear();
    };
  }, [persistSettingsSnapshot]);

  const refreshAiUsage = useCallback(
    async (modelOverride?: AllowedGeminiModel) => {
      try {
        const targetModel = modelOverride ?? geminiModelRef.current;
        const res = await fetch(
          `/api/ai-usage?model=${encodeURIComponent(targetModel)}`
        );
        if (!res.ok) return;
        const data = (await res.json()) as { usage?: AiUsageSnapshot };
        if (data.usage) {
          setAiUsage(data.usage);
        }
      } catch {
        // Ignore usage refresh failures
      }
    },
    []
  );

  const updateAiUsageSettings = useCallback(
    async (patch: { dailyRequestLimit?: number | null; resetToday?: boolean }) => {
      const res = await fetch("/api/ai-usage", {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          ...patch,
          model: geminiModelRef.current,
        }),
      });
      if (!res.ok) {
        const data = (await res.json().catch(() => ({}))) as { error?: string };
        throw new Error(data.error || "Shranjevanje omejitve porabe ni uspelo.");
      }
      const data = (await res.json()) as { usage?: AiUsageSnapshot };
      if (data.usage) {
        setAiUsage(data.usage);
      }
    },
    []
  );

  const updateSettings = useCallback(
    (next: SettingsState): number => {
      const normalizedCompanies = sanitizeCompaniesRegistry(next.companies);
      const safeNextId =
        Number.isInteger(next.startingId) && next.startingId >= 1
          ? next.startingId
          : nextIdRef.current;

      let effectiveNextId = safeNextId;
      if (next.renumberUnconfirmed) {
        let seq = safeNextId;
        setAllDocuments((prev) =>
          prev.map((doc) => {
            if (doc.archivedOffDesk || doc.status === "confirmed") {
              const matchedByName = normalizedCompanies.find(
                (c) =>
                  c.name.trim().toUpperCase() ===
                  doc.metadata.podjetje.trim().toUpperCase()
              );
              if (
                !doc.archivedOffDesk &&
                doc.status !== "confirmed" &&
                matchedByName
              ) {
                return {
                  ...doc,
                  metadata: {
                    ...doc.metadata,
                    sifraPodjetja: matchedByName.code,
                  },
                };
              }
              return doc;
            }
            const assigned = seq;
            seq += 1;
            const matchedByName = normalizedCompanies.find(
              (c) =>
                c.name.trim().toUpperCase() ===
                doc.metadata.podjetje.trim().toUpperCase()
            );
            return {
              ...doc,
              metadata: {
                ...doc.metadata,
                id: assigned,
                sifraPodjetja: matchedByName
                  ? matchedByName.code
                  : doc.metadata.sifraPodjetja,
              },
            };
          })
        );
        const unconfirmedCount = allDocumentsRef.current.filter(
          (doc) => !doc.archivedOffDesk && doc.status !== "confirmed"
        ).length;
        effectiveNextId = safeNextId + unconfirmedCount;
      } else {
        setAllDocuments((prev) =>
          prev.map((doc) => {
            if (doc.archivedOffDesk || doc.status === "confirmed") return doc;
            const matchedByName = normalizedCompanies.find(
              (c) =>
                c.name.trim().toUpperCase() ===
                doc.metadata.podjetje.trim().toUpperCase()
            );
            if (
              matchedByName &&
              matchedByName.code !== doc.metadata.sifraPodjetja
            ) {
              return {
                ...doc,
                metadata: {
                  ...doc.metadata,
                  sifraPodjetja: matchedByName.code,
                },
              };
            }
            return doc;
          })
        );
      }

      setStartingId(effectiveNextId);
      setNextId(effectiveNextId);
      nextIdRef.current = effectiveNextId;
      persistedNextIdRef.current = effectiveNextId;

      setCompanies(normalizedCompanies);
      companiesRef.current = normalizedCompanies;

      setGeminiModel(next.geminiModel);
      geminiModelRef.current = next.geminiModel;

      setQueueSpeed(next.queueSpeed);
      queueSpeedRef.current = next.queueSpeed;
      adaptiveDelayMsRef.current =
        QUEUE_DELAY_BY_SPEED[next.queueSpeed] ?? QUEUE_DELAY_BY_SPEED.auto;

      setAiInfo((prev) => {
        if (prev.mode !== "gemini") return prev;
        return {
          ...prev,
          model: next.geminiModel,
          label: `Gemini (${next.geminiModel.replace(/^gemini-/, "")})`,
        };
      });

      persistSettingsSnapshot({
        nextId: effectiveNextId,
        companies: normalizedCompanies,
        geminiModel: next.geminiModel,
        queueSpeed: next.queueSpeed,
        namingRule: filenameRuleRef.current,
      });

      if (storageModeRef.current === "browser") {
        const confirmedDocs = allDocumentsRef.current.filter(
          (d) => d.status === "confirmed"
        );
        const records: BrowserLedgerRecord[] = confirmedDocs.map((d) => ({
          id: d.uid,
          docId: d.metadata.id,
          metadata: d.metadata,
          originalFileName: d.originalFileName,
          fileSizeBytes:
            d.fileSizeBytes ??
            d.fileBytes?.byteLength ??
            d.file?.size ??
            null,
          archivedOffDesk: Boolean(d.archivedOffDesk),
          confirmedAt: new Date().toISOString(),
        }));
        writeBrowserLedger(records, effectiveNextId);
      }

      void refreshAiUsage(next.geminiModel);
      return effectiveNextId;
    },
    [persistSettingsSnapshot, refreshAiUsage]
  );

  const updateCompaniesRegistry = useCallback(
    (nextCompanies: CompanyOption[]) => {
      const normalizedCompanies = sanitizeCompaniesRegistry(nextCompanies);
      setCompanies(normalizedCompanies);
      companiesRef.current = normalizedCompanies;

      setAllDocuments((prev) =>
        prev.map((doc) => {
          if (doc.archivedOffDesk || doc.status === "confirmed") return doc;
          const matchedByName = normalizedCompanies.find(
            (c) =>
              c.name.trim().toUpperCase() ===
              doc.metadata.podjetje.trim().toUpperCase()
          );
          if (
            matchedByName &&
            matchedByName.code !== doc.metadata.sifraPodjetja
          ) {
            return {
              ...doc,
              metadata: {
                ...doc.metadata,
                sifraPodjetja: matchedByName.code,
              },
            };
          }
          return doc;
        })
      );

      persistSettingsSnapshot({ companies: normalizedCompanies });
    },
    [persistSettingsSnapshot]
  );

  const importWorkspaceBackup = useCallback(
    (payload: {
      startingId?: number;
      nextId?: number;
      companies?: CompanyOption[];
      geminiModel?: AllowedGeminiModel;
      queueSpeed?: QueueSpeedMode;
      filenameRule?: FilenameRuleConfig;
      confirmedDocuments?: Array<{
        id?: string;
        originalFileName: string;
        metadata: DocumentMetadata;
        fileSizeBytes?: number | null;
      }>;
    }): { ok: boolean; importedDocs: number } => {
      const resolvedCompanies =
        Array.isArray(payload.companies) && payload.companies.length > 0
          ? sanitizeCompaniesRegistry(payload.companies)
          : companiesRef.current;
      const resolvedModel =
        payload.geminiModel && isAllowedGeminiModel(payload.geminiModel)
          ? payload.geminiModel
          : geminiModelRef.current;
      const resolvedSpeed =
        payload.queueSpeed === "auto" ||
        payload.queueSpeed === "fast" ||
        payload.queueSpeed === "free_safe"
          ? payload.queueSpeed
          : queueSpeedRef.current;
      const rawNextId =
        typeof payload.nextId === "number" &&
        Number.isInteger(payload.nextId) &&
        payload.nextId >= 1
          ? payload.nextId
          : typeof payload.startingId === "number" &&
            Number.isInteger(payload.startingId) &&
            payload.startingId >= 1
          ? payload.startingId
          : nextIdRef.current;

      let importedDocs = 0;
      if (
        Array.isArray(payload.confirmedDocuments) &&
        payload.confirmedDocuments.length > 0
      ) {
        const mapped: WorkspaceDocument[] = payload.confirmedDocuments
          .filter((item) => item && item.metadata && item.originalFileName)
          .map((item) => {
            const uid =
              item.id && typeof item.id === "string"
                ? item.id
                : crypto.randomUUID();
            return {
              uid,
              originalFileName: item.originalFileName,
              file: null,
              fileBytes: null,
              fileSizeBytes: item.fileSizeBytes ?? null,
              previewUrl: "",
              status: "confirmed" as const,
              metadata: {
                ...item.metadata,
                datumDokumenta: item.metadata.datumDokumenta ?? "",
                valuta: normalizeCurrencyCode(item.metadata.valuta),
                vkljuciVTerminskiPlan: Boolean(
                  item.metadata.vkljuciVTerminskiPlan
                ),
                fileExtension:
                  item.metadata.fileExtension ||
                  extractSafeFileExtension(item.originalFileName) ||
                  ".pdf",
              },
              confidence: {
                ...DEFAULT_CONFIDENCE,
                datumPrejema: "high",
                mesecObracuna: "high",
                naslovnik: "high",
                vrstaStoritve: "high",
              },
              missingFields: [],
              warnings: [],
              dbId: null,
              localArchiveRelPath: null,
              archiveState: "saved",
              archiveSummary: "Uvoženo iz varnostne kopije",
              archiveWarnings: [],
              archivedOffDesk: true,
            };
          });
        if (mapped.length > 0) {
          setAllDocuments((prev) => {
            const existingIds = new Set(prev.map((d) => d.metadata.id));
            const uniqueNew = mapped.filter(
              (doc) => !existingIds.has(doc.metadata.id)
            );
            importedDocs = uniqueNew.length;
            return uniqueNew.length > 0 ? [...uniqueNew, ...prev] : prev;
          });
        }
      }

      if (payload.filenameRule) {
        const parsedRule = FilenameRuleConfigSchema.safeParse(
          payload.filenameRule
        );
        if (parsedRule.success) {
          setFilenameRule(parsedRule.data);
          filenameRuleRef.current = parsedRule.data;
        }
      }

      updateSettings({
        startingId: rawNextId,
        companies: resolvedCompanies,
        geminiModel: resolvedModel,
        queueSpeed: resolvedSpeed,
      });

      return { ok: true, importedDocs };
    },
    [updateSettings]
  );

  const updateFilenameRule = useCallback(
    (next: FilenameRuleConfig) => {
      const normalized: FilenameRuleConfig = {
        ...next,
        template: next.template.trim(),
        aiInstruction: next.aiInstruction.trim(),
        summary: next.summary.trim(),
      };
      setFilenameRule(normalized);
      filenameRuleRef.current = normalized;
      persistSettingsSnapshot({ namingRule: normalized });
    },
    [persistSettingsSnapshot]
  );

  const resetFilenameRule = useCallback(() => {
    setFilenameRule(DEFAULT_FILENAME_RULE);
    filenameRuleRef.current = DEFAULT_FILENAME_RULE;
    persistSettingsSnapshot({ namingRule: DEFAULT_FILENAME_RULE });
  }, [persistSettingsSnapshot]);

  const syncBrowserLedger = useCallback(
    (docs: WorkspaceDocument[], minNextId?: number) => {
      if (storageModeRef.current !== "browser") return;
      const confirmedDocs = docs.filter((d) => d.status === "confirmed");
      const maxDocId = confirmedDocs.reduce(
        (max, d) => Math.max(max, d.metadata.id),
        0
      );
      const nextIdVal = Math.max(
        persistedNextIdRef.current,
        nextIdRef.current,
        minNextId ?? 0,
        maxDocId >= 1 ? maxDocId + 1 : 0
      );
      const didAdvance = nextIdVal > nextIdRef.current;
      persistedNextIdRef.current = nextIdVal;
      nextIdRef.current = nextIdVal;
      setNextId(nextIdVal);
      if (didAdvance) {
        setStartingId(nextIdVal);
        persistSettingsSnapshot({ nextId: nextIdVal }, { syncServer: false });
      }

      const records: BrowserLedgerRecord[] = confirmedDocs.map((d) => ({
        id: d.uid,
        docId: d.metadata.id,
        metadata: d.metadata,
        originalFileName: d.originalFileName,
        fileSizeBytes:
          d.fileSizeBytes ??
          d.fileBytes?.byteLength ??
          d.file?.size ??
          null,
        extractedTextPreview: d.extractedTextPreview
          ? d.extractedTextPreview.slice(0, 2500)
          : null,
        archivedOffDesk: Boolean(d.archivedOffDesk),
        confirmedAt: new Date().toISOString(),
      }));
      writeBrowserLedger(records, nextIdVal);
    },
    [persistSettingsSnapshot]
  );

  const persistBrowserBytes = useCallback(
    async (
      uid: string,
      fileName: string,
      file: File | null,
      fileBytes?: Uint8Array | null
    ) => {
      if (storageModeRef.current !== "browser") return;
      let bytes = fileBytes ? fileBytes.slice() : null;
      if (!bytes && file) {
        try {
          bytes = new Uint8Array(await file.arrayBuffer());
        } catch {
          bytes = null;
        }
      }
      if (!bytes) return;
      await saveBrowserFileBytes(
        uid,
        fileName,
        file?.type || getMimeTypeForFileName(fileName),
        bytes
      );
    },
    []
  );

  const selectDocument = useCallback((uid: string) => {
    const existing = allDocumentsRef.current.find((d) => d.uid === uid);
    setAllDocuments((prev) =>
      prev.some((d) => d.uid === uid && d.archivedOffDesk)
        ? prev.map((d) =>
            d.uid === uid ? { ...d, archivedOffDesk: false } : d
          )
        : prev
    );
    setSelectedUid(uid);

    if (
      storageModeRef.current === "browser" &&
      existing &&
      !existing.fileBytes &&
      !existing.file
    ) {
      void getBrowserFileBytes(uid).then((stored) => {
        if (!stored) return;
        const restoredFile = new File([stored.bytes.slice()], stored.fileName, {
          type: stored.mimeType || getMimeTypeForFileName(stored.fileName),
        });
        const restoredUrl = URL.createObjectURL(restoredFile);
        urlsRef.current.add(restoredUrl);
        setAllDocuments((prev) =>
          prev.map((doc) => {
            if (doc.uid !== uid) return doc;
            if (doc.previewUrl.startsWith("blob:")) {
              URL.revokeObjectURL(doc.previewUrl);
              urlsRef.current.delete(doc.previewUrl);
            }
            return {
              ...doc,
              file: restoredFile,
              fileBytes: stored.bytes,
              fileSizeBytes: stored.bytes.byteLength,
              previewUrl: restoredUrl,
            };
          })
        );
      });
    }
  }, []);

  const setBatchReceiptDateIso = useCallback((isoDate: string) => {
    if (!isoDateToSlovenianDate(isoDate)) return;
    setBatchReceiptDateIsoState(isoDate);
    batchReceiptDateIsoRef.current = isoDate;
  }, []);

  const setUseUniformBatchDate = useCallback((enabled: boolean) => {
    setUseUniformBatchDateState(enabled);
    useUniformBatchDateRef.current = enabled;
  }, []);

  const applyBatchDateToUnconfirmed = useCallback((): number => {
    const batchDateSl =
      isoDateToSlovenianDate(batchReceiptDateIsoRef.current) ||
      getTodaySlovenianDate();
    const dateFields = deriveDateFields(batchDateSl);
    let updatedCount = 0;

    setAllDocuments((prev) =>
      prev.map((doc) => {
        if (doc.archivedOffDesk || doc.status === "confirmed") return doc;
        updatedCount += 1;
        const nextMeta: DocumentMetadata = {
          ...doc.metadata,
          ...dateFields,
        };
        const remainingMissing = doc.missingFields.filter(
          (f) => f !== "datumPrejema"
        );
        const filteredWarnings = doc.warnings.filter(
          (w) =>
            !w.startsWith("Datuma prejema") &&
            !w.startsWith("Datuma na dokumentu")
        );
        const nextStatus =
          doc.status === "queued" ||
          doc.status === "processing" ||
          doc.status === "error"
            ? doc.status
            : evaluateDocumentStatus(
                nextMeta,
                remainingMissing,
                filteredWarnings,
                false,
                doc.uncertainFields ?? [],
                doc.provider === "manual"
              );
        return {
          ...doc,
          metadata: nextMeta,
          confidence: {
            ...doc.confidence,
            datumPrejema: "high",
            mesecObracuna: "high",
          },
          missingFields: remainingMissing,
          warnings: filteredWarnings,
          status: nextStatus,
        };
      })
    );

    return updatedCount;
  }, []);

  const clearLinkedExcel = useCallback(() => {
    linkedExcelBytesRef.current = null;
    setLinkedExcel(null);
    setLinkedExcelError(null);
    setExcelOperationLabel(null);
    void clearLinkedExcelFromBrowser();
  }, []);

  const exportDocumentsToLinkedExcel = useCallback(
    async (
      targetDocs?: WorkspaceDocument[]
    ): Promise<{
      ok: boolean;
      error?: string;
      count?: number;
      fileName?: string;
      method?: AppendExcelMethod;
      warning?: string;
    }> => {
      const excel = linkedExcel;
      if (!excel) {
        return {
          ok: false,
          error: "Najprej naložite obstoječi Excel (.xlsx).",
        };
      }

      const docsToAppend =
        targetDocs ??
        allDocumentsRef.current.filter((doc) => doc.status === "confirmed");
      if (docsToAppend.length === 0) {
        return {
          ok: false,
          error: "Ni potrjenih dokumentov za dodajanje v Excel.",
        };
      }

      const rowWord =
        docsToAppend.length === 1
          ? "vrstico"
          : docsToAppend.length === 2
          ? "vrstici"
          : docsToAppend.length === 3 || docsToAppend.length === 4
          ? "vrstice"
          : "vrstic";

      setAppendingToLinkedExcel(true);
      setLinkedExcelError(null);
      setExcelOperationLabel(
        `Dopisujem ${docsToAppend.length} ${rowWord} v obstoječi Excel (${formatExcelSizeMb(
          excel.fileSizeBytes
        )}) ...`
      );

      try {
        let existingBytes = linkedExcelBytesRef.current;
        if (!existingBytes && excel.file) {
          existingBytes = await readFileBytesReliably(excel.file);
          linkedExcelBytesRef.current = existingBytes;
        }
        if (!existingBytes) {
          const fromIdb = await loadLinkedExcelFromBrowser();
          if (fromIdb) {
            existingBytes = fromIdb.bytes;
            linkedExcelBytesRef.current = fromIdb.bytes;
          }
        }
        if (!existingBytes || existingBytes.byteLength === 0) {
          throw new Error(
            "Izvorne vsebine povezanega Excela ni v pomnilniku. Prosimo, ponovno naložite obstoječi Excel (.xlsx)."
          );
        }

        const filenameOptions = getActiveFilenameOptions(
          filenameRuleRef.current
        );
        const result = await appendRowsToExistingExcelInBrowser({
          existingBytes,
          existingFileName: excel.fileName,
          documents: docsToAppend.map((doc) => doc.metadata),
          filenameOptions,
          preferredSheetName: excel.sheetName,
        });

        const outBuffer = new ArrayBuffer(result.bytes.byteLength);
        new Uint8Array(outBuffer).set(result.bytes);
        const blob = new Blob([outBuffer], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });
        const url = URL.createObjectURL(blob);
        const anchor = document.createElement("a");
        anchor.href = url;
        anchor.download = result.outputFileName;
        document.body.appendChild(anchor);
        anchor.click();
        anchor.remove();
        setTimeout(() => URL.revokeObjectURL(url), 1500);

        return {
          ok: true,
          count: result.addedCount,
          fileName: result.outputFileName,
          method: result.method,
          warning: result.warning,
        };
      } catch (err) {
        console.error(
          "[document-store] Napaka pri dopisovanju v obstoječi Excel:",
          err
        );
        const message =
          err instanceof Error
            ? err.message
            : "Napaka pri dodajanju v obstoječi Excel.";
        setLinkedExcelError(message);
        return { ok: false, error: message };
      } finally {
        setAppendingToLinkedExcel(false);
        setExcelOperationLabel(null);
      }
    },
    [linkedExcel]
  );

  const appendConfirmedRowsToLinkedExcel = useCallback(async () => {
    return exportDocumentsToLinkedExcel();
  }, [exportDocumentsToLinkedExcel]);

  const importExistingExcel = useCallback(
    async (file: File): Promise<number | null> => {
      setLinkedExcelError(null);

      if (file.size === 0) {
        setLinkedExcelError("Naložena Excel datoteka je prazna.");
        return null;
      }
      if (file.size > MAX_XLSX_SIZE_BYTES) {
        setLinkedExcelError(
          "Excel datoteka presega največjo dovoljeno velikost 50 MB."
        );
        return null;
      }

      const sizeLabel = formatExcelSizeMb(file.size);
      setLinkingExcel(true);
      setExcelOperationLabel(`Berem obstoječi Excel (${sizeLabel}) ...`);
      try {
        const bytes = await readFileBytesReliably(file);
        const meta = await readExistingExcelMetaInBrowser(bytes, file.name);

        const excelNextId = meta.nextId;
        // Strogo pravilo: uvožen Excel lahko `nextId` samo poviša, nikoli zniža
        const effectiveNextId = Math.max(nextIdRef.current, excelNextId);
        const shouldBump = effectiveNextId > nextIdRef.current;

        linkedExcelBytesRef.current = bytes;

        setLinkedExcel({
          file,
          fileName: meta.fileName,
          fileSizeBytes: bytes.byteLength,
          sheetName: meta.sheetName,
          existingRows: meta.existingRows,
          maxId: meta.maxId,
          nextId: effectiveNextId,
          hasIssueDateColumn: meta.hasIssueDateColumn,
          issueDateColumnHeader: meta.issueDateColumnHeader,
          issueDateColumnLetter: meta.issueDateColumnLetter,
          willAddIssueDateColumn: meta.willAddIssueDateColumn,
        });

        // V IndexedDB shrani surove bajte, v localStorage pa izključno lahke metapodatke (~300 B)
        void saveLinkedExcelInBrowser(
          {
            fileName: meta.fileName,
            fileSizeBytes: bytes.byteLength,
            sheetName: meta.sheetName,
            existingRows: meta.existingRows,
            maxId: meta.maxId,
            nextId: effectiveNextId,
            hasIssueDateColumn: meta.hasIssueDateColumn,
            issueDateColumnHeader: meta.issueDateColumnHeader,
            issueDateColumnLetter: meta.issueDateColumnLetter,
            willAddIssueDateColumn: meta.willAddIssueDateColumn,
          },
          bytes
        );

        let finalNextId = effectiveNextId;
        if (shouldBump) {
          let seq = effectiveNextId;
          let renumberedSnapshot: WorkspaceDocument[] | null = null;
          setAllDocuments((prev) => {
            const mapped = prev.map((doc) => {
              if (doc.archivedOffDesk || doc.status === "confirmed") {
                return doc;
              }
              const assigned = seq;
              seq += 1;
              return {
                ...doc,
                metadata: {
                  ...doc.metadata,
                  id: assigned,
                },
              };
            });
            finalNextId = seq;
            renumberedSnapshot = mapped;
            return mapped;
          });
          nextIdRef.current = finalNextId;
          persistedNextIdRef.current = Math.max(
            persistedNextIdRef.current,
            finalNextId
          );
          setStartingId(finalNextId);
          setNextId(finalNextId);
          persistSettingsSnapshot({ nextId: finalNextId });
          if (renumberedSnapshot && storageModeRef.current === "browser") {
            syncBrowserLedger(renumberedSnapshot, finalNextId);
          }
        }

        showToast({
          title: "Obstoječi Excel povezan",
          description: `${meta.fileName} (${sizeLabel}) · ${meta.existingRows} obstoječih vrstic · Naslednji ID: ${finalNextId}`,
          tone: "success",
        });

        return finalNextId;
      } catch (err) {
        console.error("[document-store] Napaka pri uvozu obstoječega Excela:", err);
        const msg =
          err instanceof Error
            ? err.message
            : "Napaka pri uvozu obstoječe Excel datoteke.";
        setLinkedExcelError(msg);
        showToast({
          title: "Excela ni bilo mogoče prebrati",
          description: msg,
          tone: "error",
        });
        return null;
      } finally {
        setLinkingExcel(false);
        setExcelOperationLabel(null);
      }
    },
    [persistSettingsSnapshot, showToast, syncBrowserLedger]
  );

  const syncQueueProgress = useCallback((active: boolean) => {
    const effectiveDelay =
      queueSpeedRef.current === "auto"
        ? adaptiveDelayMsRef.current
        : QUEUE_DELAY_BY_SPEED[queueSpeedRef.current] ?? 800;
    setQueueProgress({
      active,
      total: batchTotalRef.current,
      completed: batchCompletedRef.current,
      pending: queueRef.current.length,
      paused: queuePausedRef.current,
      cooldownSeconds: cooldownSecondsRef.current,
      currentDelayMs: effectiveDelay,
      currentFileName: currentFileNameRef.current,
      currentProcessingStartedAt: currentProcessingStartedAtRef.current,
      batchTimer: batchTimerRef.current,
      batchSummaryDismissed: batchSummaryDismissedRef.current,
    });
  }, []);

  const drainQueue = useCallback(async () => {
    if (queueRunningRef.current) return;
    queueRunningRef.current = true;
    syncQueueProgress(true);

    try {
      while (queueRef.current.length > 0) {
        while (queuePausedRef.current && queueRef.current.length > 0) {
          currentFileNameRef.current = null;
          currentProcessingStartedAtRef.current = null;
          syncQueueProgress(true);
          await new Promise((resolve) => setTimeout(resolve, 250));
        }
        if (queueRef.current.length === 0) break;

        const item = queueRef.current.shift();
        if (!item) continue;
        if (cancelledUidsRef.current.has(item.uid)) continue;

        const startedAt = Date.now();
        currentFileNameRef.current = item.file.name;
        currentProcessingStartedAtRef.current = startedAt;
        batchSummaryDismissedRef.current = false;
        batchTimerRef.current = startBatchTimer(
          batchTimerRef.current,
          startedAt,
          Math.max(1, batchTotalRef.current),
          batchCompletedRef.current,
          batchTimerRef.current.status === "idle"
        );
        syncQueueProgress(true);

        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === item.uid
              ? {
                  ...doc,
                  status: "processing",
                  processingStartedAt: startedAt,
                  processingLabel:
                    item.processingLabel ??
                    (item.handwritingMode
                      ? `Natančno berem rokopis (${HANDWRITING_PRECISION_MODEL})...`
                      : item.forceVision
                      ? "Vizualno berem skeniran dokument z Gemini Vision..."
                      : "AI analiza v teku..."),
                  error: undefined,
                }
              : doc
          )
        );

        try {
          const retryCount = item.retryCount ?? 0;
          let uploadBytes = item.fileBytes;
          if (!uploadBytes || uploadBytes.byteLength === 0) {
            try {
              uploadBytes = new Uint8Array(await item.file.arrayBuffer());
            } catch {
              uploadBytes = undefined;
            }
          }
          if (!uploadBytes || uploadBytes.byteLength === 0) {
            throw new Error(
              "Datoteka nima berljivih bajtov za AI analizo. Naložite dokument znova."
            );
          }

          const effectiveModel = item.handwritingMode
            ? HANDWRITING_PRECISION_MODEL
            : item.modelOverride ?? geminiModelRef.current;
          const currentRule = filenameRuleRef.current;
          const resolvedMime =
            item.file.type || getMimeTypeForFileName(item.file.name);
          const isBrowserLargeFile =
            storageModeRef.current === "browser" &&
            uploadBytes.byteLength > VERCEL_SAFE_UPLOAD_BYTES;

          const formData = new FormData();
          formData.append("companies", JSON.stringify(companiesRef.current));
          formData.append("model", effectiveModel);
          if (retryCount < 3) {
            formData.append("allowRetry429", "1");
          }
          if (
            currentRule.mode === "custom" &&
            currentRule.aiInstruction.trim().length > 0
          ) {
            formData.append(
              "customInstruction",
              currentRule.aiInstruction.trim()
            );
          }

          if (isBrowserLargeFile) {
            const clientPayload = await buildClientLightweightExtractPayload({
              bytes: uploadBytes,
              fileName: item.file.name,
              mimeType: resolvedMime,
              forceVision: item.forceVision,
              handwritingMode: item.handwritingMode,
            });

            if (clientPayload.mode === "client-manual") {
              if (!cancelledUidsRef.current.has(item.uid)) {
                setAllDocuments((prev) =>
                  prev.map((doc) =>
                    doc.uid === item.uid
                      ? {
                          ...doc,
                          status: "manual",
                          provider: "manual",
                          providerLabel: "Ročni vnos (velika datoteka)",
                          processingStartedAt: null,
                          processingLabel: null,
                          error: undefined,
                          warnings: [clientPayload.manualWarning],
                        }
                      : doc
                  )
                );
              }
              batchCompletedRef.current += 1;
              currentProcessingStartedAtRef.current = null;
              syncQueueProgress(true);
              continue;
            }

            formData.append("fileName", item.file.name);
            formData.append("originalSizeBytes", String(uploadBytes.byteLength));
            if (clientPayload.clientExtractedText) {
              formData.append(
                "clientExtractedText",
                clientPayload.clientExtractedText
              );
            }
            if (clientPayload.mode === "client-vision") {
              formData.append("forceVision", "1");
              if (item.handwritingMode) {
                formData.append("handwritingMode", "1");
              }
              clientPayload.visionImages.forEach((page, index) => {
                formData.append(
                  `pageImage${index}`,
                  new File([page.bytes.slice()], page.fileName, {
                    type: page.mimeType,
                  })
                );
              });
            }
          } else {
            const uploadFile = new File([uploadBytes.slice()], item.file.name, {
              type: resolvedMime,
              lastModified: item.file.lastModified,
            });
            formData.append("file", uploadFile);
            if (item.forceVision || item.handwritingMode) {
              formData.append("forceVision", "1");
            }
            if (item.handwritingMode) {
              formData.append("handwritingMode", "1");
            }
            if (item.pageImages && item.pageImages.length > 0) {
              item.pageImages.forEach((page, index) => {
                formData.append(
                  `pageImage${index}`,
                  new File([page.bytes.slice()], page.fileName, {
                    type: page.mimeType,
                  })
                );
              });
            }
          }

          let response: Response;
          try {
            response = await fetch("/api/extract", {
              method: "POST",
              body: formData,
            });
          } catch (networkErr) {
            if (retryCount < 3) {
              const waitMs = Math.min(8_000, 2_000 * 2 ** retryCount);
              queueRef.current.push({
                ...item,
                retryCount: retryCount + 1,
              });
              setAllDocuments((prev) =>
                prev.map((doc) =>
                  doc.uid === item.uid
                    ? {
                        ...doc,
                        status: "queued",
                        processingStartedAt: null,
                        processingLabel: `Ponovni poskus (${retryCount + 1}/3) zaradi omrežne napake...`,
                      }
                    : doc
                )
              );
              currentProcessingStartedAtRef.current = null;
              syncQueueProgress(true);
              await new Promise((resolve) => setTimeout(resolve, waitMs));
              continue;
            }
            throw networkErr instanceof Error
              ? new Error(`Omrežna napaka pri AI klicu: ${networkErr.message}`)
              : new Error("Omrežna napaka pri AI klicu.");
          }

          if (!response.ok) {
            const errData = (await response.json().catch(() => ({}))) as {
              error?: string;
              retryable?: boolean;
              retryAfterSeconds?: number;
            };

            if (
              (response.status === 429 || response.status === 503) &&
              retryCount < 3
            ) {
              adaptiveDelayMsRef.current = Math.min(
                20_000,
                Math.max(4_000, adaptiveDelayMsRef.current * 2)
              );
              consecutiveSuccessRef.current = 0;
              queueRef.current.unshift({
                ...item,
                retryCount: retryCount + 1,
              });
              setAllDocuments((prev) =>
                prev.map((doc) =>
                  doc.uid === item.uid
                    ? { ...doc, status: "queued", processingStartedAt: null }
                    : doc
                )
              );
              currentProcessingStartedAtRef.current = null;

              const waitSecs = Math.min(
                30,
                Math.max(5, errData.retryAfterSeconds ?? 15)
              );
              for (let s = waitSecs; s > 0; s--) {
                if (
                  queueRef.current.length === 0 ||
                  cancelledUidsRef.current.has(item.uid)
                ) {
                  break;
                }
                cooldownSecondsRef.current = s;
                syncQueueProgress(true);
                await new Promise((resolve) => setTimeout(resolve, 1000));
              }
              cooldownSecondsRef.current = 0;
              syncQueueProgress(true);
              continue;
            }

            if (
              (response.status === 502 ||
                response.status === 504 ||
                (response.status === 500 && errData.retryable)) &&
              retryCount < 3
            ) {
              const waitMs = Math.min(8_000, 2_000 * 2 ** retryCount);
              queueRef.current.push({
                ...item,
                retryCount: retryCount + 1,
              });
              setAllDocuments((prev) =>
                prev.map((doc) =>
                  doc.uid === item.uid
                    ? {
                        ...doc,
                        status: "queued",
                        processingStartedAt: null,
                        processingLabel: `Ponovni poskus (${retryCount + 1}/3)...`,
                      }
                    : doc
                )
              );
              currentProcessingStartedAtRef.current = null;
              syncQueueProgress(true);
              await new Promise((resolve) => setTimeout(resolve, waitMs));
              continue;
            }

            throw new Error(
              errData.error || "Napaka pri branju dokumenta z AI."
            );
          }

          const result = (await response.json()) as ExtractionResult;

          if (!cancelledUidsRef.current.has(item.uid)) {
            const batchDateSl =
              isoDateToSlovenianDate(batchReceiptDateIsoRef.current) ||
              getTodaySlovenianDate();
            const enforceBatchDate = useUniformBatchDateRef.current;

            setAllDocuments((prev) =>
              prev.map((doc) => {
                if (doc.uid !== item.uid) return doc;

                const aiMissing = result.missingFields as Array<
                  keyof DocumentMetadata
                >;
                const aiFoundValidDate =
                  result.confidence.datumPrejema !== "low" &&
                  !aiMissing.includes("datumPrejema") &&
                  isValidSlovenianDate(result.fields.datumPrejema);

                const resolvedDatumPrejema = enforceBatchDate
                  ? batchDateSl
                  : aiFoundValidDate
                  ? result.fields.datumPrejema
                  : batchDateSl;

                const syncedDates = deriveDateFields(resolvedDatumPrejema);
                const mergedMetadata: DocumentMetadata = {
                  ...doc.metadata,
                  ...result.fields,
                  ...syncedDates,
                  datumDokumenta:
                    result.fields.datumDokumenta ?? doc.metadata.datumDokumenta ?? "",
                  id: doc.metadata.id,
                };

                let missing: Array<keyof DocumentMetadata> = aiMissing.filter(
                  (f) => f !== "datumPrejema"
                );
                let uncertainFields: Array<keyof DocumentMetadata> = (
                  (result.uncertainFields ?? []) as Array<keyof DocumentMetadata>
                ).filter((f) => !(enforceBatchDate && f === "datumPrejema"));
                let warnings = result.warnings.filter(
                  (w) => !w.startsWith("Datuma prejema")
                );
                const confidence = { ...result.confidence };

                if (enforceBatchDate) {
                  confidence.datumPrejema = "high";
                  confidence.mesecObracuna = "high";
                } else if (aiFoundValidDate) {
                  confidence.datumPrejema = result.confidence.datumPrejema;
                  confidence.mesecObracuna = "high";
                } else {
                  missing = [...missing, "datumPrejema"];
                  confidence.datumPrejema = "low";
                  warnings = [
                    ...warnings,
                    "Datuma na dokumentu ni bilo mogoče prebrati – uporabljen je datum prejema paketa.",
                  ];
                }

                const nextStatus = evaluateDocumentStatus(
                  mergedMetadata,
                  missing,
                  warnings,
                  false,
                  uncertainFields,
                  result.provider === "manual"
                );
                return {
                  ...doc,
                  metadata: mergedMetadata,
                  confidence,
                  missingFields: missing,
                  uncertainFields,
                  hasHandwriting: Boolean(result.hasHandwriting),
                  handwritingNote: result.handwritingNote ?? null,
                  extractedTextPreview:
                    result.extractedTextPreview ?? doc.extractedTextPreview ?? null,
                  warnings,
                  provider: result.provider,
                  providerLabel: result.providerLabel,
                  processingStartedAt: null,
                  processingLabel: null,
                  error: undefined,
                  status: nextStatus,
                };
              })
            );
          }

          batchCompletedRef.current += 1;
          consecutiveSuccessRef.current += 1;
          if (
            queueSpeedRef.current === "auto" &&
            consecutiveSuccessRef.current >= 3
          ) {
            adaptiveDelayMsRef.current = Math.max(
              QUEUE_DELAY_BY_SPEED.auto,
              Math.round(adaptiveDelayMsRef.current * 0.75)
            );
            consecutiveSuccessRef.current = 0;
          }
          currentProcessingStartedAtRef.current = null;
          batchTimerRef.current = {
            ...batchTimerRef.current,
            totalDocs: Math.max(
              batchTimerRef.current.totalDocs,
              batchTotalRef.current
            ),
            completedDocs: batchCompletedRef.current,
          };
          syncQueueProgress(true);
        } catch (err) {
          batchCompletedRef.current += 1;
          consecutiveSuccessRef.current = 0;
          currentProcessingStartedAtRef.current = null;
          batchTimerRef.current = {
            ...batchTimerRef.current,
            totalDocs: Math.max(
              batchTimerRef.current.totalDocs,
              batchTotalRef.current
            ),
            completedDocs: batchCompletedRef.current,
          };
          if (!cancelledUidsRef.current.has(item.uid)) {
            const message =
              err instanceof Error
                ? err.message
                : "Pri obdelavi datoteke je prišlo do napake.";
            setAllDocuments((prev) =>
              prev.map((doc) =>
                doc.uid === item.uid
                  ? {
                      ...doc,
                      status: "error",
                      processingStartedAt: null,
                      processingLabel: null,
                      error: message,
                      warnings: [message],
                    }
                  : doc
              )
            );
          }
          syncQueueProgress(true);
        } finally {
          void refreshAiUsage();
        }

        if (queueRef.current.length > 0) {
          const delayMs =
            queueSpeedRef.current === "auto"
              ? adaptiveDelayMsRef.current
              : QUEUE_DELAY_BY_SPEED[queueSpeedRef.current] ?? 800;
          let elapsed = 0;
          while (
            elapsed < delayMs &&
            queueRef.current.length > 0 &&
            !queuePausedRef.current
          ) {
            const chunk = Math.min(200, delayMs - elapsed);
            await new Promise((resolve) => setTimeout(resolve, chunk));
            elapsed += chunk;
          }
        }
      }
    } finally {
      queueRunningRef.current = false;
      currentFileNameRef.current = null;
      currentProcessingStartedAtRef.current = null;
      cooldownSecondsRef.current = 0;
      if (queueRef.current.length === 0) {
        if (
          batchTotalRef.current > 0 &&
          (batchTimerRef.current.status === "running" ||
            batchTimerRef.current.status === "paused")
        ) {
          batchTimerRef.current = completeBatchTimer(
            batchTimerRef.current,
            Date.now(),
            batchTotalRef.current,
            Math.min(batchTotalRef.current, batchCompletedRef.current)
          );
        }
        batchTotalRef.current = 0;
        batchCompletedRef.current = 0;
        queuePausedRef.current = false;
        syncQueueProgress(false);
      } else {
        syncQueueProgress(true);
        if (!queuePausedRef.current) {
          setTimeout(() => {
            if (!queueRunningRef.current && queueRef.current.length > 0) {
              void drainQueue();
            }
          }, 0);
        }
      }
    }
  }, [refreshAiUsage, syncQueueProgress]);

  const pauseQueue = useCallback(() => {
    queuePausedRef.current = true;
    batchTimerRef.current = pauseBatchTimer(batchTimerRef.current, Date.now());
    syncQueueProgress(queueRunningRef.current || queueRef.current.length > 0);
  }, [syncQueueProgress]);

  const resumeQueue = useCallback(() => {
    queuePausedRef.current = false;
    batchTimerRef.current = resumeBatchTimer(batchTimerRef.current, Date.now());
    syncQueueProgress(queueRunningRef.current || queueRef.current.length > 0);
    if (!queueRunningRef.current && queueRef.current.length > 0) {
      void drainQueue();
    }
  }, [drainQueue, syncQueueProgress]);

  const dismissBatchTimerSummary = useCallback(() => {
    batchSummaryDismissedRef.current = true;
    syncQueueProgress(queueRunningRef.current || queueRef.current.length > 0);
  }, [syncQueueProgress]);

  const uploadFiles = useCallback(
    async (files: File[]) => {
      setUploadError(null);
      const bufferedFiles: Array<{
        file: File;
        bytes: Uint8Array;
      }> = [];
      const errors: string[] = [];
      const emptyFileNames: string[] = [];

      const maxUploadBytes = maxUploadMbRef.current * 1024 * 1024;
      const isBrowserMode = storageModeRef.current === "browser";
      const formatSizeError = (fileName: string, byteSize: number) => {
        const sizeMb = (byteSize / (1024 * 1024))
          .toFixed(1)
          .replace(".", ",");
        return `"${fileName}" (${sizeMb} MB) presega omejitev ${maxUploadMbRef.current} MB na posamezno datoteko.`;
      };

      // Branje z omejeno sočasnostjo (do 6 hkrati), da brskalnik ne izčrpa ročajev pri velikih bulk paketih
      const readResults = new Array<{
        file: File;
        ext: string;
        bytes: Uint8Array;
        blocked: boolean;
        failed: boolean;
      }>(files.length);
      let readCursor = 0;
      const workerCount = Math.max(1, Math.min(6, files.length));
      await Promise.all(
        Array.from({ length: workerCount }, async () => {
          while (true) {
            const idx = readCursor++;
            if (idx >= files.length) break;
            const file = files[idx]!;
            const ext = extractSafeFileExtension(file.name);
            const isPermitted = ext === ".zip" || isAllowedUploadExtension(ext);
            if (!isPermitted) {
              readResults[idx] = {
                file,
                ext,
                bytes: new Uint8Array(0),
                blocked: true,
                failed: false,
              };
              continue;
            }
            try {
              const bytes = await readFileBytesReliably(file);
              readResults[idx] = { file, ext, bytes, blocked: false, failed: false };
            } catch {
              readResults[idx] = {
                file,
                ext,
                bytes: new Uint8Array(0),
                blocked: false,
                failed: true,
              };
            }
          }
        })
      );

      for (const item of readResults) {
        const { file, ext, bytes, blocked, failed } = item;
        if (blocked) {
          errors.push(
            `"${file.name}": vrsta datoteke (${ext || "brez končnice"}) ni na seznamu dovoljenih formatov.`
          );
          continue;
        }
        if (failed) {
          errors.push(
            `"${file.name}": Datoteke ni bilo mogoče prebrati v pomnilnik (če ste jo povlekli iz ZIP arhiva, mapo najprej razpakirajte ali povlecite celotno .zip datoteko).`
          );
          continue;
        }

        if (ext === ".zip" && bytes.byteLength > 0) {
          try {
            const { files: zipEntries, emptyFileNames: zipEmpty } =
              await expandZipArchiveDetailed(bytes);
            for (const emptyName of zipEmpty) {
              errors.push(`"${emptyName}" v "${file.name}": datoteka je prazna (0 B).`);
            }
            if (zipEntries.length === 0 && zipEmpty.length === 0) {
              errors.push(
                `"${file.name}": ZIP arhiv ne vsebuje veljavnih dokumentov.`
              );
              continue;
            }
            for (const entry of zipEntries) {
              const entryExt = extractSafeFileExtension(entry.name);
              if (!isAllowedUploadExtension(entryExt)) {
                errors.push(
                  `"${entry.name}" v "${file.name}": vrsta datoteke (${entryExt || "brez končnice"}) ni dovoljena.`
                );
                continue;
              }
              if (entry.bytes.byteLength > maxUploadBytes) {
                errors.push(formatSizeError(entry.name, entry.bytes.byteLength));
                continue;
              }
              const entryCheck = validateUploadedDocumentBuffer(
                entry.bytes,
                entry.name
              );
              if (!entryCheck.valid) {
                errors.push(
                  `"${entry.name}" v "${file.name}": ${
                    entryCheck.error || "Datoteka ni dovoljena."
                  }`
                );
                continue;
              }
              const extractedFile = new File([entry.bytes.slice()], entry.name, {
                type: getMimeTypeForFileName(entry.name),
              });
              bufferedFiles.push({ file: extractedFile, bytes: entry.bytes });
            }
          } catch (err) {
            errors.push(
              err instanceof ZipLimitError
                ? `"${file.name}": ${err.message}`
                : `"${file.name}": ZIP arhiva ni bilo mogoče razpakirati.`
            );
          }
          continue;
        }

        if (bytes.byteLength === 0) {
          emptyFileNames.push(file.name);
          continue;
        }

        if (bytes.byteLength > maxUploadBytes) {
          errors.push(formatSizeError(file.name, bytes.byteLength));
          continue;
        }

        const contentCheck = validateUploadedDocumentBuffer(bytes, file.name);
        if (!contentCheck.valid) {
          errors.push(
            `"${file.name}": ${contentCheck.error || "Datoteka ni dovoljena."}`
          );
          continue;
        }

        const safeFile = new File([bytes.slice()], file.name, {
          type: file.type || getMimeTypeForFileName(file.name),
          lastModified: file.lastModified,
        });
        bufferedFiles.push({ file: safeFile, bytes });
      }

      if (emptyFileNames.length === 1) {
        errors.push(
          `"${emptyFileNames[0]}": datoteka ima 0 B (brskalnik ni prejel vsebine). Če ste jo povlekli iz odprtega ZIP okna, povlecite celotno .zip datoteko ali jo najprej razpakirajte.`
        );
      } else if (emptyFileNames.length > 1) {
        for (const name of emptyFileNames) {
          errors.push(`"${name}": datoteka ima 0 B (prazna ali nedostopna vsebina).`);
        }
      }

      const acceptedCount = bufferedFiles.length;
      const rejectedCount = errors.length;
      const totalAttempted = acceptedCount + rejectedCount;

      if (rejectedCount === 1) {
        setUploadError(
          acceptedCount > 0
            ? `Naloženih ${acceptedCount}/${totalAttempted} datotek. Zavrnjena datoteka:\n• ${errors[0]!}`
            : errors[0]!
        );
      } else if (rejectedCount > 1) {
        const header =
          acceptedCount > 0
            ? `Naloženih ${acceptedCount}/${totalAttempted} datotek. Zavrnjene datoteke (${rejectedCount}):`
            : `Zavrnjene datoteke (${rejectedCount}):`;
        setUploadError(
          `${header}\n${errors.map((e) => `• ${e}`).join("\n")}`
        );
      }

      if (acceptedCount === 0) {
        if (totalAttempted > 0) {
          showToast({
            title: `Naloženih 0/${totalAttempted} datotek`,
            description: errors[0] || "Nobena datoteka ni bila sprejeta.",
            tone: "error",
            durationMs: 5000,
          });
        }
        return;
      }

      const batchDateSl =
        isoDateToSlovenianDate(batchReceiptDateIsoRef.current) ||
        getTodaySlovenianDate();
      const initialDates = deriveDateFields(batchDateSl);
      const currentCompanies = companiesRef.current;
      const defaultCompany =
        currentCompanies.find((c) => c.code === MAIN_COMPANY_CODE) ??
        currentCompanies.find(
          (c) => c.name.toUpperCase() === "INPRO GROUP D.O.O."
        ) ??
        currentCompanies[0] ??
        DEFAULT_COMPANIES[0]!;

      // Deterministična, nepodvojena dodelitev UID-jev in zaporednih ID-jev v eni atomski posodobitvi
      const existingIdsSnapshot = allDocumentsRef.current.map(
        (d) => d.metadata.id
      );
      const { ids: allocatedIds, nextIdAfter } = allocateSequentialBulkIds(
        nextIdRef.current,
        existingIdsSnapshot,
        bufferedFiles.length
      );
      nextIdRef.current = nextIdAfter;
      persistedNextIdRef.current = Math.max(
        persistedNextIdRef.current,
        nextIdAfter
      );
      setNextId(nextIdAfter);
      setStartingId(nextIdAfter);
      persistSettingsSnapshot({ nextId: nextIdAfter });

      const staged = bufferedFiles.map(({ file, bytes }, idx) => {
        const assignedId = allocatedIds[idx]!;
        const uid =
          typeof crypto !== "undefined" && "randomUUID" in crypto
            ? crypto.randomUUID()
            : `doc-${assignedId}-${Date.now()}-${idx}`;
        const previewUrl = URL.createObjectURL(file);
        urlsRef.current.add(previewUrl);
        const ext = extractSafeFileExtension(file.name) || ".pdf";
        const isAiCapable =
          isPdfFileName(file.name) ||
          isImageFileName(file.name) ||
          isTextExtractableFileName(file.name);

        const manualWarnings = !isAiCapable
          ? [
              "Tehnična datoteka (DWG) – AI branje ni mogoče, vnesite naslovnika in kratek opis.",
            ]
          : [];

        const manualLabel = !isAiCapable
          ? `Ročni vnos (${ext.slice(1).toUpperCase() || "datoteka"})`
          : undefined;

        const initialDoc: WorkspaceDocument = {
          uid,
          originalFileName: file.name,
          file,
          fileBytes: bytes,
          fileSizeBytes: bytes.byteLength,
          previewUrl,
          status: isAiCapable ? "queued" : "manual",
          provider: isAiCapable ? undefined : "manual",
          providerLabel: manualLabel,
          extractedTextPreview: null,
          metadata: {
            id: assignedId,
            datumA: initialDates.datumA,
            datumPrejema: initialDates.datumPrejema,
            datumDokumenta: "",
            mesecObracuna: initialDates.mesecObracuna,
            vrstaDokumenta: "POŠTA",
            podjetje: defaultCompany.name,
            sifraPodjetja: defaultCompany.code,
            stInterneFakture: "",
            stDobaviteljeveFakture: "",
            naslovnik: "",
            vrstaStoritve: "",
            neto: null,
            ddv: null,
            bruto: null,
            valuta: "EUR",
            placano: "",
            zalozenaSredstva: "",
            vkljuciVTerminskiPlan: false,
            imeDatotekePoMeri: "",
            fileExtension: ext,
          },
          confidence: { ...DEFAULT_CONFIDENCE },
          missingFields: ["naslovnik", "vrstaStoritve"],
          warnings: manualWarnings,
        };
        return { doc: initialDoc, bytes, isAiCapable };
      });

      const stagedDocs = staged.map((s) => s.doc);
      setAllDocuments((prev) => {
        const existingUids = new Set(prev.map((d) => d.uid));
        const uniqueStaged = stagedDocs.filter((d) => !existingUids.has(d.uid));
        return [...prev, ...uniqueStaged];
      });
      setSelectedUid((prev) => prev ?? stagedDocs[0]?.uid ?? null);

      // V brskalniškem načinu shrani originalne bajte (do 50 MB) zaporedno v IndexedDB brez sesutja transakcije
      if (isBrowserMode) {
        void saveBrowserFilesBatch(
          staged.map((s) => ({
            uid: s.doc.uid,
            fileName: s.doc.originalFileName,
            mimeType:
              s.doc.file?.type || getMimeTypeForFileName(s.doc.originalFileName),
            bytes: s.bytes,
          })),
          5
        );
      }

      if (rejectedCount === 0) {
        showToast({
          title: `Naloženih ${acceptedCount}/${totalAttempted} datotek`,
          description:
            acceptedCount === 1
              ? stagedDocs[0]?.originalFileName
              : "Vse datoteke so uspešno dodane v obdelavo.",
          tone: "success",
          durationMs: 3600,
        });
      } else {
        showToast({
          title: `Naloženih ${acceptedCount}/${totalAttempted} datotek (${rejectedCount} zavrnjenih)`,
          description: errors[0],
          tone: "warning",
          durationMs: 5500,
        });
      }

      const aiItems = staged.filter((s) => s.isAiCapable);
      if (aiItems.length > 0) {
        if (!queueRunningRef.current && queueRef.current.length === 0) {
          batchTotalRef.current = 0;
          batchCompletedRef.current = 0;
        }

        for (const item of aiItems) {
          if (item.doc.file) {
            queueRef.current.push({
              uid: item.doc.uid,
              file: item.doc.file,
              fileBytes: item.bytes,
            });
            batchTotalRef.current += 1;
          }
        }
        syncQueueProgress(true);
        void drainQueue();
      }
    },
    [drainQueue, showToast, syncQueueProgress]
  );

  const reanalyzeDocument = useCallback(
    async (
      uid: string,
      options?: {
        modelOverride?: AllowedGeminiModel;
        handwritingMode?: boolean;
        forceVision?: boolean;
      }
    ) => {
      const target = allDocumentsRef.current.find((d) => d.uid === uid);
      if (!target) return;
      if (target.status === "queued" || target.status === "processing") return;

      const failReanalyze = (errMsg: string) => {
        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === uid
              ? {
                  ...doc,
                  status: "error",
                  processingStartedAt: null,
                  processingLabel: null,
                  error: errMsg,
                  warnings: [errMsg],
                }
              : doc
          )
        );
      };

      let targetFile = target.file;
      let targetBytes = target.fileBytes ?? null;

      if ((!targetBytes || targetBytes.byteLength === 0) && targetFile) {
        try {
          targetBytes = new Uint8Array(await targetFile.arrayBuffer());
        } catch {
          targetBytes = null;
        }
      }

      if (
        (!targetBytes || targetBytes.byteLength === 0) &&
        storageModeRef.current === "browser"
      ) {
        const stored = await getBrowserFileBytes(uid);
        if (stored) {
          targetBytes = stored.bytes;
          targetFile = new File([stored.bytes.slice()], stored.fileName, {
            type: stored.mimeType || getMimeTypeForFileName(stored.fileName),
          });
        }
      }

      if (
        (!targetBytes || targetBytes.byteLength === 0) &&
        target.dbId &&
        storageModeRef.current !== "browser"
      ) {
        try {
          const pdfRes = await fetch(
            `/api/documents/${encodeURIComponent(target.dbId)}/pdf`
          );
          if (!pdfRes.ok) {
            failReanalyze(
              "Datoteke ni bilo mogoče prebrati iz lokalnega arhiva. Naložite dokument znova."
            );
            return;
          }
          const blob = await pdfRes.blob();
          targetBytes = new Uint8Array(await blob.arrayBuffer());
          targetFile = new File(
            [targetBytes.slice()],
            target.originalFileName || "dokument.pdf",
            {
              type:
                blob.type ||
                getMimeTypeForFileName(target.originalFileName || "dokument.pdf"),
            }
          );
        } catch {
          failReanalyze(
            "Datoteke ni bilo mogoče prebrati iz lokalnega arhiva. Naložite dokument znova."
          );
          return;
        }
      }

      if (!targetBytes || targetBytes.byteLength === 0) {
        failReanalyze(
          "Izvirnih bajtov dokumenta ni več v pomnilniku. Naložite datoteko znova in ponovite AI branje."
        );
        return;
      }

      if (!targetFile) {
        targetFile = new File(
          [targetBytes.slice()],
          target.originalFileName || "dokument.pdf",
          {
            type: getMimeTypeForFileName(
              target.originalFileName || "dokument.pdf"
            ),
          }
        );
      }

      const resolvedByteSize = targetBytes.byteLength;
      if (
        storageModeRef.current === "browser" &&
        resolvedByteSize > maxUploadMbRef.current * 1024 * 1024
      ) {
        failReanalyze(
          `Datoteka presega spletno omejitev ${maxUploadMbRef.current} MB na posamezno datoteko za AI branje.`
        );
        return;
      }
      if (
        !isPdfFileName(targetFile.name) &&
        !isImageFileName(targetFile.name) &&
        !isTextExtractableFileName(targetFile.name)
      ) {
        failReanalyze("Te vrste datoteke ni mogoče znova poslati v AI branje.");
        return;
      }

      const handwritingMode = Boolean(options?.handwritingMode);
      const previousWasWeak =
        target.status === "error" ||
        target.status === "manual" ||
        target.provider === "mock" ||
        target.provider === "manual" ||
        target.warnings.some((w) =>
          /izbrisljivega besedila|skeniran|ročni vnos/i.test(w)
        );
      const forceVision =
        Boolean(options?.forceVision) ||
        handwritingMode ||
        previousWasWeak ||
        isImageFileName(targetFile.name);

      let pageImages:
        | Array<{ mimeType: string; bytes: Uint8Array; fileName: string }>
        | undefined;
      const willUseClientLightweight =
        storageModeRef.current === "browser" &&
        resolvedByteSize > VERCEL_SAFE_UPLOAD_BYTES;
      if (handwritingMode && isPdfFileName(targetFile.name) && !willUseClientLightweight) {
        const remainingVisionBudget =
          maxUploadMbRef.current * 1024 * 1024 -
          resolvedByteSize -
          192 * 1024;
        if (remainingVisionBudget >= 256 * 1024) {
          const rendered = await renderPdfPagesForVision(targetBytes, {
            maxPages: 3,
            scale: 2,
            maxTotalBytes: remainingVisionBudget,
          });
          if (rendered.length > 0) {
            pageImages = rendered;
          }
        }
      }

      const resolvedFile: File = targetFile;
      const resolvedBytes: Uint8Array = targetBytes;
      const processingLabel = handwritingMode
        ? `Natančno berem rokopis (${HANDWRITING_PRECISION_MODEL})...`
        : forceVision
        ? "Vizualno berem dokument z Gemini Vision..."
        : "Ponovno berem dokument z AI...";

      cancelledUidsRef.current.delete(uid);
      if (!queueRunningRef.current && queueRef.current.length === 0) {
        batchTotalRef.current = 0;
        batchCompletedRef.current = 0;
      }
      const existingQueued = queueRef.current.find((q) => q.uid === uid);
      if (existingQueued) {
        existingQueued.file = resolvedFile;
        existingQueued.fileBytes = resolvedBytes;
        existingQueued.modelOverride = handwritingMode
          ? HANDWRITING_PRECISION_MODEL
          : options?.modelOverride;
        existingQueued.handwritingMode = handwritingMode;
        existingQueued.forceVision = forceVision;
        existingQueued.pageImages = pageImages;
        existingQueued.processingLabel = processingLabel;
      } else {
        queueRef.current.push({
          uid: target.uid,
          file: resolvedFile,
          fileBytes: resolvedBytes,
          modelOverride: handwritingMode
            ? HANDWRITING_PRECISION_MODEL
            : options?.modelOverride,
          handwritingMode,
          forceVision,
          pageImages,
          processingLabel,
        });
        batchTotalRef.current += 1;
      }
      syncQueueProgress(true);

      setAllDocuments((prev) =>
        prev.map((doc) =>
          doc.uid === uid
            ? {
                ...doc,
                file: resolvedFile,
                fileBytes: resolvedBytes,
                fileSizeBytes: resolvedBytes.byteLength,
                status: "queued",
                processingStartedAt: null,
                processingLabel,
                error: undefined,
              }
            : doc
        )
      );

      void drainQueue();
    },
    [drainQueue, syncQueueProgress]
  );

  const updateDocumentMetadata = useCallback(
    (uid: string, patch: Partial<DocumentMetadata>) => {
      let updatedSnapshot: WorkspaceDocument[] | null = null;
      let shouldSyncBrowser = false;
      let localPatchTarget: { dbId: string; metadata: DocumentMetadata } | null =
        null;

      setAllDocuments((prev) => {
        const next = prev.map((doc) => {
          if (doc.uid !== uid) return doc;
          const nextMeta: DocumentMetadata = {
            ...doc.metadata,
            ...patch,
          };

          if (patch.datumPrejema !== undefined) {
            nextMeta.datumA = computeDatumA(patch.datumPrejema);
            nextMeta.mesecObracuna = computeMesecObracuna(patch.datumPrejema);
          }

          if (patch.podjetje !== undefined && patch.sifraPodjetja === undefined) {
            const matched = companiesRef.current.find(
              (c) =>
                c.name.trim().toUpperCase() ===
                patch.podjetje!.trim().toUpperCase()
            );
            if (matched) {
              nextMeta.sifraPodjetja = matched.code;
            }
          } else if (
            patch.sifraPodjetja !== undefined &&
            patch.podjetje === undefined
          ) {
            nextMeta.sifraPodjetja = patch.sifraPodjetja;
            const trimmedCode = patch.sifraPodjetja.trim().toUpperCase();
            if (trimmedCode) {
              const matchedByCode = companiesRef.current.find(
                (c) => c.code.trim().toUpperCase() === trimmedCode
              );
              if (matchedByCode) {
                nextMeta.podjetje = matchedByCode.name;
              }
            }
          }

          if (
            nextMeta.vrstaDokumenta === "POŠTA" ||
            nextMeta.vrstaDokumenta === "DOPIS"
          ) {
            nextMeta.stInterneFakture = "";
            nextMeta.stDobaviteljeveFakture = "";
          } else if (
            nextMeta.vrstaDokumenta === "P_RAČUN" &&
            (patch.stDobaviteljeveFakture !== undefined ||
              patch.vrstaDokumenta === "P_RAČUN") &&
            (!doc.metadata.stInterneFakture.trim() ||
              doc.metadata.stInterneFakture ===
                doc.metadata.stDobaviteljeveFakture)
          ) {
            nextMeta.stInterneFakture = nextMeta.stDobaviteljeveFakture;
          }

          const ownCompanyNaslovnik = isOwnCompanyName(
            nextMeta.naslovnik,
            companies
          );
          const suspiciousYear = findSuspiciousYearInDescription(
            nextMeta.vrstaStoritve,
            nextMeta.datumPrejema
          );
          const genericHandwritingDesc = isGenericHandwritingDescription(
            nextMeta.vrstaDokumenta,
            nextMeta.vrstaStoritve
          );
          const remainingMissing: Array<keyof DocumentMetadata> = [];
          if (!isValidSlovenianDate(nextMeta.datumPrejema)) {
            remainingMissing.push("datumPrejema");
          }
          if (!nextMeta.naslovnik.trim() || ownCompanyNaslovnik) {
            remainingMissing.push("naslovnik");
          }
          if (
            (!isInvoiceType(nextMeta.vrstaDokumenta) &&
              !nextMeta.vrstaStoritve.trim()) ||
            suspiciousYear !== null ||
            genericHandwritingDesc
          ) {
            remainingMissing.push("vrstaStoritve");
          }
          if (
            nextMeta.vrstaDokumenta === "P_RAČUN" &&
            !nextMeta.stDobaviteljeveFakture.trim()
          ) {
            remainingMissing.push("stDobaviteljeveFakture");
          }
          if (
            nextMeta.vrstaDokumenta === "I_RAČUN" &&
            !nextMeta.stInterneFakture.trim()
          ) {
            remainingMissing.push("stInterneFakture");
          }

          const mathCheck = checkInvoiceMath(
            nextMeta.neto,
            nextMeta.ddv,
            nextMeta.bruto
          );
          const filteredWarnings = doc.warnings.filter(
            (w) =>
              w !== OWN_COMPANY_RECIPIENT_WARNING &&
              w !== GENERIC_HANDWRITING_DESCRIPTION_WARNING &&
              !w.startsWith("Preverite letnico v opisu (") &&
              !w.startsWith("Opozorilo pri zneskih:") &&
              !(
                patch.datumPrejema !== undefined &&
                isValidSlovenianDate(nextMeta.datumPrejema) &&
                (w.startsWith("Datuma prejema") ||
                  w.startsWith("Datuma na dokumentu"))
              )
          );
          if (ownCompanyNaslovnik) {
            filteredWarnings.push(OWN_COMPANY_RECIPIENT_WARNING);
          }
          if (suspiciousYear !== null) {
            filteredWarnings.push(formatSuspiciousYearWarning(suspiciousYear));
          }
          if (genericHandwritingDesc) {
            filteredWarnings.push(GENERIC_HANDWRITING_DESCRIPTION_WARNING);
          }
          if (!mathCheck.valid) {
            const sym = getCurrencySymbol(nextMeta.valuta);
            filteredWarnings.push(
              `Opozorilo pri zneskih: neto + DDV (${mathCheck.expectedBruto?.toFixed(2)} ${sym}) se ne ujema z bruto zneskom (${nextMeta.bruto?.toFixed(2)} ${sym}).`
            );
          }

          const patchedKeys = Object.keys(patch) as Array<keyof DocumentMetadata>;
          const remainingUncertain = (doc.uncertainFields ?? []).filter(
            (f) => !patchedKeys.includes(f)
          );

          const nextConfidence = { ...doc.confidence };
          for (const key of patchedKeys) {
            if (key === "datumPrejema" || key === "datumA" || key === "mesecObracuna") {
              if (isValidSlovenianDate(nextMeta.datumPrejema)) {
                nextConfidence.datumPrejema = "high";
                nextConfidence.mesecObracuna = "high";
              }
            } else if (key === "naslovnik") {
              nextConfidence.naslovnik = ownCompanyNaslovnik ? "low" : "high";
            } else if (key === "vrstaStoritve") {
              nextConfidence.vrstaStoritve =
                suspiciousYear !== null || genericHandwritingDesc
                  ? "low"
                  : "high";
            } else if (key in nextConfidence) {
              (nextConfidence as Record<string, "high" | "medium" | "low">)[key] =
                "high";
            }
          }
          if (suspiciousYear !== null || genericHandwritingDesc) {
            nextConfidence.vrstaStoritve = "low";
          } else if (patch.datumPrejema !== undefined || patch.vrstaDokumenta !== undefined) {
            nextConfidence.vrstaStoritve =
              isInvoiceType(nextMeta.vrstaDokumenta) || nextMeta.vrstaStoritve.trim()
                ? "high"
                : "low";
          }

          const nextStatus = evaluateDocumentStatus(
            nextMeta,
            remainingMissing,
            filteredWarnings,
            doc.status === "confirmed",
            remainingUncertain,
            doc.provider === "manual"
          );

          if (
            storageModeRef.current !== "browser" &&
            doc.status === "confirmed" &&
            doc.dbId &&
            (patch.placano !== undefined ||
              patch.zalozenaSredstva !== undefined ||
              patch.vkljuciVTerminskiPlan !== undefined)
          ) {
            localPatchTarget = { dbId: doc.dbId, metadata: nextMeta };
          }

          if (
            storageModeRef.current === "browser" &&
            (doc.status === "confirmed" || nextStatus === "confirmed")
          ) {
            shouldSyncBrowser = true;
          }

          return {
            ...doc,
            metadata: nextMeta,
            confidence: nextConfidence,
            missingFields: remainingMissing,
            uncertainFields: remainingUncertain,
            warnings: filteredWarnings,
            status: nextStatus,
          };
        });
        updatedSnapshot = next;
        return next;
      });

      if (localPatchTarget) {
        const { dbId, metadata } = localPatchTarget as {
          dbId: string;
          metadata: DocumentMetadata;
        };
        void fetch(`/api/documents/${encodeURIComponent(dbId)}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ metadata }),
        }).catch(() => {});
      }

      if (shouldSyncBrowser && updatedSnapshot) {
        syncBrowserLedger(updatedSnapshot);
      }
    },
    [companies, syncBrowserLedger]
  );

  const persistConfirmedDocument = useCallback(
    async (
      uid: string,
      file: File | null,
      metadata: DocumentMetadata,
      existingDbId?: string | null
    ): Promise<{ ok: boolean; error?: string; warnings?: string[] }> => {
      if (storageModeRef.current === "browser") {
        const target = allDocumentsRef.current.find((d) => d.uid === uid);
        if (target) {
          await persistBrowserBytes(
            uid,
            target.originalFileName,
            file ?? target.file,
            target.fileBytes
          );
        }
        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === uid
              ? {
                  ...doc,
                  dbId: null,
                  localArchiveRelPath: null,
                  archiveState: "saved",
                  archiveSummary: "Shranjeno v brskalniku",
                  archiveWarnings: [],
                }
              : doc
          )
        );
        return { ok: true, warnings: [] };
      }

      try {
        const rule = filenameRuleRef.current;
        const hasCustomRule =
          rule.mode === "custom" && rule.template.trim().length > 0;

        let response: Response;
        if (file) {
          const formData = new FormData();
          formData.append("file", file);
          formData.append("document", JSON.stringify(metadata));
          if (hasCustomRule) {
            formData.append("filenameTemplate", rule.template.trim());
            formData.append("filenameCaseStyle", rule.caseStyle);
          }
          response = await fetch("/api/documents", {
            method: "POST",
            body: formData,
          });
        } else if (existingDbId) {
          response = await fetch(
            `/api/documents/${encodeURIComponent(existingDbId)}`,
            {
              method: "PATCH",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({
                metadata,
                ...(hasCustomRule
                  ? {
                      filenameTemplate: rule.template.trim(),
                      filenameCaseStyle: rule.caseStyle,
                    }
                  : {}),
              }),
            }
          );
        } else {
          return {
            ok: false,
            error: "Datoteka za lokalno shranjevanje ni na voljo.",
          };
        }

        const payload = (await response.json().catch(() => ({}))) as {
          ok?: boolean;
          id?: string | null;
          document?: {
            id?: string;
            localArchiveRelPath?: string | null;
          } | null;
          localArchiveRelPath?: string | null;
          nextId?: number;
          warnings?: string[];
          error?: string;
        };

        if (!response.ok || !payload.ok) {
          const errorMessage =
            payload.error || "Shranjevanje dokumenta na disk ni uspelo.";
          setAllDocuments((prev) =>
            prev.map((doc) =>
              doc.uid === uid
                ? {
                    ...doc,
                    localArchiveRelPath:
                      payload.localArchiveRelPath ?? doc.localArchiveRelPath,
                    archiveState: "warning",
                    archiveSummary: "Lokalno shranjevanje ni uspelo",
                    archiveWarnings: [errorMessage],
                  }
                : doc
            )
          );
          return { ok: false, error: errorMessage };
        }

        const warnings = Array.isArray(payload.warnings)
          ? payload.warnings
          : [];
        const savedId = payload.id ?? payload.document?.id ?? existingDbId ?? null;
        const savedRelPath =
          payload.localArchiveRelPath ??
          payload.document?.localArchiveRelPath ??
          null;

        if (typeof payload.nextId === "number" && payload.nextId >= 1) {
          const bumpedNext = Math.max(
            persistedNextIdRef.current,
            nextIdRef.current,
            payload.nextId
          );
          persistedNextIdRef.current = bumpedNext;
          nextIdRef.current = bumpedNext;
          setNextId(bumpedNext);
          setStartingId(bumpedNext);
          persistSettingsSnapshot({ nextId: bumpedNext }, { syncServer: false });
        }

        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === uid
              ? {
                  ...doc,
                  dbId: savedId,
                  localArchiveRelPath: savedRelPath,
                  archiveState: warnings.length > 0 ? "warning" : "saved",
                  archiveSummary: file
                    ? "Shranjeno lokalno"
                    : "Posodobljeno lokalno",
                  archiveWarnings: warnings,
                }
              : doc
          )
        );
        return { ok: true, warnings };
      } catch {
        const networkError =
          "Povezava s strežnikom za lokalno shranjevanje ni uspela.";
        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === uid
              ? {
                  ...doc,
                  archiveState: "warning",
                  archiveSummary: "Napaka pri lokalnem shranjevanju",
                  archiveWarnings: [networkError],
                }
              : doc
          )
        );
        return { ok: false, error: networkError };
      }
    },
    [persistBrowserBytes]
  );

  const confirmDocument = useCallback(
    (uid: string): { ok: boolean; error?: string } => {
      const target = allDocumentsRef.current.find((d) => d.uid === uid);
      if (!target) return { ok: false, error: "Dokument ni najden." };
      if (target.status === "queued" || target.status === "processing") {
        return {
          ok: false,
          error: "Dokument še ni pregledan, poskusite malo kasneje.",
        };
      }

      const syncedDates = deriveDateFields(target.metadata.datumPrejema);
      const normalizedCandidate: DocumentMetadata = {
        ...target.metadata,
        ...syncedDates,
        naslovnik: target.metadata.naslovnik.trim().toUpperCase(),
        vrstaStoritve: target.metadata.vrstaStoritve.trim().toUpperCase(),
      };

      const parsed = DocumentMetadataSchema.safeParse(normalizedCandidate);
      if (!parsed.success) {
        const firstIssue =
          parsed.error.issues[0]?.message ?? "Preverite obvezna polja.";
        return { ok: false, error: firstIssue };
      }

      const isBrowserMode = storageModeRef.current === "browser";
      const updatedList = allDocumentsRef.current.map((doc) =>
        doc.uid === uid
          ? {
              ...doc,
              metadata: parsed.data,
              missingFields: [],
              uncertainFields: [],
              status: "confirmed" as const,
              dbId: isBrowserMode ? null : doc.dbId,
              localArchiveRelPath: isBrowserMode
                ? null
                : doc.localArchiveRelPath,
              archiveState: isBrowserMode
                ? ("saved" as const)
                : ("saving" as const),
              archiveSummary: isBrowserMode
                ? "Shranjeno v brskalniku"
                : "Shranjujem lokalno...",
              archiveWarnings: [],
            }
          : doc
      );
      setAllDocuments(updatedList);
      if (parsed.data.id + 1 > nextIdRef.current) {
        const bumped = parsed.data.id + 1;
        nextIdRef.current = bumped;
        persistedNextIdRef.current = Math.max(persistedNextIdRef.current, bumped);
        setNextId(bumped);
        setStartingId(bumped);
        persistSettingsSnapshot({ nextId: bumped });
      }
      if (isBrowserMode) {
        syncBrowserLedger(updatedList, parsed.data.id + 1);
        void persistBrowserBytes(
          uid,
          target.originalFileName,
          target.file,
          target.fileBytes
        );
      } else {
        void persistConfirmedDocument(
          uid,
          target.file,
          parsed.data,
          target.dbId
        );
      }

      const nextUid = findNextDocumentUidAfterConfirm(updatedList, uid);
      if (nextUid) {
        setSelectedUid(nextUid);
      }

      return { ok: true };
    },
    [persistBrowserBytes, persistConfirmedDocument, syncBrowserLedger]
  );

  const saveConfirmedDocumentChanges = useCallback(
    async (
      uid: string,
      nextMetadata: DocumentMetadata
    ): Promise<{ ok: boolean; error?: string; warnings?: string[] }> => {
      const target = allDocumentsRef.current.find((d) => d.uid === uid);
      if (!target) {
        return { ok: false, error: "Dokument ni najden." };
      }

      const trimmedDate = nextMetadata.datumPrejema.trim();
      const syncedDates = deriveDateFields(trimmedDate);
      const matchedCompany = companiesRef.current.find(
        (c) => c.name.toUpperCase() === nextMetadata.podjetje.trim().toUpperCase()
      );
      const resolvedPodjetje = matchedCompany?.name ?? nextMetadata.podjetje.trim();
      const explicitSifra = nextMetadata.sifraPodjetja.trim();
      const resolvedSifra = explicitSifra || matchedCompany?.code || MAIN_COMPANY_CODE;

      const invoiceDoc = isInvoiceType(nextMetadata.vrstaDokumenta);
      const cleanDob = invoiceDoc ? nextMetadata.stDobaviteljeveFakture.trim() : "";
      let cleanInt = invoiceDoc ? nextMetadata.stInterneFakture.trim() : "";
      if (nextMetadata.vrstaDokumenta === "P_RAČUN" && !cleanInt && cleanDob) {
        cleanInt = cleanDob;
      }

      const preservedExt =
        nextMetadata.fileExtension ??
        target.metadata.fileExtension ??
        (extractSafeFileExtension(target.originalFileName) || ".pdf");

      const candidate: DocumentMetadata = {
        ...nextMetadata,
        ...syncedDates,
        podjetje: resolvedPodjetje,
        sifraPodjetja: resolvedSifra,
        stInterneFakture: cleanInt,
        stDobaviteljeveFakture: cleanDob,
        naslovnik: replaceUnderscoresWithSpaces(nextMetadata.naslovnik).toUpperCase(),
        vrstaStoritve: replaceUnderscoresWithSpaces(
          nextMetadata.vrstaStoritve
        ).toUpperCase(),
        fileExtension: preservedExt,
      };

      const parsed = DocumentMetadataSchema.safeParse(candidate);
      if (!parsed.success) {
        return {
          ok: false,
          error:
            parsed.error.issues[0]?.message ?? "Posodobljeni podatki niso veljavni.",
        };
      }

      const validMeta = parsed.data;
      const nextWarnings: string[] = [];
      if (isOwnCompanyName(validMeta.naslovnik, companiesRef.current)) {
        nextWarnings.push(OWN_COMPANY_RECIPIENT_WARNING);
      }
      const suspiciousYear = findSuspiciousYearInDescription(
        validMeta.vrstaStoritve,
        validMeta.datumPrejema
      );
      if (suspiciousYear !== null) {
        nextWarnings.push(formatSuspiciousYearWarning(suspiciousYear));
      }
      if (
        isGenericHandwritingDescription(
          validMeta.vrstaDokumenta,
          validMeta.vrstaStoritve
        )
      ) {
        nextWarnings.push(GENERIC_HANDWRITING_DESCRIPTION_WARNING);
      }
      const mathCheck = checkInvoiceMath(
        validMeta.neto,
        validMeta.ddv,
        validMeta.bruto
      );
      if (!mathCheck.valid) {
        const sym = getCurrencySymbol(validMeta.valuta);
        nextWarnings.push(
          `Opozorilo pri zneskih: neto + DDV (${mathCheck.expectedBruto?.toFixed(2)} ${sym}) se ne ujema z bruto zneskom (${validMeta.bruto?.toFixed(2)} ${sym}).`
        );
      }

      const nextConfidence: FieldConfidenceMap = {
        ...target.confidence,
        datumPrejema: "high",
        datumDokumenta: validMeta.datumDokumenta ? "high" : "medium",
        mesecObracuna: "high",
        vrstaDokumenta: "high",
        podjetje: "high",
        sifraPodjetja: "high",
        stInterneFakture: "high",
        stDobaviteljeveFakture: "high",
        naslovnik: isOwnCompanyName(validMeta.naslovnik, companiesRef.current)
          ? "low"
          : "high",
        vrstaStoritve:
          suspiciousYear !== null ||
          isGenericHandwritingDescription(
            validMeta.vrstaDokumenta,
            validMeta.vrstaStoritve
          )
            ? "low"
            : "high",
        neto: mathCheck.valid ? "high" : "low",
        ddv: mathCheck.valid ? "high" : "low",
        bruto: mathCheck.valid ? "high" : "low",
        valuta: "high",
        placano: "high",
        zalozenaSredstva: "high",
      };

      const isBrowserMode = storageModeRef.current === "browser";
      if (isBrowserMode) {
        const updatedList = allDocumentsRef.current.map((doc) =>
          doc.uid === uid
            ? {
                ...doc,
                metadata: validMeta,
                confidence: nextConfidence,
                missingFields: [],
                uncertainFields: [],
                warnings: nextWarnings,
                status: "confirmed" as const,
                dbId: null,
                localArchiveRelPath: null,
                archiveState: "saved" as const,
                archiveSummary: "Spremembe shranjene v brskalniku",
                archiveWarnings: [],
              }
            : doc
        );
        setAllDocuments(updatedList);
        syncBrowserLedger(updatedList, validMeta.id + 1);
        return { ok: true, warnings: [] };
      }

      if (!target.dbId) {
        const persistRes = await persistConfirmedDocument(
          uid,
          target.file,
          validMeta,
          null
        );
        if (!persistRes.ok) {
          return persistRes;
        }
        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === uid
              ? {
                  ...doc,
                  metadata: validMeta,
                  confidence: nextConfidence,
                  missingFields: [],
                  uncertainFields: [],
                  warnings: nextWarnings,
                  status: "confirmed" as const,
                }
              : doc
          )
        );
        return { ok: true, warnings: persistRes.warnings ?? [] };
      }

      try {
        const rule = filenameRuleRef.current;
        const hasCustomRule =
          rule.mode === "custom" && rule.template.trim().length > 0;

        const response = await fetch(
          `/api/documents/${encodeURIComponent(target.dbId)}`,
          {
            method: "PATCH",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              metadata: validMeta,
              ...(hasCustomRule
                ? {
                    filenameTemplate: rule.template.trim(),
                    filenameCaseStyle: rule.caseStyle,
                  }
                : {}),
            }),
          }
        );

        const payload = (await response.json().catch(() => ({}))) as {
          ok?: boolean;
          document?: {
            id?: string;
            localArchiveRelPath?: string | null;
          } | null;
          localArchiveRelPath?: string | null;
          nextId?: number;
          warnings?: string[];
          error?: string;
        };

        if (!response.ok || !payload.ok) {
          return {
            ok: false,
            error:
              payload.error || "Shranjevanje sprememb dokumenta na strežnik ni uspelo.",
          };
        }

        const payloadWarnings = Array.isArray(payload.warnings)
          ? payload.warnings
          : [];
        const savedId = payload.document?.id ?? target.dbId;
        const savedRelPath =
          payload.document?.localArchiveRelPath ??
          payload.localArchiveRelPath ??
          target.localArchiveRelPath;

        if (typeof payload.nextId === "number" && payload.nextId >= 1) {
          const bumpedNext = Math.max(
            persistedNextIdRef.current,
            nextIdRef.current,
            payload.nextId
          );
          persistedNextIdRef.current = bumpedNext;
          nextIdRef.current = bumpedNext;
          setNextId(bumpedNext);
          setStartingId(bumpedNext);
          persistSettingsSnapshot({ nextId: bumpedNext }, { syncServer: false });
        }

        setAllDocuments((prev) =>
          prev.map((doc) =>
            doc.uid === uid
              ? {
                  ...doc,
                  metadata: validMeta,
                  confidence: nextConfidence,
                  missingFields: [],
                  uncertainFields: [],
                  warnings: nextWarnings,
                  status: "confirmed" as const,
                  dbId: savedId,
                  localArchiveRelPath: savedRelPath,
                  archiveState: payloadWarnings.length > 0 ? "warning" : "saved",
                  archiveSummary: "Posodobljeno lokalno",
                  archiveWarnings: payloadWarnings,
                }
              : doc
          )
        );
        return { ok: true, warnings: payloadWarnings };
      } catch {
        return {
          ok: false,
          error: "Povezava s strežnikom za shranjevanje sprememb ni uspela.",
        };
      }
    },
    [persistConfirmedDocument, syncBrowserLedger]
  );

  const dismissBulkConfirmSummary = useCallback(() => {
    if (bulkConfirmLockRef.current) return;
    setBulkConfirmState(null);
  }, []);

  const confirmAllDocuments = useCallback(
    async (options?: { onlyComplete?: boolean }) => {
      if (bulkConfirmLockRef.current) return;

      const onlyComplete = options?.onlyComplete === true;
      const candidates = allDocumentsRef.current.filter(
        (d) =>
          !d.archivedOffDesk &&
          d.status !== "confirmed" &&
          d.status !== "queued" &&
          d.status !== "processing" &&
          (!onlyComplete || getDocumentAttentionReason(d, companiesRef.current) === null)
      );
      if (candidates.length === 0) return;

    bulkConfirmLockRef.current = true;
    const errors: BulkConfirmErrorItem[] = [];
    let succeeded = 0;
    let failed = 0;

    setBulkConfirmState({
      running: true,
      current: 0,
      total: candidates.length,
      succeeded: 0,
      failed: 0,
      errors: [],
    });

    try {
      for (let idx = 0; idx < candidates.length; idx++) {
        const snapshot = candidates[idx]!;
        const currentDoc =
          allDocumentsRef.current.find((d) => d.uid === snapshot.uid) ??
          snapshot;

        setBulkConfirmState({
          running: true,
          current: idx + 1,
          total: candidates.length,
          succeeded,
          failed,
          errors: [...errors],
        });

        const syncedDates = deriveDateFields(currentDoc.metadata.datumPrejema);
        const normalizedCandidate: DocumentMetadata = {
          ...currentDoc.metadata,
          ...syncedDates,
          naslovnik: currentDoc.metadata.naslovnik.trim().toUpperCase(),
          vrstaStoritve: currentDoc.metadata.vrstaStoritve.trim().toUpperCase(),
        };

        const parsed = DocumentMetadataSchema.safeParse(normalizedCandidate);
        if (!parsed.success) {
          failed += 1;
          errors.push({
            id: currentDoc.metadata.id,
            fileName: currentDoc.originalFileName,
            reason:
              parsed.error.issues[0]?.message ?? "Preverite obvezna polja.",
          });
          setBulkConfirmState({
            running: true,
            current: idx + 1,
            total: candidates.length,
            succeeded,
            failed,
            errors: [...errors],
          });
          continue;
        }

        const isBrowserMode = storageModeRef.current === "browser";
        let latestList: WorkspaceDocument[] | null = null;

        setAllDocuments((prev) => {
          const next = prev.map((doc) =>
            doc.uid === currentDoc.uid
              ? {
                  ...doc,
                  metadata: parsed.data,
                  missingFields: [],
                  uncertainFields: [],
                  status: "confirmed" as const,
                  dbId: isBrowserMode ? null : doc.dbId,
                  localArchiveRelPath: isBrowserMode
                    ? null
                    : doc.localArchiveRelPath,
                  archiveState: isBrowserMode
                    ? ("saved" as const)
                    : ("saving" as const),
                  archiveSummary: isBrowserMode
                    ? "Shranjeno v brskalniku"
                    : "Shranjujem lokalno...",
                  archiveWarnings: [],
                }
              : doc
          );
          latestList = next;
          return next;
        });

        if (isBrowserMode) {
          if (latestList) {
            syncBrowserLedger(latestList, parsed.data.id + 1);
          }
          await persistBrowserBytes(
            currentDoc.uid,
            currentDoc.originalFileName,
            currentDoc.file,
            currentDoc.fileBytes
          );
          succeeded += 1;
        } else {
          const persistRes = await persistConfirmedDocument(
            currentDoc.uid,
            currentDoc.file,
            parsed.data,
            currentDoc.dbId
          );

          if (!persistRes.ok) {
            const reason =
              persistRes.error || "Shranjevanje dokumenta na disk ni uspelo.";
            failed += 1;
            errors.push({
              id: currentDoc.metadata.id,
              fileName: currentDoc.originalFileName,
              reason,
            });
            setAllDocuments((prev) =>
              prev.map((doc) =>
                doc.uid === currentDoc.uid
                  ? {
                      ...doc,
                      status: evaluateDocumentStatus(
                        parsed.data,
                        [],
                        [reason],
                        false,
                        [],
                        currentDoc.provider === "manual"
                      ),
                    }
                  : doc
              )
            );
          } else {
            succeeded += 1;
          }
        }

        setBulkConfirmState({
          running: true,
          current: idx + 1,
          total: candidates.length,
          succeeded,
          failed,
          errors: [...errors],
        });
      }
    } finally {
      bulkConfirmLockRef.current = false;
      setBulkConfirmState({
        running: false,
        current: candidates.length,
        total: candidates.length,
        succeeded,
        failed,
        errors,
      });
    }
  }, [persistBrowserBytes, persistConfirmedDocument, syncBrowserLedger]);

  const downloadWorkspaceZip = useCallback(async (): Promise<{
    ok: boolean;
    fileName?: string;
    count?: number;
    error?: string;
  }> => {
    setZipExportError(null);
    const readyDocs = allDocumentsRef.current.filter(
      (d) =>
        !d.archivedOffDesk &&
        d.status !== "queued" &&
        d.status !== "processing"
    );
    if (readyDocs.length === 0) {
      const msg = "Na Delovni mizi ni obdelanih dokumentov za ZIP prenos.";
      setZipExportError(msg);
      return { ok: false, error: msg };
    }

    setZipExporting(true);
    try {
      const entries: ZipDocumentEntry[] = [];

      for (const doc of readyDocs) {
        let bytes: Uint8Array | null = doc.fileBytes ? doc.fileBytes.slice() : null;

        if (!bytes && doc.file) {
          bytes = new Uint8Array(await doc.file.arrayBuffer());
        }

        if (!bytes && storageModeRef.current === "browser") {
          const stored = await getBrowserFileBytes(doc.uid);
          if (stored) {
            bytes = stored.bytes;
          }
        }

        if (!bytes && doc.dbId && storageModeRef.current !== "browser") {
          const res = await fetch(
            `/api/documents/${encodeURIComponent(doc.dbId)}/pdf`
          );
          if (!res.ok) {
            throw new Error(
              `Datoteka za dokument #${doc.metadata.id} ni na voljo.`
            );
          }
          bytes = new Uint8Array(await res.arrayBuffer());
        }

        if (!bytes) {
          throw new Error(
            `Datoteka za dokument #${doc.metadata.id} ni na voljo za prenos.`
          );
        }

        const resolvedExt =
          doc.metadata.fileExtension ||
          extractSafeFileExtension(doc.originalFileName) ||
          ".pdf";

        entries.push({
          document: {
            ...doc.metadata,
            fileExtension: resolvedExt,
          },
          originalFileName: doc.originalFileName,
          bytes,
        });
      }

      const activeOptions = getActiveFilenameOptions(filenameRuleRef.current);
      const { zip } = buildRenamedZipArchive(entries, activeOptions);
      const zipBlob = await zip.generateAsync({
        type: "blob",
        compression: "DEFLATE",
        compressionOptions: { level: 6 },
      });

      const batchDateSl =
        isoDateToSlovenianDate(batchReceiptDateIsoRef.current) ||
        getTodaySlovenianDate();
      const downloadName = `INPRO_GROUP_preimenovani_${batchDateSl}.zip`;

      const url = URL.createObjectURL(zipBlob);
      const anchor = document.createElement("a");
      anchor.href = url;
      anchor.download = downloadName;
      document.body.appendChild(anchor);
      anchor.click();
      anchor.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      return { ok: true, fileName: downloadName, count: entries.length };
    } catch (err) {
      const msg =
        err instanceof Error
          ? err.message
          : "Prenos preimenovanih datotek v ZIP arhivu ni uspel.";
      setZipExportError(msg);
      return { ok: false, error: msg };
    } finally {
      setZipExporting(false);
    }
  }, []);

  const removeDocument = useCallback(
    (uid: string) => {
      const targetToDelete = allDocumentsRef.current.find((d) => d.uid === uid);
      const isBrowserMode = storageModeRef.current === "browser";
      if (isBrowserMode) {
        void deleteBrowserFileBytes(uid);
      } else if (targetToDelete?.dbId) {
        void fetch(
          `/api/documents/${encodeURIComponent(targetToDelete.dbId)}`,
          { method: "DELETE" }
        ).catch(() => {});
      }

      cancelledUidsRef.current.add(uid);
      queueRef.current = queueRef.current.filter((item) => item.uid !== uid);
      let nextSnapshot: WorkspaceDocument[] | null = null;
      setAllDocuments((prev) => {
        const target = prev.find((d) => d.uid === uid);
        if (target && target.previewUrl.startsWith("blob:")) {
          URL.revokeObjectURL(target.previewUrl);
          urlsRef.current.delete(target.previewUrl);
        }
        const next = prev.filter((d) => d.uid !== uid);
        nextSnapshot = next;
        setSelectedUid((currentSelected) => {
          if (currentSelected !== uid) return currentSelected;
          return next.find((d) => !d.archivedOffDesk)?.uid ?? null;
        });
        return next;
      });
      if (isBrowserMode && nextSnapshot) {
        syncBrowserLedger(nextSnapshot);
      }
      if (
        nextSnapshot &&
        (nextSnapshot as WorkspaceDocument[]).every((d) => d.archivedOffDesk) &&
        !queueRunningRef.current &&
        queueRef.current.length === 0
      ) {
        batchTimerRef.current = resetBatchTimer();
        batchSummaryDismissedRef.current = false;
        currentProcessingStartedAtRef.current = null;
        syncQueueProgress(false);
      }
    },
    [syncBrowserLedger, syncQueueProgress]
  );

  const clearConfirmedFromDesk = useCallback((): number => {
    let clearedCount = 0;
    const remainingDeskUids: string[] = [];
    const isBrowserMode = storageModeRef.current === "browser";
    let nextSnapshot: WorkspaceDocument[] | null = null;

    setAllDocuments((prev) => {
      const next = prev.map((doc) => {
        if (doc.archivedOffDesk) return doc;
        if (doc.status === "confirmed") {
          clearedCount += 1;
          if (isBrowserMode) {
            return {
              ...doc,
              archivedOffDesk: true,
            };
          }
          if (doc.previewUrl.startsWith("blob:")) {
            URL.revokeObjectURL(doc.previewUrl);
            urlsRef.current.delete(doc.previewUrl);
          }
          return {
            ...doc,
            file: null,
            fileBytes: null,
            extractedTextPreview: doc.extractedTextPreview ?? null,
            previewUrl: doc.dbId
              ? `/api/documents/${encodeURIComponent(doc.dbId)}/pdf`
              : "",
            archivedOffDesk: true,
          };
        }
        remainingDeskUids.push(doc.uid);
        return doc;
      });
      nextSnapshot = next;
      return next;
    });

    if (isBrowserMode && nextSnapshot) {
      syncBrowserLedger(nextSnapshot);
    }

    setSelectedUid((currentSelected) => {
      if (currentSelected && remainingDeskUids.includes(currentSelected)) {
        return currentSelected;
      }
      return remainingDeskUids[0] ?? null;
    });

    if (!bulkConfirmLockRef.current) {
      setBulkConfirmState(null);
    }

    if (
      remainingDeskUids.length === 0 &&
      !queueRunningRef.current &&
      queueRef.current.length === 0
    ) {
      batchTimerRef.current = resetBatchTimer();
      batchSummaryDismissedRef.current = false;
      currentProcessingStartedAtRef.current = null;
      syncQueueProgress(false);
    }

    return clearedCount;
  }, [syncBrowserLedger, syncQueueProgress]);

  const clearAllDocuments = useCallback(() => {
    queueRef.current = [];
    queuePausedRef.current = false;
    batchTotalRef.current = 0;
    batchCompletedRef.current = 0;
    cooldownSecondsRef.current = 0;
    currentFileNameRef.current = null;
    currentProcessingStartedAtRef.current = null;
    batchTimerRef.current = resetBatchTimer();
    batchSummaryDismissedRef.current = false;
    syncQueueProgress(false);

    let maxConfirmedId = persistedNextIdRef.current - 1;
    const isBrowserMode = storageModeRef.current === "browser";
    let nextSnapshot: WorkspaceDocument[] | null = null;

    setAllDocuments((prev) => {
      const next: WorkspaceDocument[] = [];
      for (const doc of prev) {
        if (doc.archivedOffDesk) {
          if (doc.status === "confirmed") {
            maxConfirmedId = Math.max(maxConfirmedId, doc.metadata.id);
          }
          next.push(doc);
          continue;
        }

        if (doc.status === "confirmed") {
          maxConfirmedId = Math.max(maxConfirmedId, doc.metadata.id);
          if (isBrowserMode) {
            next.push({
              ...doc,
              archivedOffDesk: true,
            });
          } else {
            if (doc.previewUrl.startsWith("blob:")) {
              URL.revokeObjectURL(doc.previewUrl);
              urlsRef.current.delete(doc.previewUrl);
            }
            next.push({
              ...doc,
              file: null,
              fileBytes: null,
              extractedTextPreview: doc.extractedTextPreview ?? null,
              previewUrl: doc.dbId
                ? `/api/documents/${encodeURIComponent(doc.dbId)}/pdf`
                : "",
              archivedOffDesk: true,
            });
          }
        } else {
          if (doc.previewUrl.startsWith("blob:")) {
            URL.revokeObjectURL(doc.previewUrl);
            urlsRef.current.delete(doc.previewUrl);
          }
          cancelledUidsRef.current.add(doc.uid);
        }
      }
      nextSnapshot = next;
      return next;
    });

    if (isBrowserMode && nextSnapshot) {
      syncBrowserLedger(nextSnapshot);
    }

    setSelectedUid(null);
    setUploadError(null);
    setZipExportError(null);
    if (!bulkConfirmLockRef.current) {
      setBulkConfirmState(null);
    }
    const preservedNextId = Math.max(
      nextIdRef.current,
      persistedNextIdRef.current,
      maxConfirmedId + 1
    );
    nextIdRef.current = preservedNextId;
    persistedNextIdRef.current = preservedNextId;
    setNextId(preservedNextId);
    setStartingId(preservedNextId);
    persistSettingsSnapshot({ nextId: preservedNextId });
  }, [persistSettingsSnapshot, syncBrowserLedger, syncQueueProgress]);

  const clearBrowserWorkspaceOnLogout = useCallback(async () => {
    // Pred čiščenjem začasnih dokumentov zagotovi, da sta zadnji `nextId` in vse nastavitve
    // varno shranjeni v `inpro_persistent_settings_v1` (in se NE izbrišeta ob odjavi).
    persistSettingsSnapshot(undefined, { syncServer: false });
    for (const url of urlsRef.current) {
      if (url.startsWith("blob:")) {
        URL.revokeObjectURL(url);
      }
    }
    urlsRef.current.clear();
    setAllDocuments([]);
    setSelectedUid(null);
    linkedExcelBytesRef.current = null;
    setLinkedExcel(null);
    setLinkedExcelError(null);
    await clearBrowserTemporaryWorkspaceData();
  }, [persistSettingsSnapshot]);

  const archiveClearLedger = useCallback(async (): Promise<ArchiveClearResponse> => {
    if (storageModeRef.current === "browser") {
      const confirmedDocs = allDocumentsRef.current.filter(
        (d) => d.status === "confirmed"
      );
      const clearedCount = confirmedDocs.length;
      const maxConfirmedId = confirmedDocs.reduce(
        (max, d) => Math.max(max, d.metadata.id),
        0
      );
      const preservedNextId = Math.max(
        persistedNextIdRef.current,
        nextIdRef.current,
        maxConfirmedId >= 1 ? maxConfirmedId + 1 : 0
      );

      persistedNextIdRef.current = preservedNextId;
      nextIdRef.current = preservedNextId;
      setStartingId(preservedNextId);
      setNextId(preservedNextId);

      writeBrowserLedger([], preservedNextId);
      persistSettingsSnapshot({ nextId: preservedNextId }, { syncServer: false });
      linkedExcelBytesRef.current = null;
      setLinkedExcel(null);
      setLinkedExcelError(null);
      await clearBrowserTemporaryWorkspaceData().then(() => {
        // V praznem ledgerju ohrani tudi `preservedNextId`
        writeBrowserLedger([], preservedNextId);
      });

      const remainingDeskUids: string[] = [];
      setAllDocuments((prev) =>
        prev.filter((doc) => {
          if (doc.status === "confirmed") {
            if (doc.previewUrl.startsWith("blob:")) {
              URL.revokeObjectURL(doc.previewUrl);
              urlsRef.current.delete(doc.previewUrl);
            }
            return false;
          }
          if (!doc.archivedOffDesk) {
            remainingDeskUids.push(doc.uid);
          }
          return true;
        })
      );

      setSelectedUid((currentSelected) => {
        if (currentSelected && remainingDeskUids.includes(currentSelected)) {
          return currentSelected;
        }
        return remainingDeskUids[0] ?? null;
      });

      return {
        ok: true,
        clearedCount,
        nextId: preservedNextId,
        backupFileName: "",
        backupRelPath: "",
      };
    }

    try {
      const response = await fetch("/api/documents/archive-clear", {
        method: "POST",
      });
      const payload = (await response.json().catch(() => ({}))) as ArchiveClearResponse;
      if (!response.ok || !payload.ok) {
        return {
          ok: false,
          error:
            payload.error ||
            "Varnostno arhiviranje in praznjenje tabele ni uspelo.",
        };
      }

      const resolvedNextId =
        typeof payload.nextId === "number" && payload.nextId >= 1
          ? Math.max(nextIdRef.current, persistedNextIdRef.current, payload.nextId)
          : Math.max(nextIdRef.current, persistedNextIdRef.current);

      persistedNextIdRef.current = resolvedNextId;
      nextIdRef.current = resolvedNextId;
      setStartingId(resolvedNextId);
      setNextId(resolvedNextId);
      persistSettingsSnapshot({ nextId: resolvedNextId });

      const remainingDeskUids: string[] = [];
      setAllDocuments((prev) =>
        prev.filter((doc) => {
          if (doc.status === "confirmed") {
            if (doc.previewUrl.startsWith("blob:")) {
              URL.revokeObjectURL(doc.previewUrl);
              urlsRef.current.delete(doc.previewUrl);
            }
            return false;
          }
          if (!doc.archivedOffDesk) {
            remainingDeskUids.push(doc.uid);
          }
          return true;
        })
      );

      setSelectedUid((currentSelected) => {
        if (currentSelected && remainingDeskUids.includes(currentSelected)) {
          return currentSelected;
        }
        return remainingDeskUids[0] ?? null;
      });

      return payload;
    } catch {
      return {
        ok: false,
        error: "Povezava s strežnikom za praznjenje evidence ni uspela.",
      };
    }
  }, []);

  const documents = useMemo(
    () => allDocuments.filter((d) => !d.archivedOffDesk),
    [allDocuments]
  );

  const selectedDocument = useMemo(
    () =>
      allDocuments.find((d) => d.uid === selectedUid && !d.archivedOffDesk) ??
      null,
    [allDocuments, selectedUid]
  );

  const confirmedDocuments = useMemo(
    () => allDocuments.filter((d) => d.status === "confirmed"),
    [allDocuments]
  );

  const batchReceiptDateSlovenian = useMemo(
    () =>
      isoDateToSlovenianDate(batchReceiptDateIso) || getTodaySlovenianDate(),
    [batchReceiptDateIso]
  );

  const value = useMemo(
    () => ({
      documents,
      selectedUid,
      selectedDocument,
      confirmedDocuments,
      startingId,
      nextId,
      companies,
      geminiModel,
      queueSpeed,
      aiInfo,
      aiUsage,
      refreshAiUsage,
      updateAiUsageSettings,
      archiveInfo,
      storageMode,
      authMode,
      maxUploadMb,
      userEmail,
      uploadError,
      setUploadError,
      linkedExcel,
      linkingExcel,
      linkedExcelError,
      setLinkedExcelError,
      importExistingExcel,
      clearLinkedExcel,
      appendingToLinkedExcel,
      excelOperationLabel,
      exportDocumentsToLinkedExcel,
      appendConfirmedRowsToLinkedExcel,
      batchReceiptDateIso,
      batchReceiptDateSlovenian,
      useUniformBatchDate,
      setBatchReceiptDateIso,
      setUseUniformBatchDate,
      applyBatchDateToUnconfirmed,
      selectDocument,
      uploadFiles,
      reanalyzeDocument,
      updateDocumentMetadata,
      confirmDocument,
      saveConfirmedDocumentChanges,
      bulkConfirmState,
      confirmAllDocuments,
      dismissBulkConfirmSummary,
      zipExporting,
      zipExportError,
      setZipExportError,
      downloadWorkspaceZip,
      removeDocument,
      clearConfirmedFromDesk,
      clearAllDocuments,
      clearBrowserWorkspaceOnLogout,
      archiveClearLedger,
      updateSettings,
      updateCompaniesRegistry,
      importWorkspaceBackup,
      filenameRule,
      updateFilenameRule,
      resetFilenameRule,
      queueProgress,
      pauseQueue,
      resumeQueue,
      dismissBatchTimerSummary,
    }),
    [
      documents,
      selectedUid,
      selectedDocument,
      confirmedDocuments,
      startingId,
      nextId,
      companies,
      geminiModel,
      queueSpeed,
      aiInfo,
      aiUsage,
      refreshAiUsage,
      updateAiUsageSettings,
      archiveInfo,
      storageMode,
      authMode,
      maxUploadMb,
      userEmail,
      uploadError,
      linkedExcel,
      linkingExcel,
      linkedExcelError,
      importExistingExcel,
      clearLinkedExcel,
      appendingToLinkedExcel,
      excelOperationLabel,
      exportDocumentsToLinkedExcel,
      appendConfirmedRowsToLinkedExcel,
      batchReceiptDateIso,
      batchReceiptDateSlovenian,
      useUniformBatchDate,
      setBatchReceiptDateIso,
      setUseUniformBatchDate,
      applyBatchDateToUnconfirmed,
      selectDocument,
      uploadFiles,
      reanalyzeDocument,
      updateDocumentMetadata,
      confirmDocument,
      saveConfirmedDocumentChanges,
      bulkConfirmState,
      confirmAllDocuments,
      dismissBulkConfirmSummary,
      zipExporting,
      zipExportError,
      downloadWorkspaceZip,
      removeDocument,
      clearConfirmedFromDesk,
      clearAllDocuments,
      clearBrowserWorkspaceOnLogout,
      archiveClearLedger,
      updateSettings,
      updateCompaniesRegistry,
      importWorkspaceBackup,
      filenameRule,
      updateFilenameRule,
      resetFilenameRule,
      queueProgress,
      pauseQueue,
      resumeQueue,
      dismissBatchTimerSummary,
    ]
  );

  return (
    <DocumentStoreContext.Provider value={value}>
      {children}
    </DocumentStoreContext.Provider>
  );
}

export function useDocumentStore(): DocumentStoreContextValue {
  const ctx = useContext(DocumentStoreContext);
  if (!ctx) {
    throw new Error(
      "useDocumentStore mora biti uporabljen znotraj DocumentStoreProvider."
    );
  }
  return ctx;
}
