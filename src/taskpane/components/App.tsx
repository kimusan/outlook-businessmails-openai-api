/* global require, Office, window */

import * as React from "react";
import { Checkbox } from "@fluentui/react/lib/Checkbox";
import { DefaultButton, PrimaryButton } from "@fluentui/react/lib/Button";
import { Dialog, DialogFooter, DialogType } from "@fluentui/react/lib/Dialog";
import { Dropdown, IDropdownOption } from "@fluentui/react/lib/Dropdown";
import { MessageBar, MessageBarType } from "@fluentui/react/lib/MessageBar";
import { SpinButton } from "@fluentui/react/lib/SpinButton";
import { TextField } from "@fluentui/react/lib/TextField";
import Progress from "./Progress";
import {
  getEmailMetadata,
  getEmailSubject,
  setComposeSubject,
  extractGreetingName,
  getComposeTypeOrUnknown,
  getCurrentBodyHtml,
  getCurrentBodyText,
  getCurrentItemIdOrEmpty,
  getSelectedHtmlOrEmpty,
  getSelectedTextOrEmpty,
  insertHtmlAtCursor,
  insertTextAtCursor,
  setComposeBodyHtml,
  setComposeBodyText,
  splitDraftAndThread,
  getEmailAttachments,
  getCurrentUserProfile,
  detectTextLanguage,
  buildEnrichedThreadContext,
} from "../../shared/outlookContext";
import { resolveInlineImagesInHtml } from "../../shared/inlineImages";
import {
  buildChatMessages,
  buildImproveDraftMessages,
  buildImproveReplyMessages,
  buildReplyDraftMessages,
  buildSummaryMessages,
  buildTranslationMessages,
  buildInPlaceTranslationMessages,
  buildSubjectLineMessages,
  buildActionItemsMessages,
  buildCustomPresetMessages,
  DEFAULT_PROMPT_TEMPLATES,
  FormalityOption,
  LengthOption,
  PROMPT_TEMPLATE_DEFINITIONS,
  PromptTemplateKey,
  SupportedLanguage,
  ToneOption,
} from "../../shared/promptBuilders";
import {
  AVAILABLE_PRESET_ICONS,
  CustomPreset,
  DEFAULT_CUSTOM_PRESETS,
  mergeCustomPresets,
  validateCustomPreset,
} from "../../shared/customPresets";

import {
  AuthMode,
  AiServiceConfig,
  DEFAULT_AI_CONFIG,
  loadAiServiceConfig,
  loadAiServiceConfigAsync,
  saveAiServiceConfig,
  validateAiServiceConfig,
} from "../../shared/aiConfig";

import {
  AvailableModel,
  createChatCompletion,
  getChatCompletionEndpoint,
  getModelListEndpoint,
  getTokenRefreshEndpoint,
  isAiClientError,
  listAvailableModels,
  refreshAccessToken,
} from "../../shared/aiClient";
import {
  ResultDialogIncomingMessage,
  ResultDialogOutgoingMessage,
  ResultDialogPayload,
  TranslationUpdatePayload,
  TranslationViewPayload,
} from "../../shared/dialogMessages";
import { containsHtmlMarkup, formatStructuredTextAsHtml, sanitizeHtmlFragment } from "../../shared/richText";
import { computeWordDiff, formatDiffAsHtml } from "../../shared/diffUtils";
import {
  applySegmentTranslations,
  buildSegmentBatches,
  parseMailBodyHtml,
  serializeMailBody,
} from "../../shared/bodyDom";
import type { BodyDomSegment } from "../../shared/bodyDom";
import {
  IN_PLACE_RETRY_SUFFIX,
  parseInPlaceTranslationResponse,
} from "../../shared/translationProtocol";
import {
  fetchNewerRelease,
  LatestReleaseInfo,
  RELEASE_CHECK_INTERVAL_MS,
} from "../../shared/releaseCheck";

declare const __ADDIN_VERSION__: string;

export interface AppProps {
  title: string;
  isOfficeInitialized: boolean;
}

type HostMode = "compose" | "read";
type Workflow =
  | "replyDraft"
  | "improveDraft"
  | "improveReplyDraft"
  | "translate"
  | "translateInPlace"
  | "summary"
  | "actionItems"
  | `preset:${string}`;

type ContentScope = "body" | "selection";
type SelectionSnapshot = {
  itemId: string;
  text: string;
  html: string;
  capturedAt: string;
};
type UiTheme = "light" | "dark";
type ResultHistoryEntry = {
  id: string;
  itemId: string;
  workflowKey: Workflow;
  payload: ResultDialogPayload;
  createdAt: string;
};

const RESULT_HISTORY_STORAGE_KEY = "outlookAiAssistant.resultHistoryByItem";
const MAX_HISTORY_PER_ITEM = 20;
const MAX_HISTORY_ITEMS = 80;
const TRANSLATION_UNDO_STORAGE_KEY = "outlookAiAssistant.translationUndo";
const RELEASE_CHECK_STORAGE_KEY = "outlookAiAssistant.releaseCheck";

/* Segment cap per translation batch: large batch responses get truncated
 * server-side, which fails the whole batch; smaller batches also surface
 * progress in the live view much sooner. dstranslator caps at 25 segments /
 * 2000 chars for the same reasons - matching it keeps updates frequent and
 * small. */
const TRANSLATION_BATCH_MAX_SEGMENTS = 25;
const TRANSLATION_BATCH_MAX_CHARS = 2000;
/*
 * Reasoning models otherwise "think" at the server's default effort for
 * tens of seconds before emitting any output - the dominant part of the
 * perceived translation latency (an 11-segment mail took ~1 minute).
 * Translation does not need deep reasoning; dstranslator sends "low" for
 * the same reason. Endpoints that reject the parameter retry without it.
 */
const TRANSLATION_REASONING_EFFORT = "low";

type TranslationUndoSnapshot = {
  itemId: string;
  originalHtml: string;
  createdAt: string;
};

function loadTranslationUndoSnapshot(): TranslationUndoSnapshot | null {
  try {
    const raw = window.localStorage.getItem(TRANSLATION_UNDO_STORAGE_KEY);
    if (!raw) {
      return null;
    }

    const parsed = JSON.parse(raw) as TranslationUndoSnapshot;
    if (!parsed || typeof parsed !== "object" || typeof parsed.originalHtml !== "string") {
      return null;
    }

    return parsed;
  } catch {
    return null;
  }
}

function saveTranslationUndoSnapshot(snapshot: TranslationUndoSnapshot): void {
  try {
    window.localStorage.setItem(TRANSLATION_UNDO_STORAGE_KEY, JSON.stringify(snapshot));
  } catch {
    // Ignore persistence failures; restore will simply be unavailable.
  }
}

const QUICK_REPLY_INTENTS = [
  {
    label: "💬 Confirm & Acknowledge",
    text: "Acknowledge receipt, confirm all dates and timelines look good, and express enthusiasm to collaborate.",
  },
  {
    label: "❓ Request Details",
    text: "Thank them for the email, but politely ask for additional details, data, and clarification before proceeding.",
  },
  {
    label: "📅 Propose Meeting",
    text: "Acknowledge the email and propose scheduling a brief 15-30 minute sync meeting to align on next steps.",
  },
  {
    label: "🤝 Approve & Proceed",
    text: "Review the proposal/request, give full approval to proceed, and confirm readiness for next steps.",
  },
  {
    label: "❌ Politely Decline",
    text: "Politely and professionally decline due to current priorities and scheduling conflicts, but express appreciation.",
  },
];

const workflowDefinitions: Array<{
  key: Workflow;
  label: string;
  shortLabel: string;
  iconName: string;
  hostModes: HostMode[];
}> = [
  {
    key: "replyDraft",
    label: "Draft reply from thread + direction",
    shortLabel: "Reply",
    iconName: "ReplyAll",
    hostModes: ["compose"],
  },
  {
    key: "improveDraft",
    label: "Improve current draft",
    shortLabel: "Improve",
    iconName: "Edit",
    hostModes: ["compose"],
  },
  {
    key: "improveReplyDraft",
    label: "Improve reply draft with thread style",
    shortLabel: "Polish Reply",
    iconName: "EditCreate",
    hostModes: ["compose"],
  },
  {
    key: "actionItems",
    label: "Extract action items & deadlines",
    shortLabel: "Actions",
    iconName: "CheckList",
    hostModes: ["read", "compose"],
  },
  {
    key: "translate",
    label:
      "Translate the message — formatting, links and images are preserved (selected text, if any, is translated alone)",
    shortLabel: "Translate",
    iconName: "LocaleLanguage",
    hostModes: ["compose", "read"],
  },
  {
    key: "summary",
    label: "Summarize selected text/message",
    shortLabel: "Summary",
    iconName: "BulletedListText",
    hostModes: ["read"],
  },
];


function parseHexColor(color: string): { r: number; g: number; b: number } | null {
  const normalized = color.trim().replace("#", "");
  if (!/^[0-9a-fA-F]{6}$/.test(normalized)) {
    return null;
  }

  const r = parseInt(normalized.slice(0, 2), 16);
  const g = parseInt(normalized.slice(2, 4), 16);
  const b = parseInt(normalized.slice(4, 6), 16);
  return { r, g, b };
}

function detectUiTheme(officeThemeBodyColor?: string): UiTheme {
  const parsed = officeThemeBodyColor ? parseHexColor(officeThemeBodyColor) : null;
  if (parsed) {
    const luminance = (0.2126 * parsed.r + 0.7152 * parsed.g + 0.0722 * parsed.b) / 255;
    return luminance < 0.53 ? "dark" : "light";
  }

  if (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches) {
    return "dark";
  }

  return "light";
}

function loadResultHistoryByItem(): Record<string, ResultHistoryEntry[]> {
  try {
    const raw = window.localStorage.getItem(RESULT_HISTORY_STORAGE_KEY);
    if (!raw) {
      return {};
    }

    const parsed = JSON.parse(raw) as Record<string, ResultHistoryEntry[]>;
    if (!parsed || typeof parsed !== "object") {
      return {};
    }

    return parsed;
  } catch {
    return {};
  }
}

function saveResultHistoryByItem(historyByItem: Record<string, ResultHistoryEntry[]>): void {
  try {
    window.localStorage.setItem(RESULT_HISTORY_STORAGE_KEY, JSON.stringify(historyByItem));
  } catch {
    // Ignore history persistence failures.
  }
}

function optimizeSourceForLatency(input: string): {
  text: string;
  changed: boolean;
  reason: string[];
} {
  const reasons: string[] = [];
  let output = (input || "").replace(/\r\n/g, "\n");

  const lower = output.toLowerCase();
  const boilerplateMarkers = [
    "confidentiality notice",
    "the information contained in this e-mail message",
    "any unauthorized use or disclosure is strictly prohibited",
    "if you are not the intended recipient",
    "external email : please do not click links",
  ];

  let cutIndex = -1;
  boilerplateMarkers.forEach((marker) => {
    const index = lower.indexOf(marker);
    if (index > 800 && (cutIndex < 0 || index < cutIndex)) {
      cutIndex = index;
    }
  });

  if (cutIndex > 0) {
    output = output.slice(0, cutIndex).trimEnd();
    reasons.push("boilerplate-trimmed");
  }

  const compacted = output.replace(/\n{3,}/g, "\n\n").trim();
  if (compacted !== output) {
    output = compacted;
    reasons.push("whitespace-compacted");
  }

  const maxChars = 18000;
  if (output.length > maxChars) {
    output = `${output.slice(0, maxChars)}\n\n[Context trimmed for latency]`;
    reasons.push("context-capped");
  }

  return {
    text: output,
    changed: reasons.length > 0,
    reason: reasons,
  };
}

const toneOptions: IDropdownOption[] = [
  { key: "neutral", text: "Neutral" },
  { key: "friendly", text: "Friendly" },
  { key: "formal", text: "Formal" },
  { key: "concise", text: "Concise" },
];

const formalityOptions: IDropdownOption[] = [
  { key: "balanced", text: "Balanced" },
  { key: "informal", text: "Informal" },
  { key: "formal", text: "Formal" },
];

const lengthOptions: IDropdownOption[] = [
  { key: "short", text: "Short" },
  { key: "medium", text: "Medium" },
  { key: "long", text: "Long" },
];

const languageOptions: IDropdownOption[] = [
  { key: "English", text: "English" },
  { key: "Korean", text: "Korean" },
  { key: "Danish", text: "Danish" },
];

function detectHostMode(): HostMode {
  const url = new URL(window.location.href);
  const action = (url.searchParams.get("action") || "").toLowerCase();

  if (action === "compose") {
    return "compose";
  }

  return "read";
}

function loadInitialConfig(): AiServiceConfig {
  return { ...DEFAULT_AI_CONFIG, ...loadAiServiceConfig() };
}

function detectScopePreference(): ContentScope {
  const url = new URL(window.location.href);
  const scope = (url.searchParams.get("scope") || "").toLowerCase();
  return scope === "selection" ? "selection" : "body";
}

function detectInitialWorkflow(hostMode: HostMode): Workflow {
  const url = new URL(window.location.href);
  const workflow = (url.searchParams.get("workflow") || "").toLowerCase();
  const action = (url.searchParams.get("action") || "").toLowerCase();

  if (workflow === "replydraft") {
    return "replyDraft";
  }

  if (workflow === "improvedraft") {
    return "improveDraft";
  }

  if (workflow === "improvereplydraft") {
    return "improveReplyDraft";
  }

  if (workflow === "translate") {
    return "translate";
  }

  if (workflow === "summary") {
    return "summary";
  }

  if (hostMode === "read") {
    return action === "summary" ? "summary" : "translate";
  }

  return "replyDraft";
}

function getWorkflowLabel(workflow: Workflow, customPresets?: CustomPreset[]): string {
  if (workflow === "replyDraft") {
    return "Draft reply";
  }

  if (workflow === "improveDraft") {
    return "Improve draft";
  }

  if (workflow === "improveReplyDraft") {
    return "Improve reply draft";
  }

  if (workflow === "summary") {
    return "Summarize";
  }

  if (workflow === "actionItems") {
    return "Action items";
  }

  if (workflow === "translate" || workflow === "translateInPlace") {
    // translateInPlace is the former separate workflow; the key survives in
    // old result-history entries, which still render with this label.
    return "Translate";
  }

  if (workflow.startsWith("preset:")) {
    const presetId = workflow.slice(7);
    const found = customPresets?.find((p) => p.id === presetId);
    return found ? found.label : "Custom Preset";
  }

  return workflow;
}


function parseDialogMessage(raw: string): ResultDialogOutgoingMessage | null {
  try {
    const parsed = JSON.parse(raw) as ResultDialogOutgoingMessage;
    if (parsed.type === "ready" || parsed.type === "close") {
      return parsed;
    }
    if (parsed.type === "openExternal" && typeof parsed.url === "string") {
      return parsed;
    }
  } catch {
    return null;
  }

  return null;
}

function createDialogPayload(
  title: string,
  workflowLabel: string,
  language: string,
  text: string
): ResultDialogPayload {
  return {
    type: "resultPayload",
    title,
    workflow: workflowLabel,
    language,
    generatedAt: new Date().toISOString(),
    text,
  };
}

export default function App(props: AppProps) {
  const { title, isOfficeInitialized } = props;

  const hostMode = React.useMemo(() => detectHostMode(), []);
  const preferredScope = React.useMemo(() => detectScopePreference(), []);
  const initialConfig = React.useMemo(() => loadInitialConfig(), []);
  const [uiTheme, setUiTheme] = React.useState<UiTheme>(() => detectUiTheme());
  const [officeThemeVars, setOfficeThemeVars] = React.useState<Record<string, string>>({});
  const [currentItemId, setCurrentItemId] = React.useState<string>(() => getCurrentItemIdOrEmpty());
  const [workflow, setWorkflow] = React.useState<Workflow>(() => detectInitialWorkflow(hostMode));
  const [config, setConfig] = React.useState<AiServiceConfig>(initialConfig);
  const [isConfigVisible, setIsConfigVisible] = React.useState<boolean>(
    () => validateAiServiceConfig(initialConfig) !== null
  );
  const [availableModels, setAvailableModels] = React.useState<AvailableModel[]>([]);
  const [isLoadingModels, setIsLoadingModels] = React.useState<boolean>(false);
  const [modelListError, setModelListError] = React.useState<string>("");
  const [modelListInfo, setModelListInfo] = React.useState<string>("");
  const [tone, setTone] = React.useState<ToneOption>("neutral");
  const [formality, setFormality] = React.useState<FormalityOption>("balanced");
  const [length, setLength] = React.useState<LengthOption>("medium");
  const [direction, setDirection] = React.useState<string>("");
  const [selectionOverride, setSelectionOverride] = React.useState<string>("");
  const [targetLanguage, setTargetLanguage] = React.useState<SupportedLanguage>(
    initialConfig.preferredLanguage
  );
  const [historyByItem, setHistoryByItem] = React.useState<Record<string, ResultHistoryEntry[]>>(
    () => loadResultHistoryByItem()
  );
  const [selectedHistoryEntryId, setSelectedHistoryEntryId] = React.useState<string>("");
  const [statusText, setStatusText] = React.useState<string>("");
  const [errorText, setErrorText] = React.useState<string>("");
  const [debugLog, setDebugLog] = React.useState<string[]>([]);
  const [isDebugVisible, setIsDebugVisible] = React.useState<boolean>(false);
  const [isPromptEditorVisible, setIsPromptEditorVisible] = React.useState<boolean>(false);

  const [isShortcutsVisible, setIsShortcutsVisible] = React.useState<boolean>(false);
  const [selectedPromptTemplateKey, setSelectedPromptTemplateKey] =
    React.useState<PromptTemplateKey>("replyDraftSystem");
  const [isPresetManagerVisible, setIsPresetManagerVisible] = React.useState<boolean>(false);
  const [editingPreset, setEditingPreset] = React.useState<CustomPreset | null>(null);
  const [isEditingNewPreset, setIsEditingNewPreset] = React.useState<boolean>(false);
  const [presetEditorError, setPresetEditorError] = React.useState<string>("");
  const [detectedEmailLanguage, setDetectedEmailLanguage] = React.useState<string>("");
  const [translationRestoreAvailable, setTranslationRestoreAvailable] =
    React.useState<boolean>(false);



  const [isLoading, setIsLoading] = React.useState<boolean>(false);
  const [isSavingConfig, setIsSavingConfig] = React.useState<boolean>(false);
  const [isCheckingApi, setIsCheckingApi] = React.useState<boolean>(false);
  const [hasActiveRequest, setHasActiveRequest] = React.useState<boolean>(false);
  const [chatQuestion, setChatQuestion] = React.useState<string>("");
  const [chatResponse, setChatResponse] = React.useState<string>("");
  const [isChatLoading, setIsChatLoading] = React.useState<boolean>(false);
  const [streamingResultText, setStreamingResultText] = React.useState<string>("");
  const [diffViewMode, setDiffViewMode] = React.useState<"text" | "diff">("text");
  const [originalDraftForDiff, setOriginalDraftForDiff] = React.useState<string>("");
  const [toastMessage, setToastMessage] = React.useState<string | null>(null);
  const [subjectSuggestions, setSubjectSuggestions] = React.useState<string[]>([]);
  const [isSuggestingSubject, setIsSuggestingSubject] = React.useState<boolean>(false);
  const toastTimeoutRef = React.useRef<number | null>(null);
  const hasInitializedAutoSaveRef = React.useRef<boolean>(false);
  const selectionSnapshotRef = React.useRef<SelectionSnapshot | null>(null);
  const dialogRef = React.useRef<Office.Dialog | null>(null);
  const currentDialogPayloadRef = React.useRef<ResultDialogIncomingMessage | null>(null);
  // Live translated view: on dialog "ready" both the view and the latest
  // full mapping update must be replayed (either may have been sent before
  // the dialog registered its message handler).
  const translationViewStateRef = React.useRef<{
    view: TranslationViewPayload;
    latestUpdate: TranslationUpdatePayload | null;
  } | null>(null);
  const activeRequestControllerRef = React.useRef<AbortController | null>(null);
  // Item the current workflow was started on. With a pinned task pane the
  // selection can change while a workflow is running; results must still be
  // filed under the item they were produced FROM, not whatever is selected
  // when the request completes.
  const workflowStartItemIdRef = React.useRef<string>("");
  const chatRequestControllerRef = React.useRef<AbortController | null>(null);
  const keydownHandlerRef = React.useRef<(e: KeyboardEvent) => void>(() => {});
  const dialogSendFailureReportedRef = React.useRef<boolean>(false);
  const isConfigReady = validateAiServiceConfig(config) === null;


  const showToast = React.useCallback((msg: string) => {
    if (toastTimeoutRef.current !== null) {
      window.clearTimeout(toastTimeoutRef.current);
    }
    setToastMessage(msg);
    toastTimeoutRef.current = window.setTimeout(() => {
      setToastMessage(null);
      toastTimeoutRef.current = null;
    }, 3000);
  }, []);


  const chatCompletionsEndpointPreview = React.useMemo(() => {
    try {
      return getChatCompletionEndpoint(config);
    } catch {
      return "Enter a valid base URI and chat path.";
    }
  }, [config]);

  const modelListEndpointPreview = React.useMemo(() => {
    try {
      return getModelListEndpoint(config);
    } catch {
      return "Enter a valid base URI and model list path.";
    }
  }, [config]);

  const tokenRefreshEndpointPreview = React.useMemo(() => {
    try {
      return getTokenRefreshEndpoint(config);
    } catch {
      return "Enter a valid base URI and token refresh path.";
    }
  }, [config]);

  const selectedPromptTemplateDefinition = React.useMemo(
    () =>
      PROMPT_TEMPLATE_DEFINITIONS.find(
        (definition) => definition.key === selectedPromptTemplateKey
      ) || PROMPT_TEMPLATE_DEFINITIONS[0],
    [selectedPromptTemplateKey]
  );
  const visibleWorkflows = React.useMemo(
    () => workflowDefinitions.filter((definition) => definition.hostModes.includes(hostMode)),
    [hostMode]
  );
  const currentItemHistory = React.useMemo(
    () => historyByItem[currentItemId] || [],
    [historyByItem, currentItemId]
  );
  const selectedHistoryEntry = React.useMemo(
    () => currentItemHistory.find((entry) => entry.id === selectedHistoryEntryId) || null,
    [currentItemHistory, selectedHistoryEntryId]
  );
  const activePayload = selectedHistoryEntry?.payload || null;
  const resultText = activePayload?.text || "";
  const diffHtml = React.useMemo(
    () => formatDiffAsHtml(computeWordDiff(originalDraftForDiff, resultText)),
    [originalDraftForDiff, resultText, diffViewMode]
  );

  React.useEffect(() => {
    let isCancelled = false;

    void (async () => {
      try {
        const persistedConfig = await loadAiServiceConfigAsync();
        if (isCancelled) {
          return;
        }

        setConfig((previous) => {
          const previousSerialized = JSON.stringify(previous);
          const persistedSerialized = JSON.stringify(persistedConfig);
          return previousSerialized === persistedSerialized ? previous : persistedConfig;
        });

        if (validateAiServiceConfig(persistedConfig) === null) {
          setIsConfigVisible(false);
        }
      } catch {
        // Ignore hydration failures and continue using synchronously loaded config.
      }
    })();

    return () => {
      isCancelled = true;
    };
  }, []);

  /*
   * GitHub update check. Completely silent on every failure (corp network
   * often blocks GitHub): the banner appears only when a newer release was
   * actually fetched. Throttled to RELEASE_CHECK_INTERVAL_MS via
   * localStorage, so the check runs at most every few hours even while the
   * pane stays open; the hourly timer just gives a long-open pane another
   * chance after the throttle window passes. The initial check is delayed
   * so it never competes with startup.
   */
  const [availableUpdate, setAvailableUpdate] = React.useState<LatestReleaseInfo | null>(null);
  React.useEffect(() => {
    const runThrottledCheck = async () => {
      try {
        const raw = window.localStorage.getItem(RELEASE_CHECK_STORAGE_KEY);
        const stored = raw
          ? (JSON.parse(raw) as { lastCheckedAt?: number; dismissedVersion?: string })
          : {};
        const lastCheckedAt = typeof stored.lastCheckedAt === "number" ? stored.lastCheckedAt : 0;
        if (Date.now() - lastCheckedAt < RELEASE_CHECK_INTERVAL_MS) {
          return;
        }
        // Record the attempt BEFORE fetching: a hung or slow request must not
        // retrigger on every timer tick.
        window.localStorage.setItem(
          RELEASE_CHECK_STORAGE_KEY,
          JSON.stringify({ ...stored, lastCheckedAt: Date.now() })
        );

        const release = await fetchNewerRelease(__ADDIN_VERSION__, window.fetch.bind(window));
        if (release && release.version !== stored.dismissedVersion) {
          setAvailableUpdate(release);
        } else if (!release) {
          appendDebugLog("GitHub release check: no newer release reachable");
        }
      } catch {
        // Never surface update-check failures in the UI.
      }
    };

    const initialTimeout = window.setTimeout(() => {
      void runThrottledCheck();
    }, 10000);
    // While the pane stays open, re-evaluate hourly; the localStorage
    // throttle does the real rate limiting.
    const interval = window.setInterval(() => {
      void runThrottledCheck();
    }, 60 * 60 * 1000);

    return () => {
      window.clearTimeout(initialTimeout);
      window.clearInterval(interval);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  React.useEffect(() => {
    let timeoutId: number | null = null;

    if (!hasInitializedAutoSaveRef.current) {
      hasInitializedAutoSaveRef.current = true;
    } else {
      timeoutId = window.setTimeout(() => {
        void saveAiServiceConfig(config).catch((error) => {
          const timestamp = new Date().toISOString();
          const entry = `[${timestamp}] Configuration auto-save failed\n${JSON.stringify(
            { message: (error as Error).message || String(error) },
            null,
            2
          )}`;
          setDebugLog((previous) => [entry, ...previous].slice(0, 80));
        });
      }, 700);
    }

    return () => {
      if (timeoutId !== null) {
        window.clearTimeout(timeoutId);
      }
    };
  }, [config]);

  React.useEffect(() => {
    saveResultHistoryByItem(historyByItem);
  }, [historyByItem]);

  // Copy the boot diagnostics collected before React mounted (probe log +
  // bundle startup messages) into the debug panel, so a startup problem that
  // flashed by in the placeholder stays inspectable.
  React.useEffect(() => {
    const bootLog = (window as unknown as { __bootLog?: string[] }).__bootLog;
    if (Array.isArray(bootLog) && bootLog.length > 0) {
      const timestamp = new Date().toISOString();
      const entry = `[${timestamp}] Boot diagnostics\n${bootLog.join("\n")}`;
      setDebugLog((previous) => [entry, ...previous].slice(0, 80));
    }
  }, []);

  React.useEffect(() => {
    const syncCurrentItemId = () => {
      const nextId = getCurrentItemIdOrEmpty();
      setCurrentItemId((previous) => (previous === nextId ? previous : nextId));
    };

    syncCurrentItemId();

    const mailbox = Office?.context?.mailbox as {
      addHandlerAsync?: (eventType: string, handler: () => void) => void;
      removeHandlerAsync?: (eventType: string, options: { handler: () => void }) => void;
    };
    const itemChangedEvent = (Office as unknown as { EventType?: { ItemChanged?: string } })
      ?.EventType?.ItemChanged;
    const onItemChanged = () => syncCurrentItemId();

    if (mailbox && itemChangedEvent && typeof mailbox.addHandlerAsync === "function") {
      mailbox.addHandlerAsync(itemChangedEvent, onItemChanged);
    }

    const intervalId = window.setInterval(syncCurrentItemId, 1500);

    return () => {
      window.clearInterval(intervalId);
      if (mailbox && itemChangedEvent && typeof mailbox.removeHandlerAsync === "function") {
        mailbox.removeHandlerAsync(itemChangedEvent, { handler: onItemChanged });
      }
    };
  }, []);

  React.useEffect(() => {
    if (currentItemHistory.length === 0) {
      setSelectedHistoryEntryId("");
      return;
    }

    const hasSelected = currentItemHistory.some((entry) => entry.id === selectedHistoryEntryId);
    if (!hasSelected) {
      setSelectedHistoryEntryId(currentItemHistory[0].id);
    }
  }, [currentItemHistory, selectedHistoryEntryId]);

  React.useEffect(() => {
    // The restore action only applies to the item whose body was replaced;
    // ItemChanged updates currentItemId and hides it for other items.
    const snapshot = loadTranslationUndoSnapshot();
    const snapshotMatchesItem =
      snapshot !== null &&
      (!snapshot.itemId || !currentItemId || snapshot.itemId === currentItemId);
    setTranslationRestoreAvailable(hostMode === "compose" && snapshotMatchesItem);
  }, [currentItemId, hostMode]);

  React.useEffect(() => {
    const applyTheme = () => {
      const officeTheme = (
        Office?.context as unknown as {
          officeTheme?: {
            bodyBackgroundColor?: string;
            bodyForegroundColor?: string;
            controlBackgroundColor?: string;
            controlForegroundColor?: string;
            disabledTextColor?: string;
          };
        }
      )?.officeTheme;
      const nextMode = detectUiTheme(officeTheme?.bodyBackgroundColor);
      setUiTheme(nextMode);
      const nextVars: Record<string, string> = {};
      if (officeTheme?.bodyBackgroundColor) {
        nextVars["--app-bg"] = officeTheme.bodyBackgroundColor;
      }
      if (officeTheme?.controlBackgroundColor) {
        nextVars["--app-surface"] = officeTheme.controlBackgroundColor;
      }
      if (officeTheme?.bodyForegroundColor) {
        nextVars["--app-text"] = officeTheme.bodyForegroundColor;
      }
      if (officeTheme?.disabledTextColor) {
        nextVars["--app-muted"] = officeTheme.disabledTextColor;
      }
      if (officeTheme?.controlForegroundColor) {
        nextVars["--app-accent"] = officeTheme.controlForegroundColor;
      }
      setOfficeThemeVars(nextVars);
    };

    applyTheme();

    const officeTheme = (
      Office?.context as unknown as {
        officeTheme?: {
          addHandlerAsync?: (eventType: string, handler: () => void) => void;
          removeHandlerAsync?: (eventType: string, options: { handler: () => void }) => void;
        };
      } | null
    )?.officeTheme;
    const themeChangedEvent = (Office as unknown as { EventType?: { OfficeThemeChanged?: string } })
      ?.EventType?.OfficeThemeChanged;

    if (officeTheme && themeChangedEvent && typeof officeTheme.addHandlerAsync === "function") {
      officeTheme.addHandlerAsync(themeChangedEvent, applyTheme);
    }

    const mediaQuery = window.matchMedia ? window.matchMedia("(prefers-color-scheme: dark)") : null;
    if (mediaQuery) {
      const onChange = () => applyTheme();
      mediaQuery.addEventListener("change", onChange);
      return () => {
        mediaQuery.removeEventListener("change", onChange);
        if (
          officeTheme &&
          themeChangedEvent &&
          typeof officeTheme.removeHandlerAsync === "function"
        ) {
          officeTheme.removeHandlerAsync(themeChangedEvent, { handler: applyTheme });
        }
      };
    }

    return () => {
      if (
        officeTheme &&
        themeChangedEvent &&
        typeof officeTheme.removeHandlerAsync === "function"
      ) {
        officeTheme.removeHandlerAsync(themeChangedEvent, { handler: applyTheme });
      }
    };
  }, []);

  React.useEffect(() => {
    setTargetLanguage(config.preferredLanguage);
  }, [config.preferredLanguage]);

  React.useEffect(() => {
    return () => {
      if (dialogRef.current) {
        try {
          dialogRef.current.close();
        } catch {
          // Ignore close errors during unload.
        }
      }
    };
  }, []);

  React.useEffect(() => {
    return () => {
      if (toastTimeoutRef.current !== null) {
        window.clearTimeout(toastTimeoutRef.current);
        toastTimeoutRef.current = null;
      }
    };
  }, []);

  if (!isOfficeInitialized) {
    return (
      <Progress
        title={title}
        logo={require("./../../../assets/logo-filled.png")}
        message="Please sideload your add-in to see app body."
      />
    );
  }

  const setError = (message: string) => {
    setStatusText("");
    setErrorText(message);
  };

  const setStatus = (message: string) => {
    setErrorText("");
    setStatusText(message);
  };

  const appendDebugLog = (entryTitle: string, detailObject?: unknown) => {
    const timestamp = new Date().toISOString();
    const detail = detailObject ? `\n${JSON.stringify(detailObject, null, 2)}` : "";
    const entry = `[${timestamp}] ${entryTitle}${detail}`;
    setDebugLog((previous) => [entry, ...previous].slice(0, 80));
  };

  const logError = (context: string, error: unknown) => {
    if (isAiClientError(error)) {
      appendDebugLog(`${context}: ${error.message}`, error.details);
      return;
    }

    if (error instanceof Error) {
      appendDebugLog(`${context}: ${error.message}`, { stack: error.stack });
      return;
    }

    appendDebugLog(`${context}: non-error thrown`, { value: String(error) });
  };

  const isCancelledError = (error: unknown): boolean => {
    if (!error) {
      return false;
    }

    const candidate = error as { name?: string; message?: string };
    const name = (candidate.name || "").toLowerCase();
    const message = (candidate.message || "").toLowerCase();
    return (
      name === "aborterror" ||
      message.includes("cancel") ||
      message.includes("aborted") ||
      message.includes("request cancelled by user")
    );
  };

  const runAi = async (
    messages: { role: "system" | "user" | "assistant"; content: string }[],
    onDeltaCustom?: (delta: string, accumulated: string) => void,
    controllerOverride?: AbortController,
    requestOptions?: { reasoningEffort?: string }
  ) => {
    const validationError = validateAiServiceConfig(config);
    if (validationError) {
      setIsConfigVisible(true);
      throw new Error(validationError);
    }

    let controller: AbortController;
    if (controllerOverride) {
      controller = controllerOverride;
    } else {
      if (activeRequestControllerRef.current) {
        activeRequestControllerRef.current.abort();
      }

      controller = new AbortController();
      activeRequestControllerRef.current = controller;
      setHasActiveRequest(true);
      setStreamingResultText("");
    }

    try {
      return await createChatCompletion(config, messages, {
        signal: controller.signal,
        reasoningEffort: requestOptions?.reasoningEffort,
        onDelta: (delta, accumulated) => {
          if (!controllerOverride) {
            setStreamingResultText(accumulated);
          }
          if (onDeltaCustom) {
            onDeltaCustom(delta, accumulated);
          }
        },
        onProgress: (event) => {
          if (event.stage === "requestStarted") {
            setStatusText("Contacting AI service...");
            return;
          }

          if (event.stage === "responseReceived") {
            setStatusText("AI response received. Processing output...");
            return;
          }

          if (event.stage === "streamDetected") {
            setStatusText("Streaming response from AI...");
            return;
          }

          if (event.stage === "reasoningEffortRejected") {
            appendDebugLog(
              "Endpoint rejected reasoning_effort; retrying without it",
              event.detail
            );
            return;
          }

          if (event.stage === "reasoningOnlyDetected") {
            appendDebugLog("Reasoning-only stream detected", event.detail);
            setStatusText("Reasoning output detected. Requesting final answer...");
            return;
          }

          if (event.stage === "reasoningFollowUpStarted") {
            appendDebugLog("Starting reasoning follow-up pass", event.detail);
            setStatusText("Generating final answer from reasoning output...");
            return;
          }

          if (event.stage === "reasoningFollowUpCompleted") {
            appendDebugLog("Reasoning follow-up pass completed", event.detail);
            setStatusText("Final answer ready.");
            return;
          }
        },
      });
    } finally {
      if (activeRequestControllerRef.current === controller) {
        activeRequestControllerRef.current = null;
        setHasActiveRequest(false);
      }
    }
  };

  const onSuggestSubject = async () => {
    try {
      setIsSuggestingSubject(true);
      setErrorText("");
      const body = await getCurrentBodyText();
      const currentSubject = await getEmailSubject();
      if (!body.trim()) {
        throw new Error("Add some content to your email draft first to suggest a subject.");
      }

      const rawSuggestions = await runAi(buildSubjectLineMessages(body, currentSubject));
      const parsedLines = rawSuggestions
        .split(/\r?\n/)
        .map((line) => line.replace(/^\s*\d+[.)-]\s*/, "").replace(/^["']|["']$/g, "").trim())
        .filter((line) => line.length > 3 && !line.toLowerCase().startsWith("subject:"));

      setSubjectSuggestions(parsedLines.slice(0, 3));
      showToast("Generated 3 subject line suggestions.");
    } catch (error) {
      if (isCancelledError(error)) {
        setStatus("Request cancelled.");
        return;
      }
      logError("Suggest subject failed", error);
      setError((error as Error).message);
    } finally {
      setIsSuggestingSubject(false);
    }
  };

  const onApplySubject = async (suggestedSubject: string) => {
    try {
      await setComposeSubject(suggestedSubject);
      showToast(`✓ Subject set: "${suggestedSubject}"`);
      setSubjectSuggestions([]);
    } catch (error) {
      logError("Apply subject failed", error);
      setError((error as Error).message);
    }
  };

  const onCopyResult = async () => {
    try {
      if (!resultText.trim()) {
        throw new Error("No result to copy.");
      }
      await navigator.clipboard.writeText(resultText);
      showToast("✓ Copied result to clipboard");
    } catch (error) {
      logError("Copy failed", error);
      setError((error as Error).message);
    }
  };

  const onCancelActiveRequest = () => {
    if (!activeRequestControllerRef.current) {
      return;
    }

    activeRequestControllerRef.current.abort();
    appendDebugLog("User cancelled active AI request.");
    setStatus("Cancelling request...");
  };


  const captureSelectionSnapshot = React.useCallback(async (reason: string): Promise<void> => {
    try {
      const itemId = getCurrentItemIdOrEmpty();
      const [selectedText, selectedHtml] = await Promise.all([
        getSelectedTextOrEmpty(),
        getSelectedHtmlOrEmpty(),
      ]);

      selectionSnapshotRef.current = {
        itemId,
        text: selectedText,
        html: selectedHtml,
        capturedAt: new Date().toISOString(),
      };

      appendDebugLog("Selection snapshot captured", {
        reason,
        itemId: itemId || "[empty]",
        textChars: selectedText.trim().length,
        htmlChars: selectedHtml.trim().length,
      });
    } catch (error) {
      appendDebugLog("Selection snapshot capture failed", {
        reason,
        message: error instanceof Error ? error.message : String(error),
      });
    }
  }, []);

  const getSelectionSnapshotForCurrentItem = (): SelectionSnapshot | null => {
    const snapshot = selectionSnapshotRef.current;
    if (!snapshot) {
      return null;
    }

    const currentItemId = getCurrentItemIdOrEmpty();
    if (!snapshot.itemId || !currentItemId || snapshot.itemId !== currentItemId) {
      return null;
    }

    return snapshot;
  };

  const resolveWorkflowSourceText = async (
    trySelectionFirst: boolean,
    allowBodyFallback = true
  ): Promise<{ text: string; usedSelection: boolean }> => {
    const itemSupportsSelectedData = (): boolean => {
      const item = Office?.context?.mailbox?.item as { getSelectedDataAsync?: unknown } | undefined;
      return Boolean(item && typeof item.getSelectedDataAsync === "function");
    };

    if (trySelectionFirst) {
      const selectedText = await getSelectedTextOrEmpty();
      appendDebugLog("Selection probe", {
        chars: selectedText.trim().length,
        preview: selectedText.trim().slice(0, 120),
      });

      if (selectedText.trim()) {
        return { text: selectedText, usedSelection: true };
      }

      const snapshot = getSelectionSnapshotForCurrentItem();
      if (snapshot && snapshot.text.trim()) {
        appendDebugLog("Using selection snapshot fallback", {
          chars: snapshot.text.trim().length,
          capturedAt: snapshot.capturedAt,
          preview: snapshot.text.trim().slice(0, 120),
        });
        return { text: snapshot.text, usedSelection: true };
      }

      if (selectionOverride.trim()) {
        appendDebugLog("Using manual selection override", {
          chars: selectionOverride.trim().length,
          preview: selectionOverride.trim().slice(0, 120),
        });
        return { text: selectionOverride, usedSelection: true };
      }

      if (!allowBodyFallback) {
        appendDebugLog("Selection unavailable for selection-only action", {
          hostMode,
          selectionApiAvailable: itemSupportsSelectedData(),
        });

        if (hostMode === "read" || !itemSupportsSelectedData()) {
          throw new Error(
            "This Outlook mode/client doesn't expose selected text to add-ins. Copy your selection and paste it into Selection override, then run again."
          );
        }

        throw new Error(
          "No text selection was detected. Select text in the email and run the selection action again."
        );
      }
    }

    const bodyText = await getCurrentBodyText();
    return { text: bodyText, usedSelection: false };
  };

  React.useEffect(() => {
    void captureSelectionSnapshot("mount");
  }, [captureSelectionSnapshot]);

  const getResultDialogUrl = () => {
    const currentUrl = new URL(window.location.href);
    const cacheBust = currentUrl.searchParams.get("cb");
    const dialogUrl = new URL(currentUrl.origin);
    dialogUrl.pathname = "/result-dialog.html";
    dialogUrl.search = "";

    if (cacheBust) {
      dialogUrl.searchParams.set("cb", cacheBust);
    }

    return dialogUrl.toString();
  };

  const postResultToDialog = (payload: ResultDialogIncomingMessage): boolean => {
    if (payload.type === "resultPayload") {
      // A regular result replaces any live translated view.
      translationViewStateRef.current = null;
    }
    currentDialogPayloadRef.current = payload;
    if (!dialogRef.current) {
      return false;
    }

    try {
      dialogRef.current.messageChild(JSON.stringify(payload));
      return true;
    } catch (error) {
      logError("Dialog message send failed", error);
      dialogRef.current = null;
      if (!dialogSendFailureReportedRef.current) {
        dialogSendFailureReportedRef.current = true;
        showToast("Result window stopped responding; the result is shown in the task pane.");
      }
      return false;
    }
  };

  const createDialogStreamSender = (basePayload: ResultDialogPayload) => {
    let latestText = "";
    let flushTimerId: number | null = null;

    const flush = () => {
      flushTimerId = null;
      postResultToDialog({ ...basePayload, text: latestText });
    };

    return {
      push: (text: string) => {
        latestText = text;
        if (flushTimerId === null) {
          flushTimerId = window.setTimeout(flush, 150);
        }
      },
      complete: (finalText: string) => {
        if (flushTimerId !== null) {
          window.clearTimeout(flushTimerId);
          flushTimerId = null;
        }
        postResultToDialog({ ...basePayload, text: finalText });
      },
    };
  };

  /*
   * Open an external URL from rendered mail content in the user's default
   * browser. Office.context.ui.openBrowserWindow is the supported way
   * (Outlook classic desktop/Mac); where it is unavailable (Office on the
   * web, new Outlook) fall back to window.open, which opens a browser tab
   * from the user-gesture context.
   */
  const openExternalUrl = (url: string) => {
    const ui = Office.context?.ui as
      | { openBrowserWindow?: (url: string) => void }
      | undefined;
    if (ui && typeof ui.openBrowserWindow === "function") {
      try {
        ui.openBrowserWindow(url);
        return;
      } catch (error) {
        appendDebugLog("openBrowserWindow failed; falling back to window.open", {
          url,
          message: error instanceof Error ? error.message : String(error),
        });
      }
    }
    window.open(url, "_blank", "noopener");
  };

  const openOrUpdateResultDialog = async (payload: ResultDialogIncomingMessage) => {
    if (payload.type === "resultPayload") {
      translationViewStateRef.current = null;
    }
    currentDialogPayloadRef.current = payload;
    if (
      !Office.context ||
      !Office.context.ui ||
      typeof Office.context.ui.displayDialogAsync !== "function"
    ) {
      throw new Error("Outlook dialog API is unavailable in this client.");
    }

    if (dialogRef.current && postResultToDialog(payload)) {
      return;
    }

    const url = getResultDialogUrl();
    appendDebugLog("Opening result dialog", { url });

    await new Promise<void>((resolve, reject) => {
      Office.context.ui.displayDialogAsync(
        url,
        { width: 72, height: 86, displayInIframe: true },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            const resultError = asyncResult.error as { message?: string; error?: number };
            const errorMessage =
              resultError.message ||
              `Dialog API error code: ${String(resultError.error ?? "unknown")}`;
            reject(new Error(errorMessage));
            return;
          }

          const dialog = asyncResult.value;
          dialogRef.current = dialog;
          dialogSendFailureReportedRef.current = false;

          dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
            if (dialogRef.current === dialog) {
              dialogRef.current = null;
            }
          });

          dialog.addEventHandler(Office.EventType.DialogMessageReceived, (eventArgs) => {
            const messageEvent = eventArgs as { message: string };
            const message = parseDialogMessage(messageEvent.message);
            if (!message) {
              return;
            }

            if (message.type === "ready") {
              if (translationViewStateRef.current) {
                // Replay the live translated view and every translation so
                // far; updates carry the full mapping, so this heals any
                // update lost before the dialog registered its handler.
                postResultToDialog(translationViewStateRef.current.view);
                if (translationViewStateRef.current.latestUpdate) {
                  postResultToDialog(translationViewStateRef.current.latestUpdate);
                }
                return;
              }
              if (currentDialogPayloadRef.current) {
                postResultToDialog(currentDialogPayloadRef.current);
              }
              return;
            }

            if (message.type === "close") {
              if (dialogRef.current === dialog) {
                dialogRef.current = null;
              }

              try {
                dialog.close();
              } catch {
                // Ignore close errors.
              }
            }

            if (message.type === "openExternal") {
              openExternalUrl(message.url);
            }
          });

          // Safety send in case the ready message is delayed.
          window.setTimeout(() => {
            if (currentDialogPayloadRef.current) {
              postResultToDialog(currentDialogPayloadRef.current);
            }
          }, 250);
          resolve();
        }
      );
    });
  };


  /*
   * Translate one batch with a corrective retry that re-sends ONLY the ids
   * that failed validation (salvaged partial results are kept). Returns the
   * accumulated mapping plus the ids still missing after both attempts.
   */
  const translateSegmentBatch = async (
    batch: BodyDomSegment[],
    extra: Record<string, string[]> | undefined,
    controller: AbortController
  ): Promise<{ mapping: Record<string, string[]>; invalidIds: string[] }> => {
    const mapping: Record<string, string[]> = {};
    let currentBatch = batch;
    let currentExtra = extra;
    let invalidIds: string[] = [];

    for (let attempt = 0; attempt < 2; attempt++) {
      if (currentBatch.length === 0 && !currentExtra) {
        break; // nothing left to retry
      }
      let messages = buildInPlaceTranslationMessages(
        currentBatch,
        targetLanguage,
        config.promptTemplates,
        currentExtra
      );
      if (attempt > 0) {
        messages = [
          messages[0],
          { ...messages[1], content: `${messages[1].content}\n\n${IN_PLACE_RETRY_SUFFIX}` },
        ];
      }

      const attemptStartedAt = Date.now();
      let sawFirstDelta = false;
      const output = await runAi(
        messages,
        (_delta, _accumulated) => {
          if (!sawFirstDelta) {
            sawFirstDelta = true;
            setStatusText(`Translating to ${targetLanguage} — model responding...`);
          }
        },
        controller,
        { reasoningEffort: TRANSLATION_REASONING_EFFORT }
      );
      const validation = parseInPlaceTranslationResponse(output, currentBatch, currentExtra);
      Object.assign(mapping, validation.mapping);
      invalidIds = validation.invalidIds;
      appendDebugLog("In-place translation: batch request completed", {
        attempt,
        segments: currentBatch.length,
        durationMs: Date.now() - attemptStartedAt,
        firstDeltaSeen: sawFirstDelta,
        mappedIds: Object.keys(validation.mapping).length,
        invalidIds: invalidIds.length,
      });

      if (invalidIds.length === 0) {
        break;
      }

      if (attempt === 0) {
        // Retry only what failed; keep everything already salvaged.
        currentBatch = currentBatch.filter((segment) => invalidIds.includes(segment.id));
        currentExtra =
          currentExtra && invalidIds.includes("subject") ? { subject: currentExtra.subject } : undefined;
        appendDebugLog("In-place translation: batch partially invalid, retrying failed ids", {
          invalidIds: invalidIds.length,
          responseExcerpt: `${(output || "").slice(0, 200)} … ${(output || "").slice(-200)}`,
        });
      }
    }

    return { mapping, invalidIds };
  };

  const presentResult = async (
    payload: ResultDialogPayload,
    workflowKey: Workflow
  ): Promise<void> => {
    // Prefer the item the workflow was started on: with a pinned pane the
    // user can switch messages mid-run, and the result belongs to the
    // original mail.
    const itemId = workflowStartItemIdRef.current || getCurrentItemIdOrEmpty() || "__unknown__";
    const now = new Date().toISOString();
    const historyEntry: ResultHistoryEntry = {
      id: `${now}-${Math.random().toString(36).slice(2, 8)}`,
      itemId,
      workflowKey,
      payload,
      createdAt: now,
    };

    setHistoryByItem((previous) => {
      const updatedForItem = [historyEntry, ...(previous[itemId] || [])].slice(
        0,
        MAX_HISTORY_PER_ITEM
      );
      const next: Record<string, ResultHistoryEntry[]> = {
        ...previous,
        [itemId]: updatedForItem,
      };

      const itemKeys = Object.keys(next);
      if (itemKeys.length > MAX_HISTORY_ITEMS) {
        const sortedByMostRecent = itemKeys
          .map((key) => ({
            key,
            latest: next[key][0]?.createdAt || "",
          }))
          .sort((a, b) => (a.latest < b.latest ? 1 : -1));
        sortedByMostRecent.slice(MAX_HISTORY_ITEMS).forEach((entry) => {
          delete next[entry.key];
        });
      }

      return next;
    });
    setSelectedHistoryEntryId(historyEntry.id);
    try {
      await openOrUpdateResultDialog(payload);
    } catch (dialogError) {
      logError("Opening result dialog window failed (result displayed in task pane)", dialogError);
    }
  };


  const onOpenHistoryEntry = async (entry: ResultHistoryEntry): Promise<void> => {
    try {
      setSelectedHistoryEntryId(entry.id);
      await openOrUpdateResultDialog(entry.payload);
      setStatus(`Opened history item: ${entry.payload.title}`);
    } catch (error) {
      logError("Opening history item failed", error);
      setError((error as Error).message);
    }
  };

  const onRefreshModels = React.useCallback(async () => {
    try {
      setModelListError("");
      setModelListInfo("");

      if (!config.baseUri.trim()) {
        setModelListError("Set base URI first to fetch models.");
        return;
      }

      if (config.authMode === "umsToken" && !config.umsToken.trim()) {
        setModelListError("Set UMS token first to fetch models.");
        return;
      }

      if (config.authMode === "apiKey" && !config.apiKey.trim()) {
        setModelListError("Set API key first to fetch models.");
        return;
      }

      setIsLoadingModels(true);
      const models = await listAvailableModels(config);
      setAvailableModels(models);
      setModelListInfo(`Loaded ${models.length} models from API.`);
    } catch (error) {
      logError("Model list fetch failed", error);
      setAvailableModels([]);
      setModelListError((error as Error).message);
    } finally {
      setIsLoadingModels(false);
    }
  }, [config]);

  const onCheckApiAndRefreshToken = React.useCallback(async () => {
    try {
      setModelListError("");
      setModelListInfo("");

      if (!config.baseUri.trim()) {
        throw new Error("Set base URI first to check API.");
      }

      setIsCheckingApi(true);

      if (config.authMode === "umsToken") {
        if (!config.umsToken.trim()) {
          throw new Error("Set UMS token first to check API.");
        }

        await refreshAccessToken(config, true);
        setModelListInfo("API check succeeded and access token was refreshed.");
        setStatus("API check succeeded and access token was refreshed.");
      } else {
        if (!config.apiKey.trim()) {
          throw new Error("Set API key first to check API.");
        }

        await listAvailableModels(config);
        setModelListInfo("API check succeeded with direct API key.");
        setStatus("API check succeeded with direct API key.");
      }
    } catch (error) {
      logError("API check failed", error);
      setModelListError((error as Error).message);
      setError((error as Error).message);
    } finally {
      setIsCheckingApi(false);
    }
  }, [config]);

  const onSaveConfig = async () => {
    try {
      setIsSavingConfig(true);
      const validationError = validateAiServiceConfig(config);
      if (validationError) {
        throw new Error(validationError);
      }

      await saveAiServiceConfig(config);
      setStatus("Configuration saved.");
      await onRefreshModels();
      setIsConfigVisible(false);
    } catch (error) {
      logError("Configuration save failed", error);
      setError((error as Error).message);
    } finally {
      setIsSavingConfig(false);
    }
  };

  const onUpdatePromptTemplate = (key: PromptTemplateKey, value: string) => {
    setConfig((previous) => ({
      ...previous,
      promptTemplates: {
        ...previous.promptTemplates,
        [key]: value,
      },
    }));
  };

  const onResetSelectedPromptTemplate = () => {
    const defaultValue = DEFAULT_PROMPT_TEMPLATES[selectedPromptTemplateKey];
    onUpdatePromptTemplate(selectedPromptTemplateKey, defaultValue);
  };

  const onResetAllPromptTemplates = () => {
    setConfig((previous) => ({
      ...previous,
      promptTemplates: { ...DEFAULT_PROMPT_TEMPLATES },
    }));
  };

  const onRunWorkflow = async (workflowOverride?: Workflow) => {
    const activeWorkflow = workflowOverride || workflow;
    workflowStartItemIdRef.current = getCurrentItemIdOrEmpty();
    setErrorText("");
    setStatusText("");
    setWorkflow(activeWorkflow);

    try {
      setIsLoading(true);

      if (preferredScope === "selection") {
        await captureSelectionSnapshot("run-start");
      }

      if (activeWorkflow === "replyDraft") {
        if (!direction.trim()) {
          throw new Error("Direction is required for reply drafting.");
        }

        const bodyText = await getCurrentBodyText();
        const replyContext = splitDraftAndThread(bodyText);
        const threadText = replyContext.threadText || bodyText;

        if (!threadText.trim()) {
          throw new Error("Could not find a thread context to reply to.");
        }

        const optimizedThread = optimizeSourceForLatency(threadText);
        if (optimizedThread.changed) {
          appendDebugLog("Context optimized for latency (reply draft)", {
            reasons: optimizedThread.reason,
            originalChars: threadText.length,
            optimizedChars: optimizedThread.text.length,
          });
        }

        const metadata = await getEmailMetadata();
        const attachments = await getEmailAttachments();
        const userProfile = getCurrentUserProfile();
        const enrichedThread = buildEnrichedThreadContext(
          optimizedThread.text,
          metadata,
          attachments,
          userProfile
        );

        const detectedLang = detectTextLanguage(threadText);
        if (detectedLang && detectedLang !== "English") {
          setDetectedEmailLanguage(detectedLang);
          appendDebugLog("Detected thread language", { language: detectedLang });
        }

        const initialTitle = "Generated reply draft";
        const livePayload = createDialogPayload(
          initialTitle,
          getWorkflowLabel(activeWorkflow, config.customPresets),
          "Original",
          ""
        );
        void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
          logError("Initial dialog open failed", dialogErr);
        });

        const streamToDialog = createDialogStreamSender(livePayload);
        const output = await runAi(
          buildReplyDraftMessages(
            enrichedThread,
            direction.trim(),
            tone,
            formality,
            length,
            config.promptTemplates
          ),
          (_delta, accumulated) => {
            streamToDialog.push(accumulated);
          }
        );
        streamToDialog.complete(output);
        await presentResult(
          createDialogPayload(
            initialTitle,
            getWorkflowLabel(activeWorkflow, config.customPresets),
            "Original",
            output
          ),
          activeWorkflow
        );
        setStatus("Reply draft generated.");
      }


      if (activeWorkflow === "improveDraft") {
        const source = await resolveWorkflowSourceText(true, preferredScope !== "selection");
        const sourceText = source.usedSelection
          ? source.text
          : splitDraftAndThread(source.text).draftText || source.text;

        if (!sourceText.trim()) {
          throw new Error("No draft text found to improve.");
        }

        setOriginalDraftForDiff(sourceText);

        const optimizedDraft = optimizeSourceForLatency(sourceText);
        if (optimizedDraft.changed) {
          appendDebugLog("Context optimized for latency (improve draft)", {
            reasons: optimizedDraft.reason,
            originalChars: sourceText.length,
            optimizedChars: optimizedDraft.text.length,
          });
        }

        const initialTitle = source.usedSelection ? "Improved selected text" : "Improved draft";
        const livePayload = createDialogPayload(
          initialTitle,
          getWorkflowLabel(activeWorkflow),
          "Original",
          ""
        );
        void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
          logError("Initial dialog open failed", dialogErr);
        });

        const streamToDialog = createDialogStreamSender(livePayload);
        const output = await runAi(
          buildImproveDraftMessages(
            optimizedDraft.text,
            tone,
            formality,
            length,
            config.promptTemplates
          ),
          (_delta, accumulated) => {
            streamToDialog.push(accumulated);
          }
        );
        streamToDialog.complete(output);
        await presentResult(
          createDialogPayload(
            initialTitle,
            getWorkflowLabel(activeWorkflow),
            "Original",
            output
          ),
          activeWorkflow
        );
        setStatus(source.usedSelection ? "Selected text improved." : "Draft improved.");
      }

      if (activeWorkflow === "improveReplyDraft") {
        const composeType = await getComposeTypeOrUnknown();
        const bodyText = await getCurrentBodyText();
        const replyContext = splitDraftAndThread(bodyText);
        const draftText = replyContext.draftText || "";
        const threadText = replyContext.threadText || bodyText;

        if (!draftText.trim()) {
          throw new Error("No reply draft text found. Add some draft text first.");
        }

        if (!threadText.trim()) {
          throw new Error("Could not detect referenced thread text for reply optimization.");
        }

        setOriginalDraftForDiff(draftText);

        const optimizedDraft = optimizeSourceForLatency(draftText);
        const optimizedThread = optimizeSourceForLatency(threadText);
        if (optimizedDraft.changed || optimizedThread.changed) {
          appendDebugLog("Context optimized for latency (improve reply)", {
            draftReasons: optimizedDraft.reason,
            threadReasons: optimizedThread.reason,
            originalDraftChars: draftText.length,
            optimizedDraftChars: optimizedDraft.text.length,
            originalThreadChars: threadText.length,
            optimizedThreadChars: optimizedThread.text.length,
          });
        }

        const metadata = await getEmailMetadata();
        const attachments = await getEmailAttachments();
        const userProfile = getCurrentUserProfile();
        const enrichedThread = buildEnrichedThreadContext(
          optimizedThread.text,
          metadata,
          attachments,
          userProfile
        );

        const initialTitle = "Improved reply draft";
        const livePayload = createDialogPayload(
          initialTitle,
          getWorkflowLabel(activeWorkflow, config.customPresets),
          "Original",
          ""
        );
        void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
          logError("Initial dialog open failed", dialogErr);
        });

        const streamToDialog = createDialogStreamSender(livePayload);
        const output = await runAi(
          buildImproveReplyMessages(
            optimizedDraft.text,
            enrichedThread,
            tone,
            formality,
            length,
            config.promptTemplates
          ),
          (_delta, accumulated) => {
            streamToDialog.push(accumulated);
          }
        );
        streamToDialog.complete(output);
        await presentResult(
          createDialogPayload(
            initialTitle,
            getWorkflowLabel(activeWorkflow, config.customPresets),
            "Original",
            output
          ),
          activeWorkflow
        );
        if (composeType.toLowerCase().includes("reply") || replyContext.threadText) {
          setStatus("Reply draft improved with thread style context.");
        } else {
          setStatus("Reply-style draft improvement completed.");
        }
      }


      if (activeWorkflow === "actionItems") {
        const source = await resolveWorkflowSourceText(true, preferredScope !== "selection");
        if (!source.text.trim()) {
          throw new Error("No email content found to extract action items.");
        }

        const optimizedSource = optimizeSourceForLatency(source.text);
        if (optimizedSource.changed) {
          appendDebugLog("Context optimized for latency (action items)", {
            reasons: optimizedSource.reason,
            originalChars: source.text.length,
            optimizedChars: optimizedSource.text.length,
          });
        }

        const initialTitle = source.usedSelection ? "Action items (selection)" : "Action items & deadlines";
        const livePayload = createDialogPayload(
          initialTitle,
          getWorkflowLabel(activeWorkflow),
          targetLanguage,
          ""
        );
        void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
          logError("Initial dialog open failed", dialogErr);
        });

        const streamToDialog = createDialogStreamSender(livePayload);
        const output = await runAi(
          buildActionItemsMessages(optimizedSource.text, targetLanguage),
          (_delta, accumulated) => {
            streamToDialog.push(accumulated);
          }
        );
        streamToDialog.complete(output);
        await presentResult(
          createDialogPayload(
            initialTitle,
            getWorkflowLabel(activeWorkflow),
            targetLanguage,
            output
          ),
          activeWorkflow
        );
        setStatus(`Action items extracted in ${targetLanguage}.`);
      }


      if (activeWorkflow === "summary") {
        const source = await resolveWorkflowSourceText(true, preferredScope !== "selection");
        if (!source.text.trim()) {
          throw new Error("No email content found to summarize.");
        }

        const optimizedSummarySource = optimizeSourceForLatency(source.text);
        if (optimizedSummarySource.changed) {
          appendDebugLog("Context optimized for latency (summary)", {
            reasons: optimizedSummarySource.reason,
            originalChars: source.text.length,
            optimizedChars: optimizedSummarySource.text.length,
          });
        }

        const initialTitle = source.usedSelection ? "Summary of selected text" : "Summary of email";
        const livePayload = createDialogPayload(
          initialTitle,
          getWorkflowLabel(activeWorkflow),
          config.preferredLanguage,
          ""
        );
        void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
          logError("Initial dialog open failed", dialogErr);
        });

        const streamToDialog = createDialogStreamSender(livePayload);
        const output = await runAi(
          buildSummaryMessages(
            optimizedSummarySource.text,
            config.preferredLanguage,
            config.promptTemplates
          ),
          (_delta, accumulated) => {
            streamToDialog.push(accumulated);
          }
        );
        streamToDialog.complete(output);
        await presentResult(
          createDialogPayload(
            initialTitle,
            getWorkflowLabel(activeWorkflow),
            config.preferredLanguage,
            output
          ),
          activeWorkflow
        );
        setStatus(
          source.usedSelection
            ? `Selection summarized in ${config.preferredLanguage}.`
            : `Email summarized in ${config.preferredLanguage}.`
        );
      }

      let translateSelectionHandled = false;
      if (activeWorkflow === "translate") {
        // One merged workflow: a text selection (or selection override) is
        // translated alone as a streamed result; without a selection the whole
        // message runs through the in-place flow below, which preserves
        // formatting, links and images by construction.
        let source: { text: string; usedSelection: boolean } | null = null;
        let usedHtml = false;

        if (preferredScope === "selection") {
          source = await resolveWorkflowSourceText(true, false);
          let selectedHtml = await getSelectedHtmlOrEmpty();
          if (!selectedHtml.trim()) {
            const snapshot = getSelectionSnapshotForCurrentItem();
            if (snapshot && snapshot.html.trim()) {
              selectedHtml = snapshot.html;
              appendDebugLog("Using HTML selection snapshot fallback", {
                chars: snapshot.html.trim().length,
                capturedAt: snapshot.capturedAt,
              });
            }
          }

          if (selectedHtml.trim()) {
            source = {
              text: selectedHtml,
              usedSelection: true,
            };
            usedHtml = true;
          }

          if (!source.usedSelection && !usedHtml) {
            throw new Error(
              "No selection was detected for translation. Select text in the email and run the selection action again."
            );
          }
        } else {
          // Whole-message scope: translate the selection if the user made one
          // (matching the old Translate behavior); otherwise fall through to
          // the in-place whole-message flow below.
          try {
            source = await resolveWorkflowSourceText(true, false);
          } catch {
            source = null; // no selection -> in-place flow handles the body
          }
          if (source && !source.usedSelection) {
            source = null;
          }
        }

        if (source && (source.usedSelection || usedHtml)) {
          const optimizedTranslationSource = optimizeSourceForLatency(source.text);
          if (optimizedTranslationSource.changed) {
            appendDebugLog("Context optimized for latency (translation)", {
              reasons: optimizedTranslationSource.reason,
              originalChars: source.text.length,
              optimizedChars: optimizedTranslationSource.text.length,
            });
          }

          const initialTitle = "Translation of selected text";
          const livePayload = createDialogPayload(
            initialTitle,
            getWorkflowLabel(activeWorkflow),
            targetLanguage,
            ""
          );
          void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
            logError("Initial dialog open failed", dialogErr);
          });

          const streamToDialog = createDialogStreamSender(livePayload);
          const output = await runAi(
            buildTranslationMessages(
              optimizedTranslationSource.text,
              targetLanguage,
              config.promptTemplates
            ),
            (_delta, accumulated) => {
              streamToDialog.push(accumulated);
            }
          );
          streamToDialog.complete(output);
          await presentResult(
            createDialogPayload(
              initialTitle,
              getWorkflowLabel(activeWorkflow),
              targetLanguage,
              output
            ),
            activeWorkflow
          );
          setStatus(
            `Selection translated to ${targetLanguage}${usedHtml ? " (HTML preserved)." : "."}`
          );
          translateSelectionHandled = true;
        }
      }

      if (activeWorkflow === "translate" && !translateSelectionHandled) {
        const translationFlowStartedAt = Date.now();
        const bodyHtml = await getCurrentBodyHtml();
        if (!bodyHtml.trim()) {
          throw new Error("No email body found to translate.");
        }

        const subject = await getEmailSubject();
        const firstBatchExtra = subject.trim() ? { subject: [subject.trim()] } : undefined;

        // One master controller across all batches keeps Cancel/Escape
        // working; passing per-batch controllers as overrides suppresses
        // raw-JSON streaming in the UI — progress is shown via status text.
        const translationController = new AbortController();
        setStreamingResultText("");

        const escapeHtmlText = (value: string) =>
          value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

        if (hostMode === "compose") {
          const parsedBody = parseMailBodyHtml(bodyHtml);
          if (!parsedBody || parsedBody.segments.length === 0) {
            showToast("Nothing translatable found.");
            setStatus("Nothing translatable found.");
            return;
          }

          const batches = buildSegmentBatches(
            parsedBody.segments,
            TRANSLATION_BATCH_MAX_CHARS,
            TRANSLATION_BATCH_MAX_SEGMENTS
          );
          const mapping: Record<string, string[]> = {};
          const keptOriginalIds: string[] = [];

          for (let batchIndex = 0; batchIndex < batches.length; batchIndex++) {
            const batch = batches[batchIndex];
            const doneSegments = Object.keys(mapping).filter((id) => id !== "subject").length;
            const percentSoFar = Math.round((doneSegments / parsedBody.segments.length) * 100);
            setStatus(
              batches.length > 1
                ? `Translating to ${targetLanguage} — ${percentSoFar}% (part ${batchIndex + 1}/${batches.length})`
                : `Translating message to ${targetLanguage}...`
            );

            activeRequestControllerRef.current = translationController;
            setHasActiveRequest(true);
            const extra = batchIndex === 0 ? firstBatchExtra : undefined;
            const { mapping: batchMapping, invalidIds } = await translateSegmentBatch(
              batch,
              extra,
              translationController
            );

            // Partial results are better than none: keep originals only for ids
            // that failed validation in both attempts.
            Object.assign(mapping, batchMapping);
            keptOriginalIds.push(...invalidIds);
          }

          const translatedSubject = mapping.subject && mapping.subject.length > 0
            ? mapping.subject[0]
            : "";
          delete mapping.subject;

          const applyResult = applySegmentTranslations(parsedBody, mapping);
          const translatedHtml = serializeMailBody(parsedBody);
          const failedSegmentCount =
            keptOriginalIds.filter((id) => id !== "subject").length + applyResult.failed.length;

          // Undo snapshot taken before the write so the original body can be
          // restored from the taskpane (body HTML is not sensitive).
          saveTranslationUndoSnapshot({
            itemId: getCurrentItemIdOrEmpty(),
            originalHtml: bodyHtml,
            createdAt: new Date().toISOString(),
          });
          setTranslationRestoreAvailable(true);
          await setComposeBodyHtml(translatedHtml);
          showToast("✓ Message translated in place.");

          setStatus(
            `Translated ${applyResult.applied} segments across ${batches.length} batches` +
              (failedSegmentCount > 0 ? `; ${failedSegmentCount} kept original.` : ".")
          );
        } else {
          // READ MODE — live translated copy in the result dialog: the dialog
          // shows a sanitized copy of the original mail immediately, then each
          // translated batch is spliced in as it returns, with a flash
          // animation on every changed segment (dstranslator-style), so the
          // user watches the translation happen instead of waiting.
          //
          // Inline images arrive as cid: references that only resolve inside
          // Outlook; rewrite them to data: URIs (attachment fetch) so the
          // dialog copy shows the same images as the original mail.
          const inlineImages = await resolveInlineImagesInHtml(bodyHtml);
          if (inlineImages.references > 0) {
            appendDebugLog("In-place translation: inline images", {
              references: inlineImages.references,
              resolved: inlineImages.resolved,
              unresolved: inlineImages.unresolved,
              skippedOversize: inlineImages.skippedOversize,
            });
          }
          const sanitizedHtml = sanitizeHtmlFragment(inlineImages.html);
          const parsedBody = parseMailBodyHtml(sanitizedHtml);
          if (!parsedBody || parsedBody.segments.length === 0) {
            showToast("Nothing translatable found.");
            setStatus("Nothing translatable found.");
            return;
          }

          const batches = buildSegmentBatches(
            parsedBody.segments,
            TRANSLATION_BATCH_MAX_CHARS,
            TRANSLATION_BATCH_MAX_SEGMENTS
          );
          const mailCopyHtml = serializeMailBody(parsedBody);

          const noteLines: string[] = [
            "Translated view — the received message itself is not modified.",
          ];
          if (parsedBody.skippedQuotedChain) {
            noteLines.push("The quoted reply chain below the message was skipped.");
          }
          const noteHtml = `<p>${noteLines.map(escapeHtmlText).join("</p><p>")}</p>`;

          const viewPayload: TranslationViewPayload = {
            type: "translationView",
            title: "Translated message (live)",
            workflow: getWorkflowLabel(activeWorkflow),
            language: targetLanguage,
            generatedAt: new Date().toISOString(),
            noteHtml,
            subjectHtml: subject.trim() ? escapeHtmlText(subject.trim()) : "",
            html: mailCopyHtml,
            totalSegments: parsedBody.segments.length,
            batchCount: batches.length,
            skippedQuotedChain: parsedBody.skippedQuotedChain,
          };

          translationViewStateRef.current = { view: viewPayload, latestUpdate: null };
          await openOrUpdateResultDialog(viewPayload);
          appendDebugLog("In-place translation: mail copy ready, starting batches", {
            prepMs: Date.now() - translationFlowStartedAt,
            segments: parsedBody.segments.length,
            batches: batches.length,
          });

          // Bounded-parallel workers pull batches from a shared cursor. Each
          // finished batch is applied to the dialog's mail copy right away;
          // updates carry the full mapping so a message lost before the
          // dialog was ready is healed by the next one.
          // dstranslator runs 6 workers; matching it doubles the batches in
          // flight, so the live view updates roughly twice as often.
          const TRANSLATION_CONCURRENCY = 6;
          const childControllers = new Set<AbortController>();
          const abortChildren = () => {
            for (const child of childControllers) {
              child.abort();
            }
          };
          translationController.signal.addEventListener("abort", abortChildren);
          activeRequestControllerRef.current = translationController;
          setHasActiveRequest(true);
          setStatus(`Translating to ${targetLanguage} — 0% (part 0/${batches.length})`);

          const mergedMapping: Record<string, string[]> = {};
          let translatedSubjectHtml = "";
          let translatedCount = 0;
          let keptOriginalCount = 0;
          let batchDone = 0;
          let cursor = 0;

          const sendUpdate = (finished: boolean, cancelled: boolean) => {
            const update: TranslationUpdatePayload = {
              type: "translationUpdate",
              mapping: { ...mergedMapping },
              translatedCount,
              keptOriginalCount,
              batchDone,
              batchCount: batches.length,
              finished,
              cancelled,
            };
            if (translatedSubjectHtml) {
              update.subjectHtml = translatedSubjectHtml;
            }
            if (translationViewStateRef.current) {
              translationViewStateRef.current.latestUpdate = update;
            }
            postResultToDialog(update);
          };

          const translateBatch = async (
            batch: BodyDomSegment[],
            extra?: Record<string, string[]>
          ) => {
            // Child controller so Cancel/Escape aborts this batch's in-flight
            // request too; translateSegmentBatch owns the corrective retry
            // (re-sending only ids that failed validation).
            const batchController = new AbortController();
            childControllers.add(batchController);
            const abortChild = () => batchController.abort();
            translationController.signal.addEventListener("abort", abortChild);
            try {
              return await translateSegmentBatch(batch, extra, batchController);
            } finally {
              translationController.signal.removeEventListener("abort", abortChild);
              childControllers.delete(batchController);
            }
          };

          const worker = async (): Promise<void> => {
            while (cursor < batches.length && !translationController.signal.aborted) {
              const batchIndex = cursor++;
              const extra = batchIndex === 0 ? firstBatchExtra : undefined;
              const { mapping: batchMapping, invalidIds } = await translateBatch(
                batches[batchIndex],
                extra
              );
              if (translationController.signal.aborted) {
                return; // discard results after Cancel
              }

              // Partial results are better than none: keep originals only
              // for ids that failed validation in both attempts.
              if (batchMapping.subject && batchMapping.subject.length > 0) {
                translatedSubjectHtml = escapeHtmlText(batchMapping.subject[0]);
                delete batchMapping.subject;
              }
              for (const id of Object.keys(batchMapping)) {
                mergedMapping[id] = batchMapping[id];
              }
              translatedCount += Object.keys(batchMapping).length;
              keptOriginalCount += invalidIds.filter((id) => id !== "subject").length;
              batchDone += 1;
              const percentDone = Math.round((translatedCount / parsedBody.segments.length) * 100);
              setStatus(
                batches.length > 1
                  ? `Translating to ${targetLanguage} — ${percentDone}% (part ${batchDone}/${batches.length})`
                  : `Translating message to ${targetLanguage}...`
              );
              sendUpdate(false, false);
            }
          };

          let firstError: unknown = null;
          await Promise.allSettled(
            Array.from({ length: Math.min(TRANSLATION_CONCURRENCY, batches.length) }, async () => {
              try {
                await worker();
              } catch (err) {
                if (firstError === null) {
                  firstError = err;
                }
              }
            })
          );

          if (activeRequestControllerRef.current === translationController) {
            activeRequestControllerRef.current = null;
            setHasActiveRequest(false);
          }
          translationController.signal.removeEventListener("abort", abortChildren);

          if (translationController.signal.aborted) {
            sendUpdate(false, true);
            setStatus(
              `Translation cancelled — ${translatedCount} segments translated so far. ` +
                "The partial translation stays in the result window."
            );
            return;
          }

          if (firstError !== null) {
            throw firstError; // keep the workflow's error handling (toast + status)
          }

          sendUpdate(true, false);
          setStatus(
            `Translated ${translatedCount} segments across ${batches.length} batches` +
              (keptOriginalCount > 0 ? `; ${keptOriginalCount} kept original.` : ".")
          );
        }
      }

      if (activeWorkflow.startsWith("preset:")) {
        const presetId = activeWorkflow.slice(7);
        const preset = config.customPresets.find((p) => p.id === presetId);
        if (!preset) {
          throw new Error("Custom preset not found.");
        }

        let sourceText = "";
        let usedSelection = false;

        if (preset.scope === "thread" && hostMode === "compose") {
          const bodyText = await getCurrentBodyText();
          const replyContext = splitDraftAndThread(bodyText);
          sourceText = replyContext.threadText || bodyText;
        } else {
          const source = await resolveWorkflowSourceText(true, preferredScope !== "selection");
          sourceText = source.text;
          usedSelection = source.usedSelection;
        }

        if (!sourceText.trim()) {
          throw new Error(`No email content found to run "${preset.label}".`);
        }

        const metadata = await getEmailMetadata();
        const attachments = await getEmailAttachments();
        const userProfile = getCurrentUserProfile();
        const enrichedThread = buildEnrichedThreadContext("", metadata, attachments, userProfile);

        const optimizedSource = optimizeSourceForLatency(sourceText);

        const initialTitle = preset.label;
        const livePayload = createDialogPayload(
          initialTitle,
          preset.label,
          targetLanguage,
          ""
        );
        void openOrUpdateResultDialog(livePayload).catch((dialogErr) => {
          logError("Initial dialog open failed", dialogErr);
        });

        const streamToDialog = createDialogStreamSender(livePayload);
        const output = await runAi(
          buildCustomPresetMessages(
            preset,
            optimizedSource.text,
            enrichedThread,
            targetLanguage,
            direction.trim(),
            tone,
            formality,
            length
          ),
          (_delta, accumulated) => {
            streamToDialog.push(accumulated);
          }
        );
        streamToDialog.complete(output);
        await presentResult(
          createDialogPayload(
            initialTitle,
            preset.label,
            targetLanguage,
            output
          ),
          activeWorkflow
        );
        setStatus(`${preset.label} completed.`);
      }
    } catch (error) {
      if (isCancelledError(error)) {
        setStatus("Request cancelled.");
        return;
      }

      logError(`Workflow ${activeWorkflow} failed`, error);
      setError((error as Error).message);
    } finally {
      setIsLoading(false);
    }
  };

  const onSavePreset = (presetToSave: CustomPreset) => {
    const validation = validateCustomPreset(presetToSave);
    if (validation) {
      setPresetEditorError(validation);
      return;
    }

    const updatedPresets = [...config.customPresets];
    const existingIndex = updatedPresets.findIndex((p) => p.id === presetToSave.id);
    if (existingIndex >= 0) {
      updatedPresets[existingIndex] = presetToSave;
    } else {
      updatedPresets.push(presetToSave);
    }

    const newConfig = { ...config, customPresets: updatedPresets };
    setConfig(newConfig);
    void saveAiServiceConfig(newConfig);
    setEditingPreset(null);
    setIsEditingNewPreset(false);
    setPresetEditorError("");
    showToast(`Preset "${presetToSave.label}" saved.`);
  };

  const onDeletePreset = (presetId: string) => {
    const updatedPresets = config.customPresets.filter((p) => p.id !== presetId);
    const newConfig = { ...config, customPresets: updatedPresets };
    setConfig(newConfig);
    void saveAiServiceConfig(newConfig);
    showToast("Preset removed.");
  };

  const onResetPresets = () => {
    const newConfig = { ...config, customPresets: [...DEFAULT_CUSTOM_PRESETS] };
    setConfig(newConfig);
    void saveAiServiceConfig(newConfig);
    showToast("Presets reset to defaults.");
  };

  const onExportPresets = () => {
    try {
      const dataStr =
        "data:text/json;charset=utf-8," +
        encodeURIComponent(JSON.stringify(config.customPresets, null, 2));
      const downloadAnchor = document.createElement("a");
      downloadAnchor.setAttribute("href", dataStr);
      downloadAnchor.setAttribute("download", "outlook_ai_presets.json");
      document.body.appendChild(downloadAnchor);
      downloadAnchor.click();
      downloadAnchor.remove();
      showToast("Presets exported to JSON.");
    } catch {
      showToast("Export failed.");
    }
  };

  const onImportPresets = (jsonText: string) => {
    try {
      const parsed = JSON.parse(jsonText);
      if (!Array.isArray(parsed)) {
        throw new Error("Invalid format: expected array of presets.");
      }
      const merged = mergeCustomPresets(parsed);
      const newConfig = { ...config, customPresets: merged };
      setConfig(newConfig);
      void saveAiServiceConfig(newConfig);
      showToast(`Imported ${merged.length} presets.`);
    } catch (e: any) {
      setPresetEditorError(`Import error: ${e?.message || "Invalid JSON"}`);
    }
  };


  const onApplyToDraft = async () => {
    try {
      if (!resultText.trim()) {
        throw new Error("No generated result is available to apply.");
      }

      if (hostMode !== "compose") {
        throw new Error("Apply action is available only in compose mode.");
      }

      const activeWorkflowForResult = selectedHistoryEntry?.workflowKey || workflow;
      if (
        activeWorkflowForResult === "improveReplyDraft" ||
        activeWorkflowForResult === "replyDraft"
      ) {
        const originalBody = await getCurrentBodyText();
        const replyContext = splitDraftAndThread(originalBody);
        const combined = replyContext.threadText
          ? `${resultText}\n\n${replyContext.threadText}`
          : resultText;
        await setComposeBodyText(combined);
      } else if (containsHtmlMarkup(resultText)) {
        await setComposeBodyHtml(resultText);
      } else {
        await setComposeBodyText(resultText);
      }

      setStatus("Draft body updated.");
    } catch (error) {
      logError("Apply to draft failed", error);
      setError((error as Error).message);
    }
  };

  const onInsertAtCursor = async () => {
    try {
      if (!resultText.trim()) {
        throw new Error("No generated result is available to insert.");
      }

      if (hostMode !== "compose") {
        throw new Error("Insert action is available only in compose mode.");
      }

      if (containsHtmlMarkup(resultText)) {
        await insertHtmlAtCursor(resultText);
      } else {
        await insertTextAtCursor(resultText);
      }
      setStatus("Result inserted at cursor.");
    } catch (error) {
      logError("Insert at cursor failed", error);
      setError((error as Error).message);
    }
  };

  const onRestoreOriginalBody = async () => {
    try {
      const snapshot = loadTranslationUndoSnapshot();
      const currentId = getCurrentItemIdOrEmpty();
      if (!snapshot || (snapshot.itemId && currentId && snapshot.itemId !== currentId)) {
        throw new Error("No saved original body for this email.");
      }

      await setComposeBodyHtml(snapshot.originalHtml);
      window.localStorage.removeItem(TRANSLATION_UNDO_STORAGE_KEY);
      setTranslationRestoreAvailable(false);
      setStatus("Original message body restored.");
      showToast("✓ Original message restored.");
    } catch (error) {
      logError("Restore original body failed", error);
      setError((error as Error).message);
    }
  };

  const onAskChat = async () => {
    let chatController: AbortController | null = null;
    try {
      if (!chatQuestion.trim()) {
        throw new Error("Enter a question for chat.");
      }

      if (chatRequestControllerRef.current) {
        chatRequestControllerRef.current.abort();
      }
      chatController = new AbortController();
      chatRequestControllerRef.current = chatController;

      setIsChatLoading(true);
      const source = await resolveWorkflowSourceText(true, preferredScope !== "selection");
      const output = await runAi(
        buildChatMessages(
          source.text,
          resultText,
          chatQuestion.trim(),
          config.preferredLanguage,
          config.promptTemplates
        ),
        undefined,
        chatController
      );

      setChatResponse(output);
      setStatus(
        source.usedSelection ? "Chat response ready (selection context)." : "Chat response ready."
      );
    } catch (error) {
      if (isCancelledError(error)) {
        setStatus("Request cancelled.");
        return;
      }

      logError("Chat failed", error);
      setError((error as Error).message);
    } finally {
      if (chatController && chatRequestControllerRef.current === chatController) {
        chatRequestControllerRef.current = null;
      }
      setIsChatLoading(false);
    }
  };

  const handleKeyDown = (e: KeyboardEvent) => {
    const isInput =
      e.target instanceof HTMLInputElement ||
      e.target instanceof HTMLTextAreaElement ||
      (e.target instanceof HTMLElement && e.target.isContentEditable);

    if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
      e.preventDefault();
      if (!isLoading && !hasActiveRequest && isConfigReady) {
        void onRunWorkflow();
      }
    } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === "R" || e.key === "r")) {
      e.preventDefault();
      if (hostMode === "compose" && resultText) {
        void onApplyToDraft();
      }
    } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === "C" || e.key === "c")) {
      e.preventDefault();
      if (resultText) {
        void onCopyResult();
      }
    } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === "I" || e.key === "i")) {
      e.preventDefault();
      if (hostMode === "compose" && resultText) {
        void onInsertAtCursor();
      }
    } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && (e.key === "S" || e.key === "s")) {
      e.preventDefault();
      if (hostMode === "compose" && !isSuggestingSubject && !hasActiveRequest && isConfigReady) {
        void onSuggestSubject();
      }
    } else if (e.key === "?" && !isInput && !e.ctrlKey && !e.metaKey && !e.altKey) {
      e.preventDefault();
      setIsShortcutsVisible((prev) => !prev);
    } else if (e.key === "Escape") {
      if (isPresetManagerVisible) {
        setIsPresetManagerVisible(false);
        setEditingPreset(null);
      } else if (isShortcutsVisible) {
        setIsShortcutsVisible(false);
      } else if (isPromptEditorVisible) {
        setIsPromptEditorVisible(false);
      } else if (isConfigVisible) {
        setIsConfigVisible(false);
      } else if (hasActiveRequest) {
        onCancelActiveRequest();
      }
    }
  };

  keydownHandlerRef.current = handleKeyDown;

  React.useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      keydownHandlerRef.current(e);
    };

    window.addEventListener("keydown", onKeyDown);
    return () => window.removeEventListener("keydown", onKeyDown);
  }, []);

  return (

    <div className={`ms-welcome theme-${uiTheme}`} style={officeThemeVars as React.CSSProperties}>
      <main className="ms-welcome__main">
        <div className="taskpane-topbar">
          <div className="taskpane-icon-row">
            {!isConfigReady && (
              <span className="taskpane-pill taskpane-pill-warning">Configuration missing</span>
            )}
            <DefaultButton
              className="taskpane-icon-button"
              iconProps={{ iconName: "Starburst" }}
              title="Custom Presets & Personas"
              ariaLabel="Custom Presets & Personas"
              onClick={() => {
                setEditingPreset(null);
                setIsEditingNewPreset(false);
                setPresetEditorError("");
                setIsPresetManagerVisible(true);
              }}
            />
            <DefaultButton
              className="taskpane-icon-button"
              iconProps={{ iconName: "Help" }}
              title="Keyboard shortcuts (?)"
              ariaLabel="Keyboard shortcuts"
              onClick={() => setIsShortcutsVisible(true)}
            />
            <DefaultButton
              className="taskpane-icon-button"
              iconProps={{ iconName: "Bug" }}
              title={isDebugVisible ? "Hide debug panel" : "Show debug panel"}
              ariaLabel={isDebugVisible ? "Hide debug panel" : "Show debug panel"}
              onClick={() => setIsDebugVisible(!isDebugVisible)}
            />
            <DefaultButton
              className="taskpane-icon-button"
              iconProps={{ iconName: "Settings" }}
              title={isConfigVisible ? "Close configuration" : "Open configuration"}
              ariaLabel={isConfigVisible ? "Close configuration" : "Open configuration"}
              onClick={() => setIsConfigVisible(!isConfigVisible)}
            />
          </div>
        </div>

        {availableUpdate && (
          <MessageBar
            messageBarType={MessageBarType.info}
            isMultiline={false}
            onDismiss={() => {
              const dismissed = availableUpdate;
              setAvailableUpdate(null);
              try {
                const raw = window.localStorage.getItem(RELEASE_CHECK_STORAGE_KEY);
                const stored = raw ? (JSON.parse(raw) as Record<string, unknown>) : {};
                window.localStorage.setItem(
                  RELEASE_CHECK_STORAGE_KEY,
                  JSON.stringify({ ...stored, dismissedVersion: dismissed.version })
                );
              } catch {
                // Ignore persistence failures; the banner just reappears later.
              }
            }}
            dismissButtonAriaLabel="Hide update notification"
          >
            New version available: <b>v{availableUpdate.version}</b> —{" "}
            <a href={availableUpdate.url} target="_blank" rel="noopener noreferrer">
              View release
            </a>
          </MessageBar>
        )}



        {isConfigVisible && (
          <div className="taskpane-section taskpane-config">
            <h3>AI Service Configuration</h3>
            <TextField
              label="Base URI"
              value={config.baseUri}
              placeholder="https://internal-ai.example.com"
              onChange={(_ev, value) => setConfig({ ...config, baseUri: value || "" })}
            />
            <p className="taskpane-config-state">Use everything before `/v1/` as base URI.</p>
            <TextField
              label="Chat completions path"
              value={config.chatCompletionsPath}
              placeholder="/v1/chat/completions"
              onChange={(_ev, value) => setConfig({ ...config, chatCompletionsPath: value || "" })}
            />
            <TextField
              label="Resolved chat completions endpoint"
              value={chatCompletionsEndpointPreview}
              readOnly
            />
            <TextField
              label="Model list path"
              value={config.modelListPath}
              placeholder="/v1/model_list"
              onChange={(_ev, value) => setConfig({ ...config, modelListPath: value || "" })}
            />
            <TextField
              label="Resolved model list endpoint"
              value={modelListEndpointPreview}
              readOnly
            />
            <Dropdown
              label="Authentication mode"
              selectedKey={config.authMode}
              options={[
                { key: "umsToken", text: "UMS token (refresh to access token)" },
                { key: "apiKey", text: "Direct API key" },
              ]}
              onChange={(_ev, option) => {
                if (!option) {
                  return;
                }

                setConfig({ ...config, authMode: option.key as AuthMode });
              }}
            />
            {config.authMode === "umsToken" && (
              <>
                <TextField
                  label="Token refresh path"
                  value={config.tokenRefreshPath}
                  placeholder="/v1/token/refresh"
                  onChange={(_ev, value) => setConfig({ ...config, tokenRefreshPath: value || "" })}
                />
                <TextField
                  label="Resolved token refresh endpoint"
                  value={tokenRefreshEndpointPreview}
                  readOnly
                />
                <TextField
                  type="password"
                  canRevealPassword
                  revealPasswordAriaLabel="Show token"
                  label="UMS token"
                  value={config.umsToken}
                  onChange={(_ev, value) => setConfig({ ...config, umsToken: value || "" })}
                />
                <p className="taskpane-config-state">UMS tokens are typically 40-50 characters.</p>
              </>
            )}
            {config.authMode === "apiKey" && (
              <>
                <TextField
                  type="password"
                  canRevealPassword
                  revealPasswordAriaLabel="Show API key"
                  label="API key"
                  value={config.apiKey}
                  onChange={(_ev, value) => setConfig({ ...config, apiKey: value || "" })}
                />
                <p className="taskpane-config-state">
                  Direct API keys are typically longer than 50 characters.
                </p>
              </>
            )}
            <Dropdown
              label="Summary/default translation language"
              selectedKey={config.preferredLanguage}
              options={languageOptions}
              onChange={(_ev, option) => {
                if (!option) {
                  return;
                }

                setConfig({ ...config, preferredLanguage: option.key as SupportedLanguage });
              }}
            />
            <div className="taskpane-actions">
              <DefaultButton onClick={onCheckApiAndRefreshToken} disabled={isCheckingApi}>
                {isCheckingApi
                  ? "Checking API..."
                  : config.authMode === "umsToken"
                  ? "Check API & refresh token"
                  : "Check API key"}
              </DefaultButton>
              <DefaultButton onClick={onRefreshModels} disabled={isLoadingModels}>
                {isLoadingModels ? "Loading models..." : "Refresh model list"}
              </DefaultButton>
              <DefaultButton onClick={() => setIsPromptEditorVisible(true)}>
                Edit prompts
              </DefaultButton>
            </div>
            {config.authMode === "umsToken" && (
              <p className="taskpane-config-state">
                The UMS token is stored in Office roaming settings only, never in browser storage.
                The access token fetched via `/v1/token/refresh` is kept only in memory.
              </p>
            )}
            {config.authMode === "apiKey" && (
              <p className="taskpane-config-state">
                Direct API key is used as bearer token for model and chat requests.
              </p>
            )}
            {availableModels.length > 0 && (
              <Dropdown
                label="Available models"
                selectedKey={
                  availableModels.some((modelEntry) => modelEntry.id === config.model)
                    ? config.model
                    : undefined
                }
                placeholder="Select a model from API list (optional)"
                options={availableModels.map((modelEntry) => ({
                  key: modelEntry.id,
                  text: modelEntry.displayLabel,
                  title:
                    modelEntry.capabilities.length > 0
                      ? `Capabilities: ${modelEntry.capabilities.join(", ")}`
                      : "Capabilities unavailable",
                }))}
                onChange={(_ev, option) =>
                  option && setConfig({ ...config, model: String(option.key) })
                }
              />
            )}
            <TextField
              label="Model (custom or selected)"
              value={config.model}
              onChange={(_ev, value) => setConfig({ ...config, model: value || "" })}
            />
            {modelListInfo && (
              <MessageBar messageBarType={MessageBarType.info} isMultiline={false}>
                {modelListInfo}
              </MessageBar>
            )}
            {modelListError && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                Unable to load model list: {modelListError}. You can still enter a custom model
                manually.
              </MessageBar>
            )}
            <SpinButton
              label="Temperature"
              min={0}
              max={2}
              step={0.1}
              value={String(config.temperature)}
              onValidate={(value) => {
                const parsed = parseFloat(value || "0");
                const normalized = Number.isNaN(parsed) ? 0.4 : Math.max(0, Math.min(2, parsed));
                setConfig({ ...config, temperature: normalized });
                return normalized.toFixed(1);
              }}
            />
            <Checkbox
              label="Place system prompt first in message sequence"
              checked={config.systemPromptFirst}
              onChange={(_ev, checked) =>
                setConfig({ ...config, systemPromptFirst: checked ?? false })
              }
            />
            <p className="taskpane-config-state">
              Enable this for models that require the system message at the beginning of the array
              (e.g. Qwen models via vLLM). Required to resolve &quot;System message must be at the
              beginning&quot; errors.
            </p>
            <div className="taskpane-actions">
              <PrimaryButton onClick={onSaveConfig} disabled={isSavingConfig}>
                Save configuration
              </PrimaryButton>
            </div>
          </div>
        )}

        {!isConfigVisible && !isConfigReady && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline={false}>
            AI configuration is incomplete. Open Configuration to continue.
          </MessageBar>
        )}

        <div className="taskpane-section">
          <div className="taskpane-heading-row">
            <h3 style={{ margin: 0 }}>Workflows</h3>
            {detectedEmailLanguage && (
              <span className="taskpane-pill" style={{ fontSize: "11px" }}>
                🌐 Thread: {detectedEmailLanguage}
              </span>
            )}
          </div>
          {hasActiveRequest && (
            <div className="taskpane-actions">
              <DefaultButton
                iconProps={{ iconName: "Cancel" }}
                title="Cancel active request"
                onClick={onCancelActiveRequest}
              >
                Cancel request
              </DefaultButton>
            </div>
          )}
          <div className="workflow-grid">
            {visibleWorkflows.map((definition) => (
              <DefaultButton
                key={definition.key}
                className={`workflow-button ${workflow === definition.key ? "is-active" : ""}`}
                iconProps={{ iconName: definition.iconName }}
                title={definition.label}
                onClick={() => {
                  if (definition.key === "translate" && workflow !== definition.key) {
                    setWorkflow(definition.key);
                    setStatus("Select target language, then press Translate again to run.");
                    return;
                  }

                  void onRunWorkflow(definition.key);
                }}
                disabled={isLoading || !isConfigReady}
              >
                {definition.shortLabel}
              </DefaultButton>
            ))}
          </div>

          {hostMode === "compose" && translationRestoreAvailable && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline={false}>
              <span style={{ marginRight: "8px" }}>
                Email body was translated in place.
              </span>
              <DefaultButton
                iconProps={{ iconName: "Undo" }}
                onClick={() => void onRestoreOriginalBody()}
              >
                Restore original
              </DefaultButton>
            </MessageBar>
          )}

          {config.customPresets.length > 0 && (
            <>
              <div
                className="taskpane-heading-row"
                style={{ marginTop: "12px", marginBottom: "4px" }}
              >
                <span className="taskpane-config-state" style={{ fontWeight: 600 }}>
                  Custom Presets & Personas:
                </span>
                <DefaultButton
                  className="taskpane-icon-button"
                  iconProps={{ iconName: "Add" }}
                  title="Create or manage custom presets"
                  ariaLabel="Manage presets"
                  onClick={() => {
                    setEditingPreset(null);
                    setIsEditingNewPreset(false);
                    setPresetEditorError("");
                    setIsPresetManagerVisible(true);
                  }}
                />
              </div>
              <div className="workflow-grid">
                {config.customPresets.map((preset) => (
                  <DefaultButton
                    key={preset.id}
                    className={`workflow-button ${workflow === `preset:${preset.id}` ? "is-active" : ""}`}
                    iconProps={{ iconName: preset.iconName || "LightningBolt" }}
                    title={`${preset.label}: ${preset.description}`}
                    onClick={() => void onRunWorkflow(`preset:${preset.id}` as Workflow)}
                    disabled={isLoading || !isConfigReady}
                  >
                    {preset.shortLabel || preset.label}
                  </DefaultButton>
                ))}
              </div>
            </>
          )}

          <p className="taskpane-config-state" style={{ marginTop: "10px" }}>
            Tap a workflow button to run, or press <kbd className="taskpane-inline-kbd">Ctrl+Enter</kbd> to run the selected workflow.
          </p>
        </div>


        <div className="taskpane-section">
          <h3>Options</h3>
          {preferredScope === "selection" && (
            <TextField
              label="Selection override (optional)"
              multiline
              rows={3}
              placeholder="If Outlook can't read selected text, paste the selected lines here."
              value={selectionOverride}
              onChange={(_ev, value) => setSelectionOverride(value || "")}
            />
          )}
          {workflow === "replyDraft" && (
            <>
              <div className="taskpane-heading-row" style={{ marginTop: "4px" }}>
                <span className="taskpane-config-state" style={{ fontWeight: 600 }}>
                  Quick reply intent:
                </span>
              </div>
              <div className="quick-reply-chips">
                {QUICK_REPLY_INTENTS.map((intent, idx) => (
                  <button
                    key={idx}
                    type="button"
                    className="chip-button"
                    onClick={() => {
                      setDirection(intent.text);
                      showToast(`Direction: ${intent.label}`);
                    }}
                    title={intent.text}
                  >
                    {intent.label}
                  </button>
                ))}
              </div>
              <TextField
                multiline
                rows={4}
                label="Direction for reply"
                placeholder="Example: confirm timeline, ask for final numbers by Friday, and keep the tone polite"
                value={direction}
                onChange={(_ev, value) => setDirection(value || "")}
              />
            </>
          )}

          {(workflow === "replyDraft" ||
            workflow === "improveDraft" ||
            workflow === "improveReplyDraft") && (
            <>
              <Dropdown
                label="Tone"
                selectedKey={tone}
                options={toneOptions}
                onChange={(_ev, option) => option && setTone(option.key as ToneOption)}
              />
              <Dropdown
                label="Formality"
                selectedKey={formality}
                options={formalityOptions}
                onChange={(_ev, option) => option && setFormality(option.key as FormalityOption)}
              />
              <Dropdown
                label="Length"
                selectedKey={length}
                options={lengthOptions}
                onChange={(_ev, option) => option && setLength(option.key as LengthOption)}
              />
            </>
          )}

          {(workflow === "translate" || workflow === "actionItems") && (
            <Dropdown
              label="Target language"
              selectedKey={targetLanguage}
              options={languageOptions}
              onChange={(_ev, option) =>
                option && setTargetLanguage(option.key as SupportedLanguage)
              }
            />
          )}
        </div>

        {hostMode === "compose" && (
          <div className="taskpane-section">
            <div className="taskpane-heading-row">
              <h3>Subject Line Assistant</h3>
              <DefaultButton
                onClick={onSuggestSubject}
                disabled={isSuggestingSubject || hasActiveRequest || !isConfigReady}
                iconProps={{ iconName: "Lightbulb" }}
              >
                {isSuggestingSubject ? "Suggesting..." : "Suggest subjects"}
              </DefaultButton>
            </div>
            {subjectSuggestions.length > 0 && (
              <div className="subject-suggestions">
                {subjectSuggestions.map((suggestion, idx) => (
                  <button
                    key={idx}
                    type="button"
                    className="subject-suggestion-item"
                    onClick={() => void onApplySubject(suggestion)}
                    title="Click to apply this subject line to the email"
                  >
                    <span>{suggestion}</span>
                    <span
                      style={{ fontSize: "11px", color: "var(--app-accent)", fontWeight: 600 }}
                    >
                      Apply
                    </span>
                  </button>
                ))}
              </div>
            )}
          </div>
        )}

        {(hasActiveRequest || activePayload) && (
          <div className="taskpane-section">
            <div className="taskpane-heading-row">
              <h3>
                {hasActiveRequest ? "Generating with AI..." : activePayload?.title || "AI Result"}
              </h3>
              <div className="taskpane-actions">
                {activePayload &&
                  (workflow === "improveDraft" || workflow === "improveReplyDraft") &&
                  originalDraftForDiff && (
                    <div className="diff-toggle-group">
                      <button
                        type="button"
                        className={`diff-toggle-btn ${diffViewMode === "text" ? "is-active" : ""}`}
                        onClick={() => setDiffViewMode("text")}
                      >
                        Text
                      </button>
                      <button
                        type="button"
                        className={`diff-toggle-btn ${diffViewMode === "diff" ? "is-active" : ""}`}
                        onClick={() => setDiffViewMode("diff")}
                      >
                        Visual Diff
                      </button>
                    </div>
                  )}
                {activePayload && (
                  <DefaultButton
                    className="taskpane-icon-button"
                    iconProps={{ iconName: "Copy" }}
                    title="Copy result (Ctrl+Shift+C)"
                    ariaLabel="Copy result"
                    onClick={onCopyResult}
                  />
                )}
              </div>
            </div>

            {hasActiveRequest && (
              <div className="taskpane-markup-preview">
                <div className="taskpane-markup">
                  {streamingResultText ? (
                    <>
                      {streamingResultText}
                      <span className="streaming-cursor" />
                    </>
                  ) : (
                    <div style={{ display: "flex", alignItems: "center", gap: "8px", color: "var(--app-muted, #6b7280)", fontStyle: "italic" }}>
                      <span className="streaming-cursor" />
                      <span>{statusText || "Contacting AI model & generating response..."}</span>
                    </div>
                  )}
                </div>
              </div>
            )}

            {!hasActiveRequest && activePayload && (
              <>
                {diffViewMode === "diff" &&
                (workflow === "improveDraft" || workflow === "improveReplyDraft") &&
                originalDraftForDiff ? (
                  <div
                    className="diff-container"
                    dangerouslySetInnerHTML={{ __html: diffHtml }}
                  />
                ) : (
                  <div
                    className="taskpane-markup-preview"
                    dangerouslySetInnerHTML={{
                      __html: formatStructuredTextAsHtml(resultText),
                    }}
                  />
                )}

                {hostMode === "compose" && (
                  <div className="taskpane-actions">
                    <PrimaryButton onClick={onApplyToDraft} title="Replace draft (Ctrl+Shift+R)">
                      Replace draft <span className="taskpane-inline-kbd">Ctrl+Shift+R</span>
                    </PrimaryButton>
                    <DefaultButton onClick={onInsertAtCursor} title="Insert at cursor (Ctrl+Shift+I)">
                      Insert at cursor <span className="taskpane-inline-kbd">Ctrl+Shift+I</span>
                    </DefaultButton>
                    <DefaultButton onClick={onCopyResult} title="Copy to clipboard (Ctrl+Shift+C)">
                      Copy <span className="taskpane-inline-kbd">Ctrl+Shift+C</span>
                    </DefaultButton>
                  </div>
                )}
              </>
            )}
          </div>
        )}

        {isLoading && !hasActiveRequest && (
          <Progress title="Loading" message="The AI service is processing your request..." />
        )}

        {statusText && (
          hasActiveRequest ? (
            <div className="status-progress" role="status">
              <span className="status-progress-dot" aria-hidden="true" />
              <span>{statusText}</span>
            </div>
          ) : (
            <MessageBar messageBarType={MessageBarType.success} isMultiline>
              {statusText}
            </MessageBar>
          )
        )}

        {errorText && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            {errorText} (open Debug in top-right for technical details)
          </MessageBar>
        )}

        <div className="taskpane-section">
          <h3>Result History</h3>
          {currentItemHistory.length === 0 && (
            <p className="taskpane-config-state">No results yet for this email.</p>
          )}
          {currentItemHistory.length > 0 && (
            <div className="history-list">
              {currentItemHistory.map((entry) => (
                <button
                  key={entry.id}
                  type="button"
                  className={`history-item ${
                    selectedHistoryEntryId === entry.id ? "is-selected" : ""
                  }`}
                  onClick={() => {
                    void onOpenHistoryEntry(entry);
                  }}
                >
                  <span className="history-title">{entry.payload.title}</span>
                  <span className="history-meta">
                    {entry.payload.workflow} | {new Date(entry.createdAt).toLocaleString()}
                  </span>
                </button>
              ))}
            </div>
          )}
        </div>


        <div className="taskpane-section">
          <h3>Chat with AI</h3>
          <TextField
            multiline
            rows={4}
            label="Ask a question about this email"
            placeholder="Example: What are the top 3 unresolved actions and who owns each?"
            value={chatQuestion}
            onChange={(_ev, value) => setChatQuestion(value || "")}
          />
          <div className="taskpane-actions">
            <PrimaryButton onClick={onAskChat} disabled={isChatLoading || !isConfigReady}>
              {isChatLoading ? "Asking..." : "Ask AI"}
            </PrimaryButton>
          </div>
          <div className="taskpane-markup-chat">
            <div
              className="taskpane-markup"
              dangerouslySetInnerHTML={{
                __html: formatStructuredTextAsHtml(
                  chatResponse || "Chat response will appear here."
                ),
              }}
            />
          </div>
        </div>
      </main>
      {isDebugVisible && (
        <div className="taskpane-debug-panel">
          <div className="taskpane-heading-row">
            <h3>Debug</h3>
            <div className="taskpane-actions">
              <DefaultButton onClick={() => setDebugLog([])} disabled={debugLog.length === 0}>
                Clear
              </DefaultButton>
              <DefaultButton onClick={() => setIsDebugVisible(false)}>Close</DefaultButton>
            </div>
          </div>
          <TextField
            multiline
            rows={12}
            value={debugLog.length > 0 ? debugLog.join("\n\n-----\n\n") : "No log entries yet."}
            readOnly
          />
        </div>
      )}

      <Dialog
        hidden={!isPromptEditorVisible}
        onDismiss={() => setIsPromptEditorVisible(false)}
        dialogContentProps={{
          type: DialogType.largeHeader,
          title: "Prompt templates",
          subText:
            "Edit the prompts used by each workflow. Use placeholders listed below. Changes are saved when you save configuration.",
        }}
        minWidth={820}
        modalProps={{ isBlocking: false }}
      >
        <Dropdown
          label="Template"
          selectedKey={selectedPromptTemplateKey}
          options={PROMPT_TEMPLATE_DEFINITIONS.map((definition) => ({
            key: definition.key,
            text: definition.label,
          }))}
          onChange={(_ev, option) => {
            if (!option) {
              return;
            }

            setSelectedPromptTemplateKey(option.key as PromptTemplateKey);
          }}
        />
        <p className="taskpane-config-state">{selectedPromptTemplateDefinition.description}</p>
        <p className="taskpane-config-state">
          Placeholders:{" "}
          {selectedPromptTemplateDefinition.placeholders.length > 0
            ? selectedPromptTemplateDefinition.placeholders
                .map((placeholder) => `{{${placeholder}}}`)
                .join(", ")
            : "(none)"}
        </p>
        <TextField
          multiline
          rows={16}
          value={config.promptTemplates[selectedPromptTemplateKey] || ""}
          onChange={(_ev, value) => onUpdatePromptTemplate(selectedPromptTemplateKey, value || "")}
        />
        <DialogFooter>
          <DefaultButton onClick={onResetSelectedPromptTemplate}>Reset selected</DefaultButton>
          <DefaultButton onClick={onResetAllPromptTemplates}>Reset all</DefaultButton>
          <PrimaryButton onClick={() => setIsPromptEditorVisible(false)} text="Done" />
        </DialogFooter>
      </Dialog>
      <Dialog
        hidden={!isShortcutsVisible}
        onDismiss={() => setIsShortcutsVisible(false)}
        dialogContentProps={{
          type: DialogType.normal,
          title: "Keyboard Shortcuts",
          subText: "Speed up your workflow with these keyboard shortcuts in the taskpane:",
        }}
        minWidth={460}
        modalProps={{ isBlocking: false }}
      >
        <table className="shortcuts-table">
          <tbody>
            <tr>
              <td><kbd>Ctrl</kbd> + <kbd>Enter</kbd></td>
              <td>Run currently selected workflow</td>
            </tr>
            <tr>
              <td><kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>R</kbd></td>
              <td>Replace email draft with AI result</td>
            </tr>
            <tr>
              <td><kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>C</kbd></td>
              <td>Copy AI result to clipboard</td>
            </tr>
            <tr>
              <td><kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>I</kbd></td>
              <td>Insert AI result at cursor</td>
            </tr>
            <tr>
              <td><kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>S</kbd></td>
              <td>Suggest subject lines (compose mode)</td>
            </tr>
            <tr>
              <td><kbd>Escape</kbd></td>
              <td>Cancel active AI request / close dialogs</td>
            </tr>
            <tr>
              <td><kbd>?</kbd></td>
              <td>Open this keyboard shortcuts cheat sheet</td>
            </tr>
          </tbody>
        </table>
        <p className="taskpane-config-state" style={{ marginTop: "12px" }}>
          On macOS, use <kbd>Cmd</kbd> instead of <kbd>Ctrl</kbd>.
        </p>
        <DialogFooter>
          <PrimaryButton onClick={() => setIsShortcutsVisible(false)} text="Got it" />
        </DialogFooter>
      </Dialog>

      <Dialog
        hidden={!isPresetManagerVisible}
        onDismiss={() => {
          setIsPresetManagerVisible(false);
          setEditingPreset(null);
        }}
        dialogContentProps={{
          type: DialogType.largeHeader,
          title: editingPreset
            ? isEditingNewPreset
              ? "New Custom Preset"
              : `Edit Preset: ${editingPreset.label}`
            : "Custom Presets & Personas",
          subText: editingPreset
            ? "Configure your prompt persona, system instructions, and dynamic placeholders."
            : "One-click workflows tailored to your specific communication style and business tasks.",
        }}
        minWidth={680}
        modalProps={{ isBlocking: false }}
      >
        {presetEditorError && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline={false}>
            {presetEditorError}
          </MessageBar>
        )}

        {editingPreset ? (
          <div className="preset-editor-form">
            <TextField
              label="Preset Name"
              required
              value={editingPreset.label}
              placeholder="e.g. Executive Brief"
              onChange={(_ev, val) =>
                setEditingPreset({
                  ...editingPreset,
                  label: val || "",
                  shortLabel: editingPreset.shortLabel || (val || "").slice(0, 15),
                })
              }
            />
            <TextField
              label="Short Label (for workflow grid button)"
              value={editingPreset.shortLabel || ""}
              placeholder="e.g. Exec Brief"
              onChange={(_ev, val) =>
                setEditingPreset({ ...editingPreset, shortLabel: val || "" })
              }
            />
            <Dropdown
              label="Icon"
              selectedKey={editingPreset.iconName || "LightningBolt"}
              options={AVAILABLE_PRESET_ICONS}
              onChange={(_ev, option) => {
                if (option) {
                  setEditingPreset({ ...editingPreset, iconName: option.key as string });
                }
              }}
            />
            <TextField
              label="Description (tooltip)"
              value={editingPreset.description || ""}
              placeholder="Brief summary of what this preset does"
              onChange={(_ev, val) =>
                setEditingPreset({ ...editingPreset, description: val || "" })
              }
            />
            <TextField
              label="System Prompt"
              required
              multiline
              rows={4}
              value={editingPreset.systemPrompt || ""}
              placeholder="System behavior and instructions for the AI model..."
              onChange={(_ev, val) =>
                setEditingPreset({ ...editingPreset, systemPrompt: val || "" })
              }
            />
            <div>
              <label className="ms-Label" style={{ display: "block", marginBottom: "4px" }}>
                User Prompt Template
              </label>
              <div style={{ marginBottom: "6px" }}>
                <span className="taskpane-config-state" style={{ marginRight: "6px" }}>
                  Click to insert placeholder:
                </span>
                {["{{source}}", "{{thread_context}}", "{{output_language}}", "{{direction}}", "{{style}}"].map(
                  (placeholder) => (
                    <button
                      key={placeholder}
                      type="button"
                      className="preset-placeholder-tag"
                      onClick={() => {
                        const current = editingPreset.userPromptTemplate || "";
                        setEditingPreset({
                          ...editingPreset,
                          userPromptTemplate: current ? `${current}\n${placeholder}` : placeholder,
                        });
                      }}
                    >
                      {placeholder}
                    </button>
                  )
                )}
              </div>
              <TextField
                required
                multiline
                rows={6}
                value={editingPreset.userPromptTemplate || ""}
                placeholder="User message template with placeholders like {{source}}, {{thread_context}}..."
                onChange={(_ev, val) =>
                  setEditingPreset({ ...editingPreset, userPromptTemplate: val || "" })
                }
              />
            </div>
            <DialogFooter>
              <DefaultButton
                onClick={() => {
                  setEditingPreset(null);
                  setPresetEditorError("");
                }}
                text="Cancel"
              />
              <PrimaryButton
                onClick={() => onSavePreset(editingPreset)}
                text="Save Preset"
              />
            </DialogFooter>
          </div>
        ) : (
          <div>
            <div className="preset-list">
              {config.customPresets.map((preset) => (
                <div key={preset.id} className="preset-card">
                  <div className="preset-card-header">
                    <div className="preset-card-title">
                      <DefaultButton
                        iconProps={{ iconName: preset.iconName || "LightningBolt" }}
                        style={{ minWidth: "32px", padding: 0, height: "32px" }}
                        disabled
                      />
                      <span>{preset.label}</span>
                      {preset.isBuiltIn && <span className="preset-tag">Built-in</span>}
                    </div>
                    <div className="taskpane-actions" style={{ margin: 0 }}>
                      <DefaultButton
                        iconProps={{ iconName: "Edit" }}
                        title="Edit preset"
                        onClick={() => {
                          setEditingPreset({ ...preset });
                          setIsEditingNewPreset(false);
                          setPresetEditorError("");
                        }}
                      />
                      <DefaultButton
                        iconProps={{ iconName: "Copy" }}
                        title="Clone preset"
                        onClick={() => {
                          setEditingPreset({
                            ...preset,
                            id: `preset-${Date.now().toString(36)}`,
                            label: `${preset.label} (Copy)`,
                            shortLabel: `${preset.shortLabel || preset.label} Copy`.slice(0, 15),
                            isBuiltIn: false,
                          });
                          setIsEditingNewPreset(true);
                          setPresetEditorError("");
                        }}
                      />
                      {!preset.isBuiltIn && (
                        <DefaultButton
                          iconProps={{ iconName: "Delete" }}
                          title="Delete preset"
                          onClick={() => onDeletePreset(preset.id)}
                        />
                      )}
                    </div>
                  </div>
                  {preset.description && (
                    <div className="preset-card-desc">{preset.description}</div>
                  )}
                </div>
              ))}
            </div>
            <DialogFooter>
              <DefaultButton
                iconProps={{ iconName: "Add" }}
                onClick={() => {
                  setEditingPreset({
                    id: `preset-${Date.now().toString(36)}`,
                    label: "",
                    shortLabel: "",
                    iconName: "LightningBolt",
                    description: "",
                    systemPrompt:
                      "You are an executive email assistant. Provide clear, professional output.",
                    userPromptTemplate:
                      "{{style}}\n\n{{source}}\n\n{{thread_context}}",
                    scope: "all",
                    isBuiltIn: false,
                  });
                  setIsEditingNewPreset(true);
                  setPresetEditorError("");
                }}
                text="New Preset"
              />
              <DefaultButton
                iconProps={{ iconName: "Download" }}
                onClick={onExportPresets}
                title="Export presets as JSON"
                text="Export"
              />
              <DefaultButton
                iconProps={{ iconName: "Refresh" }}
                onClick={onResetPresets}
                title="Reset to default built-in presets"
                text="Reset defaults"
              />
              <PrimaryButton
                onClick={() => {
                  setIsPresetManagerVisible(false);
                  setEditingPreset(null);
                }}
                text="Done"
              />
            </DialogFooter>
          </div>
        )}
      </Dialog>

      {toastMessage && <div className="taskpane-toast">{toastMessage}</div>}
    </div>
  );
}



