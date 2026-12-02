import { PublicClientApplication, type AccountInfo } from "@azure/msal-browser"
import { loadConfig } from "./config"
import "./style.css"
import {
  listChatsPage,
  fetchChatById,
  fetchChatMessages,
  chatDisplayName,
  buildChatArchiveFilename,
  type TeamsChatItem,
  type TeamsChatMessage,
} from "./sources/teams-chats"
import { formatDateStamp, formatPulledStamp } from "./sources/filename-format"
import {
  listRecordings,
  buildTranscriptFilename,
  type RecordingItem,
  type RecordingContainer,
} from "./sources/teams-call-recordings"
import {
  resolveRecordingFromUrl,
  fetchRecordingTranscripts,
  ProtectedRecordingError,
} from "./sources/teams-recordings"
import { vttToMarkdown } from "./format/transcript-markdown"
import { renderChatMarkdown } from "./format/chat-markdown"
import { threadToMarkdown, buildThreadFilename, threadsToChannelMarkdown, buildChannelFilename } from "./format/channel-markdown"
import {
  listTeams,
  listChannels,
  fetchChannelThreadsInRange,
  fetchChannelThreadPreview,
  fetchChannelLastActivity,
  type TeamInfo,
  type ChannelContainer,
  type ChannelThread,
} from "./sources/teams-channels"
import { saveAsText } from "./destinations/browser"
import { saveTextToOneDrive, getOneDriveFolderWebUrl } from "./destinations/onedrive"
import {
  loadUserPrefs,
  saveUserPrefs,
  type UserPrefs,
  type Destination,
  type ChatRange,
} from "./cache/prefs"
import {
  loadCachedChats,
  saveCachedChats,
  clearCachedChats,
  ageMs,
  formatAge,
} from "./cache/chats-cache"
import { loadMarks, saveMarks, loadRemovedMarks, saveRemovedMarks } from "./cache/marks"
import { loadIgnored, saveIgnored } from "./cache/ignored"
import { loadChatPrefs, saveChatPrefs } from "./cache/chat-prefs"
import { loadRecordingPrefs, saveRecordingPrefs } from "./cache/recording-prefs"
import { loadUIState, saveUIState } from "./cache/ui-state"
import {
  loadOneDriveState,
  saveOneDriveState,
  mergeStates,
  deviceIdentifier,
  type AppState,
  type ChatPrefs,
  type RecordingPrefs,
} from "./state/onedrive-state"

const app = document.getElementById("app") as HTMLDivElement

const config = await loadConfig().catch((error: unknown) => {
  app.textContent =
    `Unable to initialize sign-in: ${error instanceof Error ? error.message : "Runtime settings unavailable."} ` +
    "Check AO runtime settings, or public/ao-config.json for local development. See README.md."
  throw error
})

const msal = new PublicClientApplication({
  auth: {
    clientId: config.clientId,
    authority: `https://login.microsoftonline.com/${config.tenantId}`,
    redirectUri: window.location.origin + "/auth-callback",
  },
})

await msal.initialize()
const redirectResp = await msal.handleRedirectPromise()
if (redirectResp?.account) msal.setActiveAccount(redirectResp.account)

// MSAL returns the auth code to the anonymous /auth-callback route, which is kept OUTSIDE the
// EasyAuth `authenticated` gate so the #code fragment survives the round-trip (the gate would
// otherwise 302 the return to /.auth/login and strip the fragment -> login loop). Once the
// account is established in the MSAL cache here, route into the real app at /.
if (window.location.pathname === "/auth-callback") {
  window.location.replace("/")
}

if (!msal.getActiveAccount()) {
  const cached = msal.getAllAccounts()
  if (cached.length > 0) {
    // Returning visit \u2014 reuse the account MSAL already cached (sync, instant).
    msal.setActiveAccount(cached[0])
  }
}

// ----- State -----

interface ChatsState {
  chats: TeamsChatItem[]
}

interface RecordingsState {
  containers: RecordingContainer[]
  chatsScanned: number
  truncated: boolean
}

/** Per-channel preview state (lazy, fetched on first expand or favorite). */
interface ChannelPreviewEntry {
  status: "pending" | "loading" | "resolved" | "error"
  preview: ChannelThread[]
  total: number
  truncated: boolean
  errorMessage?: string
  /** Window stamp when this entry was fetched; stale if != channelWindowStamp. */
  windowStamp: number
}

/** aws: per-chat in-window message COUNT state — a lazy, bounded, tri-state
 * badge mirroring the channel thread-count pattern (ChannelPreviewEntry /
 * ensureChannelPreview / renderThreadIndicator). Populated on first chat expand,
 * never eagerly at render for every chat. */
interface ChatCountEntry {
  status: "loading" | "resolved" | "error"
  count: number
  /** true when the bounded page cap was hit before the window was exhausted
   * (rendered as "N+"). */
  truncated: boolean
  /** Window stamp when fetched; stale if != channelWindowStamp. */
  windowStamp: number
}

type SortKey = "marked-first" | "recent" | "name"

interface FilterState {
  search: string
  enabledTypes: Set<string>
  sortKey: SortKey
  markedOnly: boolean
  showIgnored: boolean
  // dzo: top-level item-kind view filters (default all ON), persisted in
  // ui-state chatFilter. Applied in applyContainerFiltersAndSort (chats) and the
  // channel path of rerenderContainerList (channels), plus per-row message/
  // recording gating.
  showChats: boolean
  showChannels: boolean
  showRecordings: boolean
}

type SyncStatus = "idle" | "syncing" | "synced" | "error" | "offline"

const KNOWN_TYPES: { id: string; label: string }[] = [
  { id: "oneOnOne", label: "1:1" },
  { id: "group", label: "Group" },
  { id: "meeting", label: "Meeting" },
]

const SIGNIN_SCOPES = [
  "User.Read",
  "Chat.Read",
  "Files.Read.All",
  "Files.ReadWrite",
  "Team.ReadBasic.All",
  "Channel.ReadBasic.All",
  "ChannelMessage.Read.All",
]

let chatsState: ChatsState = { chats: [] }
let recordingsState: RecordingsState = { containers: [], chatsScanned: 0, truncated: false }
let channelsState: { containers: ChannelContainer[] } = { containers: [] }
/** Per-channel preview state: keyed by channel composite id. Cleared on window change. */
let channelPreviewMap: Map<string, ChannelPreviewEntry> = new Map()
/** Channels currently expanded (ephemeral, not persisted). */
const expandedChannelIds: Set<string> = new Set()
/** Incremented whenever the date window changes; stale preview results are discarded. */
let channelWindowStamp = 0
/** Window used for channel preview fetches (same as recording window when both run). */
let lastChannelWindow: { fromMs: number; toMs: number } | null = null
/** All joined teams, populated by backgroundLoadChannels (Phase 1). Used by the team picker. */
let availableTeams: TeamInfo[] = []
/** Per-channel last-activity timestamp (ms). null = access denied / no messages.
 * undefined (absent from map) = not yet resolved. Keyed by composite channel id. */
const channelActivityMap: Map<string, number | null> = new Map()
/** Matches channelWindowStamp — stale activity resolutions are discarded when they differ. */
let channelActivityStamp = 0
/** aws: per-chat in-window message count state (lazy, on first expand). Keyed by
 * chatId. Cleared alongside channelPreviewMap whenever the window changes. */
let chatMessageCountMap: Map<string, ChatCountEntry> = new Map()
/** Fast lookup: chatId \u2192 RecordingContainer (populated by background recordings scan). */
let recordingsMap: Map<string, RecordingContainer> = new Map()
/** True while the background recordings scan is running; rows show pending indicator. */
/** True after the background recordings scan has completed (success or error); distinguishes
 * "no entry yet — still checking" from "no entry — scan done, couldn't determine". */

let filterState: FilterState = {
  search: "",
  enabledTypes: new Set(KNOWN_TYPES.map((t) => t.id)),
  sortKey: "marked-first",
  markedOnly: false,
  showIgnored: false,
  showChats: true,
  showChannels: true,
  showRecordings: true,
}
/** nhk: whether the Teams (channels) picker is collapsed to a selected-summary.
 * Persisted per-device in ui-state. Defaults to collapsed. */
let teamPickerCollapsed = true
let markedIds: Set<string> = new Set()
/** Tombstones for `markedIds`: stream keys explicitly un-favorited (same key
 * shape as markedIds \u2014 bare chatId, `chatId::rec`, or `channelId::chan`).
 * Needed so an OneDrive merge (mergeStates) can tell "never favorited" apart
 * from "favorited, then explicitly un-favorited" and let the removal win over
 * a stale device's copy of markedIds. Cleared for a key the moment that key
 * is favorited again. See buildLocalState / pullAndMergeOneDriveState. */
let removedMarkedIds: Set<string> = new Set()
let ignoredIds: Set<string> = new Set()
let chatPrefs: Record<string, ChatPrefs> = {}
let recordingPrefs: Record<string, RecordingPrefs> = {}
let userPrefs: UserPrefs = {
  destination: "browser",
  oneDriveFolder: "/m365-pull/teams-chats",
}
let syncStatus: SyncStatus = "idle"
let lastSyncedAt: Date | null = null
let lastSyncError: string | null = null

/** Ephemeral artifact selection — NOT synced, NOT in OneDrive AppState.
 * Key format: "msg:{chatId}" for Messages, "rec:{rec.id}" for Recordings. */
const selectedArtifacts: Set<string> = new Set()
/** Ephemeral expand state — NOT persisted across page reloads. */
const expandedChatIds: Set<string> = new Set()

/** Recording ids whose transcript fetch hit the SharePoint "protected mp4"
 * whitelist gate (ProtectedRecordingError). Ephemeral — NOT persisted; a
 * fresh load re-discovers this the same way, on the next download attempt.
 * recordingArtifactRowHtml uses this to hand the user off to the browser
 * extension instead of showing a normal download button. */
const protectedRecordingIds: Set<string> = new Set()
/** Chrome Web Store listing for the first-party-origin capture tool. Protected
 * recordings can't be pulled by this app (see ProtectedRecordingError); this
 * is the tool that can, run at the SharePoint/Stream origin itself. */
const PROTECTED_CAPTURE_EXTENSION_URL =
  "https://chromewebstore.google.com/detail/teams-transcript-to-markd/mkkfjnjhhfnhbfcmaljelamolajalaci"
/** localStorage flag ("1" = set) that suppresses the AUTOMATIC protected-capture
 * popover only. When set: the popover no longer auto-opens on a single or bulk
 * protected failure — but the per-row ⓘ still opens it on demand, and the
 * per-row / bulk-status OPEN-icon links still work. Not user-scoped (unlike
 * keyFor(userKey) elsewhere) — it's a device-local UI preference. */
const PROTECTED_NOTE_DISMISSED_KEY = "m365pull.hideProtectedCaptureNote"
/** Fixed id of the ONE shared, generic protected-capture popover (created once,
 * lives in <body>, reused by every protected row's ⓘ trigger via the native
 * Popover API and by the auto-open on protected failures). */
const PROTECTED_POPOVER_ID = "protected-capture-popover"

/** True when the user has opted out of the AUTOMATIC popover (see
 * PROTECTED_NOTE_DISMISSED_KEY). Only gates auto-open — never the on-demand ⓘ
 * or the OPEN-icon links. */
function isProtectedAutoPopupSuppressed(): boolean {
  return localStorage.getItem(PROTECTED_NOTE_DISMISSED_KEY) === "1"
}

// ----- Progressive-disclosure toolbar state (3-section toolbar, 2026-06-18) -----

/** True once a load has completed at least once. Gates "reload on setting change"
 * (replaces the old `!refreshchats.hidden` signal) and post-load section reveal. */
let hasLoadedOnce = false
/** Last recording-scan window, kept so the checklist's recordings Retry can re-run. */
let lastRecordingWindow: { fromMs: number; toMs: number } | null = null

// Build B: Include is a LOAD-SCOPE. The live §1 chips write userPrefs.includeMessages/
// includeRecordings, but §1 collapses to a receipt after load, so the scope can only
// change via the picker (pre-load, or Change→re-pick→Load). We CAPTURE the chip state
// at load time into these module vars; render/filter/action logic reads THESE (not the
// live chip state) so the listed experience always matches what the load actually pulled.
// Defaults both-on so any pre-load render matches today's behavior.
let loadIncludeMessages = true
let loadIncludeRecordings = true

type LoadStepState = "pending" | "running" | "done" | "error"
interface LoadStep {
  id: "signin" | "chats" | "channels" | "recordings" | "done"
  label: string
  detail?: string
  state: LoadStepState
  error?: string
}
/** Live checklist model shown in §1 during a load. */
let loadSteps: LoadStep[] = []

// ----- Helpers -----

function el<T extends HTMLElement>(id: string): T {
  const e = document.getElementById(id)
  if (!e) throw new Error(`#${id} not in DOM`)
  return e as T
}

function escapeHtml(s: string): string {
  return s.replace(
    /[&<>"]/g,
    (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!,
  )
}

function formatDate(iso: string): string {
  if (!iso) return ""
  return new Date(iso).toLocaleString()
}

function formatDateShort(d: Date): string {
  return d.toLocaleDateString(undefined, {
    year: "numeric",
    month: "short",
    day: "numeric",
  })
}

/** Format an ISO 8601 duration (e.g. "PT15M1.826S") into a readable string like "15m 1s". */
function formatIsoDuration(iso: string): string {
  const m = iso.match(/PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+(?:\.\d+)?)S)?/)
  if (!m) return iso
  const h = parseInt(m[1] || "0", 10)
  const min = parseInt(m[2] || "0", 10)
  const sec = Math.floor(parseFloat(m[3] || "0"))
  const parts: string[] = []
  if (h > 0) parts.push(`${h}h`)
  if (min > 0) parts.push(`${min}m`)
  if (sec > 0 || parts.length === 0) parts.push(`${sec}s`)
  return parts.join(" ")
}

/** Artifact IDs for a chat, SCOPED to the captured load-time Include scope:
 * "msg:{chatId}" (only when Messages is in scope) + "rec:{rec.id}" for each
 * confirmed recording (only when Recordings is in scope). Select-all, the global
 * select-all count, and per-chat selection all read this, so a suppressed type
 * is never selectable. */
function getArtifactIds(chatId: string, recContainer: RecordingContainer | undefined): string[] {
  const ids: string[] = []
  if (loadIncludeMessages) ids.push(`msg:${chatId}`)
  if (loadIncludeRecordings && recContainer && recContainer.recordings.length > 0) {
    recContainer.recordings.forEach((r) => ids.push(`rec:${r.id}`))
  }
  return ids
}

// ----- Phase 2 favorites: per-stream keys over the existing synced `marks` set -----
//
// A chat has up to TWO favorite targets, both stored in the SAME `markedIds`
// string set (so the additive union merge in onedrive-state.ts keeps working):
//   - messages stream   -> bare `chatId`            (matches the legacy v1 key)
//   - recordings stream  -> `${chatId}::rec`         (collision-safe suffix)
// A bare chatId never contains "::", so the two keyspaces never overlap, and a
// recordings-stream key can never be mistaken for the old per-recording
// `callId::filename` marks (those are dropped on migration).

const REC_STREAM_SUFFIX = "::rec"
/** Suffix for channel-stream favorite keys (e.g. `${teamId}::${channelId}::chan`).
 * Distinct from `::rec` and from bare chatIds (which never contain `::`). */
const CHAN_STREAM_SUFFIX = "::chan"

function chanStreamKey(channelId: string): string {
  return `${channelId}${CHAN_STREAM_SUFFIX}`
}
/** True when the channel (by composite id) has been favorited for sync. */
function isChannelFavorited(channelId: string): boolean {
  return markedIds.has(chanStreamKey(channelId))
}

/** localStorage key tracking whether the Phase 2 favorites migration has run. */
function favMigrationKey(userKey: string): string {
  return `m365-pull.favver.${userKey}`
}
function favSchemaVersion(userKey: string): number {
  try {
    return parseInt(localStorage.getItem(favMigrationKey(userKey)) || "1", 10) || 1
  } catch {
    return 1
  }
}
function setFavSchemaVersion(userKey: string, v: number): void {
  try {
    localStorage.setItem(favMigrationKey(userKey), String(v))
  } catch {
    /* ignore quota / disabled storage */
  }
}

function recStreamKey(chatId: string): string {
  return `${chatId}${REC_STREAM_SUFFIX}`
}
function isMessagesFavorited(chatId: string): boolean {
  return markedIds.has(chatId)
}
function isRecordingsFavorited(chatId: string): boolean {
  return markedIds.has(recStreamKey(chatId))
}
/** True when EITHER stream of this chat is favorited (drives collapsed ★ state). */
function isChatFavorited(chatId: string): boolean {
  return isMessagesFavorited(chatId) || isRecordingsFavorited(chatId)
}
/** Map any favorite stream key back to its owning chatId. */
function favoriteKeyToChatId(key: string): string {
  return key.endsWith(REC_STREAM_SUFFIX) ? key.slice(0, -REC_STREAM_SUFFIX.length) : key
}
/** Distinct chatIds that have at least one favorited stream. */
function favoritedChatIds(): Set<string> {
  return new Set([...markedIds].map(favoriteKeyToChatId))
}

/** Migrate a marks set in place from legacy (v1, whole-container bare-chatId) to
 * Phase 2 (v2, per-stream). For each legacy bare-chatId keep, ALSO favorite the
 * recordings stream (chatId::rec) so nothing the user previously kept is lost.
 * Drops the truly-legacy per-recording `callId::filename` and `rec:` marks.
 * Idempotent while marks are still in their pre-toggle (legacy) shape; gated by
 * the caller so it isn't re-run after the user starts toggling streams. */
function migrateMarksToStreams(marks: Set<string>): boolean {
  let changed = false
  for (const id of [...marks]) {
    if (id.endsWith(REC_STREAM_SUFFIX)) {
      continue // already a Phase 2 recordings-stream key
    }
    if (id.startsWith("rec:")) {
      // Pre-Phase-1 prefixed recording-container mark -> normalize to both streams.
      const bare = id.slice(4)
      marks.delete(id)
      marks.add(bare)
      marks.add(recStreamKey(bare))
      changed = true
      continue
    }
    if (id.includes("::")) {
      // Legacy per-recording mark (callId::filename) from a much older build -> drop.
      marks.delete(id)
      changed = true
      continue
    }
    // Bare chatId = legacy whole-container keep -> favorite the recordings stream too.
    if (!marks.has(recStreamKey(id))) {
      marks.add(recStreamKey(id))
      changed = true
    }
  }
  return changed
}

/** True iff a preview is a system event that represents REAL meeting/call
 * activity (callRecording / callEnded / callStarted / callTranscript), as
 * opposed to roster/membership churn (members*, *Renamed, *Pinned, etc.).
 *
 * Graph stamps the same `lastMessagePreview` slot for both kinds of system
 * event, but only the call/meeting ones reflect real activity. The eventDetail
 * `@odata.type` (e.g. `#microsoft.graph.callRecordingEventMessageDetail`)
 * carries the discriminator \u2014 we match the substring "call" case-insensitively.
 *
 * Defensive: returns false when `eventDetail`/`@odata.type` is absent, so a
 * chat with no usable discriminator falls through to the next tier of
 * chatActivityDate() (chat.lastUpdatedDateTime, then chat.createdDateTime)
 * \u2014 never crashes, never falsely counts roster churn as real message
 * activity. */
function isCallActivityEvent(preview: TeamsChatItem["lastMessagePreview"]): boolean {
  const odataType = preview?.eventDetail?.["@odata.type"]
  return typeof odataType === "string" && odataType.toLowerCase().includes("call")
}

/** Derive the "last real conversation activity" timestamp (ms) for a chat.
 *
 * Precedence:
 *   1. `lastMessagePreview.createdDateTime` \u2014 but ONLY when the preview is
 *      a real message (`messageType === "message"`) or a call-activity event
 *      (see isCallActivityEvent). This is the phantom-activity filter: Graph
 *      also stamps this slot for roster/membership-churn system events
 *      (members added/removed, renamed, pinned, meeting-policy changes,
 *      app-installed, \u2026), which are NOT real conversation activity and
 *      must not be trusted as the activity date.
 *   2. `chat.lastUpdatedDateTime` \u2014 Graph's own "something happened here"
 *      field (non-optional on TeamsChatItem). Used whenever tier 1 doesn't
 *      apply (no preview, or a preview that isn't a real message/call
 *      event), and parsed defensively: an unparseable/missing value (NaN)
 *      falls through to tier 3 rather than being trusted.
 *   3. `chat.createdDateTime` \u2014 last resort, when the chat was created.
 *      This was the ONLY fallback previously: for a long-lived recurring
 *      meeting chat this can be weeks or months stale, which silently
 *      excludes the chat (and its recordings) from any narrow date-window
 *      filter.
 *
 * Trade-off (deliberate): tier 2 means some roster-churn/phantom-activity
 * chats will now appear inside the active window purely because Graph
 * bumped lastUpdatedDateTime for a non-message event. That's an acceptable
 * cost \u2014 over-inclusion is visible (an extra row the user can ignore)
 * and harmless, whereas under-inclusion (the original bug) silently drops
 * real meeting chats and their recordings with zero signal to the user. */
function chatActivityDate(chat: TeamsChatItem): number {
  const preview = chat.lastMessagePreview
  const isRealMessage = preview?.messageType === "message"
  if ((isRealMessage || isCallActivityEvent(preview)) && preview?.createdDateTime) {
    return new Date(preview.createdDateTime).getTime()
  }
  // NOTE: do NOT fall back to chat.lastUpdatedDateTime here. Verified against live
  // Graph data (2026-08-06): the tenant bumps lastUpdatedDateTime on hundreds of
  // dormant chats whose last real message was 2020-2023 (33 of 100 sampled had a
  // NULL lastMessagePreview; 31 more had preview dates years old). Using it as an
  // activity proxy inflated a 8-chat day into 123 rows of junk. lastMessagePreview
  // is the only field that tracks genuine conversation.
  return new Date(chat.createdDateTime).getTime()
}

// ----- Range helpers -----

const DAY_MS = 24 * 60 * 60 * 1000

/** Format a Date as "yyyy-mm-dd" in local time for date inputs. */
function toLocalDateString(d: Date): string {
  const pad = (n: number) => String(n).padStart(2, "0")
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`
}

/** Midnight (00:00:00.000) of the most recent Monday in local time. */
function startOfThisWeekMonday(): number {
  const now = new Date()
  const dayOfWeek = now.getDay() // 0=Sun, 1=Mon, \u2026 6=Sat
  const daysSinceMonday = (dayOfWeek + 6) % 7
  return new Date(now.getFullYear(), now.getMonth(), now.getDate() - daysSinceMonday).getTime()
}

/** Midnight (00:00:00.000) of a yyyy-mm-dd date in local time. */
function startOfLocalDay(yyyyMmDd: string): number {
  const [y, m, d] = yyyyMmDd.split("-").map(Number)
  return new Date(y, m - 1, d, 0, 0, 0, 0).getTime()
}

/** 23:59:59.999 of a yyyy-mm-dd date in local time. */
function endOfLocalDay(yyyyMmDd: string): number {
  const [y, m, d] = yyyyMmDd.split("-").map(Number)
  return new Date(y, m - 1, d, 23, 59, 59, 999).getTime()
}


/** Most recent chatPrefs.lastSync timestamp across all synced chats, or null. */
function mostRecentChatSync(prefs: Record<string, { lastSync?: string }>): number | null {
  let most: number | null = null
  for (const v of Object.values(prefs)) {
    if (v.lastSync) {
      const t = Date.parse(v.lastSync)
      if (!isNaN(t) && (most === null || t > most)) most = t
    }
  }
  return most
}


/** Map a persisted ChatRange to a concrete [cutoffMs, untilMs] window.
 *  For since-last-download with no prior sync, falls back to last-7d. */
function computeChatWindow(
  range: ChatRange,
  prefs: Record<string, { lastSync?: string }>,
): { cutoffMs: number; untilMs: number } {
  const now = Date.now()
  switch (range.kind) {
    case "this-week":
      return { cutoffMs: startOfThisWeekMonday(), untilMs: now }
    case "last-7d":
      return { cutoffMs: now - 7 * DAY_MS, untilMs: now }
    case "last-30d":
      return { cutoffMs: now - 30 * DAY_MS, untilMs: now }
    case "since-last-download": {
      const t = mostRecentChatSync(prefs)
      return { cutoffMs: t !== null ? t : now - 7 * DAY_MS, untilMs: now }
    }
    case "custom": {
      const cutoffMs = range.customFrom ? startOfLocalDay(range.customFrom) : now - 7 * DAY_MS
      const untilMs = range.customTo ? endOfLocalDay(range.customTo) : now
      return { cutoffMs, untilMs }
    }
  }
}

/** Human-readable label for a ChatRange (used in status messages). */
function chatRangeLabel(range: ChatRange, prefs: Record<string, { lastSync?: string }>): string {
  switch (range.kind) {
    case "this-week": return "this week"
    case "last-7d": return "last 7 days"
    case "last-30d": return "last 30 days"
    case "since-last-download": {
      const t = mostRecentChatSync(prefs)
      if (t === null) return "since last download (none yet \u2014 showing 7 days)"
      return `since last download (${formatDateShort(new Date(t))})`
    }
    case "custom":
      if (range.customFrom && range.customTo) return `${range.customFrom} to ${range.customTo}`
      if (range.customFrom) return `from ${range.customFrom}`
      return "custom range"
  }
}

function setStatus(text: string, kind: "info" | "error" = "info"): void {
  const status = el<HTMLDivElement>("status")
  status.textContent = text
  status.className = kind === "error" ? "error" : ""
}

/** Update the quiet persistent scan-progress indicator (separate from the transient status line). */
function setScanStatus(text: string): void {
  const scanEl = document.getElementById("scan-status")
  if (scanEl) scanEl.textContent = text
}

function userCacheKey(): string {
  const account = msal.getActiveAccount()
  if (!account) return "anon"
  return account.localAccountId || account.homeAccountId || account.username
}

function syncUserPrefsToUI(): void {
  const destinationSel = document.getElementById("destination") as
    | HTMLSelectElement
    | null
  if (destinationSel) destinationSel.value = userPrefs.destination
  const folderEl = document.getElementById("onedrive-folder") as
    | HTMLSpanElement
    | null
  const editBtn = document.getElementById("edit-folder") as
    | HTMLButtonElement
    | null
  if (folderEl) folderEl.hidden = userPrefs.destination !== "onedrive"
  if (editBtn) editBtn.textContent = userPrefs.oneDriveFolder
  // Populate the "\u2197 Open" link to the destination folder in OneDrive on the web.
  void refreshOneDriveFolderLink()

  // Chat range
  const chatRange: ChatRange = userPrefs.chatRange ?? { kind: "last-7d" }
  const chatRangeEl = document.getElementById("chat-range") as HTMLSelectElement | null
  if (chatRangeEl) chatRangeEl.value = chatRange.kind
  // Custom date inputs are render-when-custom (renderCustomRangeField reads the
  // current selection + stored customFrom/To and (re)builds the inputs inline).
  renderCustomRangeField()

  // Chat marked-include toggle (default ON: undefined \u2192 true)
  const markedIncludeBtn = document.getElementById("marked-include") as HTMLButtonElement | null
  if (markedIncludeBtn)
    markedIncludeBtn.classList.toggle("active", userPrefs.markedInclude !== false)

  // Include-messages toggle (default ON)
  const includeMessagesBtn = document.getElementById("include-messages") as HTMLButtonElement | null
  if (includeMessagesBtn)
    includeMessagesBtn.classList.toggle("active", userPrefs.includeMessages !== false)

  // Include-recordings toggle (default ON)
  const includeRecordingsBtn = document.getElementById("include-recordings") as HTMLButtonElement | null
  if (includeRecordingsBtn)
    includeRecordingsBtn.classList.toggle("active", userPrefs.includeRecordings !== false)

  // Hide-downloaded toggle
  const hideBtn = document.getElementById("hide-downloaded") as HTMLButtonElement | null
  if (hideBtn) hideBtn.classList.toggle("active", !!userPrefs.hideDownloaded)

  // Change 3: Grouped/Flat view toggle (default "flat" when unset)
  const viewMode = userPrefs.viewMode === "grouped" ? "grouped" : "flat"
  const viewGroupedBtn = document.getElementById("view-grouped") as HTMLButtonElement | null
  if (viewGroupedBtn) viewGroupedBtn.classList.toggle("active", viewMode === "grouped")
  const viewFlatBtn = document.getElementById("view-flat") as HTMLButtonElement | null
  if (viewFlatBtn) viewFlatBtn.classList.toggle("active", viewMode === "flat")
}

/** Populate the "\u2197 Open" link next to the OneDrive folder path. */
async function refreshOneDriveFolderLink(): Promise<void> {
  const link = document.getElementById("open-folder") as HTMLAnchorElement | null
  if (!link) return
  if (userPrefs.destination !== "onedrive") {
    link.hidden = true
    return
  }
  const webUrl = await getOneDriveFolderWebUrl(msal, userPrefs.oneDriveFolder)
  if (webUrl) {
    link.href = webUrl
    link.hidden = false
  } else {
    link.hidden = true
  }
}

function typeLabel(type: string): string {
  return KNOWN_TYPES.find((t) => t.id === type)?.label ?? type
}

function buildLocalState(): AppState {
  return {
    version: 3,
    updatedAt: new Date().toISOString(),
    updatedBy: deviceIdentifier(),
    marks: [...markedIds].sort(),
    removedMarks: removedMarkedIds.size > 0 ? [...removedMarkedIds].sort() : undefined,
    ignored: ignoredIds.size > 0 ? [...ignoredIds].sort() : undefined,
    chatPrefs: Object.keys(chatPrefs).length > 0 ? chatPrefs : undefined,
    recordingPrefs:
      Object.keys(recordingPrefs).length > 0 ? recordingPrefs : undefined,
    userPrefs,
  }
}

function updateSyncIndicator(): void {
  const badge = document.getElementById("sync-badge")
  if (!badge) return
  let text = ""
  let title = ""
  let cls = "sync-badge"
  switch (syncStatus) {
    case "idle":
      text = "not synced"
      cls += " idle"
      title = "Sign in to sync favorites across devices"
      break
    case "syncing":
      text = "syncing\u2026"
      cls += " syncing"
      title = "Saving state to OneDrive"
      break
    case "synced":
      text = lastSyncedAt
        ? `synced ${formatAge(Date.now() - lastSyncedAt.getTime())}`
        : "synced"
      cls += " synced"
      title = "Favorites are saved to /m365-pull/settings/state.json in your OneDrive"
      break
    case "error":
      text = "sync error"
      cls += " error"
      title = lastSyncError ?? "Failed to sync state \u2014 using local only"
      break
    case "offline":
      text = "offline \u00b7 local only"
      cls += " offline"
      title = "Could not reach OneDrive; favorites stay on this device"
      break
  }
  badge.textContent = text
  badge.className = cls
  badge.title = title
}

// ----- OneDrive sync -----

let saveTimer: number | null = null
let savePromise: Promise<void> | null = null
let initialStateLoad: Promise<void> | null = null
let initializedStateAccount: string | null = null
const SAVE_DEBOUNCE_MS = 1500

function scheduleOneDriveSave(): void {
  if (saveTimer !== null) window.clearTimeout(saveTimer)
  saveTimer = window.setTimeout(() => {
    saveTimer = null
    void flushOneDriveSave()
  }, SAVE_DEBOUNCE_MS)
}

async function flushOneDriveSave(): Promise<void> {
  // Never let a debounce/page-hide save race the first load and overwrite
  // settings at the new shared path with an unmerged browser snapshot.
  if (initialStateLoad) await initialStateLoad
  if (initializedStateAccount !== userCacheKey()) return
  if (savePromise) {
    try {
      await savePromise
    } catch {
      /* fall through */
    }
  }
  syncStatus = "syncing"
  updateSyncIndicator()
  const state = buildLocalState()
  savePromise = saveOneDriveState(msal, state).then(
    () => {
      syncStatus = "synced"
      lastSyncedAt = new Date()
      lastSyncError = null
      updateSyncIndicator()
    },
    (err: Error) => {
      syncStatus = "error"
      lastSyncError = err.message
      console.warn("OneDrive save failed:", err)
      updateSyncIndicator()
    },
  )
  await savePromise
  savePromise = null
}

async function pullAndMergeOneDriveState(): Promise<void> {
  const accountKey = userCacheKey()
  syncStatus = "syncing"
  updateSyncIndicator()
  try {
    const remote = await loadOneDriveState(msal)
    if (accountKey !== userCacheKey()) return
    const local = buildLocalState()
    const merged = mergeStates(local, remote)
    const mergedMarks = new Set(merged.marks)
    // Phase 2 migration for marks arriving from a legacy (v1) remote state: a v1
    // remote holds only whole-container bare-chatId keeps, so promoting each to
    // favorite BOTH streams is safe and one-time (mergeStates already stamps the
    // written-back state as v2, so this path never re-fires once OneDrive is v2).
    if (remote?.version === 1) {
      migrateMarksToStreams(mergedMarks)
      // Persist the migrated marks back through `merged` so the OneDrive writeback
      // below stores v2 with BOTH streams — not the stale pre-migration set (which
      // would silently drop the recordings-stream favorites until the next save).
      merged.marks = [...mergedMarks].sort()
    }
    const marksChanged =
      mergedMarks.size !== markedIds.size ||
      [...mergedMarks].some((id) => !markedIds.has(id))
    markedIds = mergedMarks
    saveMarks(userCacheKey(), markedIds)
    // Tombstones follow the same merge (mergeStates already unioned both
    // sides' removedMarks and subtracted them from `merged.marks` above) --
    // adopt the merged removedMarks locally so a subsequent toggle/merge on
    // this device keeps seeing every removal any device has recorded.
    const mergedRemovedMarks = new Set(merged.removedMarks ?? [])
    const removedMarksChanged =
      mergedRemovedMarks.size !== removedMarkedIds.size ||
      [...mergedRemovedMarks].some((id) => !removedMarkedIds.has(id))
    removedMarkedIds = mergedRemovedMarks
    saveRemovedMarks(userCacheKey(), removedMarkedIds)
    const mergedIgnored = new Set(merged.ignored ?? [])
    const ignoredChanged =
      mergedIgnored.size !== ignoredIds.size ||
      [...mergedIgnored].some((id) => !ignoredIds.has(id))
    ignoredIds = mergedIgnored
    saveIgnored(userCacheKey(), ignoredIds)
    const mergedPrefs = merged.chatPrefs ?? {}
    const prefsChanged =
      JSON.stringify(mergedPrefs) !== JSON.stringify(chatPrefs)
    chatPrefs = mergedPrefs
    saveChatPrefs(userCacheKey(), chatPrefs)
    const mergedRecordingPrefs = merged.recordingPrefs ?? {}
    const recordingPrefsChanged =
      JSON.stringify(mergedRecordingPrefs) !== JSON.stringify(recordingPrefs)
    recordingPrefs = mergedRecordingPrefs
    saveRecordingPrefs(userCacheKey(), recordingPrefs)
    let userPrefsChanged = false
    if (merged.userPrefs) {
      userPrefsChanged =
        JSON.stringify(merged.userPrefs) !== JSON.stringify(userPrefs)
      userPrefs = merged.userPrefs
      saveUserPrefs(userCacheKey(), userPrefs)
      if (userPrefsChanged) syncUserPrefsToUI()
    }
    const changed =
      marksChanged ||
      removedMarksChanged ||
      ignoredChanged ||
      prefsChanged ||
      recordingPrefsChanged ||
      userPrefsChanged
    // The first successful read has now been merged into browser state.
    // Subsequent saves preserve explicit reversals (re-favorite/unhide)
    // rather than unioning the same remote tombstones back on every PUT.
    initializedStateAccount = accountKey
    if (changed) {
      await saveOneDriveState(msal, {
        ...merged,
        updatedAt: new Date().toISOString(),
        updatedBy: deviceIdentifier(),
      })
      rerenderContainerList()
    } else if (!remote) {
      await saveOneDriveState(msal, local)
    }
    syncStatus = "synced"
    lastSyncedAt = new Date()
    lastSyncError = null
  } catch (err) {
    syncStatus = "error"
    lastSyncError = (err as Error).message
    console.warn("OneDrive sync failed:", err)
  } finally {
    updateSyncIndicator()
  }
}

// ----- Filter + sort for containers (pure) -----

function applyContainerFiltersAndSort(chats: TeamsChatItem[]): TeamsChatItem[] {
  const q = filterState.search.trim().toLowerCase()
  let result = chats.filter((c) => {
    const isIgnored = ignoredIds.has(c.id)
    if (filterState.showIgnored) {
      // "Show ignored" mode: show ONLY ignored chats
      if (!isIgnored) return false
    } else {
      // Normal mode: hide ignored chats
      if (isIgnored) return false
    }
    if (!filterState.enabledTypes.has(c.chatType)) return false
    if (filterState.markedOnly && !isChatFavorited(c.id)) return false
    // dzo: item-kind view filters (chat path). A chat contributes a messages
    // artifact and/or recordings; drop it entirely when neither would show given
    // the current Chats/Recordings toggles. Per-row gating (below, in the render
    // builders) hides the individual message vs recording rows.
    {
      const rc = recordingsMap.get(c.id)
      const hasRec = !!rc && rc.recordings.length > 0
      const chatMsgVisible = filterState.showChats && loadIncludeMessages
      const chatRecVisible = filterState.showRecordings && hasRec
      if (!chatMsgVisible && !chatRecVisible) return false
    }
    // Build B: Messages OFF => recordings-only. A chat with no recording has
    // nothing to show in this scope, so filter it out. (Until the recording scan
    // lands, no chat has a recording yet — but §2/§3 aren't revealed until the
    // scan completes, so the user never sees the mid-scan empty list.)
    if (!loadIncludeMessages) {
      const rc = recordingsMap.get(c.id)
      if (!rc || rc.recordings.length === 0) return false
    }
    // hideDownloaded: hide containers where the chat archive has been downloaded
    if (userPrefs.hideDownloaded && chatPrefs[c.id]?.lastSync) return false
    if (q) {
      const name = chatDisplayName(c).toLowerCase()
      if (!name.includes(q)) return false
    }
    return true
  })
  const byRecent = (a: TeamsChatItem, b: TeamsChatItem) =>
    chatActivityDate(b) - chatActivityDate(a)
  const byName = (a: TeamsChatItem, b: TeamsChatItem) =>
    chatDisplayName(a).localeCompare(chatDisplayName(b))
  if (filterState.sortKey === "name") {
    result = [...result].sort(byName)
  } else if (filterState.sortKey === "recent") {
    result = [...result].sort(byRecent)
  } else {
    result = [...result].sort((a, b) => {
      const aM = isChatFavorited(a.id) ? 1 : 0
      const bM = isChatFavorited(b.id) ? 1 : 0
      if (aM !== bM) return bM - aM
      return byRecent(a, b)
    })
  }
  return result
}

/** dzo: message artifact rows are visible when messages were loaded AND the
 * "Chats" view filter is on. (Download scope + selection still follow the load
 * flags, not the view filter.) */
function messageRowsVisible(): boolean {
  return loadIncludeMessages && filterState.showChats
}
/** dzo: recording artifact rows/badges are visible when the "Recordings" view
 * filter is on. */
function recordingRowsVisible(): boolean {
  return filterState.showRecordings
}

function countByType(chats: TeamsChatItem[]): Map<string, number> {
  const counts = new Map<string, number>()
  for (const c of chats) counts.set(c.chatType, (counts.get(c.chatType) || 0) + 1)
  return counts
}

// ----- Render -----

function render(): void {
  const account = msal.getActiveAccount()
  if (!account) {
    app.innerHTML = `
      <div class="signin-card">
        <h1>m365-pull</h1>
        <p>Sign in with your Microsoft account to browse and download your Teams chats and call recordings.</p>
        <button id="signin" class="primary">Sign in with Microsoft</button>
      </div>
    `
    el<HTMLButtonElement>("signin").addEventListener("click", () => {
      void msal.loginRedirect({ scopes: SIGNIN_SCOPES })
    })
    return
  }

  markedIds = loadMarks(userCacheKey())
  removedMarkedIds = loadRemovedMarks(userCacheKey())
  ignoredIds = loadIgnored(userCacheKey())
  // Phase 2 favorites migration (gated, runs once per device): legacy v1 marks
  // are whole-container keeps stored as bare chatIds. Convert each to favorite
  // BOTH streams (keep the bare chatId for messages + add chatId::rec for
  // recordings) so nothing previously kept is lost. The local fav-schema flag
  // prevents re-running after the user starts toggling streams independently
  // (which would otherwise resurrect a deliberately un-favorited stream). Marks
  // arriving later via the OneDrive merge are handled in pullAndMergeOneDriveState
  // (gated on the remote state's own version).
  if (favSchemaVersion(userCacheKey()) < 2) {
    if (migrateMarksToStreams(markedIds)) {
      saveMarks(userCacheKey(), markedIds)
    }
    setFavSchemaVersion(userCacheKey(), 2)
  }
  chatPrefs = loadChatPrefs(userCacheKey())
  recordingPrefs = loadRecordingPrefs(userCacheKey())
  userPrefs = loadUserPrefs(userCacheKey())
  hydrateUIStateFromStorage()

  app.innerHTML = `
    <header>
      <h1>m365-pull</h1>
      <div class="user">
        <span class="user-name">${escapeHtml(account.username)}</span>
        <span id="sync-badge" class="sync-badge idle" title="">not synced</span>
        <button id="open-settings" class="icon-button" title="Settings" aria-label="Settings">\u2699</button>
        <button id="signout">Sign out</button>
      </div>
    </header>
    <div id="settings-modal" class="modal" hidden>
      <div class="modal-backdrop"></div>
      <div class="modal-card" role="dialog" aria-labelledby="settings-title" aria-modal="true">
        <header class="modal-header">
          <h2 id="settings-title">Settings</h2>
          <button id="settings-close" class="icon-button" aria-label="Close">\u2715</button>
        </header>
        <div class="modal-body">
          <label class="form-field">
            <span class="form-label">OneDrive folder path</span>
            <input id="settings-folder" type="text" class="form-input" />
            <span class="form-help">Where downloaded files land in your OneDrive when the "OneDrive folder" destination is selected. Files sync to wherever you have OneDrive mounted (Windows OneDrive client, Mac OneDrive, WSL via OneDrive mapping). Example: <code>/m365-pull/teams-chats</code></span>
          </label>
          <label class="form-field">
            <span class="form-label">Default destination</span>
            <select id="settings-destination" class="form-input">
              <option value="browser">Browser (downloads folder)</option>
              <option value="onedrive">OneDrive folder</option>
            </select>
            <span class="form-help">Where to save downloads by default. You can override this from the main action row.</span>
          </label>
          <label class="form-field">
            <span class="form-label">Channel download</span>
            <select id="settings-channel-mode" class="form-input">
              <option value="single">Single file (default)</option>
              <option value="per-thread">File per thread</option>
            </select>
            <span class="form-help">How channel threads are saved. \u201cSingle file\u201d rolls all threads in the window into one combined file. \u201cFile per thread\u201d saves each thread as its own file (original behavior).</span>
          </label>
          <div class="form-field">
            <span class="form-label">Account</span>
            <span class="form-static">${escapeHtml(account.username)}</span>
            <span class="form-help">Signed-in user. Sign out from the header to switch accounts.</span>
          </div>
          <div class="form-field">
            <span class="form-label">State storage</span>
            <span class="form-static"><code>/m365-pull/settings/state.json</code> in your OneDrive</span>
            <span class="form-help">Favorites, last-download timestamps, and these settings sync through this fixed path, independent of app-registration changes. Uses the same OneDrive read/write permission as archive saves. Old app-folder files are left untouched.</span>
          </div>
        </div>
        <footer class="modal-footer">
          <button id="settings-cancel">Cancel</button>
          <button id="settings-save" class="primary">Save</button>
        </footer>
      </div>
    </div>
    <main>
      <!-- \u00a71 \u2014 LOAD (only section visible before content loads) -->
      <section class="toolbar-section" id="section-load">
        <div class="section-head">Load</div>
        <div class="section-body" id="load-picker">
          <span class="field">
            <span class="label">Show from:</span>
            <select id="chat-range" title="Date range for chat list">
              <option value="this-week">This week</option>
              <option value="last-7d" selected>Last 7 days</option>
              <option value="last-30d">Last 30 days</option>
              <option value="since-last-download">Since last pull</option>
              <option value="custom">Custom range\u2026</option>
            </select>
          </span>
          <span class="field" id="chat-custom-range-field"></span>
          <button class="chip" id="marked-include" title="Always show favorited chats regardless of range">\u2605 Always include favorites</button>
          <span class="field">
            <span class="label">Include:</span>
            <button class="chip active" id="include-messages" title="Include chat message archives">Messages</button>
            <button class="chip active" id="include-recordings" title="Include call recordings/transcripts">Recordings</button>
          </span>
          <button id="loadchats" class="primary">\u2b07 Load my Teams chats</button>
        </div>
        <div class="section-body load-checklist" id="load-checklist" hidden></div>
        <div class="section-body load-receipt" id="load-receipt" hidden></div>
      </section>

      <!-- \u00a72 \u2014 VIEW (revealed after load) -->
      <section class="toolbar-section" id="section-view" hidden>
        <div class="section-head">View</div>
        <div class="section-body">
          <input id="search" type="search" placeholder="Search chats by name\u2026" />
          <div class="chips" id="type-chips">
            ${KNOWN_TYPES.map(
              (t) =>
                `<button class="chip active" data-type="${t.id}">${escapeHtml(t.label)} <span class="chip-count">0</span></button>`,
            ).join("")}
          </div>
          <span class="field">
            <span class="label">Sort by:</span>
            <select id="sortby">
              <option value="marked-first">Favorites first \u00b7 then recent</option>
              <option value="recent">Most recent activity</option>
              <option value="name">Name (A\u2013Z)</option>
            </select>
          </span>
          <!-- hkh: Flat/Grouped toggle moved out to the persistent list bar
               (#list-bar, directly above the results); see below. -->
          <span class="field">
            <span class="label">Show:</span>
            <button class="chip active" id="filter-chats" title="Show chat messages">Chats</button>
            <button class="chip active" id="filter-channels" title="Show channels">Channels</button>
            <button class="chip active" id="filter-recordings" title="Show recordings">Recordings</button>
          </span>
          <button class="chip marked-only" id="markedonly">\u2605 Favorites only</button>
          <button class="chip" id="hide-downloaded">Hide downloaded</button>
          <button class="chip show-ignored" id="showignored" hidden>\u2298 Show hidden</button>
          <!-- Team picker: populated by renderTeamPicker() after teams are enumerated -->
          <div id="team-picker-field" class="field team-picker-field"></div>
        </div>
      </section>

      <!-- \u00a73 \u2014 DOWNLOAD & BULK ACTIONS (revealed with \u00a72) -->
      <section class="toolbar-section" id="section-download" hidden>
        <div class="section-head">Download &amp; bulk actions</div>
        <div class="section-body">
          <span class="field">
            <span class="label">Destination:</span>
            <select id="destination" title="Where to save downloads">
              <option value="browser">Browser (downloads folder)</option>
              <option value="onedrive">OneDrive folder</option>
            </select>
            <span class="onedrive-folder" id="onedrive-folder" hidden>
              <button class="link-button" id="edit-folder" title="Click to change">/m365-pull/teams-chats</button>
              <a class="link-button" id="open-folder" target="_blank" rel="noopener" hidden title="Open this folder in OneDrive on the web">\u2197 Open</a>
            </span>
          </span>
          <span class="field">
            <span class="label">Download history:</span>
            <select id="lookback" title="Download history per chat (messages)">
              <option value="7">Last 7 days</option>
              <option value="30" selected>Last 30 days</option>
              <option value="90">Last 90 days</option>
              <option value="all">All messages</option>
              <option value="since-last-download">Since last pull</option>
            </select>
          </span>
          <label class="field select-all-field">
            <input type="checkbox" id="select-all-global" />
            <span class="label">Select all</span>
          </label>
          <button id="bulk-containers" class="bulk-action" hidden></button>
          <button id="download-selected" class="bulk-action" hidden></button>
          <button class="chip clear-ignored" id="clearignored" hidden>\u2298 Clear hidden</button>
        </div>
      </section>

      <div id="scan-status" class="scan-status"></div>
      <div id="status"></div>
      <!-- hkh: persistent Flat/Grouped control, surfaced directly above the list
           (out of the Settings/VIEW section). Same IDs as before, so wiring and
           persistence are unchanged and there is a single, never-desynced toggle. -->
      <div id="list-bar" class="list-bar" hidden>
        <span class="label">View:</span>
        <span class="view-toggle" role="group" aria-label="View mode">
          <button class="seg" id="view-flat" data-view="flat" title="Flat \u2014 every artifact (messages + each recording) as its own row">Flat</button>
          <button class="seg" id="view-grouped" data-view="grouped" title="Grouped \u2014 chat rows that expand into their artifacts">Grouped</button>
        </span>
      </div>
      <ul id="chats" class="chat-list"></ul>
    </main>
  `

  wireGlobalHandlers(account)
  syncUIControlsFromState()
  updateSyncIndicator()

  initializedStateAccount = null
  initialStateLoad = pullAndMergeOneDriveState().then(() => rerenderContainerList())
}

function wireGlobalHandlers(account: AccountInfo): void {
  // Flush any pending debounced OneDrive save (SAVE_DEBOUNCE_MS = 1500) the
  // moment the tab is going away, so a favorite removal made just before
  // closing/backgrounding the tab still reaches OneDrive instead of being
  // lost to the debounce window. `pagehide` fires on tab close/navigation;
  // `visibilitychange` -> "hidden" also covers backgrounding (mobile, tab
  // switch away) which doesn't always fire pagehide. Registered once here.
  const flushOnHide = (): void => {
    void flushOneDriveSave()
  }
  window.addEventListener("pagehide", flushOnHide)
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden") flushOnHide()
  })

  el<HTMLButtonElement>("signout").addEventListener("click", () => {
    void msal.logoutRedirect({ account })
  })

  // Container load (Reload now lives on the §1 receipt; Refresh button removed).
  el<HTMLButtonElement>("loadchats").addEventListener("click", () => {
    void initialLoadChats()
  })

  // §3 global "Select all" \u2014 select/clear every artifact across all loaded chats.
  el<HTMLInputElement>("select-all-global").addEventListener("change", () => {
    const cb = el<HTMLInputElement>("select-all-global")
    if (cb.checked) {
      for (const c of chatsState.chats) {
        for (const id of getArtifactIds(c.id, recordingsMap.get(c.id))) {
          selectedArtifacts.add(id)
        }
      }
    } else {
      selectedArtifacts.clear()
    }
    rerenderContainerList()
  })

  // Sync favorites button (pulls every favorited stream on click)
  el<HTMLButtonElement>("bulk-containers").addEventListener("click", () => {
    void syncFavorites()
  })

  // Phase 1: Download selected button
  el<HTMLButtonElement>("download-selected").addEventListener("click", () => {
    void downloadSelectedArtifacts()
  })

  // Chat range dropdown \u2014 custom date inputs are RENDERED inline only when
  // "Custom range\u2026" is selected (render-when-custom, not the hidden-attr trick).
  el<HTMLSelectElement>("chat-range").addEventListener("change", () => {
    const kind = el<HTMLSelectElement>("chat-range").value as ChatRange["kind"]
    if (kind === "custom") {
      // Seed defaults if the stored range isn't already custom.
      if (userPrefs.chatRange?.kind !== "custom") {
        userPrefs = { ...userPrefs, chatRange: {
          kind: "custom",
          customFrom: toLocalDateString(new Date(Date.now() - 7 * DAY_MS)),
          customTo: toLocalDateString(new Date()),
        } }
      }
    } else {
      userPrefs = { ...userPrefs, chatRange: { kind } }
    }
    saveUserPrefs(userCacheKey(), userPrefs)
    scheduleOneDriveSave()
    renderCustomRangeField()
    // Do NOT auto-load here. Changing the dropdown (including selecting "custom")
    // only persists the preference and reveals/hides the date inputs. The user
    // must press an explicit Load / Refresh button to trigger a data fetch.
    // (Bug fix: dropdown change was firing a reload before "custom" dates could
    // be set, and before any explicit user intent to reload.)
  })

  // chat-from / chat-to listeners are attached inside renderCustomRangeField,
  // since those inputs only exist in the DOM when "Custom range…" is selected.
  // Render them now if the stored range is already custom.
  renderCustomRangeField()

  // Marked-include toggle \u2014 persisted to OneDrive userPrefs; default ON.
  el<HTMLButtonElement>("marked-include").addEventListener("click", () => {
    const next = userPrefs.markedInclude === false ? true : false
    userPrefs = { ...userPrefs, markedInclude: next }
    el<HTMLButtonElement>("marked-include").classList.toggle("active", next)
    saveUserPrefs(userCacheKey(), userPrefs)
    scheduleOneDriveSave()
    // Reload so the marked-include enrichment runs (or stops running).
    reloadChatsWithCurrentSettings()
  })

  // Include is a LOAD-SCOPE (both-on default). Can't turn both off \u2014 block the
  // last-on chip from turning off (tooltip "Include at least one"). Build A keeps
  // behavior unchanged (both default on); Build B wires the actual scope.
  el<HTMLButtonElement>("include-messages").addEventListener("click", () => {
    const turningOff = userPrefs.includeMessages !== false
    if (turningOff && userPrefs.includeRecordings === false) {
      const btn = el<HTMLButtonElement>("include-messages")
      btn.title = "Include at least one"
      setStatus("Include at least one (Messages or Recordings).", "error")
      return
    }
    const next = userPrefs.includeMessages === false ? true : false
    userPrefs = { ...userPrefs, includeMessages: next }
    el<HTMLButtonElement>("include-messages").classList.toggle("active", next)
    saveUserPrefs(userCacheKey(), userPrefs)
    scheduleOneDriveSave()
  })

  el<HTMLButtonElement>("include-recordings").addEventListener("click", () => {
    const turningOff = userPrefs.includeRecordings !== false
    if (turningOff && userPrefs.includeMessages === false) {
      const btn = el<HTMLButtonElement>("include-recordings")
      btn.title = "Include at least one"
      setStatus("Include at least one (Messages or Recordings).", "error")
      return
    }
    const next = userPrefs.includeRecordings === false ? true : false
    userPrefs = { ...userPrefs, includeRecordings: next }
    el<HTMLButtonElement>("include-recordings").classList.toggle("active", next)
    saveUserPrefs(userCacheKey(), userPrefs)
    scheduleOneDriveSave()
  })

  // Change 3: Grouped/Flat view toggle \u2014 persisted in synced userPrefs.
  const setViewMode = (mode: "grouped" | "flat") => {
    if ((userPrefs.viewMode ?? "flat") === mode) return
    userPrefs = { ...userPrefs, viewMode: mode }
    el<HTMLButtonElement>("view-grouped").classList.toggle("active", mode === "grouped")
    el<HTMLButtonElement>("view-flat").classList.toggle("active", mode === "flat")
    saveUserPrefs(userCacheKey(), userPrefs)
    scheduleOneDriveSave()
    rerenderContainerList()
  }
  el<HTMLButtonElement>("view-grouped").addEventListener("click", () => setViewMode("grouped"))
  el<HTMLButtonElement>("view-flat").addEventListener("click", () => setViewMode("flat"))

  // Chat lookback: persists the download-depth selection only.
  el<HTMLSelectElement>("lookback").addEventListener("change", () => {
    saveUIPrefs()
  })

  // Hide-downloaded toggle
  el<HTMLButtonElement>("hide-downloaded").addEventListener("click", () => {
    const next = !userPrefs.hideDownloaded
    userPrefs = { ...userPrefs, hideDownloaded: next }
    el<HTMLButtonElement>("hide-downloaded").classList.toggle("active", next)
    saveUserPrefs(userCacheKey(), userPrefs)
    scheduleOneDriveSave()
    rerenderContainerList()
  })

  // Container filters
  const search = el<HTMLInputElement>("search")
  let searchTimer: number | null = null
  search.addEventListener("input", () => {
    if (searchTimer) window.clearTimeout(searchTimer)
    searchTimer = window.setTimeout(() => {
      filterState.search = search.value
      rerenderContainerList()
      saveUIPrefs()
    }, 150)
  })
  el<HTMLDivElement>("type-chips")
    .querySelectorAll<HTMLButtonElement>(".chip[data-type]")
    .forEach((chip) => {
      chip.addEventListener("click", () => {
        const t = chip.dataset.type!
        if (filterState.enabledTypes.has(t)) {
          filterState.enabledTypes.delete(t)
          chip.classList.remove("active")
        } else {
          filterState.enabledTypes.add(t)
          chip.classList.add("active")
        }
        rerenderContainerList()
        saveUIPrefs()
      })
    })
  el<HTMLSelectElement>("sortby").addEventListener("change", (e) => {
    filterState.sortKey = (e.target as HTMLSelectElement).value as SortKey
    rerenderContainerList()
    saveUIPrefs()
  })
  el<HTMLButtonElement>("markedonly").addEventListener("click", () => {
    filterState.markedOnly = !filterState.markedOnly
    el<HTMLButtonElement>("markedonly").classList.toggle(
      "active",
      filterState.markedOnly,
    )
    rerenderContainerList()
    saveUIPrefs()
  })

  // dzo: item-kind view filters (Chats / Channels / Recordings, default all ON).
  const wireKindFilter = (id: string, get: () => boolean, set: (v: boolean) => void) => {
    const btn = document.getElementById(id) as HTMLButtonElement | null
    if (!btn) return
    btn.addEventListener("click", () => {
      set(!get())
      btn.classList.toggle("active", get())
      rerenderContainerList()
      saveUIPrefs()
    })
  }
  wireKindFilter("filter-chats", () => filterState.showChats, (v) => (filterState.showChats = v))
  wireKindFilter("filter-channels", () => filterState.showChannels, (v) => (filterState.showChannels = v))
  wireKindFilter("filter-recordings", () => filterState.showRecordings, (v) => (filterState.showRecordings = v))

  // Show ignored toggle
  el<HTMLButtonElement>("showignored").addEventListener("click", () => {
    filterState.showIgnored = !filterState.showIgnored
    el<HTMLButtonElement>("showignored").classList.toggle(
      "active",
      filterState.showIgnored,
    )
    rerenderContainerList()
    saveUIPrefs()
  })

  // Clear all ignored
  el<HTMLButtonElement>("clearignored").addEventListener("click", () => {
    clearAllIgnored()
  })

  // Destination preference
  syncUserPrefsToUI()
  const destinationSel = el<HTMLSelectElement>("destination")
  destinationSel.addEventListener("change", () => {
    userPrefs = {
      ...userPrefs,
      destination: destinationSel.value as Destination,
    }
    saveUserPrefs(userCacheKey(), userPrefs)
    syncUserPrefsToUI()
    scheduleOneDriveSave()
  })
  // Inline folder label opens Settings
  el<HTMLButtonElement>("edit-folder").addEventListener("click", () => {
    openSettingsModal()
  })

  // Settings modal wiring
  el<HTMLButtonElement>("open-settings").addEventListener("click", () => {
    openSettingsModal()
  })
  el<HTMLButtonElement>("settings-close").addEventListener("click", () => {
    closeSettingsModal()
  })
  el<HTMLButtonElement>("settings-cancel").addEventListener("click", () => {
    closeSettingsModal()
  })
  el<HTMLButtonElement>("settings-save").addEventListener("click", () => {
    saveSettingsModal()
  })
  // Click backdrop to close
  el<HTMLDivElement>("settings-modal")
    .querySelector(".modal-backdrop")
    ?.addEventListener("click", () => closeSettingsModal())
  // Esc to close
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      const modal = document.getElementById("settings-modal")
      if (modal && !modal.hidden) closeSettingsModal()
    }
  })

  window.setInterval(updateSyncIndicator, 30_000)
}

/** Read module state and stash it in localStorage so reloads remember
 * the user's dropdown selections and chip filters. */
function saveUIPrefs(): void {
  const lookbackEl = document.getElementById("lookback") as
    | HTMLSelectElement
    | null
  saveUIState(userCacheKey(), {
    lookback: lookbackEl?.value,
    teamPickerCollapsed,
    chatFilter: {
      search: filterState.search,
      enabledTypes: [...filterState.enabledTypes],
      sortKey: filterState.sortKey,
      markedOnly: filterState.markedOnly,
      showIgnored: filterState.showIgnored,
      showChats: filterState.showChats,
      showChannels: filterState.showChannels,
      showRecordings: filterState.showRecordings,
    },
  })
}

/** Restore filter state and dropdown values from localStorage.
 * Runs after the HTML is rendered (handlers wired later read these values). */
function hydrateUIStateFromStorage(): void {
  const saved = loadUIState(userCacheKey())
  if (saved.teamPickerCollapsed !== undefined) teamPickerCollapsed = saved.teamPickerCollapsed
  if (saved.chatFilter) {
    filterState = {
      search: saved.chatFilter.search ?? "",
      enabledTypes: new Set(
        saved.chatFilter.enabledTypes ?? KNOWN_TYPES.map((t) => t.id),
      ),
      sortKey: saved.chatFilter.sortKey ?? "marked-first",
      markedOnly: saved.chatFilter.markedOnly ?? false,
      showIgnored: saved.chatFilter.showIgnored ?? false,
      showChats: saved.chatFilter.showChats ?? true,
      showChannels: saved.chatFilter.showChannels ?? true,
      showRecordings: saved.chatFilter.showRecordings ?? true,
    }
  }
}

/** Push module state into the freshly-rendered DOM controls. Called once
 * after wireGlobalHandlers so handler-attached defaults don't fight us. */
function syncUIControlsFromState(): void {
  const saved = loadUIState(userCacheKey())
  // Chat lookback (download depth only \u2014 list range is synced via syncUserPrefsToUI)
  const lookbackEl = document.getElementById("lookback") as HTMLSelectElement | null
  if (lookbackEl && saved.lookback) lookbackEl.value = saved.lookback
  // Chat filter UI: search, sortby, type chips, markedonly
  const searchEl = document.getElementById("search") as HTMLInputElement | null
  if (searchEl) searchEl.value = filterState.search
  const sortbyEl = document.getElementById("sortby") as HTMLSelectElement | null
  if (sortbyEl) sortbyEl.value = filterState.sortKey
  const markedOnlyChat = document.getElementById("markedonly")
  if (markedOnlyChat) markedOnlyChat.classList.toggle("active", filterState.markedOnly)
  const showIgnoredBtn = document.getElementById("showignored")
  if (showIgnoredBtn) showIgnoredBtn.classList.toggle("active", filterState.showIgnored)
  // dzo: item-kind view filter chips
  const kindFilters: [string, boolean][] = [
    ["filter-chats", filterState.showChats],
    ["filter-channels", filterState.showChannels],
    ["filter-recordings", filterState.showRecordings],
  ]
  for (const [id, on] of kindFilters) {
    const btn = document.getElementById(id)
    if (btn) btn.classList.toggle("active", on)
  }
  document
    .querySelectorAll<HTMLButtonElement>("#type-chips .chip[data-type]")
    .forEach((chip) => {
      const t = chip.dataset.type
      const enabled = t ? filterState.enabledTypes.has(t) : true
      chip.classList.toggle("active", enabled)
    })
}

// ----- Container list rendering -----

function rerenderContainerList(): void {
  const list = el<HTMLUListElement>("chats")
  const filtered = applyContainerFiltersAndSort(chatsState.chats)

  // Build the set of visible channel containers (from selected teams only).
  const selectedTeamSet = new Set(userPrefs.selectedTeamIds ?? [])
  const q = filterState.search.trim().toLowerCase()
  const visibleChannels: ChannelContainer[] = channelsState.containers.filter((c) => {
    // dzo: channel view-filter toggle (channel path).
    if (!filterState.showChannels) return false
    if (selectedTeamSet.size === 0 || !selectedTeamSet.has(c.teamId)) return false
    const isIgnored = ignoredIds.has(c.id)
    if (filterState.showIgnored) return isIgnored
    if (isIgnored) return false
    if (filterState.markedOnly && !isChannelFavorited(c.id)) return false
    // Change #3: exclude channels outside the active window unless favorited or still resolving.
    // Mirrors the "always include favorites" + date-window behavior used for chats.
    if (!isChannelFavorited(c.id) && lastChannelWindow) {
      const actMs = channelActivityMap.get(c.id)
      if (actMs !== undefined) {
        // Resolved: null = no messages / access denied; number = check window bounds.
        if (actMs === null || actMs < lastChannelWindow.fromMs || actMs > lastChannelWindow.toMs) return false
      }
      // undefined = still resolving → keep (prevents flicker on first paint)
    }
    if (q && !("#" + c.channelName + " " + c.teamName).toLowerCase().includes(q)) return false
    return true
  })

  if (chatsState.chats.length === 0 && channelsState.containers.length === 0) {
    list.innerHTML = ""
    renderTeamPicker()
    return
  }
  if (filtered.length === 0 && visibleChannels.length === 0) {
    list.innerHTML = `<li class="empty">No containers match these filters. ${
      filterState.markedOnly
        ? "Favorite a chat\u2019s Messages or Recordings stream (expand a row) to add it here."
        : "Loosen the filters."
    }</li>`
  } else {
    // Render grouped (chat rows that expand) or flat (every artifact its own
    // top-level row). Channels are ONE row in both modes (no top-level explosion).
    const viewMode = userPrefs.viewMode === "grouped" ? "grouped" : "flat"
    // 4qr: hidden-items management panel (only when "Show hidden" is on).
    const hiddenPanel = renderHiddenItemsPanel()
    if (viewMode === "flat") {
      list.innerHTML = hiddenPanel + renderFlatArtifactRows(filtered, visibleChannels)
    } else {
      list.innerHTML = hiddenPanel + buildUnifiedGroupedHtml(filtered, visibleChannels)
    }
    // 4qr: per-item Unhide buttons in the hidden-items panel.
    list.querySelectorAll<HTMLButtonElement>(".unhide-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.unhideId!
        if (btn.dataset.unhideKind === "channel") {
          toggleChannelIgnore(id)
        } else {
          toggleIgnore(id)
        }
      })
    })
    wireChannelListeners(list)
    // Chat container-action (download). :not([data-channel-id]) excludes channel
    // download buttons, which are already wired by wireChannelListeners above.
    list.querySelectorAll<HTMLButtonElement>(".container-action:not([data-channel-id])").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.chatId!
        const name = btn.dataset.chatName!
        void syncContainer(id, name, btn)
      })
    })
    // Change 1: per-artifact direct download (works in BOTH grouped & flat).
    // Reuses the exact primitives downloadSelectedArtifacts calls; the clicked
    // button shows its own progress/disabled state.
    // :not([data-channel-id]) excludes channel thread-download buttons already
    // handled by wireChannelListeners.
    list.querySelectorAll<HTMLButtonElement>(".artifact-download:not([data-channel-id])").forEach((btn) => {
      btn.addEventListener("click", () => {
        if (btn.dataset.artKind === "recording") {
          const recId = btn.dataset.recId!
          void downloadRecordingTranscript(recId, btn)
        } else {
          const chatId = btn.dataset.chatId!
          const chatName = btn.dataset.chatName || "chat"
          void downloadChat(chatId, chatName, btn)
        }
      })
    })
    // --- Phase 2: per-stream favorite toggles (live in the expanded view) ---
    // :not([data-stream="channel"]) excludes channel fav-toggles (already wired).
    list.querySelectorAll<HTMLButtonElement>('.fav-toggle:not([data-stream="channel"])').forEach((btn) => {
      btn.addEventListener("click", () => {
        const chatId = btn.dataset.chatId!
        if (btn.dataset.stream === "header") {
          // Collapsed group header star: whole-group toggle (both streams).
          toggleChatFavorite(chatId)
        } else if (btn.dataset.stream === "recordings") {
          toggleFavoriteRecordings(chatId)
        } else {
          toggleFavoriteMessages(chatId)
        }
      })
    })
    // :not([data-channel-id]) excludes channel ignore-toggles (already wired).
    list.querySelectorAll<HTMLButtonElement>(".ignore-toggle:not([data-channel-id])").forEach((btn) => {
      btn.addEventListener("click", () => {
        toggleIgnore(btn.dataset.chatId!)
      })
    })

    // --- Phase 1: expand/collapse (chat rows only) ---
    // :not(.channel-expand-toggle) excludes channel expand buttons (already wired).
    list.querySelectorAll<HTMLButtonElement>(".expand-toggle:not(.channel-expand-toggle)").forEach((btn) => {
      btn.addEventListener("click", () => {
        const chatId = btn.dataset.chatId!
        const li = btn.closest<HTMLLIElement>("li.chat-row")
        const artifactRowsDiv = li?.querySelector<HTMLDivElement>(".artifact-rows")
        if (!li || !artifactRowsDiv) return
        if (expandedChatIds.has(chatId)) {
          expandedChatIds.delete(chatId)
          artifactRowsDiv.hidden = true
          btn.setAttribute("aria-expanded", "false")
          btn.textContent = "\u25b8"
          btn.title = "Expand artifacts"
          li.classList.remove("expanded")
        } else {
          expandedChatIds.add(chatId)
          artifactRowsDiv.hidden = false
          btn.setAttribute("aria-expanded", "true")
          btn.textContent = "\u25be"
          btn.title = "Collapse artifacts"
          li.classList.add("expanded")
          // aws: lazily resolve the in-window message count on first expand
          // (never eagerly for every chat at render).
          void ensureChatMessageCount(chatId)
        }
      })
    })

    // --- Phase 1: select-all checkboxes (group level, chat rows only) ---
    list.querySelectorAll<HTMLInputElement>(".select-all-check").forEach((cb) => {
      // Channel checkboxes carry data-channel-id instead of data-chat-id; they are
      // wired separately by wireChannelListeners — skip them here.
      if (!cb.dataset.chatId) return
      // Set indeterminate for "some but not all selected" — can't do via HTML attr
      const chatId = cb.dataset.chatId
      const rc = recordingsMap.get(chatId)
      const aids = getArtifactIds(chatId, rc)
      const selCount = aids.filter((id) => selectedArtifacts.has(id)).length
      if (selCount > 0 && selCount < aids.length) cb.indeterminate = true

      cb.addEventListener("change", () => {
        const cid = cb.dataset.chatId!
        const container = recordingsMap.get(cid)
        const artifactIds = getArtifactIds(cid, container)
        if (cb.checked) {
          artifactIds.forEach((id) => selectedArtifacts.add(id))
        } else {
          artifactIds.forEach((id) => selectedArtifacts.delete(id))
        }
        cb.indeterminate = false
        // Sync individual artifact checkboxes
        list.querySelectorAll<HTMLInputElement>(".artifact-check").forEach((artCb) => {
          if (artifactIds.includes(artCb.dataset.artifactId ?? "")) {
            artCb.checked = cb.checked
          }
        })
        updateSelectedButton()
      })
    })

    // --- Phase 1: individual artifact checkboxes ---
    // :not([data-channel-id]) excludes the flat channel checkbox (class artifact-check +
    // channel-select-check, keyed by data-channel-id) which is already wired by
    // wireChannelListeners via .channel-select-check.
    list.querySelectorAll<HTMLInputElement>(".artifact-check:not([data-channel-id])").forEach((cb) => {
      cb.addEventListener("change", () => {
        const artifactId = cb.dataset.artifactId!
        const chatId = cb.closest<HTMLDivElement>(".artifact-row")?.dataset.chatId ?? ""
        if (cb.checked) {
          selectedArtifacts.add(artifactId)
        } else {
          selectedArtifacts.delete(artifactId)
        }
        // Update the group select-all checkbox for this chat
        if (chatId) {
          const rc = recordingsMap.get(chatId)
          const aids = getArtifactIds(chatId, rc)
          const sc = aids.filter((id) => selectedArtifacts.has(id)).length
          list.querySelectorAll<HTMLInputElement>(".select-all-check").forEach((groupCb) => {
            if (groupCb.dataset.chatId === chatId) {
              if (sc === 0) { groupCb.checked = false; groupCb.indeterminate = false }
              else if (sc === aids.length) { groupCb.checked = true; groupCb.indeterminate = false }
              else { groupCb.checked = false; groupCb.indeterminate = true }
            }
          })
        }
        updateSelectedButton()
      })
    })

    // Protected-recording rows carry a \u24d8 trigger that targets the ONE shared
    // popover by id (native Popover API — no per-row wiring). Ensure that
    // shared element exists in <body> whenever any protected row is on screen,
    // so those triggers have a live target. Its dismiss checkbox is wired once,
    // at creation (see ensureSharedProtectedPopover) — not here.
    if (protectedRecordingIds.size > 0) ensureSharedProtectedPopover()
  }
  updateTypeCountChips()
  updateIgnoredControlsVisibility()
  updateContainerSummary(filtered.length)
  updateBulkButtons()
  updateSelectedButton()
  renderTeamPicker()
}

/** Show/Clear-ignored controls render ONLY when there is something ignored.
 * Show-ignored lives in §2 (VIEW); Clear-ignored is an action in §3 (DOWNLOAD). */
function updateIgnoredControlsVisibility(): void {
  const ignored = ignoredIds.size
  const clearBtn = document.getElementById("clearignored") as HTMLButtonElement | null
  if (clearBtn) clearBtn.hidden = ignored === 0
  const showBtn = document.getElementById("showignored") as HTMLButtonElement | null
  if (showBtn) showBtn.hidden = ignored === 0
}

function updateContainerSummary(visible: number): void {
  const total = chatsState.chats.length
  const favorited = favoritedChatIds().size
  const ignored = ignoredIds.size
  const ignoredNote = ignored > 0 ? ` \u00b7 ${ignored} hidden` : ""
  // Recording scan progress lives in #scan-status (Item 4); omit from main status.
  const filtered = visible < total
  if (filtered) {
    setStatus(`Showing ${visible} of ${total} loaded \u00b7 ${favorited} favorited${ignoredNote}`)
  } else {
    setStatus(`${total} chats loaded \u00b7 ${favorited} favorited${ignoredNote}`)
  }
}

/** STEP 0 shared row renderer.
 *
 * Every list row — grouped chat/channel header, flat message/recording/channel
 * row, grouped child row, group sub-header, channel thread/tail row — emits the
 * SAME fixed left-column order through this one helper, so columns line up
 * regardless of which slots a given row actually fills:
 *
 *   [expand-caret][checkbox][favorite][type-icon][title/sub info][right actions]
 *
 * A slot the row doesn't use renders an empty `.ac-slot` spacer so the grid
 * still reserves its column (flat rows reserve an empty caret slot; recording
 * child rows reserve an empty favorite slot). The `.ac-row` CSS grid gives the
 * columns their fixed widths. `info` and `actions` are full HTML strings the
 * caller builds, so existing per-row typography/controls are reused verbatim. */
interface AcRowSlots {
  caret?: string
  checkbox?: string
  favorite?: string
  icon?: string
  info: string
  actions?: string
}

const AC_SLOT_EMPTY = `<span class="ac-slot" aria-hidden="true"></span>`

/** Build the ordered inner cells of a `.ac-row` grid (caret→checkbox→favorite
 * →icon→info→actions). Callers wrap this in the row element (`<li>`/`<div>`
 * carrying `.ac-row`), or, for expandable containers, in `<div class="ac-row">`
 * followed by the expandable `.artifact-rows` block. */
function acRowCells(slots: AcRowSlots): string {
  return (
    `${slots.caret ?? AC_SLOT_EMPTY}` +
    `${slots.checkbox ?? AC_SLOT_EMPTY}` +
    `${slots.favorite ?? AC_SLOT_EMPTY}` +
    `${slots.icon ?? AC_SLOT_EMPTY}` +
    `${slots.info}` +
    `<div class="row-actions">${slots.actions ?? ""}</div>`
  )
}

/** nxq: the download-status label that lives in the right action cluster (just
 * left of the download button), for every row type. `lastSync` is the row's
 * own last-download timestamp (ms) or undefined. Always renders — including an
 * explicit "Not downloaded yet" (previously missing on single recordings). */
function downloadedLabelHtml(lastSync: string | number | undefined): string {
  const downloaded = lastSync !== undefined
  const text = downloaded
    ? `Downloaded ${formatDateShort(new Date(lastSync))}`
    : "Not downloaded yet"
  return `<span class="dl-label${downloaded ? " downloaded" : " not-downloaded"}">${escapeHtml(text)}</span>`
}

/** 4qr: the hide (formerly "ignore") toggle button. Flat/single rows now carry
 * one too (previously only grouped headers did), so any item can be hidden. The
 * `.ignore-toggle` class + data-chat-id / data-channel-id are unchanged, so the
 * existing listeners wire these automatically; only the DISPLAYED wording is
 * "Hide"/"Unhide". */
function hideToggleHtml(kind: "chat" | "channel", id: string, isHidden: boolean): string {
  const dataAttr = kind === "chat" ? `data-chat-id="${escapeHtml(id)}"` : `data-channel-id="${escapeHtml(id)}"`
  const noun = kind === "chat" ? "chat" : "channel"
  return `<button class="ignore-toggle${isHidden ? " ignored" : ""}" ${dataAttr} title="${isHidden ? `Unhide this ${noun}` : `Hide this ${noun}`}" aria-label="${isHidden ? "Unhide" : "Hide"}" aria-pressed="${isHidden ? "true" : "false"}">${isHidden ? "\u2299" : "\u2298"}</button>`
}

// ----- Protected-recording hand-off affordances (unified model) -----
//
// Icon rule (applied everywhere): a click that OPENS A PAGE uses the OPEN icon
// (\u2197, the same glyph the OneDrive-folder "Open" link already uses); a click
// that SHOWS INFO uses the INFO icon (\u24d8). So:
//   \u2197 open-link  \u2192 opens the recording's own SharePoint page (new tab)
//   \u24d8 info button \u2192 opens the ONE shared, generic capture popover (info only)
// The generic popover is created once (ensureSharedProtectedPopover), lives in
// <body>, and is reused by every protected row's \u24d8 and by the auto-open on
// protected failures. It holds NO per-recording "Open recording" link \u2014 those
// live on each row and in the bulk status list.

/** The \u24d8 info trigger. Generic \u2014 always targets the ONE shared popover by id
 * via the native Popover API (no JS wiring needed for open). Shows info only;
 * never opens a page. */
function protectedInfoBtnHtml(): string {
  return `<button type="button" class="protected-info-btn" popovertarget="${PROTECTED_POPOVER_ID}" aria-label="Why is this protected? Show capture options" title="Why is this protected? Show capture options"><span aria-hidden="true">\u24d8</span></button>`
}

/** The \u2197 open-link for ONE recording \u2014 opens that recording's own SharePoint
 * page in a new tab (where the extension is run). Uses the OPEN icon, never the
 * info icon. Plain <a target="_blank" rel="noopener">, so no click wiring is
 * needed. Used both on protected rows and in the bulk status list. */
function protectedOpenLinkHtml(rec: RecordingItem): string {
  const recUrl = escapeHtml(rec.url)
  return `<a class="protected-open-link" href="${recUrl}" target="_blank" rel="noopener" title="Open this recording's page \u2014 capture it there with the extension" aria-label="Open recording \u2014 capture with the browser extension">Open recording <span aria-hidden="true">\u2197</span></a>`
}

/** Create (once) the ONE shared, GENERIC protected-capture popover and return
 * it. Reused by every protected row's \u24d8 trigger (they target it by id via the
 * native Popover API) and by the auto-open on single/bulk protected failures.
 *
 * Uses popover="auto", which the modern-Chromium target (Edge/Chrome) fully
 * supports and which gives three dismissals for free: the explicit \u00d7
 * (popovertarget + popovertargetaction="hide"), click-outside (light dismiss),
 * and Esc \u2014 plus one-open-at-a-time. autofocus on \u00d7 moves focus into the dialog
 * on open. Its content is GENERIC (no per-recording link): the explanation, the
 * "Get the extension" link, and the "don't automatically show" checkbox (wired
 * here, once). */
function ensureSharedProtectedPopover(): HTMLElement {
  const existing = document.getElementById(PROTECTED_POPOVER_ID)
  if (existing) return existing
  const pop = document.createElement("div")
  pop.id = PROTECTED_POPOVER_ID
  pop.setAttribute("popover", "auto")
  pop.setAttribute("role", "dialog")
  pop.setAttribute("aria-label", "Protected recordings \u2014 capture options")
  pop.className = "protected-popover"
  pop.innerHTML = `
    <button type="button" class="protected-popover-close" popovertarget="${PROTECTED_POPOVER_ID}" popovertargetaction="hide" aria-label="Close" title="Close" autofocus><span aria-hidden="true">\u00d7</span></button>
    <p class="protected-popover-text">These recordings are protected by Microsoft's app allow-list, so m365-pull can't download their transcripts. Open the recording's own page and capture it there with the <strong>teams-transcript-md</strong> browser extension. (Capturing protected recordings is out of scope for this app.)</p>
    <div class="protected-popover-links">
      <a href="${escapeHtml(PROTECTED_CAPTURE_EXTENSION_URL)}" target="_blank" rel="noopener">Get the extension <span aria-hidden="true">\u2197</span></a>
    </div>
    <label class="protected-popover-dismiss">
      <input type="checkbox" class="protected-dismiss-check">
      Don\u2019t automatically show this again
    </label>
  `
  document.body.appendChild(pop)
  const cb = pop.querySelector<HTMLInputElement>(".protected-dismiss-check")
  if (cb) {
    cb.checked = isProtectedAutoPopupSuppressed()
    cb.addEventListener("change", () => {
      // Checking it only stops the AUTO popup \u2014 the \u24d8 and the open links keep
      // working. Set the flag, close the popover, and re-render the list.
      if (cb.checked) {
        localStorage.setItem(PROTECTED_NOTE_DISMISSED_KEY, "1")
      } else {
        localStorage.removeItem(PROTECTED_NOTE_DISMISSED_KEY)
      }
      pop.hidePopover()
      rerenderContainerList()
    })
  }
  return pop
}

/** Auto-open the shared generic popover ONCE, unless the user suppressed the
 * automatic popup. Idempotent: never throws if it's already open. Used by the
 * single-item and bulk protected paths. */
function autoOpenSharedProtectedPopover(): void {
  if (isProtectedAutoPopupSuppressed()) return
  const pop = ensureSharedProtectedPopover()
  try {
    if (!pop.matches(":popover-open")) pop.showPopover()
  } catch {
    /* already open, or not connected \u2014 ignore */
  }
}

/** 4qr: the hidden-items management view. When "Show hidden" (showIgnored) is
 * ON, a panel is prepended to the list enumerating every hidden chat/channel
 * with a per-item Unhide button. Reuses the existing showIgnored flag and
 * ignoredIds set; items whose owning chat/channel isn't currently loaded still
 * appear (by id) so they can always be recovered. Returns "" when the flag is
 * off or nothing is hidden. */
function renderHiddenItemsPanel(): string {
  if (!filterState.showIgnored || ignoredIds.size === 0) return ""
  const items: { id: string; name: string; kind: "chat" | "channel" }[] = []
  for (const id of ignoredIds) {
    const chat = chatsState.chats.find((c) => c.id === id)
    if (chat) {
      items.push({ id, name: chatDisplayName(chat), kind: "chat" })
      continue
    }
    const chan = channelsState.containers.find((c) => c.id === id)
    if (chan) {
      items.push({ id, name: "#" + chan.channelName, kind: "channel" })
      continue
    }
    // Hidden but not currently loaded (out of window / different source).
    items.push({ id, name: id, kind: "chat" })
  }
  items.sort((a, b) => a.name.localeCompare(b.name))
  const rows = items
    .map(
      (it) =>
        `<li class="hidden-item"><span class="hidden-item-name">${escapeHtml(it.name)}</span><button class="unhide-btn" data-unhide-id="${escapeHtml(it.id)}" data-unhide-kind="${it.kind}" aria-label="Unhide ${escapeHtml(it.name)}">Unhide</button></li>`,
    )
    .join("")
  return `<li class="hidden-items-panel"><div class="hidden-items-header">Hidden items (${items.length})</div><ul class="hidden-items-list">${rows}</ul></li>`
}

/** aws: bounded page cap for the lazy in-window message count. If the window
 * still has messages beyond this many, the badge renders "N+". Keeps the count
 * cheap — we never page an entire chat just to badge it. */
const CHAT_COUNT_PAGE_CAP = 200

/** aws: the in-window message-count badge for a chat (grouped rows), mirroring
 * the channel thread badge (renderThreadIndicator). Returns "" until the count
 * has actually been requested (first expand) or if the cached entry is stale for
 * the current window — we never trigger a fetch from render. */
function renderMessageIndicator(chatId: string): string {
  const entry = chatMessageCountMap.get(chatId)
  if (!entry || entry.windowStamp !== channelWindowStamp) return ""
  if (entry.status === "loading") {
    return `<span class="msg-indicator pending" aria-label="Message count loading"><span aria-hidden="true">\uD83D\uDCAC \u2026</span></span>`
  }
  if (entry.status === "error") return ""
  const n = entry.count
  const label = entry.truncated ? `${n}+` : String(n)
  return `<span class="msg-indicator" aria-label="${label} message${n !== 1 ? "s" : ""} in range" title="${label} message${n !== 1 ? "s" : ""} in range"><span aria-hidden="true">\uD83D\uDCAC ${escapeHtml(label)}</span></span>`
}

/** aws: fetch and cache a chat's in-window message COUNT (lazy, on first expand).
 * Mirrors ensureChannelPreview: dedupes in-flight/resolved entries, stamps with
 * the current window, discards superseded results, and re-renders on state
 * change. Bounded by CHAT_COUNT_PAGE_CAP so a chat is never fully paginated just
 * to show a badge; hitting the cap renders as "N+". */
async function ensureChatMessageCount(chatId: string): Promise<void> {
  const stamp = channelWindowStamp
  const existing = chatMessageCountMap.get(chatId)
  if (
    existing &&
    existing.windowStamp === stamp &&
    (existing.status === "loading" || existing.status === "resolved")
  ) {
    return
  }
  chatMessageCountMap.set(chatId, {
    status: "loading",
    count: 0,
    truncated: false,
    windowStamp: stamp,
  })
  rerenderContainerList()

  const { fromMs } = getChannelWindow()
  try {
    const msgs = await fetchChatMessages(msal, chatId, {
      since: new Date(fromMs),
      maxMessages: CHAT_COUNT_PAGE_CAP,
    })
    if (channelWindowStamp !== stamp) return // window changed — discard
    chatMessageCountMap.set(chatId, {
      status: "resolved",
      count: msgs.length,
      truncated: msgs.length >= CHAT_COUNT_PAGE_CAP,
      windowStamp: stamp,
    })
  } catch {
    if (channelWindowStamp !== stamp) return // window changed — discard
    chatMessageCountMap.set(chatId, {
      status: "error",
      count: 0,
      truncated: false,
      windowStamp: stamp,
    })
  }
  rerenderContainerList()
}

function renderContainerRow(
  chat: TeamsChatItem,
  recContainer: RecordingContainer | undefined,
): string {
  const name = chatDisplayName(chat)
  const isMarked = isChatFavorited(chat.id)
  const isIgnored = ignoredIds.has(chat.id)
  const lastSync = chatPrefs[chat.id]?.lastSync
  // nxq: download status moved out of the sub-line into a label in the right
  // action cluster (see `actions` below).
  const sub = `${typeLabel(chat.chatType)} \u00b7 last activity ${formatDate(new Date(chatActivityDate(chat)).toISOString())}`

  // Phase 1 recording indicator: only show badge when recordings are confirmed.
  // All other states (pending, none, unknown) = silence ("no-recording = silence" design).
  let recIndicatorHtml = ""
  if (recContainer !== undefined && recContainer.recordings.length > 0 && recordingRowsVisible()) {
    const n = recContainer.recordings.length
    const truncNote = recContainer.truncated ? " (may be incomplete)" : ""
    recIndicatorHtml = `<span class="rec-indicator" aria-label="${n} recording${n !== 1 ? "s" : ""}${truncNote}" title="${n} recording${n !== 1 ? "s" : ""} in range${truncNote}"><span aria-hidden="true">\uD83C\uDF99 ${n}</span></span>`
  }

  // Effective download scope = captured load-time Include \u2229 what this row actually has.
  const wantMessages = loadIncludeMessages
  const hasRecordings = recContainer !== undefined && recContainer.recordings.length > 0
  const wantRecordings = loadIncludeRecordings && hasRecordings
  // kkc: group download button is now the same icon-only \u2b07 as the per-row
  // download buttons (emoji/text labels stripped); the aria-label still carries
  // the full scope, and the disabled/"nothing to download" state is preserved.
  const downloadBtnInner = `<span aria-hidden="true">\u2b07</span>`
  let downloadBtnDisabled = ""
  let downloadBtnTitle = ""
  let downloadBtnAriaLabel: string
  if (wantMessages && wantRecordings) {
    downloadBtnAriaLabel = "Download messages and recordings"
  } else if (wantMessages) {
    downloadBtnAriaLabel = "Download messages"
  } else if (wantRecordings) {
    downloadBtnAriaLabel = "Download recordings"
  } else {
    downloadBtnDisabled = " disabled"
    downloadBtnTitle = ` title="Nothing to download for current Include settings"`
    downloadBtnAriaLabel = "Download \u2014 nothing to download for current Include settings"
  }

  // Phase 1 expand/select-all state
  const isExpanded = expandedChatIds.has(chat.id)
  const artifactIds = getArtifactIds(chat.id, recContainer)
  const selectedCount = artifactIds.filter((id) => selectedArtifacts.has(id)).length
  const allSelected = selectedCount > 0 && selectedCount === artifactIds.length
  // indeterminate state (someSelected) must be set via JS after render \u2014 not expressible in HTML

  const caret = `<button class="expand-toggle" data-chat-id="${escapeHtml(chat.id)}" aria-expanded="${isExpanded ? "true" : "false"}" title="${isExpanded ? "Collapse artifacts" : "Expand artifacts"}">${isExpanded ? "\u25be" : "\u25b8"}</button>`
  const checkbox = `<input type="checkbox" class="select-all-check" data-chat-id="${escapeHtml(chat.id)}"${allSelected ? " checked" : ""} title="Select all artifacts in this chat" aria-label="Select all artifacts for ${escapeHtml(name)}">`
  // 81x: the collapsed chat header star is now a real toggle (was a read-only
  // .fav-state span). A chat has two streams; the header star is a WHOLE-GROUP
  // toggle (data-stream="header", routed to toggleChatFavorite) so its click
  // semantics stay unambiguous even when both streams are already favorited
  // (the common post-migration case): if the chat is favorited at all, the
  // click un-favorites BOTH streams; otherwise it favorites both. It still
  // DISPLAYS filled whenever EITHER stream is favorited (isMarked), so the
  // collapsed row honestly signals "this chat is favorited" \u2014 expand and use
  // the per-stream stars there to favorite/un-favorite just one stream.
  const favorite = `<button class="fav-toggle fav-header-toggle${isMarked ? " favorited" : ""}" data-stream="header" data-chat-id="${escapeHtml(chat.id)}" title="${isMarked ? "Favorited \u2014 click to un-favorite both streams (expand to change just one)" : "Favorite this chat (both streams)"}" aria-label="${isMarked ? "Favorited" : "Not favorited"}" aria-pressed="${isMarked ? "true" : "false"}">${isMarked ? "\u2605" : "\u2606"}</button>`
  const info = `<div class="chat-info">
          <div class="chat-name">${escapeHtml(name)}</div>
          <div class="chat-sub">${escapeHtml(sub)}</div>
        </div>`
  const actions =
    `${renderMessageIndicator(chat.id)}` +
    `${recIndicatorHtml}` +
    `<button class="ignore-toggle${isIgnored ? " ignored" : ""}" data-chat-id="${escapeHtml(chat.id)}" title="${isIgnored ? "Unhide this chat" : "Hide this chat"}" aria-label="${isIgnored ? "Unhide" : "Hide"}" aria-pressed="${isIgnored ? "true" : "false"}">${isIgnored ? "\u2299" : "\u2298"}</button>` +
    `${downloadedLabelHtml(lastSync)}` +
    `<button class="container-action artifact-download"${downloadBtnDisabled} data-chat-id="${escapeHtml(chat.id)}" data-chat-name="${escapeHtml(name)}" aria-label="${downloadBtnAriaLabel}"${downloadBtnTitle}>${downloadBtnInner}</button>`
  return `
    <li class="chat-row${isMarked ? " marked" : ""}${isIgnored ? " ignored" : ""}${isExpanded ? " expanded" : ""}">
      <div class="ac-row">${acRowCells({ caret, checkbox, favorite, info, actions })}</div>
      <div class="artifact-rows"${isExpanded ? "" : " hidden"}>
        ${renderArtifactRows(chat, recContainer)}
      </div>
    </li>
  `
}

/** Shared markup for the Messages artifact row.
 *
 * context "grouped" -> a <div> inside a chat's expanded .artifact-rows; the row
 *   label is just "Messages" (the chat name is on the parent chat row).
 * context "flat" -> a top-level <li> in the flat list; the chat name becomes the
 *   primary label so the row is identifiable on its own.
 *
 * Carries: the per-artifact Select checkbox, the messages-stream Favorite ★, and
 * the new per-artifact Download button (Change 1). */
function messagesArtifactRowHtml(
  chat: TeamsChatItem,
  context: "grouped" | "flat",
): string {
  const chatId = chat.id
  const chatName = chatDisplayName(chat)
  const flat = context === "flat"
  const msgArtId = `msg:${chatId}`
  const msgSelected = selectedArtifacts.has(msgArtId)
  const msgFav = isMessagesFavorited(chatId)
  const lastSync = chatPrefs[chatId]?.lastSync
  // nxq: download status moved out of the sub-line into a label in the right
  // action cluster (see `actions` below).
  const lastActivity = formatDate(new Date(chatActivityDate(chat)).toISOString())
  const nameRaw = flat ? chatName : "Messages"
  const subRaw = flat ? `Messages \u00b7 ${lastActivity}` : `${lastActivity}`
  const tag = flat ? "li" : "div"
  const flatClass = flat ? " artifact-flat" : ""
  const ctxSuffix = flat ? ` for ${chatName}` : ""
  const checkbox = `<input type="checkbox" class="artifact-check" data-artifact-id="${escapeHtml(msgArtId)}"${msgSelected ? " checked" : ""} aria-label="Select Messages artifact${escapeHtml(ctxSuffix)}">`
  const favorite = `<button class="fav-toggle${msgFav ? " favorited" : ""}" data-stream="messages" data-chat-id="${escapeHtml(chatId)}" title="${msgFav ? "Un-favorite the Messages stream" : "Favorite the Messages stream \u2014 synced on every Sync"}" aria-label="${msgFav ? "Un-favorite Messages stream" : "Favorite Messages stream"}" aria-pressed="${msgFav ? "true" : "false"}">${msgFav ? "\u2605" : "\u2606"}</button>`
  const icon = `<span class="artifact-type-icon" aria-hidden="true">\uD83D\uDCAC</span>`
  const info = `<div class="artifact-info">
        <div class="artifact-name">${escapeHtml(nameRaw)}</div>
        <div class="artifact-sub">${escapeHtml(subRaw)}</div>
      </div>`
  // 4qr: flat/single rows now carry a hide toggle (grouped children don't — the
  // container header already has one).
  const hideBtn = flat ? hideToggleHtml("chat", chatId, ignoredIds.has(chatId)) : ""
  const actions = `${hideBtn}${downloadedLabelHtml(lastSync)}<button class="artifact-download" data-art-kind="messages" data-chat-id="${escapeHtml(chatId)}" data-chat-name="${escapeHtml(chatName)}" title="Download messages now" aria-label="Download messages${escapeHtml(ctxSuffix)}"><span aria-hidden="true">\u2b07</span></button>`
  return `
    <${tag} class="artifact-row${flatClass} ac-row" data-artifact-id="${escapeHtml(msgArtId)}" data-chat-id="${escapeHtml(chatId)}">${acRowCells({ checkbox, favorite, icon, info, actions })}</${tag}>
  `
}

/** Shared markup for a single Recording artifact row.
 *
 * context "grouped" -> a <div> indented under the recordings group header (which
 *   carries the shared recordings-stream ★); the row itself shows no ★.
 * context "flat" -> a top-level <li>; since there's no group header, EACH row
 *   carries the shared recordings-stream ★ (toggling any toggles the one
 *   chatId::rec favorite), and the chat name leads the label.
 *
 * Carries: the per-artifact Select checkbox and the new per-artifact Download
 * button (Change 1). Recordings are never individually favoritable. */
function recordingArtifactRowHtml(
  chat: TeamsChatItem,
  rec: RecordingItem,
  context: "grouped" | "flat",
): string {
  const chatId = chat.id
  const chatName = chatDisplayName(chat)
  const flat = context === "flat"
  const recArtId = `rec:${rec.id}`
  const recSelected = selectedArtifacts.has(recArtId)
  const dateLabel = formatDate(rec.eventCreatedDateTime)
  const duration = formatIsoDuration(rec.durationIso)
  const attendees = rec.participants
    .filter((p) => p.kind === "user")
    .map((p) => p.displayName)
    .filter(Boolean)
    .join(", ")
  const recLastSync = recordingPrefs[rec.id]?.lastSync
  // nxq: download status moved out of the sub-line into a label in the right
  // action cluster (see `actions` below) \u2014 this also adds the previously
  // missing "Not downloaded yet" state for single recordings.
  const baseSub = [duration, attendees].filter(Boolean).join(" \u00b7 ")
  const tag = flat ? "li" : "div"
  const flatClass = flat ? " artifact-flat" : ""
  const recFav = isRecordingsFavorited(chatId)
  // 84b: the recordings-stream favorite star lives on the recording rows in BOTH
  // views now (the "Recordings (N)" group sub-header is a plain count label, no
  // star). Toggling any recording row's star toggles the one shared recordings
  // stream (all rows re-render in sync).
  const favBtn = `<button class="fav-toggle${recFav ? " favorited" : ""}" data-stream="recordings" data-chat-id="${escapeHtml(chatId)}" title="${recFav ? "Un-favorite the Recordings stream" : "Favorite the Recordings stream \u2014 grabs all recordings on every Sync"}" aria-label="${recFav ? "Un-favorite Recordings stream" : "Favorite Recordings stream"}" aria-pressed="${recFav ? "true" : "false"}">${recFav ? "\u2605" : "\u2606"}</button>`
  const nameRaw = flat ? chatName : `Recording \u2014 ${dateLabel}`
  const subRaw = flat
    ? `Recording ${dateLabel}${baseSub ? " \u00b7 " + baseSub : ""}`
    : `${baseSub}`
  const checkbox = `<input type="checkbox" class="artifact-check" data-artifact-id="${escapeHtml(recArtId)}"${recSelected ? " checked" : ""} aria-label="Select Recording artifact${flat ? escapeHtml(` for ${chatName}`) : ""}">`
  const icon = `<span class="artifact-type-icon" aria-hidden="true">\uD83C\uDF99</span>`
  const info = `<div class="artifact-info">
        <div class="artifact-name">${escapeHtml(nameRaw)}</div>
        <div class="artifact-sub">${escapeHtml(subRaw)}</div>
      </div>`
  // 4qr: flat/single recording rows carry a hide toggle (hides the owning chat).
  const hideBtn = flat ? hideToggleHtml("chat", chatId, ignoredIds.has(chatId)) : ""
  // Protected recording (SharePoint whitelist-gated mp4): hand off to the
  // browser extension instead of the normal download button. Always shows BOTH
  // affordances regardless of the auto-popup flag: the \u2197 OPEN-icon link (opens
  // this recording's own page) and the \u24d8 INFO button (opens the ONE shared
  // generic capture popover). The flag only controls the AUTOMATIC popover.
  const isProtected = protectedRecordingIds.has(rec.id)
  const actions = isProtected
    ? `${hideBtn}<span class="dl-label protected">Protected \u2014 capture with extension</span>${protectedOpenLinkHtml(rec)}${protectedInfoBtnHtml()}`
    : `${hideBtn}${downloadedLabelHtml(recLastSync)}<button class="artifact-download" data-art-kind="recording" data-rec-id="${escapeHtml(rec.id)}" title="Download this recording now" aria-label="Download recording from ${escapeHtml(dateLabel)}"><span aria-hidden="true">\u2b07</span></button>`
  // kkc + 84b: every recording row (grouped and flat) fills the favorite column
  // with the shared recordings-stream \u2605, so the checkbox\u2192type-icon gap matches
  // message/chat rows and the column still aligns.
  return `
    <${tag} class="artifact-row${flatClass} ac-row" data-artifact-id="${escapeHtml(recArtId)}" data-chat-id="${escapeHtml(chatId)}">${acRowCells({ checkbox, favorite: favBtn, icon, info, actions })}</${tag}>
  `
}

/** Render the expanded artifact rows (Messages + per-recording) for a chat in
 * GROUPED mode. Called by renderContainerRow. */
function renderArtifactRows(
  chat: TeamsChatItem,
  recContainer: RecordingContainer | undefined,
): string {
  // Build B: Messages OFF => recordings-only; suppress the Messages artifact row.
  let html = messageRowsVisible() ? messagesArtifactRowHtml(chat, "grouped") : ""

  if (recContainer && recContainer.recordings.length > 0) {
    const n = recContainer.recordings.length
    const chatId = chat.id
    // 84b: the "Recordings (N)" sub-header is a plain count LABEL now — the stray
    // greyed \u2606 (which looked non-favoritable on a section header) is gone. The
    // recordings-stream favorite \u2605 lives on the recording rows themselves (see
    // recordingArtifactRowHtml), where it reads as an interactive control and
    // still toggles the one shared recordings stream.
    html += `
      <div class="artifact-group-header ac-row" data-chat-id="${escapeHtml(chatId)}">${acRowCells({ info: `<span class="artifact-group-label">Recordings (${n})</span>` })}</div>
    `
    for (const rec of recContainer.recordings) {
      html += recordingArtifactRowHtml(chat, rec, "grouped")
    }
  }

  return html
}

/** Recording containers whose owning chat is NOT among the currently rendered
 * `chats` \u2014 i.e. chatActivityDate() placed the chat outside the active
 * window (or it was otherwise filtered out) even though the recordings
 * scanner's own, looser fromMs-only filter (teams-call-recordings.ts) still
 * picked up its recordings as in-window. Rather than silently dropping these
 * recordings at render (the original bug), they're surfaced as "orphans" \u2014
 * a fail-loud safety net. Excludes empty containers (nothing to render). */
function getOrphanRecordingContainers(chats: TeamsChatItem[]): RecordingContainer[] {
  // dzo: orphan recordings are recordings; hide them when the Recordings view
  // filter is off.
  if (!recordingRowsVisible()) return []
  const chatIds = new Set(chats.map((c) => c.id))
  return [...recordingsMap.values()].filter(
    (c) => !chatIds.has(c.chatId) && c.recordings.length > 0,
  )
}

/** Build a minimal TeamsChatItem stand-in for an orphan recording container
 * (see getOrphanRecordingContainers) so it can be rendered through the exact
 * same row builders (chatDisplayName / recordingArtifactRowHtml) real chats
 * use \u2014 no bespoke markup or naming logic. Members are derived from the
 * container's own recording participants, so chatDisplayName() resolves a
 * sensible name (chat topic, "with <person>" for 1:1s, etc.) purely from data
 * the recordings scanner already collected \u2014 it never crashes or renders
 * blank even when topic/participants are missing (chatDisplayName degrades to
 * "(unnamed chat)"/"(meeting chat)" on its own). */
function orphanChatStub(container: RecordingContainer): TeamsChatItem {
  const firstRec = container.recordings[0]
  const members = (firstRec?.participants ?? [])
    .filter((p) => p.kind === "user")
    .map((p) => ({ displayName: p.displayName }))
  const fallbackDate = firstRec?.eventCreatedDateTime ?? new Date(0).toISOString()
  return {
    id: container.chatId,
    topic: container.chatTopic,
    chatType: container.chatType,
    createdDateTime: fallbackDate,
    lastUpdatedDateTime: fallbackDate,
    webUrl: "",
    members,
  }
}

/** Build the grouped-mode unified HTML: chat rows + channel rows, sorted by the
 * current filterState.sortKey.  Each chat produces one <li> row; each channel
 * produces one <li> row (no top-level thread explosion). Orphan recordings
 * (see getOrphanRecordingContainers) each contribute their own flat-style
 * artifact row \u2014 there's no real chat row to nest them under \u2014 and
 * participate in the exact same sort as everything else. */
function buildUnifiedGroupedHtml(
  chats: TeamsChatItem[],
  channels: ChannelContainer[],
): string {
  type Entry = { activityMs: number; favored: boolean; name: string; html: string }
  const entries: Entry[] = []

  for (const chat of chats) {
    entries.push({
      activityMs: chatActivityDate(chat),
      favored: isChatFavorited(chat.id),
      name: chatDisplayName(chat),
      html: renderContainerRow(chat, recordingsMap.get(chat.id)),
    })
  }

  // Orphan recordings (chat excluded by the window filter, recording itself
  // real) \u2014 one entry per recording so each sorts to its own chronological
  // position rather than clustering at the end.
  for (const container of getOrphanRecordingContainers(chats)) {
    const stub = orphanChatStub(container)
    const name = chatDisplayName(stub)
    for (const rec of container.recordings) {
      entries.push({
        activityMs: new Date(rec.eventCreatedDateTime).getTime(),
        favored: isRecordingsFavorited(container.chatId),
        name,
        html: recordingArtifactRowHtml(stub, rec, "flat"),
      })
    }
  }

  const viewMode = userPrefs.viewMode === "grouped" ? "grouped" : "flat"
  for (const channel of channels) {
    const activityMs = channelActivityMap.get(channel.id) ?? 0
    entries.push({
      activityMs,
      favored: isChannelFavorited(channel.id),
      name: "#" + channel.channelName,
      html: renderChannelRowHtml(channel, channelPreviewMap.get(channel.id), viewMode),
    })
  }

  if (filterState.sortKey === "name") {
    entries.sort((a, b) => a.name.localeCompare(b.name))
  } else if (filterState.sortKey === "recent") {
    entries.sort((a, b) => b.activityMs - a.activityMs)
  } else {
    // marked-first: favorites float up, then recent-desc
    entries.sort((a, b) => {
      if (a.favored !== b.favored) return a.favored ? -1 : 1
      return b.activityMs - a.activityMs
    })
  }

  return entries.map((e) => e.html).join("")
}

/** Render the FLAT view: every artifact as its own top-level <li> row, each
 * carrying its chat's name for identifiability. Reuses the same row helpers as
 * grouped mode so Select / Download / Favorite behave identically.
 * Channel containers contribute ONE row each (not exploded into threads).
 *
 * When sort is "recent" (by date) we perform a GLOBAL sort across all artifacts
 * so that individual recordings from a recurring meeting interleave
 * chronologically with artifacts from other containers, rather than clustering
 * back-to-back under their shared container. For name / marked-first sorts the
 * chats array is already correctly ordered at the container level, so we emit
 * artifacts in container order (which is the natural expected grouping for
 * those sort keys). */
function renderFlatArtifactRows(chats: TeamsChatItem[], channels: ChannelContainer[]): string {
  if (filterState.sortKey === "recent") {
    // Build every artifact with its own per-artifact sort timestamp, then sort
    // globally so e.g. 4 recordings of "Weekly Standup" from different weeks
    // interleave with other items that happened between those weeks.
    const items: { ms: number; html: string }[] = []
    for (const chat of chats) {
      if (messageRowsVisible()) {
        items.push({
          ms: chatActivityDate(chat),
          html: messagesArtifactRowHtml(chat, "flat"),
        })
      }
      const rc = recordingsMap.get(chat.id)
      if (rc && rc.recordings.length > 0 && recordingRowsVisible()) {
        for (const rec of rc.recordings) {
          items.push({
            ms: new Date(rec.eventCreatedDateTime).getTime(),
            html: recordingArtifactRowHtml(chat, rec, "flat"),
          })
        }
      }
    }
    // Orphan recordings (chat excluded by the window filter, recording itself
    // real) \u2014 sort into the global timeline by their own event date.
    for (const container of getOrphanRecordingContainers(chats)) {
      const stub = orphanChatStub(container)
      for (const rec of container.recordings) {
        items.push({
          ms: new Date(rec.eventCreatedDateTime).getTime(),
          html: recordingArtifactRowHtml(stub, rec, "flat"),
        })
      }
    }
    // Channels: one row each, sorted by their resolved last-activity timestamp.
    for (const channel of channels) {
      items.push({
        ms: channelActivityMap.get(channel.id) ?? 0,
        html: renderChannelRowHtml(channel, channelPreviewMap.get(channel.id), "flat"),
      })
    }
    items.sort((a, b) => b.ms - a.ms)
    return items.map((i) => i.html).join("")
  }
  if (filterState.sortKey === "marked-first") {
    // Build a flat per-artifact list where each artifact carries its own sort
    // keys: primary = whether THIS artifact's specific stream is favorited
    // (per-stream, not whole-chat), secondary = date descending (same
    // per-artifact timestamps as the "recent" branch above).
    const items: { fav: boolean; ms: number; html: string }[] = []
    for (const chat of chats) {
      if (messageRowsVisible()) {
        items.push({
          fav: isMessagesFavorited(chat.id),     // messages-stream key = bare chatId
          ms: chatActivityDate(chat),
          html: messagesArtifactRowHtml(chat, "flat"),
        })
      }
      const rc = recordingsMap.get(chat.id)
      if (rc && rc.recordings.length > 0 && recordingRowsVisible()) {
        for (const rec of rc.recordings) {
          items.push({
            fav: isRecordingsFavorited(chat.id), // recordings-stream key (per recStreamKey)
            ms: new Date(rec.eventCreatedDateTime).getTime(),
            html: recordingArtifactRowHtml(chat, rec, "flat"),
          })
        }
      }
    }
    // Orphan recordings (chat excluded by the window filter, recording itself
    // real) \u2014 same per-stream favorite key and per-artifact date as above.
    for (const container of getOrphanRecordingContainers(chats)) {
      const stub = orphanChatStub(container)
      for (const rec of container.recordings) {
        items.push({
          fav: isRecordingsFavorited(container.chatId),
          ms: new Date(rec.eventCreatedDateTime).getTime(),
          html: recordingArtifactRowHtml(stub, rec, "flat"),
        })
      }
    }
    for (const channel of channels) {
      items.push({
        fav: isChannelFavorited(channel.id),
        ms: channelActivityMap.get(channel.id) ?? 0,
        html: renderChannelRowHtml(channel, channelPreviewMap.get(channel.id), "flat"),
      })
    }
    // Two-key sort: favorited artifacts first (true before false), then date desc.
    items.sort((a, b) => {
      if (a.fav !== b.fav) return a.fav ? -1 : 1
      return b.ms - a.ms
    })
    return items.map((i) => i.html).join("")
  }
  // name sort: collect chat blocks (artifacts cluster by container) + channel
  // rows and sort the lot alphabetically by primary name.
  const blocks: { name: string; html: string }[] = []
  for (const chat of chats) {
    const chatHtmls: string[] = []
    if (messageRowsVisible()) chatHtmls.push(messagesArtifactRowHtml(chat, "flat"))
    const rc = recordingsMap.get(chat.id)
    if (rc && rc.recordings.length > 0 && recordingRowsVisible()) {
      for (const rec of rc.recordings) {
        chatHtmls.push(recordingArtifactRowHtml(chat, rec, "flat"))
      }
    }
    if (chatHtmls.length > 0) {
      blocks.push({ name: chatDisplayName(chat), html: chatHtmls.join("") })
    }
  }
  // Orphan recordings (chat excluded by the window filter, recording itself
  // real) \u2014 one block per orphaned chat, sorted alphabetically like everything else.
  for (const container of getOrphanRecordingContainers(chats)) {
    const stub = orphanChatStub(container)
    const chatHtmls = container.recordings.map((rec) =>
      recordingArtifactRowHtml(stub, rec, "flat"),
    )
    blocks.push({ name: chatDisplayName(stub), html: chatHtmls.join("") })
  }
  for (const channel of channels) {
    blocks.push({
      name: "#" + channel.channelName,
      html: renderChannelRowHtml(channel, channelPreviewMap.get(channel.id), "flat"),
    })
  }
  blocks.sort((a, b) => a.name.localeCompare(b.name))
  return blocks.map((b) => b.html).join("")
}

/** Favoriting any stream clears the chat's ignored state (Favorite and Ignore
 * are mutually exclusive — you can't ignore something you're favoriting). */
function clearIgnoreOnFavorite(chatId: string): void {
  if (ignoredIds.has(chatId)) {
    ignoredIds.delete(chatId)
    saveIgnored(userCacheKey(), ignoredIds)
  }
}

/** Toggle the Favorite state of a chat's MESSAGES stream (key = bare chatId).
 * Removals are tombstoned (added to removedMarkedIds) and adds clear the
 * tombstone, so an OneDrive merge never resurrects an explicit un-favorite
 * against a stale device's copy of markedIds \u2014 see mergeStates. */
function toggleFavoriteMessages(chatId: string): void {
  if (markedIds.has(chatId)) {
    markedIds.delete(chatId)
    removedMarkedIds.add(chatId)
  } else {
    markedIds.add(chatId)
    removedMarkedIds.delete(chatId)
    clearIgnoreOnFavorite(chatId)
  }
  saveMarks(userCacheKey(), markedIds)
  saveRemovedMarks(userCacheKey(), removedMarkedIds)
  rerenderContainerList()
  updateBulkButtons()
  scheduleOneDriveSave()
}

/** Toggle the Favorite state of a chat's RECORDINGS stream (key = chatId::rec).
 * Tombstoned on removal / un-tombstoned on add, same as toggleFavoriteMessages. */
function toggleFavoriteRecordings(chatId: string): void {
  const key = recStreamKey(chatId)
  if (markedIds.has(key)) {
    markedIds.delete(key)
    removedMarkedIds.add(key)
  } else {
    markedIds.add(key)
    removedMarkedIds.delete(key)
    clearIgnoreOnFavorite(chatId)
  }
  saveMarks(userCacheKey(), markedIds)
  saveRemovedMarks(userCacheKey(), removedMarkedIds)
  rerenderContainerList()
  updateBulkButtons()
  scheduleOneDriveSave()
}

/** Toggle the Favorite state of a chat's ENTIRE group \u2014 BOTH streams at once
 * (messages = bare chatId, recordings = chatId::rec). Used by the collapsed
 * group header star, which DISPLAYS filled whenever EITHER stream is
 * favorited (isChatFavorited) but needs unambiguous click semantics: if the
 * chat is currently favorited (on either stream), the click removes BOTH
 * streams; otherwise it adds both. Without this, clicking the header star
 * when both streams were already favorited (the common case after the v1\u2192v2
 * migration) only cleared messages via toggleFavoriteMessages \u2014
 * isChatFavorited() stayed true (recordings still favorited) and nothing
 * visibly changed. */
function toggleChatFavorite(chatId: string): void {
  const recKey = recStreamKey(chatId)
  if (isChatFavorited(chatId)) {
    markedIds.delete(chatId)
    markedIds.delete(recKey)
    removedMarkedIds.add(chatId)
    removedMarkedIds.add(recKey)
  } else {
    markedIds.add(chatId)
    markedIds.add(recKey)
    removedMarkedIds.delete(chatId)
    removedMarkedIds.delete(recKey)
    clearIgnoreOnFavorite(chatId)
  }
  saveMarks(userCacheKey(), markedIds)
  saveRemovedMarks(userCacheKey(), removedMarkedIds)
  rerenderContainerList()
  updateBulkButtons()
  scheduleOneDriveSave()
}

/** Toggle the Favorite state of a channel stream (key = channelId::chan).
 * Favoriting clears the channel's ignored state. Also triggers a lazy preview
 * fetch so the 📬 count resolves immediately for a newly-favorited channel.
 * Tombstoned on removal / un-tombstoned on add, same as the chat toggles. */
function toggleChannelFavorite(channelId: string): void {
  const key = chanStreamKey(channelId)
  if (markedIds.has(key)) {
    markedIds.delete(key)
    removedMarkedIds.add(key)
  } else {
    markedIds.add(key)
    removedMarkedIds.delete(key)
    // Favoriting clears ignore (mutually exclusive)
    if (ignoredIds.has(channelId)) {
      ignoredIds.delete(channelId)
      saveIgnored(userCacheKey(), ignoredIds)
    }
    // Eagerly fetch preview so the count resolves on favorite (spec requirement)
    void ensureChannelPreview(channelId)
  }
  saveMarks(userCacheKey(), markedIds)
  saveRemovedMarks(userCacheKey(), removedMarkedIds)
  renderChannelSection()
  updateBulkButtons()
  scheduleOneDriveSave()
}

/** Toggle the ignored state for a channel. Ignoring clears any channel favorite. */
function toggleChannelIgnore(channelId: string): void {
  const wasIgnored = ignoredIds.has(channelId)
  if (wasIgnored) {
    ignoredIds.delete(channelId)
  } else {
    ignoredIds.add(channelId)
    const key = chanStreamKey(channelId)
    if (markedIds.has(key)) {
      markedIds.delete(key)
      saveMarks(userCacheKey(), markedIds)
    }
  }
  saveIgnored(userCacheKey(), ignoredIds)
  renderChannelSection()
  scheduleOneDriveSave()
}

// Timer for the transient undo affordance shown after ignoring a container.
let undoIgnoreTimer: number | null = null
let undoIgnoreId: string | null = null

/** Toggle the ignored state for a container. Ignoring clears BOTH favorite
 * streams (Favorite and Ignore are mutually exclusive: Favorited / Inbox / Ignored). */
function toggleIgnore(id: string): void {
  const wasIgnored = ignoredIds.has(id)
  if (wasIgnored) {
    ignoredIds.delete(id)
  } else {
    ignoredIds.add(id)
    // Clear any favorite on either stream of this chat.
    const recKey = recStreamKey(id)
    if (markedIds.has(id) || markedIds.has(recKey)) {
      markedIds.delete(id)
      markedIds.delete(recKey)
      saveMarks(userCacheKey(), markedIds)
    }
  }
  saveIgnored(userCacheKey(), ignoredIds)
  rerenderContainerList()
  scheduleOneDriveSave()

  if (!wasIgnored) {
    if (undoIgnoreTimer !== null) window.clearTimeout(undoIgnoreTimer)
    undoIgnoreId = id
    const chatItem = chatsState.chats.find((c) => c.id === id)
    const label = chatItem ? `"${escapeHtml(chatDisplayName(chatItem))}"` : "Container"
    const statusEl = document.getElementById("status")
    if (statusEl) {
      statusEl.innerHTML = `${label} hidden. <button class="link-button" id="undo-ignore">Undo</button>`
      const undoBtn = document.getElementById("undo-ignore")
      if (undoBtn) {
        undoBtn.addEventListener("click", () => {
          if (undoIgnoreId) {
            ignoredIds.delete(undoIgnoreId)
            undoIgnoreId = null
            if (undoIgnoreTimer !== null) {
              window.clearTimeout(undoIgnoreTimer)
              undoIgnoreTimer = null
            }
            saveIgnored(userCacheKey(), ignoredIds)
            rerenderContainerList()
            scheduleOneDriveSave()
            setStatus("")
          }
        })
      }
    }
    undoIgnoreTimer = window.setTimeout(() => {
      undoIgnoreTimer = null
      undoIgnoreId = null
      setStatus("")
    }, 5000)
  }
}

/** Remove ALL ignored ids at once. */
function clearAllIgnored(): void {
  if (ignoredIds.size === 0) return
  const count = ignoredIds.size
  if (undoIgnoreTimer !== null) {
    window.clearTimeout(undoIgnoreTimer)
    undoIgnoreTimer = null
  }
  undoIgnoreId = null
  ignoredIds = new Set()
  saveIgnored(userCacheKey(), ignoredIds)
  rerenderContainerList()
  scheduleOneDriveSave()
  setStatus(`Cleared ${count} hidden item${count === 1 ? "" : "s"}.`)
}

function updateTypeCountChips(): void {
  const counts = countByType(chatsState.chats)
  el<HTMLDivElement>("type-chips")
    .querySelectorAll<HTMLButtonElement>(".chip[data-type]")
    .forEach((chip) => {
      const t = chip.dataset.type!
      const n = counts.get(t) ?? 0
      const span = chip.querySelector<HTMLSpanElement>(".chip-count")
      if (span) span.textContent = String(n)
    })
}

// ----- §1 progressive disclosure: picker / checklist / receipt -----

/** §1 shows the LOAD picker (the date/include/Load controls). */
function showLoadPicker(): void {
  const picker = document.getElementById("load-picker")
  const checklist = document.getElementById("load-checklist")
  const receipt = document.getElementById("load-receipt")
  if (picker) picker.hidden = false
  if (checklist) checklist.hidden = true
  if (receipt) receipt.hidden = true
}

/** §1 shows the step-by-step loading CHECKLIST. */
function showLoadChecklistView(): void {
  const picker = document.getElementById("load-picker")
  const checklist = document.getElementById("load-checklist")
  const receipt = document.getElementById("load-receipt")
  if (picker) picker.hidden = true
  if (checklist) checklist.hidden = false
  if (receipt) receipt.hidden = true
}

/** Reveal §2 VIEW and §3 DOWNLOAD (progressive disclosure: hidden until chats have
 * loaded). Called as soon as the chat list has content (from initialLoadChats,
 * BEFORE the background recordings/channels scans run) and again from
 * showLoadReceipt/finalizeLoad once the load fully settles -- the second call is
 * an idempotent no-op that just keeps this the single source of truth. */
function revealPostLoadSections(): void {
  const view = document.getElementById("section-view")
  const dl = document.getElementById("section-download")
  if (view) view.hidden = false
  if (dl) dl.hidden = false
  // hkh: reveal the persistent list bar (Flat/Grouped toggle) with the results.
  const bar = document.getElementById("list-bar")
  if (bar) bar.hidden = false
}

/** §1 collapses to a one-line RECEIPT, and §2/§3 are revealed. */
function showLoadReceipt(): void {
  const picker = document.getElementById("load-picker")
  const checklist = document.getElementById("load-checklist")
  const receipt = document.getElementById("load-receipt")
  if (picker) picker.hidden = true
  if (checklist) checklist.hidden = true
  if (receipt) receipt.hidden = false
  renderLoadReceipt()
  revealPostLoadSections()
}

/** Render the receipt line: ✓ N chats · <range> · ★ favorites included [Change] [⟳ Reload]. */
function renderLoadReceipt(): void {
  const host = document.getElementById("load-receipt")
  if (!host) return
  const n = chatsState.chats.length
  const rangeStr = chatRangeLabel(userPrefs.chatRange ?? { kind: "last-7d" }, chatPrefs)
  const favNote = userPrefs.markedInclude !== false ? " \u00b7 \u2605 favorites included" : ""
  host.innerHTML = `
    <span class="receipt-text">\u2713 ${n} chat${n === 1 ? "" : "s"} \u00b7 ${escapeHtml(rangeStr)}${favNote}</span>
    <button class="link-button" id="load-change">Change</button>
    <button class="link-button" id="load-reload">\u27f3 Reload</button>
  `
  host.querySelector<HTMLButtonElement>("#load-change")
    ?.addEventListener("click", () => showLoadPicker())
  host.querySelector<HTMLButtonElement>("#load-reload")
    ?.addEventListener("click", () => void refreshChats())
}

// ----- §1 loading checklist (real phase completion, not a timed bar) -----

function initLoadSteps(): void {
  loadSteps = [
    { id: "signin", label: "Signed in", state: "done" },
    { id: "chats", label: "Finding chats", state: "pending" },
    { id: "channels", label: "Listing channels", state: "pending" },
  ]
  // Build B: with Recordings OFF the scan is skipped entirely, so omit its
  // checklist step (any stray updateLoadStep("recordings", ...) safely no-ops).
  if (loadIncludeRecordings) {
    loadSteps.push({ id: "recordings", label: "Scanning recordings", state: "pending" })
  }
  loadSteps.push({ id: "done", label: "Done", state: "pending" })
  renderLoadChecklist()
}

function updateLoadStep(id: LoadStep["id"], patch: Partial<LoadStep>): void {
  const step = loadSteps.find((s) => s.id === id)
  if (!step) return
  Object.assign(step, patch)
  renderLoadChecklist()
}

function renderLoadChecklist(): void {
  const host = document.getElementById("load-checklist")
  if (!host) return
  host.innerHTML = loadSteps
    .map((s) => {
      const icon =
        s.state === "done" ? "\u2713"
        : s.state === "running" ? "\u27f3"
        : s.state === "error" ? "\u2715"
        : "\u00b7"
      const text = s.state === "error" ? (s.error ?? "Failed") : (s.detail ?? s.label)
      const retry =
        s.state === "error"
          ? ` <button class="link-button load-retry" data-step="${s.id}">Retry</button>`
          : ""
      return `<div class="load-step state-${s.state}"><span class="load-ico" aria-hidden="true">${icon}</span><span class="load-text">${escapeHtml(text)}</span>${retry}</div>`
    })
    .join("")
  host.querySelectorAll<HTMLButtonElement>(".load-retry").forEach((btn) => {
    btn.addEventListener("click", () => retryLoadStep(btn.dataset.step as LoadStep["id"]))
  })
}

function retryLoadStep(step: LoadStep["id"]): void {
  if (step === "chats") {
    void initialLoadChats()
  } else if (step === "recordings" && lastRecordingWindow) {
    updateLoadStep("recordings", { state: "running", detail: "Scanning recordings\u2026", error: undefined })
    void backgroundLoadRecordings(lastRecordingWindow.fromMs, lastRecordingWindow.toMs)
  }
}

/** Mark the load complete: stamp hasLoadedOnce, collapse §1 to receipt, reveal §2/§3. */
function finalizeLoad(): void {
  hasLoadedOnce = true
  updateLoadStep("done", { state: "done", detail: "Done" })
  showLoadReceipt()
}

/** Reload the chat list with current settings, but only once a load has happened
 * (replaces the old `!refreshchats.hidden` gate). Used by range/favorite-include changes. */
function reloadChatsWithCurrentSettings(): void {
  if (!hasLoadedOnce) return
  clearCachedChats(userCacheKey())
  chatsState = { chats: [] }
  recordingsState = { containers: [], chatsScanned: 0, truncated: false }
  recordingsMap = new Map()
  channelsState = { containers: [] }
  channelPreviewMap = new Map()
  chatMessageCountMap = new Map() // aws: chat message counts are window-scoped too
  channelActivityMap.clear()
  availableTeams = [] // force team re-enumeration on next load
  channelWindowStamp++
  el<HTMLUListElement>("chats").innerHTML = ""
  void initialLoadChats()
}

/** Render the custom-range From/To inputs inline ONLY when "Custom range…" is the
 * selected chat-range (render-when-custom; empties the field otherwise). */
function renderCustomRangeField(): void {
  const field = document.getElementById("chat-custom-range-field") as HTMLSpanElement | null
  if (!field) return
  const rangeSel = document.getElementById("chat-range") as HTMLSelectElement | null
  const kind = rangeSel?.value ?? userPrefs.chatRange?.kind ?? "last-7d"
  if (kind !== "custom") {
    field.innerHTML = ""
    return
  }
  const range = userPrefs.chatRange
  const today = toLocalDateString(new Date())
  const from =
    (range?.kind === "custom" && range.customFrom) ||
    toLocalDateString(new Date(Date.now() - 7 * DAY_MS))
  const to =
    (range?.kind === "custom" && range.customTo) || today
  field.innerHTML = `
    <span class="label">From</span>
    <input type="date" id="chat-from" title="From (inclusive)" value="${from}" max="${today}" />
    <span class="label">to</span>
    <input type="date" id="chat-to" title="To (inclusive)" value="${to}" max="${today}" />
  `
  field.querySelector<HTMLInputElement>("#chat-from")?.addEventListener("change", applyCustomChatRange)
  field.querySelector<HTMLInputElement>("#chat-to")?.addEventListener("change", applyCustomChatRange)
}

/** Persist a custom From/To selection without auto-reloading.
 * The user must press Load / Refresh to actually fetch data with the new range.
 * Values are clamped to today so future dates can't slip through even if the
 * browser's max attribute is bypassed. */
function applyCustomChatRange(): void {
  const fromEl = document.getElementById("chat-from") as HTMLInputElement | null
  const toEl = document.getElementById("chat-to") as HTMLInputElement | null
  const today = toLocalDateString(new Date())
  const clampToToday = (v: string | undefined) =>
    v && v > today ? today : v
  userPrefs = { ...userPrefs, chatRange: {
    kind: "custom",
    customFrom: clampToToday(fromEl?.value || undefined),
    customTo: clampToToday(toEl?.value || undefined),
  } }
  saveUserPrefs(userCacheKey(), userPrefs)
  scheduleOneDriveSave()
  // No auto-reload — the user explicitly presses Load / Refresh.
}

// ----- Chats loading -----

async function initialLoadChats(): Promise<void> {
  const userKey = userCacheKey()
  // Build B: CAPTURE the §1 Include scope at load time. This is the single entry
  // point for first-Load AND every Reload (refreshChats / reloadChatsWithCurrentSettings
  // both funnel here), so capturing here covers all cases. Render/filter/action
  // logic reads these captured values, not the live chips.
  loadIncludeMessages = userPrefs.includeMessages !== false // default ON
  loadIncludeRecordings = userPrefs.includeRecordings !== false // default ON
  // Selection is per-load + scope-dependent; clear it so no stale (now-out-of-scope)
  // artifact IDs linger across a reload.
  selectedArtifacts.clear()

  // §1 switches to the step-by-step loading checklist for the duration of the load.
  // (initLoadSteps reads loadIncludeRecordings, so it must run AFTER the capture.)
  initLoadSteps()
  showLoadChecklistView()
  updateLoadStep("chats", { state: "running", detail: "Finding chats\u2026" })

  const cached = loadCachedChats(userKey)
  if (cached && cached.chats.length > 0) {
    chatsState = { chats: cached.chats }
    rerenderContainerList()
    setStatus(
      `Showing ${cached.chats.length} cached chats from ${formatAge(ageMs(cached))}. Refreshing\u2026`,
    )
  } else {
    setStatus("Loading chats\u2026")
    el<HTMLUListElement>("chats").innerHTML = ""
  }
  const loadBtn = el<HTMLButtonElement>("loadchats")
  loadBtn.disabled = true

  const range: ChatRange = userPrefs.chatRange ?? { kind: "last-7d" }
  const { cutoffMs, untilMs } = computeChatWindow(range, chatPrefs)
  const rangeStr = chatRangeLabel(range, chatPrefs)

  const kept: TeamsChatItem[] = []
  let cursor: string | null = null
  // Graph returns ~25 chats per page for this query (despite $top=50), so this cap is
  // ~1500 chats. It is a runaway backstop only -- normal termination is cursor
  // exhaustion. Hitting it is reported loudly (see hardCapNote below).
  const PAGE_HARD_CAP = 60

  try {
    let pageCount = 0
    do {
      const page = await listChatsPage(msal, cursor)
      cursor = page.nextCursor
      pageCount++

      const inWindow = page.chats.filter((c) => {
        const t = chatActivityDate(c)
        return t >= cutoffMs && t <= untilMs
      })

      // STOP CONDITION \u2014 must key off Graph's ACTUAL SORT KEY, not the filter field.
      // `/me/chats` is sorted by `lastUpdatedDateTime` DESC, but `chatActivityDate()`
      // (used for the in-window filter above) reads `lastMessagePreview.createdDateTime`.
      // These are DIFFERENT FIELDS and they diverge badly in this tenant:
      //   - call-recording events don't bump `lastUpdatedDateTime`, so a chat's real
      //     activity can be newer than its sort key (verified skew: ~3.5h)
      //   - the tenant also bumps `lastUpdatedDateTime` on hundreds of dormant chats
      //     (missing or years-old preview), flooding the TOP of the sort order with
      //     phantom-bumped dead chats
      // Using chatActivityDate() as the stop signal made a page of phantom-bumped dormant
      // chats look "all below cutoff" and tripped the early-break before real meeting
      // chats further down the (correctly sorted) list were ever fetched. Because pages
      // arrive sorted by lastUpdatedDateTime descending, once a page's OLDEST
      // lastUpdatedDateTime is older than the window start (minus skew margin), no later
      // page can contain a chat with a newer lastUpdatedDateTime \u2014 that's the only
      // safe place to stop. Do NOT "optimize" this back to chatActivityDate().
      // There is deliberately NO early-stop heuristic here. Two facts, both measured
      // against live Graph data (2026-08-06), rule one out entirely:
      //
      //   1. `/me/chats` is NOT sorted by lastUpdatedDateTime descending. Observed:
      //      page 1 reached back to 2026-05-05 while page 2 opened at 2026-08-07.
      //      Because ordering gives no monotonic guarantee, the content of the current
      //      page tells you NOTHING about what later pages contain.
      //   2. Some chats carry lastUpdatedDateTime = "0001-01-01T00:00:00" (the .NET
      //      null-date sentinel). It parses to a valid, hugely-negative timestamp, so
      //      an isNaN() guard does not catch it, and a single such chat poisons any
      //      Math.min() over the page.
      //
      // A prior version stopped after 2 consecutive "all below cutoff" pages and
      // silently dropped real meeting chats that lived on page 6+. Paginate until the
      // cursor is exhausted; PAGE_HARD_CAP is the only backstop, and hitting it is
      // reported loudly below. Do NOT reintroduce a page-content-based early stop.
      if (inWindow.length > 0) {
        kept.push(...inWindow)
      }

      setStatus(`Loading recent containers\u2026 (${kept.length} in window so far)`)
    } while (cursor !== null && pageCount < PAGE_HARD_CAP)

    // If the loop exited with a cursor still pending, PAGE_HARD_CAP (not the natural
    // date boundary above) is what stopped pagination \u2014 the result may be truncated.
    // Fail loudly: surface this in the status line rather than silently returning a
    // short list (matches the existing truncation-note style used elsewhere, e.g. the
    // "(window may be incomplete)" note on channel/recording saves).
    const hitPageHardCap = cursor !== null
    const hardCapNote = hitPageHardCap
      ? ` \u26a0\ufe0f Hit ${PAGE_HARD_CAP}-page pagination cap \u2014 results may be truncated.`
      : ""

    // Marked-include enrichment: fetch any marked chats that fell outside the
    // window so they always appear, regardless of timestamp staleness.
    const markedIncludeOn = userPrefs.markedInclude !== false // default ON
    if (markedIncludeOn && markedIds.size > 0) {
      const keptIds = new Set(kept.map((c) => c.id))
      // Favorites are per-stream keys; collapse to distinct owning chatIds before
      // resolving any that fell outside the window (a chatId::rec recordings-stream
      // favorite must still pull its chat into view).
      const missingMarked = [...favoritedChatIds()].filter((id) => !keptIds.has(id))
      if (missingMarked.length > 0) {
        setStatus(`Fetching ${missingMarked.length} favorited container(s) outside window\u2026`)
        for (const id of missingMarked) {
          try {
            const chat = await fetchChatById(msal, id)
            if (chat) kept.push(chat)
          } catch (err) {
            console.warn(
              "[m365-pull] Skipping favorited container (fetch failed):",
              id,
              (err as Error).message,
            )
          }
        }
      }
    }

    kept.sort((a, b) => chatActivityDate(b) - chatActivityDate(a))

    chatsState = { chats: kept }
    rerenderContainerList()
    saveCachedChats(userKey, kept)
    updateLoadStep("chats", {
      state: "done",
      detail: `Found ${kept.length} chat${kept.length === 1 ? "" : "s"} \u00b7 \u2605 ${favoritedChatIds().size} favorites${hardCapNote}`,
    })
    setStatus(`${kept.length} chats (${rangeStr}).${hardCapNote}`)
  } catch (err) {
    if (kept.length > 0) {
      chatsState = { chats: kept }
      rerenderContainerList()
      saveCachedChats(userKey, kept)
      updateLoadStep("chats", {
        state: "done",
        detail: `Found ${kept.length} chats (partial) \u00b7 \u2605 ${favoritedChatIds().size} favorites`,
      })
    } else {
      // Hard failure with nothing loaded \u2014 surface the error + Retry on the chats
      // line and STOP (don't reveal §2/§3 or collapse to a receipt).
      updateLoadStep("chats", { state: "error", error: (err as Error).message })
    }
    setStatus(
      `Load failed: ${(err as Error).message}${
        cached
          ? " \u2014 showing cached."
          : kept.length > 0
            ? ` \u2014 showing ${kept.length} partially loaded chats.`
            : ""
      }`,
      "error",
    )
  } finally {
    loadBtn.disabled = false
  }

  // If nothing loaded, stay in the checklist (chats step shows error + Retry).
  if (chatsState.chats.length === 0) {
    updateLoadStep("recordings", { state: "pending", detail: undefined })
    return
  }

  // hkh/dzo/4qr: reveal the persistent list-bar (Flat/Grouped), the VIEW filters
  // (Chats/Channels/Recordings, search, sort, Show hidden) and the DOWNLOAD
  // section as soon as there's a chat list to show them next to -- do NOT wait
  // for the (potentially long-running) background recordings scan below.
  // finalizeLoad() still runs later (immediately for the recordings-off branch,
  // or once the scan settles) to collapse the load picker into its one-line
  // receipt; calling revealPostLoadSections() again there is a harmless no-op.
  // Previously this reveal happened ONLY inside finalizeLoad(), so the whole
  // list/filter bar stayed hidden for the entire recordings scan -- a visual
  // smoke mid-scan correctly found no Flat/Grouped toggle, no Channels filter,
  // and no reachable hidden-items control, because their shared container was
  // still hidden the whole time.
  revealPostLoadSections()

  // Compute the background-scan window once — shared by channels and recordings.
  const range2 = userPrefs.chatRange ?? { kind: "last-7d" }
  const { cutoffMs: bgFromMs, untilMs: bgToMs } = computeChatWindow(range2, chatPrefs)

  // Build B: Recordings OFF => SKIP the recording scan entirely (real fetch savings).
  // The recordings checklist step was omitted in initLoadSteps, so just finalize the
  // load directly (backgroundLoadRecordings would normally call finalizeLoad).
  if (!loadIncludeRecordings) {
    rerenderContainerList() // messages-only list (no recording artifacts)
    void backgroundLoadChannels(bgFromMs, bgToMs)
    finalizeLoad()
    return
  }

  // After chats load, start background channels and recordings scans in parallel.
  // Channels run in parallel with recordings; neither gates the other.
  // finalizeLoad() is called by backgroundLoadRecordings as before.
  void backgroundLoadChannels(bgFromMs, bgToMs)
  void backgroundLoadRecordings(bgFromMs, bgToMs)
}

async function refreshChats(): Promise<void> {
  selectedArtifacts.clear() // ephemeral — artifact IDs may change after reload
  clearCachedChats(userCacheKey())
  chatsState = { chats: [] }
  el<HTMLUListElement>("chats").innerHTML = ""
  // Reset recordings + channels state; initialLoadChats will re-kick the scans.
  recordingsState = { containers: [], chatsScanned: 0, truncated: false }
  recordingsMap = new Map()
  channelsState = { containers: [] }
  channelPreviewMap = new Map()
  chatMessageCountMap = new Map() // aws: chat message counts are window-scoped too
  channelWindowStamp++
  await initialLoadChats()
}

// ----- Background recordings scan -----

/** Scan recordings using the unified chat window. Runs in the background after
 * chats load; does NOT block the container list. Renders rows with a pending
 * indicator while scanning, then updates counts when the scan lands. */
async function backgroundLoadRecordings(fromMs: number, toMs: number): Promise<void> {
  lastRecordingWindow = { fromMs, toMs }
  recordingsMap = new Map()
  rerenderContainerList()
  updateLoadStep("recordings", { state: "running", detail: "Scanning recordings\u2026", error: undefined })
  try {
    const result = await listRecordings(msal, {
      fromMs,
      toMs,
      onProgress: (note) => {
        setScanStatus(`\uD83C\uDF99 ${note}`)
        // Surface real scan progress (e.g. "38/142") on the checklist line.
        updateLoadStep("recordings", { state: "running", detail: `Scanning recordings\u2026 ${note}` })
      },
    })
    recordingsState.containers = result.containers
    recordingsState.chatsScanned = result.chatsScanned
    recordingsState.truncated = result.truncated
    recordingsMap = new Map(result.containers.map((c) => [c.chatId, c]))
    const recTotal = result.containers.reduce((s, c) => s + c.recordings.length, 0)
    const withRecs = result.containers.filter((c) => c.recordings.length > 0).length
    const rangeStr = chatRangeLabel(userPrefs.chatRange ?? { kind: "last-7d" }, chatPrefs)
    updateLoadStep("recordings", {
      state: "done",
      detail: `Scanned recordings \u00b7 ${recTotal} found across ${withRecs} chat${withRecs === 1 ? "" : "s"}`,
    })
    // Fail-loud signal (see getOrphanRecordingContainers): recordings whose
    // owning chat fell outside the rendered window still get rendered as
    // orphan rows, but that state is otherwise invisible \u2014 note it here.
    const orphanContainers = getOrphanRecordingContainers(applyContainerFiltersAndSort(chatsState.chats))
    const orphanRecCount = orphanContainers.reduce((s, c) => s + c.recordings.length, 0)
    const orphanNote =
      orphanRecCount > 0
        ? ` \u00b7 ${orphanRecCount} recording(s) from chats outside the window`
        : ""
    setStatus(
      `${chatsState.chats.length} chats (${rangeStr}) \u00b7 ${recTotal} recording(s) across ${withRecs} chat(s)${result.truncated ? " \u00b7 (chat list truncated \u2014 narrow window)" : ""}${orphanNote}.`,
    )
  } catch (err) {
    console.warn("[m365-pull] Recordings scan failed:", err)
    // Per-step error + Retry on the recordings line only; chats are still loaded,
    // so we still finalize (reveal §2/§3 + receipt) in the finally below.
    updateLoadStep("recordings", { state: "error", error: `Recordings scan failed: ${(err as Error).message}` })
    setStatus(`Recordings scan failed: ${(err as Error).message}`, "error")
  } finally {
    rerenderContainerList()
    setScanStatus("") // clear progress; row indicators show per-row state
    finalizeLoad()
  }
}

// ----- Background channels load -----

/** Load channels in three phases:
 *
 * 1. Enumerate all joined teams (cheap single call).  Populates availableTeams
 *    and renders the team picker.  Skipped if teams were already enumerated in
 *    this session.
 *
 * 2. Fetch channels for SELECTED teams only (bounded by the picker).  Empty
 *    selection → skip entirely, show hint.
 *
 * 3. Resolve per-channel last-activity in a ~4-way concurrency pool so the
 *    sub-lines and interleaved sort order fill in progressively.
 *
 * Does NOT call finalizeLoad() so it can run in parallel with
 * backgroundLoadRecordings. */
async function backgroundLoadChannels(fromMs: number, toMs: number): Promise<void> {
  // Lock in the window and bump stamps so stale preview + activity results are discarded.
  lastChannelWindow = { fromMs, toMs }
  channelWindowStamp++
  channelActivityStamp = channelWindowStamp
  channelPreviewMap = new Map()
  chatMessageCountMap = new Map() // aws: chat message counts are window-scoped too
  channelActivityMap.clear()
  const stamp = channelWindowStamp

  // ── Phase 1: Enumerate all joined teams (skip if already done) ─────────────
  if (availableTeams.length === 0) {
    updateLoadStep("channels", { state: "running", detail: "Listing teams\u2026", error: undefined })
    try {
      availableTeams = await listTeams(msal)
    } catch (err) {
      console.warn("[m365-pull] Team enumeration failed:", err)
      availableTeams = []
    }
    if (channelWindowStamp !== stamp) return
    renderTeamPicker()
  }

  // ── Phase 2: Enumerate channels for selected teams only ────────────────────
  const selectedTeamSet = new Set(userPrefs.selectedTeamIds ?? [])
  const filteredTeams = availableTeams.filter((t) => selectedTeamSet.has(t.id))

  let containers: ChannelContainer[] = []

  if (filteredTeams.length === 0) {
    // No teams selected — clear any prior channel state and show the hint.
    channelsState.containers = []
    updateLoadStep("channels", {
      state: "done",
      detail: `${availableTeams.length} team(s) available \u2014 pick teams in \u00a72 VIEW to include their channels`,
    })
    rerenderContainerList()
    return
  }

  updateLoadStep("channels", {
    state: "running",
    detail: `Listing channels for ${filteredTeams.length} selected team(s)\u2026`,
    error: undefined,
  })

  try {
    containers = await listChannels(msal, {
      teamIds: filteredTeams.map((t) => t.id),
      onProgress: (note) => {
        updateLoadStep("channels", { state: "running", detail: `Listing channels\u2026 ${note}` })
      },
    })
    if (channelWindowStamp !== stamp) return

    channelsState.containers = containers
    updateLoadStep("channels", {
      state: "done",
      detail: `${containers.length} channel${containers.length === 1 ? "" : "s"} across ${filteredTeams.length} selected team(s)`,
    })
    rerenderContainerList()
  } catch (err) {
    console.warn("[m365-pull] Channels load failed:", err)
    updateLoadStep("channels", {
      state: "error",
      error: `Channels load failed: ${(err as Error).message}`,
    })
    return
  }

  // ── Phase 3: Resolve per-channel last-activity (bounded concurrency) ────────
  if (containers.length > 0 && channelActivityStamp === stamp) {
    void resolveChannelActivities(containers, stamp)
  }
}

// ----- Channel preview helpers -----

/** Resolve the active date window for channel preview fetches.
 * Reuses the channel window set by backgroundLoadChannels; falls back to the
 * same window computation used for chat loading. */
function getChannelWindow(): { fromMs: number; toMs: number } {
  if (lastChannelWindow) return lastChannelWindow
  const range = userPrefs.chatRange ?? { kind: "last-7d" }
  const { cutoffMs, untilMs } = computeChatWindow(range, chatPrefs)
  return { fromMs: cutoffMs, toMs: untilMs }
}

/** Fetch and cache the preview for a single channel (lazy, on expand or favorite).
 * Race-safe: results from a superseded window stamp are silently discarded.
 * Deduplication: a second call while a fetch is in flight is a no-op. */
async function ensureChannelPreview(channelId: string): Promise<void> {
  const stamp = channelWindowStamp
  const existing = channelPreviewMap.get(channelId)

  // Deduplicate: already loading or resolved for the current window.
  if (
    existing &&
    existing.windowStamp === stamp &&
    (existing.status === "loading" || existing.status === "resolved")
  ) {
    return
  }

  const container = channelsState.containers.find((c) => c.id === channelId)
  if (!container) return

  channelPreviewMap.set(channelId, {
    status: "loading",
    preview: [],
    total: 0,
    truncated: false,
    windowStamp: stamp,
  })
  renderChannelSection()

  const { fromMs, toMs } = getChannelWindow()

  try {
    const result = await fetchChannelThreadPreview(msal, container, {
      fromMs,
      toMs,
      top: 5,
      maxCountPages: 5,
    })
    if (channelWindowStamp !== stamp) return // window changed — discard
    channelPreviewMap.set(channelId, {
      status: "resolved",
      preview: result.preview,
      total: result.total,
      truncated: result.truncated,
      windowStamp: stamp,
    })
  } catch (err) {
    if (channelWindowStamp !== stamp) return // window changed — discard
    const msg = (err as Error).message ?? ""
    const isAccessDenied =
      (err as { accessDenied?: boolean }).accessDenied === true ||
      /\b403\b/.test(msg) ||
      /\bforbidden\b/i.test(msg)
    channelPreviewMap.set(channelId, {
      status: "error",
      preview: [],
      total: 0,
      truncated: false,
      errorMessage: isAccessDenied ? "Access denied" : msg,
      windowStamp: stamp,
    })
  }
  renderChannelSection()
}

// ----- Channel row HTML helpers -----

/** Collapsed-row favorite state glyph.
 * Filled ★ (non-interactive) when favorited; invisible spacer otherwise.
 * The interactive toggle lives inside the expanded group header. */
/** Thread count badge: 📬 N when resolved, 📬 … (pending class) while loading. */
function renderThreadIndicator(preview: ChannelPreviewEntry | undefined): string {
  if (!preview || preview.status === "pending" || preview.status === "loading") {
    return `<span class="thread-indicator pending" aria-label="Thread count loading">\uD83D\uDCEC \u2026</span>`
  }
  if (preview.status === "error") {
    return "" // error is surfaced in the sub-line
  }
  const n = preview.total
  const label = preview.truncated ? `${n}+` : String(n)
  return `<span class="thread-indicator" title="${n} thread${n !== 1 ? "s" : ""} in window">\uD83D\uDCEC ${escapeHtml(label)}</span>`
}

/** Sub-line for a collapsed channel row.
 * Format: "Channel · {teamName} · {activity} · {download-status}"
 * activityMs: resolved timestamp (ms) | null (no messages/access denied) | undefined (still resolving) */
function buildChannelSubLine(
  channel: ChannelContainer,
  preview: ChannelPreviewEntry | undefined,
  activityMs: number | null | undefined,
): string {
  // nxq: download status moved out of the sub-line into a label in the right
  // action cluster (rendered by renderChannelRowHtml, both view modes).
  if (preview?.status === "error") {
    return `Channel \u00b7 ${channel.teamName} \u00b7 ${preview.errorMessage ?? "Error"}`
  }
  let activityLabel: string
  if (activityMs === undefined) {
    activityLabel = "resolving\u2026"
  } else if (!activityMs) {
    activityLabel = "last activity \u2014"
  } else {
    activityLabel = `last activity ${formatDate(new Date(activityMs).toISOString())}`
  }
  return `Channel \u00b7 ${channel.teamName} \u00b7 ${activityLabel}`
}

/** HTML for the expanded body of a channel row: group header + up to 5 preview
 * thread rows + optional tail row.  Called from renderChannelSection. */
function renderChannelThreadRows(
  channel: ChannelContainer,
  preview: ChannelPreviewEntry | undefined,
): string {
  const chanId = channel.id
  const isFav = isChannelFavorited(chanId)

  // Group header label (count only when resolved)
  let countLabel = "Threads"
  if (preview?.status === "resolved") {
    const n = preview.total
    const s = preview.truncated ? `${n}+` : String(n)
    countLabel = `Threads (${s} in window)`
  } else if (preview?.status === "loading") {
    countLabel = "Threads (loading\u2026)"
  }

  // Interactive ★ lives here (expanded header) — status-only ★ is on the collapsed row.
  let html = `
    <div class="artifact-group-header" data-channel-id="${escapeHtml(chanId)}">
      <button class="fav-toggle${isFav ? " favorited" : ""}"
        data-stream="channel"
        data-channel-id="${escapeHtml(chanId)}"
        title="${isFav ? "Un-favorite this channel \u2014 threads won\u2019t be grabbed on every Sync" : "Favorite this channel \u2014 its threads are grabbed on every Sync"}"
        aria-label="${isFav ? "Un-favorite channel" : "Favorite channel"}"
        aria-pressed="${isFav ? "true" : "false"}">${isFav ? "\u2605" : "\u2606"}</button>
      <span class="artifact-group-label">${escapeHtml(countLabel)}</span>
    </div>
  `

  if (!preview || preview.status === "pending" || preview.status === "loading") {
    html += `<div class="channel-status-row"><span>Loading threads\u2026</span></div>`
    return html
  }

  if (preview.status === "error") {
    const msg = preview.errorMessage ?? "Error loading threads"
    html += `<div class="channel-status-row channel-error-row"><span>${escapeHtml(msg)}</span></div>`
    return html
  }

  const threads = preview.preview
  if (threads.length === 0) {
    html += `<div class="channel-status-row"><span>No threads in window.</span></div>`
    return html
  }

  for (const thread of threads) {
    const dateStr = thread.createdDateTime ? formatDate(thread.createdDateTime) : "\u2014"
    const replyCount = thread.replies.length
    const subText = `${thread.author} \u00b7 ${dateStr} \u00b7 ${replyCount} repl${replyCount !== 1 ? "ies" : "y"}`
    const threadInfo = `<div class="artifact-info">
          <div class="artifact-name">${escapeHtml(thread.subject)}</div>
          <div class="artifact-sub">${escapeHtml(subText)}</div>
        </div>`
    const threadActions = `<button class="artifact-download channel-thread-download" data-channel-id="${escapeHtml(chanId)}" data-thread-root-id="${escapeHtml(thread.rootId)}" title="Download this thread" aria-label="Download thread: ${escapeHtml(thread.subject)}"><span aria-hidden="true">\u2b07</span></button>`
    html += `
      <div class="artifact-row ac-row" data-thread-root-id="${escapeHtml(thread.rootId)}" data-channel-id="${escapeHtml(chanId)}">${acRowCells({ icon: `<span class="artifact-type-icon" aria-hidden="true">\uD83D\uDCEC</span>`, info: threadInfo, actions: threadActions })}</div>
    `
  }

  // Tail row when there are more than 5 threads in window.
  // NO number in the label per spec ("and more…", not "and N more").
  if (preview.total > 5 || preview.truncated) {
    const tailInfo = `<div class="artifact-info">
          <div class="artifact-sub">and more\u2026</div>
        </div>`
    const tailActions = `<button class="artifact-download channel-download-all" data-channel-id="${escapeHtml(chanId)}" title="Download all threads in window" aria-label="Download all threads in window"><span aria-hidden="true">\u2b07</span> Download all</button>`
    html += `
      <div class="artifact-row channel-tail-row ac-row" data-channel-id="${escapeHtml(chanId)}">${acRowCells({ info: tailInfo, actions: tailActions })}</div>
    `
  }

  return html
}

// ----- Channel row HTML string builder -----

/** Render a single channel container as an <li> HTML string.
 * Used by buildUnifiedGroupedHtml and renderFlatArtifactRows so channel rows
 * appear interleaved with chat rows in the main list.
 *
 * Event listeners are wired separately by wireChannelListeners() after innerHTML
 * assignment (same pattern as chat rows in rerenderContainerList). */
function renderChannelRowHtml(
  channel: ChannelContainer,
  preview: ChannelPreviewEntry | undefined,
  viewMode: "grouped" | "flat",
): string {
  const channelId = channel.id
  const isIgnored = ignoredIds.has(channelId)
  const isFav = isChannelFavorited(channelId)
  const activityMs = channelActivityMap.get(channelId)
  // Selection key mirrors msg:/rec: convention: "chan:{channelId}"
  const chanArtId = `chan:${channelId}`
  const isSelected = selectedArtifacts.has(chanArtId)
  const name = "#" + channel.channelName

  if (viewMode === "flat") {
    // Flat view: structurally matches messagesArtifactRowHtml("flat") —
    // same artifact-row artifact-flat chrome, checkbox, inline fav-toggle, type icon,
    // artifact-info columns, and ⬇ arrow download button.
    // The fav-toggle is wired by wireChannelListeners (via [data-stream="channel"]).
    // The download button (artifact-download + data-channel-id) is also wired there.
    // The checkbox (channel-select-check) is wired by wireChannelListeners too.
    const sub = buildChannelSubLine(channel, preview, activityMs)
    const checkbox = `<input type="checkbox" class="artifact-check channel-select-check" data-channel-id="${escapeHtml(channelId)}"${isSelected ? " checked" : ""} aria-label="Select ${escapeHtml(name)} for bulk download">`
    const favorite = `<button class="fav-toggle${isFav ? " favorited" : ""}" data-stream="channel" data-channel-id="${escapeHtml(channelId)}" title="${isFav ? "Un-favorite this channel" : "Favorite this channel \u2014 always shown and synced on every Sync"}" aria-label="${isFav ? "Un-favorite channel" : "Favorite channel"}" aria-pressed="${isFav ? "true" : "false"}">${isFav ? "\u2605" : "\u2606"}</button>`
    const icon = `<span class="artifact-type-icon" aria-hidden="true">\uD83D\uDCEC</span>`
    const info = `<div class="artifact-info">
        <div class="artifact-name">${escapeHtml(name)}</div>
        <div class="artifact-sub">${escapeHtml(sub)}</div>
      </div>`
    // 4qr: flat/single channel rows carry a hide toggle too.
    const hideBtn = hideToggleHtml("channel", channelId, isIgnored)
    const actions = `${hideBtn}${downloadedLabelHtml(chatPrefs[channelId]?.lastSync)}<button class="artifact-download" data-channel-id="${escapeHtml(channelId)}" title="Download threads for ${escapeHtml(name)}" aria-label="Download threads for ${escapeHtml(name)}"><span aria-hidden="true">\u2b07</span></button>`
    return `
    <li class="artifact-row artifact-flat channel-row${isIgnored ? " ignored" : ""}${isFav ? " marked" : ""} ac-row" data-artifact-id="${escapeHtml(chanArtId)}" data-channel-id="${escapeHtml(channelId)}">${acRowCells({ checkbox, favorite, icon, info, actions })}</li>
  `
  }

  // Grouped view: keep the existing container chrome (matches renderContainerRow neighbours).
  const isExpanded = expandedChannelIds.has(channelId)
  const caret = `<button class="expand-toggle channel-expand-toggle" data-channel-id="${escapeHtml(channelId)}" aria-expanded="${isExpanded ? "true" : "false"}" title="${isExpanded ? "Collapse threads" : "Expand threads"}">${isExpanded ? "\u25be" : "\u25b8"}</button>`
  const checkbox = `<input type="checkbox" class="select-all-check channel-select-check" data-channel-id="${escapeHtml(channelId)}"${isSelected ? " checked" : ""} title="Select this channel for bulk download" aria-label="Select ${escapeHtml(name)} for bulk download">`
  // 81x: the collapsed channel header star is now a real toggle (was a read-only
  // .fav-state span). Channels have a single stream, so it simply toggles the
  // channel favorite via toggleChannelFavorite() (wired by the shared channel
  // .fav-toggle[data-stream="channel"] listener).
  const favorite = `<button class="fav-toggle fav-header-toggle${isFav ? " favorited" : ""}" data-stream="channel" data-channel-id="${escapeHtml(channelId)}" title="${isFav ? "Un-favorite this channel" : "Favorite this channel"}" aria-label="${isFav ? "Un-favorite channel" : "Favorite channel"}" aria-pressed="${isFav ? "true" : "false"}">${isFav ? "\u2605" : "\u2606"}</button>`
  const info = `<div class="chat-info">
          <div class="chat-name">${escapeHtml(name)}</div>
          <div class="chat-sub">${escapeHtml(buildChannelSubLine(channel, preview, activityMs))}</div>
        </div>`
  const actions =
    `${renderThreadIndicator(preview)}` +
    `<button class="ignore-toggle${isIgnored ? " ignored" : ""}" data-channel-id="${escapeHtml(channelId)}" title="${isIgnored ? "Unhide this channel" : "Hide this channel"}" aria-label="${isIgnored ? "Unhide" : "Hide"}" aria-pressed="${isIgnored ? "true" : "false"}">${isIgnored ? "\u2299" : "\u2298"}</button>` +
    `${downloadedLabelHtml(chatPrefs[channelId]?.lastSync)}` +
    `<button class="container-action artifact-download" data-channel-id="${escapeHtml(channelId)}" aria-label="Download threads for ${escapeHtml(name)}" title="Download threads for ${escapeHtml(name)}"><span aria-hidden="true">\u2b07</span></button>`
  return `
    <li class="chat-row channel-row${isIgnored ? " ignored" : ""}${isFav ? " marked" : ""}${isExpanded ? " expanded" : ""}" data-channel-id="${escapeHtml(channelId)}">
      <div class="ac-row">${acRowCells({ caret, checkbox, favorite, info, actions })}</div>
      <div class="artifact-rows channel-artifact-rows"${isExpanded ? "" : " hidden"}>
        ${renderChannelThreadRows(channel, preview)}
      </div>
    </li>
  `
}

// ----- Channel event listener wiring -----

/** Wire all channel-specific event listeners after innerHTML is set.
 * Called by rerenderContainerList (same pattern as chat listener wiring). */
function wireChannelListeners(list: HTMLUListElement): void {
  const viewMode = userPrefs.viewMode === "grouped" ? "grouped" : "flat"

  // Expand/collapse (grouped mode only)
  if (viewMode === "grouped") {
    list.querySelectorAll<HTMLButtonElement>(".channel-expand-toggle").forEach((btn) => {
      btn.addEventListener("click", () => {
        const channelId = btn.dataset.channelId!
        if (expandedChannelIds.has(channelId)) {
          expandedChannelIds.delete(channelId)
          rerenderContainerList()
        } else {
          expandedChannelIds.add(channelId)
          rerenderContainerList()
          void ensureChannelPreview(channelId)
        }
      })
    })
  }

  // Channel select checkbox — adds/removes "chan:{channelId}" from selectedArtifacts,
  // participating in the same "Download selected" bulk flow as chat artifacts.
  list.querySelectorAll<HTMLInputElement>(".channel-select-check").forEach((cb) => {
    const channelId = cb.dataset.channelId!
    const artId = `chan:${channelId}`
    cb.addEventListener("change", () => {
      if (cb.checked) {
        selectedArtifacts.add(artId)
      } else {
        selectedArtifacts.delete(artId)
      }
      updateSelectedButton()
    })
  })

  // Interactive ★ toggle in expanded group header
  list.querySelectorAll<HTMLButtonElement>(".fav-toggle[data-stream=\"channel\"]").forEach((btn) => {
    btn.addEventListener("click", () => {
      toggleChannelFavorite(btn.dataset.channelId!)
    })
  })

  // Ignore toggle
  list.querySelectorAll<HTMLButtonElement>(".ignore-toggle[data-channel-id]").forEach((btn) => {
    btn.addEventListener("click", () => {
      toggleChannelIgnore(btn.dataset.channelId!)
    })
  })

  // Container-action (grouped view "Download" button)
  list.querySelectorAll<HTMLButtonElement>(".container-action[data-channel-id]").forEach((btn) => {
    const channelId = btn.dataset.channelId!
    const container = channelsState.containers.find((c) => c.id === channelId)
    if (!container) return
    btn.addEventListener("click", () => {
      void downloadChannel(container, btn)
    })
  })

  // Flat-view ⬇ download button (.artifact-download + data-channel-id).
  // The generic .artifact-download handler in rerenderContainerList excludes these
  // via :not([data-channel-id]), so we wire them here instead.
  list.querySelectorAll<HTMLButtonElement>(".artifact-download[data-channel-id]").forEach((btn) => {
    const channelId = btn.dataset.channelId!
    const container = channelsState.containers.find((c) => c.id === channelId)
    if (!container) return
    btn.addEventListener("click", () => {
      void downloadChannel(container, btn)
    })
  })

  // Per-thread download
  list.querySelectorAll<HTMLButtonElement>(".channel-thread-download").forEach((btn) => {
    btn.addEventListener("click", () => {
      void downloadChannelThread(btn.dataset.channelId!, btn.dataset.threadRootId!, btn)
    })
  })

  // "Download all" in tail row
  list.querySelectorAll<HTMLButtonElement>(".channel-download-all").forEach((btn) => {
    const channelId = btn.dataset.channelId!
    const container = channelsState.containers.find((c) => c.id === channelId)
    if (!container) return
    btn.addEventListener("click", () => {
      const actionBtn =
        list.querySelector<HTMLButtonElement>(
          `.container-action[data-channel-id="${CSS.escape(channelId)}"]`,
        ) ?? document.createElement("button")
      void downloadChannel(container, actionBtn)
    })
  })
}

// ----- Team picker -----

/** Render the team picker into #team-picker-field.
 * Shows all joined teams as toggle chips; selected teams have class "active".
 * Called after team enumeration completes, and on every rerenderContainerList. */
function renderTeamPicker(): void {
  const field = document.getElementById("team-picker-field")
  if (!field) return

  if (availableTeams.length === 0) {
    field.innerHTML = ""
    return
  }

  const selectedTeamSet = new Set(userPrefs.selectedTeamIds ?? [])
  const hasSelection = selectedTeamSet.size > 0
  const selectedNames = availableTeams
    .filter((t) => selectedTeamSet.has(t.id))
    .map((t) => t.displayName)

  let html = `<span class="label">Teams\u00a0(channels):</span>`

  if (teamPickerCollapsed) {
    // nhk: collapsed to a selected-summary — team names, or "N teams" when >3 —
    // with an Edit control to expand.
    let summary: string
    if (!hasSelection) summary = "None selected"
    else if (selectedNames.length <= 3) summary = selectedNames.join(", ")
    else summary = `${selectedNames.length} teams`
    html += `<span class="team-summary" title="${escapeHtml(hasSelection ? selectedNames.join(", ") : "No teams selected")}">${escapeHtml(summary)}</span>`
    html += `<button class="chip team-picker-edit" id="team-picker-toggle" aria-expanded="false" title="Edit team selection">Edit</button>`
  } else {
    html += `<span class="chips team-chips">`
    for (const team of availableTeams) {
      const active = selectedTeamSet.has(team.id)
      html += `<button class="chip${active ? " active" : ""}" data-team-id="${escapeHtml(team.id)}" title="${escapeHtml(active ? `Deselect ${team.displayName}` : `Include channels from ${team.displayName}`)}">${escapeHtml(team.displayName)}</button>`
    }
    html += `</span>`
    html += `<button class="chip team-picker-edit" id="team-picker-toggle" aria-expanded="true" title="Collapse team selection">Done</button>`
    if (!hasSelection) {
      html += `<span class="channel-hint">Pick a team above to include its channels in the list.</span>`
    }
  }

  field.innerHTML = html

  const toggleBtn = field.querySelector<HTMLButtonElement>("#team-picker-toggle")
  if (toggleBtn) {
    toggleBtn.addEventListener("click", () => {
      teamPickerCollapsed = !teamPickerCollapsed
      saveUIPrefs()
      renderTeamPicker()
    })
  }

  field.querySelectorAll<HTMLButtonElement>(".chip[data-team-id]").forEach((btn) => {
    btn.addEventListener("click", () => {
      handleTeamPickerChange(btn.dataset.teamId!, !btn.classList.contains("active"))
    })
  })
}

/** Toggle a team in/out of selectedTeamIds, persist, and reload channels. */
function handleTeamPickerChange(teamId: string, selected: boolean): void {
  const ids = new Set(userPrefs.selectedTeamIds ?? [])
  if (selected) ids.add(teamId)
  else ids.delete(teamId)
  userPrefs = { ...userPrefs, selectedTeamIds: [...ids] }
  saveUserPrefs(userCacheKey(), userPrefs)
  // Immediate visual feedback — picker updates before the async channel load.
  renderTeamPicker()
  // Re-run channel loading for the new team selection (phases 2+3 only; teams
  // are already in availableTeams so phase 1 is skipped).
  if (lastChannelWindow) {
    void backgroundLoadChannels(lastChannelWindow.fromMs, lastChannelWindow.toMs)
  }
}

// ----- Channel activity resolution -----

/** Resolve last-activity timestamps for a set of channel containers using a
 * ~4-way concurrency pool.  Calls rerenderContainerList after each batch so
 * the sub-line and sort order update progressively as activities resolve.
 *
 * Results from a superseded window stamp are silently discarded. */
async function resolveChannelActivities(
  containers: ChannelContainer[],
  stamp: number,
): Promise<void> {
  const CONCURRENCY = 4
  for (let i = 0; i < containers.length; i += CONCURRENCY) {
    if (channelActivityStamp !== stamp) return
    const batch = containers.slice(i, i + CONCURRENCY)
    await Promise.all(
      batch.map(async (container) => {
        if (channelActivityStamp !== stamp) return
        try {
          const ms = await fetchChannelLastActivity(msal, container)
          if (channelActivityStamp !== stamp) return
          channelActivityMap.set(container.id, ms)
        } catch (err) {
          if (channelActivityStamp !== stamp) return
          channelActivityMap.set(container.id, null)
          console.warn(
            `[m365-pull] Channel activity resolve failed for ${container.id}:`,
            (err as Error).message,
          )
        }
      }),
    )
    if (channelActivityStamp === stamp) rerenderContainerList()
  }
}

// ----- Render channel section (compatibility shim) -----

/** Compatibility shim: calls rerenderContainerList() so callers that predated
 * the interleaved-list redesign continue to work without changes. */
function renderChannelSection(): void {
  rerenderContainerList()
}

// ----- Download channel thread (single) -----

/** Download a single channel thread from the current preview cache.
 * Uses the thread already loaded in channelPreviewMap (no extra network call). */
async function downloadChannelThread(
  channelId: string,
  threadRootId: string,
  button: HTMLButtonElement,
): Promise<void> {
  const container = channelsState.containers.find((c) => c.id === channelId)
  if (!container) {
    setStatus("Channel not found. Try reloading.", "error")
    return
  }
  const previewEntry = channelPreviewMap.get(channelId)
  const thread = previewEntry?.preview.find((t) => t.rootId === threadRootId)
  if (!thread) {
    setStatus("Thread not found \u2014 the window may have changed.", "error")
    return
  }
  const originalLabel = button.textContent ?? "\u2b07"
  button.disabled = true
  button.textContent = "Saving\u2026"

  const sourceLabel = `${container.teamName} / ${container.channelName}`
  const pulledStamp = formatPulledStamp(new Date())
  const filename = buildThreadFilename(thread, container.teamName, container.channelName, pulledStamp, ".md")
  const markdown = threadToMarkdown(thread, sourceLabel)

  try {
    let result: { saved: boolean; reason?: string }
    if (userPrefs.destination === "onedrive") {
      const fullPath = `${userPrefs.oneDriveFolder.replace(/\/$/, "")}/${filename}`
      result = await saveTextToOneDrive(msal, fullPath, markdown, "text/markdown")
    } else {
      result = await saveAsText(filename, markdown, {
        extension: ".md",
        description: "Markdown",
        mimeType: "text/markdown",
      })
    }
    if (result.saved) {
      setStatus(`\u2713 Saved thread \u201c${thread.subject}\u201d from ${sourceLabel}.`)
    } else if (result.reason === "cancelled") {
      setStatus("Save cancelled.")
    } else {
      setStatus(`Save failed: ${result.reason ?? "unknown"}`, "error")
    }
  } catch (err) {
    setStatus(`Error: ${(err as Error).message}`, "error")
  } finally {
    button.disabled = false
    button.textContent = originalLabel
  }
}

// ----- Download channel threads -----

/** Download all threads in the active window for a Teams channel.
 * Mirrors downloadRecordingTranscript's destination switch and status pattern. */
async function downloadChannel(
  container: ChannelContainer,
  button: HTMLButtonElement,
): Promise<void> {
  const originalLabel = button.textContent
  button.disabled = true
  button.textContent = "Fetching\u2026"

  // Resolve window: reuse the channel or recording window (both are set from the
  // same computeChatWindow call in initialLoadChats).
  const { fromMs, toMs } = lastChannelWindow ?? lastRecordingWindow ??
    (() => {
      const range = userPrefs.chatRange ?? { kind: "last-7d" }
      const { cutoffMs, untilMs } = computeChatWindow(range, chatPrefs)
      return { fromMs: cutoffMs, toMs: untilMs }
    })()

  const channelLabel = `${container.teamName} / ${container.channelName}`
  setStatus(`Fetching threads for "${channelLabel}"\u2026`)

  try {
    const { threads, truncated } = await fetchChannelThreadsInRange(msal, container, {
      fromMs,
      toMs,
      maxPages: 20,
      onProgress: (note) => {
        setStatus(`${channelLabel}: ${note}`)
      },
    })

    if (threads.length === 0) {
      setStatus(`No threads in window for "${channelLabel}".`)
      return
    }

    button.textContent = "Saving\u2026"
    const destination = userPrefs.destination
    // Compute the pulled stamp once for this run so all threads share the same
    // version key (mirrors the chat/recording convention).
    const pulledStamp = formatPulledStamp(new Date())
    const sourceLabel = `${container.teamName} / ${container.channelName}`
    const truncNote = truncated ? " (window may be incomplete)" : ""

    if ((userPrefs.channelDownloadMode ?? "single") === "single") {
      // Single-file mode (default): roll all in-window threads into one combined
      // file named after the channel + window range, mirroring the chat grammar.
      const rangeStart = formatDateStamp(new Date(fromMs))
      const rangeEnd = formatDateStamp(new Date(toMs))
      const filename = buildChannelFilename(
        container.teamName, container.channelName, pulledStamp, rangeStart, rangeEnd, ".md",
      )
      const markdown = threadsToChannelMarkdown(
        threads, container.teamName, container.channelName, rangeStart, rangeEnd,
      )

      let result: { saved: boolean; reason?: string; path?: string }
      if (destination === "onedrive") {
        const fullPath = `${userPrefs.oneDriveFolder.replace(/\/$/, "")}/${filename}`
        result = await saveTextToOneDrive(msal, fullPath, markdown, "text/markdown")
      } else {
        result = await saveAsText(filename, markdown, {
          extension: ".md",
          description: "Markdown",
          mimeType: "text/markdown",
        })
      }

      if (result.saved) {
        chatPrefs = {
          ...chatPrefs,
          [container.id]: {
            ...(chatPrefs[container.id] ?? {}),
            lastSync: new Date().toISOString(),
          },
        }
        saveChatPrefs(userCacheKey(), chatPrefs)
        scheduleOneDriveSave()
        renderChannelSection()
        if (destination === "onedrive") {
          setStatus(`\u2713 Saved ${threads.length} thread(s) for "${channelLabel}" as one file to OneDrive.${truncNote}`)
        } else {
          setStatus(`\u2713 Saved ${threads.length} thread(s) for "${channelLabel}" as one file.${truncNote}`)
        }
      } else if (result.reason === "cancelled") {
        setStatus("Save cancelled.")
      } else if (result.reason === "unsupported") {
        setStatus("Save not supported in this browser.", "error")
      }
      return
    }

    // per-thread mode: existing behavior — one file per thread.
    let saved = 0
    let cancelled = false

    for (const thread of threads) {
      const filename = buildThreadFilename(thread, container.teamName, container.channelName, pulledStamp, ".md")
      const markdown = threadToMarkdown(thread, sourceLabel)

      let result: { saved: boolean; reason?: string; path?: string }

      if (destination === "onedrive") {
        const fullPath = `${userPrefs.oneDriveFolder.replace(/\/$/, "")}/${filename}`
        result = await saveTextToOneDrive(msal, fullPath, markdown, "text/markdown")
      } else {
        result = await saveAsText(filename, markdown, {
          extension: ".md",
          description: "Markdown",
          mimeType: "text/markdown",
        })
      }

      if (result.saved) {
        saved++
      } else if (result.reason === "cancelled") {
        cancelled = true
        break
      } else if (result.reason === "unsupported") {
        setStatus(`Save not supported in this browser.`, "error")
        return
      }
    }

    if (cancelled) {
      setStatus(`Save cancelled. (${saved} of ${threads.length} threads written.)`)
      return
    }

    if (destination === "onedrive") {
      setStatus(`\u2713 Saved ${saved} thread(s) for "${channelLabel}" to OneDrive.${truncNote}`)
    } else {
      setStatus(`\u2713 Saved ${saved} thread(s) for "${channelLabel}".${truncNote}`)
    }
    // Track last-download timestamp (reuses chatPrefs keyed by channel composite id)
    if (saved > 0) {
      chatPrefs = {
        ...chatPrefs,
        [container.id]: {
          ...(chatPrefs[container.id] ?? {}),
          lastSync: new Date().toISOString(),
        },
      }
      saveChatPrefs(userCacheKey(), chatPrefs)
      scheduleOneDriveSave()
      renderChannelSection()
    }
  } catch (err) {
    setStatus(`Error: ${(err as Error).message}`, "error")
    console.error("[m365-pull] downloadChannel failed:", err)
  } finally {
    button.disabled = false
    button.textContent = originalLabel || "Download"
  }
}

// ----- Bulk buttons -----

/** Count favorited STREAMS among loaded chats + favorited channels. */
function countFavoritedStreams(): number {
  let n = 0
  for (const c of chatsState.chats) {
    // Build B: only count streams that are in the captured load scope, so the
    // "Sync favorites (N)" count matches what syncFavorites will actually pull.
    if (loadIncludeMessages && isMessagesFavorited(c.id)) n++
    if (loadIncludeRecordings && isRecordingsFavorited(c.id)) n++
  }
  // Favorited channels are always counted (independent of Messages/Recordings scope)
  for (const c of channelsState.containers) {
    if (isChannelFavorited(c.id)) n++
  }
  return n
}

/** Update the Sync-favorites button. Pulls every favorited stream when clicked. */
function updateBulkButtons(): void {
  const streams = countFavoritedStreams()
  const containerBtn = document.getElementById("bulk-containers") as HTMLButtonElement | null
  if (containerBtn) {
    if (streams > 0) {
      containerBtn.hidden = false
      containerBtn.textContent = `Sync favorites (${streams})`
      // Honest copy: there is no backend/background. Sync runs on click.
      containerBtn.title = "Syncs your favorited chats & recordings now (runs when you click)."
    } else {
      containerBtn.hidden = true
    }
  }
}

/** Compute selected artifact count and update the #download-selected button label/visibility. */
function updateSelectedButton(): void {
  const btn = document.getElementById("download-selected") as HTMLButtonElement | null
  const count = selectedArtifacts.size
  if (btn) {
    if (count > 0) {
      btn.hidden = false
      btn.textContent = `Download selected (${count})`
    } else {
      btn.hidden = true
    }
  }
  // §3 global "Select all" checkbox reflects whole-list selection state.
  const globalCb = document.getElementById("select-all-global") as HTMLInputElement | null
  if (globalCb) {
    let total = 0
    for (const c of chatsState.chats) {
      total += getArtifactIds(c.id, recordingsMap.get(c.id)).length
    }
    globalCb.checked = count > 0 && count === total
    globalCb.indeterminate = count > 0 && count < total
  }
}

// ----- Downloading a chat -----

/** Compute the real YYYY-MM-DD span of the messages INCLUDED in a download.
 * Prefers the actual min/max message timestamps (so "all" and "since last
 * download" resolve to concrete dates, not the literal words). Falls back to
 * the resolved query window (since -> today) when no messages were included
 * (e.g. an empty incremental pull), so the filename still carries a real span. */
function computeMessageRange(
  messages: TeamsChatMessage[],
  since: Date | null,
): { rangeStart: string; rangeEnd: string } {
  const times = messages
    .map((m) => (m.createdDateTime ? new Date(m.createdDateTime).getTime() : NaN))
    .filter((t) => !Number.isNaN(t))
  if (times.length > 0) {
    return {
      rangeStart: formatDateStamp(new Date(Math.min(...times))),
      rangeEnd: formatDateStamp(new Date(Math.max(...times))),
    }
  }
  const end = new Date()
  const start = since ?? end
  return {
    rangeStart: formatDateStamp(start),
    rangeEnd: formatDateStamp(end),
  }
}

async function downloadChat(
  chatId: string,
  chatName: string,
  button: HTMLButtonElement,
): Promise<boolean> {
  const lookbackSel = el<HTMLSelectElement>("lookback")
  const lookback = lookbackSel.value

  let since: Date | null = null
  let sinceLabel: string
  let usingIncremental = false

  if (lookback === "all") {
    sinceLabel = "all-time"
  } else if (lookback === "since-last-download") {
    const priorIso = chatPrefs[chatId]?.lastSync
    if (priorIso) {
      since = new Date(priorIso)
      sinceLabel = `since last download (${formatDateShort(since)})`
      usingIncremental = true
    } else {
      since = new Date(Date.now() - 30 * 24 * 60 * 60 * 1000)
      sinceLabel = `last 30 days (no prior download for this chat)`
    }
  } else {
    since = new Date(Date.now() - parseInt(lookback, 10) * 24 * 60 * 60 * 1000)
    sinceLabel = `since ${formatDateShort(since)}`
  }

  setStatus(`Fetching "${chatName}" ${sinceLabel}\u2026`)
  button.disabled = true
  const originalLabel = button.textContent
  button.textContent = "Fetching\u2026"
  try {
    const opts: Parameters<typeof fetchChatMessages>[2] = {
      onProgress: ({ count, oldestSeen }) => {
        const back = oldestSeen ? `back to ${formatDateShort(oldestSeen)}` : "scanning\u2026"
        setStatus(`Fetching "${chatName}" ${sinceLabel} \u00b7 ${count} messages, ${back}`)
        button.textContent = `Fetching\u2026 (${count})`
      },
    }
    if (since) opts.since = since
    const messages = await fetchChatMessages(msal, chatId, opts)
    const destination = userPrefs.destination
    const pulledAt = new Date()
    // Phase 3: versioned name — the real YYYY-MM-DD span of the INCLUDED messages
    // plus the pulled-at stamp. Same name for BOTH destinations so every pull is
    // its own dated file (sort-by-name reveals the version history).
    const { rangeStart, rangeEnd } = computeMessageRange(messages, since)
    const versionedName = buildChatArchiveFilename(chatName, {
      pulledAt,
      rangeStart,
      rangeEnd,
      extension: ".md",
    })
    const nowIso = pulledAt.toISOString()
    const chatType = chatsState.chats.find((c) => c.id === chatId)?.chatType ?? "chat"
    const markdownBody = renderChatMarkdown(messages, {
      title: chatName,
      chatId,
      chatType,
      fetchedAt: nowIso,
      lookback,
      sinceIso: since?.toISOString() ?? null,
    })

    let result: { saved: boolean; reason?: string; path?: string; webUrl?: string }
    if (destination === "onedrive") {
      const fullPath = `${userPrefs.oneDriveFolder.replace(/\/$/, "")}/${versionedName}`
      setStatus(`${messages.length} messages fetched. Saving to OneDrive (${userPrefs.oneDriveFolder})\u2026`)
      result = await saveTextToOneDrive(msal, fullPath, markdownBody, "text/markdown")
    } else {
      setStatus(`${messages.length} messages fetched. Saving\u2026`)
      result = await saveAsText(versionedName, markdownBody, {
        extension: ".md",
        description: "Markdown",
        mimeType: "text/markdown",
      })
    }

    if (result.saved) {
      chatPrefs = {
        ...chatPrefs,
        [chatId]: {
          ...(chatPrefs[chatId] ?? {}),
          lastSync: new Date().toISOString(),
        },
      }
      saveChatPrefs(userCacheKey(), chatPrefs)
      scheduleOneDriveSave()
      rerenderContainerList()
      const incrementalNote = usingIncremental ? " (incremental)" : ""
      if (destination === "onedrive") {
        void refreshOneDriveFolderLink()
        const where = result.path ? `OneDrive (${result.path})` : "OneDrive"
        setStatus(
          `\u2713 Saved ${messages.length} messages from "${chatName}" to ${where}${incrementalNote}.`,
        )
      } else {
        setStatus(
          `\u2713 Saved ${messages.length} messages from "${chatName}"${incrementalNote}.`,
        )
      }
      return true
    } else if (result.reason === "cancelled") {
      setStatus(`Save cancelled. (${messages.length} messages fetched but not written.)`)
      return false
    } else if (result.reason === "unsupported") {
      setStatus(
        "Browser save not supported here \u2014 use Microsoft Edge or another Chromium-based browser.",
        "error",
      )
      return false
    } else {
      // Log as well as show: in bulk mode the run summary overwrites the status
      // line, so without this the real reason is destroyed before it can be read.
      console.error(
        `[m365-pull] downloadChat save failed for "${chatName}" (${chatId}):`,
        result.reason,
      )
      setStatus(`Save failed: ${result.reason}`, "error")
      return false
    }
  } catch (err) {
    console.error(`[m365-pull] downloadChat failed for "${chatName}" (${chatId}):`, err)
    setStatus(`Error: ${(err as Error).message}`, "error")
    return false
  } finally {
    button.disabled = false
    button.textContent = originalLabel || "Download"
  }
}

// ----- Downloading recording transcripts -----

/** Outcome of a single transcript download. "cross-tenant" and "protected" are
 * NOT failures — "cross-tenant" means the recording lives in another org's
 * SharePoint and isn't accessible via this account; "protected" means the
 * recording's mp4 is rights-protected and SharePoint's media/transcripts
 * expansion is gated to first-party apps (see ProtectedRecordingError).
 * Callers count both separately from real failures. */
type TranscriptOutcome = "ok" | "fail" | "cross-tenant" | "protected"

/** Find a recording across all loaded containers by its id. Used to recover the
 * RecordingItem (name + url) for a protected outcome in bulk flows that only
 * carry the id (e.g. selected-artifact download). */
function findRecordingById(recordingId: string): RecordingItem | undefined {
  for (const container of recordingsState.containers) {
    const rec = container.recordings.find((r) => r.id === recordingId)
    if (rec) return rec
  }
  return undefined
}

async function downloadRecordingTranscript(
  recordingId: string,
  button: HTMLButtonElement,
  // In a bulk run the CALLER aggregates the protected outcome (one status list
  // + one auto-popover for the whole batch), so a protected hit here must NOT
  // set the single-item status or auto-open the popover per item.
  options: { bulk?: boolean } = {},
): Promise<TranscriptOutcome> {
  // Search all containers for the recording
  let recording: RecordingItem | undefined
  for (const container of recordingsState.containers) {
    recording = container.recordings.find((r) => r.id === recordingId)
    if (recording) break
  }
  if (!recording) {
    setStatus("Recording not found in current list. Refresh and try again.", "error")
    return "fail"
  }
  const originalLabel = button.textContent
  button.disabled = true
  button.textContent = "Resolving\u2026"
  const subject = recording.chatTopic?.trim() || recording.filename
  try {
    const resolved = await resolveRecordingFromUrl(msal, recording.url)
    button.textContent = "Fetching transcripts\u2026"
    setStatus(`Fetching transcripts for "${subject}"\u2026`)
    const payload = await fetchRecordingTranscripts(msal, resolved, {
      onProgress: ({ stage, count, total }) => {
        const counter =
          typeof count === "number" && typeof total === "number"
            ? ` (${count}/${total})`
            : ""
        setStatus(`${subject}: ${stage}${counter}`)
      },
    })
    if (payload.transcriptCount === 0) {
      setStatus(
        `No transcripts attached to "${subject}". (Transcription may not have been enabled.)`,
      )
      return "fail"
    }
    button.textContent = "Saving\u2026"
    const account = msal.getActiveAccount()
    const userOid = account?.localAccountId ?? null
    const filename = buildTranscriptFilename(recording, userOid, ".md")
    const destination = userPrefs.destination
    let result: { saved: boolean; reason?: string; path?: string; webUrl?: string }

    const combinedVtt = payload.transcripts
      .map((t) => t.content)
      .join("\n\n")
    const attendees =
      recording.participants.length > 0
        ? recording.participants
            .filter((p) => p.kind === "user")
            .map((p) => p.displayName)
            .filter(Boolean)
            .join(", ")
        : ""
    const dateLabel = formatDate(recording.eventCreatedDateTime)
    const kindLabel =
      recording.chatType === "oneOnOne"
        ? "1:1"
        : recording.chatType === "group"
          ? "Group"
          : "Meeting"
    const metadata = [
      { label: "Date", value: dateLabel },
      { label: "Chat type", value: kindLabel },
    ]
    if (recording.callId) {
      metadata.push({ label: "Call ID", value: recording.callId })
    }
    if (attendees) {
      metadata.push({ label: "Attendees", value: attendees })
    }
    const markdownBody = vttToMarkdown(combinedVtt, {
      title: subject,
      sourceUrl: recording.url,
      metadata,
    })

    if (destination === "onedrive") {
      const fullPath = `${userPrefs.oneDriveFolder.replace(/\/$/, "")}/${filename}`
      result = await saveTextToOneDrive(
        msal,
        fullPath,
        markdownBody,
        "text/markdown",
      )
    } else {
      result = await saveAsText(filename, markdownBody, {
        extension: ".md",
        description: "Markdown",
        mimeType: "text/markdown",
      })
    }
    if (result.saved) {
      recordingPrefs = {
        ...recordingPrefs,
        [recording.id]: {
          ...(recordingPrefs[recording.id] ?? {}),
          lastSync: new Date().toISOString(),
        },
      }
      saveRecordingPrefs(userCacheKey(), recordingPrefs)
      scheduleOneDriveSave()
      rerenderContainerList()
      if (destination === "onedrive") {
        const where = result.path ? `OneDrive (${result.path})` : "OneDrive"
        setStatus(`\u2713 Saved ${payload.transcriptCount} transcript(s) for "${subject}" to ${where}.`)
      } else {
        setStatus(`\u2713 Saved ${payload.transcriptCount} transcript(s) for "${subject}".`)
      }
      return "ok"
    } else if (result.reason === "cancelled") {
      setStatus(`Save cancelled. (${payload.transcriptCount} transcripts fetched but not written.)`)
      return "fail"
    } else {
      setStatus(`Save failed: ${result.reason}`, "error")
      return "fail"
    }
  } catch (err) {
    // Protected recording: not a real failure \u2014 Microsoft gates this
    // recording's transcript to first-party apps (Stream/Teams/SharePoint web
    // clients); there's no consentable permission that gets a third-party app
    // onto that allow-list. Flag the row (recordingArtifactRowHtml hands the
    // user off to the browser extension) instead of dumping a scary generic
    // error to the global status bar.
    if (err instanceof ProtectedRecordingError) {
      protectedRecordingIds.add(recording.id)
      if (options.bulk) {
        // Bulk run: the caller aggregates one status list + one auto-popover
        // for the whole batch, and re-renders once at the end. Just flag it.
        return "protected"
      }
      // Single-item click: flip the row to protected, say why, and (unless the
      // user opted out of the auto popup) open the shared generic popover once.
      setStatus(
        `\u2298 "${subject}" is protected \u2014 Microsoft only allows first-party apps to read its transcript. Use the browser extension instead.`,
      )
      rerenderContainerList()
      autoOpenSharedProtectedPopover()
      return "protected"
    }
    // Cross-tenant recording: not a real failure \u2014 the .mp4 lives in another
    // org's SharePoint and isn't reachable via this account.
    if ((err as { crossTenant?: boolean }).crossTenant) {
      setStatus(
        `\u2297 "${subject}" \u2014 from another organization \u2014 Microsoft won't let you download it.`,
      )
      return "cross-tenant"
    }
    setStatus(`Error: ${(err as Error).message}`, "error")
    console.error("[m365-pull] downloadRecordingTranscript failed:", err)
    return "fail"
  } finally {
    button.disabled = false
    button.textContent = originalLabel || "Download transcript"
  }
}

/** Human-identifiable name for a protected recording in the bulk status list.
 * Matches the `subject` used elsewhere (chatTopic, else filename). */
function protectedRecName(rec: RecordingItem): string {
  return rec.chatTopic?.trim() || rec.filename
}

/** Report a bulk run's outcome in the status area. When some recordings came
 * back protected, render a LIST of them BELOW the summary line — each item by
 * name with its OWN \u2197 OPEN-icon link to that recording's page (new tab). These
 * per-item links live HERE (in the status list), NOT in the generic popover.
 * Also auto-open the shared generic popover ONCE for the batch (unless the user
 * suppressed the automatic popup). */
function reportBulkDownloadResult(summaryText: string, protectedRecs: RecordingItem[]): void {
  const status = el<HTMLDivElement>("status")
  status.className = ""
  if (protectedRecs.length === 0) {
    status.textContent = summaryText
    return
  }
  const n = protectedRecs.length
  const header = `${n} recording${n !== 1 ? "s" : ""} ${n !== 1 ? "are" : "is"} protected \u2014 capture ${n !== 1 ? "them" : "it"} with the extension:`
  const items = protectedRecs
    .map(
      (rec) =>
        `<li><span class="protected-status-name">${escapeHtml(protectedRecName(rec))}</span> ${protectedOpenLinkHtml(rec)}</li>`,
    )
    .join("")
  status.innerHTML =
    `<div class="protected-status-summary">${escapeHtml(summaryText)}</div>` +
    `<div class="protected-status-list">` +
    `<div class="protected-status-header">${escapeHtml(header)}</div>` +
    `<ul>${items}</ul>` +
    `</div>`
  // One popover for the whole batch (not one per item).
  autoOpenSharedProtectedPopover()
}

/** Sync all recordings in a container row. */
async function downloadContainerTranscripts(
  chatId: string,
  button: HTMLButtonElement,
): Promise<void> {
  const container = recordingsMap.get(chatId)
    ?? recordingsState.containers.find((c) => c.chatId === chatId)
  if (!container) {
    setStatus("Container not found in current list. Refresh and try again.", "error")
    return
  }
  if (container.recordings.length === 0) {
    setStatus("No recordings in range for this container.", "error")
    return
  }
  const originalLabel = button.textContent
  button.disabled = true
  let ok = 0
  let fail = 0
  let crossTenant = 0
  const protectedRecs: RecordingItem[] = []
  for (let i = 0; i < container.recordings.length; i++) {
    const rec = container.recordings[i]
    button.textContent = `Downloading ${i + 1}/${container.recordings.length}\u2026`
    const tempBtn = document.createElement("button")
    // bulk: suppress the per-item status + per-item auto-popover; we aggregate
    // one status list + one popover for the whole batch below.
    const outcome = await downloadRecordingTranscript(rec.id, tempBtn, { bulk: true })
    if (outcome === "ok") ok++
    else if (outcome === "cross-tenant") crossTenant++
    // Protected recordings flag their own row (via protectedRecordingIds) and
    // aren't a failure — don't abort the batch, just collect them and keep
    // counting them separately from real failures.
    else if (outcome === "protected") protectedRecs.push(rec)
    else fail++
  }
  button.disabled = false
  button.textContent = originalLabel || "Download"
  // Re-render once so every newly-protected row shows its hand-off affordances.
  rerenderContainerList()
  const protectedCount = protectedRecs.length
  const summary = `Download complete \u2014 saved ${ok} transcript${ok !== 1 ? "s" : ""}${crossTenant > 0 ? `, ${crossTenant} from another organization (unavailable)` : ""}${protectedCount > 0 ? `, ${protectedCount} protected (use the browser extension)` : ""}${fail > 0 ? `, ${fail} didn\u2019t come through` : ""}.`
  reportBulkDownloadResult(summary, protectedRecs)
}

// ----- Unified container sync -----

/** Sync a single container: messages and/or transcripts depending on the
 * global include-messages / include-recordings toggles. Files stay separate. */
async function syncContainer(
  chatId: string,
  chatName: string,
  button: HTMLButtonElement,
): Promise<boolean> {
  // Build B: use the CAPTURED load-time scope so the per-chat download matches the
  // listed experience (not the live chips, which can't change post-load anyway).
  const includeMessages = loadIncludeMessages
  const includeRecordings = loadIncludeRecordings

  if (!includeMessages && !includeRecordings) {
    setStatus("No artifact type selected \u2014 enable Include: Messages and/or Include: Recordings.", "error")
    return false
  }

  let anyOk = false

  if (includeMessages) {
    const ok = await downloadChat(chatId, chatName, button)
    if (ok) anyOk = true
  }

  if (includeRecordings) {
    const container = recordingsMap.get(chatId)
      ?? recordingsState.containers.find((c) => c.chatId === chatId)
    if (container && container.recordings.length > 0) {
      await downloadContainerTranscripts(chatId, button)
      anyOk = true
    }
  }

  return anyOk
}

// ----- Sync favorites (every favorited stream, pulled when the user clicks) -----

/** Pull every favorited STREAM among the loaded chats:
 *   favorited messages stream  -> downloadChat(chatId)
 *   favorited recordings stream -> all of that chat's recordings
 * There is NO backend/background — this runs only on click. */
async function syncFavorites(): Promise<void> {
  type StreamTask =
    | { kind: "messages"; chat: TeamsChatItem }
    | { kind: "recordings"; chat: TeamsChatItem }
    | { kind: "channel"; channel: ChannelContainer }
  const tasks: StreamTask[] = []
  for (const chat of chatsState.chats) {
    // Build B: only sync streams that are in the captured load scope, matching the
    // listed experience. A suppressed type is simply not acted on; the stored
    // favorite is untouched (not deleted).
    if (loadIncludeMessages && isMessagesFavorited(chat.id)) tasks.push({ kind: "messages", chat })
    if (loadIncludeRecordings && isRecordingsFavorited(chat.id)) tasks.push({ kind: "recordings", chat })
  }
  // Favorited channels are always synced (independent of Messages/Recordings scope)
  for (const channel of channelsState.containers) {
    if (isChannelFavorited(channel.id)) tasks.push({ kind: "channel", channel })
  }
  if (tasks.length === 0) return

  const bulkBtn = el<HTMLButtonElement>("bulk-containers")
  const originalLabel = bulkBtn.textContent
  bulkBtn.disabled = true
  let ok = 0
  let fail = 0
  for (let i = 0; i < tasks.length; i++) {
    const task = tasks[i]
    bulkBtn.textContent = `Syncing ${i + 1}/${tasks.length}\u2026`
    if (task.kind === "messages") {
      const rowBtn =
        (document.querySelector(
          `.container-action[data-chat-id="${CSS.escape(task.chat.id)}"]`,
        ) as HTMLButtonElement | null) ?? document.createElement("button")
      const success = await downloadChat(task.chat.id, chatDisplayName(task.chat), rowBtn)
      if (success) ok++
      else fail++
    } else if (task.kind === "recordings") {
      const rowBtn =
        (document.querySelector(
          `.container-action[data-chat-id="${CSS.escape(task.chat.id)}"]`,
        ) as HTMLButtonElement | null) ?? document.createElement("button")
      // Recordings stream: pull every recording in this chat.
      const container =
        recordingsMap.get(task.chat.id) ??
        recordingsState.containers.find((c) => c.chatId === task.chat.id)
      if (container && container.recordings.length > 0) {
        await downloadContainerTranscripts(task.chat.id, rowBtn)
        ok++
      } else {
        fail++
      }
    } else {
      // Channel stream: download all in-window threads.
      const rowBtn =
        (document.querySelector(
          `.container-action[data-channel-id="${CSS.escape(task.channel.id)}"]`,
        ) as HTMLButtonElement | null) ?? document.createElement("button")
      try {
        await downloadChannel(task.channel, rowBtn)
        ok++
      } catch {
        fail++
      }
    }
  }
  bulkBtn.disabled = false
  bulkBtn.textContent = originalLabel || ""
  setStatus(
    `Sync complete \u2014 ${ok} favorited stream${ok !== 1 ? "s" : ""} pulled${fail > 0 ? `, ${fail} skipped or didn\u2019t come through` : ""}.`,
  )
  updateBulkButtons()
}

// ----- Download selected artifacts (Phase 1 ephemeral selection) -----

async function downloadSelectedArtifacts(): Promise<void> {
  if (selectedArtifacts.size === 0) return
  const btn = document.getElementById("download-selected") as HTMLButtonElement | null
  if (!btn) return
  const artifacts = [...selectedArtifacts]
  const originalLabel = btn.textContent
  btn.disabled = true
  let done = 0
  let ok = 0
  const protectedRecs: RecordingItem[] = []

  for (const artifactId of artifacts) {
    done++
    btn.textContent = `Downloading ${done}/${artifacts.length}\u2026`
    const tempBtn = document.createElement("button")

    if (artifactId.startsWith("msg:")) {
      const chatId = artifactId.slice(4)
      const chat = chatsState.chats.find((c) => c.id === chatId)
      if (chat) {
        const success = await downloadChat(chatId, chatDisplayName(chat), tempBtn)
        if (success) ok++
      }
    } else if (artifactId.startsWith("rec:")) {
      const recId = artifactId.slice(4)
      // bulk: aggregate protected outcomes into one status list + one popover.
      const outcome = await downloadRecordingTranscript(recId, tempBtn, { bulk: true })
      if (outcome === "ok") ok++
      else if (outcome === "protected") {
        const rec = findRecordingById(recId)
        if (rec) protectedRecs.push(rec)
      }
    } else if (artifactId.startsWith("chan:")) {
      // Selected channel: download all threads in window via the same path as the
      // per-row Download button.
      const channelId = artifactId.slice(5)
      const container = channelsState.containers.find((c) => c.id === channelId)
      if (container) {
        await downloadChannel(container, tempBtn)
        ok++
      }
    }
  }

  // Selection PERSISTS after a batch download (the user may want to tweak
  // settings and re-download the same selection, then clear manually) — do
  // NOT clear selectedArtifacts or reset checkboxes here.
  btn.disabled = false
  btn.textContent = originalLabel || ""
  updateSelectedButton()
  // Re-render once so any newly-protected rows show their hand-off affordances;
  // this also rebuilds checkbox visual state from the (still-populated)
  // selectedArtifacts set, so boxes stay checked. Then report (with the
  // protected list + one batch popover, if any).
  rerenderContainerList()
  reportBulkDownloadResult(
    `Download complete \u2014 ${ok} of ${artifacts.length} artifact${artifacts.length !== 1 ? "s" : ""} saved.`,
    protectedRecs,
  )
}

// ----- Settings modal -----

function openSettingsModal(): void {
  const modal = el<HTMLDivElement>("settings-modal")
  el<HTMLInputElement>("settings-folder").value = userPrefs.oneDriveFolder
  el<HTMLSelectElement>("settings-destination").value = userPrefs.destination
  el<HTMLSelectElement>("settings-channel-mode").value = userPrefs.channelDownloadMode ?? "single"
  modal.hidden = false
  setTimeout(() => el<HTMLInputElement>("settings-folder").focus(), 50)
}

function closeSettingsModal(): void {
  el<HTMLDivElement>("settings-modal").hidden = true
}

function saveSettingsModal(): void {
  const rawFolder = el<HTMLInputElement>("settings-folder").value.trim()
  const destination = el<HTMLSelectElement>("settings-destination")
    .value as Destination
  const channelDownloadMode = el<HTMLSelectElement>("settings-channel-mode")
    .value as "single" | "per-thread"

  if (!rawFolder) {
    setStatus("Settings: folder path cannot be empty.", "error")
    return
  }
  const normalized =
    (rawFolder.startsWith("/") ? rawFolder : "/" + rawFolder)
      .replace(/\\+/g, "/")
      .replace(/\/+/g, "/")
      .replace(/\/$/, "") || "/"

  const changed =
    normalized !== userPrefs.oneDriveFolder ||
    destination !== userPrefs.destination ||
    channelDownloadMode !== (userPrefs.channelDownloadMode ?? "single")

  userPrefs = {
    ...userPrefs,
    oneDriveFolder: normalized,
    destination,
    channelDownloadMode,
  }
  saveUserPrefs(userCacheKey(), userPrefs)
  syncUserPrefsToUI()
  if (changed) scheduleOneDriveSave()
  closeSettingsModal()
  setStatus("Settings saved.")
}

render()
