import type { PublicClientApplication } from "@azure/msal-browser"
import { oneDriveError } from "../onedrive-error.js"

// State lives at /m365-pull/settings/state.json in the signed-in user's default
// OneDrive. This ordinary path survives app-registration rotation and is separate
// from the user's archive destination. Never import or modify old app folders.

const GRAPH_BASE = "https://graph.microsoft.com/v1.0"
const SCOPES = ["Files.ReadWrite"]
// A successful initial load belongs only to this MSAL instance and account.
// Keep no token, folder ID or registration-derived location here.
const successfulReads = new WeakMap<PublicClientApplication, Set<string>>()

function accountKey(msal: PublicClientApplication): string {
  const account = msal.getActiveAccount()
  if (!account) throw new Error("No active account — sign in first.")
  return JSON.stringify([account.homeAccountId, account.localAccountId, account.tenantId])
}

export interface ChatPrefs {
  /** ISO timestamp of the last successful chat sync for this chat. */
  lastSync?: string
}

export interface RecordingPrefs {
  /** Last successful transcript download ISO timestamp. */
  lastSync?: string
}

export type Destination = "browser" | "onedrive"

export interface RecordingRange {
  kind: "this-week" | "last-7d" | "last-30d" | "since-last-download" | "custom"
  /** yyyy-mm-dd; only meaningful when kind === "custom" */
  customFrom?: string
  /** yyyy-mm-dd; only meaningful when kind === "custom" */
  customTo?: string
}

export interface ChatRange {
  kind: "this-week" | "last-7d" | "last-30d" | "since-last-download" | "custom"
  /** yyyy-mm-dd; only meaningful when kind === "custom" */
  customFrom?: string
  /** yyyy-mm-dd; only meaningful when kind === "custom" */
  customTo?: string
}

export interface UserPrefs {
  destination: Destination
  oneDriveFolder: string
  /** Last-used recording date range; synced across devices. Defaults to last-7d. */
  recordingRange?: RecordingRange
  /** Last-used chat list date range; synced across devices. Defaults to last-7d. */
  chatRange?: ChatRange
  /** When true, always include marked chats in the list regardless of range. Defaults to true. */
  markedInclude?: boolean
  /** When true, hide recordings that have already been downloaded. */
  hideDownloaded?: boolean
  /** When true, always include marked recording containers in the list regardless of range. Defaults to true. */
  recordingMarkedInclude?: boolean
  /** When true (default), sync message archives when downloading a container. */
  includeMessages?: boolean
  /** When true (default), sync transcripts when downloading a container. */
  includeRecordings?: boolean
  /** Container list view mode. "flat" (default) = every artifact rendered as its
   * own top-level row; "grouped" = chat rows that expand into their artifacts.
   * When unset/undefined, the app resolves this to "flat". */
  viewMode?: "grouped" | "flat"
  /** Team IDs whose channels are shown in the unified list.
   * Default = [] (no channels shown until the user picks teams). */
  selectedTeamIds?: string[]
  /** How channel threads are downloaded. "single" = all threads in the window
   * rolled into one combined file (default); "per-thread" = one file per thread. */
  channelDownloadMode?: "single" | "per-thread"
}

export interface AppState {
  /** Schema version. 1 = legacy whole-container marks (bare chatId).
   * 2 = Phase 2 per-stream favorites: messages stream = bare `chatId`,
   * recordings stream = `chatId::rec`. Still a single `marks` string set,
   * so the additive union merge below works unchanged across versions.
   * 3 = adds `removedMarks` tombstones (see mergeStates) so an explicit
   * un-favorite survives being merged against a stale device's copy of
   * `marks` that still contains the removed id. A v1 or v2 state simply has
   * no removedMarks -> treated as empty; no separate v2->v3 migration step
   * is needed (only the existing v1->v2 per-stream migration still runs, in
   * main.ts, gated on the remote's own version). */
  version: 1 | 2 | 3
  updatedAt: string
  updatedBy: string
  /** Favorited stream IDs (a single merged string set):
   *   messages stream  -> bare `chatId`
   *   recordings stream -> `chatId::rec`
   * v1 states hold only bare chatIds (whole-container keeps); they are
   * migrated to favorite BOTH streams on first Phase 2 load. */
  marks: string[]
  /** Tombstones for `marks`: stream IDs (same key shape as `marks`) that have
   * been explicitly un-favorited. A removal is only ever expressed as an id's
   * ABSENCE from `marks` -- without a tombstone, a stale copy of `marks` held
   * by another device (or captured just inside the local save-debounce
   * window) would silently resurrect it on the next merge, and that
   * resurrection would then get written back to OneDrive. Cleared for a
   * given id the moment that id is favorited again, so a genuine re-favorite
   * still wins over an old tombstone. See mergeStates. */
  removedMarks?: string[]
  /** Chat IDs the user has ignored. Hidden from the default list view;
   * revealed only via the "Show ignored" filter toggle. Merged additively
   * like marks so ignores from one device are never silently dropped.
   * (Unlike marks, ignored has no tombstone -- see mergeStates.) */
  ignored?: string[]
  chatPrefs?: Record<string, ChatPrefs>
  recordingPrefs?: Record<string, RecordingPrefs>
  /** User-level preferences; sync across devices via this state blob. */
  userPrefs?: UserPrefs
}

async function getToken(
  msal: PublicClientApplication,
  scopes: string[],
): Promise<string> {
  const account = msal.getActiveAccount()
  if (!account) throw new Error("No active account — sign in first.")
  try {
    const r = await msal.acquireTokenSilent({ account, scopes })
    return r.accessToken
  } catch (err) {
    console.warn("Silent token acquisition failed; redirecting:", err)
    await msal.acquireTokenRedirect({ scopes })
    throw new Error("Redirecting for consent…")
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value)
}

function isStringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((entry) => typeof entry === "string")
}

/** Only an explicit Graph itemNotFound is absence, never a generic/proxy 404. */
async function isMissingItem(response: Response): Promise<boolean> {
  if (response.status !== 404) return false
  try {
    const body = await response.clone().json()
    return body?.error?.code === "itemNotFound"
  } catch {
    return false
  }
}

/** Resolve first, create only on confirmed absence. A racing creator must not
 * cause Graph to rename our folder or send us to a second settings location. */
async function resolveFolder(
  token: string,
  parentPath: string,
  name: string,
): Promise<string> {
  const path = `${parentPath}:/${name}`
  const headers = { Authorization: `Bearer ${token}` }
  let response = await fetch(`${GRAPH_BASE}${path}`, { headers })
  if (await isMissingItem(response)) {
    const childrenPath = `${parentPath}/children`
    response = await fetch(`${GRAPH_BASE}${childrenPath}`, {
      method: "POST",
      headers: { ...headers, "Content-Type": "application/json" },
      body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
    })
    if (response.status === 409) {
      response = await fetch(`${GRAPH_BASE}${path}`, { headers })
    } else if (!response.ok) {
      throw new Error(await oneDriveError(
        "Create state folder", "POST", childrenPath, response,
      ))
    }
  }
  if (!response.ok) {
    throw new Error(await oneDriveError(
      "Resolve state folder", "GET", path, response,
    ))
  }
  const folder: unknown = await response.json()
  if (!isRecord(folder) || typeof folder.id !== "string" || !folder.id.trim() ||
      !isRecord(folder.folder) || folder.file !== undefined) {
    throw new Error("Resolve state folder: Graph did not return a folder ID and folder type.")
  }
  return `/me/drive/items/${encodeURIComponent(folder.id)}`
}

async function resolveStatePath(token: string): Promise<string> {
  const root = await resolveFolder(token, "/me/drive/root", "m365-pull")
  const settings = await resolveFolder(token, root, "settings")
  return `${settings}:/state.json`
}

/** Reject unknown/corrupt state instead of letting a save replace it with local
 * defaults. Optional fields remain optional for the supported older schemas. */
function validateState(data: unknown): asserts data is AppState {
  const invalid = () => {
    throw new Error("Load state: unsupported or invalid state; remote state was not treated as empty.")
  }
  if (!isRecord(data)) return invalid()
  if ((data.version !== 1 && data.version !== 2 && data.version !== 3) ||
      typeof data.updatedAt !== "string" || !Number.isFinite(Date.parse(data.updatedAt)) ||
      typeof data.updatedBy !== "string" || !isStringArray(data.marks)) return invalid()
  for (const key of ["removedMarks", "ignored"]) {
    if (data[key] !== undefined && !isStringArray(data[key])) return invalid()
  }
  for (const key of ["chatPrefs", "recordingPrefs"]) {
    const prefs = data[key]
    if (prefs === undefined) continue
    if (!isRecord(prefs) || Object.values(prefs).some((value) =>
      !isRecord(value) || (value.lastSync !== undefined &&
        (typeof value.lastSync !== "string" || !Number.isFinite(Date.parse(value.lastSync)))),
    )) return invalid()
  }
  const prefs = data.userPrefs
  if (prefs === undefined) return
  if (!isRecord(prefs) ||
      (prefs.destination !== "browser" && prefs.destination !== "onedrive") ||
      typeof prefs.oneDriveFolder !== "string") return invalid()
  for (const key of [
    "markedInclude", "hideDownloaded", "recordingMarkedInclude", "includeMessages", "includeRecordings",
  ]) {
    if (prefs[key] !== undefined && typeof prefs[key] !== "boolean") return invalid()
  }
  if ((prefs.selectedTeamIds !== undefined && !isStringArray(prefs.selectedTeamIds)) ||
      (prefs.viewMode !== undefined && prefs.viewMode !== "grouped" && prefs.viewMode !== "flat") ||
      (prefs.channelDownloadMode !== undefined &&
        prefs.channelDownloadMode !== "single" && prefs.channelDownloadMode !== "per-thread")) return invalid()
  for (const key of ["recordingRange", "chatRange"]) {
    const range = prefs[key]
    if (range === undefined) continue
    if (!isRecord(range) || typeof range.kind !== "string" ||
        !["this-week", "last-7d", "last-30d", "since-last-download", "custom"].includes(range.kind) ||
        (range.customFrom !== undefined && typeof range.customFrom !== "string") ||
        (range.customTo !== undefined && typeof range.customTo !== "string")) return invalid()
  }
}

async function readState(token: string, path: string): Promise<AppState | null> {
  const response = await fetch(`${GRAPH_BASE}${path}`, {
    headers: { Authorization: `Bearer ${token}` },
  })
  if (await isMissingItem(response)) return null
  if (!response.ok) {
    throw new Error(await oneDriveError("Load state", "GET", path, response))
  }
  // Browser fetch cannot reliably follow an authenticated /content redirect
  // across origins. Use Graph's short-lived download URL without forwarding the
  // Graph bearer or cookies. Never log or persist this preauthenticated URL.
  let item: unknown
  try {
    item = await response.json()
  } catch {
    throw new Error("Load state: Graph did not return valid state metadata.")
  }
  const downloadUrl = isRecord(item) ? item["@microsoft.graph.downloadUrl"] : undefined
  if (typeof downloadUrl !== "string" || !/^https:\/\//i.test(downloadUrl)) {
    throw new Error("Load state: Graph did not return an HTTPS download URL.")
  }
  let data: unknown
  try {
    const content = await fetch(downloadUrl, { credentials: "omit" })
    if (!content.ok) throw new Error(`HTTP ${content.status}`)
    data = await content.json()
  } catch {
    // In particular, a download-host 404 is NOT an absent Graph state file.
    // Do not include the URL, content, or a fetch exception that may contain it.
    throw new Error("Load state: could not download state content; remote state was not treated as empty.")
  }
  validateState(data)
  return data
}

/** Load only the fixed settings location; a confirmed missing file is first run. */
export async function loadOneDriveState(
  msal: PublicClientApplication,
): Promise<AppState | null> {
  const key = accountKey(msal)
  const ready = successfulReads.get(msal) ?? new Set<string>()
  successfulReads.set(msal, ready)
  ready.delete(key)
  const token = await getToken(msal, SCOPES)
  const state = await readState(token, await resolveStatePath(token))
  if (accountKey(msal) !== key) {
    throw new Error("Load state: active account changed; load again before saving.")
  }
  ready.add(key)
  return state
}

/** Validate remote state before every save, then PUT the caller's explicit state.
 * The app owns initial pull/merge and v1 migration. Re-merging here would undo
 * explicit re-favorites and unhide. Existing state requires a successful load;
 * only a confirmed missing file may be initialized without one.
 * Writes retain the existing last-writer-wins behavior, not an atomic merge. */
export async function saveOneDriveState(
  msal: PublicClientApplication,
  state: AppState,
): Promise<void> {
  const key = accountKey(msal)
  const token = await getToken(msal, SCOPES)
  const statePath = await resolveStatePath(token)
  const remote = await readState(token, statePath)
  if (accountKey(msal) !== key) {
    throw new Error("Save state: active account changed; load again before saving.")
  }
  if (remote && !successfulReads.get(msal)?.has(key)) {
    throw new Error("Load state successfully for this account before saving existing state.")
  }
  const path = `${statePath}:/content`
  const response = await fetch(`${GRAPH_BASE}${path}`, {
    method: "PUT",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify(state, null, 2),
  })
  if (!response.ok) {
    throw new Error(await oneDriveError("Save state", "PUT", path, response))
  }
  const ready = successfulReads.get(msal) ?? new Set<string>()
  ready.add(key)
  successfulReads.set(msal, ready)
}

/** Merge two states. Marks use tombstone-based merge (remove-wins over a
 * stale copy, add-wins-on-refavorite — see below); ignored is still a plain
 * additive union; chatPrefs prefer the newer entry. */
export function mergeStates(
  local: AppState,
  remote: AppState | null,
): AppState {
  if (!remote) return local
  // Marks: tombstone merge, NOT a plain union. A removal is only ever
  // expressed as an id's ABSENCE from `marks` — so a stale copy of `marks`
  // held by the other side (a lagging device, or a copy captured just inside
  // the local save-debounce window) would otherwise silently resurrect it
  // right here, and that resurrection would then get written back to
  // OneDrive. `removedMarks` tracks every id that has been explicitly
  // un-favorited: union both sides' tombstones, then subtract them from the
  // unioned marks so a real removal always wins over a stale re-addition.
  // Re-favoriting an id clears it from `removedMarks` at the toggle site
  // (toggleFavoriteMessages/Recordings, toggleChatFavorite,
  // toggleChannelFavorite in main.ts), so a genuine re-favorite still wins
  // over an old tombstone once that clear has itself reached this side.
  const removed = new Set<string>([
    ...(local.removedMarks ?? []),
    ...(remote.removedMarks ?? []),
  ])
  const marks = new Set<string>(
    [...local.marks, ...remote.marks].filter((id) => !removed.has(id)),
  )
  // Ignored: union — additive like marks used to be (un-ignore is done
  // explicitly, never lost). No tombstone here; see AppState.ignored.
  const ignored = new Set<string>([...(local.ignored ?? []), ...(remote.ignored ?? [])])
  // chatPrefs: prefer whichever side has a more recent updatedAt
  const localTime = Date.parse(local.updatedAt) || 0
  const remoteTime = Date.parse(remote.updatedAt) || 0
  const newer = remoteTime > localTime ? remote : local
  const older = newer === local ? remote : local
  const chatPrefs: Record<string, ChatPrefs> = {
    ...(older.chatPrefs ?? {}),
    ...(newer.chatPrefs ?? {}),
  }
  // userPrefs: newer wins (single-row config, not additive)
  const userPrefs = newer.userPrefs ?? older.userPrefs
  // recordingPrefs: per-key spread, same shape as chatPrefs
  const recordingPrefs: Record<string, RecordingPrefs> = {
    ...(older.recordingPrefs ?? {}),
    ...(newer.recordingPrefs ?? {}),
  }
  return {
    // Carry-over fix: emit v3 so both the v1->v2 favorites migration guard
    // (fires once, not on every sync — a v1 stamp here re-triggered migration
    // each merge) and this merge's own removedMarks tombstones stay stable
    // across repeated merges.
    version: 3,
    updatedAt: new Date().toISOString(),
    updatedBy: local.updatedBy || remote.updatedBy,
    marks: [...marks].sort(),
    removedMarks: removed.size > 0 ? [...removed].sort() : undefined,
    ignored: ignored.size > 0 ? [...ignored].sort() : undefined,
    chatPrefs: Object.keys(chatPrefs).length > 0 ? chatPrefs : undefined,
    recordingPrefs:
      Object.keys(recordingPrefs).length > 0 ? recordingPrefs : undefined,
    userPrefs,
  }
}

/** Short, recognizable device identifier for the updatedBy field. */
export function deviceIdentifier(): string {
  const ua = navigator.userAgent
  const platform =
    /Windows/.test(ua) ? "Windows" :
    /Mac/.test(ua) ? "macOS" :
    /Linux/.test(ua) ? "Linux" :
    "Unknown"
  const browser =
    /Edg\//.test(ua) ? "Edge" :
    /Chrome\//.test(ua) ? "Chrome" :
    /Firefox\//.test(ua) ? "Firefox" :
    /Safari\//.test(ua) ? "Safari" :
    "Browser"
  return `${platform}/${browser}`
}
