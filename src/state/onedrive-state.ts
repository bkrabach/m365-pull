import type { PublicClientApplication } from "@azure/msal-browser"
import { oneDriveError } from "../onedrive-error.js"

// State lives in the current registration's OneDrive app folder, whose name
// is chosen by Graph (not necessarily /Apps/m365-pull). The narrow
// Files.ReadWrite.AppFolder scope can ONLY read/write inside this folder —
// the rest of the user's OneDrive remains out of reach.

const GRAPH_BASE = "https://graph.microsoft.com/v1.0"
const APP_ROOT_PATH = "/me/drive/special/approot"
const SCOPES = ["Files.ReadWrite.AppFolder"]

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

/** Resolve the current app's folder before accessing children. Graph documents
 * this GET as provisioning the app folder on first access. Never guess a folder
 * name or fall back to another registration's state.
 * https://learn.microsoft.com/en-us/graph/onedrive-sharepoint-appfolder */
async function resolveStatePath(token: string): Promise<string> {
  const response = await fetch(`${GRAPH_BASE}${APP_ROOT_PATH}`, {
    headers: { Authorization: `Bearer ${token}` },
  })
  if (!response.ok) {
    throw new Error(await oneDriveError(
      "Resolve state app folder", "GET", APP_ROOT_PATH, response,
    ))
  }
  const folder = await response.json() as { id?: unknown; folder?: unknown }
  if (typeof folder.id !== "string" || !folder.id || !folder.folder) {
    throw new Error("Resolve state app folder: Graph did not return a folder ID.")
  }
  return `/me/drive/items/${encodeURIComponent(folder.id)}:/state.json`
}

/** Load state from OneDrive. Only a missing file in a resolved folder is first run. */
export async function loadOneDriveState(
  msal: PublicClientApplication,
): Promise<AppState | null> {
  const token = await getToken(msal, SCOPES)
  const path = await resolveStatePath(token)
  const response = await fetch(`${GRAPH_BASE}${path}`, {
    headers: { Authorization: `Bearer ${token}` },
  })
  if (response.status === 404) return null
  if (!response.ok) {
    throw new Error(await oneDriveError("Load state", "GET", path, response))
  }
  // Browser fetch cannot reliably follow an authenticated /content redirect
  // across origins. Use Graph's short-lived download URL without forwarding the
  // Graph bearer or cookies. Never log or persist this preauthenticated URL.
  const item = await response.json() as { "@microsoft.graph.downloadUrl"?: unknown }
  const downloadUrl = item["@microsoft.graph.downloadUrl"]
  if (typeof downloadUrl !== "string" || !/^https:\/\//i.test(downloadUrl)) {
    throw new Error("Load state: Graph did not return an HTTPS download URL.")
  }
  let data: AppState
  try {
    const content = await fetch(downloadUrl, { credentials: "omit" })
    if (!content.ok) throw new Error(`HTTP ${content.status}`)
    data = await content.json() as AppState
  } catch {
    // In particular, a download-host 404 is NOT an absent Graph state file.
    // Do not include the URL, content, or a fetch exception that may contain it.
    throw new Error("Load state: could not download state content; remote state was not treated as empty.")
  }
  // Accept v1 (legacy whole-container marks), v2 (per-stream favorites), and
  // v3 (adds removedMarks tombstones). v1 states are migrated in-app on load
  // (marks gain `chatId::rec` for any bare chatId) and written back as v2+;
  // v2 states simply have no removedMarks (treated as empty) -- no separate
  // migration step is needed for v3. Unknown future versions are treated as
  // empty so a newer client's schema is never silently corrupted by us.
  if (data.version !== 1 && data.version !== 2 && data.version !== 3) {
    console.warn(
      "Unknown state schema version; treating as empty:",
      data.version,
    )
    return null
  }
  return data
}

/** Save state to OneDrive. Overwrites unconditionally (last-writer-wins). */
export async function saveOneDriveState(
  msal: PublicClientApplication,
  state: AppState,
): Promise<void> {
  const token = await getToken(msal, SCOPES)
  const path = `${await resolveStatePath(token)}:/content`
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
