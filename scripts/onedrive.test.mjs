// Exercise the real compiled transports with synthetic Graph responses.
// No live tokens, browser state, OneDrive requests, or new test dependencies.
import { execFileSync } from "node:child_process"
import { mkdtempSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { dirname, join, resolve } from "node:path"
import { fileURLToPath, pathToFileURL } from "node:url"
import assert from "node:assert/strict"

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..")
const outDir = mkdtempSync(join(tmpdir(), "onedrive-test-"))
const originalFetch = globalThis.fetch
const originalWarn = console.warn
const base = "https://graph.microsoft.com/v1.0"
const rootPath = `${base}/me/drive/root:/m365-pull`
const rootItemPath = "/me/drive/items/root%2Fid%20with%20spaces"
const settingsPath = `${base}${rootItemPath}:/settings`
const statePath = "/me/drive/items/folder%2Fid%20with%20spaces:/state.json"
const downloadUrl = "https://download.example.test/state?secret=do-not-log"
const sample = {
  version: 3, updatedAt: "2026-12-01T00:00:00Z", updatedBy: "test",
  marks: ["chat"], removedMarks: ["removed"],
  userPrefs: { destination: "onedrive", oneDriveFolder: "/existing" },
}
let calls = []
let warnings = []
const json = (body, status = 200, headers = {}) =>
  new Response(JSON.stringify(body), {
    status, headers: { "Content-Type": "application/json", ...headers },
  })
const folder = () => json({ id: "folder/id with spaces", folder: {} })
const rootFolder = () => json({ id: "root/id with spaces", folder: {} })
const existingFolders = () => [rootFolder(), folder()]
const metadata = () => json({ "@microsoft.graph.downloadUrl": downloadUrl })
const graphFailure = (status, code = "itemNotFound") => json({
  error: {
    code,
    message: "sensitive-server-message",
    innerError: { "request-id": "test-request-id" },
  },
}, status)
const testAccount = { homeAccountId: "test-account", localAccountId: "local-account", tenantId: "tenant" }
const createMsal = (account = testAccount) => ({
  getActiveAccount: () => account,
  acquireTokenSilent: async ({ scopes }) => {
    calls.push({ scopes })
    return { accessToken: "test-token" }
  },
  acquireTokenRedirect: async () => assert.fail("Unexpected consent redirect"),
})
let msal

function respond(...responses) {
  globalThis.fetch = async (url, init = {}) => {
    calls.push({ url, init })
    assert.ok(responses.length, `Unexpected fetch: ${url}`)
    const response = responses.shift()
    if (response instanceof Error) throw response
    return response
  }
  return () => assert.equal(responses.length, 0, "Unused expected responses")
}

let passed = 0
async function check(name, fn) {
  calls = []
  warnings = []
  msal = createMsal()
  await fn()
  assert.ok(requests().every(({ url }) => !url.includes("/special/")),
    "State must never access app folders, including during failures")
  assert.ok(calls.filter((call) => call.scopes).every(({ scopes }) =>
    JSON.stringify(scopes) === JSON.stringify(["Files.ReadWrite"])),
    "State and archives must use the existing Files.ReadWrite scope")
  passed++
  console.log(`  ok    ${name}`)
}
const requests = () => calls.filter((call) => call.url)
const assertStateScope = () =>
  assert.deepEqual(calls[0], { scopes: ["Files.ReadWrite"] })
const assertNoWrites = () =>
  assert.ok(requests().every(({ init }) => !init.method || init.method === "GET"))

try {
  execFileSync(join(repoRoot, "node_modules/.bin/tsc"), [
    "src/state/onedrive-state.ts", "src/destinations/onedrive.ts",
    "--outDir", outDir, "--module", "esnext",
    "--moduleResolution", "bundler", "--target", "es2022",
    "--strict", "--skipLibCheck",
  ], { cwd: repoRoot, stdio: "inherit" })
  writeFileSync(join(outDir, "package.json"), JSON.stringify({ type: "module" }))
  const { loadOneDriveState, saveOneDriveState, mergeStates } = await import(
    pathToFileURL(join(outDir, "state/onedrive-state.js")).href
  )
  const { saveTextToOneDrive } = await import(
    pathToFileURL(join(outDir, "destinations/onedrive.js")).href
  )
  const { oneDriveError } = await import(
    pathToFileURL(join(outDir, "onedrive-error.js")).href
  )
  console.warn = (...args) => warnings.push(args.join(" "))

  async function initialLoad(client = msal, state = sample) {
    const done = respond(...existingFolders(), metadata(), json(state))
    const loaded = await loadOneDriveState(client)
    done()
    return loaded
  }

  // A small synthetic remote store lets regressions exercise load -> caller
  // merge/edit -> save -> reload, rather than merely asserting a PUT payload.
  function stateStore(initial) {
    let stored = structuredClone(initial)
    globalThis.fetch = async (url, init = {}) => {
      calls.push({ url, init })
      if (init.method === "PUT") {
        assert.equal(url, `${base}${statePath}:/content`)
        stored = JSON.parse(init.body)
        return json({ id: "state" })
      }
      assert.ok(!init.method || init.method === "GET")
      if (url === rootPath) return rootFolder()
      if (url === settingsPath) return folder()
      if (url === `${base}${statePath}`) return stored === null ? graphFailure(404) : metadata()
      if (url === downloadUrl) return json(stored)
      assert.fail(`Unexpected synthetic state request: ${url}`)
    }
    return { read: () => structuredClone(stored) }
  }

  await check("loads existing fixed-path state via a bearer- and cookie-free download", async () => {
    const done = respond(...existingFolders(), metadata(), json(sample))
    assert.deepEqual(await loadOneDriveState(msal), sample)
    done()
    assertStateScope()
    assert.deepEqual(requests().map((call) => call.url), [
      rootPath, settingsPath, `${base}${statePath}`, downloadUrl,
    ])
    for (const request of requests().slice(0, 3)) {
      assert.equal(request.init.headers.Authorization, "Bearer test-token")
    }
    assert.deepEqual(requests()[3].init, { credentials: "omit" })
    assertNoWrites()
  })

  await check("only itemNotFound state metadata after folder resolution is first use", async () => {
    const done = respond(...existingFolders(), graphFailure(404))
    assert.equal(await loadOneDriveState(msal), null)
    done()
    assert.equal(requests().length, 3)
    assertNoWrites()
  })

  for (const status of [401, 403, 429, 500]) {
    await check(`folder ${status} rejects load and save without creation or file access`, async () => {
      for (const atSettings of [false, true]) {
        for (const operation of [
          () => loadOneDriveState(msal),
          () => saveOneDriveState(msal, sample),
        ]) {
          calls = []
          const done = respond(...(atSettings ? [rootFolder()] : []), graphFailure(status))
          await assert.rejects(operation, new RegExp(`Resolve state folder:.*HTTP ${status}.*itemNotFound.*test-request-id`))
          done()
          assert.equal(requests().length, atSettings ? 2 : 1)
          assertNoWrites()
        }
      }
    })
  }

  for (const value of [
    null, [], {}, { id: "" }, { id: " ", folder: {} }, { id: "not-a-folder", file: {} },
    { id: 1, folder: {} }, { id: "bad", folder: true }, { id: "bad", folder: [] },
    { id: "bad", folder: {}, file: {} },
  ]) {
    await check(`folder metadata ${JSON.stringify(value)} fails closed at either level`, async () => {
      for (const atSettings of [false, true]) {
        calls = []
        const done = respond(...(atSettings ? [rootFolder()] : []), json(value))
        await assert.rejects(() => saveOneDriveState(msal, sample), /Graph did not return a folder ID and folder type/)
        done()
        assert.equal(requests().length, atSettings ? 2 : 1)
        assertNoWrites()
      }
    })
  }

  for (const failure of [
    () => graphFailure(404, "accessDenied"),
    () => json({}, 404),
    () => new Response("<html>missing</html>", { status: 404 }),
    () => new Response("not JSON"),
    () => new Error("network unavailable"),
  ]) {
    await check("non-itemNotFound 404, malformed metadata and network failures never create folders", async () => {
      for (const atSettings of [false, true]) {
        calls = []
        const done = respond(...(atSettings ? [rootFolder()] : []), failure())
        await assert.rejects(() => saveOneDriveState(msal, sample))
        done()
        assertNoWrites()
      }
    })
  }

  await check("confirmed missing ordinary folders are created under the default drive with fail-on-conflict", async () => {
    const done = respond(
      graphFailure(404), rootFolder(),
      graphFailure(404), folder(),
      graphFailure(404), json({ id: "state" }, 201),
    )
    await saveOneDriveState(msal, sample)
    done()
    assert.deepEqual(requests().map(({ url }) => url), [
      rootPath, `${base}/me/drive/root/children`,
      settingsPath, `${base}${rootItemPath}/children`,
      `${base}${statePath}`, `${base}${statePath}:/content`,
    ])
    for (const [index, name] of [[1, "m365-pull"], [3, "settings"]]) {
      assert.deepEqual(requests()[index].init, {
        method: "POST",
        headers: { Authorization: "Bearer test-token", "Content-Type": "application/json" },
        body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
      })
    }
  })

  await check("409 folder creation races re-read the same fixed name without renaming", async () => {
    const done = respond(
      graphFailure(404), graphFailure(409, "nameAlreadyExists"), rootFolder(),
      graphFailure(404), graphFailure(409, "nameAlreadyExists"), folder(),
      metadata(), json(sample),
    )
    assert.deepEqual(await loadOneDriveState(msal), sample)
    done()
    assert.deepEqual(requests().map(({ url }) => url), [
      rootPath, `${base}/me/drive/root/children`, rootPath,
      settingsPath, `${base}${rootItemPath}/children`, settingsPath,
      `${base}${statePath}`, downloadUrl,
    ])
    assert.equal(requests().filter(({ init }) => init.method === "POST").length, 2)
  })

  for (const failure of [
    () => graphFailure(403),
    () => graphFailure(429),
    () => graphFailure(500),
    () => new Error("creation network failure"),
    () => json({ id: "file-collision", file: {} }, 201),
    () => new Response("not JSON", { status: 201 }),
  ]) {
    await check("folder creation failures never fall back to a renamed or old folder", async () => {
      const done = respond(graphFailure(404), failure())
      await assert.rejects(() => saveOneDriveState(msal, sample))
      done()
      assert.equal(requests().length, 2)
      assert.equal(requests()[1].init.method, "POST")
    })
  }

  await check("folder POST errors retain safe diagnostics without raw Graph content", async () => {
    const done = respond(graphFailure(404), graphFailure(403, "accessDenied"))
    await assert.rejects(() => saveOneDriveState(msal, sample), (err) => {
      assert.match(err.message, /Create state folder: POST \/me\/drive\/root\/children.*HTTP 403 \[accessDenied\].*test-request-id/)
      assert.ok(!err.message.includes("sensitive-server-message"))
      return true
    })
    done()
  })

  for (const result of [
    () => graphFailure(404),
    () => json({ id: "file-collision", file: {} }),
  ]) {
    await check("409 re-read that is still missing or is a file stops without retry", async () => {
      const done = respond(graphFailure(404), graphFailure(409), result())
      await assert.rejects(() => saveOneDriveState(msal, sample))
      done()
      assert.deepEqual(requests().map(({ url }) => url), [
        rootPath, `${base}/me/drive/root/children`, rootPath,
      ])
    })
  }

  await check("state metadata errors preserve operation, code and request ID", async () => {
    const done = respond(...existingFolders(), graphFailure(403))
    await assert.rejects(() => loadOneDriveState(msal), (err) => {
      assert.match(err.message, /Load state: GET .*HTTP 403 \[itemNotFound\]/)
      assert.ok(!err.message.includes("sensitive-server-message"))
      return true
    })
    done()
  })

  for (const status of [401, 403, 429, 500]) {
    await check(`state metadata ${status} prevents PUT after either a successful or failed load`, async () => {
      await initialLoad()
      const done = respond(
        ...existingFolders(), graphFailure(status),
        ...existingFolders(), graphFailure(status),
        ...existingFolders(), graphFailure(status),
      )
      await assert.rejects(() => saveOneDriveState(msal, sample), /Load state: GET/)
      await assert.rejects(() => loadOneDriveState(msal), /Load state: GET/)
      await assert.rejects(() => saveOneDriveState(msal, sample), /Load state: GET/)
      done()
      assertNoWrites()
    })
  }

  for (const failure of [
    () => graphFailure(404, "accessDenied"),
    () => new Response("not JSON", { status: 404 }),
    () => new Error("metadata network failure"),
  ]) {
    await check("generic metadata 404 or network errors are not initial state", async () => {
      const done = respond(...existingFolders(), failure())
      await assert.rejects(() => saveOneDriveState(msal, sample))
      done()
      assertNoWrites()
    })
  }

  await check("malformed state metadata fails without reflecting a signed URL", async () => {
    const done = respond(...existingFolders(), new Response(`${downloadUrl} is not JSON`))
    await assert.rejects(() => saveOneDriveState(msal, sample), (err) => {
      assert.match(err.message, /Graph did not return valid state metadata/)
      assert.ok(!err.message.includes(downloadUrl))
      return true
    })
    done()
    assertNoWrites()
  })

  for (const value of [
    null, {}, { "@microsoft.graph.downloadUrl": "http://insecure.test" },
  ]) {
    await check("missing or insecure download URL stops both loading and saving", async () => {
      for (const operation of [
        () => loadOneDriveState(msal),
        () => saveOneDriveState(msal, sample),
      ]) {
        await initialLoad()
        calls = []
        const done = respond(...existingFolders(), json(value))
        await assert.rejects(operation, /HTTPS download URL/)
        done()
        assertNoWrites()
      }
    })
  }

  for (const failure of [
    () => graphFailure(404),
    () => graphFailure(403),
    () => graphFailure(500),
    () => new Error(`failed to fetch ${downloadUrl}`),
    () => new Response("not JSON"),
  ]) {
    await check("content failures prevent overwrites and do not expose signed URLs", async () => {
      for (const operation of [
        () => loadOneDriveState(msal),
        () => saveOneDriveState(msal, sample),
      ]) {
        await initialLoad()
        calls = []
        const done = respond(...existingFolders(), metadata(), failure())
        await assert.rejects(operation, (err) => {
          assert.match(err.message, /could not download state content/)
          assert.ok(!err.message.includes(downloadUrl))
          return true
        })
        done()
        assertNoWrites()
        assert.equal(warnings.length, 0)
      }
    })
  }

  for (const value of [
    null, [], {}, { ...sample, version: 4 }, { ...sample, version: "3" },
    { ...sample, marks: undefined }, { ...sample, marks: "chat" }, { ...sample, marks: [null] },
    { ...sample, updatedAt: undefined }, { ...sample, updatedAt: "not a date" },
    { ...sample, updatedBy: undefined }, { ...sample, removedMarks: "removed" },
    { ...sample, ignored: [1] }, { ...sample, chatPrefs: [] },
    { ...sample, chatPrefs: { chat: null } },
    { ...sample, recordingPrefs: { chat: { lastSync: false } } },
    { ...sample, userPrefs: null }, { ...sample, userPrefs: {} },
    { ...sample, userPrefs: { ...sample.userPrefs, destination: "elsewhere" } },
    { ...sample, userPrefs: { ...sample.userPrefs, oneDriveFolder: 1 } },
    { ...sample, userPrefs: { ...sample.userPrefs, includeMessages: "true" } },
    { ...sample, userPrefs: { ...sample.userPrefs, selectedTeamIds: "team" } },
    { ...sample, userPrefs: { ...sample.userPrefs, chatRange: { kind: "everything" } } },
    { ...sample, userPrefs: { ...sample.userPrefs, chatRange: { kind: ["last-7d"] } } },
    { ...sample, userPrefs: { ...sample.userPrefs, viewMode: "other" } },
    { ...sample, userPrefs: { ...sample.userPrefs, channelDownloadMode: "other" } },
  ]) {
    await check("unknown versions and invalid state structures cannot be loaded or overwritten", async () => {
      for (const operation of [
        () => loadOneDriveState(msal),
        () => saveOneDriveState(msal, sample),
      ]) {
        await initialLoad()
        calls = []
        const done = respond(...existingFolders(), metadata(), json(value))
        await assert.rejects(operation, /unsupported or invalid state/)
        done()
        assertNoWrites()
      }
    })
  }

  for (const version of [1, 2, 3]) {
    await check(`supported v${version} state loads intact without requiring optional fields`, async () => {
      const state = { version, updatedAt: sample.updatedAt, updatedBy: "legacy", marks: ["legacy"] }
      const done = respond(...existingFolders(), metadata(), json(state))
      assert.deepEqual(await loadOneDriveState(msal), state)
      done()
      assertNoWrites()
    })
  }

  await check("all supported optional preferences load without being changed", async () => {
    const state = {
      ...sample, ignored: ["ignored"], chatPrefs: { chat: { lastSync: sample.updatedAt } },
      recordingPrefs: { recording: { lastSync: sample.updatedAt } },
      userPrefs: {
        ...sample.userPrefs, markedInclude: false, hideDownloaded: true,
        recordingMarkedInclude: true, includeMessages: false, includeRecordings: true,
        selectedTeamIds: ["team"], viewMode: "grouped", channelDownloadMode: "per-thread",
        chatRange: { kind: "custom", customFrom: "2026-11-01", customTo: "2026-12-01" },
        recordingRange: { kind: "since-last-download" },
      },
    }
    const done = respond(...existingFolders(), metadata(), json(state))
    assert.deepEqual(await loadOneDriveState(msal), state)
    done()
    assertNoWrites()
  })

  await check("confirmed missing state alone permits an initial PUT of the local payload", async () => {
    const done = respond(...existingFolders(), graphFailure(404), json({ id: "state" }, 201))
    await saveOneDriveState(msal, sample)
    done()
    assertStateScope()
    assert.equal(requests()[3].url, `${base}${statePath}:/content`)
    assert.deepEqual(requests()[3].init, {
      method: "PUT",
      headers: { Authorization: "Bearer test-token", "Content-Type": "application/json" },
      body: JSON.stringify(sample, null, 2),
    })
  })

  await check("initial caller pull/merge preserves remote favorites and preferences; save writes that result unchanged", async () => {
    const local = {
      ...sample, marks: ["local", "stale"], ignored: ["ignored-local"],
      chatPrefs: { local: { lastSync: "2026-11-01" }, shared: { lastSync: "2026-11-01" } },
      recordingPrefs: { local: { lastSync: "2026-11-01" } },
    }
    const remote = {
      ...sample, updatedAt: "2026-12-02T00:00:00Z", marks: ["remote", "removed"],
      removedMarks: ["stale"], ignored: ["ignored-remote"],
      chatPrefs: { remote: { lastSync: "2026-12-02" }, shared: { lastSync: "2026-12-02" } },
      recordingPrefs: { remote: { lastSync: "2026-12-02" } },
      userPrefs: { destination: "browser", oneDriveFolder: "/elsewhere", markedInclude: false },
    }
    const store = stateStore(remote)
    const merged = mergeStates(local, await loadOneDriveState(msal))
    await saveOneDriveState(msal, merged)
    const saved = store.read()
    assert.deepEqual(saved, JSON.parse(JSON.stringify(merged)))
    assert.equal(saved.version, 3)
    assert.deepEqual(saved.marks, ["local", "remote"])
    assert.deepEqual(saved.removedMarks, ["removed", "stale"])
    assert.deepEqual(saved.ignored, ["ignored-local", "ignored-remote"])
    assert.deepEqual(saved.chatPrefs, { ...local.chatPrefs, ...remote.chatPrefs })
    assert.deepEqual(saved.recordingPrefs, { ...local.recordingPrefs, ...remote.recordingPrefs })
    assert.deepEqual(saved.userPrefs, remote.userPrefs)
    assert.ok(Number.isFinite(Date.parse(saved.updatedAt)))
    assert.equal(saved.updatedBy, local.updatedBy)
    assert.deepEqual(local.marks, ["local", "stale"], "Do not mutate caller state")
  })

  await check("newer local preferences retain the existing merge precedence", async () => {
    const local = { ...sample, updatedAt: "2026-12-02T00:00:00Z" }
    const remote = { ...sample, marks: ["remote"], userPrefs: { destination: "browser", oneDriveFolder: "/old" } }
    const store = stateStore(remote)
    const merged = mergeStates(local, await loadOneDriveState(msal))
    await saveOneDriveState(msal, merged)
    const saved = store.read()
    assert.deepEqual(saved.userPrefs, local.userPrefs)
    assert.deepEqual(saved.marks, ["chat", "remote"])
  })

  await check("confirmed missing state saves the exact caller schema without transport migration", async () => {
    const local = { version: 1, updatedAt: sample.updatedAt, updatedBy: "legacy", marks: ["legacy"] }
    const done = respond(...existingFolders(), graphFailure(404), json({ id: "state" }, 201))
    await saveOneDriveState(msal, local)
    done()
    const saved = JSON.parse(requests()[3].init.body)
    assert.deepEqual(saved, local)
    assert.deepEqual(local.marks, ["legacy"])
  })

  await check("loaded favorites can be unfavorited, re-favorited and reloaded without a stale remote tombstone winning", async () => {
    const store = stateStore({ ...sample, marks: ["favorite"], removedMarks: [] })
    const emptyLocal = { ...sample, marks: [], removedMarks: [] }
    let state = mergeStates(emptyLocal, await loadOneDriveState(msal))
    assert.deepEqual(state.marks, ["favorite"])
    state = { ...state, marks: [], removedMarks: ["favorite"] }
    await saveOneDriveState(msal, state)
    assert.deepEqual(store.read().marks, [])
    assert.deepEqual(store.read().removedMarks, ["favorite"])
    state = { ...state, marks: ["favorite"], removedMarks: [] }
    await saveOneDriveState(msal, state)
    assert.deepEqual(store.read().marks, ["favorite"])
    assert.deepEqual(store.read().removedMarks, [])
    const reloaded = await loadOneDriveState(createMsal())
    assert.deepEqual(reloaded.marks, ["favorite"])
    assert.deepEqual(reloaded.removedMarks, [])
  })

  await check("unhide and clear-hidden persist instead of unioning old ignored IDs back into saves", async () => {
    const store = stateStore({ ...sample, ignored: ["one", "two"] })
    let state = mergeStates({ ...sample, ignored: [] }, await loadOneDriveState(msal))
    state = { ...state, ignored: ["two"] }
    await saveOneDriveState(msal, state)
    assert.deepEqual(store.read().ignored, ["two"])
    assert.deepEqual((await loadOneDriveState(msal)).ignored, ["two"])
    state = { ...state, ignored: [] }
    await saveOneDriveState(msal, state)
    assert.deepEqual(store.read().ignored, [])
    assert.deepEqual((await loadOneDriveState(createMsal())).ignored, [])
  })

  await check("hiding a favorited item removes its favorite and does not resurrect it on save/reload", async () => {
    const store = stateStore({ ...sample, marks: ["favorite"], removedMarks: [], ignored: [] })
    const loaded = mergeStates({ ...sample, marks: [], removedMarks: [] }, await loadOneDriveState(msal))
    const hidden = { ...loaded, marks: [], removedMarks: ["favorite"], ignored: ["favorite"] }
    await saveOneDriveState(msal, hidden)
    assert.deepEqual(store.read(), JSON.parse(JSON.stringify(hidden)))
    const reloaded = await loadOneDriveState(createMsal())
    assert.deepEqual(reloaded.marks, [])
    assert.deepEqual(reloaded.ignored, ["favorite"])
  })

  await check("existing remote state without a successful initial load is not overwritten", async () => {
    const done = respond(...existingFolders(), metadata(), json(sample))
    await assert.rejects(() => saveOneDriveState(msal, { ...sample, marks: [] }), /Load .* before saving/)
    done()
    assertNoWrites()
  })

  await check("a save's own successful validation read does not authorize a later save", async () => {
    const store = stateStore(sample)
    for (let attempt = 0; attempt < 2; attempt++) {
      await assert.rejects(() => saveOneDriveState(msal, sample), /Load .* before saving/)
    }
    assert.deepEqual(store.read(), sample)
    assertNoWrites()
  })

  await check("failed initial load cannot authorize writes when the remote later recovers", async () => {
    const failed = respond(...existingFolders(), graphFailure(403))
    await assert.rejects(() => loadOneDriveState(msal), /HTTP 403/)
    failed()
    const store = stateStore(sample)
    await assert.rejects(() => saveOneDriveState(msal, { ...sample, marks: [] }), /Load .* before saving/)
    assertNoWrites()
    await loadOneDriveState(msal)
    const edited = { ...sample, marks: ["after-successful-load"] }
    await saveOneDriveState(msal, edited)
    assert.deepEqual(store.read(), edited)
  })

  await check("a new failed load revokes an earlier successful load for that account", async () => {
    await initialLoad()
    const failed = respond(...existingFolders(), metadata(), new Response("bad JSON"))
    await assert.rejects(() => loadOneDriveState(msal), /could not download state content/)
    failed()
    const store = stateStore(sample)
    await assert.rejects(() => saveOneDriveState(msal, { ...sample, marks: [] }), /Load .* before saving/)
    assert.deepEqual(store.read(), sample)
    assertNoWrites()
  })

  await check("load clears readiness before token acquisition, including consent failure", async () => {
    let failToken = false
    const client = {
      ...msal,
      acquireTokenSilent: async (request) => {
        if (failToken) throw new Error("consent required")
        return msal.acquireTokenSilent(request)
      },
      acquireTokenRedirect: async () => {},
    }
    await initialLoad(client)
    failToken = true
    const noFetch = respond()
    await assert.rejects(() => loadOneDriveState(client), /Redirecting for consent/)
    noFetch()
    failToken = false
    const store = stateStore(sample)
    await assert.rejects(() => saveOneDriveState(client, sample), /Load .* before saving/)
    assert.deepEqual(store.read(), sample)
    assertNoWrites()
  })

  for (const field of ["homeAccountId", "localAccountId", "tenantId"]) {
    await check(`changing ${field} on the same MSAL instance requires that account's own load`, async () => {
      let account = { ...testAccount }
      const client = { ...msal, getActiveAccount: () => account }
      const store = stateStore(sample)
      await loadOneDriveState(client)
      account = { ...account, [field]: "different" }
      await assert.rejects(() => saveOneDriveState(client, sample), /Load .* before saving/)
      assertNoWrites()
      await loadOneDriveState(client)
      const edited = { ...sample, marks: [`${field}-favorite`] }
      await saveOneDriveState(client, edited)
      assert.deepEqual(store.read(), edited)
    })
  }

  await check("a distinct MSAL instance cannot reuse another instance's successful account load", async () => {
    const store = stateStore(sample)
    await loadOneDriveState(msal)
    const otherClient = createMsal()
    await assert.rejects(() => saveOneDriveState(otherClient, sample), /Load .* before saving/)
    assertNoWrites()
    await loadOneDriveState(otherClient)
    await saveOneDriveState(otherClient, { ...sample, marks: ["other-instance"] })
    assert.deepEqual(store.read().marks, ["other-instance"])
  })

  for (const operation of ["load", "save"]) {
    await check(`account changes during ${operation} do not authorize a different account or PUT`, async () => {
      let account = { ...testAccount }
      const client = { ...msal, getActiveAccount: () => account }
      await initialLoad(client)
      calls = []
      stateStore(sample)
      const fetchStore = globalThis.fetch
      globalThis.fetch = async (url, init) => {
        const response = await fetchStore(url, init)
        if (url === downloadUrl) account = { ...account, tenantId: "changed-during-read" }
        return response
      }
      const run = operation === "load"
        ? () => loadOneDriveState(client)
        : () => saveOneDriveState(client, sample)
      await assert.rejects(run, /active account changed/)
      stateStore(sample)
      await assert.rejects(() => saveOneDriveState(client, sample), /Load .* before saving/)
      assertNoWrites()
    })
  }

  await check("no active account blocks load and save before token or Graph access", async () => {
    const signedOut = createMsal(null)
    const done = respond()
    await assert.rejects(() => loadOneDriveState(signedOut), /No active account/)
    await assert.rejects(() => saveOneDriveState(signedOut, sample), /No active account/)
    done()
    assert.equal(calls.length, 0)
  })

  await check("a successful missing-file initial PUT permits subsequent saves of explicit edits", async () => {
    const store = stateStore(null)
    await saveOneDriveState(msal, sample)
    assert.deepEqual(store.read(), sample)
    const edited = { ...sample, marks: [], removedMarks: ["chat"] }
    await saveOneDriveState(msal, edited)
    assert.deepEqual(store.read(), edited)
  })

  await check("a failed initial PUT does not authorize writing an existing file on retry", async () => {
    const failed = respond(...existingFolders(), graphFailure(404), graphFailure(500))
    await assert.rejects(() => saveOneDriveState(msal, sample), /Save state: PUT .*HTTP 500/)
    failed()
    calls = []
    const store = stateStore(sample)
    await assert.rejects(() => saveOneDriveState(msal, { ...sample, marks: [] }), /Load .* before saving/)
    assert.deepEqual(store.read(), sample)
    assertNoWrites()
  })

  await check("state PUT failure is identified separately and never retried", async () => {
    const done = respond(...existingFolders(), graphFailure(404), graphFailure(404))
    await assert.rejects(() => saveOneDriveState(msal, sample), /Save state: PUT .*HTTP 404/)
    done()
    assert.equal(requests().length, 4)
  })

  await check("registration rotation retains fixed lookup paths without registration-derived caching", async () => {
    const rotated = (clientId, displayName) => ({
      ...msal,
      getConfiguration: () => ({ auth: { clientId, displayName } }),
    })
    const done = respond(
      ...existingFolders(), metadata(), json(sample),
      ...existingFolders(), metadata(), json(sample),
    )
    assert.deepEqual(await loadOneDriveState(rotated("old-client", "app - 09/16/2026")), sample)
    assert.deepEqual(await loadOneDriveState(rotated("new-client", "app - 12/16/2026")), sample)
    done()
    assert.deepEqual(requests().slice(0, 4).map(({ url }) => url),
      requests().slice(4).map(({ url }) => url))
    assert.equal(requests()[4].url, rootPath)
  })

  await check("folder IDs resolve afresh and state ignores archive destination preferences", async () => {
    const done = respond(
      ...existingFolders(), graphFailure(404), json({}, 201),
      rootFolder(), json({ id: "second", folder: {} }), graphFailure(404), json({}, 201),
    )
    await saveOneDriveState(msal, sample)
    await saveOneDriveState(msal, { ...sample, userPrefs: { destination: "browser", oneDriveFolder: "/new-archive" } })
    done()
    assert.equal(requests()[4].url, rootPath)
    assert.equal(requests()[5].url, settingsPath)
    assert.equal(requests()[6].url, `${base}/me/drive/items/second:/state.json`)
    assert.equal(requests()[7].url, `${base}/me/drive/items/second:/state.json:/content`)
  })

  await check("archive PUT failure retains path, Graph code and request ID without raw body", async () => {
    const done = respond(graphFailure(404))
    const result = await saveTextToOneDrive(msal, "/existing/a #.md", "archive-text", "text/markdown")
    done()
    assert.equal(result.saved, false)
    assert.deepEqual(calls[0], { scopes: ["Files.ReadWrite"] })
    assert.match(result.reason, /Archive upload: PUT \/me\/drive\/root:\/existing\/a%20%23.md:\/content.*HTTP 404 \[itemNotFound\].*test-request-id/)
    assert.ok(!result.reason.includes("sensitive-server-message"))
    assert.ok(!result.reason.includes("archive-text"))
    assert.equal(warnings.length, 0)
    assert.equal(requests().length, 1)
  })

  await check("successful archive path and content stay unchanged", async () => {
    const done = respond(json({ name: "a.md", webUrl: "https://onedrive.example.test/a" }, 201))
    const result = await saveTextToOneDrive(msal, "/existing/a.md", "archive-text", "text/markdown")
    done()
    assert.equal(result.saved, true)
    assert.equal(result.path, "/existing/a.md")
    assert.equal(requests()[0].init.body, "archive-text")
    assert.equal(warnings.length, 0)
  })

  await check("non-JSON errors retain HTTP status without reflecting raw content", async () => {
    const message = await oneDriveError("Test", "GET", "/test", new Response("<html>private</html>", { status: 503 }))
    assert.equal(message, "Test: GET /test — HTTP 503")
  })

  await check("header request ID wins and unsafe diagnostic fields are discarded", async () => {
    const message = await oneDriveError("Test", "GET", "/test", json({
      error: { code: "bad\nvalue", innerError: { "request-id": "body-id" } },
    }, 400, { "request-id": "header-id" }))
    assert.equal(message, "Test: GET /test — HTTP 400 (request-id: header-id)")
  })
} finally {
  globalThis.fetch = originalFetch
  console.warn = originalWarn
  rmSync(outDir, { recursive: true, force: true })
}

console.log(`\n${passed} OneDrive transport checks passed (synthetic responses; not live Graph verification).`)