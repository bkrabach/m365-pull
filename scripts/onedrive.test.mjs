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
const appRoot = `${base}/me/drive/special/approot`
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
const metadata = () => json({ "@microsoft.graph.downloadUrl": downloadUrl })
const graphFailure = (status) => json({
  error: {
    code: "itemNotFound",
    message: "sensitive-server-message",
    innerError: { "request-id": "test-request-id" },
  },
}, status)
const msal = {
  getActiveAccount: () => ({ homeAccountId: "test-account" }),
  acquireTokenSilent: async ({ scopes }) => {
    calls.push({ scopes })
    return { accessToken: "test-token" }
  },
  acquireTokenRedirect: async () => assert.fail("Unexpected consent redirect"),
}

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
  await fn()
  passed++
  console.log(`  ok    ${name}`)
}
const requests = () => calls.filter((call) => call.url)
const assertNarrowScope = () =>
  assert.deepEqual(calls[0], { scopes: ["Files.ReadWrite.AppFolder"] })

try {
  execFileSync(join(repoRoot, "node_modules/.bin/tsc"), [
    "src/state/onedrive-state.ts", "src/destinations/onedrive.ts",
    "--outDir", outDir, "--module", "esnext",
    "--moduleResolution", "bundler", "--target", "es2022",
    "--strict", "--skipLibCheck",
  ], { cwd: repoRoot, stdio: "inherit" })
  writeFileSync(join(outDir, "package.json"), JSON.stringify({ type: "module" }))
  const { loadOneDriveState, saveOneDriveState } = await import(
    pathToFileURL(join(outDir, "state/onedrive-state.js")).href
  )
  const { saveTextToOneDrive } = await import(
    pathToFileURL(join(outDir, "destinations/onedrive.js")).href
  )
  const { oneDriveError } = await import(
    pathToFileURL(join(outDir, "onedrive-error.js")).href
  )
  console.warn = (...args) => warnings.push(args.join(" "))

  await check("resolves current app folder, then reads via a bearer-free download", async () => {
    const done = respond(folder(), metadata(), json(sample))
    assert.deepEqual(await loadOneDriveState(msal), sample)
    done()
    assertNarrowScope()
    assert.deepEqual(requests().map((call) => call.url), [
      appRoot, `${base}${statePath}`, downloadUrl,
    ])
    assert.equal(requests()[0].init.headers.Authorization, "Bearer test-token")
    assert.equal(requests()[1].init.headers.Authorization, "Bearer test-token")
    assert.deepEqual(requests()[2].init, { credentials: "omit" })
  })

  await check("only a missing state file after folder resolution is first use", async () => {
    const done = respond(folder(), graphFailure(404))
    assert.equal(await loadOneDriveState(msal), null)
    done()
    assert.equal(requests().length, 2)
  })

  for (const status of [401, 403, 404, 429, 500]) {
    await check(`app-folder ${status} rejects load and save without accessing a file`, async () => {
      for (const operation of [
        () => loadOneDriveState(msal),
        () => saveOneDriveState(msal, sample),
      ]) {
        calls = []
        const done = respond(graphFailure(status))
        await assert.rejects(operation, new RegExp(`Resolve state app folder:.*HTTP ${status}.*itemNotFound.*test-request-id`))
        done()
        assert.equal(requests().length, 1)
      }
    })
  }

  for (const value of [{}, { id: "" }, { id: "not-a-folder" }, { id: 1, folder: {} }]) {
    await check(`malformed app-folder metadata ${JSON.stringify(value)} stops writes`, async () => {
      const done = respond(json(value))
      await assert.rejects(() => saveOneDriveState(msal, sample), /Graph did not return a folder ID/)
      done()
      assert.equal(requests().length, 1)
    })
  }

  await check("state metadata errors preserve operation, code and request ID", async () => {
    const done = respond(folder(), graphFailure(403))
    await assert.rejects(() => loadOneDriveState(msal), (err) => {
      assert.match(err.message, /Load state: GET .*HTTP 403 \[itemNotFound\]/)
      assert.ok(!err.message.includes("sensitive-server-message"))
      return true
    })
    done()
  })

  for (const value of [{}, { "@microsoft.graph.downloadUrl": "http://insecure.test" }]) {
    await check("missing or insecure download URL fails without fetching content", async () => {
      const done = respond(folder(), json(value))
      await assert.rejects(() => loadOneDriveState(msal), /HTTPS download URL/)
      done()
    })
  }

  for (const failure of [
    graphFailure(404),
    new Error(`failed to fetch ${downloadUrl}`),
    new Response("not JSON"),
  ]) {
    await check("content failures do not become empty state or expose signed URLs", async () => {
      const done = respond(folder(), metadata(), failure)
      await assert.rejects(() => loadOneDriveState(msal), (err) => {
        assert.match(err.message, /could not download state content/)
        assert.ok(!err.message.includes(downloadUrl))
        return true
      })
      done()
    })
  }

  await check("save uses returned ID, unchanged payload and existing narrow scope", async () => {
    const done = respond(folder(), json({ id: "state" }, 201))
    await saveOneDriveState(msal, sample)
    done()
    assertNarrowScope()
    assert.equal(requests()[1].url, `${base}${statePath}:/content`)
    assert.deepEqual(requests()[1].init, {
      method: "PUT",
      headers: { Authorization: "Bearer test-token", "Content-Type": "application/json" },
      body: JSON.stringify(sample, null, 2),
    })
  })

  await check("state PUT failure is identified separately and never retried", async () => {
    const done = respond(folder(), graphFailure(404))
    await assert.rejects(() => saveOneDriveState(msal, sample), /Save state: PUT .*HTTP 404/)
    done()
    assert.equal(requests().length, 2)
  })

  await check("app-folder IDs are resolved afresh rather than shared between calls", async () => {
    const done = respond(folder(), json({}, 201), json({ id: "second", folder: {} }), json({}, 201))
    await saveOneDriveState(msal, sample)
    await saveOneDriveState(msal, sample)
    done()
    assert.equal(requests()[2].url, appRoot)
    assert.equal(requests()[3].url, `${base}/me/drive/items/second:/state.json:/content`)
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