// Follow the existing dependency-free tests: compile the actual module with
// the installed tsc, then exercise it with Node's built-in assertions.
import { execFileSync } from "node:child_process"
import { mkdtempSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { pathToFileURL } from "node:url"
import assert from "node:assert/strict"

const outDir = mkdtempSync(join(tmpdir(), "m365-runtime-config-"))
const clientId = "11111111-2222-4333-8444-555555555555"
const tenantId = "aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee"
const valid = { AZURE_WEB_CLIENT_ID: clientId, AZURE_TENANT_ID: tenantId }
let passed = 0

try {
  execFileSync("node_modules/.bin/tsc", [
    "src/config.ts", "--outDir", outDir, "--module", "esnext",
    "--target", "es2022", "--strict",
  ], { stdio: "inherit" })
  writeFileSync(join(outDir, "package.json"), '{"type":"module"}')
  const { loadConfig } = await import(pathToFileURL(join(outDir, "config.js")).href)
  const json = (body) => async () => new Response(JSON.stringify(body))
  const check = async (name, test) => {
    await test()
    passed++
    console.log(`  ok    ${name}`)
  }

  await check("loads runtime IDs with same-origin credentials and no cache", async () => {
    assert.deepEqual(await loadConfig(async (url, options) => {
      assert.equal(url, "/ao-config.json")
      assert.equal(options.cache, "no-store")
      assert.equal(options.credentials, "same-origin")
      assert.equal(options.headers.Accept, "application/json")
      return new Response(JSON.stringify(valid))
    }), { clientId, tenantId })
  })
  await check("accepts uppercase GUIDs and ignores unrelated public settings", async () => {
    assert.deepEqual(await loadConfig(json({
      ...valid, AZURE_TENANT_ID: tenantId.toUpperCase(), DOCS_URL: "https://example.com",
    })), { clientId, tenantId: tenantId.toUpperCase() })
  })
  for (const status of [401, 403, 404, 500]) {
    await check(`rejects HTTP ${status} without falling back to build settings`, async () => {
      await assert.rejects(loadConfig(async () => new Response("", { status })), new RegExp(`HTTP ${status}`))
    })
  }
  await check("rejects HTML fallback and malformed JSON", async () => {
    for (const body of ["<!doctype html><div>Sign in</div>", "{"]) {
      await assert.rejects(loadConfig(async () => new Response(body)), /Expected JSON/)
    }
  })
  for (const body of [null, [], "not an object", 42]) {
    await check(`rejects non-object payload ${JSON.stringify(body)}`, async () => {
      await assert.rejects(loadConfig(json(body)), /runtime settings object/)
    })
  }
  for (const key of Object.keys(valid)) {
    for (const value of [undefined, "", 42, "common", "https://example.com", "00000000-0000-0000-0000-000000000000"]) {
      await check(`rejects invalid ${key}: ${String(value)}`, async () => {
        await assert.rejects(loadConfig(json({ ...valid, [key]: value })), new RegExp(key))
      })
    }
  }
  await check("propagates network failure instead of inventing settings", async () => {
    await assert.rejects(loadConfig(async () => { throw new Error("offline") }), /offline/)
  })
  console.log(`\n${passed} runtime-config checks passed.`)
} finally {
  rmSync(outDir, { recursive: true, force: true })
}