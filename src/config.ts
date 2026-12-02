// AO writes these public settings at container startup, not at build time.
// Local dev serves the same schema from an ignored public/ao-config.json.
export interface Config {
  clientId: string
  tenantId: string
}

export async function loadConfig(fetchConfig: typeof fetch = fetch): Promise<Config> {
  const response = await fetchConfig("/ao-config.json", {
    cache: "no-store",
    credentials: "same-origin",
    headers: { Accept: "application/json" },
  })
  if (!response.ok) {
    throw new Error(`Unable to load /ao-config.json (HTTP ${response.status}).`)
  }

  let data: unknown
  try {
    data = await response.json()
  } catch {
    throw new Error("Expected JSON runtime settings at /ao-config.json.")
  }
  if (typeof data !== "object" || data === null || Array.isArray(data)) {
    throw new Error("Expected a runtime settings object at /ao-config.json.")
  }

  const settings = data as Record<string, unknown>
  const identifier = (key: string): string => {
    const value = settings[key]
    if (
      typeof value !== "string" ||
      !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value) ||
      value === "00000000-0000-0000-0000-000000000000"
    ) {
      throw new Error(`Set a valid ${key} in /ao-config.json.`)
    }
    return value
  }

  return {
    clientId: identifier("AZURE_WEB_CLIENT_ID"),
    tenantId: identifier("AZURE_TENANT_ID"),
  }
}
