/** Keep OneDrive diagnostics useful without logging tokens, payloads, or raw
 * Graph response bodies. Callers supply only the Graph-relative request path. */
export async function oneDriveError(
  operation: string,
  method: "GET" | "PUT" | "POST",
  path: string,
  response: Response,
): Promise<string> {
  const safeIdentifier = (value: unknown): string | undefined =>
    typeof value === "string" && /^[a-zA-Z0-9_.-]{1,128}$/.test(value)
      ? value
      : undefined
  let code: string | undefined
  let requestId = safeIdentifier(response.headers.get("request-id"))
  try {
    const body = await response.json()
    code = safeIdentifier(body?.error?.code)
    requestId ??= safeIdentifier(body?.error?.innerError?.["request-id"])
  } catch {
    // HTML, an empty body, or malformed JSON must not hide the HTTP failure.
  }
  return `${operation}: ${method} ${path} — HTTP ${response.status}` +
    (code ? ` [${code}]` : "") +
    (requestId ? ` (request-id: ${requestId})` : "")
}