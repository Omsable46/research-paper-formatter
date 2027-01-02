const BROWSER_API_BASE = "/api";

let backendBasePromise;
let backendConfigPromise;

export function getBackendConfig() {
  if (!backendConfigPromise) {
    const invoke = window.__TAURI__?.core?.invoke;
    backendConfigPromise = invoke
      ? invoke("backend_config").then((config) => ({
          baseUrl: config.baseUrl.replace(/\/$/, ""),
          sessionToken: config.sessionToken,
        }))
      : Promise.resolve({ baseUrl: BROWSER_API_BASE, sessionToken: null });
  }
  return backendConfigPromise;
}

export async function getBackendBase() {
  return (await getBackendConfig()).baseUrl;
}

export async function backendFetch(path, options) {
  const config = await getBackendConfig();
  const headers = new Headers(options?.headers);
  if (config.sessionToken) headers.set("X-RPF-Session", config.sessionToken);
  const url = `${config.baseUrl}${path.startsWith("/") ? path : `/${path}`}`;
  return fetch(url, { ...options, headers });
}

export async function backendLink(path) {
  const config = await getBackendConfig();
  const url = `${config.baseUrl}${path.startsWith("/") ? path : `/${path}`}`;
  if (!config.sessionToken) return url;
  const separator = url.includes("?") ? "&" : "?";
  return `${url}${separator}session=${encodeURIComponent(config.sessionToken)}`;
}

