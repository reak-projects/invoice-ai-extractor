const DEFAULT_API_BASE_URL = "http://127.0.0.1:8000";

export function normalizeApiBaseUrl(configuredBaseUrl) {
  const configured =
    typeof configuredBaseUrl === "string" ? configuredBaseUrl.trim() : "";
  return (configured || DEFAULT_API_BASE_URL).replace(/\/+$/, "");
}

export function buildApiUrl(baseUrl, endpoint = "") {
  const normalizedBaseUrl = normalizeApiBaseUrl(baseUrl);
  const normalizedEndpoint = endpoint.replace(/^\/+/, "");
  return normalizedEndpoint
    ? `${normalizedBaseUrl}/${normalizedEndpoint}`
    : `${normalizedBaseUrl}/`;
}
