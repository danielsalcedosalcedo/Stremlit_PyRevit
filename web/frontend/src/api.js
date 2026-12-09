import { useEffect, useState } from "react";

export function url(path, params = {}) {
  const query = new URLSearchParams();
  for (const [key, value] of Object.entries(params)) {
    if (value === null || value === undefined || value === "") continue;
    for (const item of Array.isArray(value) ? value : [value]) query.append(key, item);
  }
  return `${path}?${query}`;
}

export function useApi(address) {
  const [state, setState] = useState({ data: null, error: null, loading: !!address });
  useEffect(() => {
    if (!address) return;
    const abort = new AbortController();
    setState((s) => ({ ...s, error: null, loading: true }));
    fetch(address, { signal: abort.signal })
      .then(async (response) => {
        if (!response.ok) {
          const body = await response.json().catch(() => ({}));
          throw new Error(body.detail || `Error ${response.status} del servidor`);
        }
        return response.json();
      })
      .then((data) => setState({ data, error: null, loading: false }))
      .catch((error) => {
        if (error.name !== "AbortError") setState({ data: null, error: error.message, loading: false });
      });
    return () => abort.abort();
  }, [address]);
  return state;
}

export const num = (value, decimals = 1) =>
  value === null || value === undefined
    ? "—"
    : value.toLocaleString("es-CL", { minimumFractionDigits: decimals, maximumFractionDigits: decimals });
