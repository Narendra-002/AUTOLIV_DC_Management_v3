/* Google Sheets Cloud Database Client (Incremental Sync + Auth + Permissions) */
(function () {
  const cfg = window.DC_CONFIG || {};
  const isConfigured = () => Boolean(cfg.SCRIPT_URL && /^https:\/\/script\.google\.com\//.test(cfg.SCRIPT_URL));

  async function apiGet(params = {}) {
    if (!isConfigured()) throw new Error("NOT_CONFIGURED");
    const url = new URL(cfg.SCRIPT_URL);
    url.searchParams.set("key", cfg.API_KEY);
    url.searchParams.set("t", String(Date.now()));
    Object.keys(params).forEach(k => {
      if (params[k]) url.searchParams.set(k, params[k]);
    });
    const res = await fetch(url.toString(), { redirect: "follow" });
    const json = await res.json();
    if (!json.ok) throw new Error(json.error || "API_ERROR");
    return json;
  }

  async function apiPost(payload) {
    if (!isConfigured()) throw new Error("NOT_CONFIGURED");
    const body = Object.assign({}, payload, { key: cfg.API_KEY });
    const res = await fetch(cfg.SCRIPT_URL, {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=utf-8" },
      body: JSON.stringify(body),
      redirect: "follow"
    });
    const json = await res.json();
    if (!json.ok) {
      const err = new Error(json.message || json.error || "API_ERROR");
      err.code = json.error;
      throw err;
    }
    return json;
  }

  window.SheetDB = {
    isConfigured,
    sync: (since) => apiGet(since ? { since } : {}),
    login: (username, password) => apiPost({ action: "login", username, password }),
    forgotPassword: (identifier) => apiPost({ action: "forgotPassword", identifier }),
    saveUser: (user) => apiPost({ action: "saveUser", user }),
    saveDc: (dc, createOnly = false) => apiPost({ action: "saveDc", dc, createOnly }),
    deleteDc: (dcNumber) => apiPost({ action: "deleteDc", dcNumber }),
    importDcs: (dcs) => apiPost({ action: "importDcs", dcs }),
    clearAllDcs: () => apiPost({ action: "clearAllDcs" }),
    savePart: (part) => apiPost({ action: "savePart", part }),
    deletePart: (partNumber) => apiPost({ action: "deletePart", partNumber }),
    saveSettings: (settingKey, value) => apiPost({ action: "saveSettings", settingKey, value })
  };
})();
