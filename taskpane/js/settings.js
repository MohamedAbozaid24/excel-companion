/* Provider settings + modal wiring. */
"use strict";

var PROVIDERS = {
  local: {
    label: "Local server (Brilliance)",
    baseUrl: "https://localhost:8443/v1",
    defaultModel: "qwen4-35b-a3b-uncensored",
    style: "openai"
  },
  anthropic: {
    label: "Anthropic",
    baseUrl: "https://api.anthropic.com",
    defaultModel: "claude-sonnet-4-5",
    style: "anthropic"
  },
  openai: {
    label: "OpenAI",
    baseUrl: "https://api.openai.com/v1",
    defaultModel: "gpt-4o-mini",
    style: "openai"
  },
  custom: {
    label: "Custom (OpenAI-compatible)",
    baseUrl: "",
    defaultModel: "",
    style: "openai"
  }
};

var Settings = (function () {
  var KEY = "excelCompanion.settings.v2";

  function defaults() {
    return { provider: "local", baseUrl: PROVIDERS.local.baseUrl, model: PROVIDERS.local.defaultModel, apiKey: "none" };
  }

  function get() {
    var s = defaults();
    try {
      var raw = localStorage.getItem(KEY);
      if (raw) {
        var parsed = JSON.parse(raw);
        for (var k in s) if (parsed[k] !== undefined) s[k] = parsed[k];
      }
    } catch (e) { /* ignore */ }
    return s;
  }

  function save(s) {
    localStorage.setItem(KEY, JSON.stringify(s));
  }

  function open(onSaved) {
    var cur = get();
    var modal = document.getElementById("settingsModal");
    var sel = document.getElementById("providerSel");
    var baseUrl = document.getElementById("baseUrl");
    var model = document.getElementById("model");
    var apiKey = document.getElementById("apiKey");

    sel.value = cur.provider;
    baseUrl.value = cur.baseUrl;
    model.value = cur.model;
    apiKey.value = cur.apiKey;

    function applyPreset() {
      var p = PROVIDERS[sel.value] || PROVIDERS.custom;
      if (!baseUrl.dataset.touched) baseUrl.value = p.baseUrl;
      if (!model.dataset.touched) model.value = p.defaultModel;
    }
    sel.onchange = function () { baseUrl.dataset.touched = ""; model.dataset.touched = ""; applyPreset(); };
    baseUrl.oninput = function () { baseUrl.dataset.touched = "1"; };
    model.oninput = function () { model.dataset.touched = "1"; };

    function close() { modal.classList.add("hidden"); }

    document.getElementById("settingsCancel").onclick = close;
    document.getElementById("settingsSave").onclick = function () {
      save({
        provider: sel.value,
        baseUrl: (baseUrl.value || "").trim() || (PROVIDERS[sel.value] || PROVIDERS.custom).baseUrl,
        model: (model.value || "").trim() || (PROVIDERS[sel.value] || PROVIDERS.custom).defaultModel,
        apiKey: (apiKey.value || "").trim()
      });
      close();
      if (onSaved) onSaved(get());
    };

    baseUrl.dataset.touched = "";
    model.dataset.touched = "";
    modal.classList.remove("hidden");
  }

  return { get: get, save: save, open: open };
})();
