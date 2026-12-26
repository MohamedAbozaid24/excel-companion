/* Chat controller: UI wiring + AI tool-call loop. */
"use strict";

var Chat = (function () {

  var SYSTEM_PROMPT = [
    "You are Excel Companion, an assistant embedded in Excel that acts on the user's workbook through tools.",
    "",
    "Rules:",
    "- Use tools to do the work; don't just explain. Prefer several small tool calls over one guess.",
    "- Before writing or transforming data you haven't seen, call readRange first.",
    "- Addresses use A1 notation. Omit \"sheet\" to mean the active sheet shown in the workbook context.",
    "- After destructive operations (clear, dedupe, sort, delete) briefly confirm what changed.",
    "- If a request is ambiguous, make a sensible choice and say what you chose; ask only when truly blocked.",
    "- Keep replies short. Reference cell ranges and sheet names concretely.",
    "- CSV text can be large; when importing user-pasted data use importCsv."
  ].join("\n");

  var MAX_ITERATIONS = 10;

  var chatEl, inputEl, sendBtn, bannerEl, statusEl;
  var history = [];       // normalized messages (OpenAI style)
  var busy = false;
  var excelReady = false;
  var pendingContext = null;

  /* ---------- rendering ---------- */

  function escapeHtml(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function mdLite(text) {
    var s = escapeHtml(text);
    s = s.replace(/```([\s\S]*?)```/g, function (m, code) {
      return "<pre><code>" + code.replace(/^\n|\n$/g, "") + "</code></pre>";
    });
    s = s.replace(/`([^`\n]+)`/g, "<code>$1</code>");
    s = s.replace(/\*\*([^*\n]+)\*\*/g, "<strong>$1</strong>");
    s = s.replace(/\n/g, "<br/>");
    return s;
  }

  function scrollBottom() { chatEl.scrollTop = chatEl.scrollHeight; }

  function addMsg(role, html) {
    var wrap = document.createElement("div");
    wrap.className = "msg " + role;
    var bubble = document.createElement("div");
    bubble.className = "bubble";
    bubble.innerHTML = html;
    wrap.appendChild(bubble);
    chatEl.appendChild(wrap);
    scrollBottom();
    return wrap;
  }

  function addActivity(text, isError) {
    var el = document.createElement("div");
    el.className = "activity" + (isError ? " err" : "");
    el.textContent = text;
    el.title = text;
    chatEl.appendChild(el);
    scrollBottom();
    return el;
  }

  function showTyping() {
    var el = document.createElement("div");
    el.className = "typing";
    el.textContent = "Working";
    chatEl.appendChild(el);
    scrollBottom();
    return el;
  }

  function banner(text, isError) {
    if (!text) { bannerEl.classList.add("hidden"); return; }
    bannerEl.textContent = text;
    bannerEl.className = "banner" + (isError ? " error" : "");
  }

  /* ---------- conversation loop ---------- */

  async function runLoop() {
    var typing = showTyping();
    try {
      for (var iter = 0; iter < MAX_ITERATIONS; iter++) {
        var settings = Settings.get();
        var sys = SYSTEM_PROMPT;
        if (pendingContext) sys += "\n\n# Current workbook context\n" + pendingContext;

        var result = await AIClient.send(settings, [{ role: "system", content: sys }].concat(history), Tools.schemas());

        if (result.toolCalls && result.toolCalls.length) {
          history.push({
            role: "assistant",
            content: result.text || "",
            tool_calls: result.toolCalls.map(function (tc) {
              return { id: tc.id, name: tc.name, arguments: JSON.stringify(tc.input || {}) };
            })
          });
          for (var i = 0; i < result.toolCalls.length; i++) {
            var tc = result.toolCalls[i];
            if (!excelReady) throw new Error("Not connected to Excel.");
            var out = await Tools.execute(tc.name, tc.input);
            var isErr = out.indexOf("ERROR:") === 0;
            history.push({ role: "tool", tool_call_id: tc.id, content: out, isError: isErr });
            var summary = out.split("\n")[0];
            if (summary.length > 90) summary = summary.slice(0, 90) + "\u2026";
            addActivity((isErr ? "\u2716 " : "\uD83D\uDD27 ") + tc.name + " \u2014 " + summary, isErr);
          }
          continue; // feed results back to the model
        }

        // Final text response
        if (result.text) {
          history.push({ role: "assistant", content: result.text });
          addMsg("assistant", mdLite(result.text));
        }
        return;
      }
      addActivity("\u26A0 Stopped after " + MAX_ITERATIONS + " tool rounds.", true);
    } catch (e) {
      banner(e && e.message ? e.message : String(e), true);
      addMsg("assistant", mdLite("**Error:** " + (e && e.message ? e.message : String(e))));
    } finally {
      typing.remove();
      busy = false;
      sendBtn.disabled = false;
      inputEl.focus();
    }
  }

  async function send() {
    var text = inputEl.value.trim();
    if (!text || busy) return;
    inputEl.value = "";
    inputEl.style.height = "";
    addMsg("user", mdLite(text));
    history.push({ role: "user", content: text });

    busy = true;
    sendBtn.disabled = true;
    banner("");

    // Refresh workbook context for this turn (best effort)
    pendingContext = null;
    if (excelReady) {
      try { pendingContext = await WorkbookContext.describe(); }
      catch (e) { banner("Could not read workbook state: " + e.message, true); }
    }

    await runLoop();
  }

  /* ---------- init ---------- */

  function autoGrow() {
    inputEl.style.height = "auto";
    inputEl.style.height = Math.min(inputEl.scrollHeight, 140) + "px";
  }

  function init() {
    chatEl = document.getElementById("chat");
    inputEl = document.getElementById("input");
    sendBtn = document.getElementById("sendBtn");
    bannerEl = document.getElementById("banner");
    statusEl = document.getElementById("hostStatus");

    sendBtn.onclick = send;
    inputEl.onkeydown = function (e) {
      if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); send(); }
    };
    inputEl.oninput = autoGrow;

    document.getElementById("settingsBtn").onclick = function () {
      Settings.open(function () { banner(""); });
    };

    if (!Settings.get().apiKey) {
      banner("No API key yet \u2014 open Settings (\u2699) to configure your AI provider.", false);
      Settings.open(function () { banner(""); inputEl.focus(); });
    }

    // Connect to Excel host
    if (typeof Office !== "undefined" && Office.onReady) {
      Office.onReady(function (info) {
        if (info && info.host === "Office") {
          statusEl.textContent = "standalone";
          banner("Running outside Excel \u2014 open this add-in from a workbook for full functionality.", true);
        } else {
          excelReady = true;
          statusEl.textContent = (info && info.platform) ? String(info.platform) : "Excel";
        }
      });
    } else {
      banner("Office.js not loaded \u2014 check your internet connection.", true);
    }

    inputEl.focus();
  }

  return { init: init };
})();

document.addEventListener("DOMContentLoaded", Chat.init);
