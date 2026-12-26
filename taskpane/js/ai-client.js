/* Provider-agnostic chat client.
 * Internal message format (OpenAI style):
 *   { role: "system"|"user", content: string }
 *   { role: "assistant", content: string, tool_calls: [{ id, name, arguments }] }  // arguments = JSON string
 *   { role: "tool", tool_call_id, content, isError? }
 * send() returns { text: string, toolCalls: [{ id, name, input }] }.
 */
"use strict";

var AIClient = (function () {

  function styleOf(settings) {
    return (PROVIDERS[settings.provider] || PROVIDERS.custom).style;
  }

  async function errText(res) {
    var msg = "HTTP " + res.status;
    try {
      var j = await res.json();
      if (j.error && j.error.message) msg = j.error.message;
      else if (j.message) msg = j.message;
    } catch (e) { /* ignore */ }
    return msg;
  }

  function doFetch(url, opts) {
    return fetch(url, opts).catch(function (e) {
      throw new Error("Could not reach " + url + " (" + ((e && e.message) || e) + ") — check the Base URL in Settings, or that the endpoint allows browser (CORS) calls.");
    });
  }

  function toolSchemas(tools) {
    return tools.map(function (t) {
      return { type: "function", function: { name: t.name, description: t.description, parameters: t.parameters } };
    });
  }

  /* ---------- OpenAI-compatible ---------- */

  async function callOpenAI(settings, messages, tools) {
    var body = {
      model: settings.model,
      max_tokens: 2048,
      messages: messages.map(function (m) {
        if (m.role === "assistant") {
          var out = { role: "assistant", content: m.content || null };
          if (m.tool_calls && m.tool_calls.length) {
            out.tool_calls = m.tool_calls.map(function (tc) {
              return { id: tc.id, type: "function", function: { name: tc.name, arguments: tc.arguments || "{}" } };
            });
          }
          return out;
        }
        if (m.role === "tool") {
          return { role: "tool", tool_call_id: m.tool_call_id, content: String(m.content) };
        }
        return { role: m.role, content: m.content };
      })
    };
    if (tools && tools.length) body.tools = toolSchemas(tools);

    var res = await doFetch(settings.baseUrl.replace(/\/$/, "") + "/chat/completions", {
      method: "POST",
      headers: { "Content-Type": "application/json", "Authorization": "Bearer " + settings.apiKey },
      body: JSON.stringify(body)
    });
    if (!res.ok) throw new Error(await errText(res));
    var data = await res.json();
    var msg = (data.choices && data.choices[0] && data.choices[0].message) || {};
    return {
      text: msg.content || "",
      toolCalls: (msg.tool_calls || []).map(function (tc) {
        var input = {};
        try { input = JSON.parse(tc.function.arguments || "{}"); } catch (e) { /* keep {} */ }
        return { id: tc.id, name: tc.function.name, input: input };
      })
    };
  }

  /* ---------- Anthropic ---------- */

  function toAnthropic(messages) {
    var system = [];
    var out = [];
    messages.forEach(function (m) {
      if (m.role === "system") { system.push(m.content); return; }
      if (m.role === "user") { out.push({ role: "user", content: [{ type: "text", text: m.content }] }); return; }
      if (m.role === "assistant") {
        var blocks = [];
        if (m.content) blocks.push({ type: "text", text: m.content });
        (m.tool_calls || []).forEach(function (tc) {
          var input = {};
          try { input = JSON.parse(tc.arguments || "{}"); } catch (e) { /* keep {} */ }
          blocks.push({ type: "tool_use", id: tc.id, name: tc.name, input: input });
        });
        out.push({ role: "assistant", content: blocks });
        return;
      }
      if (m.role === "tool") {
        var block = { type: "tool_result", tool_use_id: m.tool_call_id, content: String(m.content) };
        if (m.isError) block.is_error = true;
        var last = out[out.length - 1];
        if (last && last.role === "user" && Array.isArray(last.content) &&
            last.content.length && last.content[0].type === "tool_result") {
          last.content.push(block); // merge consecutive tool results
        } else {
          out.push({ role: "user", content: [block] });
        }
      }
    });
    return { system: system.join("\n\n"), messages: out };
  }

  async function callAnthropic(settings, messages, tools) {
    var conv = toAnthropic(messages);
    var body = {
      model: settings.model,
      max_tokens: 2048,
      messages: conv.messages
    };
    if (conv.system) body.system = conv.system;
    if (tools && tools.length) {
      body.tools = tools.map(function (t) {
        return { name: t.name, description: t.description, input_schema: t.parameters || { type: "object", properties: {} } };
      });
    }

    var res = await doFetch(settings.baseUrl.replace(/\/$/, "") + "/v1/messages", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-api-key": settings.apiKey,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true"
      },
      body: JSON.stringify(body)
    });
    if (!res.ok) throw new Error(await errText(res));
    var data = await res.json();
    var text = "";
    var toolCalls = [];
    (data.content || []).forEach(function (b) {
      if (b.type === "text") text += b.text;
      if (b.type === "tool_use") toolCalls.push({ id: b.id, name: b.name, input: b.input || {} });
    });
    return { text: text, toolCalls: toolCalls };
  }

  async function send(settings, messages, tools) {
    if (!settings.apiKey) throw new Error("No API key set. Open Settings (gear icon) and add one.");
    if (styleOf(settings) === "anthropic") return callAnthropic(settings, messages, tools);
    return callOpenAI(settings, messages, tools);
  }

  return { send: send };
})();
