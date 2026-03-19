/**************************************
 * AIService.gs — Provider-agnostic AI helpers (Gemini / OpenAI)
 *
 * What this file includes:
 * 1) aiGenerateText_() — provider-aware text generation
 * 2) geminiGenerateText_() — direct Gemini caller (optionally schema-enforced JSON)
 * 3) openaiGenerateText_() — direct OpenAI caller (optionally schema-enforced JSON)
 * 4) aiGenerateJson_() / aiGenerateJsonBatch_() — JSON generation helpers
 **************************************/

const AI_PROVIDER_DEFAULT = "gemini";
const AI_DEFAULT_MAX_OUTPUT_TOKENS = 600;
const GEMINI_DEFAULT_MODEL = "gemini-2.5-flash";
const OPENAI_DEFAULT_MODEL = "gpt-4o-mini";


function getAiProvider_() {
  const raw = PropertiesService.getScriptProperties().getProperty("AI_PROVIDER");
  const provider = String(raw || AI_PROVIDER_DEFAULT).trim().toLowerCase();
  return (provider === "openai") ? "openai" : "gemini";
}

function getAiModel_(provider, overrideModel) {
  if (overrideModel) return overrideModel;
  const props = PropertiesService.getScriptProperties();
  const shared = props.getProperty("AI_MODEL");
  const providerKey = (provider === "openai") ? "OPENAI_MODEL" : "GEMINI_MODEL";
  const providerModel = props.getProperty(providerKey);
  if (providerModel) return providerModel;
  if (shared) return shared;
  return (provider === "openai") ? OPENAI_DEFAULT_MODEL : GEMINI_DEFAULT_MODEL;
}

/**
 * Resolves the text-generation model.
 * Reads AI_TEXT_MODEL from ScriptProperties; falls back to getAiModel_().
 */
function getAiTextModel_(provider) {
  const props = PropertiesService.getScriptProperties();
  const textModel = props.getProperty("AI_TEXT_MODEL");
  if (textModel) return textModel;
  return getAiModel_(provider, null);
}

function getAiMaxOutputTokens_(requested) {
  const props = PropertiesService.getScriptProperties();
  const capRaw = Number(props.getProperty("AI_MAX_OUTPUT_TOKENS"));
  const cap = Number.isFinite(capRaw) ? capRaw : null;
  const fallback = AI_DEFAULT_MAX_OUTPUT_TOKENS;
  let value = (requested != null) ? Number(requested) : fallback;
  if (!Number.isFinite(value)) value = fallback;
  if (cap && value > cap) value = cap;
  return Math.max(1, Math.round(value));
}

/**
 * Deep-clone a JSON schema adding additionalProperties:false to all objects
 * and ensuring all properties are listed in required.
 * Required by OpenAI strict mode for structured outputs.
 */
function openai_strictifySchema_(schema) {
  if (!schema || typeof schema !== "object") return schema;
  var out = {};
  for (var k in schema) {
    if (!schema.hasOwnProperty(k)) continue;
    if (k === "items") {
      out.items = openai_strictifySchema_(schema.items);
    } else if (k === "properties") {
      var props = {};
      for (var pk in schema.properties) {
        if (!schema.properties.hasOwnProperty(pk)) continue;
        props[pk] = openai_strictifySchema_(schema.properties[pk]);
      }
      out.properties = props;
    } else {
      out[k] = schema[k];
    }
  }
  if (out.type === "object" && out.properties) {
    out.additionalProperties = false;
    // strict mode requires all properties in required
    out.required = Object.keys(out.properties);
  }
  return out;
}

/* =========================
 * Gemini helpers
 * ========================= */

function getGeminiApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (!key) throw new Error('Missing Script Property "GEMINI_API_KEY".');
  return key;
}

function getOpenAiApiKey_() {
  const key = PropertiesService.getScriptProperties().getProperty("OPENAI_API_KEY");
  if (!key) throw new Error('Missing Script Property "OPENAI_API_KEY".');
  return key;
}

/**
 * Generic Gemini call.
 * Returns model text response (string).
 *
 * opts:
 * - model (string) default GEMINI_DEFAULT_MODEL
 * - temperature (number)
 * - maxOutputTokens (int)
 * - responseMimeType ("application/json" etc)
 * - responseSchema (object) — ONLY when responseMimeType is application/json (schema-enforced)
 */
function geminiGenerateText_(prompt, opts) {
  opts = opts || {};
  const model = getAiModel_("gemini", opts.model);

  const payload = {
    contents: [{ role: "user", parts: [{ text: String(prompt || "") }] }],
    generationConfig: {
      temperature: (opts.temperature != null) ? opts.temperature : 0.4,
      maxOutputTokens: getAiMaxOutputTokens_(opts.maxOutputTokens),
      responseMimeType: opts.responseMimeType,
      responseSchema: opts.responseSchema
    }
  };

  // Remove undefined/null fields that Gemini may reject
  if (!payload.generationConfig.responseMimeType) delete payload.generationConfig.responseMimeType;
  if (!payload.generationConfig.responseSchema) delete payload.generationConfig.responseSchema;

  const apiKey = getGeminiApiKey_();
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;
  const res = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const body = res.getContentText();

  // If schema caused a 400, retry without schema (model may not support it)
  if (code === 400 && payload.generationConfig.responseSchema) {
    Logger.log("Gemini 400 with responseSchema — retrying without schema for model: " + model);
    delete payload.generationConfig.responseSchema;
    const res2 = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      headers: { "x-goog-api-key": apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const code2 = res2.getResponseCode();
    const body2 = res2.getContentText();
    if (code2 >= 300) throw new Error(`Gemini error ${code2}: ${body2}`);
    const json2 = JSON.parse(body2);
    return json2?.candidates?.[0]?.content?.parts?.map(p => p.text).join("") || "";
  }

  if (code >= 300) throw new Error(`Gemini error ${code}: ${body}`);

  const json = JSON.parse(body);
  const text =
    json?.candidates?.[0]?.content?.parts?.map(p => p.text).join("") || "";

  return text;
}

/**
 * Generic OpenAI call.
 * Returns model text response (string).
 *
 * opts:
 * - model (string) default OPENAI_DEFAULT_MODEL
 * - temperature (number)
 * - maxOutputTokens (int)
 * - responseMimeType ("application/json" etc)
 * - responseSchema (object) — JSON schema if responseMimeType is application/json
 */
function openaiGenerateText_(prompt, opts) {
  opts = opts || {};
  const model = getAiModel_("openai", opts.model);
  const responseFormat = (opts.responseMimeType === "application/json")
    ? (opts.responseSchema
        ? { type: "json_schema", json_schema: { name: "response", schema: openai_strictifySchema_(opts.responseSchema), strict: true } }
        : { type: "json_object" })
    : undefined;

  const payload = {
    model,
    input: [
      { role: "user", content: [{ type: "text", text: String(prompt || "") }] }
    ],
    temperature: (opts.temperature != null) ? opts.temperature : 0.4,
    max_output_tokens: getAiMaxOutputTokens_(opts.maxOutputTokens),
    response_format: responseFormat
  };

  if (!payload.response_format) delete payload.response_format;

  const res = UrlFetchApp.fetch("https://api.openai.com/v1/responses", {
    method: "post",
    contentType: "application/json",
    headers: { "Authorization": "Bearer " + getOpenAiApiKey_() },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  const body = res.getContentText();

  // If schema caused a 400, retry without strict schema (use json_object instead)
  if (code === 400 && opts.responseSchema && responseFormat && responseFormat.type === "json_schema") {
    Logger.log("OpenAI 400 with json_schema — retrying with json_object for model: " + model);
    const retryPayload = {
      model,
      input: [
        { role: "user", content: [{ type: "text", text: String(prompt || "") }] }
      ],
      temperature: (opts.temperature != null) ? opts.temperature : 0.4,
      max_output_tokens: getAiMaxOutputTokens_(opts.maxOutputTokens),
      response_format: { type: "json_object" }
    };
    const res2 = UrlFetchApp.fetch("https://api.openai.com/v1/responses", {
      method: "post",
      contentType: "application/json",
      headers: { "Authorization": "Bearer " + getOpenAiApiKey_() },
      payload: JSON.stringify(retryPayload),
      muteHttpExceptions: true
    });
    const code2 = res2.getResponseCode();
    const body2 = res2.getContentText();
    if (code2 >= 300) throw new Error(`OpenAI error ${code2}: ${body2}`);
    const json2 = JSON.parse(body2);
    if (json2 && typeof json2.output_text === "string") return json2.output_text;
    const output2 = Array.isArray(json2?.output) ? json2.output : [];
    const content2 = output2.flatMap(o => Array.isArray(o?.content) ? o.content : []);
    return content2.map(c => c?.text || "").join("") || "";
  }

  if (code >= 300) throw new Error(`OpenAI error ${code}: ${body}`);

  const json = JSON.parse(body);
  if (json && typeof json.output_text === "string") return json.output_text;

  const output = Array.isArray(json?.output) ? json.output : [];
  const content = output.flatMap(o => Array.isArray(o?.content) ? o.content : []);
  const text = content.map(c => c?.text || "").join("");
  return text || "";
}

/**
 * Provider-aware AI call.
 * Returns model text response (string).
 */
function aiGenerateText_(prompt, opts) {
  opts = opts || {};
  const provider = String(opts.provider || getAiProvider_()).toLowerCase();
  if (provider === "openai") return openaiGenerateText_(prompt, opts);
  return geminiGenerateText_(prompt, opts);
}

/**
 * Legacy helper (compatible with your old gemini.gs usage pattern):
 * Returns JSON text (string). Does NOT parse it for you.
 */
function geminiGenerateJson_(prompt, modelOpt) {
  return geminiGenerateText_(prompt, {
    model: modelOpt || GEMINI_DEFAULT_MODEL,
    temperature: 0.4,
    maxOutputTokens: 700,
    responseMimeType: "application/json"
  });
}

/**
 * Provider-aware JSON helper:
 * Returns JSON text (string). Does NOT parse it for you.
 */
function aiGenerateJson_(prompt, opts) {
  opts = opts || {};
  return aiGenerateText_(prompt, {
    model: opts.model,
    temperature: (opts.temperature != null) ? opts.temperature : 0.4,
    maxOutputTokens: (opts.maxOutputTokens != null) ? opts.maxOutputTokens : 700,
    responseMimeType: "application/json",
    responseSchema: opts.responseSchema
  });
}

/**
 * Batch parallel JSON generation using UrlFetchApp.fetchAll().
 * Sends multiple prompts to the AI provider simultaneously.
 *
 * @param {string[]} prompts - Array of prompt strings
 * @param {object} opts - Same opts as aiGenerateJson_ (model, temperature, maxOutputTokens, responseSchema)
 * @returns {Array<{ok: boolean, text: string|null, error: string|null}>}
 */
function aiGenerateJsonBatch_(prompts, opts) {
  if (!Array.isArray(prompts) || prompts.length === 0) return [];
  opts = opts || {};

  const provider = String(opts.provider || getAiProvider_()).toLowerCase();
  const temperature = (opts.temperature != null) ? opts.temperature : 0.4;
  const maxOutputTokens = getAiMaxOutputTokens_((opts.maxOutputTokens != null) ? opts.maxOutputTokens : 700);

  if (provider === "openai") {
    return aiGenerateJsonBatchOpenAI_(prompts, opts, temperature, maxOutputTokens);
  }
  return aiGenerateJsonBatchGemini_(prompts, opts, temperature, maxOutputTokens);
}

function aiGenerateJsonBatchGemini_(prompts, opts, temperature, maxOutputTokens) {
  const model = getAiModel_("gemini", opts.model);
  const apiKey = getGeminiApiKey_();
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;

  const genConfig = {
    temperature: temperature,
    maxOutputTokens: maxOutputTokens,
    responseMimeType: "application/json"
  };
  if (opts.responseSchema) genConfig.responseSchema = opts.responseSchema;

  const requests = prompts.map(function (prompt) {
    return {
      url: url,
      method: "post",
      contentType: "application/json",
      headers: { "x-goog-api-key": apiKey },
      payload: JSON.stringify({
        contents: [{ role: "user", parts: [{ text: String(prompt || "") }] }],
        generationConfig: genConfig
      }),
      muteHttpExceptions: true
    };
  });

  var responses;
  try {
    responses = UrlFetchApp.fetchAll(requests);
  } catch (batchErr) {
    // Fallback: sequential fetch if fetchAll fails
    responses = requests.map(function (req) {
      try {
        return UrlFetchApp.fetch(req.url, {
          method: req.method,
          contentType: req.contentType,
          headers: req.headers,
          payload: req.payload,
          muteHttpExceptions: true
        });
      } catch (singleErr) {
        return { __error: singleErr };
      }
    });
  }

  var results = responses.map(function (res, idx) {
    if (res && res.__error) {
      return { ok: false, text: null, error: String(res.__error.message || res.__error) };
    }
    try {
      var code = res.getResponseCode();
      var body = res.getContentText();
      if (code >= 300) {
        return { ok: false, text: null, error: "Gemini error " + code + ": " + body.slice(0, 300) };
      }
      var json = JSON.parse(body);
      var text = (json.candidates && json.candidates[0] && json.candidates[0].content &&
        json.candidates[0].content.parts)
        ? json.candidates[0].content.parts.map(function (p) { return p.text; }).join("")
        : "";
      return { ok: true, text: text, error: null };
    } catch (parseErr) {
      return { ok: false, text: null, error: "Parse error: " + String(parseErr.message || parseErr) };
    }
  });

  // If all failed with 400 and schema was used, retry entire batch without schema
  if (genConfig.responseSchema && results.length > 0 && results.every(function (r) {
    return !r.ok && r.error && r.error.indexOf("400") !== -1;
  })) {
    Logger.log("Gemini batch: all 400 with schema — retrying without schema for model: " + model);
    delete genConfig.responseSchema;
    var retryRequests = prompts.map(function (prompt) {
      return {
        url: url, method: "post", contentType: "application/json",
        headers: { "x-goog-api-key": apiKey },
        payload: JSON.stringify({
          contents: [{ role: "user", parts: [{ text: String(prompt || "") }] }],
          generationConfig: genConfig
        }),
        muteHttpExceptions: true
      };
    });
    var retryResponses;
    try { retryResponses = UrlFetchApp.fetchAll(retryRequests); }
    catch (e) { return results; }  // give up, return original errors
    return retryResponses.map(function (res) {
      try {
        var code = res.getResponseCode();
        var body = res.getContentText();
        if (code >= 300) return { ok: false, text: null, error: "Gemini error " + code + ": " + body.slice(0, 300) };
        var json = JSON.parse(body);
        var text = (json.candidates && json.candidates[0] && json.candidates[0].content &&
          json.candidates[0].content.parts)
          ? json.candidates[0].content.parts.map(function (p) { return p.text; }).join("")
          : "";
        return { ok: true, text: text, error: null };
      } catch (parseErr) {
        return { ok: false, text: null, error: "Parse error: " + String(parseErr.message || parseErr) };
      }
    });
  }

  return results;
}

function aiGenerateJsonBatchOpenAI_(prompts, opts, temperature, maxOutputTokens) {
  var model = getAiModel_("openai", opts.model);
  var apiKey = getOpenAiApiKey_();
  var responseFormat = opts.responseSchema
    ? { type: "json_schema", json_schema: { name: "response", schema: openai_strictifySchema_(opts.responseSchema), strict: true } }
    : { type: "json_object" };

  var requests = prompts.map(function (prompt) {
    var payload = {
      model: model,
      input: [
        { role: "user", content: [{ type: "text", text: String(prompt || "") }] }
      ],
      temperature: temperature,
      max_output_tokens: maxOutputTokens,
      response_format: responseFormat
    };
    return {
      url: "https://api.openai.com/v1/responses",
      method: "post",
      contentType: "application/json",
      headers: { "Authorization": "Bearer " + apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };
  });

  var responses;
  try {
    responses = UrlFetchApp.fetchAll(requests);
  } catch (batchErr) {
    responses = requests.map(function (req) {
      try {
        return UrlFetchApp.fetch(req.url, {
          method: req.method,
          contentType: req.contentType,
          headers: req.headers,
          payload: req.payload,
          muteHttpExceptions: true
        });
      } catch (singleErr) {
        return { __error: singleErr };
      }
    });
  }

  var results = responses.map(function (res) {
    if (res && res.__error) {
      return { ok: false, text: null, error: String(res.__error.message || res.__error) };
    }
    try {
      var code = res.getResponseCode();
      var body = res.getContentText();
      if (code >= 300) {
        return { ok: false, text: null, error: "OpenAI error " + code + ": " + body.slice(0, 300) };
      }
      var json = JSON.parse(body);
      if (json && typeof json.output_text === "string") {
        return { ok: true, text: json.output_text, error: null };
      }
      var output = Array.isArray(json.output) ? json.output : [];
      var content = output.flatMap(function (o) { return Array.isArray(o.content) ? o.content : []; });
      var text = content.map(function (c) { return c.text || ""; }).join("");
      return { ok: true, text: text || "", error: null };
    } catch (parseErr) {
      return { ok: false, text: null, error: "Parse error: " + String(parseErr.message || parseErr) };
    }
  });

  // If all failed with 400 and schema was used, retry entire batch without strict schema
  if (opts.responseSchema && results.length > 0 && results.every(function (r) {
    return !r.ok && r.error && r.error.indexOf("400") !== -1;
  })) {
    Logger.log("OpenAI batch: all 400 with json_schema — retrying with json_object for model: " + model);
    var retryFormat = { type: "json_object" };
    var retryRequests = prompts.map(function (prompt) {
      var retryPayload = {
        model: model,
        input: [
          { role: "user", content: [{ type: "text", text: String(prompt || "") }] }
        ],
        temperature: temperature,
        max_output_tokens: maxOutputTokens,
        response_format: retryFormat
      };
      return {
        url: "https://api.openai.com/v1/responses",
        method: "post",
        contentType: "application/json",
        headers: { "Authorization": "Bearer " + apiKey },
        payload: JSON.stringify(retryPayload),
        muteHttpExceptions: true
      };
    });
    var retryResponses;
    try { retryResponses = UrlFetchApp.fetchAll(retryRequests); }
    catch (e) { return results; }  // give up, return original errors
    return retryResponses.map(function (res) {
      try {
        var code = res.getResponseCode();
        var body = res.getContentText();
        if (code >= 300) return { ok: false, text: null, error: "OpenAI error " + code + ": " + body.slice(0, 300) };
        var json = JSON.parse(body);
        if (json && typeof json.output_text === "string") {
          return { ok: true, text: json.output_text, error: null };
        }
        var output = Array.isArray(json.output) ? json.output : [];
        var content = output.flatMap(function (o) { return Array.isArray(o.content) ? o.content : []; });
        var text = content.map(function (c) { return c.text || ""; }).join("");
        return { ok: true, text: text || "", error: null };
      } catch (parseErr) {
        return { ok: false, text: null, error: "Parse error: " + String(parseErr.message || parseErr) };
      }
    });
  }

  return results;
}

/* ---------- Utilities ---------- */

function clampInt_(n, lo, hi) {
  n = Math.round(Number(n));
  if (!Number.isFinite(n)) n = lo;
  return Math.max(lo, Math.min(hi, n));
}
