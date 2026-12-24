/**
 * llm.ts — one small client for Claude or Gemini.
 * Provider comes from Script Property LLM_PROVIDER ("anthropic" default, or "gemini").
 */

type CfJsonSchema = { [key: string]: unknown };

function cfLlmProvider(): 'anthropic' | 'gemini' {
  return cfGetProp(AUCTION_PROPS.LLM_PROVIDER, false).toLowerCase() === 'gemini' ? 'gemini' : 'anthropic';
}

/** Script Property names accepted for the AI key, in order. */
const CF_LLM_KEY_NAMES = ['LLM_API_KEY', 'ANTHROPIC_API_KEY', 'CLAUDE_API_KEY', 'ANTHROPIC_KEY'];

/** The AI key from Script Properties (never from a sheet). Throws a fix-it message if absent. */
function cfLlmKey(): { key: string; name: string } {
  const props = PropertiesService.getScriptProperties();
  for (const name of CF_LLM_KEY_NAMES) {
    const v = (props.getProperty(name) || '').trim();
    if (v) return { key: v, name };
  }
  throw new Error(
    'No AI key found. In Extensions → Apps Script → Project Settings → Script properties, add LLM_API_KEY with your Anthropic key.',
  );
}

/** Plain-text completion. */
function cfLlmText(system: string, prompt: string, maxTokens = 600): string {
  const key = cfLlmKey().key;
  if (cfLlmProvider() === 'gemini') {
    const res = cfFetchJson(
      `https://generativelanguage.googleapis.com/v1beta/models/${AUCTION_CFG.LLM_MODELS.gemini}:generateContent`,
      { 'x-goog-api-key': key },
      {
        systemInstruction: { parts: [{ text: system }] },
        contents: [{ role: 'user', parts: [{ text: prompt }] }],
        generationConfig: { maxOutputTokens: maxTokens },
      },
    );
    return cfGeminiText(res);
  }
  const res = cfFetchJson(
    'https://api.anthropic.com/v1/messages',
    { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    {
      model: AUCTION_CFG.LLM_MODELS.anthropic,
      max_tokens: maxTokens,
      system,
      messages: [{ role: 'user', content: prompt }],
    },
  );
  return (res.content || [])
    .filter((b: { type: string }) => b.type === 'text')
    .map((b: { text: string }) => b.text)
    .join('')
    .trim();
}

/** Structured completion that must match the given JSON Schema. */
function cfLlmJson<T>(system: string, prompt: string, schema: CfJsonSchema, maxTokens = 1000): T {
  const key = cfLlmKey().key;
  if (cfLlmProvider() === 'gemini') {
    const res = cfFetchJson(
      `https://generativelanguage.googleapis.com/v1beta/models/${AUCTION_CFG.LLM_MODELS.gemini}:generateContent`,
      { 'x-goog-api-key': key },
      {
        systemInstruction: { parts: [{ text: system }] },
        contents: [{ role: 'user', parts: [{ text: prompt }] }],
        generationConfig: {
          maxOutputTokens: maxTokens,
          responseMimeType: 'application/json',
          responseSchema: schema,
        },
      },
    );
    return JSON.parse(cfGeminiText(res)) as T;
  }
  // Claude: force a single tool call whose input schema is the output schema.
  const res = cfFetchJson(
    'https://api.anthropic.com/v1/messages',
    { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    {
      model: AUCTION_CFG.LLM_MODELS.anthropic,
      max_tokens: maxTokens,
      system,
      tools: [{ name: 'record_result', description: 'Record the structured result.', input_schema: schema }],
      tool_choice: { type: 'tool', name: 'record_result' },
      messages: [{ role: 'user', content: prompt }],
    },
  );
  const block = (res.content || []).find((b: { type: string }) => b.type === 'tool_use');
  if (!block) throw new Error('LLM returned no structured result: ' + JSON.stringify(res).slice(0, 500));
  return block.input as T;
}

function cfGeminiText(res: any): string {
  const parts = (res.candidates && res.candidates[0] && res.candidates[0].content && res.candidates[0].content.parts) || [];
  return parts.map((p: { text?: string }) => p.text || '').join('').trim();
}

/** POST JSON and parse the response; throws with the body on non-2xx. */
function cfFetchJson(url: string, headers: { [k: string]: string }, body: unknown): any {
  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers,
    payload: JSON.stringify(body),
    muteHttpExceptions: true,
  });
  const code = resp.getResponseCode();
  const text = resp.getContentText();
  if (code < 200 || code >= 300) throw new Error(`HTTP ${code} from ${url}: ${text.slice(0, 500)}`);
  return JSON.parse(text);
}
