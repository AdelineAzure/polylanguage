import { AiAccount } from '../types';

function normalizeEndpoint(baseUrl: string) {
  const trimmed = baseUrl.trim().replace(/\/+$/, '');
  if (trimmed.endsWith('/chat/completions')) {
    return trimmed;
  }
  if (trimmed.endsWith('/v1')) {
    return `${trimmed}/chat/completions`;
  }
  return `${trimmed}/v1/chat/completions`;
}

function parseMessageContent(content: string) {
  const direct = safeJsonParse(content);
  if (direct?.translation) {
    return {
      translation: String(direct.translation),
      notes: String(direct.notes ?? ''),
    };
  }

  const fencedMatch = content.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fencedMatch) {
    const parsed = safeJsonParse(fencedMatch[1]);
    if (parsed?.translation) {
      return {
        translation: String(parsed.translation),
        notes: String(parsed.notes ?? ''),
      };
    }
  }

  const translationMatch = content.match(/"translation"\s*:\s*"([\s\S]*?)"/);
  if (translationMatch) {
    return {
      translation: translationMatch[1].replace(/\\"/g, '"'),
      notes: '',
    };
  }

  return {
    translation: content.trim(),
    notes: '',
  };
}

function safeJsonParse(value: string) {
  try {
    return JSON.parse(value) as Record<string, unknown>;
  } catch {
    return null;
  }
}

async function requestAiCompletion(options: {
  account: AiAccount;
  systemPrompt: string;
  userPrompt: string;
  temperature?: number;
}) {
  const { account, systemPrompt, userPrompt, temperature = 0.2 } = options;

  if (!account.baseUrl.trim() || !account.apiKey.trim() || !account.model.trim()) {
    throw new Error('请先填写 AI 服务地址、API Key 和模型。');
  }

  const response = await fetch(normalizeEndpoint(account.baseUrl), {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${account.apiKey}`,
    },
    body: JSON.stringify({
      model: account.model,
      temperature,
      messages: [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: userPrompt },
      ],
    }),
  });

  if (!response.ok) {
    const text = await response.text();
    throw new Error(text || 'AI 请求失败。');
  }

  const data = (await response.json()) as {
    choices?: Array<{ message?: { content?: string } }>;
  };

  const content = data.choices?.[0]?.message?.content;
  if (!content) {
    throw new Error('AI 返回内容为空。');
  }

  return content;
}

export async function requestAiTranslation(options: {
  account: AiAccount;
  systemPrompt: string;
  userPrompt: string;
}) {
  const content = await requestAiCompletion(options);
  return parseMessageContent(content);
}

function parseAlternativesContent(content: string) {
  const direct = safeJsonParse(content);
  if (Array.isArray(direct?.alternatives)) {
    return {
      alternatives: direct.alternatives
        .map((item) => String(item).trim())
        .filter(Boolean),
      notes: String(direct.notes ?? ''),
    };
  }

  const fencedMatch = content.match(/```(?:json)?\s*([\s\S]*?)```/i);
  if (fencedMatch) {
    const parsed = safeJsonParse(fencedMatch[1]);
    if (Array.isArray(parsed?.alternatives)) {
      return {
        alternatives: parsed.alternatives
          .map((item) => String(item).trim())
          .filter(Boolean),
        notes: String(parsed.notes ?? ''),
      };
    }
  }

  const lines = content
    .split('\n')
    .map((line) => line.replace(/^\s*(?:\d+[\).\s-]+|[-*]\s+)/, '').trim())
    .filter(Boolean);

  if (lines.length) {
    return {
      alternatives: lines.slice(0, 3),
      notes: '',
    };
  }

  const parsedSingle = parseMessageContent(content);
  return {
    alternatives: parsedSingle.translation ? [parsedSingle.translation] : [],
    notes: parsedSingle.notes,
  };
}

export async function requestAiAlternatives(options: {
  account: AiAccount;
  systemPrompt: string;
  userPrompt: string;
}) {
  const content = await requestAiCompletion({
    ...options,
    temperature: 0.7,
    systemPrompt: `${options.systemPrompt}\nReturn JSON only in the form {"alternatives":["...","...","..."],"notes":"..."}. Provide exactly 3 alternatives when possible.`,
  });

  const parsed = parseAlternativesContent(content);
  const uniqueAlternatives = [...new Set(parsed.alternatives.filter(Boolean))];

  return {
    alternatives: uniqueAlternatives.slice(0, 3),
    notes: parsed.notes,
  };
}

export async function requestAiChat(options: {
  account: AiAccount;
  systemPrompt: string;
  userPrompt: string;
}) {
  return requestAiCompletion(options);
}

export async function requestAiConnectionTest(options: { account: AiAccount }) {
  const content = await requestAiCompletion({
    account: options.account,
    systemPrompt:
      'You are a connectivity check endpoint. Reply with plain text OK only.',
    userPrompt: 'Connection test.',
    temperature: 0,
  });

  return content.trim();
}
