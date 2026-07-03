// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

const cache = new Map<string, string>();

// Translates a single paragraph of text. Callers are expected to pass text
// with no leading/trailing whitespace and no embedded newlines (split
// multi-line runs into paragraphs first); the caller alone is responsible for
// restoring any peripheral whitespace/newlines afterwards. The return value is
// defensively trimmed so incidental whitespace the translation service adds
// or drops never leaks into the caller's reconstruction.
export function translate(text: string, targetLanguage: string): string {
  if (!text || !text.trim()) {
    return text;
  }

  const cacheKey = `${targetLanguage}:${text}`;
  const cached = cache.get(cacheKey);
  if (cached !== undefined) {
    return cached;
  }

  let result: string;
  let retries = 0;
  const maxRetries = 3;

  while (true) {
    try {
      result = LanguageApp.translate(text, "", targetLanguage);
      break;
    } catch (e) {
      retries++;
      if (retries > maxRetries) throw e;
      Utilities.sleep(1000 * retries);
    }
  }

  result = result.trim();
  if (!result) {
    result = text;
  }

  cache.set(cacheKey, result);
  return result;
}

export function clearCache(): void {
  cache.clear();
}
