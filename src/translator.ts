// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

const cache = new Map<string, string>();

export function translate(text: string, targetLanguage: string): string {
  const trimmed = text.replace(/\n$/, "");
  if (!trimmed || !trimmed.trim()) {
    return text;
  }

  const cacheKey = `${targetLanguage}:${trimmed}`;
  const cached = cache.get(cacheKey);
  if (cached !== undefined) {
    const suffix = text.endsWith("\n") ? "\n" : "";
    return cached + suffix;
  }

  let result: string;
  let retries = 0;
  const maxRetries = 3;

  while (true) {
    try {
      result = LanguageApp.translate(trimmed, "", targetLanguage);
      break;
    } catch (e) {
      retries++;
      if (retries > maxRetries) throw e;
      Utilities.sleep(1000 * retries);
    }
  }

  if (!result || !result.trim()) {
    result = trimmed;
  }

  cache.set(cacheKey, result);

  const suffix = text.endsWith("\n") ? "\n" : "";
  return result + suffix;
}

export function clearCache(): void {
  cache.clear();
}
