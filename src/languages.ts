// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

export interface LanguageOption {
  code: string;
  name: string;
}

export const LANGUAGES: LanguageOption[] = [
  { code: "en", name: "English" },
  { code: "ja", name: "Japanese (日本語)" },
  { code: "zh", name: "Chinese Simplified (简体中文)" },
  { code: "zh-TW", name: "Chinese Traditional (繁體中文)" },
  { code: "ko", name: "Korean (한국어)" },
  { code: "es", name: "Spanish (Español)" },
  { code: "fr", name: "French (Français)" },
  { code: "de", name: "German (Deutsch)" },
  { code: "pt", name: "Portuguese (Português)" },
];
