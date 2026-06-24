// SPDX-FileCopyrightText: 2026 Yoshi Yamaguchi <yoshi.yamaguchi@grafana.com>
// SPDX-License-Identifier: Apache-2.0

export interface TranslationResult {
  success: boolean;
  slidesTranslated: number;
  elementsTranslated: number;
  error?: string;
  stoppedAtSlide?: number;
}

export interface CapturedStyle {
  bold: boolean | null;
  italic: boolean | null;
  underline: boolean | null;
  strikethrough: boolean | null;
  fontFamily: string | null;
  fontSize: number | null;
  foregroundColorHex: string | null;
  backgroundColorHex: string | null;
  linkUrl: string | null;
}
