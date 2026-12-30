/*
 * Persists user Export Options in localStorage with exact Drag-N-Go Classic v1.3 defaults.
 */

import type { ConversionOptions } from "./types";

const SETTINGS_STORAGE_KEY = "dragNGo.web.settings.v1";

export const DEFAULT_CONVERSION_OPTIONS: ConversionOptions = {
  convertAttachedEmailToPdf: true,
  convertAttachedWordToPdf: false,
  convertAttachedExcelToPdf: false,
  convertAttachedImagesToPdf: false,
};

export function loadConversionOptions(): ConversionOptions {
  try {
    const raw = window.localStorage.getItem(SETTINGS_STORAGE_KEY);
    if (!raw) {
      return { ...DEFAULT_CONVERSION_OPTIONS };
    }
    const parsed = JSON.parse(raw) as Partial<ConversionOptions>;
    return {
      convertAttachedEmailToPdf:
        typeof parsed.convertAttachedEmailToPdf === "boolean"
          ? parsed.convertAttachedEmailToPdf
          : DEFAULT_CONVERSION_OPTIONS.convertAttachedEmailToPdf,
      convertAttachedWordToPdf:
        typeof parsed.convertAttachedWordToPdf === "boolean"
          ? parsed.convertAttachedWordToPdf
          : DEFAULT_CONVERSION_OPTIONS.convertAttachedWordToPdf,
      convertAttachedExcelToPdf:
        typeof parsed.convertAttachedExcelToPdf === "boolean"
          ? parsed.convertAttachedExcelToPdf
          : DEFAULT_CONVERSION_OPTIONS.convertAttachedExcelToPdf,
      convertAttachedImagesToPdf:
        typeof parsed.convertAttachedImagesToPdf === "boolean"
          ? parsed.convertAttachedImagesToPdf
          : DEFAULT_CONVERSION_OPTIONS.convertAttachedImagesToPdf,
    };
  } catch {
    return { ...DEFAULT_CONVERSION_OPTIONS };
  }
}

export function saveConversionOptions(options: ConversionOptions): void {
  try {
    window.localStorage.setItem(SETTINGS_STORAGE_KEY, JSON.stringify(options));
  } catch {
    // Ignore storage quota or sandbox restrictions
  }
}
