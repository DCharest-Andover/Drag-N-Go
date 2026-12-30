/*
 * Shared types for Drag-N-Go Web Add-in.
 */

export type FileItemKind = "pdf" | "attachment" | "dropped-file";

export interface ConversionOptions {
  convertAttachedEmailToPdf: boolean;
  convertAttachedWordToPdf: boolean;
  convertAttachedExcelToPdf: boolean;
  convertAttachedImagesToPdf: boolean;
}

export interface ExtractedFile {
  id: string;
  name: string;
  mimeType: string;
  size: number;
  blob: Blob;
  kind: FileItemKind;
  convertedFrom?: string;
  fallbackNote?: string;
}

export interface ParsedEmail {
  subject: string;
  from: string;
  to: string;
  cc: string;
  dateDisplay: string;
  dateObj: Date | null;
  htmlBody: string | null;
  textBody: string | null;
  inlineImages: Map<string, string>;
  attachments: ExtractedFile[];
}

export interface ProcessedBatch {
  folderName: string;
  subject: string;
  from: string;
  to: string;
  cc: string;
  dateDisplay: string;
  parsedEmail: ParsedEmail | null;
  pdfItem: ExtractedFile | null;
  attachments: ExtractedFile[];
  allItems: ExtractedFile[];
  fallbackNotes: string[];
  sourceFormat: "outlook-item" | "eml" | "msg" | "files";
}

export interface SaveToFolderResult {
  mode: "folder" | "fallback" | "cancelled";
  baseFolderName?: string;
  subfolderName?: string;
  subDirHandle?: FileSystemDirectoryHandle;
  savedCount: number;
  note?: string;
}

// File System Access API minimal TypeScript declarations.
export type FileSystemPermissionMode = "read" | "readwrite";

export interface FileSystemHandlePermissionDescriptor {
  mode?: FileSystemPermissionMode;
}

export interface FileSystemWritableFileStream extends WritableStream {
  write(data: Blob | BufferSource | string): Promise<void>;
  close(): Promise<void>;
}

export interface FileSystemFileHandle {
  readonly kind: "file";
  readonly name: string;
  createWritable(): Promise<FileSystemWritableFileStream>;
}

export interface FileSystemDirectoryHandle {
  readonly kind: "directory";
  readonly name: string;
  getDirectoryHandle(
    name: string,
    options?: { create?: boolean }
  ): Promise<FileSystemDirectoryHandle>;
  getFileHandle(
    name: string,
    options?: { create?: boolean }
  ): Promise<FileSystemFileHandle>;
  queryPermission?(
    descriptor?: FileSystemHandlePermissionDescriptor
  ): Promise<PermissionState>;
  requestPermission?(
    descriptor?: FileSystemHandlePermissionDescriptor
  ): Promise<PermissionState>;
}

export interface DirectoryPickerOptions {
  id?: string;
  mode?: FileSystemPermissionMode;
  startIn?:
    | "desktop"
    | "documents"
    | "downloads"
    | "music"
    | "pictures"
    | "videos"
    | FileSystemDirectoryHandle;
}

export interface OpenFilePickerOptions {
  id?: string;
  multiple?: boolean;
  startIn?:
    | "desktop"
    | "documents"
    | "downloads"
    | "music"
    | "pictures"
    | "videos"
    | FileSystemDirectoryHandle;
}

declare global {
  interface Window {
    showDirectoryPicker?: (
      options?: DirectoryPickerOptions
    ) => Promise<FileSystemDirectoryHandle>;
    showOpenFilePicker?: (
      options?: OpenFilePickerOptions
    ) => Promise<FileSystemFileHandle[]>;
  }
}
