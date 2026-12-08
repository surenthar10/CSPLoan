



/* eslint-disable @typescript-eslint/no-floating-promises */
/* eslint-disable @typescript-eslint/no-empty-function */
/* eslint-disable @typescript-eslint/no-use-before-define */

import * as React from "react";
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { createPortal, flushSync } from "react-dom";
import { sp, SharePointQueryableInstance } from "@pnp/sp/presets/all";
import { InputText } from "primereact/inputtext";
import { Button } from "primereact/button";
import { Dropdown } from "primereact/dropdown";
import { Menu } from "primereact/menu";
import { DataTable } from "primereact/datatable";
import { Column } from "primereact/column";
import { PrimeReactProvider } from "primereact/api";
import Loader from "../Loader/Loader";
import {
  IAllDropdowns,
  IBulkTaxonomyCategory,
  IDrpdownOptions,
  IFolderDestination,
  ILoanFileMapping,
  ILoanFilterState,
  ILoanProps,
  ILoanRecord,
  ITaxonomyFieldInfo,
  ITaxonomyTag,
  ITaxonomyTagPickerProps,
  ITermStoreTerm,
  IVersionActionDialog,
  IVersionHistoryRow,
} from "../../assets/Config/interface";
import {
  listNames,
  managedMetadataFields,
  loanLibraryFields,
  parseLoanSponsorLookup,
  buildSponsorLookupUpdatePayload,
  tagRequestFields,
  TAG_REQUEST_TYPE_OPTIONS,
  TAG_REQUEST_DEFAULT_STATUS,
  toastFunc,
} from "../../assets/Config/Config";
import {
  BLANK_EXCEL_WORKBOOK_BASE64,
  BLANK_WORD_DOCUMENT_BASE64,
} from "../../assets/Config/blankOfficeTemplates";
import styles from "./Loan.module.scss";
import { useDispatch, useSelector } from "react-redux";
import { setLoanDetails } from "../../assets/Redux/Features/MainSPContextSlice";
import { Tree } from "primereact/tree";
import { TreeNode } from "primereact/treenode";
import { MultiSelect } from "primereact/multiselect";
import { OverlayPanel } from "primereact/overlaypanel";


// Download a blob as a file in the browser.
const triggerBlobDownload = (blob: Blob, fileName: string): void => {
  const url = window.URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  window.setTimeout(() => window.URL.revokeObjectURL(url), 100);
};

// const LIBRARY_NAME = "testexchange";
const LIBRARY_NAME = "exchange";

const EMPTY_FILTER: ILoanFilterState = { search: "", sponsor: null };

const EMPTY_VERSION_ACTION: IVersionActionDialog = {
  visible: false,
  action: null,
  version: null,
};

// Parse a person display name from version/item payloads.
const parsePersonName = (field: any): string => {
  if (!field) {
    return "";
  }

  if (typeof field === "string") {
    return field.trim();
  }

  if (Array.isArray(field)) {
    return field
      .map((value) => parsePersonName(value))
      .filter(Boolean)
      .join(", ");
  }

  return (
    field.Title ||
    field.title ||
    field.Name ||
    field.name ||
    field.LookupValue ||
    field.lookupValue ||
    ""
  ).trim();
};

// Resolve a field value from item all-fields using candidate keys.
const getFieldValueFromAllFields = (
  allFields: Record<string, any>,
  ...candidates: string[]
): any => {
  for (const name of candidates) {
    if (allFields[name] !== undefined && allFields[name] !== null) {
      return allFields[name];
    }
  }

  const matchedKey = Object.keys(allFields).find((key) =>
    candidates.some(
      (candidate) => key.toLowerCase() === candidate.toLowerCase(),
    ),
  );

  return matchedKey ? allFields[matchedKey] : null;
};

// Parse SharePoint lookup strings such as "12;#Sponsor Name" or multi-value forms.
const parseLookupString = (value: string): string => {
  const trimmed = value.trim();
  if (!trimmed) {
    return "";
  }

  if (!trimmed.includes(";#")) {
    return trimmed;
  }

  const parts = trimmed.split(";#");
  const labels: string[] = [];

  for (let i = 1; i < parts.length; i += 2) {
    const label = String(parts[i] || "").trim();
    if (label) {
      labels.push(label);
    }
  }

  if (labels.length) {
    return labels.join(", ");
  }

  return parts
    .map((part) => part.trim())
    .filter((part) => part && !/^\d+$/.test(part))
    .join(", ");
};

// Parse lookup value text from different SharePoint payload shapes.
const parseLookupValue = (field: any): string => {
  if (field === null || field === undefined || field === "") {
    return "";
  }

  if (typeof field === "string") {
    return parseLookupString(field);
  }

  if (typeof field === "number") {
    return "";
  }

  if (Array.isArray(field)) {
    return field
      .map((value) => parseLookupValue(value))
      .filter(Boolean)
      .join(", ");
  }

  return (
    field.lookupValue ||
    field.LookupValue ||
    field.Title ||
    field.title ||
    field.Label ||
    field.label ||
    ""
  )
    .toString()
    .trim();
};

// Format a raw date value as dd/mm/yyyy.
const formatDateTime = (raw: any): string => {
  if (!raw) {
    return "";
  }
  const date = new Date(raw);
  if (Number.isNaN(date.getTime())) {
    return "";
  }
  const day = String(date.getDate()).padStart(2, "0");
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const year = date.getFullYear();
  return `${month}/${day}/${year}`;
};

// Keep dates Redux-serializable (ISO string instead of Date).
const toSerializableDate = (raw: any): string | null => {
  if (!raw) {
    return null;
  }
  const date = raw instanceof Date ? raw : new Date(raw);
  if (Number.isNaN(date.getTime())) {
    return null;
  }
  return date.toISOString();
};


// Remove trailing slash characters from a folder path.
const normalizeFolderPath = (path: string): string =>
  path.replace(/\/+$/, "");

// Decode and normalize SharePoint paths for safe comparisons.
const normalizeSharePointPath = (path: string): string => {
  if (!path) {
    return "";
  }

  try {
    return normalizeFolderPath(decodeURIComponent(path));
  } catch {
    return normalizeFolderPath(path);
  }
};

// Compare paths after SharePoint-safe normalization.
const pathsEqual = (left: string, right: string): boolean =>
  normalizeSharePointPath(left) === normalizeSharePointPath(right);

// Return the parent folder path for a given item path.
const getParentFolderPath = (itemPath: string): string => {
  const normalized = normalizeSharePointPath(itemPath);
  const lastSlash = normalized.lastIndexOf("/");
  return lastSlash > 0 ? normalized.substring(0, lastSlash) : normalized;
};

// Build destination item path from folder path and item name.
const buildDestinationItemPath = (
  folderPath: string,
  itemName: string,
): string => {
  const folder = normalizeSharePointPath(folderPath);
  const name = itemName.trim();
  return `${folder}/${name}`;
};

// Escape a text value before placing it in an OData filter.
const escapeODataString = (value: string): string => value.replace(/'/g, "''");

// Resolve SharePoint URL field payloads returned as either text or an object.
const getSharePointUrlValue = (value: any): string =>
  String(value?.Url || value?.url || value || "").trim();

// Encode one path segment without double-encoding already-escaped values.
const encodeSharePointPathSegment = (segment: string): string => {
  if (!segment) return segment;
  try {
    return encodeURIComponent(decodeURIComponent(segment));
  } catch {
    return encodeURIComponent(segment);
  }
};

// Encode a server-relative or absolute pathname so # % & etc. stay in the path.
const encodeSharePointPathForUrl = (path: string): string => {
  if (!path) return "";
  return path
    .replace(/\\/g, "/")
    .split("/")
    .map((segment) => encodeSharePointPathSegment(segment))
    .join("/");
};

// Store and open a stable absolute URL for the original SharePoint file.
const toAbsoluteSharePointUrl = (value: string): string => {
  if (!value) return "";
  try {
    if (/^https?:\/\//i.test(value)) {
      const url = new URL(value);
      // Keep origin/query/hash structure, but encode pathname segments safely.
      url.pathname = encodeSharePointPathForUrl(url.pathname);
      return url.toString();
    }

    const encodedPath = encodeSharePointPathForUrl(value);
    return new URL(encodedPath, window.location.origin).toString();
  } catch {
    return value;
  }
};

// Open Word/Excel/PDF (and similar) in the browser viewer instead of downloading.
const toBrowserPreviewUrl = (absoluteUrl: string, fileName: string): string => {
  if (!absoluteUrl) return "";
  const extension = fileName.split(".").pop()?.toLowerCase() || "";
  const openInBrowser = [
    "doc",
    "docx",
    "xls",
    "xlsx",
    "xlsm",
    "ppt",
    "pptx",
    "pdf",
  ].includes(extension);
  if (!openInBrowser) return absoluteUrl;

  try {
    const url = new URL(absoluteUrl);
    url.searchParams.set("web", "1");
    return url.toString();
  } catch {
    return `${absoluteUrl}${absoluteUrl.includes("?") ? "&" : "?"}web=1`;
  }
};

const getServerRelativePathFromUrl = (value: string): string => {
  try {
    return decodeURIComponent(new URL(value, window.location.origin).pathname);
  } catch {
    return value;
  }
};

// Check whether a candidate path equals or is inside a folder path.
const isFolderDescendantOrSelf = (
  folderPath: string,
  candidatePath: string,
): boolean => {
  const parent = normalizeSharePointPath(folderPath);
  const candidate = normalizeSharePointPath(candidatePath);
  return candidate === parent || candidate.startsWith(`${parent}/`);
};

// Check whether a candidate path is within the library root path.
const isPathUnderLibrary = (
  libraryRootPath: string,
  candidatePath: string,
): boolean => {
  const root = normalizeSharePointPath(libraryRootPath);
  const candidate = normalizeSharePointPath(candidatePath);
  return candidate === root || candidate.startsWith(`${root}/`);
};

const getLoanRootPath = (
  folderPath: string,
  loanFolders: ILoanRecord[] = [],
): string | null => {
  const normalized = normalizeSharePointPath(folderPath);
  if (!normalized) {
    return null;
  }

  const matchedLoan = loanFolders
    .filter(
      (loan) =>
        !!loan.fileRef && isFolderDescendantOrSelf(loan.fileRef, normalized),
    )
    .sort(
      (left, right) =>
        normalizeSharePointPath(right.fileRef).length -
        normalizeSharePointPath(left.fileRef).length,
    )[0];

  if (matchedLoan?.fileRef) {
    return normalizeSharePointPath(matchedLoan.fileRef);
  }

  const parts = normalized.split("/").filter(Boolean);
  const libraryIndex = parts.indexOf(LIBRARY_NAME);
  if (libraryIndex < 0) {
    return null;
  }

  const loanFolderIndex = libraryIndex + 1;
  if (loanFolderIndex >= parts.length) {
    return null;
  }

  return `/${parts.slice(0, loanFolderIndex + 1).join("/")}`;
};

const itemMatchesLoanSearch = (item: ILoanRecord, keyword: string): boolean => {
  const term = keyword.trim().toLowerCase();
  if (!term) {
    return true;
  }

  return (
    item.fileName?.toLowerCase().includes(term) ||
    item.name?.toLowerCase().includes(term) ||
    item.createdby?.toLowerCase().includes(term) ||
    item.sponsor?.sponsorTitle?.toLowerCase().includes(term)
  );
};

// Escape user text before placing it in a SharePoint Search (KQL) query.
const escapeKqlValue = (value: string): string =>
  value
    .replace(/["*\\()]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

const getLoanSearchCacheKey = (loanRootPath: string, keyword: string): string =>
  `${normalizeSharePointPath(loanRootPath)}::${keyword.trim().toLowerCase()}`;

const isItemUnderLoanRoot = (
  item: ILoanRecord,
  loanRootPath: string,
): boolean => {
  const normalizedRoot = normalizeSharePointPath(loanRootPath);
  const itemPath = normalizeSharePointPath(
    item.fileRef || item.serverRelativeUrl || "",
  );

  if (!normalizedRoot || !itemPath) {
    return false;
  }

  return isFolderDescendantOrSelf(normalizedRoot, itemPath);
};

// ─── Local file-upload folder structure helpers ─────────────────────────────

const MAX_LOCAL_UPLOAD_FILES = 5;

interface ILocalUploadFile {
  id: string;
  file: File;
  /** Relative folder under the destination. Empty for standalone files. */
  relativeFolderPath: string;
}

const joinUploadRelativePath = (
  parentPath: string,
  segment: string,
): string => {
  const parent = normalizeFolderPath(parentPath);
  const name = String(segment || "").trim();
  if (!parent) return name;
  if (!name) return parent;
  return `${parent}/${name}`;
};

const getLocalUploadDisplayPath = (item: ILocalUploadFile): string =>
  item.relativeFolderPath
    ? `${item.relativeFolderPath}/${item.file.name}`
    : item.file.name;

const expandRelativeFolderPaths = (relativePaths: string[]): string[] => {
  const expanded = new Set<string>();

  for (const relativePath of relativePaths) {
    const parts = normalizeFolderPath(relativePath)
      .split("/")
      .filter(Boolean);
    let built = "";
    for (const part of parts) {
      built = built ? `${built}/${part}` : part;
      expanded.add(built);
    }
  }

  return Array.from(expanded).sort(
    (left, right) =>
      left.split("/").length - right.split("/").length ||
      left.localeCompare(right),
  );
};

const createLocalUploadFileId = (
  file: File,
  relativeFolderPath: string,
): string =>
  [
    relativeFolderPath || ".",
    file.name,
    file.size,
    file.lastModified,
    Math.random().toString(36).slice(2, 8),
  ].join("::");

const buildLocalUploadFile = (
  file: File,
  relativeFolderPath = "",
): ILocalUploadFile => ({
  id: createLocalUploadFileId(file, relativeFolderPath),
  file,
  relativeFolderPath: normalizeFolderPath(relativeFolderPath),
});

const getRelativeFolderPathFromFile = (file: File): string => {
  const relativePath = String((file as File & { webkitRelativePath?: string }).webkitRelativePath || "")
    .replace(/\\/g, "/")
    .trim();
  if (!relativePath || !relativePath.includes("/")) return "";
  return relativePath.split("/").slice(0, -1).filter(Boolean).join("/");
};

const readAllDirectoryEntries = (
  reader: FileSystemDirectoryReader,
): Promise<FileSystemEntry[]> =>
  new Promise((resolve, reject) => {
    const entries: FileSystemEntry[] = [];

    const readBatch = (): void => {
      reader.readEntries(
        (batch) => {
          if (!batch.length) {
            resolve(entries);
            return;
          }
          entries.push(...batch);
          readBatch();
        },
        (error) => reject(error),
      );
    };

    readBatch();
  });

const readFileFromFileEntry = (entry: FileSystemFileEntry): Promise<File> =>
  new Promise((resolve, reject) => {
    entry.file(resolve, reject);
  });

const traverseFileSystemEntry = async (
  entry: FileSystemEntry,
  parentPath = "",
): Promise<{ files: ILocalUploadFile[]; folders: string[] }> => {
  if (entry.isFile) {
    const file = await readFileFromFileEntry(entry as FileSystemFileEntry);
    return {
      files: [buildLocalUploadFile(file, parentPath)],
      folders: parentPath ? [parentPath] : [],
    };
  }

  if (!entry.isDirectory) {
    return { files: [], folders: [] };
  }

  const folderPath = joinUploadRelativePath(parentPath, entry.name);
  const reader = (entry as FileSystemDirectoryEntry).createReader();
  const children = await readAllDirectoryEntries(reader);

  if (!children.length) {
    return { files: [], folders: [folderPath] };
  }

  const nested = await Promise.all(
    children.map((child) => traverseFileSystemEntry(child, folderPath)),
  );

  return {
    files: nested.reduce<ILocalUploadFile[]>(
      (all, result) => all.concat(result.files),
      [],
    ),
    folders: [folderPath].concat(
      nested.reduce<string[]>(
        (all, result) => all.concat(result.folders),
        [],
      ),
    ),
  };
};

const getEmptyFoldersFromTraversal = (
  files: ILocalUploadFile[],
  folders: string[],
): string[] => {
  const foldersWithFiles = new Set(
    expandRelativeFolderPaths(
      files.map((item) => item.relativeFolderPath).filter(Boolean),
    ).map((path) => path.toLowerCase()),
  );

  return Array.from(
    new Set(
      folders
        .map((path) => normalizeFolderPath(path))
        .filter(Boolean)
        .filter((path) => !foldersWithFiles.has(path.toLowerCase())),
    ),
  );
};

const collectLocalUploadFilesFromDataTransfer = async (
  dataTransfer: DataTransfer,
): Promise<{ files: ILocalUploadFile[]; emptyFolders: string[] }> => {
  const items = dataTransfer.items;
  if (items?.length) {
    const entries: FileSystemEntry[] = [];
    for (let index = 0; index < items.length; index += 1) {
      const item = items[index];
      const entry =
        typeof item.webkitGetAsEntry === "function"
          ? item.webkitGetAsEntry()
          : null;
      if (entry) entries.push(entry);
    }

    if (entries.length) {
      const traversed = await Promise.all(
        entries.map((entry) => traverseFileSystemEntry(entry)),
      );
      const files = traversed.reduce<ILocalUploadFile[]>(
        (all, result) => all.concat(result.files),
        [],
      );
      const folders = traversed.reduce<string[]>(
        (all, result) => all.concat(result.folders),
        [],
      );
      return {
        files,
        emptyFolders: getEmptyFoldersFromTraversal(files, folders),
      };
    }
  }

  const fallbackFiles = Array.from(dataTransfer.files || []).map((file) =>
    buildLocalUploadFile(file, getRelativeFolderPathFromFile(file)),
  );
  return {
    files: fallbackFiles,
    emptyFolders: [],
  };
};

const getErrorRawMessage = (error: unknown): string =>
  [
    String((error as any)?.message || ""),
    String((error as any)?.data?.responseBody || ""),
    String((error as any)?.responseBody || ""),
    String(error || ""),
  ].join(" ");

const isSharePointNameConflictError = (error: unknown): boolean =>
  /already exists|same name|duplicate|1837|0x800700b7|0x80070050|-2130575257/i.test(
    getErrorRawMessage(error),
  );

const isSharePointFileLockError = (error: unknown): boolean =>
  /locked|checked\s*out|check[\s-]?out|must be checked|being used|coauthoring|another user|file is open|currently checked|lock|0x80070021|-2130246326|-2147024864/i.test(
    getErrorRawMessage(error),
  );

const isSharePointFileNotFoundError = (error: unknown): boolean =>
  /not found|does not exist|404|0x80070002|-2147024894|file not found|cannot find/i.test(
    getErrorRawMessage(error),
  );

// Limit parallel SharePoint calls (large downloads otherwise throttle / fail).
const DOWNLOAD_FILE_CONCURRENCY = 4;
const DOWNLOAD_FOLDER_CONCURRENCY = 2;
const DOWNLOAD_EMPTY_CHECK_CONCURRENCY = 5;
const DOWNLOAD_LIST_PAGE_SIZE = 500;

const runTasksWithConcurrency = async <T, R>(
  items: T[],
  concurrency: number,
  worker: (item: T, index: number) => Promise<R>,
): Promise<R[]> => {
  if (!items.length) return [];

  const results: R[] = new Array(items.length);
  let nextIndex = 0;

  const executeWorker = async (): Promise<void> => {
    while (nextIndex < items.length) {
      const currentIndex = nextIndex++;
      results[currentIndex] = await worker(items[currentIndex], currentIndex);
    }
  };

  await Promise.all(
    Array.from(
      { length: Math.min(Math.max(1, concurrency), items.length) },
      () => executeWorker(),
    ),
  );

  return results;
};

const isTransientDownloadError = (error: unknown): boolean =>
  /429|throttl|timeout|timed?\s*out|temporar|network|ECONNRESET|503|502|504|too many requests|conflict|locked/i.test(
    getErrorRawMessage(error),
  );

const withDownloadRetry = async <T,>(
  operation: () => Promise<T>,
  attempts = 3,
): Promise<T> => {
  let lastError: unknown;
  for (let attempt = 1; attempt <= attempts; attempt += 1) {
    try {
      return await operation();
    } catch (error) {
      lastError = error;
      if (attempt >= attempts || !isTransientDownloadError(error)) {
        throw error;
      }
      await new Promise((resolve) =>
        setTimeout(resolve, 400 * attempt * attempt),
      );
    }
  }
  throw lastError;
};

type NewOfficeDocumentKind = "word" | "excel";

const NEW_OFFICE_DOCUMENT_CONFIG: Record<
  NewOfficeDocumentKind,
  { label: string; baseName: string; extension: string; base64: string }
> = {
  word: {
    label: "Word document",
    baseName: "Document",
    extension: "docx",
    base64: BLANK_WORD_DOCUMENT_BASE64,
  },
  excel: {
    label: "Excel workbook",
    baseName: "Book",
    extension: "xlsx",
    base64: BLANK_EXCEL_WORKBOOK_BASE64,
  },
};

const decodeBase64ToArrayBuffer = (base64: string): ArrayBuffer => {
  const binary = window.atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes.buffer;
};

const buildUniqueOfficeFileName = (
  baseName: string,
  extension: string,
  existingNames: Set<string>,
): string => {
  const firstName = `${baseName}.${extension}`;
  if (!existingNames.has(firstName.toLowerCase())) {
    return firstName;
  }

  let counter = 1;
  while (counter < 1000) {
    const candidate = `${baseName}${counter}.${extension}`;
    if (!existingNames.has(candidate.toLowerCase())) {
      return candidate;
    }
    counter += 1;
  }

  return `${baseName}_${Date.now()}.${extension}`;
};

const isOtherLoanRootFolder = (
  item: ILoanRecord,
  loanRootPath: string,
  loanFolders: ILoanRecord[],
): boolean => {
  const itemPath = normalizeSharePointPath(
    item.fileRef || item.serverRelativeUrl || "",
  );
  const normalizedRoot = normalizeSharePointPath(loanRootPath);

  return loanFolders.some(
    (loan) =>
      !!loan.fileRef &&
      loan.folderType === 1 &&
      pathsEqual(loan.fileRef, itemPath) &&
      !pathsEqual(loan.fileRef, normalizedRoot),
  );
};

const scopeItemsToLoanRoot = (
  items: ILoanRecord[],
  loanRootPath: string,
  loanFolders: ILoanRecord[] = [],
): ILoanRecord[] =>
  items.filter(
    (item) =>
      isItemUnderLoanRoot(item, loanRootPath) &&
      !isOtherLoanRootFolder(item, loanRootPath, loanFolders),
  );

const dedupeLoanRecords = (items: ILoanRecord[]): ILoanRecord[] => {
  const seen = new Set<string>();
  const result: ILoanRecord[] = [];

  items.forEach((item) => {
    const key = [
      item.id ?? "",
      normalizeSharePointPath(item.fileRef || item.serverRelativeUrl || ""),
      item.isHyperlink ? "link" : "item",
    ].join("|");

    if (seen.has(key)) {
      return;
    }

    seen.add(key);
    result.push(item);
  });

  return result;
};

const filterLoanTreeItems = (
  treeItems: ILoanRecord[],
  state: ILoanFilterState,
  loanRootPath: string,
  loanFolders: ILoanRecord[] = [],
): ILoanRecord[] => {
  let result = scopeItemsToLoanRoot(treeItems, loanRootPath, loanFolders);

  if (state.search.trim()) {
    result = result.filter((item) =>
      itemMatchesLoanSearch(item, state.search.trim()),
    );
  }

  if (state.sponsor) {
    result = result.filter(
      (item) => item.sponsor?.sponsorTitle === state.sponsor!.name,
    );
  }

  return sortFoldersBeforeFiles(result);
};


const SHARE_BRAND_GREEN = "#31b37c";
const SHARE_BRAND_GREEN_HOVER = "#2a9d6d";
const SHARE_BRAND_TEAL = "#1a9e98";
const SHARE_DIALOG_WIDTH = 520;
const SHARE_DIALOG_HEIGHT = 323;
const SHARE_DIALOG_BRANDING_STYLE_ID = "csp-loan-share-branding";

// Inject CSP branding styles into the native SharePoint share dialog iframe.
const injectShareDialogBranding = (iframe: HTMLIFrameElement | null): void => {
  if (!iframe?.contentDocument) {
    return;
  }

  const doc = iframe.contentDocument;
  let style = doc.getElementById(
    SHARE_DIALOG_BRANDING_STYLE_ID,
  ) as HTMLStyleElement | null;

  if (!style) {
    style = doc.createElement("style");
    style.id = SHARE_DIALOG_BRANDING_STYLE_ID;
    doc.head.appendChild(style);
  }

  style.textContent = `
    :root {
      --colorBrandBackground: ${SHARE_BRAND_GREEN} !important;
      --colorBrandBackgroundHover: ${SHARE_BRAND_GREEN_HOVER} !important;
      --colorBrandBackgroundPressed: ${SHARE_BRAND_GREEN_HOVER} !important;
      --colorCompoundBrandStroke: ${SHARE_BRAND_TEAL} !important;
      --colorCompoundBrandStrokeHover: ${SHARE_BRAND_TEAL} !important;
      --colorBrandForeground1: ${SHARE_BRAND_TEAL} !important;
    }

    html,
    body {
      margin: 0 !important;
      padding: 0 !important;
      overflow: visible !important;
      background: #ffffff !important;
    }

    .ms-Button--primary,
    button.ms-Button--primary,
    button[data-automationid="shareSendButton"],
    button[aria-label="Send"],
    button[name="Send"] {
      background-color: ${SHARE_BRAND_GREEN} !important;
      background: ${SHARE_BRAND_GREEN} !important;
      border-color: ${SHARE_BRAND_GREEN} !important;
      border-radius: 4px !important;
    }

    .ms-Button--primary .ms-Button-label,
    .ms-Button--primary .ms-Button-icon,
    .ms-Button--primary i,
    .ms-Button--primary svg,
    button[data-automationid="shareSendButton"] .ms-Button-label,
    button[data-automationid="shareSendButton"] .ms-Button-icon,
    button[data-automationid="shareSendButton"] i,
    button[data-automationid="shareSendButton"] svg,
    button[aria-label="Send"] .ms-Button-label,
    button[aria-label="Send"] .ms-Button-icon,
    button[aria-label="Send"] i,
    button[aria-label="Send"] svg {
      color: #ffffff !important;
      fill: #ffffff !important;
    }

    .ms-Button--primary:hover,
    button.ms-Button--primary:hover,
    button[data-automationid="shareSendButton"]:hover,
    button[aria-label="Send"]:hover {
      background-color: ${SHARE_BRAND_GREEN_HOVER} !important;
      background: ${SHARE_BRAND_GREEN_HOVER} !important;
      border-color: ${SHARE_BRAND_GREEN_HOVER} !important;
    }

    button[data-automationid="copyLinkButton"],
    button[aria-label*="Copy link"],
    button[aria-label*="Copy Link"] {
      background-color: #ffffff !important;
      border: 1px solid ${SHARE_BRAND_TEAL} !important;
      border-right: 1px solid ${SHARE_BRAND_TEAL} !important;
      border-radius: 4px 0 0 4px !important;
      color: ${SHARE_BRAND_TEAL} !important;
      margin-right: 0 !important;
      min-height: 32px !important;
      height: 32px !important;
      padding: 0 12px !important;
      box-shadow: none !important;
    }

    button[data-automationid="copyLinkButton"] .ms-Button-label,
    button[data-automationid="copyLinkButton"] .ms-Button-icon,
    button[data-automationid="copyLinkButton"] i,
    button[data-automationid="copyLinkButton"] svg,
    button[aria-label*="Copy link"] .ms-Button-label,
    button[aria-label*="Copy link"] .ms-Button-icon,
    button[aria-label*="Copy link"] i,
    button[aria-label*="Copy link"] svg {
      color: ${SHARE_BRAND_TEAL} !important;
      fill: ${SHARE_BRAND_TEAL} !important;
    }

    button[data-automationid="copyLinkButton"]:hover,
    button[aria-label*="Copy link"]:hover {
      background-color: rgba(26, 158, 152, 0.1) !important;
      border-color: ${SHARE_BRAND_TEAL} !important;
      color: ${SHARE_BRAND_TEAL} !important;
    }

    button[data-automationid="shareSettingsButton"],
    button[data-automationid="sharingSettingsButton"],
    button[aria-label*="Settings"],
    button[aria-label*="settings"] {
      background-color: #ffffff !important;
      border: 1px solid ${SHARE_BRAND_TEAL} !important;
      border-left: 1px solid ${SHARE_BRAND_TEAL} !important;
      border-radius: 0 4px 4px 0 !important;
      color: ${SHARE_BRAND_TEAL} !important;
      min-width: 32px !important;
      min-height: 32px !important;
      height: 32px !important;
      margin-left: -1px !important;
      padding: 0 8px !important;
      box-shadow: none !important;
    }

    button[data-automationid="shareSettingsButton"] .ms-Button-icon,
    button[data-automationid="shareSettingsButton"] i,
    button[data-automationid="shareSettingsButton"] svg,
    button[aria-label*="Settings"] .ms-Button-icon,
    button[aria-label*="Settings"] i,
    button[aria-label*="Settings"] svg {
      color: ${SHARE_BRAND_TEAL} !important;
      fill: ${SHARE_BRAND_TEAL} !important;
    }

    button[data-automationid="shareSettingsButton"]:hover,
    button[aria-label*="Settings"]:hover {
      background-color: rgba(26, 158, 152, 0.1) !important;
      border-color: ${SHARE_BRAND_TEAL} !important;
      color: ${SHARE_BRAND_TEAL} !important;
    }

    .ms-TextField-fieldGroup:focus-within,
    .ms-TextField.is-active .ms-TextField-fieldGroup,
    .ms-TextField-fieldGroup.ms-TextField-fieldGroup--focused {
      border-color: ${SHARE_BRAND_TEAL} !important;
    }

    .ms-TextField-fieldGroup:focus-within::after {
      border-color: ${SHARE_BRAND_TEAL} !important;
    }

    .ms-Link,
    a.ms-Link {
      color: ${SHARE_BRAND_TEAL} !important;
    }

    button[data-automationid="closeButton"],
    button[data-automationid="helpButton"],
    button[data-automationid="overflowButton"],
    button.ms-Dialog-button--close {
      color: #64748b !important;
      background: transparent !important;
      border: none !important;
      border-radius: 4px !important;
    }

    button[data-automationid="closeButton"]:hover,
    button[data-automationid="helpButton"]:hover,
    button[data-automationid="overflowButton"]:hover,
    button.ms-Dialog-button--close:hover {
      color: ${SHARE_BRAND_TEAL} !important;
      background: rgba(26, 158, 152, 0.08) !important;
    }

    [role="heading"],
    h1,
    h2 {
      color: #111827 !important;
    }
  `;
};

// Apply runtime button branding overrides inside the share dialog iframe.
const brandShareDialogButtons = (iframe: HTMLIFrameElement | null): void => {
  const doc = iframe?.contentDocument;
  if (!doc) {
    return;
  }

  const paintChildren = (btn: HTMLElement, color: string, fillWhite = false): void => {
    const tone = fillWhite ? "#ffffff" : color;
    btn.querySelectorAll(".ms-Button-label, .ms-Button-icon, i, svg, span").forEach(
      (node) => {
        const el = node as HTMLElement;
        el.style.setProperty("color", tone, "important");
        el.style.setProperty("fill", tone, "important");
      },
    );
  };

  doc.querySelectorAll("button").forEach((node) => {
    const btn = node as HTMLButtonElement;
    const label = (
      btn.getAttribute("aria-label") ||
      btn.getAttribute("data-automationid") ||
      btn.innerText ||
      ""
    ).toLowerCase();

    if (
      label.includes("send") ||
      btn.classList.contains("ms-Button--primary") ||
      btn.getAttribute("data-automationid") === "shareSendButton"
    ) {
      btn.style.setProperty("background-color", SHARE_BRAND_GREEN, "important");
      btn.style.setProperty("background", SHARE_BRAND_GREEN, "important");
      btn.style.setProperty("border-color", SHARE_BRAND_GREEN, "important");
      paintChildren(btn, SHARE_BRAND_GREEN, true);
      return;
    }

    if (label.includes("copy link") || label.includes("copylink")) {
      btn.style.setProperty("background-color", "#ffffff", "important");
      btn.style.setProperty("border", `1px solid ${SHARE_BRAND_TEAL}`, "important");
      btn.style.setProperty("border-radius", "4px 0 0 4px", "important");
      btn.style.setProperty("color", SHARE_BRAND_TEAL, "important");
      paintChildren(btn, SHARE_BRAND_TEAL);
      return;
    }

    if (
      label.includes("setting") ||
      btn.getAttribute("data-automationid")?.toLowerCase().includes("setting") ||
      !!btn.querySelector('[data-icon-name="Settings"], [data-icon-name="Gear"]')
    ) {
      btn.style.setProperty("background-color", "#ffffff", "important");
      btn.style.setProperty("border", `1px solid ${SHARE_BRAND_TEAL}`, "important");
      btn.style.setProperty("border-radius", "0 4px 4px 0", "important");
      btn.style.setProperty("color", SHARE_BRAND_TEAL, "important");
      paintChildren(btn, SHARE_BRAND_TEAL);
    }
  });
};

// Resize share dialog iframe to the expected modal dimensions.
const fitShareDialogIframe = (iframe: HTMLIFrameElement | null): void => {
  if (iframe) {
    iframe.style.width = `${SHARE_DIALOG_WIDTH}px`;
    iframe.style.height = `${SHARE_DIALOG_HEIGHT}px`;
  }
};

// Schedule multiple delayed branding passes for async share dialog content.
const scheduleShareDialogBranding = (
  iframe: HTMLIFrameElement | null,
): void => {
  const apply = (): void => {
    injectShareDialogBranding(iframe);
    brandShareDialogButtons(iframe);
    fitShareDialogIframe(iframe);
  };

  apply();
  [300, 800, 1500, 2500].forEach((delay) => {
    window.setTimeout(apply, delay);
  });
};



const GUID_REGEX =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

// True when SharePoint returned a WssId instead of a readable taxonomy label.
const isNumericTaxonomyLabel = (label?: string): boolean =>
  Boolean(label && /^\d+$/.test(label.trim()));

// Parse managed metadata / taxonomy wire formats into readable labels.
const parseTaxonomyLabels = (field: any): string[] => {
  if (field === null || field === undefined || field === "") {
    return [];
  }

  if (typeof field === "number") {
    return [];
  }

  if (typeof field === "string") {
    const trimmed = field.trim();
    if (!trimmed) {
      return [];
    }

    // Wire formats:
    // "Label|guid"
    // "-1;#Label|guid"
    // "5;#Label|guid;6;#Label2|guid2"
    // "Label1; Label2" (FieldValuesAsText)
    if (trimmed.includes("|") || trimmed.includes(";#")) {
      const chunks = trimmed.split(";#");
      const labels: string[] = [];

      chunks.forEach((chunk) => {
        const piece = chunk.trim();
        if (!piece || piece === "-1" || /^\d+$/.test(piece)) {
          return;
        }

        const labelPart = piece.includes("|")
          ? piece.split("|")[0].trim()
          : piece;
        if (
          labelPart &&
          !isNumericTaxonomyLabel(labelPart) &&
          !GUID_REGEX.test(labelPart)
        ) {
          labels.push(labelPart);
        }
      });

      if (labels.length) {
        return labels;
      }
    }

    return trimmed
      .split(";")
      .map((value) => value.trim())
      .filter(
        (value) =>
          value && !isNumericTaxonomyLabel(value) && !GUID_REGEX.test(value),
      );
  }

  if (Array.isArray(field)) {
    return field
      .reduce<string[]>(
        (labels, value) => labels.concat(parseTaxonomyLabels(value)),
        [],
      )
      .filter(Boolean);
  }

  if (Array.isArray(field.results)) {
    return parseTaxonomyLabels(field.results);
  }

  const label = String(field.Label || field.label || field.lookupValue || "")
    .trim();
  if (label && !isNumericTaxonomyLabel(label) && !GUID_REGEX.test(label)) {
    return [label];
  }

  return [];
};

// Convert taxonomy labels into a comma-separated display string.
const parseTaxonomyValue = (field: any): string => {
  return parseTaxonomyLabels(field).join(", ");
};

// Collect taxonomy WssIds from a field payload for TaxonomyHiddenList lookup.
const collectTaxonomyWssIds = (field: any): number[] => {
  if (field === null || field === undefined || field === "") {
    return [];
  }

  if (typeof field === "number" && field > 0) {
    return [field];
  }

  if (typeof field === "string") {
    const ids: number[] = [];
    const parts = field.split(";#");
    parts.forEach((part) => {
      const trimmed = part.trim();
      if (/^\d+$/.test(trimmed) && trimmed !== "-1") {
        ids.push(Number(trimmed));
      }
    });
    return ids;
  }

  if (Array.isArray(field)) {
    return field.reduce<number[]>(
      (ids, value) => ids.concat(collectTaxonomyWssIds(value)),
      [],
    );
  }

  // OData verbose collection shape.
  if (Array.isArray(field.results)) {
    return collectTaxonomyWssIds(field.results);
  }

  const wssId = Number(field.WssId ?? field.wssId ?? 0);
  if (wssId > 0) {
    return [wssId];
  }

  if (isNumericTaxonomyLabel(String(field.Label || field.label || ""))) {
    return [Number(field.Label || field.label)];
  }

  return [];
};

// Collect taxonomy term GUIDs from a field payload.
const collectTaxonomyTermGuids = (field: any): string[] => {
  if (field === null || field === undefined || field === "") {
    return [];
  }

  if (typeof field === "string") {
    const guids: string[] = [];
    const guidMatches = field.match(
      /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/gi,
    );
    if (guidMatches?.length) {
      guids.push(...guidMatches.map((guid) => guid.toLowerCase()));
    }
    return guids;
  }

  if (Array.isArray(field)) {
    return field.reduce<string[]>(
      (guids, value) => guids.concat(collectTaxonomyTermGuids(value)),
      [],
    );
  }

  if (Array.isArray(field.results)) {
    return collectTaxonomyTermGuids(field.results);
  }

  const termGuid = String(field.TermGuid || field.termGuid || "")
    .replace(/[{}]/g, "")
    .trim()
    .toLowerCase();
  return GUID_REGEX.test(termGuid) ? [termGuid] : [];
};

// Find taxonomy-related raw values on a version payload (handles alternate keys).
const getTaxonomyFieldCandidates = (
  payload: Record<string, any> | null | undefined,
  fieldInternalName: string,
): any[] => {
  if (!payload) {
    return [];
  }

  const noteFieldName = `${fieldInternalName}_0`;
  const keys = Object.keys(payload);
  const normalizedTarget = fieldInternalName.toLowerCase();
  const matchedKeys = keys.filter((key) => {
    const normalizedKey = key.toLowerCase().replace(/\.$/, "");
    return (
      normalizedKey === normalizedTarget ||
      normalizedKey === `${normalizedTarget}_0` ||
      normalizedKey === noteFieldName.toLowerCase() ||
      normalizedKey.startsWith(`${normalizedTarget}_`) ||
      // Catch OData-encoded variants for "Asset management"
      (normalizedTarget.includes("asset") &&
        normalizedKey.includes("asset") &&
        normalizedKey.includes("management"))
    );
  });

  return [
    payload[fieldInternalName],
    payload[noteFieldName],
    ...matchedKeys.map((key) => payload[key]),
  ].filter((value) => value !== undefined && value !== null && value !== "");
};

// Resolve Sponsor lookup text from a version/item payload.
const resolveSponsorFromVersion = (
  versionItem: Record<string, any>,
  textValues?: Record<string, any> | null,
  sponsorIdTitleMap?: Map<number, string>,
): string => {
  const fromText =
    parseLookupValue(textValues?.[loanLibraryFields.sponsorName]) ||
    parseLookupValue(textValues?.sponsor);
  if (fromText) {
    return fromText;
  }

  const fromField =
    parseLookupValue(versionItem[loanLibraryFields.sponsorName]) ||
    parseLookupValue(
      getFieldValueFromAllFields(versionItem, loanLibraryFields.sponsorName),
    );
  if (fromField) {
    return fromField;
  }

  const sponsorId = Number(
    versionItem[loanLibraryFields.sponsorNameId] ??
      versionItem[loanLibraryFields.sponsorName]?.LookupId ??
      versionItem[loanLibraryFields.sponsorName]?.lookupId ??
      textValues?.[loanLibraryFields.sponsorNameId] ??
      0,
  );

  if (sponsorId > 0 && sponsorIdTitleMap?.has(sponsorId)) {
    return sponsorIdTitleMap.get(sponsorId) || "";
  }

  return "";
};

// Resolve managed metadata labels from version/item payload (+ optional maps).
const resolveTaxonomyFromVersion = (
  versionItem: Record<string, any>,
  fieldInternalName: string,
  textValues?: Record<string, any> | null,
  wssIdLabelMap?: Map<number, string>,
  termGuidLabelMap?: Map<string, string>,
): string => {
  const noteFieldName = `${fieldInternalName}_0`;
  const displayNameGuess = fieldInternalName
    .replace(/_x0020_/gi, " ")
    .replace(/_/g, " ")
    .trim();

  const candidates = [
    ...getTaxonomyFieldCandidates(textValues, fieldInternalName),
    textValues?.[fieldInternalName],
    textValues?.[noteFieldName],
    textValues?.[displayNameGuess],
    ...getTaxonomyFieldCandidates(versionItem, fieldInternalName),
  ];

  // Prefer readable text values first.
  for (const candidate of candidates) {
    const parsed = parseTaxonomyValue(candidate);
    if (parsed) {
      return parsed;
    }
  }

  // Resolve by WssId (common on historical versions).
  if (wssIdLabelMap?.size) {
    const ids = candidates.reduce<number[]>(
      (all, candidate) => all.concat(collectTaxonomyWssIds(candidate)),
      [],
    );
    const labels = Array.from(new Set(ids))
      .map((id) => wssIdLabelMap.get(id) || "")
      .filter(Boolean);
    if (labels.length) {
      return labels.join(", ");
    }
  }

  // Resolve by TermGuid when Label is missing/numeric.
  if (termGuidLabelMap?.size) {
    const guids = candidates.reduce<string[]>(
      (all, candidate) => all.concat(collectTaxonomyTermGuids(candidate)),
      [],
    );
    const labels = Array.from(new Set(guids))
      .map((guid) => termGuidLabelMap.get(guid) || "")
      .filter(Boolean);
    if (labels.length) {
      return labels.join(", ");
    }
  }

  return "";
};

// Load TaxonomyHiddenList titles for WssIds and/or term GUIDs.
const resolveTaxonomyLabelMaps = async (
  wssIds: number[],
  termGuids: string[],
): Promise<{
  wssIdLabelMap: Map<number, string>;
  termGuidLabelMap: Map<string, string>;
}> => {
  const uniqueIds = Array.from(new Set(wssIds.filter((id) => id > 0)));
  const uniqueGuids = Array.from(
    new Set(
      termGuids
        .map((guid) => guid.replace(/[{}]/g, "").trim().toLowerCase())
        .filter((guid) => GUID_REGEX.test(guid)),
    ),
  );

  const wssIdLabelMap = new Map<number, string>();
  const termGuidLabelMap = new Map<string, string>();

  if (!uniqueIds.length && !uniqueGuids.length) {
    return { wssIdLabelMap, termGuidLabelMap };
  }

  const applyRows = (rows: any[]): void => {
    (rows || []).forEach((row: any) => {
      const id = Number(row.Id ?? row.ID);
      const title = String(row.Title || "").trim();
      const termId = String(row.IdForTerm || "")
        .replace(/[{}]/g, "")
        .trim()
        .toLowerCase();

      if (id > 0 && title) {
        wssIdLabelMap.set(id, title);
      }
      if (termId && title) {
        termGuidLabelMap.set(termId, title);
      }
    });
  };

  const tryLoad = async (list: any): Promise<boolean> => {
    try {
      const filters: string[] = [];
      if (uniqueIds.length) {
        filters.push(uniqueIds.map((id) => `Id eq ${id}`).join(" or "));
      }
      if (uniqueGuids.length) {
        filters.push(
          uniqueGuids.map((guid) => `IdForTerm eq '${guid}'`).join(" or "),
        );
      }

      const filter = filters.map((part) => `(${part})`).join(" or ");
      const rows: any[] = await list.items
        .select("Id", "Title", "IdForTerm")
        .filter(filter)
        .top(Math.max(uniqueIds.length + uniqueGuids.length, 1))();

      applyRows(rows);
      return true;
    } catch (error) {
      console.warn("TaxonomyHiddenList lookup failed:", error);
      return false;
    }
  };

  const rootLoaded = await tryLoad(sp.site.rootWeb.lists.getByTitle("TaxonomyHiddenList"));
  if (!rootLoaded || (!wssIdLabelMap.size && !termGuidLabelMap.size)) {
    await tryLoad(sp.web.lists.getByTitle("TaxonomyHiddenList"));
  }

  return { wssIdLabelMap, termGuidLabelMap };
};

// Read a specific list-item version payload (includes lookup/taxonomy fields).
const getListItemVersionPayload = async (
  itemId: number,
  itemVersionId: number,
): Promise<Record<string, any> | null> => {
  if (!itemId || !itemVersionId) {
    return null;
  }

  try {
    return await sp.web.lists
      .getByTitle(listNames.loan)
      .items.getById(itemId)
      .versions.getById(itemVersionId)();
  } catch (error) {
    console.warn("List item version lookup failed:", error);
    return null;
  }
};

// Read FieldValuesAsText for a specific list-item version.
const getListItemVersionFieldValuesAsText = async (
  itemId: number,
  itemVersionId: number,
): Promise<Record<string, any> | null> => {
  if (!itemId || !itemVersionId) {
    return null;
  }

  try {
    const versionQueryable = sp.web.lists
      .getByTitle(listNames.loan)
      .items.getById(itemId)
      .versions.getById(itemVersionId);

    return await SharePointQueryableInstance(
      versionQueryable,
      "FieldValuesAsText",
    )();
  } catch (error) {
    console.warn("Version FieldValuesAsText lookup failed:", error);
    return null;
  }
};

// Split a comma-separated taxonomy string into individual labels.
const toTaxonomyLabels = (value?: string): string[] => {
  if (!value) return [];
  return value
    .split(",")
    .map((label) => label.trim())
    .filter(Boolean);
};

// Convert a SharePoint version label (for example 2.0 or 2.3) to its
// immutable _vti_history version identifier.
const getFileVersionHistoryId = (versionLabel: string): number => {
  const [majorText, minorText = "0"] = versionLabel.split(".");
  const majorVersion = Number(majorText);
  const minorVersion = Number(minorText);

  if (!Number.isFinite(majorVersion) || !Number.isFinite(minorVersion)) {
    return 0;
  }

  return majorVersion * 512 + minorVersion;
};

// Build the server-relative URL for an exact historical file version.
const buildHistoricalFileUrl = (
  fileServerRelativeUrl: string,
  webServerRelativeUrl: string,
  versionLabel: string,
): string => {
  const versionId = getFileVersionHistoryId(versionLabel);
  if (!versionId || !fileServerRelativeUrl) return "";

  const normalizedWebUrl =
    webServerRelativeUrl === "/"
      ? ""
      : webServerRelativeUrl.replace(/\/+$/, "");
  const filePathWithinWeb = fileServerRelativeUrl.startsWith(normalizedWebUrl)
    ? fileServerRelativeUrl.slice(normalizedWebUrl.length)
    : fileServerRelativeUrl;

  return `${normalizedWebUrl}/_vti_history/${versionId}${
    filePathWithinWeb.startsWith("/") ? filePathWithinWeb : `/${filePathWithinWeb}`
  }`;
};

const isOfficeDocumentName = (fileName: string): boolean => {
  const extension = fileName.split(".").pop()?.toLowerCase() || "";
  return ["doc", "docx", "xls", "xlsx", "xlsm", "ppt", "pptx"].includes(
    extension,
  );
};

const getOfficeDesktopProtocol = (fileName: string): string => {
  const extension = fileName.split(".").pop()?.toLowerCase() || "";
  if (["doc", "docx"].includes(extension)) return "ms-word";
  if (["xls", "xlsx", "xlsm"].includes(extension)) return "ms-excel";
  if (["ppt", "pptx"].includes(extension)) return "ms-powerpoint";
  return "";
};



// Shared CAML view fields used by root and subfolder queries.
const VIEW_FIELDS_XML = `
  <FieldRef Name="ID" /><FieldRef Name="FileRef" /><FieldRef Name="FileLeafRef" />
  <FieldRef Name="FSObjType" /><FieldRef Name="Author" /><FieldRef Name="Created" />
  <FieldRef Name="Modified" /><FieldRef Name="${loanLibraryFields.sponsorName}" />
  <FieldRef Name="${managedMetadataFields.assetManagement}" />
  <FieldRef Name="${managedMetadataFields.legal}" />
  <FieldRef Name="${managedMetadataFields.servicing}" />
`;

// Resolve taxonomy text from a renderListDataAsStream row.
const getTaxonomyFromStreamRow = (item: any, fieldName: string): string => {
  const itemKeys = Object.keys(item || {});
  const matchedKey = itemKeys.find(
    (key) =>
      key.replace(/\.$/, "").toLowerCase() === fieldName.toLowerCase(),
  );

  const candidates = [
    item[fieldName],
    item[`${fieldName}.`],
    matchedKey ? item[matchedKey] : undefined,
    item[`ows_${fieldName}`],
    item[`OData_${fieldName}`],
  ];

  for (const value of candidates) {
    const parsed = parseTaxonomyValue(value);
    if (parsed) {
      return parsed;
    }
  }

  return "";
};

// Normalize SharePoint FSObjType (stream/REST may return "1", 1, or "1;").
const toFolderType = (value: unknown): number => {
  const raw = String(value ?? "").trim();
  const match = raw.match(/\d+/);
  return Number(match?.[0] || 0) === 1 ? 1 : 0;
};

const isFolderRecord = (item?: ILoanRecord | null): boolean =>
  toFolderType(item?.folderType) === 1;

// Keep folders above files in dashboard/folder listings.
const sortFoldersBeforeFiles = (items: ILoanRecord[]): ILoanRecord[] => {
  const folders: ILoanRecord[] = [];
  const files: ILoanRecord[] = [];

  items.forEach((item) => {
    if (isFolderRecord(item)) {
      folders.push(item);
    } else {
      files.push(item);
    }
  });

  const byName = (left: ILoanRecord, right: ILoanRecord): number =>
    String(left.fileName || left.name || "").localeCompare(
      String(right.fileName || right.name || ""),
      undefined,
      { numeric: true, sensitivity: "base" },
    );

  return [...folders.sort(byName), ...files.sort(byName)];
};

// Map a raw renderListDataAsStream row into ILoanRecord.
const mapRowToLoanRecord = (item: any): ILoanRecord => {
  const sponsorLookup = parseLoanSponsorLookup(item);

  const resolvedId = Number(item.ID ?? item.Id ?? 0);
  return {
    id: Number.isFinite(resolvedId) && resolvedId > 0 ? resolvedId : null,
    name: item.FileLeafRef || "",
    fileName: item.FileLeafRef || "",
    fileRef: item.FileRef || "",
    serverRelativeUrl: item.FileRef || "",
    folderType: toFolderType(item.FSObjType),
    sponsor: {
      id: sponsorLookup.id || null,
      sponsorTitle: sponsorLookup.sponsorTitle,
    },
    createdby: item.Author?.[0]?.title || item.Author?.title || "",
    createddate: toSerializableDate(item.Created),
    modifieddate: toSerializableDate(item.Modified),
    assetmanagement: getTaxonomyFromStreamRow(
      item,
      managedMetadataFields.assetManagement,
    ),
    servicing: getTaxonomyFromStreamRow(item, managedMetadataFields.servicing),
    legal: getTaxonomyFromStreamRow(item, managedMetadataFields.legal),
    type: "existing",
  };
};



// ─── File upload managed metadata helpers ───────────────────────────────────
type TaxonomyCategory = IBulkTaxonomyCategory;

const METADATA_TAG_CATEGORIES = {
  "Asset Management": [managedMetadataFields.assetManagement],
  Legal: [managedMetadataFields.legal],
  Servicing: [managedMetadataFields.servicing],
} as const;

const TAXONOMY_CATEGORIES = Object.keys(
  METADATA_TAG_CATEGORIES,
) as TaxonomyCategory[];

const EMPTY_EDIT_TAG_TERM_IDS: Record<TaxonomyCategory, string[]> = {
  "Asset Management": [],
  Legal: [],
  Servicing: [],
};

const TAXONOMY_CATEGORY_ROW_FIELD: Record<
  TaxonomyCategory,
  "assetmanagement" | "legal" | "servicing"
> = {
  "Asset Management": "assetmanagement",
  Legal: "legal",
  Servicing: "servicing",
};

const normalizeTaxonomyGuid = (guid: string | undefined): string =>
  (guid || "").replace(/[{}]/g, "").trim().toLowerCase();

const termIdsMatch = (left: string, right: string): boolean =>
  left.trim().toLowerCase() === right.trim().toLowerCase();

const getTermId = (term: ITermStoreTerm): string =>
  normalizeTaxonomyGuid(term.id || term.Id);

const getDefaultTermLabel = (term: ITermStoreTerm): string => {
  const labels = term.labels || [];
  const preferred =
    labels.find((label) => label.isDefault)?.name || labels[0]?.name || "";
  return preferred.trim();
};

const mapTermToTreeNode = (term: ITermStoreTerm): TreeNode => {
  const termId = getTermId(term);
  const children = (term.children || []).map(mapTermToTreeNode);
  const label = getDefaultTermLabel(term);
  return {
    key: termId,
    label,
    data: { termId, label },
    children,
    leaf: children.length === 0,
    selectable: true,
  };
};

const buildTreeFromFlatTerms = (terms: ITermStoreTerm[]): TreeNode[] => {
  const termMap = new Map<string, TreeNode>();
  const roots: TreeNode[] = [];

  for (const term of terms) {
    const termId = getTermId(term);
    if (!termId) continue;
    termMap.set(termId, mapTermToTreeNode({ ...term, children: [] }));
  }

  for (const term of terms) {
    const termId = getTermId(term);
    if (!termId || !termMap.has(termId)) continue;
    const node = termMap.get(termId)!;
    const parentId = normalizeTaxonomyGuid(term.parent?.id);
    if (parentId && termMap.has(parentId)) {
      const parent = termMap.get(parentId)!;
      parent.children = parent.children || [];
      parent.children.push(node);
      parent.leaf = false;
    } else {
      roots.push(node);
    }
  }

  return roots;
};

const fetchTermStoreJson = async (url: string): Promise<any | null> => {
  const response = await fetch(url, {
    method: "GET",
    headers: { Accept: "application/json;odata=nometadata" },
    credentials: "same-origin",
  });
  if (!response.ok) return null;
  return response.json();
};

const loadLegacyTermChildren = async (
  siteUrl: string,
  termSetId: string,
  parentTermId?: string,
): Promise<ITermStoreTerm[]> => {
  const setId = normalizeTaxonomyGuid(termSetId);
  const parentPath = parentTermId
    ? `/terms/${normalizeTaxonomyGuid(parentTermId)}/getlegacychildren`
    : "/getlegacychildren";
  const payload = await fetchTermStoreJson(
    `${siteUrl}/_api/v2.1/termStore/termSets/${setId}${parentPath}?$select=id,labels,childrenCount`,
  );
  return payload?.value || [];
};

const loadTermSetTreeLegacy = async (
  siteUrl: string,
  termSetId: string,
  parentTermId?: string,
): Promise<TreeNode[]> => {
  const terms = await loadLegacyTermChildren(siteUrl, termSetId, parentTermId);
  const nodes: TreeNode[] = [];

  for (const term of terms) {
    const termId = getTermId(term);
    if (!termId) continue;
    const children =
      (term.childrenCount || 0) > 0
        ? await loadTermSetTreeLegacy(siteUrl, termSetId, termId)
        : [];
    const label = getDefaultTermLabel(term);
    nodes.push({
      key: termId,
      label,
      data: { termId, label },
      children,
      leaf: children.length === 0,
      selectable: true,
    });
  }

  return nodes;
};

const loadTermSetTree = async (
  termSetId: string,
  groupId?: string,
): Promise<TreeNode[]> => {
  const { Url } = await sp.web.select("Url")();
  const setId = normalizeTaxonomyGuid(termSetId);
  let group = groupId ? normalizeTaxonomyGuid(groupId) : "";

  if (!group) {
    const setMeta = await fetchTermStoreJson(
      `${Url}/_api/v2.1/termStore/sets/${setId}`,
    );
    group = normalizeTaxonomyGuid(setMeta?.parent?.id || setMeta?.groupId);
  }

  const urls = [
    group
      ? `${Url}/_api/v2.1/termStore/groups/${group}/sets/${setId}/terms?$expand=children($levels=max)`
      : "",
    `${Url}/_api/v2.1/termStore/sets/${setId}/terms?$expand=children($levels=max)`,
    `${Url}/_api/v2.1/termStore/sets/${setId}/terms?$top=500`,
  ].filter(Boolean);

  for (const url of urls) {
    const payload = await fetchTermStoreJson(url);
    const terms: ITermStoreTerm[] = payload?.value || [];
    if (!terms.length) continue;

    const hasNestedChildren = terms.some(
      (term) => (term.children || []).length > 0,
    );
    if (hasNestedChildren) {
      return terms.map(mapTermToTreeNode);
    }

    if (terms.some((term) => term.parent?.id)) {
      const flatTree = buildTreeFromFlatTerms(terms);
      if (flatTree.length) return flatTree;
    }

    return terms.map(mapTermToTreeNode);
  }

  return loadTermSetTreeLegacy(Url, setId);
};

const resolveTaxonomyFieldForCategory = async (
  category: TaxonomyCategory,
): Promise<ITaxonomyFieldInfo | null> => {
  for (const name of METADATA_TAG_CATEGORIES[category]) {
    try {
      const field: any = await sp.web.lists
        .getByTitle(listNames.loan)
        .fields.getByInternalNameOrTitle(name)
        .select("InternalName", "TermSetId", "SspId", "TypeAsString")();

      if (field?.TermSetId) {
        return {
          category,
          internalName: field.InternalName,
          termSetId: normalizeTaxonomyGuid(field.TermSetId),
          groupId: field.SspId
            ? normalizeTaxonomyGuid(field.SspId)
            : undefined,
        };
      }
    } catch {
      // Try next candidate.
    }
  }
  return null;
};

const loadManagedMetadataTagTrees = async (): Promise<{
  trees: Record<TaxonomyCategory, TreeNode[]>;
  fields: Record<TaxonomyCategory, string>;
}> => {
  const trees = {} as Record<TaxonomyCategory, TreeNode[]>;
  const fields = {} as Record<TaxonomyCategory, string>;
  const fieldInfos = (
    await Promise.all(
      TAXONOMY_CATEGORIES.map((category) =>
        resolveTaxonomyFieldForCategory(category),
      ),
    )
  ).filter((field): field is ITaxonomyFieldInfo => field !== null);

  await Promise.all(
    fieldInfos.map(async (info) => {
      try {
        trees[info.category] = await loadTermSetTree(
          info.termSetId,
          info.groupId,
        );
        fields[info.category] = info.internalName;
      } catch (error) {
        console.error(`loadManagedMetadataTagTrees ${info.category}:`, error);
        trees[info.category] = [];
      }
    }),
  );

  return { trees, fields };
};

let cachedTreesPromise: Promise<{
  trees: Record<TaxonomyCategory, TreeNode[]>;
  fields: Record<TaxonomyCategory, string>;
}> | null = null;

const loadManagedMetadataTagTreesCached = (): Promise<{
  trees: Record<TaxonomyCategory, TreeNode[]>;
  fields: Record<TaxonomyCategory, string>;
}> => {
  if (!cachedTreesPromise) {
    cachedTreesPromise = loadManagedMetadataTagTrees();
  }
  return cachedTreesPromise;
};

const findTermInTree = (
  nodes: TreeNode[],
  termId: string,
): TreeNode | null => {
  for (const node of nodes) {
    if (termIdsMatch(String(node.key), termId)) return node;
    if (node.children?.length) {
      const match = findTermInTree(node.children, termId);
      if (match) return match;
    }
  }
  return null;
};

const findNodeLabel = (nodes: TreeNode[], termId: string): string => {
  for (const node of nodes) {
    if (termIdsMatch(String(node.key), termId)) {
      return String(node.label || node.data?.label || "");
    }
    if (node.children?.length) {
      const childLabel = findNodeLabel(node.children, termId);
      if (childLabel) return childLabel;
    }
  }
  return "";
};

const buildTaxonomyTags = (
  termIds: string[],
  category: TaxonomyCategory,
  trees: Record<TaxonomyCategory, TreeNode[]>,
  fields: Record<TaxonomyCategory, string>,
): ITaxonomyTag[] =>
  termIds
    .map((termId) => {
      const node = findTermInTree(trees[category] || [], termId);
      if (node?.data && fields[category]) {
        return {
          termId: String(node.key),
          label: node.data.label || String(node.label),
          fieldInternalName: fields[category],
          category,
        };
      }
      if (!fields[category]) return null;
      return {
        termId,
        label: findNodeLabel(trees[category] || [], termId) || termId,
        fieldInternalName: fields[category],
        category,
      };
    })
    .filter((tag): tag is ITaxonomyTag => tag !== null);

const formatTaxonomyFieldValue = (label: string, termId: string): string => {
  const termGuid = termId.replace(/[{}]/g, "").trim();
  return `${label}|${termGuid}`;
};

const getValidateUpdateFailures = (result: any): any[] => {
  const entries = Array.isArray(result?.value)
    ? result.value
    : Array.isArray(result?.d?.ValidateUpdateListItem?.results)
      ? result.d.ValidateUpdateListItem.results
      : Array.isArray(result)
        ? result
        : [];
  return entries.filter(
    (entry: any) => entry?.HasException || entry?.ErrorMessage,
  );
};

const applyTaxonomyToListItem = async (
  itemId: number,
  tags: ITaxonomyTag[],
): Promise<void> => {
  if (!tags.length) return;
  const fieldInternalName = tags[0].fieldInternalName;
  if (!fieldInternalName) {
    throw new Error(`No SharePoint field mapped for ${tags[0].category}`);
  }

  const wireValues = tags.map((tag) =>
    formatTaxonomyFieldValue(tag.label, tag.termId),
  );
  const fieldValues = [
    wireValues.join(";"),
    wireValues.map((value) => `-1;#${value}`).join(";#"),
  ];

  let lastError = "Failed to update managed metadata";
  for (const fieldValue of fieldValues) {
    try {
      const result: any = await sp.web.lists
        .getByTitle(listNames.loan)
        .items.getById(itemId)
        .validateUpdateListItem(
          [{ FieldName: fieldInternalName, FieldValue: fieldValue }],
          true,
        );
      const failures = getValidateUpdateFailures(result);
      if (!failures.length) return;
      lastError =
        failures[0]?.ErrorMessage || failures[0]?.Message || lastError;
    } catch (error) {
      lastError = error instanceof Error ? error.message : String(error);
    }
  }
  throw new Error(lastError);
};

const findTermIdsByLabels = (
  nodes: TreeNode[],
  labels: string[],
): string[] => {
  if (!labels.length) return [];
  const normalizedLabels = new Set(
    labels.map((label) => label.trim().toLowerCase()),
  );
  const termIds: string[] = [];

  const walk = (treeNodes: TreeNode[]): void => {
    treeNodes.forEach((node) => {
      const label = String(node.label || node.data?.label || "")
        .trim()
        .toLowerCase();
      if (normalizedLabels.has(label)) {
        termIds.push(String(node.key));
      }
      if (node.children?.length) {
        walk(node.children);
      }
    });
  };

  walk(nodes);
  return termIds;
};

const buildTaxonomyDisplayValue = (
  termIds: string[],
  category: TaxonomyCategory,
  trees: Record<TaxonomyCategory, TreeNode[]>,
): string =>
  termIds
    .map((termId) => findNodeLabel(trees[category] || [], termId))
    .filter(Boolean)
    .join(", ");

const resolveTermIdsForCategory = (
  rawField: any,
  rowLabels: string,
  tree: TreeNode[],
): string[] => {
  const fromGuids = collectTaxonomyTermGuids(rawField);
  if (fromGuids.length) {
    return fromGuids;
  }
  return findTermIdsByLabels(tree, toTaxonomyLabels(rowLabels));
};

const updateTaxonomyFieldOnListItem = async (
  itemId: number,
  fieldInternalName: string,
  tags: ITaxonomyTag[],
): Promise<void> => {
  if (!fieldInternalName) return;

  if (!tags.length) {
    const result: any = await sp.web.lists
      .getByTitle(listNames.loan)
      .items.getById(itemId)
      .validateUpdateListItem(
        [{ FieldName: fieldInternalName, FieldValue: "" }],
        true,
      );
    const failures = getValidateUpdateFailures(result);
    if (failures.length) {
      throw new Error(
        failures[0]?.ErrorMessage ||
          failures[0]?.Message ||
          "Failed to clear tags",
      );
    }
    return;
  }

  await applyTaxonomyToListItem(itemId, tags);
};

const detectTaxonomyCategoryFromPath = (
  folderPath: string,
): TaxonomyCategory | null => {
  if (!folderPath) return null;
  if (folderPath.includes("Asset Management")) return "Asset Management";
  if (folderPath.includes("CSP Legal")) return "Legal";
  if (folderPath.includes("Servicing")) return "Servicing";
  return null;
};


/* eslint-disable @typescript-eslint/no-floating-promises */

// Multi-select managed metadata tag picker (portaled OverlayPanel — not clipped by modal overflow).
const TaxonomyTagPicker = ({
  category,
  tree,
  value,
  displayLabels: displayLabelsProp,
  placeholder = "Select tags",
  disabled = false,
  onChange,
}: ITaxonomyTagPickerProps): React.ReactElement => {
  const overlayRef = useRef<OverlayPanel>(null);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const [overlayVisible, setOverlayVisible] = useState(false);
  const [selectedTermIds, setSelectedTermIds] = useState<string[]>(value);
  const [selectedLabels, setSelectedLabels] = useState<string[]>([]);
  const selectedTermIdsRef = useRef<string[]>(value);
  const selectedLabelsRef = useRef<string[]>([]);

  const syncSelectionFromValue = useCallback(
    (termIds: string[], labelsOverride?: string[]): void => {
      selectedTermIdsRef.current = termIds;
      setSelectedTermIds(termIds);
      if (!termIds.length) {
        selectedLabelsRef.current = [];
        setSelectedLabels([]);
        return;
      }

      const labels: string[] = [];
      termIds.forEach((termId, index) => {
        labels.push(
          labelsOverride?.[index] ||
            displayLabelsProp?.[index] ||
            findNodeLabel(tree, termId) ||
            "",
        );
      });
      const resolvedLabels = labels.filter(Boolean);
      selectedLabelsRef.current = resolvedLabels;
      setSelectedLabels(resolvedLabels);
    },
    [displayLabelsProp, tree],
  );

  useEffect(() => {
    syncSelectionFromValue(value);
  }, [value, syncSelectionFromValue]);

  useEffect(() => {
    if (disabled || !category) {
      overlayRef.current?.hide();
      setOverlayVisible(false);
    }
  }, [category, disabled]);

  useEffect(() => {
    if (!overlayVisible) return;
    const onDocumentMouseDown = (event: MouseEvent): void => {
      const target = event.target as HTMLElement | null;
      if (!target) return;
      if (
        triggerRef.current?.contains(target) ||
        target.closest?.(".p-overlaypanel") ||
        target.closest?.(`.${styles.taxonomyOverlay}`)
      ) {
        return;
      }
      overlayRef.current?.hide();
      setOverlayVisible(false);
    };
    document.addEventListener("mousedown", onDocumentMouseDown);
    return () => document.removeEventListener("mousedown", onDocumentMouseDown);
  }, [overlayVisible]);

  const resolvedLabel =
    value.length === 0
      ? ""
      : value
          .map((termId) => findNodeLabel(tree, termId))
          .filter(Boolean)
          .join(", ") ||
        (displayLabelsProp || []).join(", ") ||
        selectedLabels.join(", ");
  const hasSelection = value.length > 0;

  const openOverlay = (event: React.MouseEvent<HTMLButtonElement>): void => {
    if (disabled || !category) return;
    overlayRef.current?.show(event, event.currentTarget);
    setOverlayVisible(true);
  };

  const closeOverlay = (): void => {
    overlayRef.current?.hide();
    setOverlayVisible(false);
  };

  const toggleOverlay = (event: React.MouseEvent<HTMLButtonElement>): void => {
    event.preventDefault();
    event.stopPropagation();
    if (overlayVisible) {
      closeOverlay();
      return;
    }
    openOverlay(event);
  };

  const handleToggle = (termId: string, label: string): void => {
    const currentTermIds = selectedTermIdsRef.current;
    const currentLabels = selectedLabelsRef.current;
    const isSelected = currentTermIds.some((id) => termIdsMatch(id, termId));
    const nextIds = isSelected
      ? currentTermIds.filter((id) => !termIdsMatch(id, termId))
      : [...currentTermIds, termId];

    syncSelectionFromValue(
      nextIds,
      isSelected
        ? currentLabels.filter(
            (_, index) => !termIdsMatch(currentTermIds[index], termId),
          )
        : [...currentLabels, label],
    );
    onChange(nextIds);
  };

  const nodeTemplate = (node: TreeNode): React.ReactElement => {
    const termId = String(node.key);
    const label = String(node.label || node.data?.label || "");
    const isSelected = selectedTermIds.some((id) => termIdsMatch(id, termId));

    return (
      <span
        role="button"
        tabIndex={0}
        data-selected={isSelected ? "true" : "false"}
        className={styles.copyMoveNode}
        onClick={(e) => {
          e.preventDefault();
          e.stopPropagation();
          handleToggle(termId, label);
        }}
        onKeyDown={(e) => {
          if (e.key === "Enter" || e.key === " ") {
            e.preventDefault();
            e.stopPropagation();
            handleToggle(termId, label);
          }
        }}
      >
        <i className={`pi pi-tag ${styles.uploadTagIcon}`} />
        <span className={styles.copyMoveNodeLabel} title={label}>
          {label}
        </span>
        <i
          className={`pi pi-times ${styles.taxonomyTagRemoveIcon}`}
          title={isSelected ? "Remove tag" : undefined}
          aria-hidden={!isSelected}
          aria-label={isSelected ? `Remove ${label}` : undefined}
        />
      </span>
    );
  };

  return (
    <div
      className={styles.taxonomyTagPickerRoot}
      data-open={overlayVisible ? "true" : "false"}
    >
      <button
        ref={triggerRef}
        type="button"
        className={styles.taxonomyTagPicker}
        data-has-selection={hasSelection ? "true" : "false"}
        data-category-selected={category ? "true" : "false"}
        data-open={overlayVisible ? "true" : "false"}
        disabled={disabled || !category}
        aria-expanded={overlayVisible}
        onClick={toggleOverlay}
      >
        <span
          className={
            hasSelection ? styles.taxonomyTagValue : styles.uploadPathPlaceholder
          }
          title={hasSelection ? resolvedLabel : undefined}
        >
          {!category
            ? "Select a tag category first"
            : !tree.length
              ? `No ${category} terms found`
              : resolvedLabel || placeholder}
        </span>
        <i
          className={`pi ${
            overlayVisible ? "pi-angle-up" : "pi-angle-down"
          } ${styles.uploadPathPickerIcon}`}
        />
      </button>

      <OverlayPanel
        ref={overlayRef}
        className={styles.taxonomyOverlay}
        dismissable={false}
        appendTo={typeof document !== "undefined" ? document.body : undefined}
        onHide={() => setOverlayVisible(false)}
      >
        <div className={styles.taxonomyOverlayTitle}>
          <span>{category ? `${category} tags` : "Tags"}</span>
          <span className={styles.taxonomyOverlayHint}>
            Click again to remove
          </span>
        </div>
        <div className={styles.taxonomyTreePanel}>
          {tree.length ? (
            <Tree
              className={styles.taxonomyTagTree}
              value={tree}
              nodeTemplate={nodeTemplate}
              propagateSelectionUp={false}
              propagateSelectionDown={false}
            />
          ) : (
            <div className={styles.copyMoveStatus}>No terms available</div>
          )}
        </div>
      </OverlayPanel>
    </div>
  );
};

const Loan = (props: ILoanProps) => {
  const dispatch: any = useDispatch();
  const [loader, setLoader] = useState(false);
  const [drpdown, setDrpdown] = useState<IAllDropdowns>({ sponsor: [] });
  const [mainFolders, setMainFolders] = useState<ILoanRecord[]>([]);

  // Store filtered rows currently rendered in the table.
  const [displayItems, setDisplayItems] = useState<ILoanRecord[]>([]);

  // Track current folder path where empty means dashboard root.
  const [currentFolder, setCurrentFolder] = useState("");
  // Outermost linked-folder path the user opened; New is hidden under this tree.
  const [linkedFolderAnchor, setLinkedFolderAnchor] = useState<string | null>(
    null,
  );

  // Keep per-level search and sponsor filter state.
  const [filter, setFilter] = useState<ILoanFilterState>(EMPTY_FILTER);

  // Cache folder content by path to avoid repeated SharePoint fetches.
  // Populated on first visit to each folder. Lets Search/Filter/Reset and
  // breadcrumb back-navigation work instantly without re-hitting SharePoint.
  // Loan search cache keys are `${loanRoot}::${keyword}` (Search API results).
  const folderCacheRef = useRef<Map<string, ILoanRecord[]>>(new Map());
  const loanTreeCacheRef = useRef<Map<string, ILoanRecord[]>>(new Map());
  const loanTreeLoadPromisesRef = useRef<Map<string, Promise<ILoanRecord[]>>>(
    new Map(),
  );
  const selectedLoanRootRef = useRef("");
  const currentFolderRef = useRef("");
  const filterRef = useRef<ILoanFilterState>(EMPTY_FILTER);
  const officeEditSessionUntilRef = useRef(0);
  const lastExternalEditRefreshAtRef = useRef(0);
  const externalEditRefreshPromiseRef = useRef<Promise<void> | null>(null);
  const [loanTreeSearchLoading, setLoanTreeSearchLoading] = useState(false);

  currentFolderRef.current = currentFolder;
  filterRef.current = filter;

  const clearFolderCaches = (): void => {
    folderCacheRef.current.clear();
    loanTreeCacheRef.current.clear();
    loanTreeLoadPromisesRef.current.clear();
  };

  const syncSelectedLoanRoot = (folderPath: string): void => {
    const loanRoot = getLoanRootPath(folderPath, mainFolders);
    selectedLoanRootRef.current = loanRoot
      ? normalizeSharePointPath(loanRoot)
      : "";
  };

  const getActiveLoanRoot = (folderPath: string): string | null => {
    if (selectedLoanRootRef.current) {
      return selectedLoanRootRef.current;
    }

    const loanRoot = getLoanRootPath(folderPath, mainFolders);
    return loanRoot ? normalizeSharePointPath(loanRoot) : null;
  };

  const getSelectedLoanLabel = (): string => {
    const loanRoot = getActiveLoanRoot(currentFolder);
    if (!loanRoot) {
      return "";
    }

    const loanRecord = mainFolders.find((loan) =>
      pathsEqual(loan.fileRef, loanRoot),
    );
    if (loanRecord?.fileName) {
      return loanRecord.fileName;
    }

    const parts = loanRoot.split("/").filter(Boolean);
    return parts[parts.length - 1] || "";
  };

  // Source file path highlighted after "Go to Parent File" navigation.
  const [highlightedOriginalFilePath, setHighlightedOriginalFilePath] =
    useState("");

  const menu = useRef<Menu>(null);
  const menuRef = useRef<Menu>(null);
  const selectedRowRef = useRef<any>(null);
  const rowActionMenuOpenRef = useRef(false);
  const suppressRowMenuOutsideCloseRef = useRef(false);

  const [rowMenuItems, setRowMenuItems] = useState<any[]>([]);
  const [selectedFolder, setSelectedFolder] = useState<any>(null);
  const [showRename, setShowRename] = useState(false);
  const [folderName, setFolderName] = useState("");
  const [showLinkDialog, setShowLinkDialog] = useState(false);
  const [showVersionHistory, setShowVersionHistory] = React.useState(false);
  const [versionHistory, setVersionHistory] = React.useState<IVersionHistoryRow[]>(
    [],
  );
  const [versionHistoryTarget, setVersionHistoryTarget] =
    useState<ILoanRecord | null>(null);
  const [versionHistoryLoading, setVersionHistoryLoading] = useState(false);
  const [versionActionDialog, setVersionActionDialog] =
    useState<IVersionActionDialog>(EMPTY_VERSION_ACTION);
  const [versionActionLoading, setVersionActionLoading] = useState(false);
  const [versionDetails, setVersionDetails] =
    useState<IVersionHistoryRow | null>(null);
  const [showCreateFolder, setShowCreateFolder] = useState(false);
  const [isRequestFolderDialog, setIsRequestFolderDialog] = useState(false);
  const isRequestFolderDialogRef = useRef(false);
  const [requestFolderLoading, setRequestFolderLoading] = useState(false);
  const [showFileUpload, setShowFileUpload] = useState(false);
  const [uploadFiles, setUploadFiles] = useState<ILocalUploadFile[]>([]);
  const [uploadEmptyFolders, setUploadEmptyFolders] = useState<string[]>([]);
  const [uploadDragOver, setUploadDragOver] = useState(false);
  const [uploadTagCategory, setUploadTagCategory] =
    useState<TaxonomyCategory | null>(null);
  const [uploadTagTermIds, setUploadTagTermIds] = useState<string[]>([]);
  const [uploadTagTrees, setUploadTagTrees] = useState<
    Record<TaxonomyCategory, TreeNode[]>
  >({} as Record<TaxonomyCategory, TreeNode[]>);
  const [uploadTagFields, setUploadTagFields] = useState<
    Record<TaxonomyCategory, string>
  >({} as Record<TaxonomyCategory, string>);
  const [uploadTagsLoading, setUploadTagsLoading] = useState(false);
  const [showEditTagDialog, setShowEditTagDialog] = useState(false);
  const [editTagTarget, setEditTagTarget] = useState<ILoanRecord | null>(null);
  const [editTagCategory, setEditTagCategory] =
    useState<TaxonomyCategory | null>(null);
  const [editTagLoading, setEditTagLoading] = useState(false);
  const [editTagSaving, setEditTagSaving] = useState(false);
  const [editTagTermIds, setEditTagTermIds] = useState<
    Record<TaxonomyCategory, string[]>
  >({ ...EMPTY_EDIT_TAG_TERM_IDS });
  const [editTagTrees, setEditTagTrees] = useState<
    Record<TaxonomyCategory, TreeNode[]>
  >({} as Record<TaxonomyCategory, TreeNode[]>);
  const [editTagFields, setEditTagFields] = useState<
    Record<TaxonomyCategory, string>
  >({} as Record<TaxonomyCategory, string>);
  const [showRequestTagDialog, setShowRequestTagDialog] = useState(false);
  const [requestTagName, setRequestTagName] = useState("");
  const [requestTagType, setRequestTagType] = useState<string | null>(null);
  const [requestTagSaving, setRequestTagSaving] = useState(false);
  const [fileUploading, setFileUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState({
    completed: 0,
    total: 0,
    currentFileName: "",
    successCount: 0,
    failCount: 0,
    phase: "uploading" as "uploading" | "complete",
  });
  const fileUploadInputRef = useRef<HTMLInputElement | null>(null);
  const folderUploadInputRef = useRef<HTMLInputElement | null>(null);
  const preserveFileUploadStateOnOpenRef = useRef(false);
  const [showDeleteDialog, setshowDeleteDialog] = useState(false);
  const [deleteTargets, setDeleteTargets] = useState<ILoanRecord[]>([]);
  const [deleteLoading, setDeleteLoading] = useState(false);
  const [selectedItems, setSelectedItems] = useState<ILoanRecord[]>([]);
  const [tableFirst, setTableFirst] = useState(0);
  const [tableRowsPerPage, setTableRowsPerPage] = useState(10);
  const [showShareDialog, setShowShareDialog] = useState(false);
  const [shareDialogUrl, setShareDialogUrl] = useState("");
  const [shareItemName, setShareItemName] = useState("");
  const [folderTree, setFolderTree] = useState<TreeNode[]>([]);
  const [copyMoveExpandedKeys, setCopyMoveExpandedKeys] = useState<
    Record<string, boolean>
  >({});
  const [selectedDestination, setSelectedDestination] =
    useState<IFolderDestination | null>(null);
  const [copyMoveTreeLoading, setCopyMoveTreeLoading] = useState(false);
  const [showCopyMoveDialog, setShowCopyMoveDialog] = useState(false);
  const [showHyperlinkDialog, setShowHyperlinkDialog] = useState(false);

  // Dropdown/menu panels must sit above loanOverlay (1000000).
  const loanPrimePortalProps = {
    hideOverlaysOnDocumentScrolling: false,
    autoZIndex: true,
    zIndex: {
      modal: 1100000,
      overlay: 1100000,
      menu: 1100000,
      tooltip: 1100100,
    },
  };

  const isPrimeOverlayTarget = (target: EventTarget | null): boolean => {
    if (!(target instanceof Element)) return false;
    return !!target.closest(
      ".p-multiselect-panel, .p-dropdown-panel, .p-autocomplete-panel, .p-overlaypanel, .p-menu, .p-treeselect-panel, .p-datepicker, .p-connected-overlay",
    );
  };

  // Custom portal modal — same pattern as Sponsor (no white SP header/nav sheet).
  const renderLoanPortalModal = (
    open: boolean,
    onClose: () => void,
    content: React.ReactNode,
    modalClassName?: string,
    options?: { allowMaskClose?: boolean },
  ): React.ReactNode => {
    if (!open || typeof document === "undefined") return null;
    const allowMaskClose = options?.allowMaskClose !== false;
    return createPortal(
      <PrimeReactProvider value={loanPrimePortalProps}>
        <div
          className={styles.loanOverlay}
          role="presentation"
          onMouseDown={(e) => {
            if (!allowMaskClose) return;
            if (isPrimeOverlayTarget(e.target)) return;
            if (e.target === e.currentTarget) onClose();
          }}
        >
          <div
            className={`${styles.loanModal}${
              modalClassName ? ` ${modalClassName}` : ""
            }`}
            role="dialog"
            aria-modal="true"
            onMouseDown={(e) => e.stopPropagation()}
          >
            {content}
          </div>
        </div>
      </PrimeReactProvider>,
      document.body,
    );
  };
  const [hyperlinkTarget, setHyperlinkTarget] = useState<ILoanRecord | null>(
    null,
  );
  const [hyperlinkTargets, setHyperlinkTargets] = useState<ILoanRecord[]>([]);
  const [hyperlinkSourceLoan, setHyperlinkSourceLoan] =
    useState<ILoanRecord | null>(null);
  const [hyperlinkLoanOptions, setHyperlinkLoanOptions] = useState<ILoanRecord[]>(
    [],
  );
  const [selectedHyperlinkLoans, setSelectedHyperlinkLoans] = useState<
    ILoanRecord[]
  >([]);
  const [hyperlinkLoading, setHyperlinkLoading] = useState(false);
  const [copyMoveOperation, setCopyMoveOperation] = useState<"copy" | "move">(
    "copy",
  );
  const [copyMoveTargets, setCopyMoveTargets] = useState<ILoanRecord[]>([]);
  const copyMoveTargetsRef = useRef<ILoanRecord[]>([]);
  const shareIframeRef = useRef<HTMLIFrameElement>(null);
  const copyMoveOperationRef = useRef<"copy" | "move">("copy");
  const copyMoveLibraryRootRef = useRef<IFolderDestination | null>(null);
  const copyMoveLoadedPathsRef = useRef<Set<string>>(new Set());
  const copyMoveLoadingPathsRef = useRef<Set<string>>(new Set());
  const isAdmin: boolean = useSelector((e: any) => e.MainSPContext.isAdmin);

  // Folder depth after the document library root (0 = dashboard).
  // Example: library/1234/12345/123456 → depth 3
  const getFolderDepth = (): number => {
    if (!currentFolder) return 0;
    const parts = currentFolder.split("/").filter(Boolean);
    const libraryIndex = parts.indexOf(LIBRARY_NAME);
    if (libraryIndex < 0) return 0;
    return Math.max(0, parts.length - libraryIndex - 1);
  };

  // User-facing levels: CSP Loan Files = level 1, Loan Number = level 2.
  // Depth 0/1 → Request button; no multiselect.
  // Depth 2+ → New menu + multiselect (Download / Move / Copy / Delete).
  // Inside a linked folder tree → hide New (linked content is read-only for create).
  const currentFolderDepth = getFolderDepth();
  const isInsideLinkedFolder =
    !!linkedFolderAnchor &&
    !!currentFolder &&
    isFolderDescendantOrSelf(linkedFolderAnchor, currentFolder);
  const canShowNewButton = currentFolderDepth >= 2 && !isInsideLinkedFolder;
  const canShowRequestFolder =
    currentFolderDepth === 0 || currentFolderDepth === 1;
  const canShowMultiSelect = currentFolderDepth >= 2;
  const canShowItemActions = currentFolderDepth >= 1;

  const getLoanItemSelectionKey = (item: ILoanRecord): string => {
    if (item.isHyperlink) {
      return `hl-${item.mappingId || item.id || 0}-${normalizeSharePointPath(
        item.fileRef || item.serverRelativeUrl || item.fileName || "",
      )}`.toLowerCase();
    }
    return normalizeSharePointPath(
      item.fileRef || item.serverRelativeUrl || `id-${item.id}-${item.fileName}`,
    ).toLowerCase();
  };

  const tableRows = useMemo(
    () =>
      displayItems.map((item) => ({
        ...item,
        selectionKey: getLoanItemSelectionKey(item),
      })),
    [displayItems],
  );

  const getBulkActionItems = (items: ILoanRecord[] = selectedItems): ILoanRecord[] =>
    items.filter((item) => !item.isHyperlink && !!String(item.fileRef || "").trim());

  // Hyperlink works for real files and folders (not existing hyperlink rows).
  const getHyperlinkableItems = (
    items: ILoanRecord[] = selectedItems,
  ): ILoanRecord[] =>
    getBulkActionItems(items)
      .map((item) =>
        isFolderRecord(item) ? { ...item, folderType: 1 as const } : item,
      )
      .filter((item) => item.id != null && Number(item.id) > 0);

  const clearTableSelection = (): void => {
    setSelectedItems([]);
  };

  const getCurrentPageRows = (
    rows: ILoanRecord[] = tableRows,
    first = tableFirst,
    rowsPerPage = tableRowsPerPage,
  ): ILoanRecord[] => {
    const start = Math.max(0, first);
    return rows.slice(start, start + Math.max(1, rowsPerPage));
  };

  const isRowSelected = (row: ILoanRecord): boolean => {
    const rowKey = getLoanItemSelectionKey(row);
    return selectedItems.some(
      (item) => getLoanItemSelectionKey(item) === rowKey,
    );
  };

  // Reset to first page when the folder contents change.
  useEffect(() => {
    setTableFirst(0);
  }, [currentFolder, tableRows.length]);

  // Multiselect only at depth 2+; keep selection on the current page only.
  useEffect(() => {
    if (!canShowMultiSelect) {
      setSelectedItems((previous) => (previous.length ? [] : previous));
      return;
    }

    setSelectedItems((previous) => {
      if (!previous.length) return previous;
      const pageRowsByKey = new Map(
        getCurrentPageRows().map((row) => [
          String((row as any).selectionKey),
          row,
        ]),
      );
      const next = previous
        .map((item) => pageRowsByKey.get(getLoanItemSelectionKey(item)))
        .filter(Boolean) as ILoanRecord[];
      if (
        next.length === previous.length &&
        next.every((item, index) => item === previous[index])
      ) {
        return previous;
      }
      return next;
    });
  }, [tableRows, canShowMultiSelect, tableFirst, tableRowsPerPage]);

  // When any item is checkbox-selected, hide Action column; use bulk bar instead.
  const hideActionColumn = selectedItems.length > 0;

  const hideRowActionMenu = (): void => {
    rowActionMenuOpenRef.current = false;
    menuRef.current?.hide({
      currentTarget: document.body,
    } as unknown as React.SyntheticEvent);
  };

  useEffect(() => {
    if (hideActionColumn) {
      hideRowActionMenu();
    }
  }, [hideActionColumn]);

  // Close row ⋯ popup on outside click (PrimeReact overlay listener can miss SPFx clicks).
  useEffect(() => {
    const handleOutsidePointer = (event: Event): void => {
      if (!rowActionMenuOpenRef.current || suppressRowMenuOutsideCloseRef.current) {
        return;
      }

      const target = event.target as HTMLElement | null;
      if (!target) return;
      if (target.closest?.(".p-menu")) return;
      if (
        target.closest?.('[data-row-action-trigger="true"]') ||
        target.closest?.(`.${styles.rowActionBtn}`)
      ) {
        return;
      }

      hideRowActionMenu();
    };

    document.addEventListener("mousedown", handleOutsidePointer, true);
    document.addEventListener("touchstart", handleOutsidePointer, true);
    return () => {
      document.removeEventListener("mousedown", handleOutsidePointer, true);
      document.removeEventListener("touchstart", handleOutsidePointer, true);
    };
  }, []);

  const tableSelectionProps = canShowMultiSelect
    ? {
        selectionMode: "checkbox" as const,
        selection: selectedItems,
        // Header checkbox selects only the current page, not all pages.
        selectionPageOnly: true,
        metaKeySelection: false,
        // Keep multi-select checkbox-only so row/action clicks do not toggle selection.
        onRowClick: (event: { originalEvent: Event }) => {
          event?.originalEvent?.preventDefault?.();
        },
        onSelectionChange: (event: { value: ILoanRecord[] }) => {
          const nextSelection = Array.isArray(event.value) ? event.value : [];
          // Extra guard: never keep items from other pages.
          const pageKeys = new Set(
            getCurrentPageRows().map((row) => getLoanItemSelectionKey(row)),
          );
          const pageOnlySelection = nextSelection.filter((item) =>
            pageKeys.has(getLoanItemSelectionKey(item)),
          );
          if (pageOnlySelection.length > 0) {
            hideRowActionMenu();
          }
          setSelectedItems(pageOnlySelection);
        },
        isDataSelectable: (event: { data: ILoanRecord }) =>
          !event?.data?.isHyperlink,
      }
    : {};

  const openRequestFolderDialog = (): void => {
    setFolderName("");
    isRequestFolderDialogRef.current = true;
    setIsRequestFolderDialog(true);
    setShowCreateFolder(true);
  };

  const markFolderRefreshOnReturn = (): void => {
    // Keep refreshing on tab return for a while so Excel/Word renames show up.
    officeEditSessionUntilRef.current = Date.now() + 30 * 60 * 1000;
  };

  const refreshFolderAfterExternalEditRef = useRef<() => Promise<void>>(
    async () => undefined,
  );

  // When Excel/Word is renamed in another tab, refresh this folder on return.
  useEffect(() => {
    const onVisibilityChange = (): void => {
      if (document.visibilityState === "visible") {
        void refreshFolderAfterExternalEditRef.current();
      }
    };
    const onWindowFocus = (): void => {
      void refreshFolderAfterExternalEditRef.current();
    };

    document.addEventListener("visibilitychange", onVisibilityChange);
    window.addEventListener("focus", onWindowFocus);
    return () => {
      document.removeEventListener("visibilitychange", onVisibilityChange);
      window.removeEventListener("focus", onWindowFocus);
    };
  }, []);

  const createNewOfficeDocument = async (
    kind: NewOfficeDocumentKind,
  ): Promise<void> => {
    if (!currentFolder) {
      toastFunc("error", "Error", "No destination folder selected");
      return;
    }

    const config = NEW_OFFICE_DOCUMENT_CONFIG[kind];
    const folderItems =
      folderCacheRef.current.get(currentFolder) || displayItems;
    const existingNames = new Set(
      folderItems
        .filter((item) => !!String(item.fileName || "").trim())
        .map((item) => String(item.fileName).trim().toLowerCase()),
    );
    const fileName = buildUniqueOfficeFileName(
      config.baseName,
      config.extension,
      existingNames,
    );

    try {
      setLoader(true);
      const content = decodeBase64ToArrayBuffer(config.base64);
      const result = await sp.web
        .getFolderByServerRelativePath(currentFolder)
        .files.add(fileName, content, false);

      const fileItem: any = await result.file.listItemAllFields();
      const itemId = Number(fileItem.Id ?? fileItem.ID);

      const rootLoanFolder = mainFolders.find((folder) =>
        currentFolder.includes(folder.fileRef),
      );
      const sponsorId = rootLoanFolder?.sponsor?.id ?? null;
      if (itemId && sponsorId && sponsorId > 0) {
        await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(itemId)
          .update(buildSponsorLookupUpdatePayload(sponsorId));
      }

      const updatedItems = await fetchFolderContents(currentFolder);
      folderCacheRef.current.set(currentFolder, updatedItems);
      invalidateLoanTreeCacheForPath(currentFolder);
      await refreshCurrentView();

      const serverRelativeUrl =
        String(
          result?.data?.ServerRelativeUrl ||
            `${normalizeSharePointPath(currentFolder)}/${fileName}`,
        ).trim();
      const absoluteUrl = toAbsoluteSharePointUrl(serverRelativeUrl);
      const browserUrl = toBrowserPreviewUrl(absoluteUrl, fileName);
      if (browserUrl) {
        markFolderRefreshOnReturn();
        window.open(browserUrl, "_blank", "noopener,noreferrer");
      }

      toastFunc(
        "success",
        "Success",
        `${config.label} "${fileName}" created successfully`,
      );
    } catch (error) {
      console.error(`Create ${config.label} failed:`, error);
      toastFunc(
        "error",
        isSharePointNameConflictError(error)
          ? "File already exists"
          : "Unable to create document",
        isSharePointNameConflictError(error)
          ? `A file named "${fileName}" already exists in this location.`
          : `The ${config.label.toLowerCase()} could not be created. Please try again.`,
      );
    } finally {
      setLoader(false);
    }
  };

  const newMenuItems = useMemo(
    () => [
      {
        label: "New sub folder",
        icon: "pi pi-folder-plus",
        visible: isAdmin,
        command: () => {
          setFolderName("");
          isRequestFolderDialogRef.current = false;
          setIsRequestFolderDialog(false);
          setShowCreateFolder(true);
        },
      },
      {
        label: "File Upload",
        icon: "pi pi-upload",
        command: () => setShowFileUpload(true),
      },
      {
        label: "Excel workbook",
        icon: "pi pi-file-excel",
        command: () => void createNewOfficeDocument("excel"),
      },
      {
        label: "Word document",
        icon: "pi pi-file-word",
        command: () => void createNewOfficeDocument("word"),
      },
    ],
    [isAdmin, currentFolder, displayItems, mainFolders],
  );

  // Navigate a hyperlink row to the original source file's parent folder.
  const goToParentFile = (rowData: ILoanRecord): void => {
    const sourcePath = normalizeSharePointPath(
      rowData?.fileRef ||
        getServerRelativePathFromUrl(rowData?.serverRelativeUrl || ""),
    );
    if (!sourcePath) return;
    const parentFolder = getParentFolderPath(sourcePath);
    if (!parentFolder) return;
    void navigateToFolder(parentFolder, sourcePath);
  };

  const isHighlightedOriginalFile = (row: ILoanRecord): boolean =>
    !!highlightedOriginalFilePath &&
    pathsEqual(row.fileRef || row.serverRelativeUrl || "", highlightedOriginalFilePath);

  // Build row action menu items for the selected file or folder.
  const buildRowMenuItems = (rowData: any): any[] => {
    if (rowData?.isHyperlink) {
      return [
        {
          label: "Go to Parent File",
          icon: "pi pi-folder-open",
          command: () => goToParentFile(rowData),
        },
      ];
    }

    return [
      {
        label: "Open in App",
        icon: "pi pi-desktop",
        visible: rowData?.folderType !== 1,
        command: () => openFileInDesktopApp(selectedRowRef.current),
      },
      {
        label: "Download",
        icon: "pi pi-download",
        command: () => downloadFile(selectedRowRef.current),
      },
      {
        label: "Share",
        icon: "pi pi-share-alt",
        command: () => {
          openNativeShareDialog(selectedRowRef.current);
        },
      },
      {
        label: "Copy Link",
        icon: "pi pi-link",
        command: () => copySharePointLink(selectedRowRef.current),
      },
      {
        label: "Move To",
        visible: canShowItemActions,
        icon: "pi pi-arrow-right-arrow-left",
        command: () => {
          openCopyMoveDialog(selectedRowRef.current, "move");
        },
      },
      {
        label: "Copy To",
        icon: "pi pi-copy",
        visible: canShowItemActions,
        command: () => {
          openCopyMoveDialog(selectedRowRef.current, "copy");
        },
      },
      {
        label: "Hyperlink",
        icon: "pi pi-share-alt",
        // Depth 2+ only (same as multiselect / New menu levels).
        visible: canShowMultiSelect && !rowData?.isHyperlink,
        command: () => {
          // Capture row now — menu hide/remount must not lose the folder target.
          const targetRow = (rowData ||
            selectedRowRef.current) as ILoanRecord | null;
          if (!targetRow) return;
          const normalizedTarget: ILoanRecord = isFolderRecord(targetRow)
            ? { ...targetRow, folderType: 1 }
            : { ...targetRow };
          selectedRowRef.current = normalizedTarget;
          hideRowActionMenu();
          // Open after menu overlay closes so the dialog is not blocked.
          window.setTimeout(() => {
            void openHyperlinkDialog(normalizedTarget);
          }, 50);
        },
      },
      {
        label: "Rename",
        icon: "pi pi-pencil",
        visible: canShowNewButton,
        command: () => {
          const row = selectedRowRef.current;
          setSelectedFolder(row);
          setShowRename(true);
          // For files: strip extension so input only shows the base name
          // For folders: use name as-is
          const name = row?.fileName || "";
          const isFile = row?.folderType !== 1;
          setFolderName(
            isFile ? name.substring(0, name.lastIndexOf(".")) || name : name,
          );
        },
      },
      {
        label: "Edit Tag",
        icon: "pi pi-tags",
        visible:
          rowData?.folderType !== 1 &&
          !!detectTaxonomyCategoryFromPath(currentFolder),
        command: () => {
          void openEditTagDialog(selectedRowRef.current);
        },
      },
      {
        label: "Request Tag",
        icon: "pi pi-plus",
        visible:
          rowData?.folderType !== 1 &&
          !!detectTaxonomyCategoryFromPath(
            currentFolder ||
              rowData?.fileRef ||
              rowData?.serverRelativeUrl ||
              "",
          ),
        command: () => {
          openRequestTagDialog(selectedRowRef.current);
        },
      },
      {
        label: "Version History",
        icon: "pi pi-history",
        visible: rowData?.folderType !== 1,
        command: () => {
          getVersionHistory(selectedRowRef.current);
        },
      },
      {
        label: "Delete",
        icon: "pi pi-trash",
        className: "deleteMenu",
        visible: canShowItemActions,
        command: () => {
          if (!selectedRowRef.current) return;
          setDeleteTargets([selectedRowRef.current]);
          setshowDeleteDialog(true);
        },
      },
    ];
  };

  const openRowActionMenu = (
    event: React.MouseEvent | MouseEvent | any,
    rowData: ILoanRecord,
  ): void => {
    event?.preventDefault?.();
    event?.stopPropagation?.();
    if (event?.originalEvent) {
      event.originalEvent.preventDefault();
      event.originalEvent.stopPropagation();
    }

    // Bulk selection owns actions when any item is checked.
    if (selectedItems.length > 0) {
      hideRowActionMenu();
      return;
    }

    const anchor = event?.currentTarget || event?.target;
    const clickedSameRow =
      !!selectedRowRef.current &&
      getLoanItemSelectionKey(selectedRowRef.current) ===
        getLoanItemSelectionKey(rowData);

    // Second click on the same row ⋯ toggles the popup closed.
    if (rowActionMenuOpenRef.current && clickedSameRow) {
      hideRowActionMenu();
      return;
    }

    selectedRowRef.current = rowData;
    // Commit menu model synchronously so folder ⋯ binds Hyperlink to this row
    // (async setState can briefly keep the previous file row's commands).
    flushSync(() => {
      setRowMenuItems(buildRowMenuItems(rowData));
    });
    suppressRowMenuOutsideCloseRef.current = true;

    // Defer show until after model state commits so the popup is not closed by remount.
    window.setTimeout(() => {
      if (selectedItems.length > 0) {
        hideRowActionMenu();
        suppressRowMenuOutsideCloseRef.current = false;
        return;
      }
      menuRef.current?.show({
        currentTarget: anchor,
        target: anchor,
      } as any);
      rowActionMenuOpenRef.current = true;
      // Allow outside-close after the opening click cycle finishes.
      window.setTimeout(() => {
        suppressRowMenuOutsideCloseRef.current = false;
      }, 0);
    }, 0);
  };
  // Load root-level loan folders and update dashboard state.
  const getLoanData = async (
    sponsorOptions: any[],
    showLoader = true,
  ): Promise<void> => {
    try {
      if (showLoader) {
        setLoader(true);
      }

      const list = sp.web.lists.getByTitle(listNames.loan);
      const rootFolder = await list.rootFolder();
      const rootFolderUrl = rootFolder.ServerRelativeUrl;

      const response: any = await list.renderListDataAsStream({
        ViewXml: `
          <View Scope="DefaultValue">
            <Query>
              <Where>
                <Eq>
                  <FieldRef Name="FSObjType" />
                  <Value Type="Integer">1</Value>
                </Eq>
              </Where>
              <OrderBy>
                <FieldRef Name="FileLeafRef" Ascending="TRUE" />
              </OrderBy>
            </Query>
            <ViewFields>${VIEW_FIELDS_XML}</ViewFields>
            <RowLimit>2000</RowLimit>
          </View>
        `,
        FolderServerRelativeUrl: rootFolderUrl, // scopes query — avoids full recursive scan
      });

      const rootFolders: ILoanRecord[] = (response.Row || []).map(
        mapRowToLoanRecord,
      );

      setMainFolders(rootFolders);
      dispatch(setLoanDetails(rootFolders));
      setDisplayItems(applyFilter(rootFolders, filter));
      setDrpdown((prev) => ({ ...prev, sponsor: sponsorOptions }));

      // Root list is always fresh — clear any stale cached subfolder data
      clearFolderCaches();
    } catch (error) {
      console.error("getLoanData error:", error);
    } finally {
      if (showLoader) {
        setLoader(false);
      }
    }
  };
  // Load sponsor dropdown values and then load loan folders.
  const getSponsorData = async (): Promise<void> => {
    try {
      let paged = await sp.web.lists
        .getByTitle(listNames.sponsors)
        .items.select("*", "Author/Title")
        .expand("Author")
        .filter("IsDelete ne 1")
        .top(5000)
        .getPaged();

      const allRows = [...paged.results];
      while (paged.hasNext) {
        paged = await paged.getNext();
        allRows.push(...paged.results);
      }

      const sponsorOptions = allRows.map((item: any) => ({
        code: item.Id,
        name: item.Title,
      }));

      await getLoanData(sponsorOptions);
    } catch (error) {
      console.error("getSponsorData error:", error);
    }
  };

  // Load active virtual files mapped to the current destination loan folder.
  const fetchMappedFiles = async (
    folderServerRelativeUrl: string,
    options?: { allPathsForLoan?: boolean },
  ): Promise<ILoanRecord[]> => {
    const folderPath = normalizeSharePointPath(folderServerRelativeUrl);
    const destinationLoan =
      mainFolders
        .filter(
          (loan) =>
            !!loan.fileRef &&
            isFolderDescendantOrSelf(loan.fileRef, folderPath),
        )
        .sort(
          (left, right) =>
            normalizeSharePointPath(right.fileRef).length -
            normalizeSharePointPath(left.fileRef).length,
        )[0] || null;

    if (!destinationLoan?.id || !destinationLoan.fileRef) {
      return [];
    }

    const loanPath = normalizeSharePointPath(destinationLoan.fileRef);
    const relativeFolderPath = folderPath
      .substring(loanPath.length)
      .replace(/^\/+|\/+$/g, "");
    const mappingFilter = options?.allPathsForLoan
      ? `DestinationLoanItemId eq ${destinationLoan.id} and IsActive eq 1`
      : `DestinationLoanItemId eq ${destinationLoan.id} and ` +
        `RelativeFolderPath eq '${escapeODataString(relativeFolderPath)}' and ` +
        "IsActive eq 1";
    const mappings: ILoanFileMapping[] = await sp.web.lists
      .getByTitle(listNames.loanFileMapping)
      .items.select(
        "Id",
        "Title",
        "SourceFileItemId",
        "SourceFileUrl",
        "DestinationLoanItemId",
        "RelativeFolderPath",
        "Created",
        "Modified",
        "Author/Title",
      )
      .expand("Author")
      .filter(mappingFilter)
      .top(5000)()
      .catch((error: any) => {
        console.error("Load file hyperlinks failed:", error);
        return [];
      });

    // Pull Asset Mgmt / Legal / Servicing from the original source files.
    const sourceIds = Array.from(
      new Set(
        mappings
          .map((mapping) => Number(mapping.SourceFileItemId || 0))
          .filter((id) => id > 0),
      ),
    );
    const sourceMetadataById = new Map<
      number,
      Pick<
        ILoanRecord,
        | "assetmanagement"
        | "servicing"
        | "legal"
        | "fileName"
        | "folderType"
        | "fileRef"
        | "serverRelativeUrl"
      >
    >();

    if (sourceIds.length) {
      const list = sp.web.lists.getByTitle(listNames.loan);
      const chunkSize = 30;

      for (let index = 0; index < sourceIds.length; index += chunkSize) {
        const chunk = sourceIds.slice(index, index + chunkSize);
        const valuesXml = chunk
          .map((id) => `<Value Type="Counter">${id}</Value>`)
          .join("");

        try {
          const response: any = await list.renderListDataAsStream({
            ViewXml: `
              <View Scope="RecursiveAll">
                <Query>
                  <Where>
                    <In>
                      <FieldRef Name="ID" />
                      <Values>${valuesXml}</Values>
                    </In>
                  </Where>
                </Query>
                <ViewFields>${VIEW_FIELDS_XML}</ViewFields>
                <RowLimit>${chunk.length}</RowLimit>
              </View>
            `,
          });

          (response.Row || []).forEach((row: any) => {
            const source = mapRowToLoanRecord(row);
            if (!source.id) return;
            sourceMetadataById.set(source.id, {
              assetmanagement: source.assetmanagement,
              servicing: source.servicing,
              legal: source.legal,
              fileName: source.fileName,
              folderType: source.folderType,
              fileRef: source.fileRef,
              serverRelativeUrl: source.serverRelativeUrl,
            });
          });
        } catch (error) {
          console.error("Load hyperlink source metadata failed:", error);
        }
      }

      // Stream "In" queries can miss folders or mis-read FSObjType — resolve by item id.
      const idsNeedingFolderCheck = sourceIds.filter((id) => {
        const meta = sourceMetadataById.get(id);
        if (!meta) return true;
        if (toFolderType(meta.folderType) === 1) return false;
        // Extension-less names may be folders that streamed as files.
        return !/\.[^./\\]+$/.test(String(meta.fileName || "").trim());
      });
      for (const sourceId of idsNeedingFolderCheck) {
        try {
          const item: any = await list.items
            .getById(sourceId)
            .select(
              "Id",
              "FileLeafRef",
              "FileRef",
              "FSObjType",
              managedMetadataFields.assetManagement,
              managedMetadataFields.legal,
              managedMetadataFields.servicing,
            )();
          const fileRef = String(item.FileRef || "");
          const existing = sourceMetadataById.get(sourceId);
          sourceMetadataById.set(sourceId, {
            assetmanagement:
              existing?.assetmanagement ||
              parseTaxonomyValue(item[managedMetadataFields.assetManagement]),
            servicing:
              existing?.servicing ||
              parseTaxonomyValue(item[managedMetadataFields.servicing]),
            legal:
              existing?.legal ||
              parseTaxonomyValue(item[managedMetadataFields.legal]),
            fileName: String(item.FileLeafRef || existing?.fileName || ""),
            folderType: toFolderType(item.FSObjType),
            fileRef: fileRef || existing?.fileRef || "",
            serverRelativeUrl: fileRef || existing?.serverRelativeUrl || "",
          });
        } catch (error) {
          console.warn(
            `Load hyperlink source item ${sourceId} by id failed:`,
            error,
          );
        }
      }
    }

    const seenSources = new Set<string>();
    const orphanMappingIds: number[] = [];
    const linkedRecords = mappings.reduce<ILoanRecord[]>((records, mapping) => {
      const sourceUrl = getSharePointUrlValue(mapping.SourceFileUrl);
      const sourceId = Number(mapping.SourceFileItemId || 0);
      const mappingId = Number(mapping.Id || 0);
      const sourceKey = `${sourceId}|${sourceUrl.toLowerCase()}`;

      if (!sourceUrl || seenSources.has(sourceKey)) {
        return records;
      }
      seenSources.add(sourceKey);

      const sourceMeta = sourceMetadataById.get(sourceId);
      // Source file/folder was deleted — do not show a stale Linked row.
      if (sourceId > 0 && !sourceMeta) {
        if (mappingId > 0) {
          orphanMappingIds.push(mappingId);
        }
        return records;
      }

      const fallbackName = String(
        mapping.Title || sourceUrl.split("/").pop() || "Linked file",
      );
      const resolvedPath =
        sourceMeta?.fileRef || getServerRelativePathFromUrl(sourceUrl);
      const resolvedUrl = sourceMeta?.serverRelativeUrl || sourceUrl;
      // Prefer source FSObjType so linked folders open in-app (not as files).
      const resolvedFolderType = toFolderType(sourceMeta?.folderType);

      records.push({
        id: sourceId || null,
        mappingId: mappingId || undefined,
        name: sourceMeta?.fileName || fallbackName,
        fileName: sourceMeta?.fileName || fallbackName,
        fileRef: resolvedPath,
        serverRelativeUrl: resolvedUrl,
        // Preserve source folder/file type so folder hyperlinks render and open correctly.
        folderType: resolvedFolderType,
        sponsor: destinationLoan.sponsor,
        createdby: String(mapping.Author?.Title || ""),
        createddate: toSerializableDate(mapping.Created),
        modifieddate: toSerializableDate(mapping.Modified),
        assetmanagement: sourceMeta?.assetmanagement || "",
        servicing: sourceMeta?.servicing || "",
        legal: sourceMeta?.legal || "",
        type: "hyperlink",
        isHyperlink: true,
      });
      return records;
    }, []);

    // Best-effort cleanup so deleted sources stop reappearing as Linked items.
    if (orphanMappingIds.length) {
      void (async () => {
        const mappingList = sp.web.lists.getByTitle(listNames.loanFileMapping);
        for (const orphanId of orphanMappingIds) {
          try {
            await mappingList.items.getById(orphanId).delete();
          } catch {
            try {
              await mappingList.items.getById(orphanId).update({
                IsActive: false,
              });
            } catch (deactivateError) {
              console.warn(
                `Could not clean orphan LoanFileMapping ${orphanId}:`,
                deactivateError,
              );
            }
          }
        }
      })();
    }

    return linkedRecords;
  };

  // Fetch direct child items for one folder path (paged; avoids threshold on large folders).
  // If the physical folder is missing (linked-only virtual path), still return mapped items.
  const fetchFolderContents = async (
    folderServerRelativeUrl: string,
  ): Promise<ILoanRecord[]> => {
    const list = sp.web.lists.getByTitle(listNames.loan);
    const rows: ILoanRecord[] = [];
    let pagingToken: string | undefined;

    try {
      do {
        const response: any = await list.renderListDataAsStream({
          ViewXml: `
            <View Scope="DefaultValue">
              <Query>
                <OrderBy>
                  <FieldRef Name="FSObjType" Ascending="FALSE" />
                  <FieldRef Name="FileLeafRef" Ascending="TRUE" />
                </OrderBy>
              </Query>
              <ViewFields>${VIEW_FIELDS_XML}</ViewFields>
              <RowLimit Paged="TRUE">500</RowLimit>
            </View>
          `,
          FolderServerRelativeUrl: folderServerRelativeUrl,
          Paging: pagingToken,
        });

        rows.push(...(response.Row || []).map(mapRowToLoanRecord));
        pagingToken = response.NextHref
          ? response.NextHref.split("?")[1]
          : undefined;
      } while (pagingToken);
    } catch (error) {
      // Virtual linked folders may not exist physically on the destination loan.
      console.warn(
        `Physical folder unavailable for listing (using linked items): ${folderServerRelativeUrl}`,
        error,
      );
    }

    const mappedFiles = await fetchMappedFiles(folderServerRelativeUrl);
    // If a physical folder already exists, keep that row and mark it as linked
    // (still backed by LoanFileMapping). Only add virtual folder rows when missing.
    const mappedFolderByName = new Map<string, ILoanRecord>();
    const mappedNonFolders: ILoanRecord[] = [];
    mappedFiles.forEach((mapped) => {
      const name = String(mapped.fileName || "").trim().toLowerCase();
      if (mapped.folderType === 1 && name) {
        mappedFolderByName.set(name, mapped);
        return;
      }
      mappedNonFolders.push(mapped);
    });

    const enrichedRows = rows.map((row) => {
      if (row.folderType !== 1) return row;
      const name = String(row.fileName || "").trim().toLowerCase();
      const mappedFolder = name ? mappedFolderByName.get(name) : undefined;
      if (!mappedFolder) return row;
      mappedFolderByName.delete(name);
      return {
        ...row,
        mappingId: mappedFolder.mappingId,
        hasHyperlinkMapping: true,
      };
    });

    // Folders first, then files (physical + linked).
    return sortFoldersBeforeFiles([
      ...enrichedRows,
      ...mappedNonFolders,
      ...Array.from(mappedFolderByName.values()),
    ]);
  };
  // Get root or folder base list using cache-first behavior.
  const getBaseListForLevel = async (
    folderPath: string,
    options?: { bypassCache?: boolean },
  ): Promise<ILoanRecord[]> => {
    if (!folderPath) return mainFolders;

    const normalizedPath = normalizeSharePointPath(folderPath);
    if (!options?.bypassCache && folderCacheRef.current.has(normalizedPath)) {
      return folderCacheRef.current.get(normalizedPath)!;
    }
    if (options?.bypassCache) {
      folderCacheRef.current.delete(normalizedPath);
      // Also drop any cached key variants for the same path.
      for (const cachedPath of Array.from(folderCacheRef.current.keys())) {
        if (pathsEqual(cachedPath, normalizedPath)) {
          folderCacheRef.current.delete(cachedPath);
        }
      }
    }
    const items = await fetchFolderContents(normalizedPath);
    folderCacheRef.current.set(normalizedPath, items);
    return items;
  };
  // Apply search and sponsor filters against a base list.
  const applyFilter = (
    base: ILoanRecord[],
    state: ILoanFilterState,
  ): ILoanRecord[] => {
    let result = [...base];

    if (state.search.trim()) {
      const keyword = state.search.toLowerCase();
      result = result.filter(
        (item) =>
          item.fileName?.toLowerCase().includes(keyword) ||
          item.createdby?.toLowerCase().includes(keyword) ||
          item.sponsor?.sponsorTitle?.toLowerCase().includes(keyword),
      );
    }

    if (state.sponsor) {
      result = result.filter(
        (item) => item.sponsor?.sponsorTitle === state.sponsor!.name,
      );
    }

    return sortFoldersBeforeFiles(result);
  };

  const invalidateLoanTreeCacheForPath = (folderPath: string): void => {
    const loanRoot = getLoanRootPath(folderPath, mainFolders);
    if (!loanRoot) {
      return;
    }

    const normalizedRoot = normalizeSharePointPath(loanRoot);
    const prefix = `${normalizedRoot}::`;
    Array.from(loanTreeCacheRef.current.keys()).forEach((key) => {
      if (key === normalizedRoot || key.startsWith(prefix)) {
        loanTreeCacheRef.current.delete(key);
      }
    });
    Array.from(loanTreeLoadPromisesRef.current.keys()).forEach((key) => {
      if (key === normalizedRoot || key.startsWith(prefix)) {
        loanTreeLoadPromisesRef.current.delete(key);
      }
    });
  };

  // Hydrate dashboard rows by indexed ID (safe for 21k+ libraries).
  const fetchLoanRecordsByIds = async (
    ids: number[],
  ): Promise<ILoanRecord[]> => {
    if (!ids.length) {
      return [];
    }

    const list = sp.web.lists.getByTitle(listNames.loan);
    const records: ILoanRecord[] = [];
    const chunkSize = 30;

    for (let index = 0; index < ids.length; index += chunkSize) {
      const chunk = ids.slice(index, index + chunkSize);
      const valuesXml = chunk
        .map((id) => `<Value Type="Counter">${id}</Value>`)
        .join("");

      try {
        const response: any = await list.renderListDataAsStream({
          ViewXml: `
            <View Scope="RecursiveAll">
              <Query>
                <Where>
                  <In>
                    <FieldRef Name="ID" />
                    <Values>${valuesXml}</Values>
                  </In>
                </Where>
              </Query>
              <ViewFields>${VIEW_FIELDS_XML}</ViewFields>
              <RowLimit>${chunk.length}</RowLimit>
            </View>
          `,
        });

        records.push(...(response.Row || []).map(mapRowToLoanRecord));
      } catch (error) {
        console.error("Load loan records by ID failed:", error);
      }
    }

    return records;
  };

  // Threshold-safe deep search: SharePoint Search scoped to the loan path,
  // then hydrate rows by indexed ID. Never loads the whole loan via RecursiveAll.
  const searchLoanFolderItems = async (
    loanRootPath: string,
    keyword: string,
  ): Promise<ILoanRecord[]> => {
    const normalizedRoot = normalizeSharePointPath(loanRootPath);
    const safeKeyword = escapeKqlValue(keyword);
    if (!normalizedRoot || !safeKeyword) {
      return [];
    }

    const absoluteFolderUrl = toAbsoluteSharePointUrl(normalizedRoot).replace(
      /\/$/,
      "",
    );
    const tokens = safeKeyword.split(" ").filter(Boolean);
    const filenameClause = tokens.map((token) => `filename:*${token}*`).join(
      " AND ",
    );
    const queryText =
      `path:"${absoluteFolderUrl}" (${filenameClause} OR title:*${safeKeyword}*)`;

    let searchHits: Array<{ id: number; path: string; isFolder: boolean }> = [];

    try {
      let primaryResults: any[] = [];

      if (typeof (sp as any).search === "function") {
        const searchResponse: any = await (sp as any).search({
          Querytext: queryText,
          RowLimit: 300,
          TrimDuplicates: false,
          SelectProperties: [
            "ListItemID",
            "Path",
            "OriginalPath",
            "Filename",
            "Title",
            "IsContainer",
          ],
        });
        primaryResults = searchResponse?.PrimarySearchResults || [];
      } else {
        const webUrl = props.context.pageContext.web.absoluteUrl;
        const searchUrl =
          `${webUrl}/_api/search/query` +
          `?querytext='${encodeURIComponent(queryText)}'` +
          "&rowlimit=300&trimduplicates=false" +
          "&selectproperties='ListItemID,Path,OriginalPath,Filename,Title,IsContainer'";
        const response = await fetch(searchUrl, {
          method: "GET",
          headers: {
            Accept: "application/json;odata=nometadata",
          },
          credentials: "same-origin",
        });
        if (!response.ok) {
          throw new Error(`Search HTTP ${response.status}`);
        }
        const payload: any = await response.json();
        const rows =
          payload?.PrimaryQueryResult?.RelevantResults?.Table?.Rows || [];
        primaryResults = rows.map((row: any) => {
          const cells = row.Cells || [];
          const getCell = (key: string): string => {
            const match = cells.find(
              (cell: any) =>
                String(cell.Key || "").toLowerCase() === key.toLowerCase(),
            );
            return String(match?.Value || "");
          };
          return {
            ListItemID: getCell("ListItemID"),
            Path: getCell("Path"),
            OriginalPath: getCell("OriginalPath"),
            Filename: getCell("Filename"),
            Title: getCell("Title"),
            IsContainer: getCell("IsContainer"),
          };
        });
      }

      searchHits = primaryResults
        .map((row: any) => {
          const id = Number(row.ListItemID || row.ListItemId || 0);
          const pathValue = String(row.OriginalPath || row.Path || "").trim();
          let serverRelative = "";
          try {
            serverRelative = pathValue
              ? normalizeSharePointPath(new URL(pathValue).pathname)
              : "";
          } catch {
            serverRelative = normalizeSharePointPath(pathValue);
          }

          const isFolder =
            String(row.IsContainer || "").toLowerCase() === "true" ||
            String(row.IsContainer || "") === "1";

          return {
            id,
            path: serverRelative,
            isFolder,
          };
        })
        .filter(
          (hit: { id: number; path: string }) =>
            hit.id > 0 &&
            hit.path &&
            isFolderDescendantOrSelf(normalizedRoot, hit.path),
        );
    } catch (error) {
      console.error("SharePoint Search loan query failed:", error);
    }

    const hydrated = await fetchLoanRecordsByIds(
      Array.from(new Set(searchHits.map((hit) => hit.id))),
    );

    let mappedMatches: ILoanRecord[] = [];
    try {
      const mappedFiles = await fetchMappedFiles(normalizedRoot, {
        allPathsForLoan: true,
      });
      mappedMatches = mappedFiles.filter((item) =>
        itemMatchesLoanSearch(item, safeKeyword),
      );
    } catch (error) {
      console.error("Mapped file search failed:", error);
    }

    return dedupeLoanRecords(
      scopeItemsToLoanRoot(
        [...hydrated, ...mappedMatches],
        normalizedRoot,
        mainFolders,
      ),
    );
  };

  const ensureLoanSearchLoaded = async (
    loanRootPath: string,
    keyword: string,
  ): Promise<ILoanRecord[]> => {
    const cacheKey = getLoanSearchCacheKey(loanRootPath, keyword);
    const cached = loanTreeCacheRef.current.get(cacheKey);
    if (cached) {
      return cached;
    }

    const inFlight = loanTreeLoadPromisesRef.current.get(cacheKey);
    if (inFlight) {
      return inFlight;
    }

    const promise = searchLoanFolderItems(loanRootPath, keyword)
      .then((items) => {
        loanTreeCacheRef.current.set(cacheKey, items);
        loanTreeLoadPromisesRef.current.delete(cacheKey);
        return items;
      })
      .catch((error) => {
        loanTreeLoadPromisesRef.current.delete(cacheKey);
        throw error;
      });

    loanTreeLoadPromisesRef.current.set(cacheKey, promise);
    return promise;
  };

  const resolveDisplayItems = async (
    folderPath: string,
    state: ILoanFilterState,
  ): Promise<ILoanRecord[]> => {
    if (!folderPath) {
      return applyFilter(mainFolders, state);
    }

    const loanRoot = getActiveLoanRoot(folderPath);
    const trimmedSearch = state.search.trim();
    if (loanRoot && trimmedSearch) {
      try {
        const cachedTree = loanTreeCacheRef.current.get(
          getLoanSearchCacheKey(loanRoot, trimmedSearch),
        );
        const treeItems =
          cachedTree ||
          (await ensureLoanSearchLoaded(loanRoot, trimmedSearch));
        return filterLoanTreeItems(treeItems, state, loanRoot, mainFolders);
      } catch (error) {
        console.error("Loan search failed, falling back to folder view:", error);
        // Threshold-safe fallback: filter the current folder only.
        const base = await getBaseListForLevel(folderPath);
        return applyFilter(base, state);
      }
    }

    const base = await getBaseListForLevel(folderPath);
    return applyFilter(base, state);
  };

  const refreshCurrentView = async (): Promise<void> => {
    setDisplayItems(await resolveDisplayItems(currentFolder, filter));
  };

  refreshFolderAfterExternalEditRef.current = (): Promise<void> => {
    const now = Date.now();
    if (
      now >= officeEditSessionUntilRef.current ||
      externalEditRefreshPromiseRef.current ||
      now - lastExternalEditRefreshAtRef.current < 1500
    ) {
      return externalEditRefreshPromiseRef.current || Promise.resolve();
    }

    const folderPath = currentFolderRef.current;
    if (!folderPath) {
      return Promise.resolve();
    }

    lastExternalEditRefreshAtRef.current = now;
    const refreshPromise = fetchFolderContents(folderPath)
      .then(async (items) => {
        folderCacheRef.current.delete(folderPath);
        invalidateLoanTreeCacheForPath(folderPath);
        folderCacheRef.current.set(folderPath, items);
        setDisplayItems(
          await resolveDisplayItems(folderPath, filterRef.current),
        );
      })
      .catch((error) => {
        console.error("Failed to refresh folder after Office edit:", error);
      })
      .then(() => {
        if (externalEditRefreshPromiseRef.current === refreshPromise) {
          externalEditRefreshPromiseRef.current = null;
        }
      });

    externalEditRefreshPromiseRef.current = refreshPromise;
    return refreshPromise;
  };

  // Navigate to any folder level and refresh visible rows.
  const navigateToFolder = async (
    folderPath: string,
    highlightOriginalPath = "",
    options?: { enterLinkedFolder?: boolean },
  ): Promise<void> => {
    try {
      setLoader(true);
      setHighlightedOriginalFilePath(
        highlightOriginalPath
          ? normalizeSharePointPath(highlightOriginalPath)
          : "",
      );
      // Clear search on folder navigation so open never triggers a loan-wide load.
      const navFilter: ILoanFilterState = { ...filter, search: "" };
      if (filter.search) {
        setFilter(navFilter);
        setLoanTreeSearchLoading(false);
      }
      const normalizedPath = normalizeSharePointPath(folderPath);
      setLinkedFolderAnchor((prev) => {
        if (options?.enterLinkedFolder && normalizedPath) {
          if (prev && isFolderDescendantOrSelf(prev, normalizedPath)) {
            return prev;
          }
          return normalizedPath;
        }
        // Leave linked-folder mode when navigating outside the linked subtree.
        if (!prev) return null;
        if (
          normalizedPath &&
          isFolderDescendantOrSelf(prev, normalizedPath)
        ) {
          return prev;
        }
        return null;
      });
      syncSelectedLoanRoot(folderPath);
      setCurrentFolder(normalizedPath || folderPath);
      clearTableSelection();
      // Always re-fetch on navigation so deleted linked folders/files are not shown
      // from a stale cache (especially after parent delete without full page refresh).
      if (normalizedPath) {
        await getBaseListForLevel(normalizedPath, { bypassCache: true });
        invalidateLoanTreeCacheForPath(normalizedPath);
      }
      setDisplayItems(await resolveDisplayItems(normalizedPath || folderPath, navFilter));
    } catch (error) {
      console.error("navigateToFolder error:", error);
      toastFunc(
        "error",
        "Error",
        "Unable to open this folder. Please try again.",
      );
    } finally {
      setLoader(false);
    }
  };
  // Navigate into folders or open files in a new browser tab (no download).
  // Linked folders stay in the current (destination) loan path; linked files still open source.
  const handleFolderClick = (row: ILoanRecord): void => {
    if (isFolderRecord(row)) {
      if (row.isHyperlink) {
        const parentPath = normalizeSharePointPath(currentFolder);
        if (!parentPath || !row.fileName) {
          toastFunc(
            "warn",
            "Warning",
            "Unable to open this linked folder in the current loan.",
          );
          return;
        }
        void navigateToFolder(
          buildDestinationItemPath(parentPath, row.fileName),
          "",
          { enterLinkedFolder: true },
        );
        return;
      }
      void navigateToFolder(row.fileRef);
      return;
    }

    const absoluteUrl = toAbsoluteSharePointUrl(
      row.serverRelativeUrl || row.fileRef,
    );
    if (!absoluteUrl) {
      toastFunc("warn", "Warning", "File URL is unavailable");
      return;
    }

    const browserUrl = toBrowserPreviewUrl(absoluteUrl, row.fileName || "");
    const extension = String(row.fileName || "")
      .split(".")
      .pop()
      ?.toLowerCase();
    if (
      extension &&
      ["doc", "docx", "xls", "xlsx", "xlsm", "ppt", "pptx"].includes(extension)
    ) {
      markFolderRefreshOnReturn();
    }
    window.open(browserUrl, "_blank", "noopener,noreferrer");
  };
  // Navigate breadcrumb back to dashboard root.
  const goToRoot = (): void => {
    navigateToFolder("");
  };
  // Navigate breadcrumb to any intermediate folder segment.
  const goToFolder = (folderPath: string): void => {
    navigateToFolder(folderPath);
  };
  // Update search filter — instant at root; Search API inside a loan (21k-safe).
  const onSearchInputChange = (value: string): void => {
    const newFilter = { ...filter, search: value };
    setFilter(newFilter);

    if (!currentFolder) {
      setDisplayItems(applyFilter(mainFolders, newFilter));
      return;
    }

    const loanRoot = getActiveLoanRoot(currentFolder);
    const trimmedSearch = value.trim();

    if (loanRoot && trimmedSearch) {
      const cacheKey = getLoanSearchCacheKey(loanRoot, trimmedSearch);
      const cachedTree = loanTreeCacheRef.current.get(cacheKey);
      if (cachedTree) {
        setDisplayItems(
          filterLoanTreeItems(cachedTree, newFilter, loanRoot, mainFolders),
        );
        return;
      }

      void (async () => {
        setLoanTreeSearchLoading(true);
        try {
          const treeItems = await ensureLoanSearchLoaded(
            loanRoot,
            trimmedSearch,
          );
          setDisplayItems(
            filterLoanTreeItems(treeItems, newFilter, loanRoot, mainFolders),
          );
        } catch (error) {
          console.error("Loan tree search failed:", error);
          try {
            const base = await getBaseListForLevel(currentFolder);
            setDisplayItems(applyFilter(base, newFilter));
            toastFunc(
              "warn",
              "Search limited",
              "Library is large — showing matches in the current folder only.",
            );
          } catch (fallbackError) {
            console.error("Loan search fallback failed:", fallbackError);
          }
        } finally {
          setLoanTreeSearchLoading(false);
        }
      })();
      return;
    }

    const cachedLevel = folderCacheRef.current.get(currentFolder);
    if (cachedLevel) {
      setDisplayItems(applyFilter(cachedLevel, newFilter));
      return;
    }

    void (async () => {
      const base = await getBaseListForLevel(currentFolder);
      setDisplayItems(applyFilter(base, newFilter));
    })();
  };

  // Update sponsor filter and refresh current level rows.
  const onSponsorChange = async (
    value: IDrpdownOptions | null,
  ): Promise<void> => {
    const newFilter = { ...filter, sponsor: value };
    setFilter(newFilter);
    setDisplayItems(await resolveDisplayItems(currentFolder, newFilter));
  };

  // Reset filters and restore unfiltered current level rows.
  const onReset = async (): Promise<void> => {
    setFilter(EMPTY_FILTER);
    setDisplayItems(await resolveDisplayItems(currentFolder, EMPTY_FILTER));
  };
  // Build breadcrumb segments from current folder path.
  const getBreadcrumbSegments = (): { label: string; path: string }[] => {
    if (!currentFolder) return [];
    const parts = currentFolder.split("/").filter(Boolean);
    const libraryIndex = parts.indexOf(LIBRARY_NAME);
    const folders = libraryIndex >= 0 ? parts.slice(libraryIndex + 1) : [];
    return folders.map((folder, index) => ({
      label: folder,
      path: "/" + parts.slice(0, libraryIndex + index + 2).join("/"),
    }));
  };

  // Render Name column with icon and click behavior.
  const nameBodyTemplate = (row: ILoanRecord): React.ReactElement => {
    const isOriginal = isHighlightedOriginalFile(row);
    const isLinked =
      !!row.isHyperlink || !!row.hasHyperlinkMapping || Number(row.mappingId) > 0;
    const isLinkedFolder = isLinked && isFolderRecord(row);

    return (
      <span
        className={[
          styles.nameCell,
          isOriginal ? styles.originalFileNameCell : "",
          isLinked ? styles.hyperlinkNameCell : "",
        ]
          .filter(Boolean)
          .join(" ")}
        onClick={() => handleFolderClick(row)}
        title={
          isLinked
            ? `Linked ${isLinkedFolder ? "folder" : "file"}: ${row.fileName}`
            : isOriginal
              ? `Original file: ${row.fileName}`
              : row.fileName
        }
      >
        <span
          className={`${styles.nameIconWrap} ${
            isLinked ? styles.hyperlinkIconWrap : ""
          }`}
        >
          {isFolderRecord(row) ? (
            <i
              className={`pi pi-folder ${styles.folderIcon} ${
                isLinked ? styles.hyperlinkFolderIcon : ""
              }`}
            />
          ) : (
            <i
              className={`${getFileIcon(row.fileName)} ${styles.fileIcon} ${
                isLinked ? styles.hyperlinkFileIcon : ""
              }`}
            />
          )}
          {isLinked && (
            <i
              className={`pi pi-link ${styles.hyperlinkGlyph}`}
              aria-hidden="true"
            />
          )}
        </span>
        <span
          className={`${styles.truncateCell} ${
            isLinked ? styles.hyperlinkFileName : ""
          }`}
        >
          {row.fileName}
        </span>
        {isLinked && (
          <span
            className={styles.hyperlinkBadge}
            title={
              isLinkedFolder
                ? "Linked folder from another loan"
                : "Linked file from another loan"
            }
          >
            <i className="pi pi-link" />
            Linked
          </span>
        )}
        {isOriginal && (
          <span className={styles.originalFileBadge} title="Original source file">
            <i className="pi pi-bookmark-fill" />
            Original
          </span>
        )}
      </span>
    );
  };
  // Render Created By column with the user display name.
  const createdByBodyTemplate = (rowData: ILoanRecord): React.ReactElement => (
    <div className={styles.createdByCell} title={rowData.createdby || ""}>
      <span className={styles.createdByName}>{rowData.createdby || "—"}</span>
    </div>
  );
  // Format date values for table columns.
  const createdOnBodyTemplate = (rowData: ILoanRecord): React.ReactElement => (
    <span>{formatDateTime(rowData.createddate)}</span>
  );
  const modifiedOnBodyTemplate = (rowData: ILoanRecord): React.ReactElement => (
    <span>{formatDateTime(rowData.modifieddate)}</span>
  );

  const metadataPillCell = (value?: string): React.ReactElement => {
    const labels = toTaxonomyLabels(value);

    if (!labels.length) {
      return <span className={styles.metadataTagEmpty}>—</span>;
    }

    return (
      <div
        className={`${styles.metadataTagPills} ${styles.metadataTableTagPills}`}
        title={labels.join(", ")}
      >
        {labels.map((label, index) => (
          <span
            key={`${label}-${index}`}
            className={`${styles.metadataTagPill} ${styles.metadataTableTagPill}`}
            title={label}
          >
            <i className={`pi pi-tag ${styles.metadataTableTagIcon}`} />
            <span className={styles.metadataTableTagText}>{label}</span>
          </span>
        ))}
      </div>
    );
  };

  const shouldSkipDownloadFolder = (name: string): boolean =>
    name.startsWith("_") || name === "Forms";

  const listFolderFilesForDownload = async (
    folderPath: string,
  ): Promise<Array<{ Name: string; ServerRelativeUrl: string }>> => {
    const path = normalizeSharePointPath(folderPath);
    // PnP v2 folder files/folders collections do not expose getPaged().
    const files: any[] = await withDownloadRetry(() =>
      sp.web
        .getFolderByServerRelativePath(path)
        .files.select("Name", "ServerRelativeUrl")
        .top(DOWNLOAD_LIST_PAGE_SIZE)(),
    );
    return (files || []).map((file) => ({
      Name: String(file?.Name || ""),
      ServerRelativeUrl: String(file?.ServerRelativeUrl || ""),
    }));
  };

  const listFolderSubFoldersForDownload = async (
    folderPath: string,
  ): Promise<Array<{ Name: string; ServerRelativeUrl: string }>> => {
    const path = normalizeSharePointPath(folderPath);
    const folders: any[] = await withDownloadRetry(() =>
      sp.web
        .getFolderByServerRelativePath(path)
        .folders.select("Name", "ServerRelativeUrl")
        .top(DOWNLOAD_LIST_PAGE_SIZE)(),
    );
    return (folders || [])
      .map((folder) => ({
        Name: String(folder?.Name || ""),
        ServerRelativeUrl: String(folder?.ServerRelativeUrl || ""),
      }))
      .filter((folder) => !shouldSkipDownloadFolder(folder.Name));
  };

  // True when the folder has no downloadable files (including nested).
  const isFolderEmptyForDownload = async (
    folderPath: string,
  ): Promise<boolean> => {
    const path = normalizeSharePointPath(folderPath);
    if (!path) return true;

    try {
      const [files, subFolders] = await Promise.all([
        listFolderFilesForDownload(path),
        listFolderSubFoldersForDownload(path),
      ]);

      if (files.length > 0) {
        return false;
      }

      for (const subFolder of subFolders) {
        const childEmpty = await isFolderEmptyForDownload(
          subFolder.ServerRelativeUrl,
        );
        if (!childEmpty) {
          return false;
        }
      }

      return true;
    } catch (error) {
      console.warn(`Could not check if folder is empty: ${path}`, error);
      // Treat unknown as non-empty so download can still attempt the content.
      return false;
    }
  };

  const downloadFileBuffer = async (
    serverRelativeUrl: string,
  ): Promise<ArrayBuffer> =>
    withDownloadRetry(() =>
      sp.web
        .getFileByServerRelativePath(normalizeSharePointPath(serverRelativeUrl))
        .getBuffer(),
    );

  // Download a file directly or a folder as recursive zip.
  const downloadFile = async (rowData: any): Promise<void> => {
    await downloadItems([rowData]);
  };

  const downloadItems = async (items: ILoanRecord[]): Promise<void> => {
    const targets = getBulkActionItems(items);
    if (!targets.length) {
      toastFunc("error", "Error", "Invalid item selected");
      return;
    }

    try {
      setLoader(true);

      // Block empty folders (single or multiple) with an error alert.
      const emptyFolders: string[] = [];
      const downloadableTargets: ILoanRecord[] = [];
      const folderTargets = targets.filter((item) => item.folderType === 1);
      const fileTargets = targets.filter((item) => item.folderType !== 1);

      const emptyFlags = await runTasksWithConcurrency(
        folderTargets,
        DOWNLOAD_EMPTY_CHECK_CONCURRENCY,
        async (item) => {
          const isEmpty = await isFolderEmptyForDownload(item.fileRef);
          return { item, isEmpty };
        },
      );

      emptyFlags.forEach(({ item, isEmpty }) => {
        if (isEmpty) {
          emptyFolders.push(
            String(item.fileName || "Folder").trim() || "Folder",
          );
          return;
        }
        downloadableTargets.push(item);
      });
      downloadableTargets.push(...fileTargets);

      if (emptyFolders.length) {
        toastFunc(
          "error",
          emptyFolders.length === 1 ? "Empty folder" : "Empty folders",
          emptyFolders.length === 1
            ? `"${emptyFolders[0]}" is empty and cannot be downloaded.`
            : `These folders are empty and cannot be downloaded: ${emptyFolders
                .map((name) => `"${name}"`)
                .join(", ")}.`,
        );
      }

      if (!downloadableTargets.length) {
        return;
      }

      // Single file downloads directly; everything else becomes one zip.
      if (
        downloadableTargets.length === 1 &&
        downloadableTargets[0].folderType !== 1
      ) {
        const file = downloadableTargets[0];
        const buffer = await downloadFileBuffer(file.fileRef);
        triggerBlobDownload(new Blob([buffer]), file.fileName);
        if (!emptyFolders.length) {
          toastFunc("success", "Success", "Download started");
        }
        return;
      }

      // eslint-disable-next-line @typescript-eslint/no-var-requires
      const JSZipModule = require("jszip");
      const zip = new JSZipModule();
      const failedPaths: string[] = [];
      let addedFileCount = 0;

      const addFolderToZip = async (
        folderPath: string,
        zipFolder: any,
      ): Promise<void> => {
        const [files, subFolders] = await Promise.all([
          listFolderFilesForDownload(folderPath),
          listFolderSubFoldersForDownload(folderPath),
        ]);

        // Bounded concurrency avoids SharePoint throttling on large folders.
        await runTasksWithConcurrency(
          files,
          DOWNLOAD_FILE_CONCURRENCY,
          async (file) => {
            try {
              const buffer = await downloadFileBuffer(file.ServerRelativeUrl);
              zipFolder.file(file.Name, buffer);
              addedFileCount += 1;
            } catch (error) {
              console.error(
                `Download failed for file ${file.ServerRelativeUrl}:`,
                error,
              );
              failedPaths.push(file.Name || file.ServerRelativeUrl);
            }
          },
        );

        await runTasksWithConcurrency(
          subFolders,
          DOWNLOAD_FOLDER_CONCURRENCY,
          async (subFolder) => {
            try {
              const childZipFolder = zipFolder.folder(subFolder.Name);
              if (childZipFolder) {
                await addFolderToZip(
                  subFolder.ServerRelativeUrl,
                  childZipFolder,
                );
              }
            } catch (error) {
              console.error(
                `Download failed for folder ${subFolder.ServerRelativeUrl}:`,
                error,
              );
              failedPaths.push(subFolder.Name || subFolder.ServerRelativeUrl);
            }
          },
        );
      };

      const usedZipNames = new Set<string>();
      const uniqueZipName = (name: string): string => {
        const trimmed = String(name || "item").trim() || "item";
        if (!usedZipNames.has(trimmed.toLowerCase())) {
          usedZipNames.add(trimmed.toLowerCase());
          return trimmed;
        }
        let index = 1;
        while (usedZipNames.has(`${trimmed} (${index})`.toLowerCase())) {
          index += 1;
        }
        const next = `${trimmed} (${index})`;
        usedZipNames.add(next.toLowerCase());
        return next;
      };

      // Folders first (sequential), then root files with limited concurrency.
      const rootFolders = downloadableTargets.filter(
        (item) => item.folderType === 1,
      );
      const rootFiles = downloadableTargets.filter(
        (item) => item.folderType !== 1,
      );

      for (const item of rootFolders) {
        const folderName = uniqueZipName(item.fileName || "Folder");
        const folderZip = zip.folder(folderName);
        if (folderZip) {
          try {
            await addFolderToZip(item.fileRef, folderZip);
          } catch (error) {
            console.error(`Download failed for folder ${item.fileRef}:`, error);
            failedPaths.push(item.fileName || item.fileRef);
          }
        }
      }

      await runTasksWithConcurrency(
        rootFiles,
        DOWNLOAD_FILE_CONCURRENCY,
        async (item) => {
          try {
            const buffer = await downloadFileBuffer(item.fileRef);
            zip.file(uniqueZipName(item.fileName || "File"), buffer);
            addedFileCount += 1;
          } catch (error) {
            console.error(`Download failed for file ${item.fileRef}:`, error);
            failedPaths.push(item.fileName || item.fileRef);
          }
        },
      );

      if (!addedFileCount) {
        toastFunc(
          "error",
          "Download failed",
          failedPaths.length
            ? `Could not download any files. Failed: ${failedPaths
                .slice(0, 5)
                .map((name) => `"${name}"`)
                .join(", ")}${failedPaths.length > 5 ? "…" : ""}.`
            : "No downloadable files were found.",
        );
        return;
      }

      const zipBlob: Blob = await zip.generateAsync({
        type: "blob",
        compression: "DEFLATE",
        compressionOptions: { level: 1 },
      });
      const zipName =
        downloadableTargets.length === 1
          ? `${downloadableTargets[0].fileName || "download"}.zip`
          : `CSPLoan_Download_${downloadableTargets.length}_items.zip`;
      triggerBlobDownload(zipBlob, zipName);

      if (failedPaths.length) {
        toastFunc(
          "warn",
          "Download partially completed",
          `${addedFileCount} ${
            addedFileCount === 1 ? "file was" : "files were"
          } downloaded. ${failedPaths.length} failed: ${failedPaths
            .slice(0, 5)
            .map((name) => `"${name}"`)
            .join(", ")}${failedPaths.length > 5 ? "…" : ""}.`,
        );
      } else {
        toastFunc(
          "success",
          "Success",
          downloadableTargets.length === 1
            ? "Download started"
            : `${downloadableTargets.length} items downloaded`,
        );
      }
    } catch (err) {
      console.error("downloadItems error:", err);
      toastFunc(
        "error",
        "Error",
        getSharePointErrorMessage(err) ||
          "Failed to download. Try fewer items or try again.",
      );
    } finally {
      setLoader(false);
    }
  };
  // Copy SharePoint link for the selected item to clipboard.
  const copySharePointLink = async (rowData: any): Promise<void> => {
    setLoader(true);
    const siteUrl = props.context.pageContext.web.absoluteUrl;
    const itemId = rowData.id;
    const listName = listNames.loan;

    const requestDigest = await fetch(`${siteUrl}/_api/contextinfo`, {
      method: "POST",
      headers: { Accept: "application/json;odata=verbose" },
    })
      .then((res) => res.json())
      .then((data) => data.d.GetContextWebInformation.FormDigestValue);

    const linkKinds = [
      { linkKind: 1, role: 1 },
      { linkKind: 2, role: 2 },
      { linkKind: 3, role: 1 },
      { linkKind: 4, role: 2 },
    ];

    for (const link of linkKinds) {
      const response = await fetch(
        `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items(${itemId})/ShareLink`,
        {
          method: "POST",
          headers: {
            Accept: "application/json;odata=verbose",
            "Content-Type": "application/json;odata=verbose",
            "X-RequestDigest": requestDigest,
          },
          body: JSON.stringify({
            request: {
              createLink: true,
              settings: {
                linkKind: link.linkKind,
                role: link.role,
                expiration: null,
              },
            },
          }),
        },
      ).then((res) => res.json());

      const sharingLink = response?.d?.ShareLink?.sharingLinkInfo?.Url;
      if (sharingLink) {
        try {
          await navigator.clipboard.writeText(sharingLink);
        } catch {
          const textArea = document.createElement("textarea");
          textArea.value = sharingLink;
          document.body.appendChild(textArea);
          textArea.select();
          document.execCommand("copy");
          document.body.removeChild(textArea);
        }

        setLoader(false);
        setShowLinkDialog(true);
        return;
      }
    }

    setLoader(false);
    toastFunc("error", "Error", "Failed to copy link");
  };
  //Rename folder
  const resolveLoanNumberFromPath = (itemPath: string): string => {
    const path = normalizeSharePointPath(itemPath);
    if (!path) return "";

    const loan =
      mainFolders
        .filter(
          (folder) =>
            !!folder.fileRef &&
            isFolderDescendantOrSelf(folder.fileRef, path),
        )
        .sort(
          (left, right) =>
            normalizeSharePointPath(right.fileRef).length -
            normalizeSharePointPath(left.fileRef).length,
        )[0] || null;

    return loan?.fileName || "";
  };

  const logActivity = async (params: {
    title: string;
    action: string;
    fromPath: string;
    toPath?: string;
    loanNumber?: string;
    result: "Success" | "Failed";
  }): Promise<void> => {
    try {
      const fromPath = normalizeSharePointPath(params.fromPath).substring(
        0,
        255,
      );
      const toPath = normalizeSharePointPath(params.toPath || "").substring(
        0,
        255,
      );
      const loanNumber = (
        params.loanNumber ||
        resolveLoanNumberFromPath(fromPath || toPath)
      ).substring(0, 255);

      await sp.web.lists.getByTitle(listNames.loanActivityLog).items.add({
        Title: String(params.title || "").substring(0, 255),
        Action: String(params.action || "").substring(0, 255),
        FromPath: fromPath,
        ToPath: toPath,
        LoanNumber: loanNumber,
        Result: params.result,
      });
    } catch (error) {
      console.warn("LoanActivityLog write failed:", error);
    }
  };

  const renameFolder = async (
    folderPath: string,
    newName: string,
  ): Promise<void> => {
    if (!newName.trim()) {
      toastFunc("warn", "Warning", "Please enter a name");
      return;
    }

    const isFile = selectedFolder?.folderType !== 1;
    const extension = isFile
      ? `.${selectedFolder?.fileName?.split(".").pop()}`
      : "";
    const fullNewName = `${newName.trim()}${extension}`;
    const oldName = folderPath.substring(folderPath.lastIndexOf("/") + 1);

    if (fullNewName === oldName) {
      setShowRename(false);
      return;
    }

    try {
      // Close popup first so it never sits over the page loader.
      setShowRename(false);
      setLoader(true);
      const sourcePath = normalizeSharePointPath(folderPath);
      const parentPath = sourcePath.substring(0, sourcePath.lastIndexOf("/"));
      const newFolderPath = `${parentPath}/${fullNewName}`;

      if (isFile) {
        // Resolve list item ID before updating file name.
        const fileItem: any = await sp.web
          .getFileByServerRelativePath(sourcePath)
          .listItemAllFields();
        const fileItemId = Number(fileItem?.Id ?? fileItem?.ID ?? 0);

        // Clear Excel/Word checkout so rename is not blocked.
        await ensureOfficeFileUnlocked(fileItemId, sourcePath);

        // Rename file using validateUpdateListItem for version-safe update.
        await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(fileItemId || fileItem.Id)
          .validateUpdateListItem(
            [{ FieldName: "FileLeafRef", FieldValue: fullNewName }],
            false,
          );
      } else {
        // Rename folder by moveByPath and then update folder title.
        await sp.web
          .getFolderByServerRelativePath(sourcePath)
          .moveByPath(newFolderPath, true);

        const folderItem: any = await sp.web
          .getFolderByServerRelativePath(newFolderPath)
          .listItemAllFields();

        await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(folderItem.Id)
          .update({ Title: fullNewName });
      }

      // Apply optimistic UI updates after rename operation.
      const levelPath = currentFolder || parentPath;
      const cachedItems = folderCacheRef.current.get(levelPath) ?? mainFolders;

      const updatedItems = cachedItems.map((item) =>
        pathsEqual(item.fileRef, sourcePath)
          ? {
              ...item,
              fileName: fullNewName,
              name: fullNewName,
              fileRef: newFolderPath,
              serverRelativeUrl: newFolderPath,
            }
          : item,
      );

      folderCacheRef.current.delete(sourcePath);
      folderCacheRef.current.set(levelPath, updatedItems);
      invalidateLoanTreeCacheForPath(sourcePath);

      if (filter.search.trim() && getActiveLoanRoot(currentFolder)) {
        void refreshCurrentView();
      } else {
        setDisplayItems(applyFilter(updatedItems, filter));
      }

      if (!currentFolder) {
        setMainFolders(updatedItems);
        dispatch(setLoanDetails(updatedItems));
      }

      await logActivity({
        title: fullNewName,
        action: "Rename",
        fromPath: folderPath,
        toPath: newFolderPath,
        result: "Success",
      });

      toastFunc(
        "success",
        "Success",
        `Renamed to "${fullNewName}" successfully`,
      );
      setSelectedFolder(null);
      setFolderName("");
    } catch (error) {
      console.error("renameFolder error:", error);
      await logActivity({
        title: selectedFolder?.fileName || newName.trim(),
        action: "Rename",
        fromPath: folderPath,
        toPath: "",
        result: "Failed",
      });
      toastFunc(
        "error",
        isSharePointFileLockError(error) ? "File is still open" : "Error",
        isSharePointFileLockError(error)
          ? `"${oldName}" is still open in Excel/Word. Close that tab or app, then rename again.`
          : getSharePointErrorMessage(error) || "Failed to rename",
      );
    } finally {
      setLoader(false);
    }
  };
  //open in app
  const openFileInDesktopApp = (row: any) => {
    const fileUrl = toAbsoluteSharePointUrl(row.serverRelativeUrl);
    const extension = row.fileName.split(".").pop()?.toLowerCase();
    if (
      extension &&
      ["doc", "docx", "xls", "xlsx", "xlsm", "ppt", "pptx"].includes(extension)
    ) {
      markFolderRefreshOnReturn();
    }
    switch (extension) {
      case "doc":
      case "docx":
        window.location.href = `ms-word:ofe|u|${fileUrl}`;
        break;

      case "xls":
      case "xlsx":
      case "xlsm":
        window.location.href = `ms-excel:ofe|u|${fileUrl}`;
        break;

      case "ppt":
      case "pptx":
        window.location.href = `ms-powerpoint:ofe|u|${fileUrl}`;
        break;

      default:
        window.open(fileUrl, "_blank");
        break;
    }
  };
  // Load version history for the selected file.
  const getVersionHistory = async (
    rowData: ILoanRecord,
    showDialogLoader = true,
  ): Promise<void> => {
    try {
      setVersionHistoryTarget(rowData);
      setShowVersionHistory(true);
      if (showDialogLoader) {
        setVersionHistory([]);
        setVersionHistoryLoading(true);
      }

      const file = sp.web.getFileByServerRelativePath(rowData.fileRef);
      const item = await file.getItem();

      const [
        fileInfo,
        fileVersions,
        itemVersions,
        currentFieldValuesAsText,
        webInfo,
      ] = await Promise.all([
          item
            .select(
              "*",
              "Author/Title",
              "Editor/Title",
              `${loanLibraryFields.sponsorName}/Title`,
              `${loanLibraryFields.sponsorName}/Id`,
            )
            .expand("Author", "Editor", loanLibraryFields.sponsorName)(),
          file.versions(),
          item.versions(),
          item.fieldValuesAsText(),
          sp.web.select("ServerRelativeUrl")(),
        ]);

      const itemId = Number(fileInfo.Id ?? fileInfo.ID ?? rowData.id ?? 0);
      const webServerRelativeUrl = String(
        webInfo?.ServerRelativeUrl || "",
      );
      const fileVersionByLabel = new Map<string, any>(
        (fileVersions || []).map((version: any) => [
          String(version.VersionLabel || ""),
          version,
        ]),
      );

      const currentLabel = String(fileInfo.OData__UIVersionString || "");
      const versionRowsSource: any[] =
        itemVersions && itemVersions.length
          ? itemVersions
          : [
              {
                ...fileInfo,
                VersionLabel: currentLabel,
                IsCurrentVersion: true,
                FieldValuesAsText: currentFieldValuesAsText,
              },
            ];

      // Map Sponsor lookup IDs -> titles (dropdown + current item).
      const sponsorIdTitleMap = new Map<number, string>();
      (drpdown.sponsor || []).forEach((option) => {
        const id = Number(option.code);
        if (id > 0 && option.name) {
          sponsorIdTitleMap.set(id, option.name);
        }
      });
      const currentSponsorId = Number(
        fileInfo[loanLibraryFields.sponsorNameId] ??
          fileInfo[loanLibraryFields.sponsorName]?.Id ??
          fileInfo[loanLibraryFields.sponsorName]?.ID ??
          rowData.sponsor?.id ??
          0,
      );
      const currentSponsorTitle =
        parseLookupValue(fileInfo[loanLibraryFields.sponsorName]) ||
        parseLookupValue(
          currentFieldValuesAsText?.[loanLibraryFields.sponsorName],
        ) ||
        rowData.sponsor?.sponsorTitle ||
        "";
      if (currentSponsorId > 0 && currentSponsorTitle) {
        sponsorIdTitleMap.set(currentSponsorId, currentSponsorTitle);
      }

      // Prefetch version payloads + FieldValuesAsText for historical versions.
      // Historical taxonomy fields often only contain WssIds; text endpoint restores labels.
      const versionPayloadByItemVersionId = new Map<number, Record<string, any>>();
      const versionTextByItemVersionId = new Map<number, Record<string, any>>();

      await Promise.all(
        versionRowsSource.map(async (versionItem: any) => {
          const itemVersionId = Number(
            versionItem.VersionId ?? versionItem.ID ?? versionItem.Id ?? 0,
          );
          const isCurrent =
            Boolean(versionItem.IsCurrentVersion) ||
            String(versionItem.VersionLabel || "") === currentLabel;

          if (isCurrent) {
            if (currentFieldValuesAsText) {
              versionTextByItemVersionId.set(
                itemVersionId || -1,
                currentFieldValuesAsText,
              );
            }
            return;
          }

          if (!itemVersionId || !itemId) {
            return;
          }

          const [payload, textValues] = await Promise.all([
            getListItemVersionPayload(itemId, itemVersionId),
            getListItemVersionFieldValuesAsText(itemId, itemVersionId),
          ]);

          if (payload) {
            versionPayloadByItemVersionId.set(itemVersionId, payload);
          }
          if (textValues) {
            versionTextByItemVersionId.set(itemVersionId, textValues);
          } else if (versionItem.FieldValuesAsText) {
            versionTextByItemVersionId.set(
              itemVersionId,
              versionItem.FieldValuesAsText,
            );
          }
        }),
      );

      // Collect taxonomy WssIds / TermGuids across versions for label resolution.
      const pendingWssIds: number[] = [];
      const pendingTermGuids: string[] = [];
      const collectFromPayload = (
        payload: Record<string, any> | null | undefined,
      ): void => {
        if (!payload) return;
        [
          managedMetadataFields.assetManagement,
          managedMetadataFields.legal,
          managedMetadataFields.servicing,
        ].forEach((fieldName) => {
          getTaxonomyFieldCandidates(payload, fieldName).forEach((candidate) => {
            pendingWssIds.push(...collectTaxonomyWssIds(candidate));
            pendingTermGuids.push(...collectTaxonomyTermGuids(candidate));
          });
        });
      };

      versionRowsSource.forEach((versionItem: any) => {
        const itemVersionId = Number(
          versionItem.VersionId ?? versionItem.ID ?? versionItem.Id ?? 0,
        );
        collectFromPayload(versionItem);
        collectFromPayload(versionPayloadByItemVersionId.get(itemVersionId));
        collectFromPayload(versionTextByItemVersionId.get(itemVersionId));
        collectFromPayload(versionItem.FieldValuesAsText);
      });
      collectFromPayload(fileInfo);
      collectFromPayload(currentFieldValuesAsText);

      const { wssIdLabelMap, termGuidLabelMap } = await resolveTaxonomyLabelMaps(
        pendingWssIds,
        pendingTermGuids,
      );

      const buildRowFromItemVersion = (
        versionItem: any,
        textValues?: Record<string, any> | null,
      ): IVersionHistoryRow => {
        const versionLabel = String(
          versionItem.VersionLabel || versionItem.versionLabel || "",
        );
        const fileVersion = fileVersionByLabel.get(versionLabel);
        const itemVersionId = Number(
          versionItem.VersionId ?? versionItem.ID ?? versionItem.Id ?? 0,
        );
        const enrichedPayload =
          versionPayloadByItemVersionId.get(itemVersionId) || versionItem;
        const fileVersionId =
          Number(fileVersion?.ID ?? fileVersion?.Id) || undefined;
        const isCurrent =
          Boolean(versionItem.IsCurrentVersion) ||
          versionLabel === currentLabel;

        const resolvedText =
          textValues ||
          versionTextByItemVersionId.get(itemVersionId) ||
          versionTextByItemVersionId.get(-1) ||
          enrichedPayload?.FieldValuesAsText ||
          versionItem.FieldValuesAsText ||
          (isCurrent ? currentFieldValuesAsText : null);

        const sponsorName =
          resolveSponsorFromVersion(
            enrichedPayload,
            resolvedText,
            sponsorIdTitleMap,
          ) || (isCurrent ? rowData.sponsor?.sponsorTitle || "" : "");

        const assetManagement = resolveTaxonomyFromVersion(
          enrichedPayload,
          managedMetadataFields.assetManagement,
          resolvedText,
          wssIdLabelMap,
          termGuidLabelMap,
        );
        const servicing = resolveTaxonomyFromVersion(
          enrichedPayload,
          managedMetadataFields.servicing,
          resolvedText,
          wssIdLabelMap,
          termGuidLabelMap,
        );
        const legal = resolveTaxonomyFromVersion(
          enrichedPayload,
          managedMetadataFields.legal,
          resolvedText,
          wssIdLabelMap,
          termGuidLabelMap,
        );

        const modifiedBy =
          parsePersonName(enrichedPayload.Editor) ||
          parsePersonName(fileVersion?.CreatedBy) ||
          parsePersonName(enrichedPayload.Author) ||
          "";

        const modifiedRaw =
          enrichedPayload.Modified ||
          enrichedPayload.Created ||
          fileVersion?.Created ||
          "";

        return {
          versionLabel,
          versionId: fileVersionId || itemVersionId || undefined,
          isCurrent,
          name:
            enrichedPayload.FileLeafRef ||
            resolvedText?.FileLeafRef ||
            fileInfo.FileLeafRef ||
            rowData.fileName ||
            "",
          sponsor: sponsorName,
          createdBy: parsePersonName(fileInfo.Author),
          createddate: formatDateTime(fileInfo.Created),
          modified: formatDateTime(modifiedRaw),
          modifiedBy,
          assetmanagement: assetManagement,
          servicing,
          legal,
          size: fileVersion?.Size
            ? `${(fileVersion.Size / 1024).toFixed(2)} KB`
            : "-",
          comments: isCurrent
            ? "Current Version"
            : fileVersion?.CheckInComment ||
              enrichedPayload.CheckInComment ||
              "-",
          url: isCurrent
            ? rowData.fileRef
            : buildHistoricalFileUrl(
                rowData.fileRef,
                webServerRelativeUrl,
                versionLabel,
              ) ||
              fileVersion?.Url ||
              fileVersion?.ServerRelativeUrl ||
              "",
        };
      };

      let history: IVersionHistoryRow[] = versionRowsSource.map(
        (versionItem: any) => buildRowFromItemVersion(versionItem),
      );

      // If item versions were empty, enrich historical rows from file versions.
      if ((!itemVersions || !itemVersions.length) && fileVersions?.length) {
        const currentRow = history[0];
        history = [
          currentRow,
          ...fileVersions
            .filter(
              (version: any) =>
                String(version.VersionLabel || "") !== currentLabel,
            )
            .map((version: any) => ({
              ...currentRow,
              versionLabel: String(version.VersionLabel || ""),
              versionId: Number(version.ID ?? version.Id) || undefined,
              isCurrent: false,
              modified: formatDateTime(version.Created),
              modifiedBy:
                parsePersonName(version.CreatedBy) || currentRow.modifiedBy,
              size: version.Size
                ? `${(version.Size / 1024).toFixed(2)} KB`
                : "-",
              comments: version.CheckInComment || "-",
              url:
                buildHistoricalFileUrl(
                  rowData.fileRef,
                  webServerRelativeUrl,
                  String(version.VersionLabel || ""),
                ) ||
                version.Url ||
                version.ServerRelativeUrl ||
                "",
            })),
        ];
      }

      // Ensure the live current version uses current FieldValuesAsText values.
      const currentIndex = history.findIndex(
        (row) => row.versionLabel === currentLabel || row.isCurrent,
      );
      if (currentIndex >= 0) {
        const currentFromFile = buildRowFromItemVersion(
          {
            ...fileInfo,
            VersionLabel: currentLabel || history[currentIndex].versionLabel,
            IsCurrentVersion: true,
          },
          currentFieldValuesAsText,
        );
        history[currentIndex] = {
          ...history[currentIndex],
          ...currentFromFile,
          isCurrent: true,
          comments: "Current Version",
        };
      } else if (currentLabel) {
        history.unshift(
          buildRowFromItemVersion(
            {
              ...fileInfo,
              VersionLabel: currentLabel,
              IsCurrentVersion: true,
            },
            currentFieldValuesAsText,
          ),
        );
      }

      // Deduplicate by version label (prefer rows with richer metadata).
      const deduped = new Map<string, IVersionHistoryRow>();
      history
        .sort(
          (a, b) => parseFloat(b.versionLabel) - parseFloat(a.versionLabel),
        )
        .forEach((row) => {
          const existing = deduped.get(row.versionLabel);
          if (!existing) {
            deduped.set(row.versionLabel, row);
            return;
          }

          deduped.set(row.versionLabel, {
            ...existing,
            ...row,
            sponsor: row.sponsor || existing.sponsor,
            assetmanagement: row.assetmanagement || existing.assetmanagement,
            servicing: row.servicing || existing.servicing,
            legal: row.legal || existing.legal,
          });
        });

      setVersionHistory(
        Array.from(deduped.values()).sort(
          (a, b) => parseFloat(b.versionLabel) - parseFloat(a.versionLabel),
        ),
      );
    } catch (error) {
      console.error("Version History Error:", error);
      toastFunc("error", "Error", "Failed to load version history");
      setShowVersionHistory(false);
      setVersionHistoryTarget(null);
    } finally {
      setVersionHistoryLoading(false);
    }
  };
  const openVersionAction = (
    action: "restore" | "delete",
    version: IVersionHistoryRow,
  ): void => {
    if (version.isCurrent) return;
    setVersionActionDialog({
      visible: true,
      action,
      version,
    });
  };

  // Close version restore/delete confirmation dialog.
  const closeVersionActionDialog = (): void => {
    if (versionActionLoading) return;
    setVersionActionDialog(EMPTY_VERSION_ACTION);
  };

  // Restore a historical version as the new current version.
  const restoreFileVersion = async (
    version: IVersionHistoryRow,
  ): Promise<void> => {
    if (!versionHistoryTarget?.fileRef || !version.versionLabel) return;

    try {
      setVersionActionLoading(true);
      await sp.web
        .getFileByServerRelativePath(versionHistoryTarget.fileRef)
        .versions.restoreByLabel(version.versionLabel);

      toastFunc(
        "success",
        "Success",
        `Version ${version.versionLabel} restored successfully`,
      );
      setVersionDetails(null);
      setVersionActionDialog(EMPTY_VERSION_ACTION);
      await getVersionHistory(versionHistoryTarget, true);
    } catch (error) {
      console.error("restoreFileVersion error:", error);
      toastFunc("error", "Error", "Failed to restore version");
    } finally {
      setVersionActionLoading(false);
    }
  };

  // Delete a historical version from the file version history.
  const deleteFileVersion = async (
    version: IVersionHistoryRow,
  ): Promise<void> => {
    if (!versionHistoryTarget?.fileRef || !version.versionLabel) return;

    try {
      setVersionActionLoading(true);
      const versions = sp.web.getFileByServerRelativePath(
        versionHistoryTarget.fileRef,
      ).versions;

      if (version.versionId) {
        await versions.deleteById(version.versionId);
      } else {
        await versions.deleteByLabel(version.versionLabel);
      }

      toastFunc(
        "success",
        "Success",
        `Version ${version.versionLabel} deleted successfully`,
      );
      setVersionDetails(null);
      setVersionActionDialog(EMPTY_VERSION_ACTION);
      await getVersionHistory(versionHistoryTarget, true);
    } catch (error) {
      console.error("deleteFileVersion error:", error);
      toastFunc("error", "Error", "Failed to delete version");
    } finally {
      setVersionActionLoading(false);
    }
  };

  // Confirm and run the selected version restore or delete action.
  const confirmVersionAction = async (): Promise<void> => {
    if (!versionActionDialog.version || !versionActionDialog.action) return;

    const action = versionActionDialog.action;
    const version = versionActionDialog.version;
    // Close confirm popup immediately; keep version history list open.
    setVersionActionDialog(EMPTY_VERSION_ACTION);

    if (action === "restore") {
      await restoreFileVersion(version);
      return;
    }

    await deleteFileVersion(version);
  };

  const closeVersionHistoryDialog = (): void => {
    if (versionHistoryLoading || versionActionLoading) return;
    setShowVersionHistory(false);
    setVersionHistoryTarget(null);
    setVersionHistory([]);
    setVersionDetails(null);
    setVersionActionDialog(EMPTY_VERSION_ACTION);
  };

  const openVersionActionFromDetails = (
    action: "restore" | "delete",
  ): void => {
    if (!versionDetails || versionDetails.isCurrent) return;
    const selectedVersion = versionDetails;
    openVersionAction(action, selectedVersion);
  };

  // Open the exact saved file content for the selected version.
  const openFileVersionContent = (version: IVersionHistoryRow): void => {
    const versionUrl =
      version.url ||
      (version.isCurrent ? versionHistoryTarget?.fileRef || "" : "");

    if (!versionUrl) {
      toastFunc("warn", "Version unavailable", "This version cannot be opened");
      return;
    }

    const absoluteUrl = toAbsoluteSharePointUrl(versionUrl);
    const fileName =
      version.name || versionHistoryTarget?.fileName || "";
    const isOfficeDocument = isOfficeDocumentName(fileName);

    if (isOfficeDocument && !version.isCurrent) {
      const officeProtocol = getOfficeDesktopProtocol(fileName);
      window.location.href = `${officeProtocol}:ofv|u|${absoluteUrl}`;
      return;
    }

    const browserUrl =
      isOfficeDocument && version.isCurrent
        ? toBrowserPreviewUrl(absoluteUrl, fileName)
        : absoluteUrl;
    window.open(browserUrl, "_blank", "noopener,noreferrer");
  };

  // Render version history action links (View / Open / Restore / Delete).
  const versionActionsTemplate = (
    row: IVersionHistoryRow,
  ): React.ReactElement => {
    return (
      <div className={styles.versionActions}>
        <button
          type="button"
          className={styles.versionActionView}
          onClick={() => setVersionDetails(row)}
          disabled={versionActionLoading}
        >
          <i className="pi pi-eye" />
          View
        </button>
        {!row.isCurrent && (
          <>
            <span className={styles.versionActionDivider}>|</span>
            <button
              type="button"
              className={styles.versionActionRestore}
              onClick={() => openVersionAction("restore", row)}
              disabled={versionActionLoading}
            >
              <i className="pi pi-replay" />
              Restore
            </button>
            <span className={styles.versionActionDivider}>|</span>
            <button
              type="button"
              className={styles.versionActionDelete}
              onClick={() => openVersionAction("delete", row)}
              disabled={versionActionLoading}
            >
              <i className="pi pi-trash" />
              Delete
            </button>
          </>
        )}
      </div>
    );
  };

  const versionCellTemplate = (value?: string): React.ReactElement => {
    const empty = !value || value === "-";

    return (
      <span className={empty ? styles.versionCellEmpty : styles.versionCellText}>
        {value || "—"}
      </span>
    );
  };

  // Collect non-empty taxonomy tags across AM / Legal / Servicing.
  const getVersionTagValues = (row: IVersionHistoryRow): string[] => {
    const labels = [
      ...toTaxonomyLabels(row.assetmanagement),
      ...toTaxonomyLabels(row.legal),
      ...toTaxonomyLabels(row.servicing),
    ];
    return Array.from(new Set(labels));
  };

  // Render one version history card row.
  const versionHistoryRowTemplate = (
    row: IVersionHistoryRow,
  ): React.ReactElement => {
    const tags = getVersionTagValues(row);
    const showComments =
      !!row.comments &&
      row.comments !== "-" &&
      !(row.isCurrent && row.comments === "Current Version");

    return (
      <div
        key={row.versionLabel}
        className={styles.versionTimelineItem}
      >
        <div className={styles.versionTimelineRail}>
          <span
            className={`${styles.versionTimelineMarker} ${
              row.isCurrent ? styles.versionTimelineMarkerCurrent : ""
            }`}
          >
            <i className={row.isCurrent ? "pi pi-check" : "pi pi-history"} />
          </span>
          <span className={styles.versionTimelineLine} />
        </div>

        <div
          className={`${styles.versionCard} ${
            row.isCurrent ? styles.versionCardCurrent : ""
          }`}
        >
          <div className={styles.versionCardHeader}>
            <div className={styles.versionCardHeading}>
              <div className={styles.versionLabelCell}>
                <span className={styles.versionNumber}>
                  Version {row.versionLabel}
                </span>
                {row.isCurrent ? (
                  <span className={styles.versionCurrentBadge}>Current</span>
                ) : null}
              </div>
              <div className={styles.versionCardActivity}>
                <span>
                  <i className="pi pi-clock" />
                  {row.modified || "—"}
                </span>
                <span>
                  <i className="pi pi-user" />
                  {row.modifiedBy || "—"}
                </span>
              </div>
            </div>
            {versionActionsTemplate(row)}
          </div>

          <div className={styles.versionCardFacts}>
            {row.sponsor && row.sponsor !== "-" && (
              <span className={styles.versionFact}>
                <i className="pi pi-building" />
                {row.sponsor}
              </span>
            )}
            {row.size && row.size !== "-" && (
              <span className={styles.versionFact}>
                <i className="pi pi-file" />
                {row.size}
              </span>
            )}
          </div>

          {tags.length > 0 ? (
            <div className={styles.versionCardTags}>
              {tags.map((tag) => (
                <span
                  key={`${row.versionLabel}-${tag}`}
                  className={styles.metadataTagPill}
                >
                  {tag}
                </span>
              ))}
            </div>
          ) : null}

          {showComments ? (
            <div className={styles.versionCardComment}>
              <i className="pi pi-comment" />
              <span>{row.comments}</span>
            </div>
          ) : null}
        </div>
      </div>
    );
  };

  // Render action menu trigger button for each table row.
  const actionTemplate = (rowData: any): React.ReactElement => (
    <Button
      type="button"
      icon="pi pi-ellipsis-h"
      text
      rounded
      className={styles.rowActionBtn}
      data-row-action-trigger="true"
      title={`Actions for ${rowData?.fileName || "item"}`}
      aria-label={`Actions for ${rowData?.fileName || "item"}`}
      onMouseDown={(e: any) => {
        e.stopPropagation();
      }}
      onClick={(e: any) => openRowActionMenu(e, rowData)}
    />
  );
  //folder file icon
  const getFileIcon = (fileName: string): string => {
    const extension = fileName.split(".").pop()?.toLowerCase();

    switch (extension) {
      case "doc":
      case "docx":
        return "pi pi-file-word";

      case "xls":
      case "xlsx":
        return "pi pi-file-excel";

      case "ppt":
      case "pptx":
        return "pi pi-file";

      case "pdf":
        return "pi pi-file-pdf";

      case "jpg":
      case "jpeg":
      case "png":
      case "gif":
      case "bmp":
      case "webp":
        return "pi pi-image";

      case "zip":
      case "rar":
        return "pi pi-box";

      default:
        return "pi pi-file";
    }
  };
  //sub folder create
  const createsubFolder = async (): Promise<void> => {
    try {
      if (!folderName?.trim()) {
        toastFunc("warn", "Validation", "Please enter folder name");
        return;
      }
      const trimmedName = folderName.trim();
      const currentFolderItems =
        folderCacheRef.current.get(currentFolder) || displayItems;
      const folderAlreadyExists = currentFolderItems.some(
        (item) =>
          item.folderType === 1 &&
          String(item.fileName || "").localeCompare(trimmedName, undefined, {
            sensitivity: "base",
          }) === 0,
      );

      if (folderAlreadyExists) {
        toastFunc(
          "error",
          "Folder already exists",
          `A folder named "${trimmedName}" already exists in this location. Please choose a different name.`,
        );
        return;
      }

      setShowCreateFolder(false);
      setLoader(true);
      const folderPath = `${currentFolder}/${trimmedName}`;

      // Resolve sponsor value from the root folder record.
      const rootLoanFolder = mainFolders.find((f) =>
        currentFolder.includes(f.fileRef),
      );
      const sponsorId = rootLoanFolder?.sponsor?.id ?? null;

      await sp.web.folders.addUsingPath(folderPath);

      // Save sponsor lookup value on the new subfolder item.
      if (sponsorId) {
        const folderItem: any = await sp.web
          .getFolderByServerRelativePath(folderPath)
          .listItemAllFields();

        await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(folderItem.Id)
          .update(buildSponsorLookupUpdatePayload(sponsorId));
      }

      toastFunc("success", "Success", "Folder created successfully");
      setFolderName("");

      const updatedItems = await fetchFolderContents(currentFolder);
      folderCacheRef.current.set(currentFolder, updatedItems);
      invalidateLoanTreeCacheForPath(currentFolder);
      await refreshCurrentView();
    } catch (error) {
      console.error("Create Folder Error:", error);
      const rawErrorMessage = [
        String((error as any)?.message || ""),
        String((error as any)?.data?.responseBody || ""),
        String(error || ""),
      ].join(" ");
      const isDuplicateFolder =
        /already exists|same name|duplicate/i.test(rawErrorMessage) ||
        rawErrorMessage.includes("0x80070050") ||
        rawErrorMessage.includes("-2130575257");

      toastFunc(
        "error",
        isDuplicateFolder ? "Folder already exists" : "Unable to create folder",
        isDuplicateFolder
          ? `A folder named "${folderName.trim()}" already exists in this location. Please choose a different name.`
          : "The folder could not be created. Please check the folder name and try again.",
      );
    } finally {
      setLoader(false);
    }
  };

  const getSharePointErrorMessage = (error: any): string => {
    const responseBody = String(
      error?.data?.responseBody ||
        error?.responseBody ||
        error?.message ||
        "",
    );

    try {
      const parsed =
        typeof error?.data?.responseBody === "object"
          ? error.data.responseBody
          : JSON.parse(responseBody);
      const odataMessage =
        parsed?.["odata.error"]?.message?.value ||
        parsed?.error?.message?.value ||
        parsed?.error?.message;
      if (odataMessage) {
        return String(odataMessage);
      }
    } catch {
      // Fall through to regex parsing for non-JSON payloads.
    }

    const responseMessageMatch = responseBody.match(
      /"value"\s*:\s*"([^"]+)"/i,
    );
    return (
      responseMessageMatch?.[1] ||
      String(error?.message || "").trim() ||
      "The folder request could not be submitted. Please try again."
    );
  };

  const resolveListFieldInternalName = async (
    list: any,
    fieldName: string,
  ): Promise<string> => {
    try {
      const field: any = await list.fields
        .getByInternalNameOrTitle(fieldName)
        .select("InternalName")();
      return String(field.InternalName || fieldName);
    } catch {
      return fieldName;
    }
  };

  const submitFolderRequest = async (): Promise<void> => {
    const requestedFolderName = folderName.trim();
    if (!requestedFolderName) {
      toastFunc("warn", "Validation", "Please enter folder name");
      return;
    }

    const folderAlreadyExists = displayItems.some(
      (item) =>
        item.folderType === 1 &&
        item.fileName.localeCompare(requestedFolderName, undefined, {
          sensitivity: "base",
        }) === 0,
    );
    if (folderAlreadyExists) {
      toastFunc(
        "error",
        "Folder already exists",
        `A folder named "${requestedFolderName}" already exists in this location.`,
      );
      return;
    }

    try {
      // Close popup first; keep requestFolderLoading for button/busy state.
      isRequestFolderDialogRef.current = false;
      setShowCreateFolder(false);
      setIsRequestFolderDialog(false);
      setRequestFolderLoading(true);

      const requestList = sp.web.lists.getByTitle(listNames.loanFolderRequest);

      // Confirm the list exists on the current site before saving.
      try {
        await requestList.select("Id", "Title")();
      } catch {
        throw new Error(
          `List '${listNames.loanFolderRequest}' was not found on this site. Create it and try again.`,
        );
      }

      const loanList = sp.web.lists.getByTitle(listNames.loan);
      const parentFolderUrl = currentFolder
        ? normalizeSharePointPath(currentFolder)
        : normalizeSharePointPath(
            (await loanList.rootFolder.select("ServerRelativeUrl")())
              .ServerRelativeUrl,
          );

      if (parentFolderUrl.length > 255) {
        throw new Error(
          "Parent folder path exceeds 255 characters for ParentFolderUrl.",
        );
      }

      const loanFolder =
        mainFolders
          .filter(
            (loan) =>
              !!loan.fileRef &&
              (!!currentFolder
                ? isFolderDescendantOrSelf(loan.fileRef, currentFolder)
                : false),
          )
          .sort(
            (left, right) =>
              normalizeSharePointPath(right.fileRef).length -
              normalizeSharePointPath(left.fileRef).length,
          )[0] || null;

      const loanNumber = loanFolder?.fileName || requestedFolderName;
      const loanItemId = Number(loanFolder?.id || 0);

      const [
        titleField,
        parentFolderUrlField,
        loanItemIdField,
        loanNumberField,
        requestStatusField,
      ] = await Promise.all([
        resolveListFieldInternalName(requestList, "Title"),
        resolveListFieldInternalName(requestList, "ParentFolderUrl"),
        resolveListFieldInternalName(requestList, "LoanItemId"),
        resolveListFieldInternalName(requestList, "LoanNumber"),
        resolveListFieldInternalName(requestList, "RequestStatus"),
      ]);

      // Soft duplicate check — never block save if the filter query fails.
      try {
        const existingRequests: any[] = await requestList.items
          .select("Id", titleField, parentFolderUrlField, requestStatusField)
          .filter(
            `${titleField} eq '${escapeODataString(requestedFolderName)}' and ` +
              `${requestStatusField} eq 'Pending'`,
          )
          .top(5000)();

        const duplicateRequest = existingRequests.some((request) =>
          pathsEqual(
            getServerRelativePathFromUrl(
              getSharePointUrlValue(request[parentFolderUrlField]),
            ),
            parentFolderUrl,
          ),
        );

        if (duplicateRequest) {
          toastFunc(
            "error",
            "Request already exists",
            `A pending request for "${requestedFolderName}" already exists in this location.`,
          );
          return;
        }
      } catch (duplicateCheckError) {
        console.warn(
          "LoanFolderRequest duplicate check skipped:",
          duplicateCheckError,
        );
      }

      const requestPayload: Record<string, any> = {
        [titleField]: requestedFolderName,
        [parentFolderUrlField]: parentFolderUrl,
        [loanItemIdField]: loanItemId,
        [loanNumberField]: loanNumber,
        [requestStatusField]: "Pending",
      };

      const addResult: any = await requestList.items.add(requestPayload);
      const createdItemId = Number(
        addResult?.data?.Id || addResult?.data?.ID || addResult?.Id || 0,
      );

      if (!createdItemId) {
        throw new Error(
          "SharePoint did not return a created item ID. The request may not have been saved.",
        );
      }

      toastFunc(
        "success",
        "Success",
        "Folder request submitted successfully",
      );
      setFolderName("");

      // After a successful request, return to the main loan folder list.
      await navigateToFolder("");
    } catch (error) {
      console.error("Submit folder request error:", error);
      toastFunc("error", "Request failed", getSharePointErrorMessage(error));
    } finally {
      setRequestFolderLoading(false);
    }
  };

  // Reset file upload dialog fields.
  const resetFileUploadState = (): void => {
    preserveFileUploadStateOnOpenRef.current = false;
    setUploadFiles([]);
    setUploadEmptyFolders([]);
    setUploadDragOver(false);
    setUploadTagTermIds([]);
    setFileUploading(false);
    setUploadProgress({
      completed: 0,
      total: 0,
      currentFileName: "",
      successCount: 0,
      failCount: 0,
      phase: "uploading",
    });
    if (fileUploadInputRef.current) {
      fileUploadInputRef.current.value = "";
    }
    if (folderUploadInputRef.current) {
      folderUploadInputRef.current.value = "";
    }
  };

  const closeFileUploadDialog = (): void => {
    if (fileUploading) return;
    resetFileUploadState();
    setShowFileUpload(false);
  };

  const closeEditTagDialog = (allowWhileSaving = false): void => {
    if (editTagSaving && !allowWhileSaving) return;
    setShowEditTagDialog(false);
    setEditTagTarget(null);
    setEditTagCategory(null);
    setEditTagLoading(false);
    setEditTagTermIds({ ...EMPTY_EDIT_TAG_TERM_IDS });
  };

  const openEditTagDialog = async (row: ILoanRecord): Promise<void> => {
    if (!row?.id) return;

    const category = detectTaxonomyCategoryFromPath(currentFolder);
    if (!category) {
      toastFunc(
        "warn",
        "Warning",
        "Tags can only be edited inside Asset Management, Legal, or Servicing folders",
      );
      return;
    }

    setEditTagTarget(row);
    setEditTagCategory(category);
    setShowEditTagDialog(true);
    setEditTagLoading(true);
    setEditTagTermIds({ ...EMPTY_EDIT_TAG_TERM_IDS });

    try {
      const { trees, fields } = await loadManagedMetadataTagTreesCached();
      setEditTagTrees(trees);
      setEditTagFields(fields);

      const fieldName = fields[category];
      const item: any = await sp.web.lists
        .getByTitle(listNames.loan)
        .items.getById(row.id)
        .select(fieldName)
        .get();

      setEditTagTermIds({
        ...EMPTY_EDIT_TAG_TERM_IDS,
        [category]: resolveTermIdsForCategory(
          item[fieldName],
          row[TAXONOMY_CATEGORY_ROW_FIELD[category]] || "",
          trees[category] || [],
        ),
      });
    } catch (error) {
      console.error("openEditTagDialog error:", error);
      toastFunc("error", "Error", "Failed to load tags for this file");
      closeEditTagDialog();
    } finally {
      setEditTagLoading(false);
    }
  };

  const saveEditTags = async (): Promise<void> => {
    if (
      !editTagTarget?.id ||
      !editTagCategory ||
      editTagSaving ||
      editTagLoading
    ) {
      return;
    }

    const targetId = editTagTarget.id;
    const category = editTagCategory;
    const termIds = [...(editTagTermIds[category] || [])];
    const trees = editTagTrees;
    const fields = editTagFields;

    try {
      // Close popup first, then force page loader to paint before tag write.
      flushSync(() => {
        closeEditTagDialog(true);
        setEditTagSaving(true);
        setLoader(true);
      });

      const tags = buildTaxonomyTags(termIds, category, trees, fields);
      await updateTaxonomyFieldOnListItem(
        targetId,
        fields[category],
        tags,
      );

      const rowField = TAXONOMY_CATEGORY_ROW_FIELD[category];
      const tagUpdates = {
        [rowField]: buildTaxonomyDisplayValue(termIds, category, trees),
      };

      const levelPath = currentFolder;
      const cachedItems =
        folderCacheRef.current.get(levelPath) ?? displayItems;
      const updatedItems = cachedItems.map((item) =>
        item.id === targetId ? { ...item, ...tagUpdates } : item,
      );

      folderCacheRef.current.set(levelPath, updatedItems);
      setDisplayItems(applyFilter(updatedItems, filter));

      toastFunc("success", "Success", "Tags updated successfully");
    } catch (error) {
      console.error("saveEditTags error:", error);
      toastFunc(
        "error",
        "Error",
        error instanceof Error ? error.message : "Failed to update tags",
      );
    } finally {
      setEditTagSaving(false);
      setLoader(false);
    }
  };

  const openRequestTagDialog = (row?: ILoanRecord | null): void => {
    const category =
      detectTaxonomyCategoryFromPath(currentFolder) ||
      detectTaxonomyCategoryFromPath(
        row?.fileRef || row?.serverRelativeUrl || "",
      );

    if (!category) {
      toastFunc(
        "warn",
        "Warning",
        "Tags can only be requested inside Asset Management, Legal, or Servicing folders",
      );
      return;
    }

    setRequestTagName("");
    setRequestTagType(category);
    setShowRequestTagDialog(true);
  };

  const closeRequestTagDialog = (allowWhileSaving = false): void => {
    if (requestTagSaving && !allowWhileSaving) return;
    setShowRequestTagDialog(false);
    setRequestTagName("");
    setRequestTagType(null);
  };

  const submitRequestTag = async (): Promise<void> => {
    const newTag = requestTagName.trim();
    if (!newTag) {
      toastFunc("warn", "Validation", "Please enter a new tag name");
      return;
    }
    if (!requestTagType) {
      toastFunc("warn", "Validation", "Please select a tag type");
      return;
    }

    const selectedTagType = requestTagType;

    try {
      // Close popup first, then force page loader to paint before SP write.
      flushSync(() => {
        closeRequestTagDialog(true);
        setRequestTagSaving(true);
        setLoader(true);
      });

      const requestList = sp.web.lists.getByTitle(listNames.tagRequest);

      try {
        await requestList.select("Id", "Title")();
      } catch {
        throw new Error(
          `List '${listNames.tagRequest}' was not found on this site. Create it and try again.`,
        );
      }

      const currentUser: any = await sp.web.currentUser.select("Id")();
      const requestById = Number(currentUser?.Id || 0);
      if (!requestById) {
        throw new Error("Could not resolve the current user for RequestBy.");
      }

      const [titleField, tagTypesField, requestStatusField, requestByIdField] =
        await Promise.all([
          resolveListFieldInternalName(requestList, tagRequestFields.title),
          resolveListFieldInternalName(requestList, tagRequestFields.tagTypes),
          resolveListFieldInternalName(
            requestList,
            tagRequestFields.requestStatus,
          ),
          resolveListFieldInternalName(
            requestList,
            tagRequestFields.requestById,
          ),
        ]);

      const requestPayload: Record<string, any> = {
        [titleField]: newTag,
        [tagTypesField]: selectedTagType,
        [requestStatusField]: TAG_REQUEST_DEFAULT_STATUS,
        [requestByIdField]: requestById,
      };

      const addResult: any = await requestList.items.add(requestPayload);
      const createdItemId = Number(
        addResult?.data?.Id || addResult?.data?.ID || addResult?.Id || 0,
      );

      if (!createdItemId) {
        throw new Error(
          "SharePoint did not return a created item ID. The request may not have been saved.",
        );
      }

      toastFunc(
        "success",
        "Success",
        "Tag request submitted successfully",
      );
    } catch (error) {
      console.error("Submit tag request error:", error);
      toastFunc(
        "error",
        "Request failed",
        error instanceof Error
          ? error.message
          : "The tag request could not be submitted. Please try again.",
      );
    } finally {
      setRequestTagSaving(false);
      setLoader(false);
    }
  };

  const bindFolderUploadInput = (input: HTMLInputElement | null): void => {
    (
      folderUploadInputRef as React.MutableRefObject<HTMLInputElement | null>
    ).current = input;
    if (!input) return;
    // Required for Chromium folder selection dialogs.
    input.setAttribute("webkitdirectory", "true");
    input.setAttribute("directory", "true");
    (input as HTMLInputElement & { webkitdirectory?: boolean }).webkitdirectory =
      true;
  };

  // Load taxonomy trees when the upload dialog opens.
  useEffect(() => {
    if (!showFileUpload) return;
    if (preserveFileUploadStateOnOpenRef.current) {
      preserveFileUploadStateOnOpenRef.current = false;
      return;
    }

    setUploadTagCategory(detectTaxonomyCategoryFromPath(currentFolder));
    setUploadTagTermIds([]);
    setUploadFiles([]);
    setUploadEmptyFolders([]);
    setUploadDragOver(false);

    let cancelled = false;
    const loadTags = async (): Promise<void> => {
      try {
        setUploadTagsLoading(true);
        const { trees, fields } = await loadManagedMetadataTagTreesCached();
        if (cancelled) return;
        setUploadTagTrees(trees);
        setUploadTagFields(fields);
      } catch (error) {
        console.error("Failed to load taxonomy tags:", error);
        if (!cancelled) {
          toastFunc("error", "Error", "Failed to load managed metadata tags");
        }
      } finally {
        if (!cancelled) setUploadTagsLoading(false);
      }
    };

    void loadTags();
    return () => {
      cancelled = true;
    };
  }, [showFileUpload, currentFolder]);

  const addLocalUploadItems = (
    items: ILocalUploadFile[],
    emptyFolders: string[] = [],
  ): void => {
    if (!items.length && !emptyFolders.length) return;

    let duplicateCount = 0;
    let skippedForLimit = 0;

    setUploadFiles((currentFiles) => {
      const nextFiles = [...currentFiles];

      for (const item of items) {
        const isDuplicate = nextFiles.some(
          (selectedFile) =>
            selectedFile.relativeFolderPath.toLowerCase() ===
              item.relativeFolderPath.toLowerCase() &&
            selectedFile.file.name.toLowerCase() ===
              item.file.name.toLowerCase() &&
            selectedFile.file.size === item.file.size &&
            selectedFile.file.lastModified === item.file.lastModified,
        );

        if (isDuplicate) {
          duplicateCount += 1;
          continue;
        }

        if (nextFiles.length >= MAX_LOCAL_UPLOAD_FILES) {
          skippedForLimit += 1;
          continue;
        }

        nextFiles.push(item);
      }

      return nextFiles;
    });

    if (emptyFolders.length) {
      setUploadEmptyFolders((current) =>
        Array.from(
          new Set([
            ...current,
            ...emptyFolders
              .map((path) => normalizeFolderPath(path))
              .filter(Boolean),
          ]),
        ),
      );
    }

    if (skippedForLimit) {
      toastFunc(
        "warn",
        "Maximum files reached",
        `You can upload a maximum of ${MAX_LOCAL_UPLOAD_FILES} files at a time.`,
      );
    } else if (duplicateCount) {
      toastFunc(
        "info",
        "Duplicate file ignored",
        `${duplicateCount} already selected ${
          duplicateCount === 1 ? "file was" : "files were"
        } ignored.`,
      );
    }
  };

  const onUploadDrop = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    e.stopPropagation();
    setUploadDragOver(false);
    if (fileUploading) return;

    void (async () => {
      try {
        const { files, emptyFolders } =
          await collectLocalUploadFilesFromDataTransfer(e.dataTransfer);
        if (!files.length && !emptyFolders.length) return;
        addLocalUploadItems(files, emptyFolders);
      } catch (error) {
        console.error("Failed to read dropped files/folders:", error);
        toastFunc(
          "error",
          "Error",
          "Could not read the dropped files or folders. Please try again.",
        );
      }
    })();
  };

  const onUploadFileInputChange = (
    e: React.ChangeEvent<HTMLInputElement>,
  ): void => {
    const files = e.target.files;
    if (!files?.length) {
      e.target.value = "";
      return;
    }

    addLocalUploadItems(
      Array.from(files).map((file) =>
        buildLocalUploadFile(file, getRelativeFolderPathFromFile(file)),
      ),
    );
    e.target.value = "";
  };

  const ensureUploadFolderHierarchy = async (
    destinationFolder: string,
    relativeFolderPaths: string[],
    sponsorId: number | null,
  ): Promise<void> => {
    const orderedPaths = expandRelativeFolderPaths(relativeFolderPaths);
    if (!orderedPaths.length) return;

    for (const relativePath of orderedPaths) {
      const fullPath = `${normalizeSharePointPath(destinationFolder)}/${relativePath}`;
      setUploadProgress((currentProgress) => ({
        ...currentProgress,
        currentFileName: `Creating folder: ${relativePath}`,
      }));

      try {
        await sp.web.folders.addUsingPath(fullPath);

        if (sponsorId && sponsorId > 0) {
          try {
            const folderItem: any = await sp.web
              .getFolderByServerRelativePath(fullPath)
              .listItemAllFields();
            const folderItemId = Number(folderItem?.Id ?? folderItem?.ID);
            if (folderItemId) {
              await sp.web.lists
                .getByTitle(listNames.loan)
                .items.getById(folderItemId)
                .update(buildSponsorLookupUpdatePayload(sponsorId));
            }
          } catch (sponsorError) {
            console.warn(
              `Folder created but sponsor could not be set for ${fullPath}:`,
              sponsorError,
            );
          }
        }
      } catch (error) {
        if (!isSharePointNameConflictError(error)) {
          throw error;
        }
      }
    }
  };

  // Upload selected files/folders while preserving relative hierarchy.
  const confirmFileUpload = async (): Promise<void> => {
    if (!uploadFiles.length && !uploadEmptyFolders.length) {
      toastFunc(
        "warn",
        "Validation",
        "Please select at least one file or folder",
      );
      return;
    }
    if (!currentFolder) {
      toastFunc("error", "Error", "No destination folder selected");
      return;
    }

    try {
      // Fresh listing so same-name file/folder conflicts are not missed from cache.
      let folderItems =
        folderCacheRef.current.get(currentFolder) || displayItems;
      try {
        folderItems = await fetchFolderContents(currentFolder);
        folderCacheRef.current.set(currentFolder, folderItems);
      } catch (listError) {
        console.warn(
          "Could not refresh folder before upload conflict check:",
          listError,
        );
      }

      const existingByName = new Map<string, "file" | "folder">();
      folderItems.forEach((item) => {
        const name = String(item.fileName || "").trim().toLowerCase();
        if (!name) return;
        existingByName.set(name, item.folderType === 1 ? "folder" : "file");
      });

      const conflictingFiles: string[] = [];
      const conflictingFolders: string[] = [];

      // Standalone files uploaded into the current folder.
      uploadFiles.forEach((item) => {
        if (item.relativeFolderPath) return;
        const name = item.file.name.trim();
        const key = name.toLowerCase();
        if (!key || !existingByName.has(key)) return;
        if (!conflictingFiles.includes(name)) {
          conflictingFiles.push(name);
        }
      });

      // Top-level folder names from folder uploads / empty folders.
      const topLevelFolderNames = new Set<string>();
      [...uploadEmptyFolders, ...uploadFiles.map((item) => item.relativeFolderPath)]
        .map((path) => normalizeFolderPath(path).split("/")[0] || "")
        .map((name) => name.trim())
        .filter(Boolean)
        .forEach((name) => topLevelFolderNames.add(name));

      topLevelFolderNames.forEach((name) => {
        const key = name.toLowerCase();
        if (!existingByName.has(key)) return;
        if (!conflictingFolders.includes(name)) {
          conflictingFolders.push(name);
        }
      });

      if (conflictingFiles.length || conflictingFolders.length) {
        const parts: string[] = [];
        if (conflictingFiles.length === 1) {
          parts.push(
            `A file named "${conflictingFiles[0]}" already exists in this folder.`,
          );
        } else if (conflictingFiles.length > 1) {
          parts.push(
            `These files already exist in this folder: ${conflictingFiles
              .map((name) => `"${name}"`)
              .join(", ")}.`,
          );
        }
        if (conflictingFolders.length === 1) {
          parts.push(
            `A folder named "${conflictingFolders[0]}" already exists in this folder.`,
          );
        } else if (conflictingFolders.length > 1) {
          parts.push(
            `These folders already exist in this folder: ${conflictingFolders
              .map((name) => `"${name}"`)
              .join(", ")}.`,
          );
        }

        toastFunc(
          "error",
          conflictingFolders.length && !conflictingFiles.length
            ? "Folder already exists"
            : conflictingFiles.length && !conflictingFolders.length
              ? "File already exists"
              : "Name already exists",
          `${parts.join(" ")} Please rename or choose a different item.`,
        );
        return;
      }

      setShowFileUpload(false);
      setFileUploading(true);
      setUploadProgress({
        completed: 0,
        total: Math.max(uploadFiles.length, 1),
        currentFileName: uploadFiles[0]
          ? getLocalUploadDisplayPath(uploadFiles[0])
          : "Preparing folders…",
        successCount: 0,
        failCount: 0,
        phase: "uploading",
      });
      const rootLoanFolder = mainFolders.find((f) =>
        currentFolder.includes(f.fileRef),
      );
      const sponsorId = rootLoanFolder?.sponsor?.id ?? null;
      const taxonomyTags =
        uploadTagCategory && uploadTagTermIds.length
          ? buildTaxonomyTags(
              uploadTagTermIds,
              uploadTagCategory,
              uploadTagTrees,
              uploadTagFields,
            )
          : [];
      const failedFiles: Array<{ item: ILocalUploadFile; message: string }> =
        [];
      let uploadedCount = 0;

      const relativeFolderPaths = expandRelativeFolderPaths([
        ...uploadEmptyFolders,
        ...uploadFiles.map((item) => item.relativeFolderPath),
      ]);

      if (relativeFolderPaths.length) {
        await ensureUploadFolderHierarchy(
          currentFolder,
          relativeFolderPaths,
          sponsorId,
        );
      }

      for (let fileIndex = 0; fileIndex < uploadFiles.length; fileIndex += 1) {
        const item = uploadFiles[fileIndex];
        const displayPath = getLocalUploadDisplayPath(item);
        const destinationFolder = item.relativeFolderPath
          ? `${normalizeSharePointPath(currentFolder)}/${item.relativeFolderPath}`
          : normalizeSharePointPath(currentFolder);

        setUploadProgress((currentProgress) => ({
          ...currentProgress,
          currentFileName: displayPath,
        }));

        try {
          // overwrite=false so SharePoint rejects an existing same-name file.
          const result = await sp.web
            .getFolderByServerRelativePath(destinationFolder)
            .files.add(item.file.name, item.file, false);

          const fileItem: any = await result.file.listItemAllFields();
          const itemId = Number(fileItem.Id ?? fileItem.ID);
          if (!itemId) {
            throw new Error(
              `Could not resolve the list item ID for "${displayPath}"`,
            );
          }

          if (sponsorId && sponsorId > 0) {
            await sp.web.lists
              .getByTitle(listNames.loan)
              .items.getById(itemId)
              .update(buildSponsorLookupUpdatePayload(sponsorId));
          }

          if (taxonomyTags.length) {
            await applyTaxonomyToListItem(itemId, taxonomyTags);
          }

          uploadedCount += 1;
        } catch (error) {
          console.error(`File upload failed for ${displayPath}:`, error);
          const isAlreadyUploaded = isSharePointNameConflictError(error);

          failedFiles.push({
            item,
            message: isAlreadyUploaded
              ? `"${displayPath}" is already uploaded to this folder.`
              : error instanceof Error
                ? error.message
                : "Upload failed",
          });
        } finally {
          setUploadProgress((currentProgress) => ({
            ...currentProgress,
            completed: fileIndex + 1,
            successCount: uploadedCount,
            failCount: failedFiles.length,
          }));
        }
      }

      setUploadProgress((currentProgress) => ({
        ...currentProgress,
        completed: Math.max(uploadFiles.length, 1),
        successCount: uploadedCount,
        failCount: failedFiles.length,
        phase: "complete",
      }));
      await new Promise((resolve) => setTimeout(resolve, 800));

      if (uploadedCount || relativeFolderPaths.length) {
        const updatedItems = await fetchFolderContents(currentFolder);
        folderCacheRef.current.set(currentFolder, updatedItems);
        invalidateLoanTreeCacheForPath(currentFolder);
        await refreshCurrentView();
      }

      if (failedFiles.length) {
        setUploadFiles(failedFiles.map(({ item }) => item));
        setUploadEmptyFolders([]);
        preserveFileUploadStateOnOpenRef.current = true;
        setShowFileUpload(true);
        const allAlreadyUploaded = failedFiles.every((item) =>
          /already uploaded/i.test(item.message),
        );
        toastFunc(
          "error",
          allAlreadyUploaded
            ? "File already uploaded"
            : uploadedCount
              ? "Upload partially completed"
              : "Upload failed",
          allAlreadyUploaded
            ? failedFiles.map(({ message }) => message).join(" ")
            : uploadedCount
              ? `${uploadedCount} ${
                  uploadedCount === 1 ? "file was" : "files were"
                } uploaded. ${failedFiles.length} failed and remain selected.`
              : `Could not upload: ${failedFiles
                  .map(({ item }) => getLocalUploadDisplayPath(item))
                  .join(", ")}`,
        );
      } else {
        const folderNote = relativeFolderPaths.length
          ? ` Folder structure preserved (${relativeFolderPaths.length} ${
              relativeFolderPaths.length === 1 ? "folder" : "folders"
            }).`
          : "";
        toastFunc(
          "success",
          "Success",
          uploadedCount
            ? `${uploadedCount} ${
                uploadedCount === 1 ? "file was" : "files were"
              } uploaded successfully.${folderNote}`
            : `Folder structure created successfully.${folderNote}`,
        );
        resetFileUploadState();
        setShowFileUpload(false);
      }
    } catch (error) {
      console.error("File upload failed:", error);
      preserveFileUploadStateOnOpenRef.current = true;
      setShowFileUpload(true);
      toastFunc(
        "error",
        "Error",
        error instanceof Error ? error.message : "Failed to upload file",
      );
    } finally {
      setFileUploading(false);
    }
  };

  // Close delete confirmation dialog.
  const closeDeleteDialog = (): void => {
    if (deleteLoading) return;
    setshowDeleteDialog(false);
    setDeleteTargets([]);
  };

  const getSourceFileMappingIds = async (
    sourceFileItemId: number,
  ): Promise<number[]> => {
    const mappingList = sp.web.lists.getByTitle(listNames.loanFileMapping);
    let paged = await mappingList.items
      .select("Id")
      .filter(`SourceFileItemId eq ${sourceFileItemId}`)
      .top(5000)
      .getPaged();
    const mappingIds = paged.results.map((mapping: any) =>
      Number(mapping.Id),
    );

    while (paged.hasNext) {
      paged = await paged.getNext();
      mappingIds.push(
        ...paged.results.map((mapping: any) => Number(mapping.Id)),
      );
    }

    return mappingIds.filter((mappingId) => mappingId > 0);
  };

  // Collect library item IDs under a folder (RecursiveAll) before recycle.
  const getDescendantLibraryItemIds = async (
    folderServerRelativeUrl: string,
  ): Promise<number[]> => {
    const folderPath = normalizeSharePointPath(folderServerRelativeUrl);
    if (!folderPath) return [];

    const list = sp.web.lists.getByTitle(listNames.loan);
    const ids: number[] = [];
    let pagingToken: string | undefined;

    try {
      do {
        const response: any = await list.renderListDataAsStream({
          ViewXml: `
            <View Scope="RecursiveAll">
              <Query>
                <OrderBy>
                  <FieldRef Name="ID" Ascending="TRUE" />
                </OrderBy>
              </Query>
              <ViewFields>
                <FieldRef Name="ID" />
              </ViewFields>
              <RowLimit Paged="TRUE">500</RowLimit>
            </View>
          `,
          FolderServerRelativeUrl: folderPath,
          Paging: pagingToken,
        });

        (response.Row || []).forEach((row: any) => {
          const id = Number(row?.ID || row?.Id || 0);
          if (id > 0) ids.push(id);
        });

        pagingToken = response.NextHref
          ? response.NextHref.split("?")[1]
          : undefined;
      } while (pagingToken);
    } catch (error) {
      console.warn(
        `Could not list descendants for mapping cleanup: ${folderPath}`,
        error,
      );
    }

    return Array.from(new Set(ids));
  };

  // Destination-side mappings that live under a deleted folder path.
  const getDestinationFolderMappingIds = async (
    folderServerRelativeUrl: string,
  ): Promise<number[]> => {
    const folderPath = normalizeSharePointPath(folderServerRelativeUrl);
    const destinationLoan =
      mainFolders
        .filter(
          (loan) =>
            !!loan.fileRef &&
            isFolderDescendantOrSelf(loan.fileRef, folderPath),
        )
        .sort(
          (left, right) =>
            normalizeSharePointPath(right.fileRef).length -
            normalizeSharePointPath(left.fileRef).length,
        )[0] || null;

    if (!destinationLoan?.id || !destinationLoan.fileRef) {
      return [];
    }

    const loanPath = normalizeSharePointPath(destinationLoan.fileRef);
    if (!isFolderDescendantOrSelf(loanPath, folderPath)) {
      return [];
    }

    const relativeFolderPath = folderPath
      .substring(loanPath.length)
      .replace(/^\/+|\/+$/g, "");

    // Root loan delete is not expected here; avoid wiping the whole loan's mappings.
    if (!relativeFolderPath) {
      return [];
    }

    const mappingList = sp.web.lists.getByTitle(listNames.loanFileMapping);
    const mappingIds: number[] = [];
    try {
      let paged = await mappingList.items
        .select("Id", "RelativeFolderPath")
        .filter(
          `DestinationLoanItemId eq ${Number(destinationLoan.id)} and IsActive eq 1`,
        )
        .top(5000)
        .getPaged();

      const collectMatching = (rows: any[]): void => {
        rows.forEach((mapping: any) => {
          const path = String(mapping?.RelativeFolderPath || "")
            .replace(/^\/+|\/+$/g, "")
            .trim();
          if (
            path === relativeFolderPath ||
            path.startsWith(`${relativeFolderPath}/`)
          ) {
            const id = Number(mapping?.Id || 0);
            if (id > 0) mappingIds.push(id);
          }
        });
      };

      collectMatching(paged.results);
      while (paged.hasNext) {
        paged = await paged.getNext();
        collectMatching(paged.results);
      }
    } catch (error) {
      console.warn(
        `Could not load destination mappings for cleanup under "${relativeFolderPath}":`,
        error,
      );
    }

    return Array.from(new Set(mappingIds));
  };

  const collectMappingIdsForDelete = async (
    row: ILoanRecord,
    itemPath: string,
    sourceFileItemId: number,
    isFolder: boolean,
  ): Promise<number[]> => {
    const mappingIdSet = new Set<number>();

    const addIds = (ids: number[]): void => {
      ids.forEach((id) => {
        if (id > 0) mappingIdSet.add(id);
      });
    };

    // Direct source mappings for this file/folder (hyperlinked as source).
    if (sourceFileItemId > 0) {
      addIds(await getSourceFileMappingIds(sourceFileItemId));
    }

    // Also remove the selected row's own mapping id when present.
    const rowMappingId = Number(row.mappingId || 0);
    if (rowMappingId > 0) {
      mappingIdSet.add(rowMappingId);
    }

    if (isFolder && itemPath) {
      // Source-side: nested files/folders under this folder may also be hyperlinked.
      const descendantIds = await getDescendantLibraryItemIds(itemPath);
      for (const descendantId of descendantIds) {
        if (descendantId === sourceFileItemId) continue;
        addIds(await getSourceFileMappingIds(descendantId));
      }

      // Destination-side: virtual hyperlinks listed under this parent folder.
      addIds(await getDestinationFolderMappingIds(itemPath));
    }

    return Array.from(mappingIdSet);
  };

  const deleteSourceFileMappings = async (
    mappingIds: number[],
  ): Promise<{ deleted: number; deactivated: number; failed: number }> => {
    const mappingList = sp.web.lists.getByTitle(listNames.loanFileMapping);
    let deleted = 0;
    let deactivated = 0;
    let failed = 0;

    for (const mappingId of mappingIds) {
      try {
        await mappingList.items.getById(mappingId).delete();
        deleted += 1;
      } catch (deleteError) {
        console.error(
          `Delete LoanFileMapping item ${mappingId} failed:`,
          deleteError,
        );
        try {
          await mappingList.items.getById(mappingId).update({
            IsActive: false,
          });
          deactivated += 1;
        } catch (deactivateError) {
          console.error(
            `Deactivate LoanFileMapping item ${mappingId} failed:`,
            deactivateError,
          );
          failed += 1;
        }
      }
    }

    return { deleted, deactivated, failed };
  };

  const resolveDeleteItemPath = async (
    row: ILoanRecord,
  ): Promise<{ itemId: number; itemPath: string }> => {
    const itemId = Number(row.id || 0);
    const cachedPath = normalizeSharePointPath(
      row.fileRef || row.serverRelativeUrl || "",
    );

    if (itemId > 0) {
      try {
        const item: any = await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(itemId)
          .select("Id", "FileRef", "FileLeafRef", "FSObjType")();
        const livePath = normalizeSharePointPath(
          String(item?.FileRef || cachedPath),
        );
        if (livePath) {
          return { itemId, itemPath: livePath };
        }
      } catch (error) {
        console.warn(
          "Could not resolve live SharePoint path for delete; using cached path.",
          error,
        );
      }
    }

    return { itemId, itemPath: cachedPath };
  };

  const getLibraryFileHandle = (itemId: number, itemPath: string) => {
    if (itemId > 0) {
      return sp.web.lists.getByTitle(listNames.loan).items.getById(itemId).file;
    }
    return sp.web.getFileByServerRelativePath(itemPath);
  };

  // Discard checkout/lock so Excel/Word files can be deleted reliably.
  const ensureOfficeFileUnlocked = async (
    itemId: number,
    itemPath: string,
  ): Promise<string> => {
    let resolvedPath = normalizeSharePointPath(itemPath);
    if (!itemId && !resolvedPath) return resolvedPath;

    try {
      const file = getLibraryFileHandle(itemId, resolvedPath);
      const info: any = await file.select(
        "CheckOutType",
        "ServerRelativeUrl",
        "Name",
      )();
      if (info?.ServerRelativeUrl) {
        resolvedPath = normalizeSharePointPath(String(info.ServerRelativeUrl));
      }

      // CheckOutType: 0 = online, 1 = offline, 2 = none
      const checkOutType = Number(info?.CheckOutType ?? 2);
      if (checkOutType === 2) {
        return resolvedPath;
      }

      try {
        await getLibraryFileHandle(itemId, resolvedPath).undoCheckout();
      } catch (undoError) {
        console.warn("undoCheckout failed; trying discard check-in:", undoError);
        try {
          // CheckinType.Overwrite = 2 discards the checkout.
          await getLibraryFileHandle(itemId, resolvedPath).checkin(
            "Discarded checkout to allow delete",
            2,
          );
        } catch (checkinError) {
          console.warn("discard check-in failed:", checkinError);
        }
      }
    } catch (error) {
      // Best effort only; delete may still succeed by item ID.
      console.warn("ensureOfficeFileUnlocked skipped:", error);
    }

    return resolvedPath;
  };

  const recycleLibraryItem = async (
    itemId: number,
    itemPath: string,
    isFolder: boolean,
  ): Promise<void> => {
    // Prefer item ID so deletes still work after Excel/Word rename.
    if (itemId > 0) {
      try {
        await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(itemId)
          .recycle();
        return;
      } catch (error) {
        // Fall back to path-based recycle for older items / edge cases.
        if (!itemPath) throw error;
        console.warn(
          "Delete by item ID failed; retrying with server-relative path.",
          error,
        );
      }
    }

    if (!itemPath) {
      throw new Error("Missing SharePoint path for delete");
    }

    if (isFolder) {
      await sp.web.getFolderByServerRelativePath(itemPath).recycle();
      return;
    }

    await sp.web.getFileByServerRelativePath(itemPath).recycle();
  };

  const recycleLibraryItemWithUnlock = async (
    itemId: number,
    itemPath: string,
    isFolder: boolean,
  ): Promise<string> => {
    let resolvedPath = normalizeSharePointPath(itemPath);

    if (!isFolder) {
      resolvedPath = await ensureOfficeFileUnlocked(itemId, resolvedPath);
    }

    let lastError: unknown;

    for (let attempt = 1; attempt <= 3; attempt += 1) {
      try {
        await recycleLibraryItem(itemId, resolvedPath, isFolder);
        return resolvedPath;
      } catch (error) {
        lastError = error;

        if (
          !isFolder &&
          itemId > 0 &&
          isSharePointFileNotFoundError(error)
        ) {
          await sp.web.lists
            .getByTitle(listNames.loan)
            .items.getById(itemId)
            .recycle();
          return resolvedPath;
        }

        if (!isFolder && isSharePointFileLockError(error) && attempt < 3) {
          resolvedPath = await ensureOfficeFileUnlocked(itemId, resolvedPath);
          await new Promise((resolve) =>
            setTimeout(resolve, 700 * attempt),
          );
          continue;
        }

        throw error;
      }
    }

    throw lastError;
  };

  const deleteOneLibraryItem = async (
    row: ILoanRecord,
  ): Promise<{ itemName: string; itemPath: string; mappingFailed: number }> => {
    const isFolder = row.folderType === 1;
    const itemName = row.fileName || (isFolder ? "folder" : "file");
    let itemPath = normalizeSharePointPath(
      row.fileRef || row.serverRelativeUrl || "",
    );
    let sourceFileItemId = Number(row.id || 0);

    const resolved = await resolveDeleteItemPath(row);
    itemPath = resolved.itemPath || itemPath;
    sourceFileItemId = resolved.itemId || sourceFileItemId;

    if (!itemPath && sourceFileItemId <= 0) {
      throw new Error(`Could not resolve "${itemName}" to delete`);
    }

    // Collect LoanFileMapping rows before recycle (needs live folder path/ids).
    // Folder delete also removes nested source mappings + destination hyperlinks
    // under that parent so linked files/folders do not stay visible.
    const mappingIds = await collectMappingIdsForDelete(
      row,
      itemPath,
      sourceFileItemId,
      isFolder,
    );

    itemPath = await recycleLibraryItemWithUnlock(
      sourceFileItemId,
      itemPath,
      isFolder,
    );

    const mappingCleanup = mappingIds.length
      ? await deleteSourceFileMappings(mappingIds)
      : { deleted: 0, deactivated: 0, failed: 0 };

    await logActivity({
      title: itemName,
      action: "Delete",
      fromPath: itemPath,
      toPath: "",
      result: mappingCleanup.failed ? "Failed" : "Success",
    });

    return {
      itemName,
      itemPath,
      mappingFailed: mappingCleanup.failed,
    };
  };

  // Delete one or more files/folders from the SharePoint library (recycle bin).
  const confirmDeleteItem = async (): Promise<void> => {
    const rows = getBulkActionItems(
      deleteTargets.length
        ? deleteTargets
        : selectedRowRef.current
          ? [selectedRowRef.current]
          : [],
    );
    if (!rows.length) {
      toastFunc("error", "Error", "Invalid item selected");
      return;
    }

    selectedRowRef.current = null;
    clearTableSelection();

    try {
      // Close popup first, then force page loader to paint before delete work.
      flushSync(() => {
        setshowDeleteDialog(false);
        setDeleteTargets([]);
        setDeleteLoading(true);
        setLoader(true);
      });

      let successCount = 0;
      let mappingFailedTotal = 0;
      const failedNames: string[] = [];

      for (const row of rows) {
        try {
          const result = await deleteOneLibraryItem(row);
          successCount += 1;
          mappingFailedTotal += result.mappingFailed;
        } catch (error) {
          console.error("confirmDeleteItem item error:", error);
          failedNames.push(row.fileName || "item");
          await logActivity({
            title: row.fileName || "item",
            action: "Delete",
            fromPath: row.fileRef || "",
            toPath: "",
            result: "Failed",
          });
        }
      }

      if (successCount) {
        // Clear all folder caches so linked destinations do not keep deleted rows.
        folderCacheRef.current.clear();
        if (!currentFolder) {
          await getLoanData(drpdown.sponsor, false);
        } else {
          invalidateLoanTreeCacheForPath(currentFolder);
          const items = await fetchFolderContents(currentFolder);
          folderCacheRef.current.set(
            normalizeSharePointPath(currentFolder),
            items,
          );
          await refreshCurrentView();
        }
      }

      if (failedNames.length && successCount) {
        toastFunc(
          "error",
          "Delete partially completed",
          `${successCount} deleted. Failed: ${failedNames.join(", ")}`,
        );
      } else if (failedNames.length) {
        toastFunc(
          "error",
          "Error",
          failedNames.length === 1
            ? `Failed to delete "${failedNames[0]}"`
            : `Failed to delete ${failedNames.length} items`,
        );
      } else if (mappingFailedTotal) {
        toastFunc(
          "error",
          "Deleted; mapping cleanup incomplete",
          `${mappingFailedTotal} mapping records could not be cleaned up.`,
        );
      } else {
        toastFunc(
          "success",
          "Success",
          successCount === 1
            ? `"${rows[0].fileName}" moved to the recycle bin`
            : `${successCount} items moved to the recycle bin`,
        );
      }
    } catch (error) {
      console.error("confirmDeleteItem error:", error);
      toastFunc(
        "error",
        isSharePointFileLockError(error) ? "File is still open" : "Error",
        isSharePointFileLockError(error)
          ? "One or more files are still open in Excel/Word. Close them and try again."
          : getSharePointErrorMessage(error) || "Failed to delete",
      );
    } finally {
      setDeleteLoading(false);
      setLoader(false);
    }
  };

  // share functionality — embed SharePoint dialog in-page (no separate browser window)
  const closeShareDialog = (): void => {
    setShowShareDialog(false);
    setShareDialogUrl("");
    setShareItemName("");
  };

  const openNativeShareDialog = async (rowData: ILoanRecord): Promise<void> => {
    try {
      const library = await sp.web.lists
        .getByTitle(listNames.loan)
        .select("Id")();

      const shareUrl =
        `${props.context.pageContext.web.absoluteUrl}/_layouts/15/sharedialog.aspx` +
        `?listId=${encodeURIComponent(library.Id)}` +
        `&listItemId=${rowData.id}` +
        `&itemName=${encodeURIComponent(rowData.fileName)}` +
        `&clientId=SPList` +
        `&ma=0` +
        `&IsDlg=1`;

      setShareItemName(rowData.fileName);
      setShareDialogUrl(shareUrl);
      setShowShareDialog(true);
    } catch (error) {
      console.error("Open Share Dialog Error:", error);
      toastFunc("error", "Error", "Failed to open share dialog");
    }
  };
  // Hyperlink source file(s)/folder(s) into another loan under the same sponsor.
  const closeHyperlinkDialog = (allowWhileLoading = false): void => {
    if (hyperlinkLoading && !allowWhileLoading) return;
    setShowHyperlinkDialog(false);
    setHyperlinkTarget(null);
    setHyperlinkTargets([]);
    setHyperlinkSourceLoan(null);
    setHyperlinkLoanOptions([]);
    setSelectedHyperlinkLoans([]);
  };

  const resolveHyperlinkSourceLoan = (
    item: ILoanRecord,
  ): ILoanRecord | null => {
    const sourcePath = normalizeSharePointPath(item.fileRef);
    return (
      mainFolders
        .filter(
          (loan) =>
            !!loan.fileRef &&
            isFolderDescendantOrSelf(loan.fileRef, sourcePath),
        )
        .sort(
          (left, right) =>
            normalizeSharePointPath(right.fileRef).length -
            normalizeSharePointPath(left.fileRef).length,
        )[0] || null
    );
  };

  const resolveHyperlinkItemId = async (
    item: ILoanRecord,
  ): Promise<ILoanRecord> => {
    if (Number(item.id) > 0) {
      return isFolderRecord(item) ? { ...item, folderType: 1 } : item;
    }

    const itemPath = normalizeSharePointPath(
      item.fileRef || item.serverRelativeUrl || "",
    );
    if (!itemPath) return item;

    try {
      if (isFolderRecord(item)) {
        const folder: any = await sp.web
          .getFolderByServerRelativePath(itemPath)
          .select("ListItemAllFields/Id")
          .expand("ListItemAllFields")();
        const folderId = Number(folder?.ListItemAllFields?.Id || 0);
        return {
          ...item,
          id: folderId > 0 ? folderId : item.id,
          folderType: 1,
          fileRef: itemPath,
          serverRelativeUrl: item.serverRelativeUrl || itemPath,
        };
      }

      const file: any = await sp.web
        .getFileByServerRelativePath(itemPath)
        .select("ListItemAllFields/Id")
        .expand("ListItemAllFields")();
      const fileId = Number(file?.ListItemAllFields?.Id || 0);
      return {
        ...item,
        id: fileId > 0 ? fileId : item.id,
        fileRef: itemPath,
        serverRelativeUrl: item.serverRelativeUrl || itemPath,
      };
    } catch (error) {
      console.warn(
        `Resolve hyperlink item id failed for "${item.fileName}":`,
        error,
      );
      return item;
    }
  };

  const openHyperlinkDialog = async (
    itemOrItems: ILoanRecord | ILoanRecord[] | null | undefined,
  ): Promise<void> => {
    if (!canShowMultiSelect) {
      toastFunc(
        "warn",
        "Not available here",
        "Hyperlink is available from folder level 2 and deeper.",
      );
      return;
    }

    const requested = (Array.isArray(itemOrItems)
      ? itemOrItems
      : itemOrItems
        ? [itemOrItems]
        : []
    ).filter(Boolean) as ILoanRecord[];

    const resolvedRequested = await Promise.all(
      requested.map((item) => resolveHyperlinkItemId(item)),
    );
    const targets = getHyperlinkableItems(resolvedRequested);

    if (!targets.length) {
      toastFunc(
        "warn",
        "No valid items",
        "Select one or more files or folders to hyperlink.",
      );
      return;
    }

    const sourceLoans = targets.map((item) => ({
      item,
      sourceLoan: resolveHyperlinkSourceLoan(item),
    }));
    const missingSource = sourceLoans.find((entry) => !entry.sourceLoan);
    if (missingSource) {
      toastFunc(
        "warn",
        "Parent sponsor not found",
        `"${missingSource.item.fileName}" is not associated with a parent sponsor.`,
      );
      return;
    }

    const primarySourceLoan = sourceLoans[0].sourceLoan as ILoanRecord;
    const sponsorId = Number(
      primarySourceLoan.sponsor?.id ?? targets[0].sponsor?.id ?? 0,
    );
    if (!sponsorId) {
      toastFunc(
        "warn",
        "Parent sponsor not found",
        "The selected items are not associated with a parent sponsor.",
      );
      return;
    }

    const mixedLoan = sourceLoans.some(
      (entry) =>
        !pathsEqual(
          entry.sourceLoan?.fileRef || "",
          primarySourceLoan.fileRef || "",
        ),
    );
    if (mixedLoan) {
      toastFunc(
        "warn",
        "Mixed loans",
        "Select items from the same loan to hyperlink together.",
      );
      return;
    }

    const associatedLoans = mainFolders
      .filter(
        (loan) =>
          Number(loan.sponsor?.id || 0) === sponsorId &&
          !pathsEqual(loan.fileRef, primarySourceLoan.fileRef),
      )
      .sort((left, right) =>
        String(left.fileName || left.name || "").localeCompare(
          String(right.fileName || right.name || ""),
          undefined,
          { numeric: true, sensitivity: "base" },
        ),
      );

    setHyperlinkTargets(targets);
    setHyperlinkTarget(targets[0]);
    setHyperlinkSourceLoan(primarySourceLoan);
    setHyperlinkLoanOptions(associatedLoans);
    setSelectedHyperlinkLoans([]);
    setShowHyperlinkDialog(true);
  };

  // Validate that every parent folder above the selected folder exists on destination.
  // Example: hyperlink Folder2 under Folder1 → destination must already have Folder1.
  // Returns the first missing parent folder name, or null when hierarchy is complete.
  const findMissingDestinationParentFolder = async (
    selectedFolderPath: string,
    sourceLoanPath: string,
    destinationLoanPath: string,
  ): Promise<string | null> => {
    const selected = normalizeSharePointPath(selectedFolderPath);
    const sourceLoan = normalizeSharePointPath(sourceLoanPath);
    const destinationLoan = normalizeSharePointPath(destinationLoanPath);

    if (
      !selected ||
      !sourceLoan ||
      !destinationLoan ||
      !isFolderDescendantOrSelf(sourceLoan, selected)
    ) {
      return null;
    }

    const relative = selected
      .substring(sourceLoan.length)
      .replace(/^\/+|\/+$/g, "");
    const segments = relative.split("/").filter(Boolean);
    // Selected is directly under loan root — parent is the loan folder itself.
    if (segments.length < 2) {
      return null;
    }

    for (let index = 0; index < segments.length - 1; index += 1) {
      const ancestorRelative = segments.slice(0, index + 1).join("/");
      const destinationAncestorPath = `${destinationLoan}/${ancestorRelative}`;
      try {
        const destinationFolder: any = await sp.web
          .getFolderByServerRelativePath(destinationAncestorPath)
          .select("Exists")();
        if (destinationFolder?.Exists === false) {
          return segments[index];
        }
      } catch {
        return segments[index];
      }
    }

    return null;
  };

  // Load nested files and folders under a folder for folder-level hyperlink expansion.
  const fetchDescendantsUnderFolder = async (
    folderServerRelativeUrl: string,
  ): Promise<ILoanRecord[]> => {
    const list = sp.web.lists.getByTitle(listNames.loan);
    const rowsByKey = new Map<string, ILoanRecord>();
    const rootPath = normalizeSharePointPath(folderServerRelativeUrl);

    const addRecord = (record: ILoanRecord): void => {
      const itemId = Number(record.id);
      const itemPath = normalizeSharePointPath(record.fileRef || "");
      if (!itemId || itemId <= 0 || !itemPath) return;
      if (pathsEqual(itemPath, rootPath)) return;
      // Only keep items that are truly under the selected folder.
      if (!isFolderDescendantOrSelf(rootPath, itemPath)) return;

      const key = `${isFolderRecord(record) ? "f" : "i"}:${itemPath.toLowerCase()}`;
      if (!rowsByKey.has(key)) {
        rowsByKey.set(key, {
          ...record,
          id: itemId,
          fileRef: itemPath,
          serverRelativeUrl: record.serverRelativeUrl || itemPath,
          folderType: isFolderRecord(record) ? 1 : 0,
        });
      }
    };

    const streamFolder = async (
      folderPath: string,
      recursive: boolean,
    ): Promise<void> => {
      let pagingToken: string | undefined;
      do {
        const request: Record<string, unknown> = {
          ViewXml: `
            <View Scope="${recursive ? "RecursiveAll" : "DefaultValue"}">
              <Query>
                <OrderBy>
                  <FieldRef Name="FSObjType" Ascending="FALSE" />
                  <FieldRef Name="FileLeafRef" Ascending="TRUE" />
                </OrderBy>
              </Query>
              <ViewFields>${VIEW_FIELDS_XML}</ViewFields>
              <RowLimit Paged="TRUE">500</RowLimit>
            </View>
          `,
          FolderServerRelativeUrl: folderPath,
        };
        if (pagingToken) {
          request.Paging = pagingToken;
        }

        const response: any = await list.renderListDataAsStream(request);
        (response.Row || []).forEach((row: any) => {
          addRecord(mapRowToLoanRecord(row));
        });
        pagingToken = response.NextHref
          ? String(response.NextHref).replace(/^\?/, "")
          : undefined;
      } while (pagingToken);
    };

    // 1) Recursive stream under the selected folder (files + folders).
    try {
      await streamFolder(rootPath, true);
    } catch (recursiveError) {
      console.warn(
        `Recursive descendant load failed for ${rootPath}:`,
        recursiveError,
      );
    }

    // 2) Level-by-level walk (more reliable for nested second-level folders).
    const walkFolder = async (folderPath: string): Promise<void> => {
      const childFolders: ILoanRecord[] = [];
      try {
        await streamFolder(folderPath, false);
      } catch (levelError) {
        console.warn(`Level load failed for ${folderPath}:`, levelError);
      }

      // Capture folders found at this level for deeper walks.
      Array.from(rowsByKey.values()).forEach((record) => {
        if (!isFolderRecord(record)) return;
        const parentPath = getParentFolderPath(record.fileRef);
        if (pathsEqual(parentPath, folderPath)) {
          childFolders.push(record);
        }
      });

      // 3) PnP files API fallback to guarantee nested files are collected.
      try {
        const files: any[] = await sp.web
          .getFolderByServerRelativePath(folderPath)
          .files.select("Name", "ServerRelativeUrl")
          .top(5000)();

        for (const file of files || []) {
          const filePath = normalizeSharePointPath(
            file.ServerRelativeUrl || `${folderPath}/${file.Name}`,
          );
          if (!filePath || pathsEqual(filePath, rootPath)) continue;
          try {
            const listItem: any = await sp.web
              .getFileByServerRelativePath(filePath)
              .getItem("Id");
            const fileId = Number(listItem?.Id || 0);
            if (fileId <= 0) continue;
            addRecord({
              id: fileId,
              name: String(file.Name || ""),
              fileName: String(file.Name || ""),
              fileRef: filePath,
              serverRelativeUrl: filePath,
              folderType: 0,
              type: "existing",
              sponsor: { id: null, sponsorTitle: "" },
              createdby: "",
              createddate: null,
              modifieddate: null,
              assetmanagement: "",
              servicing: "",
              legal: "",
            });
          } catch (fileItemError) {
            console.warn(
              `Resolve nested file item failed for ${filePath}:`,
              fileItemError,
            );
          }
        }
      } catch (filesError) {
        console.warn(`PnP files fallback failed for ${folderPath}:`, filesError);
      }

      // Also discover subfolders via PnP when stream misses them.
      try {
        const folders: any[] = await sp.web
          .getFolderByServerRelativePath(folderPath)
          .folders.select("Name", "ServerRelativeUrl")
          .top(5000)();
        for (const folder of folders || []) {
          const name = String(folder.Name || "");
          if (!name || name === "Forms" || name.startsWith("_")) continue;
          const childPath = normalizeSharePointPath(
            folder.ServerRelativeUrl || `${folderPath}/${name}`,
          );
          if (!childPath || pathsEqual(childPath, rootPath)) continue;
          try {
            const folderItem: any = await sp.web
              .getFolderByServerRelativePath(childPath)
              .getItem("Id");
            const folderId = Number(folderItem?.Id || 0);
            if (folderId <= 0) continue;
            const childRecord: ILoanRecord = {
              id: folderId,
              name,
              fileName: name,
              fileRef: childPath,
              serverRelativeUrl: childPath,
              folderType: 1,
              type: "existing",
              sponsor: { id: null, sponsorTitle: "" },
              createdby: "",
              createddate: null,
              modifieddate: null,
              assetmanagement: "",
              servicing: "",
              legal: "",
            };
            addRecord(childRecord);
            childFolders.push(childRecord);
          } catch (folderItemError) {
            console.warn(
              `Resolve nested folder item failed for ${childPath}:`,
              folderItemError,
            );
          }
        }
      } catch (foldersError) {
        console.warn(
          `PnP folders fallback failed for ${folderPath}:`,
          foldersError,
        );
      }

      const visited = new Set<string>();
      for (const child of childFolders) {
        const childPath = normalizeSharePointPath(child.fileRef);
        const key = childPath.toLowerCase();
        if (!childPath || visited.has(key)) continue;
        visited.add(key);
        await walkFolder(childPath);
      }
    };

    try {
      await walkFolder(rootPath);
    } catch (walkError) {
      console.warn(
        `Folder tree walk fallback failed for ${rootPath}:`,
        walkError,
      );
    }

    // Folders first (shallow → deep), then files, so parents map before children.
    return Array.from(rowsByKey.values()).sort((left, right) => {
      const leftType = isFolderRecord(left) ? 1 : 0;
      const rightType = isFolderRecord(right) ? 1 : 0;
      if (leftType !== rightType) {
        return rightType - leftType;
      }
      return (
        normalizeSharePointPath(left.fileRef).length -
        normalizeSharePointPath(right.fileRef).length
      );
    });
  };

  const buildHyperlinkMappingPayload = (
    target: ILoanRecord,
    destinationLoan: ILoanRecord,
    relativeFolderPath: string,
    sourceItemUrl: string,
  ): Record<string, unknown> => ({
    Title: String(target.fileName || "").substring(0, 255),
    SourceFileItemId: Number(target.id),
    SourceFileUrl: {
      Url: sourceItemUrl,
      Description: String(target.fileName || "").substring(0, 255),
    },
    DestinationLoanItemId: Number(destinationLoan.id),
    RelativeFolderPath: relativeFolderPath || "",
    IsActive: true,
  });

  const upsertHyperlinkMapping = async (options: {
    target: ILoanRecord;
    destinationLoan: ILoanRecord;
    sourceLoanPath: string;
    mappingList: any;
    // When expanding a folder tree, nested items may live under virtual linked parents.
    allowMissingDestinationFolder?: boolean;
    // Folder-expansion nested files should still write LoanFileMapping rows.
    ignorePhysicalFileConflict?: boolean;
  }): Promise<
    | "created"
    | "restored"
    | "duplicate"
    | "missing-folder"
    | "skipped"
    | "failed"
  > => {
    const {
      target,
      destinationLoan,
      sourceLoanPath,
      mappingList,
      allowMissingDestinationFolder = false,
      ignorePhysicalFileConflict = false,
    } = options;
    const isFolder = isFolderRecord(target);
    const sourceItemPath = normalizeSharePointPath(target.fileRef);
    const sourceParentPath = getParentFolderPath(sourceItemPath);
    if (
      !sourceLoanPath ||
      !isFolderDescendantOrSelf(sourceLoanPath, sourceParentPath)
    ) {
      console.error("Hyperlink path is outside source loan", {
        sourceLoanPath,
        sourceParentPath,
        sourceItemPath,
      });
      return "failed";
    }
    const relativeFolderPath = sourceParentPath
      .substring(sourceLoanPath.length)
      .replace(/^\/+|\/+$/g, "");
    const sourceItemUrl = toAbsoluteSharePointUrl(
      target.serverRelativeUrl || sourceItemPath,
    );

    if (
      !destinationLoan.id ||
      !destinationLoan.fileRef ||
      !target.id ||
      !sourceItemUrl
    ) {
      console.error("Hyperlink mapping missing required ids/url", {
        destinationLoanId: destinationLoan.id,
        targetId: target.id,
        sourceItemUrl,
      });
      return "failed";
    }

    const destinationLoanPath = normalizeSharePointPath(destinationLoan.fileRef);
    const destinationFolderPath = relativeFolderPath
      ? `${destinationLoanPath}/${relativeFolderPath}`
      : destinationLoanPath;

    // File hyperlinks still require the destination parent folder.
    // Folder hyperlinks always save LoanFileMapping (virtual path is OK).
    if (!isFolder && !allowMissingDestinationFolder) {
      let destinationFolderExists = false;
      try {
        const destinationFolder: any = await sp.web
          .getFolderByServerRelativePath(destinationFolderPath)
          .select("Exists")();
        destinationFolderExists = destinationFolder?.Exists !== false;
      } catch (folderError) {
        console.warn(
          `Destination folder not found for loan ${destinationLoan.fileName}:`,
          folderError,
        );
      }

      if (!destinationFolderExists) {
        await logActivity({
          title: target.fileName,
          action: "Hyperlink",
          fromPath: sourceItemPath,
          toPath: destinationFolderPath,
          loanNumber: destinationLoan.fileName,
          result: "Failed",
        });
        return "missing-folder";
      }
    }

    const destinationItemPath = `${destinationFolderPath}/${target.fileName}`;

    // File hyperlinks only: block when a same-named physical file already exists.
    // Nested files under a folder hyperlink still write mapping rows.
    let physicalFileConflict = false;
    if (!isFolder && !ignorePhysicalFileConflict) {
      try {
        const existingFile: any = await sp.web
          .getFileByServerRelativePath(destinationItemPath)
          .select("Exists", "Name")();
        physicalFileConflict =
          existingFile?.Exists !== false &&
          !!String(existingFile?.Name || "").trim();
      } catch {
        physicalFileConflict = false;
      }
    }

    // Keep lookup simple — complex OR filters can fail on some tenants.
    let existingSourceMapping: Pick<
      ILoanFileMapping,
      "Id" | "IsActive" | "SourceFileItemId"
    > | undefined;
    let activeTitleDuplicate: Pick<
      ILoanFileMapping,
      "Id" | "IsActive" | "SourceFileItemId"
    > | undefined;
    try {
      const bySource: Pick<
        ILoanFileMapping,
        "Id" | "IsActive" | "SourceFileItemId"
      >[] = await mappingList.items
        .select("Id", "IsActive", "SourceFileItemId")
        .filter(
          `DestinationLoanItemId eq ${Number(destinationLoan.id)} and ` +
            `SourceFileItemId eq ${Number(target.id)}`,
        )
        .top(20)();
      existingSourceMapping = bySource[0];

      const byTitle: Pick<
        ILoanFileMapping,
        "Id" | "IsActive" | "SourceFileItemId"
      >[] = await mappingList.items
        .select("Id", "IsActive", "SourceFileItemId")
        .filter(
          `DestinationLoanItemId eq ${Number(destinationLoan.id)} and ` +
            `RelativeFolderPath eq '${escapeODataString(
              relativeFolderPath || "",
            )}' and ` +
            `Title eq '${escapeODataString(target.fileName)}' and ` +
            `IsActive eq 1`,
        )
        .top(20)();
      activeTitleDuplicate = byTitle.find(
        (mapping) => Number(mapping.SourceFileItemId) !== Number(target.id),
      );
    } catch (lookupError) {
      console.warn(
        `Lookup existing hyperlink mappings failed for "${target.fileName}" (continuing with create):`,
        lookupError,
      );
    }

    const mappingPayload = buildHyperlinkMappingPayload(
      target,
      destinationLoan,
      relativeFolderPath,
      sourceItemUrl,
    );

    // Same source already linked — refresh and treat as success.
    if (existingSourceMapping?.IsActive) {
      try {
        await mappingList.items
          .getById(existingSourceMapping.Id)
          .update(mappingPayload);
      } catch (updateError) {
        console.warn(
          `Refresh active hyperlink mapping failed for "${target.fileName}":`,
          updateError,
        );
      }
      folderCacheRef.current.delete(destinationFolderPath);
      folderCacheRef.current.delete(destinationItemPath);
      return "restored";
    }

    if (physicalFileConflict || activeTitleDuplicate) {
      await logActivity({
        title: target.fileName,
        action: "Hyperlink",
        fromPath: sourceItemPath,
        toPath: destinationFolderPath,
        loanNumber: destinationLoan.fileName,
        result: "Failed",
      });
      return "duplicate";
    }

    if (existingSourceMapping) {
      try {
        await mappingList.items
          .getById(existingSourceMapping.Id)
          .update(mappingPayload);
      } catch (restoreError) {
        console.error(
          `Restore hyperlink mapping failed for "${target.fileName}":`,
          restoreError,
        );
        return "failed";
      }
      await logActivity({
        title: target.fileName,
        action: "Hyperlink",
        fromPath: sourceItemPath,
        toPath: destinationFolderPath,
        loanNumber: destinationLoan.fileName,
        result: "Success",
      });
      folderCacheRef.current.delete(destinationFolderPath);
      folderCacheRef.current.delete(destinationItemPath);
      return "restored";
    }

    try {
      await mappingList.items.add(mappingPayload);
    } catch (createError: any) {
      // Fallback: some lists accept hyperlink fields as "url, description".
      try {
        await mappingList.items.add({
          ...mappingPayload,
          SourceFileUrl: `${sourceItemUrl}, ${String(target.fileName || "").substring(0, 255)}`,
        });
      } catch (fallbackError) {
        console.error(
          `Create hyperlink mapping failed for "${target.fileName}" -> ${destinationLoan.fileName}:`,
          createError,
          fallbackError,
        );
        await logActivity({
          title: target.fileName,
          action: "Hyperlink",
          fromPath: sourceItemPath,
          toPath: destinationFolderPath,
          loanNumber: destinationLoan.fileName,
          result: "Failed",
        });
        return "failed";
      }
    }

    await logActivity({
      title: target.fileName,
      action: "Hyperlink",
      fromPath: sourceItemPath,
      toPath: destinationFolderPath,
      loanNumber: destinationLoan.fileName,
      result: "Success",
    });
    folderCacheRef.current.delete(destinationFolderPath);
    folderCacheRef.current.delete(destinationItemPath);
    return "created";
  };

  const saveFileHyperlink = async (): Promise<void> => {
    const targets =
      hyperlinkTargets.length > 0
        ? hyperlinkTargets
        : hyperlinkTarget
          ? [hyperlinkTarget]
          : [];

    if (
      !targets.length ||
      !hyperlinkSourceLoan?.fileRef ||
      !selectedHyperlinkLoans.length
    ) {
      toastFunc(
        "warn",
        "Validation",
        "Select at least one destination loan number.",
      );
      return;
    }

    const sourceLoanPath = normalizeSharePointPath(hyperlinkSourceLoan.fileRef);
    const destinationLoans = [...selectedHyperlinkLoans];
    const mappingList = sp.web.lists.getByTitle(listNames.loanFileMapping);
    const failedLoans: ILoanRecord[] = [];
    const duplicateLoans: ILoanRecord[] = [];
    const missingFolderLoans: ILoanRecord[] = [];
    let createdCount = 0;
    let restoredCount = 0;
    let linkedItemCount = 0;
    let lastFailureReason = "";

    try {
      // Close popup first, then force page loader to paint before long SP writes.
      flushSync(() => {
        closeHyperlinkDialog(true);
        setHyperlinkLoading(true);
        setLoader(true);
      });

      for (const target of targets) {
        if (!target?.id || !target.fileRef) {
          lastFailureReason = `"${target?.fileName || "Item"}" is missing a SharePoint item id or path.`;
          continue;
        }

        const isFolder = isFolderRecord(target);
        const sourceItemPath = normalizeSharePointPath(target.fileRef);
        let targetLinked = false;

        // Folder hyperlink: selected folder + nested folders/files only.
        // Parent folders must already exist on destination (validated per loan below).
        // File hyperlink path stays single-item only.
        let nestedItems: ILoanRecord[] = [];
        if (isFolder) {
          try {
            nestedItems = (await fetchDescendantsUnderFolder(sourceItemPath)).filter(
              (item) =>
                Number(item.id) > 0 &&
                !!item.fileRef &&
                !!item.fileName &&
                !pathsEqual(item.fileRef, sourceItemPath),
            );
            if (!nestedItems.length) {
              console.warn(
                `No nested files/folders found under "${target.fileName}" (${sourceItemPath}).`,
              );
            }
          } catch (error) {
            console.warn(
              `Load items under folder "${target.fileName}" failed:`,
              error,
            );
          }
        }
        const workItems: ILoanRecord[] = isFolder
          ? [
              { ...target, folderType: 1 },
              ...nestedItems.map((item) =>
                isFolderRecord(item)
                  ? { ...item, folderType: 1 }
                  : { ...item, folderType: 0 },
              ),
            ]
          : [target];

        for (const destinationLoan of destinationLoans) {
          if (!destinationLoan.id || !destinationLoan.fileRef) {
            failedLoans.push(destinationLoan);
            lastFailureReason = `Destination loan "${destinationLoan.fileName || ""}" is missing an id/path.`;
            await logActivity({
              title: target.fileName,
              action: "Hyperlink",
              fromPath: sourceItemPath,
              toPath: "",
              loanNumber: destinationLoan.fileName || "",
              result: "Failed",
            });
            continue;
          }

          // Folder hyperlink: require full parent hierarchy on destination first.
          if (isFolder) {
            const missingParentName = await findMissingDestinationParentFolder(
              sourceItemPath,
              sourceLoanPath,
              destinationLoan.fileRef,
            );
            if (missingParentName) {
              missingFolderLoans.push(destinationLoan);
              lastFailureReason = `Parent folder is missing. Please create ${missingParentName} in the destination before saving the files.`;
              await logActivity({
                title: target.fileName,
                action: "Hyperlink",
                fromPath: sourceItemPath,
                toPath: normalizeSharePointPath(destinationLoan.fileRef),
                loanNumber: destinationLoan.fileName,
                result: "Failed",
              });
              continue;
            }
          }

          try {
            let itemLinkedInLoan = false;
            let sawMissingFolder = false;
            let sawDuplicate = false;
            let sawFailed = false;
            let nestedLinkedCount = 0;
            let nestedFailedCount = 0;

            for (const workItem of workItems) {
              const isNestedUnderSelectedFolder =
                isFolder &&
                !pathsEqual(workItem.fileRef || "", sourceItemPath);
              const result = await upsertHyperlinkMapping({
                target: workItem,
                destinationLoan,
                sourceLoanPath,
                mappingList,
                // After parent hierarchy is validated, nested content under the
                // selected folder may use a virtual selected-folder path.
                allowMissingDestinationFolder: isNestedUnderSelectedFolder,
                // Nested files inside the selected folder must still be written.
                ignorePhysicalFileConflict: isNestedUnderSelectedFolder,
              });

              if (result === "created") {
                createdCount += 1;
                itemLinkedInLoan = true;
                if (isNestedUnderSelectedFolder) nestedLinkedCount += 1;
              } else if (result === "restored") {
                restoredCount += 1;
                itemLinkedInLoan = true;
                if (isNestedUnderSelectedFolder) nestedLinkedCount += 1;
              } else if (result === "skipped") {
                itemLinkedInLoan = true;
              } else if (result === "duplicate") {
                if (isNestedUnderSelectedFolder) {
                  nestedFailedCount += 1;
                  lastFailureReason = `Nested item "${workItem.fileName}" was not saved (duplicate) in loan ${destinationLoan.fileName}.`;
                } else {
                  sawDuplicate = true;
                  lastFailureReason = `"${workItem.fileName}" already exists in loan ${destinationLoan.fileName}.`;
                }
              } else if (result === "missing-folder") {
                if (isNestedUnderSelectedFolder) {
                  nestedFailedCount += 1;
                  lastFailureReason = `Nested item "${workItem.fileName}" parent path missing in loan ${destinationLoan.fileName}.`;
                } else {
                  sawMissingFolder = true;
                  lastFailureReason = `Matching folder path was not found in loan ${destinationLoan.fileName}.`;
                }
              } else {
                if (isNestedUnderSelectedFolder) {
                  nestedFailedCount += 1;
                  lastFailureReason = `Could not write LoanFileMapping for nested "${workItem.fileName}".`;
                } else {
                  sawFailed = true;
                  lastFailureReason = `Could not write LoanFileMapping for "${workItem.fileName}".`;
                }
              }
            }

            if (isFolder && nestedItems.length && nestedLinkedCount === 0) {
              lastFailureReason =
                lastFailureReason ||
                `Folder "${target.fileName}" was linked, but nested files were not saved to LoanFileMapping.`;
            }
            if (nestedFailedCount > 0 && nestedLinkedCount === 0) {
              sawFailed = true;
            }

            // Refresh destination listings for ancestors + selected + nested paths.
            const destinationLoanPath = normalizeSharePointPath(
              destinationLoan.fileRef,
            );
            workItems.forEach((workItem) => {
              const workPath = normalizeSharePointPath(workItem.fileRef || "");
              if (
                !workPath ||
                !isFolderDescendantOrSelf(sourceLoanPath, workPath)
              ) {
                return;
              }
              const workRelativeParent = getParentFolderPath(workPath)
                .substring(sourceLoanPath.length)
                .replace(/^\/+|\/+$/g, "");
              const workDestParent = workRelativeParent
                ? `${destinationLoanPath}/${workRelativeParent}`
                : destinationLoanPath;
              const workDestItem = buildDestinationItemPath(
                workDestParent,
                workItem.fileName,
              );
              folderCacheRef.current.delete(workDestParent);
              folderCacheRef.current.delete(workDestItem);
            });
            folderCacheRef.current.delete(destinationLoanPath);

            if (itemLinkedInLoan || nestedLinkedCount > 0) {
              targetLinked = true;
            } else if (sawMissingFolder) {
              missingFolderLoans.push(destinationLoan);
            } else if (sawDuplicate) {
              duplicateLoans.push(destinationLoan);
            } else if (sawFailed) {
              failedLoans.push(destinationLoan);
            }
          } catch (error) {
            console.error(
              `Create hyperlink failed for loan ${destinationLoan.fileName}:`,
              error,
            );
            failedLoans.push(destinationLoan);
            await logActivity({
              title: target.fileName,
              action: "Hyperlink",
              fromPath: sourceItemPath,
              toPath: normalizeSharePointPath(destinationLoan.fileRef),
              loanNumber: destinationLoan.fileName,
              result: "Failed",
            });
          }
        }

        if (targetLinked) {
          linkedItemCount += 1;
        }
      }

      const updatedCount = createdCount + restoredCount;
      if (updatedCount) {
        toastFunc(
          "success",
          "Hyperlinks saved",
          targets.length === 1
            ? `${targets[0].fileName} was linked (${updatedCount} ${
                updatedCount === 1 ? "LoanFileMapping row" : "LoanFileMapping rows"
              }).`
            : `${linkedItemCount} of ${targets.length} items were linked (${updatedCount} LoanFileMapping rows).`,
        );
      } else if (
        linkedItemCount > 0 &&
        !duplicateLoans.length &&
        !missingFolderLoans.length &&
        !failedLoans.length
      ) {
        toastFunc(
          "success",
          "Hyperlinks saved",
          targets.length === 1
            ? `${targets[0].fileName} is ready on the selected loans.`
            : `${linkedItemCount} items are ready on the selected loans.`,
        );
      }

      if (duplicateLoans.length) {
        const uniqueDuplicates = Array.from(
          new Map(
            duplicateLoans.map((loan) => [String(loan.id || loan.fileRef), loan]),
          ).values(),
        );
        const duplicateLoanNumbers = uniqueDuplicates
          .map((loan) => loan.fileName)
          .join(", ");
        toastFunc(
          "error",
          "Item already exists",
          uniqueDuplicates.length === 1
            ? `An item with the same name already exists in loan ${uniqueDuplicates[0].fileName}.`
            : `An item with the same name already exists in loans: ${duplicateLoanNumbers}.`,
        );
      }

      if (missingFolderLoans.length) {
        const uniqueMissing = Array.from(
          new Map(
            missingFolderLoans.map((loan) => [
              String(loan.id || loan.fileRef),
              loan,
            ]),
          ).values(),
        );
        const missingLoanNumbers = uniqueMissing
          .map((loan) => loan.fileName)
          .join(", ");
        const isParentHierarchyError = /Parent folder is missing/i.test(
          lastFailureReason,
        );
        toastFunc(
          "error",
          isParentHierarchyError
            ? "Parent folder missing"
            : "Destination folder not found",
          isParentHierarchyError
            ? lastFailureReason
            : `The matching folder does not exist in ${
                uniqueMissing.length === 1 ? "loan" : "loans"
              }: ${missingLoanNumbers}.`,
        );
      }

      const uniqueFailed = Array.from(
        new Map(
          failedLoans.map((loan) => [String(loan.id || loan.fileRef), loan]),
        ).values(),
      );
      const uniqueMissing = Array.from(
        new Map(
          missingFolderLoans.map((loan) => [
            String(loan.id || loan.fileRef),
            loan,
          ]),
        ).values(),
      );
      const uniqueDuplicates = Array.from(
        new Map(
          duplicateLoans.map((loan) => [String(loan.id || loan.fileRef), loan]),
        ).values(),
      );

      if (uniqueFailed.length) {
        toastFunc(
          "error",
          "Some hyperlinks failed",
          lastFailureReason ||
            `${uniqueFailed.length} ${
              uniqueFailed.length === 1 ? "loan could" : "loans could"
            } not be updated. Check LoanFileMapping permissions/fields.`,
        );
      } else if (updatedCount > 0 || linkedItemCount > 0) {
        clearTableSelection();
      } else if (!uniqueMissing.length && !uniqueDuplicates.length) {
        toastFunc(
          "error",
          "Hyperlink not saved",
          lastFailureReason ||
            "No LoanFileMapping row was created. Please try again.",
        );
      }
    } catch (error) {
      console.error("Create hyperlink failed:", error);
      await logActivity({
        title: targets[0]?.fileName || "Hyperlink",
        action: "Hyperlink",
        fromPath: targets[0]?.fileRef || "",
        toPath: "",
        result: "Failed",
      });
      toastFunc(
        "error",
        "Hyperlink failed",
        error instanceof Error
          ? error.message
          : "The selected items could not be linked. Please try again.",
      );
    } finally {
      setHyperlinkLoading(false);
      setLoader(false);
    }
  };

  const findFolder = (nodes: TreeNode[], key: string): TreeNode | null => {
    const normalizedKey = normalizeSharePointPath(key);

    for (const node of nodes) {
      if (normalizeSharePointPath(String(node.key)) === normalizedKey) {
        return node;
      }

      if (node.children) {
        const result = findFolder(node.children, key);

        if (result) {
          return result;
        }
      }
    }

    return null;
  };

  const toFolderDestination = (folder: {
    Name: string;
    ServerRelativeUrl: string;
  }): IFolderDestination => ({
    Name: folder.Name,
    ServerRelativeUrl: normalizeSharePointPath(folder.ServerRelativeUrl),
  });

  // Load only immediate child folders for one parent (avoids list view threshold).
  const loadImmediateChildFolders = async (
    parentPath: string,
    target: ILoanRecord | ILoanRecord[] | null,
  ): Promise<IFolderDestination[]> => {
    const list = sp.web.lists.getByTitle(listNames.loan);
    const normalizedParent = normalizeSharePointPath(parentPath);
    const folderRows: any[] = [];
    let pagingToken: string | undefined;

    do {
      const response: any = await list.renderListDataAsStream({
        ViewXml: `
          <View Scope="DefaultValue">
            <Query>
              <Where>
                <Eq>
                  <FieldRef Name="FSObjType" />
                  <Value Type="Integer">1</Value>
                </Eq>
              </Where>
              <OrderBy>
                <FieldRef Name="FileLeafRef" Ascending="TRUE" />
              </OrderBy>
            </Query>
            <ViewFields>
              <FieldRef Name="FileRef" />
              <FieldRef Name="FileLeafRef" />
            </ViewFields>
            <RowLimit Paged="TRUE">500</RowLimit>
          </View>
        `,
        FolderServerRelativeUrl: normalizedParent,
        Paging: pagingToken,
      });

      folderRows.push(...(response.Row || []));
      pagingToken = response.NextHref
        ? response.NextHref.split("?")[1]
        : undefined;
    } while (pagingToken);

    const blockedFolderPaths = (Array.isArray(target) ? target : target ? [target] : [])
      .filter((item) => item.folderType === 1 && !!item.fileRef)
      .map((item) => normalizeSharePointPath(item.fileRef));

    return folderRows
      .map((row: any) =>
        toFolderDestination({
          Name: String(row.FileLeafRef || ""),
          ServerRelativeUrl: String(row.FileRef || ""),
        }),
      )
      .filter(
        (folder) =>
          !!folder.Name &&
          !!folder.ServerRelativeUrl &&
          folder.Name !== "Forms" &&
          !folder.Name.startsWith("_"),
      )
      .filter(
        (folder) =>
          !blockedFolderPaths.some((blockedPath) =>
            isFolderDescendantOrSelf(blockedPath, folder.ServerRelativeUrl),
          ),
      )
      .sort((left, right) =>
        left.Name.localeCompare(right.Name, undefined, {
          sensitivity: "base",
        }),
      );
  };

  const buildLazyFolderNode = (
    destination: IFolderDestination,
    canHaveChildren = true,
  ): TreeNode => ({
    key: destination.ServerRelativeUrl,
    label: destination.Name,
    data: destination,
    children: canHaveChildren ? [] : undefined,
    leaf: !canHaveChildren,
  });

  const updateFolderTreeNode = (
    nodes: TreeNode[],
    key: string,
    updater: (node: TreeNode) => TreeNode,
  ): TreeNode[] =>
    nodes.map((node) => {
      if (pathsEqual(String(node.key), key)) {
        return updater(node);
      }

      if (node.children?.length) {
        return {
          ...node,
          children: updateFolderTreeNode(node.children, key, updater),
        };
      }

      return node;
    });

  // Initial tree: library root + its immediate loan folders only.
  const loadDestinationFolderTree = async (
    libraryRoot: IFolderDestination,
    target: ILoanRecord | ILoanRecord[] | null,
  ): Promise<TreeNode[]> => {
    const rootPath = normalizeSharePointPath(libraryRoot.ServerRelativeUrl);
    const childFolders = await loadImmediateChildFolders(rootPath, target);
    const childNodes = childFolders.map((folder) =>
      buildLazyFolderNode(folder, true),
    );

    copyMoveLoadedPathsRef.current = new Set([rootPath.toLowerCase()]);

    return [
      {
        key: rootPath,
        label: libraryRoot.Name || listNames.loan,
        data: libraryRoot,
        children: childNodes,
        leaf: childNodes.length === 0,
      },
    ];
  };

  const ensureCopyMoveNodeChildren = async (
    folderPath: string,
  ): Promise<void> => {
    const normalizedPath = normalizeSharePointPath(folderPath);
    const pathKey = normalizedPath.toLowerCase();

    if (
      !normalizedPath ||
      copyMoveLoadedPathsRef.current.has(pathKey) ||
      copyMoveLoadingPathsRef.current.has(pathKey)
    ) {
      return;
    }

    copyMoveLoadingPathsRef.current.add(pathKey);

    try {
      const childFolders = await loadImmediateChildFolders(
        normalizedPath,
        copyMoveTargetsRef.current,
      );
      const childNodes = childFolders.map((folder) =>
        buildLazyFolderNode(folder, true),
      );

      copyMoveLoadedPathsRef.current.add(pathKey);

      setFolderTree((previousTree) =>
        updateFolderTreeNode(previousTree, normalizedPath, (node) => ({
          ...node,
          children: childNodes.length ? childNodes : undefined,
          leaf: childNodes.length === 0,
        })),
      );
    } catch (error) {
      console.error("ensureCopyMoveNodeChildren error:", error);
      toastFunc(
        "error",
        "Error",
        "Failed to load folders in this location. Try again.",
      );
    } finally {
      copyMoveLoadingPathsRef.current.delete(pathKey);
    }
  };

  const getDestinationFromKey = (
    tree: TreeNode[],
    key: string,
    libraryRoot: IFolderDestination,
  ): IFolderDestination | null => {
    const node = findFolder(tree, key);

    if (node?.data) {
      return node.data as IFolderDestination;
    }

    if (pathsEqual(key, libraryRoot.ServerRelativeUrl)) {
      return libraryRoot;
    }

    return null;
  };

  // Library root = level 0; loan number = level 1; loan subfolders = level 2+.
  const getCopyMoveFolderLevel = (folderPath: string): number => {
    const libraryRootPath = normalizeSharePointPath(
      copyMoveLibraryRootRef.current?.ServerRelativeUrl || "",
    );
    const normalizedFolderPath = normalizeSharePointPath(folderPath);

    if (
      !libraryRootPath ||
      !isPathUnderLibrary(libraryRootPath, normalizedFolderPath)
    ) {
      return -1;
    }

    return normalizedFolderPath
      .substring(libraryRootPath.length)
      .split("/")
      .filter(Boolean).length;
  };

  // Allow loan subfolders (Asset Management / Legal / Servicing = level 2+) as destinations.
  const isSelectableCopyMoveDestination = (folderPath: string): boolean =>
    getCopyMoveFolderLevel(folderPath) >= 2;

  const isInvalidMoveDestination = (
    target: ILoanRecord,
    destinationPath: string,
  ): string | null => {
    const sourcePath = normalizeSharePointPath(target.fileRef);
    const destination = normalizeSharePointPath(destinationPath);
    const parentPath = getParentFolderPath(sourcePath);
    const isFile = target.folderType !== 1;

    if (!isSelectableCopyMoveDestination(destination)) {
      return "Loan root folders cannot be selected. Choose a loan subfolder or deeper.";
    }

    if (destination === parentPath) {
      return "The source and destination locations are the same.";
    }

    if (
      !isFile &&
      isFolderDescendantOrSelf(sourcePath, destination)
    ) {
      return "You can't move a folder into itself or one of its subfolders.";
    }

    if (!isPathUnderLibrary(copyMoveLibraryRootRef.current?.ServerRelativeUrl || "", destination)) {
      return "Please select a destination inside this document library.";
    }

    return null;
  };

  const isInvalidCopyDestination = (
    target: ILoanRecord,
    destinationPath: string,
  ): string | null => {
    const sourcePath = normalizeSharePointPath(target.fileRef);
    const destination = normalizeSharePointPath(destinationPath);
    const isFile = target.folderType !== 1;
    const destinationItemPath = buildDestinationItemPath(
      destination,
      target.fileName,
    );

    if (!isSelectableCopyMoveDestination(destination)) {
      return "Loan root folders cannot be selected. Choose a loan subfolder or deeper.";
    }

    if (pathsEqual(sourcePath, destinationItemPath)) {
      return "The source and destination locations are the same.";
    }

    if (
      !isFile &&
      pathsEqual(sourcePath, destination)
    ) {
      return "You can't copy a folder into itself.";
    }

    if (!isFile && isFolderDescendantOrSelf(sourcePath, destination)) {
      return "You can't copy a folder into itself or one of its subfolders.";
    }

    if (!isPathUnderLibrary(copyMoveLibraryRootRef.current?.ServerRelativeUrl || "", destination)) {
      return "Please select a destination inside this document library.";
    }

    return null;
  };

  const copyMoveNodeTemplate = (
    node: TreeNode,
    options: { expanded: boolean },
  ): React.ReactElement => {
    const isLibraryRoot = pathsEqual(
      String(node.key),
      copyMoveLibraryRootRef.current?.ServerRelativeUrl || "",
    );
    const nodePath = normalizeSharePointPath(String(node.key));
    const isSelectable = isSelectableCopyMoveDestination(nodePath);
    const isExpandable = node.leaf === false;
    const isSelected =
      isSelectable &&
      !!selectedDestination &&
      pathsEqual(selectedDestination.ServerRelativeUrl, String(node.key));

    const expandNode = (): void => {
      if (!isExpandable) return;
      setCopyMoveExpandedKeys((previousKeys) => ({
        ...previousKeys,
        [nodePath]: true,
      }));
      void ensureCopyMoveNodeChildren(nodePath);
    };

    return (
      <span
        className={`${styles.copyMoveNode} ${isSelected ? styles.copyMoveNodeSelected : ""}`}
        data-disabled={isSelectable ? "false" : "true"}
        role="button"
        tabIndex={isSelectable || isExpandable ? 0 : -1}
        aria-disabled={!isSelectable}
        aria-label={
          isSelectable
            ? `Select ${String(node.label || "folder")} as destination`
            : `${isLibraryRoot ? "Library" : "Folder"} ${String(node.label || "")}`
        }
        onClick={(event) => {
          event.preventDefault();
          event.stopPropagation();
          expandNode();
          if (isSelectable) {
            onCopyMoveDestinationSelect(nodePath);
          }
        }}
        onKeyDown={(event) => {
          if (event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            event.stopPropagation();
            expandNode();
            if (isSelectable) {
              onCopyMoveDestinationSelect(nodePath);
            }
          }
        }}
      >
        <i
          className={`pi ${options.expanded ? "pi-folder-open" : "pi-folder"} ${styles.copyMoveFolderIcon}`}
        />
        <span className={styles.copyMoveNodeLabel} title={node.label}>
          {node.label}
        </span>
      </span>
    );
  };

  const openCopyMoveDialog = async (
    rowData: ILoanRecord | ILoanRecord[],
    operation: "copy" | "move",
  ): Promise<void> => {
    const targets = getBulkActionItems(
      Array.isArray(rowData) ? rowData : [rowData],
    );
    if (!targets.length) {
      toastFunc("warn", "Warning", "No valid files or folders selected");
      return;
    }

    copyMoveTargetsRef.current = targets;
    copyMoveOperationRef.current = operation;
    copyMoveLoadedPathsRef.current = new Set();
    copyMoveLoadingPathsRef.current = new Set();
    setCopyMoveOperation(operation);
    setCopyMoveTargets(targets);
    setSelectedDestination(null);
    setFolderTree([]);
    setCopyMoveExpandedKeys({});
    setShowCopyMoveDialog(true);
    setCopyMoveTreeLoading(true);

    try {
      const list = sp.web.lists.getByTitle(listNames.loan);
      const [listInfo, rootFolder] = await Promise.all([
        list.select("Title")(),
        list.rootFolder.select("Name", "ServerRelativeUrl")(),
      ]);
      const libraryRoot: IFolderDestination = {
        Name: String(listInfo.Title || listNames.loan),
        ServerRelativeUrl: normalizeSharePointPath(
          rootFolder.ServerRelativeUrl,
        ),
      };
      copyMoveLibraryRootRef.current = libraryRoot;

      const tree = await loadDestinationFolderTree(libraryRoot, targets);

      setFolderTree(tree);
      setCopyMoveExpandedKeys({
        [libraryRoot.ServerRelativeUrl]: true,
      });
    } catch (error) {
      console.error("openCopyMoveDialog error:", error);
      toastFunc("error", "Error", "Failed to load destination folders");
    } finally {
      setCopyMoveTreeLoading(false);
    }
  };

  const onCopyMoveDestinationSelect = (value: string): void => {
    const targets = copyMoveTargetsRef.current;
    const operation = copyMoveOperationRef.current;
    const libraryRootPath =
      copyMoveLibraryRootRef.current?.ServerRelativeUrl || "";

    if (pathsEqual(value, libraryRootPath)) {
      setSelectedDestination(null);
      return;
    }

    if (!isSelectableCopyMoveDestination(value)) {
      setSelectedDestination(null);
      return;
    }

    if (
      targets.some(
        (target) =>
          target.folderType === 1 && pathsEqual(value, target.fileRef),
      )
    ) {
      toastFunc(
        "warn",
        "Warning",
        "One of the selected items is the source folder. Please choose a different destination.",
      );
      return;
    }

    const destination = getDestinationFromKey(
      folderTree,
      value,
      copyMoveLibraryRootRef.current || {
        Name: listNames.loan,
        ServerRelativeUrl: "",
      },
    );

    if (!destination) {
      return;
    }

    for (const target of targets) {
      const validationMessage =
        operation === "move"
          ? isInvalidMoveDestination(target, destination.ServerRelativeUrl)
          : isInvalidCopyDestination(target, destination.ServerRelativeUrl);

      if (validationMessage) {
        toastFunc(
          "warn",
          "Warning",
          targets.length > 1
            ? `"${target.fileName}": ${validationMessage}`
            : validationMessage,
        );
        return;
      }
    }

    setSelectedDestination(destination);
  };

  const onCopyMoveNodeClick = (event: any): void => {
    const clickTarget = event.originalEvent?.target as HTMLElement | undefined;
    const key = normalizeSharePointPath(String(event.node.key));
    const isLibraryRoot = pathsEqual(
      key,
      copyMoveLibraryRootRef.current?.ServerRelativeUrl || "",
    );

    if (clickTarget?.closest("button")) {
      return;
    }

    const isExpandable = event.node.leaf === false;

    if (isExpandable) {
      setCopyMoveExpandedKeys((prev) => ({ ...prev, [key]: true }));
      void ensureCopyMoveNodeChildren(key);
    }

    if (!isLibraryRoot && isSelectableCopyMoveDestination(key)) {
      onCopyMoveDestinationSelect(key);
    }
  };

  const handleCopyMoveTreeToggle = (event: {
    value: Record<string, boolean>;
  }): void => {
    const nextKeys = event.value;
    setCopyMoveExpandedKeys(nextKeys);

    Object.keys(nextKeys).forEach((key) => {
      if (nextKeys[key]) {
        void ensureCopyMoveNodeChildren(key);
      }
    });
  };

  const closeCopyMoveDialog = (): void => {
    setShowCopyMoveDialog(false);
    setCopyMoveTargets([]);
    copyMoveTargetsRef.current = [];
    setSelectedDestination(null);
    setFolderTree([]);
    setCopyMoveExpandedKeys({});
    setCopyMoveTreeLoading(false);
    copyMoveLibraryRootRef.current = null;
    copyMoveLoadedPathsRef.current = new Set();
    copyMoveLoadingPathsRef.current = new Set();
  };

  const invalidateFolderCaches = (
    parentPath: string,
    destinationFolderPath: string,
    sourcePath: string,
    isFile: boolean,
  ): void => {
    const pathsToClear = [
      parentPath,
      destinationFolderPath,
      sourcePath,
      currentFolder,
    ]
      .filter(Boolean)
      .map((path) => normalizeSharePointPath(path));

    for (const cachedPath of Array.from(folderCacheRef.current.keys())) {
      const normalizedCachedPath = normalizeSharePointPath(cachedPath);

      for (const path of pathsToClear) {
        if (
          normalizedCachedPath === path ||
          normalizedCachedPath.startsWith(`${path}/`)
        ) {
          folderCacheRef.current.delete(cachedPath);
          break;
        }
      }
    }

    if (!isFile) {
      const normalizedSourcePath = normalizeSharePointPath(sourcePath);

      for (const cachedPath of Array.from(folderCacheRef.current.keys())) {
        const normalizedCachedPath = normalizeSharePointPath(cachedPath);

        if (
          normalizedCachedPath === normalizedSourcePath ||
          normalizedCachedPath.startsWith(`${normalizedSourcePath}/`)
        ) {
          folderCacheRef.current.delete(cachedPath);
        }
      }
    }

    pathsToClear.forEach((path) => invalidateLoanTreeCacheForPath(path));
  };

  const removeMovedItemFromView = (sourcePath: string): void => {
    const isMovedItem = (item: ILoanRecord): boolean =>
      pathsEqual(item.fileRef, sourcePath);

    setDisplayItems((prev) => prev.filter((item) => !isMovedItem(item)));

    if (!currentFolder) {
      setMainFolders((prev) => {
        const updated = prev.filter((item) => !isMovedItem(item));
        dispatch(setLoanDetails(updated));
        return updated;
      });
      return;
    }

    const cached = folderCacheRef.current.get(currentFolder);
    if (cached) {
      folderCacheRef.current.set(
        currentFolder,
        cached.filter((item) => !isMovedItem(item)),
      );
    }
  };

  const refreshViewsAfterCopyMove = async (
    parentPath: string,
    destinationFolderPath: string,
    sourcePath: string,
    operation: "copy" | "move",
  ): Promise<void> => {
    if (!currentFolder) {
      await getLoanData(drpdown.sponsor, false);
    } else {
      folderCacheRef.current.delete(currentFolder);
      invalidateLoanTreeCacheForPath(currentFolder);

      const items = await fetchFolderContents(currentFolder);
      folderCacheRef.current.set(currentFolder, items);
      await refreshCurrentView();
    }

    if (operation === "move") {
      removeMovedItemFromView(sourcePath);
    }
  };

  const executeCopyMove = async (): Promise<void> => {
    const targets = getBulkActionItems(
      copyMoveTargets.length ? copyMoveTargets : copyMoveTargetsRef.current,
    );
    if (!selectedDestination || !targets.length) {
      toastFunc("warn", "Warning", "Please select a destination folder");
      return;
    }

    const destinationFolderPath = normalizeSharePointPath(
      selectedDestination.ServerRelativeUrl,
    );

    for (const target of targets) {
      const validationMessage =
        copyMoveOperation === "move"
          ? isInvalidMoveDestination(target, destinationFolderPath)
          : isInvalidCopyDestination(target, destinationFolderPath);
      if (validationMessage) {
        toastFunc(
          "warn",
          "Warning",
          targets.length > 1
            ? `"${target.fileName}": ${validationMessage}`
            : validationMessage,
        );
        return;
      }
    }

    const operation = copyMoveOperation;

    try {
      closeCopyMoveDialog();
      setLoader(true);
      let successCount = 0;
      const failedNames: string[] = [];

      for (const target of targets) {
        const sourcePath = target.fileRef;
        const fileName = target.fileName;
        const isFile = target.folderType !== 1;
        const parentPath = getParentFolderPath(sourcePath);
        const destinationItemPath = buildDestinationItemPath(
          destinationFolderPath,
          fileName,
        );

        try {
          if (operation === "copy") {
            if (isFile) {
              await sp.web
                .getFileByServerRelativePath(sourcePath)
                .copyByPath(destinationItemPath, true);
            } else {
              await sp.web
                .getFolderByServerRelativePath(sourcePath)
                .copyByPath(destinationItemPath);
            }
          } else if (isFile) {
            await sp.web
              .getFileByServerRelativePath(sourcePath)
              .moveByPath(destinationItemPath, true);
          } else {
            await sp.web
              .getFolderByServerRelativePath(sourcePath)
              .moveByPath(destinationItemPath);
          }

          invalidateFolderCaches(
            parentPath,
            destinationFolderPath,
            sourcePath,
            isFile,
          );

          await logActivity({
            title: fileName,
            action: operation === "copy" ? "Copy To" : "Move To",
            fromPath: sourcePath,
            toPath: destinationItemPath,
            result: "Success",
          });
          successCount += 1;
        } catch (error: any) {
          console.error("executeCopyMove item error:", error);
          failedNames.push(fileName || "item");
          await logActivity({
            title: fileName,
            action: operation === "copy" ? "Copy To" : "Move To",
            fromPath: sourcePath,
            toPath: destinationItemPath,
            result: "Failed",
          });
        }
      }

      if (successCount) {
        await refreshViewsAfterCopyMove(
          getParentFolderPath(targets[0].fileRef),
          destinationFolderPath,
          targets[0].fileRef,
          operation,
        );
        if (operation === "move") {
          targets.forEach((target) => removeMovedItemFromView(target.fileRef));
        }
        clearTableSelection();
      }

      if (failedNames.length && successCount) {
        toastFunc(
          "error",
          `${operation === "copy" ? "Copy" : "Move"} partially completed`,
          `${successCount} succeeded. Failed: ${failedNames.join(", ")}`,
        );
      } else if (failedNames.length) {
        toastFunc(
          "error",
          "Error",
          failedNames.length === 1
            ? `Failed to ${operation} "${failedNames[0]}"`
            : `Failed to ${operation} ${failedNames.length} items`,
        );
      } else {
        toastFunc(
          "success",
          "Success",
          successCount === 1
            ? `${targets[0].folderType === 1 ? "Folder" : "File"} ${
                operation === "copy" ? "copied" : "moved"
              } successfully`
            : `${successCount} items ${
                operation === "copy" ? "copied" : "moved"
              } successfully`,
        );
      }
    } catch (error: any) {
      console.error("executeCopyMove error:", error);
      toastFunc(
        "error",
        "Error",
        `Failed to ${operation === "copy" ? "copy" : "move"}`,
      );
    } finally {
      setLoader(false);
    }
  };

  // Load initial sponsor and loan data on component mount.
  useEffect(() => {
    setLoader(true);
    getSponsorData().catch((error) => console.error(error));
  }, []);

  // Column widths for the loan table (must sum to ~100% for visible columns).
  const isRootDashboard = !currentFolder;
  const isTaxonomyFolder =
    !!currentFolder &&
    (currentFolder.includes("Asset Management") ||
      currentFolder.includes("CSP Legal") ||
      currentFolder.includes("Servicing"));

  // Root dashboard: Name | Sponsor | Created By | Created On | Modified On | Action
  // (metadata columns only show inside taxonomy folders)
  // When Action is hidden (multi-select), redistribute that width across remaining columns.
  const colWidth = isRootDashboard
    ? hideActionColumn
      ? {
          name: "30%",
          sponsor: "22%",
          createdBy: "22%",
          createdOn: "13%",
          modifiedOn: "13%",
          action: "0%",
        }
      : {
          name: "26%",
          sponsor: "20%",
          createdBy: "20%",
          createdOn: "12%",
          modifiedOn: "12%",
          action: "56px",
        }
    : isTaxonomyFolder
      ? hideActionColumn
        ? {
            name: "26%",
            sponsor: "16%",
            meta: "22%",
            createdBy: "16%",
            createdOn: "10%",
            modifiedOn: "10%",
            action: "0%",
          }
        : {
            name: "22%",
            sponsor: "14%",
            meta: "18%",
            createdBy: "14%",
            createdOn: "11%",
            modifiedOn: "11%",
            action: "56px",
          }
      : hideActionColumn
        ? {
            name: "34%",
            sponsor: "20%",
            createdBy: "22%",
            createdOn: "12%",
            modifiedOn: "12%",
            action: "0%",
          }
        : {
            name: "28%",
            sponsor: "18%",
            createdBy: "20%",
            createdOn: "12%",
            modifiedOn: "12%",
            action: "56px",
          };

  const columnSize = (width: string) => {
    const isFixedPx = width.endsWith("px");
    return {
      style: {
        width,
        ...(isFixedPx
          ? { minWidth: width, maxWidth: width }
          : { minWidth: 0 }),
      },
      headerStyle: {
        width,
        ...(isFixedPx
          ? { minWidth: width, maxWidth: width }
          : { minWidth: 0 }),
      },
    };
  };
  const breadcrumbSegments = getBreadcrumbSegments();
  const hiddenBreadcrumbFolderNames = breadcrumbSegments
    .slice(1, -2)
    .map((segment) => segment.label)
    .join(" > ");
  const displayedBreadcrumbSegments =
    breadcrumbSegments.length > 3
      ? [
          breadcrumbSegments[0],
          { label: "…", path: "__breadcrumb_ellipsis__" },
          ...breadcrumbSegments.slice(-2),
        ]
      : breadcrumbSegments;
  const currentBreadcrumbPath =
    breadcrumbSegments[breadcrumbSegments.length - 1]?.path || "";
  const isInsideLoanFolder = !!getActiveLoanRoot(currentFolder);
  const selectedLoanLabel = getSelectedLoanLabel();
  const isSearchActive = !!filter.search.trim();

  return (
    <>
      {loader ? (
        <Loader />
      ) : (
        <div className={styles.container}>
          {/* ── Toolbar: breadcrumb, search, sponsor filter, refresh, new ── */}
          <div className={styles.toolbar}>
            <div className={styles.toolbarTitle}>
              <span
                className={styles.breadcrumbRoot}
                onClick={goToRoot}
                title="CSP Loan Files"
              >
                CSP Loan Files
              </span>
              {displayedBreadcrumbSegments.map((segment) => {
                const isEllipsis =
                  segment.path === "__breadcrumb_ellipsis__";
                const isCurrent = segment.path === currentBreadcrumbPath;

                return (
                <React.Fragment key={segment.path}>
                  <span className={styles.breadcrumbSeparator}>&gt;&gt;</span>
                  <span
                    className={
                      isEllipsis
                        ? styles.breadcrumbCurrent
                        : isCurrent
                        ? styles.breadcrumbCurrent
                        : styles.breadcrumbLink
                    }
                    style={isEllipsis ? { flexShrink: 0, color: "#64748b" } : undefined}
                    title={
                      isEllipsis
                        ? hiddenBreadcrumbFolderNames
                        : segment.label
                    }
                    onClick={() => {
                      if (!isCurrent && !isEllipsis) {
                        goToFolder(segment.path);
                      }
                    }}
                  >
                    {segment.label}
                  </span>
                </React.Fragment>
                );
              })}
            </div>

            <div
              className={`${styles.toolbarSearchWrap} ${
                isInsideLoanFolder ? styles.toolbarSearchLoan : ""
              }`}
            >
              <div
                className={`${styles.toolbarSearch} ${
                  isInsideLoanFolder ? styles.toolbarSearchScoped : ""
                }`}
              >
                <span className={styles.searchLeading} aria-hidden="true">
                  <i className={`pi pi-search ${styles.searchIcon}`} />
                  {isInsideLoanFolder && selectedLoanLabel && (
                    <>
                      <span
                        className={styles.searchScopeChip}
                        title={`Searching loan ${selectedLoanLabel}`}
                      >
                        <i className="pi pi-folder-open" />
                        {selectedLoanLabel}
                      </span>
                      <span className={styles.searchScopeDivider} />
                    </>
                  )}
                </span>
                <InputText
                  placeholder={
                    isInsideLoanFolder
                      ? "Search folders & files..."
                      : "Search loan folders..."
                  }
                  className={styles.searchInput}
                  value={filter.search}
                  onChange={(e) => onSearchInputChange(e.target.value)}
                  aria-label={
                    isInsideLoanFolder
                      ? `Search folders and files in loan ${selectedLoanLabel}`
                      : "Search loan folders"
                  }
                />
                <div className={styles.searchTrailing}>
                  {loanTreeSearchLoading && (
                    <i
                      className={`pi pi-spin pi-spinner ${styles.searchSpinner}`}
                      aria-hidden="true"
                    />
                  )}
                  {isSearchActive && !loanTreeSearchLoading && (
                    <span className={styles.searchResultCount} aria-live="polite">
                      {displayItems.length}
                    </span>
                  )}
                  {filter.search && (
                    <button
                      type="button"
                      className={styles.searchClearBtn}
                      onClick={() => onSearchInputChange("")}
                      aria-label="Clear search"
                    >
                      <i className="pi pi-times" />
                    </button>
                  )}
                </div>
              </div>
            </div>
            <Dropdown
              options={drpdown.sponsor}
              optionLabel="name"
              placeholder="Filter by sponsor..."
              className={styles.statusDropdown}
              value={filter.sponsor}
              onChange={(e) => onSponsorChange(e.value)}
              filter
              showClear
              panelStyle={{ width: "230px" }}
            />

            <Button
              icon="pi pi-refresh"
              className={styles.refreshBtn}
              onClick={onReset}
              title="Refresh"
              aria-label="Refresh"
            />
            {canShowRequestFolder && (
              <Button
                className={styles.newBtn}
                onClick={(e) => {
                  e.stopPropagation();
                  openRequestFolderDialog();
                }}
              >
                <span className={styles.newBtnLabel}>
                  <i className="pi pi-folder-plus" /> Request
                </span>
              </Button>
            )}
            {canShowNewButton && (
              <>
                <Button
                  className={styles.newBtn}
                  onClick={(e) => {
                    e.stopPropagation();
                    menu.current?.toggle(e);
                  }}
                  aria-controls="new-menu"
                  aria-haspopup
                >
                  <span className={styles.newBtnLabel}>
                    <i className="pi pi-plus" /> New
                  </span>
                  <span className={styles.newBtnDivider} />
                  <i className={`pi pi-angle-down ${styles.newBtnCaret}`} />
                </Button>

                <Menu
                  model={newMenuItems}
                  popup
                  ref={menu}
                  id="new-menu"
                  className={styles.newMenu}
                />
              </>
            )}
          </div>

          {canShowMultiSelect && selectedItems.length > 0 && (
            <div className={styles.bulkActionBar} data-has-selection="true">
              <div className={styles.bulkActionInfo}>
                <i
                  className={`pi pi-check-square ${styles.bulkActionIcon}`}
                  aria-hidden
                />
                <span className={styles.bulkActionCount}>
                  {selectedItems.length}{" "}
                  {selectedItems.length === 1 ? "item" : "items"} selected
                </span>
                <button
                  type="button"
                  className={styles.bulkActionClear}
                  onClick={clearTableSelection}
                  title="Clear selection"
                >
                  Clear
                </button>
              </div>
              <div className={styles.bulkActionButtons}>
                <Button
                  label="Download"
                  icon="pi pi-download"
                  className={styles.bulkActionBtn}
                  title="Download selected items"
                  onClick={() => void downloadItems(selectedItems)}
                />
                <Button
                  label="Move To"
                  icon="pi pi-arrow-right-arrow-left"
                  className={styles.bulkActionBtn}
                  title="Move selected items"
                  onClick={() =>
                    void openCopyMoveDialog(selectedItems, "move")
                  }
                />
                <Button
                  label="Copy To"
                  icon="pi pi-copy"
                  className={styles.bulkActionBtn}
                  title="Copy selected items"
                  onClick={() =>
                    void openCopyMoveDialog(selectedItems, "copy")
                  }
                />
                <Button
                  label="Hyperlink"
                  icon="pi pi-link"
                  className={styles.bulkActionBtn}
                  title="Hyperlink selected files or folders"
                  onClick={() => void openHyperlinkDialog(selectedItems)}
                />
                <Button
                  label="Delete"
                  icon="pi pi-trash"
                  className={`${styles.bulkActionBtn} ${styles.bulkActionDelete}`}
                  title="Delete selected items"
                  onClick={() => {
                    const targets = getBulkActionItems(selectedItems);
                    if (!targets.length) {
                      toastFunc(
                        "warn",
                        "Warning",
                        "No valid files or folders selected",
                      );
                      return;
                    }
                    setDeleteTargets(targets);
                    setshowDeleteDialog(true);
                  }}
                />
              </div>
            </div>
          )}

          {/* ── DataTable — always reflects the CURRENT folder level only ── */}
          <div className={styles.tableContainer}>
              <DataTable
                value={tableRows}
                paginator
                first={tableFirst}
                rows={tableRowsPerPage}
                rowsPerPageOptions={[10, 25, 50, 100]}
                onPage={(event) => {
                  setTableFirst(event.first);
                  setTableRowsPerPage(event.rows);
                  // Selection applies to one page at a time.
                  clearTableSelection();
                }}
                emptyMessage={
                  currentFolder
                    ? "This folder is empty."
                    : "No loan folders found."
                }
                tableStyle={{ width: "100%", tableLayout: "fixed" }}
                paginatorTemplate="CurrentPageReport RowsPerPageDropdown FirstPageLink PrevPageLink PageLinks NextPageLink LastPageLink"
                currentPageReportTemplate="Showing {first} to {last} of {totalRecords} records"
                className={`${styles.table}${
                  hideActionColumn ? ` ${styles.tableActionHidden}` : ""
                }`}
                dataKey="selectionKey"
                rowClassName={(row: ILoanRecord) =>
                  [
                    row.isHyperlink ? styles.hyperlinkRow : "",
                    isHighlightedOriginalFile(row) ? styles.originalFileRow : "",
                    isRowSelected(row) ? "loan-row-selected" : "",
                  ]
                    .filter(Boolean)
                    .join(" ")
                }
                {...(tableSelectionProps as object)}
              >
              {canShowMultiSelect && (
                <Column
                  selectionMode="multiple"
                  headerStyle={{
                    width: "3.2rem",
                    textAlign: "center",
                    verticalAlign: "middle",
                  }}
                  bodyStyle={{
                    width: "3.2rem",
                    textAlign: "center",
                    verticalAlign: "middle",
                  }}
                />
              )}
              <Column
                field="fileName"
                header={!currentFolder ? "Loan":"Subfolder"}
                body={nameBodyTemplate}
                sortable
                {...columnSize(colWidth.name)}
              />
              <Column
                field="sponsor.sponsorTitle"
                header="Sponsor"
                sortable
                {...columnSize(colWidth.sponsor)}
                body={(row: ILoanRecord) => (
                  <span
                    className={styles.truncateCell}
                    title={row.sponsor?.sponsorTitle || ""}
                  >
                    {row.sponsor?.sponsorTitle || "—"}
                  </span>
                )}
              />
              {currentFolder.includes("Asset Management") && (
                <Column
                  field="assetmanagement"
                  header="Asset Mgmt"
                  sortable
                  {...columnSize(colWidth.meta || "14%")}
                  body={(row) => metadataPillCell(row.assetmanagement)}
                />
              )}
              {currentFolder.includes("CSP Legal") && (
                <Column
                  field="legal"
                  header="Legal"
                  sortable
                  {...columnSize(colWidth.meta || "14%")}
                  body={(row) => metadataPillCell(row.legal)}
                />
              )}
              {currentFolder.includes("Servicing") && (
                <Column
                  field="servicing"
                  header="Servicing"
                  sortable
                  {...columnSize(colWidth.meta || "14%")}
                  body={(row) => metadataPillCell(row.servicing)}
                />
              )}
              <Column
                field="createdby"
                header="Created By"
                body={createdByBodyTemplate}
                sortable
                {...columnSize(colWidth.createdBy)}
              />
              <Column
                field="createddate"
                header="Created On"
                body={createdOnBodyTemplate}
                sortable
                {...columnSize(colWidth.createdOn)}
              />
              <Column
                field="modifieddate"
                header="Modified On"
                body={modifiedOnBodyTemplate}
                sortable
                {...columnSize(colWidth.modifiedOn)}
              />
              {!hideActionColumn && (
                <Column
                  header="Action"
                  {...columnSize(colWidth.action)}
                  align="center"
                  alignHeader="center"
                  headerClassName={styles.actionColumn}
                  bodyClassName={styles.actionColumn}
                  body={actionTemplate}
                />
              )}
            </DataTable>
          </div>
          {/* Rename Dialog */}
          {renderLoanPortalModal(
            showRename,
            () => setShowRename(false),
            <>
              <div className={styles.renameDialogHeader}>
                <h3 className={styles.renameDialogTitle}>Rename</h3>
              </div>

              <div className={styles.renameDialogBody}>
                <label className={styles.renameFieldLabel}>
                  {selectedFolder?.folderType === 1
                    ? "Folder name"
                    : "File name"}
                </label>
                <div className={styles.renameInputRow}>
                  <InputText
                    className={`singlelineText ${styles.renameInput}`}
                    placeholder={
                      selectedFolder?.folderType === 1
                        ? "Enter folder name"
                        : "Enter file name"
                    }
                    value={folderName}
                    onChange={(e) => setFolderName(e.target.value)}
                  />
                  {selectedFolder?.folderType !== 1 && (
                    <span className={styles.renameFileExtension}>
                      {`.${selectedFolder?.fileName?.split(".").pop()}`}
                    </span>
                  )}
                </div>
              </div>

              <div className={styles.renameDialogFooter}>
                <Button
                  className="cancelBtn"
                  icon="pi pi-times"
                  label="Cancel"
                  onClick={() => setShowRename(false)}
                />
                <Button
                  className="submitBtn"
                  label="Update"
                  icon="pi pi-check"
                  disabled={!folderName.trim()}
                  onClick={() =>
                    selectedFolder &&
                    renameFolder(selectedFolder.fileRef, folderName)
                  }
                />
              </div>
            </>,
            styles.loanModalRename,
          )}
          {/* Edit Tags Dialog */}
          {renderLoanPortalModal(
            showEditTagDialog,
            closeEditTagDialog,
            <>
              <div className={styles.renameDialogHeader}>
                <h3 className={styles.renameDialogTitle}>Edit Tags</h3>
                {editTagTarget?.fileName && (
                  <p className={styles.editTagSubtitle}>
                    {editTagTarget.fileName}
                  </p>
                )}
              </div>

              <div className={styles.renameDialogBody}>
                {editTagLoading ? (
                  <div className={styles.editTagLoading}>Loading tags…</div>
                ) : editTagCategory ? (
                  <div className={styles.editTagField}>
                    <label className={styles.uploadFieldLabel}>
                      {editTagCategory} tag
                    </label>
                    <TaxonomyTagPicker
                      key={`edit-tag-${editTagCategory}-${
                        editTagTarget?.id ?? "none"
                      }`}
                      category={editTagCategory}
                      tree={editTagTrees[editTagCategory] || []}
                      value={editTagTermIds[editTagCategory] || []}
                      placeholder={`Select ${editTagCategory} tags`}
                      disabled={editTagSaving}
                      onChange={(termIds) =>
                        setEditTagTermIds((prev) => ({
                          ...prev,
                          [editTagCategory]: termIds,
                        }))
                      }
                    />
                  </div>
                ) : null}
              </div>

              <div className={styles.renameDialogFooter}>
                <Button
                  className="cancelBtn"
                  icon="pi pi-times"
                  label="Cancel"
                  disabled={editTagSaving}
                  onClick={() => closeEditTagDialog()}
                />
                <Button
                  className="submitBtn"
                  label={editTagSaving ? "Updating…" : "Update"}
                  icon={
                    editTagSaving ? "pi pi-spin pi-spinner" : "pi pi-check"
                  }
                  disabled={editTagLoading || editTagSaving}
                  onClick={() => void saveEditTags()}
                />
              </div>
            </>,
            undefined,
            { allowMaskClose: !editTagSaving },
          )}
          {/* Request Tag Dialog */}
          {renderLoanPortalModal(
            showRequestTagDialog,
            closeRequestTagDialog,
            <>
              <div className={styles.renameDialogHeader}>
                <h3 className={styles.renameDialogTitle}>Request Tag</h3>
              </div>

              <div className={styles.renameDialogBody}>
                <label
                  className={styles.renameFieldLabel}
                  htmlFor="request-tag-type"
                >
                  Tag Type
                </label>
                <Dropdown
                  inputId="request-tag-type"
                  className={styles.renameInput}
                  value={requestTagType}
                  options={TAG_REQUEST_TYPE_OPTIONS.filter(
                    (option) => option.value === requestTagType,
                  )}
                  onChange={(e) => setRequestTagType(e.value)}
                  placeholder="Select tag type"
                  disabled
                  appendTo={
                    typeof document !== "undefined" ? document.body : undefined
                  }
                  style={{ width: "100%" }}
                />

                <label
                  className={styles.renameFieldLabel}
                  htmlFor="request-tag-name"
                  style={{ marginTop: 14, display: "block" }}
                >
                  New Tag
                </label>
                <InputText
                  id="request-tag-name"
                  className={styles.renameInput}
                  value={requestTagName}
                  onChange={(e) => setRequestTagName(e.target.value)}
                  placeholder="Enter new tag name"
                  disabled={requestTagSaving}
                  autoFocus
                  style={{ width: "100%" }}
                />
              </div>

              <div className={styles.renameDialogFooter}>
                <Button
                  className="cancelBtn"
                  icon="pi pi-times"
                  label="Cancel"
                  disabled={requestTagSaving}
                  onClick={() => closeRequestTagDialog()}
                />
                <Button
                  className="submitBtn"
                  label={requestTagSaving ? "Saving…" : "Save"}
                  icon={
                    requestTagSaving ? "pi pi-spin pi-spinner" : "pi pi-check"
                  }
                  disabled={requestTagSaving}
                  onClick={() => void submitRequestTag()}
                />
              </div>
            </>,
            styles.loanModalRename,
            { allowMaskClose: !requestTagSaving },
          )}
          {/* ── Share dialog (embedded SharePoint UI) ── */}
          {renderLoanPortalModal(
            showShareDialog,
            closeShareDialog,
            <>
              {shareDialogUrl && (
                <iframe
                  ref={shareIframeRef}
                  title={`Share ${shareItemName}`}
                  src={shareDialogUrl}
                  className={styles.shareDialogFrame}
                  style={{
                    width: SHARE_DIALOG_WIDTH,
                    height: SHARE_DIALOG_HEIGHT,
                  }}
                  onLoad={() =>
                    scheduleShareDialogBranding(shareIframeRef.current)
                  }
                />
              )}
            </>,
            styles.loanModalShare,
          )}
          {/* copy link dialog */}
          {renderLoanPortalModal(
            showLinkDialog,
            () => setShowLinkDialog(false),
            <div className={styles.linkCopiedContent}>
              <div className={styles.linkCopiedIcon}>
                <i className="pi pi-check" />
              </div>

              <div className={styles.linkCopiedText}>
                <h3 className={styles.linkCopiedTitle}>Link copied</h3>
                <p className={styles.linkCopiedSubtitle}>
                  The sharing link is now on your clipboard.
                </p>
              </div>

              <button
                type="button"
                className={styles.linkCopiedClose}
                aria-label="Close"
                onClick={() => setShowLinkDialog(false)}
              >
                <i className="pi pi-times" />
              </button>
            </div>,
            styles.loanModalRename,
          )}
          {/* ── Version History Dialog ───────────────────────────── */}
          {renderLoanPortalModal(
            showVersionHistory,
            () => {
              if (versionHistoryLoading || versionActionLoading) return;
              if (versionActionDialog.visible) {
                closeVersionActionDialog();
                return;
              }
              if (versionDetails) {
                setVersionDetails(null);
                return;
              }
              closeVersionHistoryDialog();
            },
            <div
              className={
                versionActionDialog.visible
                  ? `${styles.versionDialog} ${styles.deleteDialog}`
                  : `${styles.versionDialog} ${styles.versionDetailsDialog}`
              }
            >
            {versionActionDialog.visible ? (
              <div className={styles.deleteDialogInner}>
                <div
                  className={
                    versionActionDialog.action === "restore"
                      ? styles.versionRestoreDialogIcon
                      : styles.deleteDialogIcon
                  }
                >
                  <i
                    className={
                      versionActionDialog.action === "restore"
                        ? "pi pi-replay"
                        : "pi pi-trash"
                    }
                  />
                </div>

                <h3 className={styles.deleteDialogTitle}>
                  {versionActionDialog.action === "restore"
                    ? "Restore Version"
                    : "Delete Version"}
                </h3>

                <p className={styles.deleteDialogMessage}>
                  {versionActionDialog.action === "restore"
                    ? "Are you sure you want to restore this version?"
                    : "Are you sure you want to delete this version?"}
                </p>

                <div className={styles.deleteDialogFileName}>
                  Version {versionActionDialog.version?.versionLabel || "—"}
                </div>

                <p className={styles.deleteDialogHint}>
                  {versionActionDialog.action === "restore"
                    ? "This will create a new current version from the selected file version."
                    : "This version will be permanently removed from history."}
                </p>

                <div className={styles.deleteDialogFooter}>
                  <Button
                    className="cancelBtn"
                    label="Cancel"
                    icon="pi pi-times"
                    iconPos="left"
                    disabled={versionActionLoading}
                    onClick={closeVersionActionDialog}
                  />
                  <Button
                    label={
                      versionActionLoading
                        ? versionActionDialog.action === "restore"
                          ? "Restoring…"
                          : "Deleting…"
                        : versionActionDialog.action === "restore"
                          ? "Restore"
                          : "Delete"
                    }
                    icon={
                      versionActionLoading
                        ? "pi pi-spin pi-spinner"
                        : versionActionDialog.action === "restore"
                          ? "pi pi-replay"
                          : "pi pi-trash"
                    }
                    iconPos="left"
                    className={
                      versionActionDialog.action === "restore"
                        ? styles.versionRestoreConfirm
                        : styles.deleteDialogConfirm
                    }
                    disabled={versionActionLoading}
                    onClick={() => void confirmVersionAction()}
                  />
                </div>
              </div>
            ) : versionDetails ? (
              <>
                <div className={styles.versionDetailsHeader}>
                  <div className={styles.versionDetailsHeaderContent}>
                    <span className={styles.versionDetailsHeaderIcon}>
                      <i className="pi pi-history" />
                    </span>
                    <div>
                      <h3 className={styles.versionDialogTitle}>
                      Version Details
                      </h3>
                      <p className={styles.versionDialogSubtitle}>
                        Review metadata and activity for this saved version
                      </p>
                    </div>
                  </div>
                  <button
                    type="button"
                    className={styles.versionDetailsClose}
                    aria-label="Back to version history"
                    onClick={() => setVersionDetails(null)}
                  >
                    <i className="pi pi-arrow-left" />
                  </button>
                </div>

                <div className={styles.versionDetailsBody}>
                  <div className={styles.versionDetailsSummary}>
                    <span className={styles.versionDetailsFileIcon}>
                      <i className="pi pi-file" />
                    </span>
                    <div className={styles.versionDetailsFileSummary}>
                      <button
                        type="button"
                        className={styles.versionDetailsFileName}
                        title={
                          versionDetails.name ||
                          versionHistoryTarget?.fileName ||
                          ""
                        }
                        onClick={() =>
                          openFileVersionContent(versionDetails)
                        }
                      >
                        {versionDetails.name ||
                          versionHistoryTarget?.fileName ||
                          "Unnamed document"}
                        <i className="pi pi-external-link" />
                      </button>
                      <div className={styles.versionDetailsBadges}>
                        <span className={styles.versionDetailsVersionBadge}>
                          Version {versionDetails.versionLabel || "—"}
                        </span>
                        {versionDetails.isCurrent && (
                          <span className={styles.versionCurrentBadge}>
                            Current
                          </span>
                        )}
                        {versionDetails.size &&
                          versionDetails.size !== "-" && (
                            <span className={styles.versionDetailsSize}>
                              {versionDetails.size}
                            </span>
                          )}
                      </div>
                    </div>
                  </div>

                  <div className={styles.versionDetailsPanel}>
                    <div className={styles.versionDetailsPanelTitle}>
                      <i className="pi pi-info-circle" />
                      <span>File information</span>
                    </div>
                    <div className={styles.versionDetailsGrid}>
                      <div className={styles.versionDetailsField}>
                        <span className={styles.versionMetaLabel}>Sponsor</span>
                        {versionCellTemplate(versionDetails.sponsor)}
                      </div>
                      <div className={styles.versionDetailsField}>
                        <span className={styles.versionMetaLabel}>Size</span>
                        {versionCellTemplate(versionDetails.size)}
                      </div>
                    </div>
                  </div>

                  <div className={styles.versionDetailsPanel}>
                    <div className={styles.versionDetailsPanelTitle}>
                      <i className="pi pi-clock" />
                      <span>Timeline</span>
                    </div>
                    <div className={styles.versionDetailsGrid}>
                      <div className={styles.versionDetailsField}>
                        <span className={styles.versionMetaLabel}>Created</span>
                        {versionCellTemplate(versionDetails.createddate)}
                      </div>
                      <div className={styles.versionDetailsField}>
                        <span className={styles.versionMetaLabel}>
                          Created by
                        </span>
                        {versionCellTemplate(versionDetails.createdBy)}
                      </div>
                      <div className={styles.versionDetailsField}>
                        <span className={styles.versionMetaLabel}>Modified</span>
                        {versionCellTemplate(versionDetails.modified)}
                      </div>
                      <div className={styles.versionDetailsField}>
                        <span className={styles.versionMetaLabel}>
                          Modified by
                        </span>
                        {versionCellTemplate(versionDetails.modifiedBy)}
                      </div>
                    </div>
                  </div>

                  {getVersionTagValues(versionDetails).length > 0 && (
                    <div className={styles.versionDetailsPanel}>
                      <div className={styles.versionDetailsPanelTitle}>
                        <i className="pi pi-tags" />
                        <span>Managed metadata</span>
                      </div>
                      <div className={styles.metadataTagPills}>
                        {getVersionTagValues(versionDetails).map((tag) => (
                          <span
                            key={`${versionDetails.versionLabel}-${tag}`}
                            className={styles.metadataTagPill}
                          >
                            {tag}
                          </span>
                        ))}
                      </div>
                    </div>
                  )}

                  {versionDetails.comments &&
                    versionDetails.comments !== "-" && (
                      <div className={styles.versionDetailsPanel}>
                        <div className={styles.versionDetailsPanelTitle}>
                          <i className="pi pi-comment" />
                          <span>Comments</span>
                        </div>
                        <p className={styles.versionDetailsComment}>
                          {versionDetails.comments}
                        </p>
                      </div>
                    )}
                </div>

                <div className={styles.versionDetailsFooter}>
                  <button
                    type="button"
                    className={styles.versionDetailsBackButton}
                    onClick={() => setVersionDetails(null)}
                  >
                    <i className="pi pi-arrow-left" />
                    <span>Back to History</span>
                  </button>
                  <div className={styles.versionDetailsActions}>
                    {!versionDetails.isCurrent && (
                      <>
                      <Button
                        label="Revert"
                        icon="pi pi-replay"
                        className={styles.versionDetailsRevertButton}
                        onClick={() =>
                          openVersionActionFromDetails("restore")
                        }
                      />
                      <Button
                        label="Delete"
                        icon="pi pi-trash"
                        className={styles.versionDetailsDeleteButton}
                        onClick={() =>
                          openVersionActionFromDetails("delete")
                        }
                      />
                      </>
                    )}
                  </div>
                </div>
              </>
            ) : (
              <>
                <div className={styles.versionDialogHeader}>
                  <div>
                    <h3 className={styles.versionDialogTitle}>
                      Version History
                    </h3>
                    <p className={styles.versionDialogSubtitle}>
                      View, restore, or delete versions of{" "}
                      <strong>
                        {versionHistoryTarget?.fileName || "this document"}
                      </strong>
                    </p>
                  </div>
                  {!versionHistoryLoading && (
                    <i
                      className={`pi pi-times ${styles.versionDialogClose}`}
                      onClick={closeVersionHistoryDialog}
                    />
                  )}
                </div>

                <div className={styles.versionList}>
                  {versionHistoryLoading ? (
                    <div
                      className={styles.versionLoader}
                      role="status"
                      aria-live="polite"
                      aria-busy="true"
                    >
                      <i
                        className={`pi pi-spin pi-spinner ${styles.versionLoaderIcon}`}
                      />
                      <span className={styles.versionLoaderText}>
                        Loading version history…
                      </span>
                    </div>
                  ) : versionHistory.length ? (
                    versionHistory.map((row) =>
                      versionHistoryRowTemplate(row),
                    )
                  ) : (
                    <div className={styles.versionEmpty}>
                      No version history found
                    </div>
                  )}
                </div>

                <div className={styles.versionDialogFooter}>
                  <Button
                    className="cancelBtn"
                    icon="pi pi-times"
                    label="Close"
                    disabled={versionHistoryLoading || versionActionLoading}
                    onClick={closeVersionHistoryDialog}
                  />
                </div>
              </>
            )}
            </div>,
            versionActionDialog.visible
              ? styles.loanModalNarrow
              : styles.loanModalWide,
            {
              allowMaskClose:
                !versionHistoryLoading && !versionActionLoading,
            },
          )}

          {renderLoanPortalModal(
            showFileUpload,
            closeFileUploadDialog,
            <div className={styles.fileUploadDialog}>
            <div className={styles.fileUploadDialogHeader}>
              <h3 className={styles.fileUploadDialogTitle}>File Upload</h3>
            </div>

            <div className={styles.fileUploadDialogBody}>
              <div className={styles.uploadDestination} title={currentFolder}>
                <span className={styles.createFolderFieldLabel}>
                  Destination
                </span>
                <span className={styles.uploadDestinationValue}>
                  {currentFolder
                    ? currentFolder.split("/").filter(Boolean).slice(-3).join(" / ")
                    : "—"}
                </span>
              </div>

              <div
                className={`${styles.uploadArea} ${
                  uploadDragOver ? styles.uploadDragOver : ""
                } ${
                  uploadFiles.length || uploadEmptyFolders.length
                    ? styles.uploadHasFile
                    : ""
                }`}
                onDragEnter={(e) => {
                  e.preventDefault();
                  setUploadDragOver(true);
                }}
                onDragOver={(e) => {
                  e.preventDefault();
                  setUploadDragOver(true);
                }}
                onDragLeave={(e) => {
                  e.preventDefault();
                  setUploadDragOver(false);
                }}
                onDrop={onUploadDrop}
              >
                {uploadFiles.length || uploadEmptyFolders.length ? (
                  <>
                    <div className={styles.uploadTitle}>
                      {uploadFiles.length
                        ? `${uploadFiles.length} of ${MAX_LOCAL_UPLOAD_FILES} files selected`
                        : "Folder structure selected"}
                      {uploadEmptyFolders.length
                        ? ` · ${uploadEmptyFolders.length} empty ${
                            uploadEmptyFolders.length === 1
                              ? "folder"
                              : "folders"
                          }`
                        : ""}
                    </div>
                    <div data-upload-file-list>
                      {uploadFiles.map((item) => {
                        const displayPath = getLocalUploadDisplayPath(item);
                        return (
                          <div key={item.id} data-upload-file-row>
                            <i
                              className={
                                item.relativeFolderPath
                                  ? "pi pi-folder"
                                  : "pi pi-file"
                              }
                            />
                            <span title={displayPath}>{displayPath}</span>
                            <button
                              type="button"
                              data-upload-remove-file
                              aria-label={`Remove ${displayPath}`}
                              disabled={fileUploading}
                              onClick={(e) => {
                                e.stopPropagation();
                                setUploadFiles((currentFiles) =>
                                  currentFiles.filter(
                                    (current) => current.id !== item.id,
                                  ),
                                );
                              }}
                            >
                              <i className="pi pi-times" />
                            </button>
                          </div>
                        );
                      })}
                    </div>
                  </>
                ) : (
                  <>
                    <i className={`pi pi-cloud-upload ${styles.uploadIcon}`} />
                    <div className={styles.uploadTitle}>
                      Drag & drop files or folders
                    </div>
                    <div className={styles.uploadText}>
                      Or browse files / folders — max {MAX_LOCAL_UPLOAD_FILES}{" "}
                      files
                    </div>
                  </>
                )}

                <div className={styles.uploadSelectActions}>
                  <label
                    className={styles.uploadSelectBtn}
                    data-disabled={fileUploading ? "true" : "false"}
                    onClick={(e) => e.stopPropagation()}
                  >
                    <input
                      ref={fileUploadInputRef}
                      type="file"
                      multiple
                      className={styles.uploadHiddenInput}
                      onChange={onUploadFileInputChange}
                      disabled={fileUploading}
                    />
                    <i className="pi pi-file" />
                    Select files
                  </label>
                  <label
                    className={styles.uploadSelectBtn}
                    data-disabled={fileUploading ? "true" : "false"}
                    onClick={(e) => e.stopPropagation()}
                  >
                    <input
                      ref={bindFolderUploadInput}
                      type="file"
                      multiple
                      className={styles.uploadHiddenInput}
                      onChange={onUploadFileInputChange}
                      disabled={fileUploading}
                    />
                    <i className="pi pi-folder" />
                    Select folder
                  </label>
                </div>
              </div>

              <div className={styles.uploadTagSection}>
                <label className={styles.uploadFieldLabel}>Tag category</label>
                <div className={styles.tagPills}>
                  {TAXONOMY_CATEGORIES.map((category) => (
                    <button
                      key={category}
                      type="button"
                      className={styles.tagPill}
                      data-active={
                        uploadTagCategory === category ? "true" : "false"
                      }
                      aria-pressed={uploadTagCategory === category}
                      title={
                        uploadTagCategory === category
                          ? "Click again to clear tag category"
                          : `Select ${category}`
                      }
                      disabled={fileUploading || uploadTagsLoading}
                      onClick={() => {
                        // Click active category again to clear (no tag).
                        if (uploadTagCategory === category) {
                          setUploadTagCategory(null);
                          setUploadTagTermIds([]);
                          return;
                        }
                        setUploadTagCategory(category);
                        setUploadTagTermIds([]);
                      }}
                    >
                      {category}
                    </button>
                  ))}
                </div>

                <label className={styles.uploadFieldLabel}>Tag</label>
                <TaxonomyTagPicker
                  key={`upload-${uploadTagCategory || "none"}`}
                  category={uploadTagCategory}
                  tree={
                    uploadTagCategory
                      ? uploadTagTrees[uploadTagCategory] || []
                      : []
                  }
                  value={uploadTagTermIds}
                  disabled={
                    fileUploading || uploadTagsLoading || !uploadTagCategory
                  }
                  placeholder={
                    uploadTagsLoading
                      ? "Loading tags…"
                      : "— select managed metadata tags —"
                  }
                  onChange={setUploadTagTermIds}
                />
              </div>
            </div>

            <div className={styles.fileUploadDialogFooter}>
              <Button
                className="cancelBtn"
                icon="pi pi-times"
                label="Cancel"
                disabled={fileUploading}
                onClick={closeFileUploadDialog}
              />
              <Button
                label={
                  fileUploading
                    ? `Uploading ${Math.min(
                        uploadProgress.completed + 1,
                        uploadProgress.total,
                      )} of ${uploadProgress.total}…`
                    : uploadFiles.length > 1
                      ? `Upload ${uploadFiles.length} Files`
                      : uploadFiles.length === 1
                        ? "Upload"
                        : uploadEmptyFolders.length
                          ? "Create Folders"
                          : "Upload"
                }
                icon={
                  fileUploading ? "pi pi-spin pi-spinner" : "pi pi-upload"
                }
                className="submitBtn"
                disabled={
                  (!uploadFiles.length && !uploadEmptyFolders.length) ||
                  fileUploading ||
                  uploadTagsLoading
                }
                onClick={() => void confirmFileUpload()}
              />
            </div>
            </div>,
            styles.loanModalUpload,
            { allowMaskClose: !fileUploading },
          )}

          {renderLoanPortalModal(
            fileUploading && uploadProgress.total > 0,
            () => undefined,
            <div data-loan-upload-progress-card>
                <div data-loan-upload-progress-header>
                  <div
                    data-loan-upload-progress-icon={
                      uploadProgress.phase === "complete"
                        ? uploadProgress.failCount
                          ? "warning"
                          : "complete"
                        : "uploading"
                    }
                  >
                    <i
                      className={
                        uploadProgress.phase === "complete"
                          ? uploadProgress.failCount
                            ? "pi pi-exclamation-triangle"
                            : "pi pi-check"
                          : "pi pi-cloud-upload"
                      }
                    />
                  </div>
                  <div>
                    <h3 id="loan-upload-progress-title">
                      {uploadProgress.phase === "complete"
                        ? uploadProgress.failCount
                          ? "Upload completed with errors"
                          : "Upload complete"
                        : "Uploading files"}
                    </h3>
                    <p>
                      {uploadProgress.phase === "complete"
                        ? `${uploadProgress.successCount} of ${uploadProgress.total} files uploaded successfully`
                        : `Processing ${Math.min(
                            uploadProgress.completed + 1,
                            uploadProgress.total,
                          )} of ${uploadProgress.total} files`}
                    </p>
                  </div>
                </div>

                <div data-loan-upload-progress-track>
                  <div
                    data-loan-upload-progress-fill
                    style={{
                      width: `${Math.round(
                        (uploadProgress.completed / uploadProgress.total) * 100,
                      )}%`,
                    }}
                  />
                </div>

                <div data-loan-upload-progress-meta>
                  <span>
                    {Math.round(
                      (uploadProgress.completed / uploadProgress.total) * 100,
                    )}
                    %
                  </span>
                  <span>
                    {uploadProgress.successCount} succeeded
                    {uploadProgress.failCount
                      ? ` • ${uploadProgress.failCount} failed`
                      : ""}
                  </span>
                </div>

                {uploadProgress.phase !== "complete" &&
                  uploadProgress.currentFileName && (
                    <div data-loan-upload-current-file>
                      <span>Current file</span>
                      <strong title={uploadProgress.currentFileName}>
                        {uploadProgress.currentFileName}
                      </strong>
                    </div>
                  )}

                <p data-loan-upload-progress-hint>
                  {uploadProgress.phase === "complete"
                    ? "Finishing up..."
                    : "Please keep this page open until the upload finishes."}
                </p>
              </div>,
            styles.loanModalUpload,
            { allowMaskClose: false },
          )}

          {/* subfolder / request folder dialog */}
          {renderLoanPortalModal(
            showCreateFolder,
            () => {
              if (requestFolderLoading) return;
              isRequestFolderDialogRef.current = false;
              setShowCreateFolder(false);
              setIsRequestFolderDialog(false);
            },
            <>
              <div className={styles.createFolderDialogHeader}>
                <h3 className={styles.createFolderDialogTitle}>
                  {isRequestFolderDialog
                    ? "Request Folder"
                    : "Create Sub-Folder"}
                </h3>
              </div>

              <div className={styles.createFolderDialogBody}>
                <label className={styles.createFolderFieldLabel}>
                  Folder Name <span className={styles.required}>*</span>
                </label>
                <InputText
                  className={`singlelineText ${styles.createFolderInput}`}
                  placeholder="Enter folder name"
                  value={folderName}
                  onChange={(e) => setFolderName(e.target.value)}
                />
              </div>

              <div className={styles.createFolderDialogFooter}>
                <Button
                  className="cancelBtn"
                  icon="pi pi-times"
                  label="Cancel"
                  disabled={requestFolderLoading}
                  onClick={() => {
                    isRequestFolderDialogRef.current = false;
                    setShowCreateFolder(false);
                    setIsRequestFolderDialog(false);
                  }}
                />
                <Button
                  label={
                    isRequestFolderDialog
                      ? requestFolderLoading
                        ? "Requesting…"
                        : "Request"
                      : "Create"
                  }
                  icon={
                    requestFolderLoading
                      ? "pi pi-spin pi-spinner"
                      : "pi pi-plus"
                  }
                  className="submitBtn"
                  disabled={!folderName.trim() || requestFolderLoading}
                  onClick={() =>
                    void (isRequestFolderDialogRef.current
                      ? submitFolderRequest()
                      : createsubFolder())
                  }
                />
              </div>
            </>,
            styles.loanModalRename,
            { allowMaskClose: !requestFolderLoading },
          )}
          {/* ── Delete confirmation dialog (portal — avoids white SP header/nav) ── */}
          {showDeleteDialog &&
            typeof document !== "undefined" &&
            createPortal(
              <PrimeReactProvider value={loanPrimePortalProps}>
                <div
                  className={styles.loanOverlay}
                  role="presentation"
                  onMouseDown={(e) => {
                    if (deleteLoading) return;
                    if (isPrimeOverlayTarget(e.target)) return;
                    if (e.target === e.currentTarget) closeDeleteDialog();
                  }}
                >
                  <div
                    className={`${styles.loanModal} ${styles.loanModalNarrow}`}
                    role="dialog"
                    aria-modal="true"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <div className={styles.deleteDialogInner}>
                      <div className={styles.deleteDialogIcon}>
                        <i className="pi pi-trash" />
                      </div>

                      <h3 className={styles.deleteDialogTitle}>
                        Delete{" "}
                        {deleteTargets.length > 1
                          ? "Items"
                          : deleteTargets[0]?.folderType === 1
                            ? "Folder"
                            : "File"}
                      </h3>

                      <p className={styles.deleteDialogMessage}>
                        {deleteTargets.length > 1
                          ? `Are you sure you want to delete these ${deleteTargets.length} items?`
                          : "Are you sure you want to delete this item?"}
                      </p>

                      <div
                        className={styles.deleteDialogFileName}
                        title={
                          deleteTargets.length > 1
                            ? deleteTargets
                                .map((item) => item.fileName)
                                .join(", ")
                            : deleteTargets[0]?.fileName || "this item"
                        }
                      >
                        {deleteTargets.length > 1
                          ? `${deleteTargets.length} items selected`
                          : deleteTargets[0]?.fileName || "this item"}
                      </div>

                      {deleteTargets.some((item) => item.folderType === 1) && (
                        <p className={styles.deleteDialogHint}>
                          All files and subfolders inside selected folders will
                          also be removed.
                        </p>
                      )}

                      <div className={styles.deleteDialogFooter}>
                        <Button
                          className="cancelBtn"
                          label="Cancel"
                          icon="pi pi-times"
                          iconPos="left"
                          disabled={deleteLoading}
                          onClick={closeDeleteDialog}
                        />
                        <Button
                          label={deleteLoading ? "Deleting…" : "Delete"}
                          icon={
                            deleteLoading
                              ? "pi pi-spin pi-spinner"
                              : "pi pi-trash"
                          }
                          iconPos="left"
                          className={styles.deleteDialogConfirm}
                          disabled={deleteLoading}
                          onClick={() => {
                            void confirmDeleteItem();
                          }}
                        />
                      </div>
                    </div>
                  </div>
                </div>
              </PrimeReactProvider>,
              document.body,
            )}
          {/* ── Hyperlink file/folder (portal — avoids white SP header/nav) ── */}
          {showHyperlinkDialog &&
            typeof document !== "undefined" &&
            createPortal(
              <PrimeReactProvider value={loanPrimePortalProps}>
                <div
                  className={styles.loanOverlay}
                  role="presentation"
                  onMouseDown={(e) => {
                    if (hyperlinkLoading) return;
                    if (isPrimeOverlayTarget(e.target)) return;
                    if (e.target === e.currentTarget) closeHyperlinkDialog();
                  }}
                >
                  <div
                    className={styles.loanModal}
                    role="dialog"
                    aria-modal="true"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
            <div data-copy-file-dialog>
              <div data-copy-file-header>
                <div data-copy-file-header-icon>
                  <i className="pi pi-link" />
                </div>
                <div>
                  <h3>
                    {hyperlinkTargets.length > 1
                      ? "Hyperlink Items"
                      : isFolderRecord(hyperlinkTarget)
                        ? "Hyperlink Folder"
                        : "Hyperlink File"}
                  </h3>
                  <p>
                    {hyperlinkTargets.length > 1
                      ? "Make the selected files/folders available in another loan without copying them."
                      : isFolderRecord(hyperlinkTarget)
                        ? "Link this folder and its nested files into another loan. Parent folders must already exist in the destination."
                        : "Make this file available in another loan without copying it."}
                  </p>
                </div>
              </div>

              <div data-copy-file-summary>
                <div>
                  <span>
                    {hyperlinkTargets.length > 1 ? "Items" : "Item"}
                  </span>
                  <strong
                    title={
                      hyperlinkTargets.length > 1
                        ? hyperlinkTargets
                            .map((item) => item.fileName)
                            .join(", ")
                        : hyperlinkTarget?.fileName || ""
                    }
                  >
                    {hyperlinkTargets.length > 1
                      ? `${hyperlinkTargets.length} selected (${hyperlinkTargets
                          .slice(0, 2)
                          .map((item) => item.fileName)
                          .join(", ")}${
                          hyperlinkTargets.length > 2 ? ", …" : ""
                        })`
                      : hyperlinkTarget?.fileName || "—"}
                  </strong>
                </div>
                <div>
                  <span>Parent Sponsor</span>
                  <strong>
                    {hyperlinkSourceLoan?.sponsor?.sponsorTitle || "—"}
                  </strong>
                </div>
              </div>

              <div data-copy-file-field>
                <label htmlFor="copy-file-loans">
                  Loan Number <span>*</span>
                </label>
                <MultiSelect
                  inputId="copy-file-loans"
                  className={styles.hyperlinkLoanSelect}
                  panelClassName={styles.hyperlinkLoanPanel}
                  value={selectedHyperlinkLoans}
                  options={hyperlinkLoanOptions}
                  optionLabel="fileName"
                  dataKey="id"
                  placeholder={
                    hyperlinkLoanOptions.length
                      ? "Select loan numbers"
                      : "No other loans found for this sponsor"
                  }
                  filter
                  filterPlaceholder="Search loan numbers…"
                  display="chip"
                  maxSelectedLabels={2}
                  selectedItemsLabel="{0} loans selected"
                  showSelectAll
                  showClear
                  appendTo={
                    typeof document !== "undefined" ? document.body : undefined
                  }
                  panelStyle={{ zIndex: 1100000 }}
                  disabled={hyperlinkLoading || !hyperlinkLoanOptions.length}
                  itemTemplate={(loan: ILoanRecord) => (
                    <div className={styles.hyperlinkLoanOption}>
                      <i className="pi pi-folder" />
                      <span>{loan.fileName}</span>
                    </div>
                  )}
                  onChange={(event) =>
                    setSelectedHyperlinkLoans(event.value || [])
                  }
                />
                <small>
                  {selectedHyperlinkLoans.length
                    ? `${selectedHyperlinkLoans.length} of ${hyperlinkLoanOptions.length} loan${
                        hyperlinkLoanOptions.length === 1 ? "" : "s"
                      } selected`
                    : hyperlinkLoanOptions.length
                      ? `${hyperlinkLoanOptions.length} associated ${
                          hyperlinkLoanOptions.length === 1 ? "loan" : "loans"
                        } available`
                      : "There are no additional loan numbers associated with this parent sponsor."}
                </small>
              </div>

              <div data-copy-file-footer>
                <Button
                  className="cancelBtn"
                  icon="pi pi-times"
                  label="Cancel"
                  disabled={hyperlinkLoading}
                  onClick={() => closeHyperlinkDialog()}
                />
                <Button
                  className="submitBtn"
                  icon={
                    hyperlinkLoading
                      ? "pi pi-spin pi-spinner"
                      : "pi pi-link"
                  }
                  label={hyperlinkLoading ? "Saving…" : "Save"}
                  disabled={
                    hyperlinkLoading || !selectedHyperlinkLoans.length
                  }
                  onClick={() => void saveFileHyperlink()}
                />
              </div>
            </div>
                  </div>
                </div>
              </PrimeReactProvider>,
              document.body,
            )}
          {/* ── Copy To / Move To Dialog (portal — avoids white SP header/nav) ── */}
          {showCopyMoveDialog &&
            typeof document !== "undefined" &&
            createPortal(
              <PrimeReactProvider value={loanPrimePortalProps}>
                <div
                  className={styles.loanOverlay}
                  role="presentation"
                  onMouseDown={(e) => {
                    if (isPrimeOverlayTarget(e.target)) return;
                    if (e.target === e.currentTarget) closeCopyMoveDialog();
                  }}
                >
                  <div
                    className={`${styles.loanModal} ${styles.loanModalCopyMove}`}
                    role="dialog"
                    aria-modal="true"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
             <h3 className="modelHeader">{`${copyMoveOperation === "copy" ? "Copy" : "Move"} to`}</h3>

            <div className={styles.copyMoveSource}>
              <span className={styles.copyMoveSourceLabel}>Source</span>
              <span className={styles.copyMoveSourceValue}>
                {copyMoveTargets.length > 1 ? (
                  <>
                    <i className={`pi pi-clone ${styles.copyMoveSourceIcon}`} />
                    <strong>{copyMoveTargets.length} items selected</strong>
                  </>
                ) : (
                  <>
                    <i
                      className={`pi ${
                        copyMoveTargets[0]?.folderType === 1
                          ? "pi-folder"
                          : "pi-file"
                      } ${styles.copyMoveSourceIcon}`}
                    />
                    <strong>{copyMoveTargets[0]?.fileName}</strong>
                  </>
                )}
              </span>
            </div>

            <p className={styles.copyMoveSectionLabel}>Destination folder</p>
            <p className={styles.copyMoveHint}>
              Expand folders to load destinations. Select a loan subfolder
              (Asset Management, Legal, Servicing, or deeper) as the
              destination.
            </p>

            <div className={styles.copyMoveTreePanel}>
              {copyMoveTreeLoading ? (
                <div className={styles.copyMoveStatus}>
                  <i className="pi pi-spin pi-spinner" />
                  Loading folders...
                </div>
              ) : folderTree.length === 0 ? (
                <div className={styles.copyMoveStatus}>
                  No folders available
                </div>
              ) : (
                <Tree
                  className={styles.copyMoveTree}
                  value={folderTree}
                  expandedKeys={copyMoveExpandedKeys}
                  onToggle={handleCopyMoveTreeToggle}
                  metaKeySelection={false}
                  nodeTemplate={copyMoveNodeTemplate}
                  onNodeClick={onCopyMoveNodeClick}
                />
              )}
            </div>

            {selectedDestination && (
              <div className={styles.copyMoveDestination}>
                <i className="pi pi-folder" />
                <span>
                  Destination: <strong>{selectedDestination.Name}</strong>
                </span>
              </div>
            )}

            <div className={styles.copyMoveFooter}>
              <Button
                className="cancelBtn"
                icon="pi pi-times"
                label="Cancel"
                onClick={closeCopyMoveDialog}
              />
              <Button
                label={
                  copyMoveTargets.length > 1
                    ? copyMoveOperation === "copy"
                      ? `Copy ${copyMoveTargets.length} Items`
                      : `Move ${copyMoveTargets.length} Items`
                    : copyMoveOperation === "copy"
                      ? "Copy Here"
                      : "Move Here"
                }
                icon={
                  copyMoveOperation === "copy"
                    ? "pi pi-copy"
                    : "pi pi-arrow-right-arrow-left"
                }
                className="submitBtn"
                disabled={!selectedDestination}
                onClick={executeCopyMove}
              />
            </div>
                  </div>
                </div>
              </PrimeReactProvider>,
              document.body,
            )}
          {/* ── Row action menu (single shared instance) ── */}
          <Menu
            model={rowMenuItems}
            popup
            ref={menuRef}
            className={styles.newMenu}
            onShow={() => {
              rowActionMenuOpenRef.current = true;
            }}
            onHide={() => {
              rowActionMenuOpenRef.current = false;
              suppressRowMenuOutsideCloseRef.current = false;
            }}
          />
        </div>
      )}
    </>
  );
};

export default Loan;
