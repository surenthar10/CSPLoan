/* eslint-disable @typescript-eslint/no-floating-promises */
import * as React from "react";
import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { createPortal } from "react-dom";
import { sp } from "@pnp/sp/presets/all";
import { Button } from "primereact/button";
import { InputText } from "primereact/inputtext";
import { Tree, TreeSelectionEvent } from "primereact/tree";
import { TreeNode } from "primereact/treenode";
import { OverlayPanel } from "primereact/overlaypanel";
import styles from "./BulkUpload.module.scss";
import {
  bulkUploadConfig,
  folderStructure,
  listNames,
  managedMetadataFields,
  loanLibraryFields,
  parseLoanSponsorLookup,
  buildSponsorLookupUpdatePayload,
  toastFunc,
} from "../../assets/Config/Config";
import {
  IBulkTaxonomyCategory,
  ILoanFolder,
  IPathOption,
  ITaxonomyFieldInfo,
  ITaxonomyTag,
  ITaxonomyTagPickerProps,
  ITermStoreTerm,
  IUploadFileItem,
  IUploadProgress,
  IUploadResult,
} from "../../assets/Config/interface";
import Loader from "../Loader/Loader";

const MAX_FILES = bulkUploadConfig.maxFiles;
const UPLOAD_CONCURRENCY = bulkUploadConfig.uploadConcurrency;

const METADATA_TAG_CATEGORIES = {
  "Asset Management": [managedMetadataFields.assetManagement],
  Legal: [managedMetadataFields.legal],
  Servicing: [managedMetadataFields.servicing],
} as const;

type TaxonomyCategory = IBulkTaxonomyCategory;

const TAXONOMY_CATEGORIES = Object.keys(
  METADATA_TAG_CATEGORIES,
) as TaxonomyCategory[];

const normalizeFolderPath = (path: string): string =>
  path.replace(/\\/g, "/").replace(/\/+$/, "");

// Normalize and decode SharePoint path values.
const normalizeSharePointPath = (path: string): string => {
  if (!path) return "";
  try {
    return normalizeFolderPath(decodeURIComponent(path));
  } catch {
    return normalizeFolderPath(path);
  }
};

const ensureServerRelativePath = (path: string): string => {
  const normalized = normalizeSharePointPath(path);
  if (!normalized) return "";
  return normalized.startsWith("/") ? normalized : `/${normalized}`;
};

const isSharePointFolderNotFoundError = (error: unknown): boolean => {
  const message = (
    error instanceof Error ? error.message : String(error || "")
  ).toLowerCase();

  return (
    message.includes("does not exist") ||
    message.includes("not found") ||
    message.includes("404") ||
    message.includes("file not found") ||
    message.includes("cannot find") ||
    message.includes("unable to find") ||
    message.includes("item does not exist") ||
    message.includes("folder not found")
  );
};

const areSharePointPathsEqual = (left: string, right: string): boolean =>
  normalizeSharePointPath(left).toLowerCase() ===
  normalizeSharePointPath(right).toLowerCase();

const areFileNamesEqual = (left: string, right: string): boolean =>
  left.trim().toLowerCase() === right.trim().toLowerCase();

// Same file name mapped to the same folder path more than once.
const isSameFileSamePath = (
  left: Pick<IUploadFileItem, "fileName" | "folderPath" | "pathKey">,
  right: Pick<IUploadFileItem, "fileName" | "folderPath" | "pathKey">,
): boolean => {
  if (!areFileNamesEqual(left.fileName, right.fileName)) return false;
  const leftPath = left.folderPath || left.pathKey;
  const rightPath = right.folderPath || right.pathKey;
  if (!leftPath || !rightPath) return false;
  return areSharePointPathsEqual(leftPath, rightPath);
};

const getDuplicateSamePathFileIds = (files: IUploadFileItem[]): string[] => {
  const groups = new Map<string, string[]>();

  files.forEach((file) => {
    const path = file.folderPath || file.pathKey;
    if (!path) return;
    const key = `${file.fileName.trim().toLowerCase()}::${normalizeSharePointPath(path).toLowerCase()}`;
    const ids = groups.get(key) || [];
    ids.push(file.id);
    groups.set(key, ids);
  });

  const duplicateIds: string[] = [];
  groups.forEach((ids) => {
    if (ids.length > 1) duplicateIds.push(...ids);
  });
  return duplicateIds;
};

const shouldSkipFolderName = (name: string): boolean =>
  name === "Forms" || name.startsWith("_");

const buildFolderPathDisplayLabel = (
  loanName: string,
  relativePath: string,
): string =>
  relativePath
    ? `${loanName}-${relativePath.replace(/\//g, "-")}`
    : loanName;

const normalizeTextForMatching = (value: string): string =>
  value.toLowerCase().replace(/[^a-z0-9]/g, "");

const escapeRegExp = (value: string): string =>
  value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

// Treat space, hyphen, and underscore as equivalent separators when parsing loan#.
const FILE_NAME_SEPARATOR_PATTERN = /[\s_-]+/;

const parseLoanNumberFromFileName = (
  fileName: string,
  loanFolders: ILoanFolder[],
): string => {
  const stem = fileName.replace(/\.[^/.]+$/, "").trim();
  if (!stem || !loanFolders.length) return "";

  // Match longest loan folder name first so names with "_" (e.g. 01_TEST) work.
  // Accept space, hyphen, or underscore after the loan number.
  const loanNumbers = loanFolders
    .map((folder) => folder.name)
    .filter(Boolean)
    .sort((left, right) => right.length - left.length);

  for (const loanNumber of loanNumbers) {
    const escapedLoan = escapeRegExp(loanNumber);
    const prefixPattern = new RegExp(
      `^${escapedLoan}(?:${FILE_NAME_SEPARATOR_PATTERN.source}|$)`,
      "i",
    );
    if (prefixPattern.test(stem)) {
      return loanNumber;
    }
  }

  // Fallback: normalized compare (ignores separator characters).
  const normalizedStem = normalizeTextForMatching(stem);
  for (const loanNumber of loanNumbers) {
    const normalizedLoan = normalizeTextForMatching(loanNumber);
    if (!normalizedLoan) continue;

    if (normalizedStem === normalizedLoan) {
      return loanNumber;
    }

    if (normalizedStem.startsWith(normalizedLoan)) {
      const remainder = stem.slice(loanNumber.length);
      // Require a real separator (or end) after the loan prefix in the original name.
      if (!remainder || FILE_NAME_SEPARATOR_PATTERN.test(remainder[0] || "")) {
        return loanNumber;
      }
      // e.g. "3005801Appraisal.pdf" — allow letter/digit glued after loan#.
      if (/^[A-Za-z0-9]/.test(remainder)) {
        return loanNumber;
      }
    }
  }

  return "";
};

// Read loan# from file name even if it is not in SharePoint yet (for error messages).
const extractLoanNumberCandidateFromFileName = (fileName: string): string => {
  const stem = fileName.replace(/\.[^/.]+$/, "").trim();
  if (!stem) return "";

  const separatorMatch = stem.match(/^([A-Za-z0-9]+)(?:[\s_-]+|$)/);
  return separatorMatch?.[1] || "";
};

const buildPathOptionsForLoan = (
  loanFolder: ILoanFolder,
  relativePaths: string[],
): IPathOption[] => {
  const loanRootPath = normalizeSharePointPath(loanFolder.fileRef);
  const options: IPathOption[] = [
    {
      key: loanRootPath,
      label: loanFolder.name,
      loanNumber: loanFolder.name,
      folderPath: loanRootPath,
      sponsorId: loanFolder.sponsorId ?? null,
    },
  ];

  for (const relativePath of relativePaths) {
    const folderPath = normalizeSharePointPath(
      `${loanRootPath}/${relativePath}`,
    );
    options.push({
      key: folderPath,
      label: buildFolderPathDisplayLabel(loanFolder.name, relativePath),
      loanNumber: loanFolder.name,
      folderPath,
      sponsorId: loanFolder.sponsorId ?? null,
    });
  }

  return options;
};

const findLoanFolderForPath = (
  folderPath: string,
  loanFolders: ILoanFolder[],
): ILoanFolder | undefined => {
  const normalized = normalizeSharePointPath(folderPath);
  if (!normalized) return undefined;

  return loanFolders
    .filter(
      (loan) =>
        areSharePointPathsEqual(normalized, loan.fileRef) ||
        normalized.startsWith(`${normalizeSharePointPath(loan.fileRef)}/`),
    )
    .sort(
      (left, right) =>
        normalizeSharePointPath(right.fileRef).length -
        normalizeSharePointPath(left.fileRef).length,
    )[0];
};

const resolvePathOption = (
  pathKey: string,
  loanFolders: ILoanFolder[],
  relativePaths: string[] = [],
): IPathOption | undefined => {
  if (!pathKey) return undefined;
  const loan = findLoanFolderForPath(pathKey, loanFolders);
  if (!loan) return undefined;

  const loanRootPath = normalizeSharePointPath(loan.fileRef);
  const normalizedKey = normalizeSharePointPath(pathKey);

  if (areSharePointPathsEqual(normalizedKey, loanRootPath)) {
    return {
      key: loanRootPath,
      label: loan.name,
      loanNumber: loan.name,
      folderPath: loanRootPath,
      sponsorId: loan.sponsorId ?? null,
    };
  }

  if (relativePaths.length) {
    const fromTemplate = buildPathOptionsForLoan(loan, relativePaths).find(
      (option) => areSharePointPathsEqual(option.key, normalizedKey),
    );
    if (fromTemplate) return fromTemplate;
  }

  const relativePath = normalizedKey
    .slice(loanRootPath.length)
    .replace(/^\//, "");

  return {
    key: normalizedKey,
    label: buildFolderPathDisplayLabel(loan.name, relativePath),
    loanNumber: loan.name,
    folderPath: normalizedKey,
    sponsorId: loan.sponsorId ?? null,
  };
};

// Retry short-lived SharePoint failures once before showing an error.
const withSharePointRetry = async <T,>(
  operation: () => Promise<T>,
): Promise<T> => {
  try {
    return await operation();
  } catch {
    await new Promise((resolve) => setTimeout(resolve, 500));
    return operation();
  }
};

// Different Path base list: SharePoint loan folders only.
const buildLoanRootDropdownOptions = (
  loanFolders: ILoanFolder[],
): { label: string; value: string }[] =>
  loanFolders.map((loan) => ({
    label: loan.name,
    value: normalizeSharePointPath(loan.fileRef),
  }));

// Load only folders that actually exist under one loan in SharePoint (no generated paths).
const loadSharePointSubfolderOptionsForLoan = async (
  loan: ILoanFolder,
): Promise<{ label: string; value: string }[]> => {
  const list = sp.web.lists.getByTitle(listNames.loan);
  const loanRootPath = normalizeSharePointPath(loan.fileRef);
  const discovered: { folderPath: string; name: string }[] = [];
  const queue: string[] = [loanRootPath];
  const visited = new Set<string>([loanRootPath.toLowerCase()]);

  while (queue.length) {
    const parentPath = queue.shift()!;
    let pagingToken: string | undefined;

    do {
      const response: any = await withSharePointRetry(() =>
        list.renderListDataAsStream({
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
          FolderServerRelativeUrl: parentPath,
          Paging: pagingToken,
        }),
      );

      for (const row of response.Row || []) {
        const folderPath = normalizeSharePointPath(String(row.FileRef || ""));
        const name = String(row.FileLeafRef || "").trim();
        const pathKey = folderPath.toLowerCase();

        if (
          !folderPath ||
          !name ||
          shouldSkipFolderName(name) ||
          visited.has(pathKey) ||
          areSharePointPathsEqual(folderPath, loanRootPath) ||
          !folderPath.startsWith(`${loanRootPath}/`)
        ) {
          continue;
        }

        visited.add(pathKey);
        discovered.push({ folderPath, name });
        queue.push(folderPath);
      }

      pagingToken = response.NextHref
        ? response.NextHref.split("?")[1]
        : undefined;
    } while (pagingToken);
  }

  return discovered
    .map((folder) => {
      const relativePath = folder.folderPath
        .slice(loanRootPath.length)
        .replace(/^\//, "");
      return {
        label: buildFolderPathDisplayLabel(loan.name, relativePath),
        value: folder.folderPath,
      };
    })
    .sort((left, right) =>
      left.label.localeCompare(right.label, undefined, { sensitivity: "base" }),
    );
};

// Resolve the automatic tag category from the selected destination path.
const determineTagCategoryFromFolderPath = (
  folderPath: string,
): TaxonomyCategory | null => {
  const normalizedPath = normalizeTextForMatching(
    normalizeSharePointPath(folderPath),
  );

  if (normalizedPath.includes("assetmanagement")) return "Asset Management";
  if (normalizedPath.includes("legal")) return "Legal";
  if (normalizedPath.includes("servicing")) return "Servicing";
  return null;
};

// Flatten universal folder structure into relative paths for path options.
const flattenFolderStructureRelativePaths = (
  nodes: IFolderStructureNode[],
  parentPath = "",
): string[] => {
  const paths: string[] = [];

  for (const node of nodes) {
    const relativePath = parentPath ? `${parentPath}/${node.name}` : node.name;
    paths.push(relativePath);
    if (node.children?.length) {
      paths.push(
        ...flattenFolderStructureRelativePaths(node.children, relativePath),
      );
    }
  }

  return paths;
};

// Format a readable label for a server-relative folder path.
const formatFolderPathLabel = (
  folderPath: string,
  loanFolders: ILoanFolder[],
): string => {
  if (!folderPath) return "";
  const normalized = normalizeSharePointPath(folderPath);
  const loan = loanFolders.find(
    (l) =>
      areSharePointPathsEqual(normalized, l.fileRef) ||
      normalized.startsWith(`${normalizeSharePointPath(l.fileRef)}/`),
  );

  if (!loan) {
    return normalized.split("/").filter(Boolean).slice(-2).join("-");
  }

  if (areSharePointPathsEqual(normalized, loan.fileRef)) return loan.name;

  const relative = normalized
    .slice(normalizeSharePointPath(loan.fileRef).length)
    .replace(/^\//, "");
  return `${loan.name}-${relative.replace(/\//g, "-")}`;
};

const normalizeGuidValue = (guid: string | undefined): string =>
  (guid || "").replace(/[{}]/g, "").trim().toLowerCase();

// Compare term ids without case sensitivity.
const areTermIdsEqual = (left: string, right: string): boolean =>
  left.trim().toLowerCase() === right.trim().toLowerCase();

const getNormalizedTermId = (term: ITermStoreTerm): string =>
  normalizeGuidValue(term.id || term.Id);

const getDefaultTermLabel = (term: ITermStoreTerm): string => {
  const labels = term.labels || [];
  const preferred =
    labels.find((label) => label.isDefault)?.name || labels[0]?.name || "";
  return preferred.trim();
};

// Map a term object to a PrimeReact tree node.
const mapTermStoreTermToTreeNode = (term: ITermStoreTerm): TreeNode => {
  const termId = getNormalizedTermId(term);
  const children = (term.children || []).map(mapTermStoreTermToTreeNode);
  const label = getDefaultTermLabel(term);
  return {
    key: termId,
    label,
    data: {
      termId,
      label,
    },
    children,
    leaf: children.length === 0,
    selectable: true,
  };
};

// Build a nested tree structure from flat term responses.
const buildTermTreeFromFlatTerms = (terms: ITermStoreTerm[]): TreeNode[] => {
  const termMap = new Map<string, TreeNode>();
  const roots: TreeNode[] = [];

  for (const term of terms) {
    const termId = getNormalizedTermId(term);
    if (!termId) continue;

    const label = getDefaultTermLabel(term);
    termMap.set(termId, {
      key: termId,
      label,
      data: { termId, label },
      children: [],
      leaf: true,
      selectable: true,
    });
  }

  for (const term of terms) {
    const termId = getNormalizedTermId(term);
    if (!termId) continue;

    const node = termMap.get(termId);
    if (!node) continue;

    const parentId = normalizeGuidValue(term.parent?.id);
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

// Fetch JSON safely from a term store endpoint.
const fetchTermStoreJsonResponse = async (
  url: string,
): Promise<any | null> => {
  const response = await fetch(url, {
    method: "GET",
    headers: {
      Accept: "application/json;odata=nometadata",
    },
    credentials: "same-origin",
  });

  if (!response.ok) return null;
  return response.json();
};

// Load child terms from legacy term store endpoint.
const loadLegacyChildTerms = async (
  siteUrl: string,
  termSetId: string,
  parentTermId?: string,
): Promise<ITermStoreTerm[]> => {
  const setId = normalizeGuidValue(termSetId);
  const parentPath = parentTermId
    ? `/terms/${normalizeGuidValue(parentTermId)}/getlegacychildren`
    : "/getlegacychildren";
  const payload = await fetchTermStoreJsonResponse(
    `${siteUrl}/_api/v2.1/termStore/termSets/${setId}${parentPath}?$select=id,labels,childrenCount`,
  );

  return payload?.value || [];
};

// Recursively build tree nodes using legacy children endpoint.
const loadLegacyTermSetTree = async (
  siteUrl: string,
  termSetId: string,
  parentTermId?: string,
): Promise<TreeNode[]> => {
  const terms = await loadLegacyChildTerms(siteUrl, termSetId, parentTermId);
  const nodes: TreeNode[] = [];

  for (const term of terms) {
    const termId = getNormalizedTermId(term);
    if (!termId) continue;

    const children =
      (term.childrenCount || 0) > 0
        ? await loadLegacyTermSetTree(siteUrl, termSetId, termId)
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

// Load term set tree with modern endpoints and fallback logic.
const loadTermSetTreeNodes = async (
  termSetId: string,
  groupId?: string,
): Promise<TreeNode[]> => {
  const { Url } = await sp.web.select("Url")();
  const setId = normalizeGuidValue(termSetId);
  let group = groupId ? normalizeGuidValue(groupId) : "";

  if (!group) {
    const setMeta = await fetchTermStoreJsonResponse(
      `${Url}/_api/v2.1/termStore/sets/${setId}`,
    );
    group = normalizeGuidValue(setMeta?.parent?.id || setMeta?.groupId);
  }

  const urls = [
    group
      ? `${Url}/_api/v2.1/termStore/groups/${group}/sets/${setId}/terms?$expand=children($levels=max)`
      : "",
    `${Url}/_api/v2.1/termStore/sets/${setId}/terms?$expand=children($levels=max)`,
    `${Url}/_api/v2.1/termStore/sets/${setId}/terms?$top=500`,
  ].filter(Boolean);

  for (const url of urls) {
    const payload = await fetchTermStoreJsonResponse(url);
    const terms: ITermStoreTerm[] = payload?.value || [];
    if (!terms.length) continue;

    const hasNestedChildren = terms.some(
      (term) => (term.children || []).length > 0,
    );
    if (hasNestedChildren) {
      return terms.map(mapTermStoreTermToTreeNode);
    }

    if (terms.some((term) => term.parent?.id)) {
      const flatTree = buildTermTreeFromFlatTerms(terms);
      if (flatTree.length) return flatTree;
    }

    return terms.map(mapTermStoreTermToTreeNode);
  }

  return loadLegacyTermSetTree(Url, setId);
};

// Resolve taxonomy field metadata for one category.
const resolveTaxonomyFieldForCategory = async (
  category: TaxonomyCategory,
): Promise<ITaxonomyFieldInfo | null> => {
  const candidates = METADATA_TAG_CATEGORIES[category];

  for (const name of candidates) {
    try {
      const field: any = await sp.web.lists
        .getByTitle(listNames.loan)
        .fields.getByInternalNameOrTitle(name)
        .select("InternalName", "TermSetId", "SspId", "TypeAsString")();

      if (field?.TermSetId) {
        return {
          category,
          internalName: field.InternalName,
          termSetId: normalizeGuidValue(field.TermSetId),
          groupId: field.SspId ? normalizeGuidValue(field.SspId) : undefined,
        };
      }
    } catch {
      // Try the next known internal name for this category.
    }
  }

  return null;
};

// Resolve taxonomy fields for all configured categories.
const resolveTaxonomyFieldsForCategories = async (): Promise<
  ITaxonomyFieldInfo[]
> => {
  const results = await Promise.all(
    TAXONOMY_CATEGORIES.map((category) =>
      resolveTaxonomyFieldForCategory(category),
    ),
  );

  return results.filter(
    (field): field is ITaxonomyFieldInfo => field !== null,
  );
};

// Load taxonomy trees and field mappings for each category.
const loadManagedMetadataTagTrees = async (): Promise<{
  trees: Record<TaxonomyCategory, TreeNode[]>;
  fields: Record<TaxonomyCategory, string>;
}> => {
  const trees = {} as Record<TaxonomyCategory, TreeNode[]>;
  const fields = {} as Record<TaxonomyCategory, string>;
  const fieldInfos = await resolveTaxonomyFieldsForCategories();

  await Promise.all(
    fieldInfos.map(async (info) => {
      try {
        trees[info.category] = await loadTermSetTreeNodes(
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

type ManagedMetadataResult = Awaited<
  ReturnType<typeof loadManagedMetadataTagTrees>
>;

let managedMetadataCache: Promise<ManagedMetadataResult> | null = null;

// Reuse taxonomy metadata when users switch away from and back to this tab.
const loadManagedMetadataTagTreesCached =
  (): Promise<ManagedMetadataResult> => {
    if (!managedMetadataCache) {
      managedMetadataCache = loadManagedMetadataTagTrees().catch((error) => {
        managedMetadataCache = null;
        throw error;
      });
    }
    return managedMetadataCache;
  };

// Find a tree node by taxonomy term id.
const findTermInTree = (nodes: TreeNode[], termId: string): TreeNode | null => {
  for (const node of nodes) {
    if (areTermIdsEqual(String(node.key), termId)) return node;
    if (node.children?.length) {
      const match = findTermInTree(node.children, termId);
      if (match) return match;
    }
  }
  return null;
};

// Resolve the display label for a selected term id.
const findTermLabelById = (nodes: TreeNode[], termId: string): string => {
  for (const node of nodes) {
    if (areTermIdsEqual(String(node.key), termId)) {
      return String(node.label || node.data?.label || "");
    }
    if (node.children?.length) {
      const childLabel = findTermLabelById(node.children, termId);
      if (childLabel) return childLabel;
    }
  }
  return "";
};

// Build upload-ready taxonomy tag payload from selected term.
const buildTaxonomyTagPayload = (
  termId: string,
  category: TaxonomyCategory,
  trees: Record<TaxonomyCategory, TreeNode[]>,
  fields: Record<TaxonomyCategory, string>,
): ITaxonomyTag | null => {
  const node = findTermInTree(trees[category] || [], termId);
  if (!node?.data || !fields[category]) return null;

  return {
    termId: String(node.key),
    label: node.data.label || String(node.label),
    fieldInternalName: fields[category],
    category,
  };
};

// Build taxonomy tag payloads from multiple selected term ids.
const buildTaxonomyTagPayloads = (
  termIds: string[],
  category: TaxonomyCategory,
  trees: Record<TaxonomyCategory, TreeNode[]>,
  fields: Record<TaxonomyCategory, string>,
): ITaxonomyTag[] =>
  termIds
    .map((termId) => {
      const tag = buildTaxonomyTagPayload(termId, category, trees, fields);
      if (tag) return tag;

      const fallbackLabel = findTermLabelById(
        trees[category] || [],
        termId,
      );
      if (!fields[category]) return null;

      return {
        termId,
        label: fallbackLabel || termId,
        fieldInternalName: fields[category],
        category,
      };
    })
    .filter((tag): tag is ITaxonomyTag => tag !== null);

// Find a taxonomy node by its displayed label.
const findTermNodeByLabel = (
  nodes: TreeNode[],
  label: string,
): TreeNode | null => {
  const normalizedLabel = normalizeTextForMatching(label);

  for (const node of nodes) {
    const nodeLabel = String(node.data?.label || node.label || "");
    if (normalizeTextForMatching(nodeLabel) === normalizedLabel) return node;

    if (node.children?.length) {
      const childMatch = findTermNodeByLabel(node.children, label);
      if (childMatch) return childMatch;
    }
  }

  return null;
};

// Auto-map folder categories to matching terms from each category's own MMS field.
// Uses Asset Management / Legal / Servicing fields (no shared "Tags" column required).
const loadAutomaticFolderTags = async (): Promise<
  Partial<Record<TaxonomyCategory, ITaxonomyTag>>
> => {
  const { trees, fields } = await loadManagedMetadataTagTreesCached();
  const tags: Partial<Record<TaxonomyCategory, ITaxonomyTag>> = {};

  for (const category of TAXONOMY_CATEGORIES) {
    const fieldInternalName = fields[category];
    if (!fieldInternalName) continue;

    const term = findTermNodeByLabel(trees[category] || [], category);
    const termId = String(term?.key || "");
    if (!term || !termId) continue;

    tags[category] = {
      termId,
      label: String(term.data?.label || term.label || category),
      fieldInternalName,
      category,
    };
  }

  return tags;
};

type AutomaticFolderTagsResult = Awaited<
  ReturnType<typeof loadAutomaticFolderTags>
>;

let automaticFolderTagsCache: Promise<AutomaticFolderTagsResult> | null = null;

const loadAutomaticFolderTagsCached =
  (): Promise<AutomaticFolderTagsResult> => {
    if (!automaticFolderTagsCache) {
      automaticFolderTagsCache = loadAutomaticFolderTags().catch((error) => {
        automaticFolderTagsCache = null;
        throw error;
      });
    }
    return automaticFolderTagsCache;
  };

// Convert a selected term into SharePoint update wire format.
const formatTaxonomyFieldWireValue = (
  label: string,
  termId: string,
): string => {
  const termGuid = termId.replace(/[{}]/g, "").trim();
  return `${label}|${termGuid}`;
};

// Extract any field update failures from validateUpdate response.
const extractValidateUpdateFailures = (result: any): any[] => {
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

// Apply one or more taxonomy values to a list item with fallback formats.
const applyTaxonomyTagsToListItem = async (
  itemId: number,
  tags: ITaxonomyTag[],
): Promise<void> => {
  if (!tags.length) return;

  const fieldInternalName = tags[0].fieldInternalName;
  if (!fieldInternalName) {
    throw new Error(`No SharePoint field mapped for ${tags[0].category}`);
  }

  const wireValues = tags.map((tag) =>
    formatTaxonomyFieldWireValue(tag.label, tag.termId),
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
          [
            {
              FieldName: fieldInternalName,
              FieldValue: fieldValue,
            },
          ],
          true,
        );

      const failures = extractValidateUpdateFailures(result);
      if (!failures.length) {
        return;
      }

      lastError =
        failures[0]?.ErrorMessage ||
        failures[0]?.Message ||
        lastError;
    } catch (error) {
      lastError = error instanceof Error ? error.message : String(error);
    }
  }

  throw new Error(lastError);
};

// Run async tasks with a fixed concurrency limit.
const runTasksWithConcurrency = async <T, R>(
  items: T[],
  concurrency: number,
  worker: (item: T) => Promise<R>,
): Promise<R[]> => {
  if (!items.length) return [];

  const results: R[] = new Array(items.length);
  let nextIndex = 0;

  const executeWorker = async (): Promise<void> => {
    while (nextIndex < items.length) {
      const currentIndex = nextIndex++;
      results[currentIndex] = await worker(items[currentIndex]);
    }
  };

  await Promise.all(
    Array.from({ length: Math.min(concurrency, items.length) }, executeWorker),
  );

  return results;
};

// Upload one file and apply sponsor + managed metadata when available.
const uploadFileWithMetadata = async (
  item: IUploadFileItem,
): Promise<IUploadResult> => {
  try {
    const result = await sp.web
      .getFolderByServerRelativePath(ensureServerRelativePath(item.folderPath))
      .files.add(item.fileName, item.file, true);

    const needsItemUpdate =
      (Number(item.sponsorId) || 0) > 0 || item.tags.length > 0;

    if (needsItemUpdate) {
      const fileItem: any = await result.file.listItemAllFields();
      const itemId = Number(fileItem.Id ?? fileItem.ID);

      if (!itemId) {
        throw new Error(`Could not resolve list item ID for ${item.fileName}`);
      }

      const sponsorId = Number(item.sponsorId) || 0;
      if (sponsorId > 0) {
        await sp.web.lists
          .getByTitle(listNames.loan)
          .items.getById(itemId)
          .update(buildSponsorLookupUpdatePayload(sponsorId));
      }

      if (item.tags.length) {
        await applyTaxonomyTagsToListItem(itemId, item.tags);
      }
    }

    return { fileName: item.fileName, success: true };
  } catch (error) {
    const folderNotFound = isSharePointFolderNotFoundError(error);
    return {
      fileName: item.fileName,
      success: false,
      folderNotFound,
      folderPath: item.folderPath,
      error: folderNotFound
        ? "Folder does not exist in SharePoint library"
        : error instanceof Error
          ? error.message
          : "Upload failed",
    };
  }
};

// Render taxonomy picker with multi-select tree.
const TaxonomyTagPicker = ({
  category,
  tree,
  value,
  displayLabels: displayLabelsProp,
  placeholder = "— select tag —",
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
            findTermLabelById(tree, termId) ||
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

  // Close panel when category is cleared / picker disabled so UI fully resets.
  useEffect(() => {
    if (disabled || !category) {
      overlayRef.current?.hide();
      setOverlayVisible(false);
      if (!value.length) {
        syncSelectionFromValue([]);
      }
    }
  }, [category, disabled, value.length, syncSelectionFromValue]);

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

  // Prefer controlled `value` so clearing parent state never leaves stale labels.
  const resolvedLabel =
    value.length === 0
      ? ""
      : value
          .map((termId) => findTermLabelById(tree, termId))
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
    const isSelected = currentTermIds.some((id) =>
      areTermIdsEqual(id, termId),
    );
    const nextIds = isSelected
      ? currentTermIds.filter((id) => !areTermIdsEqual(id, termId))
      : [...currentTermIds, termId];

    syncSelectionFromValue(
      nextIds,
      isSelected
        ? currentLabels.filter(
            (_, index) => !areTermIdsEqual(currentTermIds[index], termId),
          )
        : [...currentLabels, label],
    );
    onChange(nextIds);
  };

  const nodeTemplate = (node: TreeNode): React.ReactElement => {
    const termId = String(node.key);
    const label = String(node.label || node.data?.label || "");
    const isSelected = selectedTermIds.some((id) =>
      areTermIdsEqual(id, termId),
    );

    return (
      <span
        role="button"
        tabIndex={0}
        data-selected={isSelected ? "true" : "false"}
        className={`${styles.copyMoveNode} ${
          isSelected ? styles.copyMoveNodeSelected : ""
        }`}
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
        <i className={`pi pi-tag ${styles.copyMoveTagIcon}`} />
        <span className={styles.copyMoveNodeLabel} title={label}>
          {label}
        </span>
        {isSelected && (
          <i
            className={`pi pi-times ${styles.taxonomyTagRemoveIcon}`}
            title="Remove tag"
            aria-label={`Remove ${label}`}
          />
        )}
      </span>
    );
  };

  return (
    <>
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
            hasSelection ? styles.taxonomyTagValue : styles.pathPlaceholder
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
          } ${styles.pathPickerIcon}`}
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
              className={styles.copyMoveTree}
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
    </>
  );
};

// Pick icon class based on file extension.
const getFileIconClassName = (fileName: string): string => {
  const ext = fileName.split(".").pop()?.toLowerCase();
  switch (ext) {
    case "pdf":
      return "pi pi-file-pdf";
    case "doc":
    case "docx":
      return "pi pi-file-word";
    case "xls":
    case "xlsx":
      return "pi pi-file-excel";
    default:
      return "pi pi-file";
  }
};

interface IPathDropdownOption {
  label: string;
  value: string;
}

interface IUploadPathDropdownProps {
  value: string;
  options: IPathDropdownOption[];
  loanRootValues?: string[];
  loadedLoanRootValues?: string[];
  hasError: boolean;
  disabled: boolean;
  loadingSubfolders?: boolean;
  onChange: (pathKey: string) => void;
  onSearchChange?: (searchText: string) => void;
  onOpen?: (currentValue: string) => void;
  onRequestLoanSubfolders?: (loanRootPath: string) => void;
}

const UploadPathDropdown = ({
  value,
  options,
  loanRootValues = [],
  loadedLoanRootValues = [],
  hasError,
  disabled,
  loadingSubfolders = false,
  onChange,
  onSearchChange,
  onOpen,
  onRequestLoanSubfolders,
}: IUploadPathDropdownProps): React.ReactElement => {
  const wrapRef = useRef<HTMLDivElement>(null);
  const panelRef = useRef<HTMLDivElement>(null);
  const requestedLoanRootsRef = useRef<Set<string>>(new Set());
  const [isOpen, setIsOpen] = useState(false);
  const [filterText, setFilterText] = useState("");
  const [panelStyle, setPanelStyle] = useState<React.CSSProperties>({});

  const loanRootSet = useMemo(
    () => new Set(loanRootValues.map((path) => normalizeSharePointPath(path))),
    [loanRootValues],
  );

  const loadedLoanRootSet = useMemo(
    () =>
      new Set(loadedLoanRootValues.map((path) => normalizeSharePointPath(path))),
    [loadedLoanRootValues],
  );

  const selectedOption = useMemo(
    () => options.find((option) => option.value === value) || null,
    [options, value],
  );

  const filteredOptions = useMemo(() => {
    const query = filterText.trim().toLowerCase();
    if (!query) {
      return options;
    }
    return options.filter((option) =>
      option.label.toLowerCase().includes(query),
    );
  }, [options, filterText]);

  const updatePanelPosition = useCallback((): void => {
    const trigger = wrapRef.current;
    if (!trigger) return;
    const rect = trigger.getBoundingClientRect();
    setPanelStyle({
      position: "fixed",
      top: `${Math.round(rect.bottom + 4)}px`,
      left: `${Math.round(rect.left)}px`,
      width: `${Math.round(rect.width)}px`,
      zIndex: 1300,
    });
  }, []);

  const closePanel = useCallback((): void => {
    setIsOpen(false);
    setFilterText("");
    onSearchChange?.("");
  }, [onSearchChange]);

  const openPanel = useCallback((): void => {
    if (disabled) return;
    updatePanelPosition();
    setIsOpen(true);
    onOpen?.(value);
  }, [disabled, updatePanelPosition, onOpen, value]);

  useEffect(() => {
    if (!isOpen) return;

    const onDocumentMouseDown = (event: MouseEvent): void => {
      const target = event.target as Node | null;
      if (
        wrapRef.current?.contains(target) ||
        panelRef.current?.contains(target)
      ) {
        return;
      }
      closePanel();
    };

    const onWindowChange = (): void => updatePanelPosition();

    document.addEventListener("mousedown", onDocumentMouseDown);
    window.addEventListener("resize", onWindowChange);
    window.addEventListener("scroll", onWindowChange, true);
    return () => {
      document.removeEventListener("mousedown", onDocumentMouseDown);
      window.removeEventListener("resize", onWindowChange);
      window.removeEventListener("scroll", onWindowChange, true);
    };
  }, [isOpen, closePanel, updatePanelPosition]);

  const handleFilterChange = (nextFilter: string): void => {
    setFilterText(nextFilter);
    onSearchChange?.(nextFilter);
  };

  const handleSelect = (pathKey: string): void => {
    const normalized = normalizeSharePointPath(pathKey);
    const isLoanRoot = loanRootSet.has(normalized);
    const loanLabel =
      options.find((option) => option.value === normalized)?.label || "";
    const alreadyLoaded = loadedLoanRootSet.has(normalized);

    // First click on a loan# loads real SharePoint subfolders and keeps panel open.
    if (
      isLoanRoot &&
      !alreadyLoaded &&
      !requestedLoanRootsRef.current.has(normalized)
    ) {
      requestedLoanRootsRef.current.add(normalized);
      setFilterText(loanLabel);
      onRequestLoanSubfolders?.(normalized);
      onSearchChange?.(loanLabel);
      return;
    }

    onChange(pathKey);
    closePanel();
  };

  return (
    <div ref={wrapRef} className={styles.pathDropdownWrap}>
      <button
        type="button"
        className={`${styles.pathDropdownTrigger} ${
          hasError ? styles.pathDropdownError : ""
        } ${isOpen ? styles.pathDropdownTriggerOpen : ""}`}
        disabled={disabled || !options.length}
        aria-haspopup="listbox"
        aria-expanded={isOpen}
        onClick={() => (isOpen ? closePanel() : openPanel())}
      >
        <span
          className={
            selectedOption
              ? styles.pathDropdownValue
              : styles.pathDropdownPlaceholder
          }
          title={selectedOption?.label}
        >
          {selectedOption?.label || "Select folder path"}
        </span>
        <i className={`pi ${isOpen ? "pi-chevron-up" : "pi-chevron-down"}`} />
      </button>

      {isOpen &&
        createPortal(
          <div
            ref={panelRef}
            className={styles.pathDropdownPanel}
            style={panelStyle}
            role="listbox"
          >
            <div className={styles.pathDropdownSearch}>
              <i className="pi pi-search" />
              <InputText
                value={filterText}
                placeholder="Search path..."
                className={styles.pathDropdownSearchInput}
                autoFocus
                onChange={(event) =>
                  handleFilterChange(String(event.target.value || ""))
                }
                onKeyDown={(event) => {
                  if (event.key === "Escape") {
                    event.preventDefault();
                    closePanel();
                  }
                }}
              />
              {!!filterText && (
                <button
                  type="button"
                  className={styles.pathDropdownSearchClear}
                  aria-label="Clear search"
                  onClick={() => handleFilterChange("")}
                >
                  <i className="pi pi-times" />
                </button>
              )}
            </div>

            <div className={styles.pathDropdownList}>
              {loadingSubfolders && (
                <div className={styles.pathDropdownStatus}>
                  <i className="pi pi-spin pi-spinner" />
                  Loading SharePoint folders...
                </div>
              )}
              {!filteredOptions.length && !loadingSubfolders && (
                <div className={styles.pathDropdownStatus}>
                  {filterText.trim()
                    ? "No matching paths"
                    : "No folders available"}
                </div>
              )}
              {filteredOptions.map((option) => {
                const isSelected = option.value === value;
                const isLoanRoot = loanRootSet.has(
                  normalizeSharePointPath(option.value),
                );
                return (
                  <button
                    key={option.value}
                    type="button"
                    className={`${styles.pathDropdownOption} ${
                      isSelected ? styles.pathDropdownOptionSelected : ""
                    }`}
                    title={option.label}
                    onClick={() => handleSelect(option.value)}
                  >
                    <span className={styles.pathDropdownItem}>
                      {option.label}
                      {isLoanRoot &&
                      !loadedLoanRootSet.has(
                        normalizeSharePointPath(option.value),
                      )
                        ? "  ›"
                        : ""}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>,
          document.body,
        )}
    </div>
  );
};

// Build a unique id for temporary upload items.
const createTemporaryUploadId = (): string =>
  `${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;

interface IFolderStructureNode {
  name: string;
  children?: IFolderStructureNode[];
}

type BulkUploadPathMode = "same" | "different";

const PATH_MODE_OPTIONS: {
  value: BulkUploadPathMode;
  title: string;
  description: string;
  example: string;
  icon: string;
}[] = [
  {
    value: "same",
    title: "Multiple Loans, Same Path",
    description:
      "Upload multiple files to same sub folder within their respective loan# folders. Loan number is read from each file name.",
    example: "[Loan#]/Asset Management/Inspections + Enviro Reports",
    icon: "pi pi-copy",
  },
  {
    value: "different",
    title: "Different Path",
    description:
      "Specify a destination for each file",
    example: "Per-file folder mapping",
    icon: "pi pi-sitemap",
  },
];

const buildFolderStructureTreeNodes = (
  nodes: IFolderStructureNode[],
  parentPath = "",
): TreeNode[] =>
  nodes.map((node) => {
    const relativePath = parentPath ? `${parentPath}/${node.name}` : node.name;
    const childNodes = node.children?.length
      ? buildFolderStructureTreeNodes(node.children, relativePath)
      : undefined;

    return {
      key: relativePath,
      label: node.name,
      data: { relativePath },
      children: childNodes,
      icon: childNodes?.length ? "pi pi-folder" : "pi pi-folder-open",
    };
  });

const findFolderStructureNode = (
  nodes: TreeNode[],
  key: string,
): TreeNode | undefined => {
  for (const node of nodes) {
    if (String(node.key) === key) {
      return node;
    }

    if (node.children?.length) {
      const match = findFolderStructureNode(node.children, key);
      if (match) {
        return match;
      }
    }
  }

  return undefined;
};

const SamePathFolderNodeTemplate = ({
  node,
  expanded,
  isSelected,
}: {
  node: TreeNode;
  expanded: boolean;
  isSelected: boolean;
}): React.ReactElement => (
  <span
    className={`${styles.samePathFolderNode} ${
      isSelected ? styles.copyMoveNodeSelected : ""
    }`}
  >
    <i
      className={`pi ${
        expanded ? "pi-folder-open" : "pi-folder"
      } ${styles.copyMoveTagIcon}`}
    />
    <span className={styles.copyMoveNodeLabel} title={String(node.label || "")}>
      {node.label}
    </span>
  </span>
);

const formatSamePathDisplayLabel = (
  loanNumber: string,
  structureRelativePath: string,
): string => `${loanNumber}/${structureRelativePath}`;

const formatSamePathFromFolderPath = (
  folderPath: string,
  loanFolders: ILoanFolder[],
): string => {
  if (!folderPath) return "";
  const normalized = normalizeSharePointPath(folderPath);
  const loan = loanFolders.find(
    (folder) =>
      areSharePointPathsEqual(normalized, folder.fileRef) ||
      normalized.startsWith(`${normalizeSharePointPath(folder.fileRef)}/`),
  );

  if (!loan) return formatFolderPathLabel(folderPath, loanFolders);

  const relative = normalized
    .slice(normalizeSharePointPath(loan.fileRef).length)
    .replace(/^\//, "");
  return relative ? `${loan.name}/${relative}` : loan.name;
};

type SamePathFileIssue =
  | "loan_not_in_backend"
  | "missing_loan_number"
  | "missing_folder_selection"
  | "unresolved_path"
  | "folder_not_in_sharepoint";

const getSamePathFileIssue = (
  item: IUploadFileItem,
  loanFolders: ILoanFolder[],
  samePathFolderKey: string,
  invalidFolderPathFileIds: string[] = [],
): SamePathFileIssue | null => {
  if (invalidFolderPathFileIds.includes(item.id)) {
    return "folder_not_in_sharepoint";
  }

  const loanNumber = parseLoanNumberFromFileName(item.file.name, loanFolders);
  if (!loanNumber) {
    const candidate = extractLoanNumberCandidateFromFileName(item.file.name);
    return candidate ? "loan_not_in_backend" : "missing_loan_number";
  }
  if (!samePathFolderKey) return "missing_folder_selection";
  if (!item.folderPath) return "unresolved_path";
  return null;
};

const getSamePathFileIssueMessage = (
  issue: SamePathFileIssue,
  loanNumber: string,
  samePathFolderKey: string,
  folderPath = "",
  loanFolders: ILoanFolder[] = [],
  fileName = "",
): string => {
  const candidate =
    loanNumber || extractLoanNumberCandidateFromFileName(fileName);

  switch (issue) {
    case "loan_not_in_backend":
      return candidate
        ? `Loan number "${candidate}" does not exist in SharePoint. Please use a loan number from the library.`
        : "Loan number from the file name does not exist in SharePoint.";
    case "missing_loan_number":
      return "File name must start with a loan number, then a space, hyphen, or underscore (e.g. 3000101_Appraisal.pdf).";
    case "missing_folder_selection":
      return "Select a folder path from the folder structure (e.g. Asset Management → Underwriting).";
    case "unresolved_path":
      return candidate && samePathFolderKey
        ? `Could not resolve path for loan ${candidate}. Verify the loan folder exists in SharePoint.`
        : "Could not resolve folder path for this file.";
    case "folder_not_in_sharepoint":
      return candidate && samePathFolderKey
        ? `Subfolder does not exist under loan ${candidate}: ${formatSamePathDisplayLabel(candidate, samePathFolderKey)}. Create this folder in SharePoint and try again.`
        : folderPath
          ? `Subfolder does not exist: ${formatSamePathFromFolderPath(folderPath, loanFolders)}. Create this folder in SharePoint and try again.`
          : "Selected subfolder does not exist under this loan number in SharePoint. Please create the folder and try again.";
    default:
      return "Folder path could not be resolved.";
  }
};

const resolveSamePathDestination = (
  loanNumber: string,
  structureRelativePath: string,
  folders: ILoanFolder[],
  relativePaths: string[] = [],
): { folderPath: string; pathKey: string; sponsorId: number | null } | null => {
  const loanFolder = folders.find((folder) => folder.name === loanNumber);
  if (!loanFolder || !structureRelativePath) return null;

  const exactFolderPath = normalizeSharePointPath(
    `${loanFolder.fileRef}/${structureRelativePath}`,
  );
  const targetHint = normalizeTextForMatching(structureRelativePath);
  const loanRootPath = normalizeSharePointPath(loanFolder.fileRef);
  const loanPathOptions = buildPathOptionsForLoan(loanFolder, relativePaths);

  const matchedOption =
    loanPathOptions.find((option) =>
      areSharePointPathsEqual(option.folderPath, exactFolderPath),
    ) ||
    loanPathOptions.find((option) => {
      const relativePath = normalizeSharePointPath(option.folderPath)
        .slice(loanRootPath.length)
        .replace(/^\//, "");
      return (
        !!relativePath &&
        normalizeTextForMatching(relativePath) === targetHint
      );
    });

  const folderPath = matchedOption?.folderPath || exactFolderPath;

  return {
    folderPath,
    pathKey: folderPath,
    sponsorId: loanFolder.sponsorId ?? null,
  };
};

const createSamePathUploadQueueItem = (
  file: File,
  structureRelativePath: string,
  folders: ILoanFolder[],
  automaticFolderTags: Partial<Record<TaxonomyCategory, ITaxonomyTag>>,
  relativePaths: string[] = [],
): IUploadFileItem => {
  // Keep original file name; separators only help parse loan# for path selection.
  const loanNumber = parseLoanNumberFromFileName(file.name, folders);

  if (!structureRelativePath || !loanNumber) {
    return {
      id: createTemporaryUploadId(),
      file,
      fileName: file.name,
      pathKey: "",
      folderPath: "",
      sponsorId: loanNumber
        ? folders.find((folder) => folder.name === loanNumber)?.sponsorId ??
          null
        : null,
      tagCategory: null,
      tags: [],
      pathVerified: false,
    };
  }

  const destination = resolveSamePathDestination(
    loanNumber,
    structureRelativePath,
    folders,
    relativePaths,
  );

  if (!destination) {
    return {
      id: createTemporaryUploadId(),
      file,
      fileName: file.name,
      pathKey: "",
      folderPath: "",
      sponsorId: null,
      tagCategory: null,
      tags: [],
      pathVerified: false,
    };
  }

  const tagCategory = determineTagCategoryFromFolderPath(destination.folderPath);
  const automaticTag = tagCategory
    ? automaticFolderTags[tagCategory]
    : undefined;

  return {
    id: createTemporaryUploadId(),
    file,
    fileName: file.name,
    pathKey: destination.pathKey,
    folderPath: destination.folderPath,
    sponsorId: destination.sponsorId,
    tagCategory,
    tags: automaticTag ? [{ ...automaticTag }] : [],
    pathVerified: false,
  };
};

const remapSamePathUploadItems = (
  files: IUploadFileItem[],
  structureRelativePath: string,
  folders: ILoanFolder[],
  automaticFolderTags: Partial<Record<TaxonomyCategory, ITaxonomyTag>>,
  relativePaths: string[] = [],
): IUploadFileItem[] => {
  if (!structureRelativePath) {
    return files.map((item) => {
      const loanNumber = parseLoanNumberFromFileName(item.file.name, folders);
      return {
        ...item,
        fileName: item.file.name,
        pathKey: "",
        folderPath: "",
        sponsorId: loanNumber
          ? folders.find((folder) => folder.name === loanNumber)?.sponsorId ??
            null
          : null,
        tagCategory: null,
        tags: [],
        pathVerified: false,
      };
    });
  }

  return files.map((item) => {
    const loanNumber = parseLoanNumberFromFileName(item.file.name, folders);

    if (!loanNumber) {
      return {
        ...item,
        fileName: item.file.name,
        pathKey: "",
        folderPath: "",
        sponsorId: null,
        tagCategory: null,
        tags: [],
        pathVerified: false,
      };
    }

    const destination = resolveSamePathDestination(
      loanNumber,
      structureRelativePath,
      folders,
      relativePaths,
    );

    if (!destination) {
      return {
        ...item,
        fileName: item.file.name,
        pathKey: "",
        folderPath: "",
        sponsorId: null,
        tagCategory: null,
        tags: [],
        pathVerified: false,
      };
    }

    const tagCategory = determineTagCategoryFromFolderPath(destination.folderPath);
    const automaticTag = tagCategory
      ? automaticFolderTags[tagCategory]
      : undefined;

    return {
      ...item,
      fileName: item.file.name,
      pathKey: destination.pathKey,
      folderPath: destination.folderPath,
      sponsorId: destination.sponsorId,
      tagCategory,
      tags: automaticTag ? [{ ...automaticTag }] : [],
      pathVerified: false,
    };
  });
};

const BulkUpload = (): React.ReactElement => {
  const [activeStep, setActiveStep] = useState(1);
  const [loader, setLoader] = useState(true);
  const [submitting, setSubmitting] = useState(false);
  const [verifyingPaths, setVerifyingPaths] = useState(false);
  const [uploadProgress, setUploadProgress] = useState<IUploadProgress | null>(
    null,
  );
  const [loanFolders, setLoanFolders] = useState<ILoanFolder[]>([]);
  const [pathOptionsReady, setPathOptionsReady] = useState(false);
  const [pathDropdownOptions, setPathDropdownOptions] = useState<
    IPathDropdownOption[]
  >([]);
  const [loadingPathSubfolders, setLoadingPathSubfolders] = useState(false);
  const [loadedLoanRootPaths, setLoadedLoanRootPaths] = useState<string[]>([]);
  const loanSubfolderCacheRef = useRef<Map<string, IPathDropdownOption[]>>(
    new Map(),
  );
  const loanSubfolderLoadingRef = useRef<Set<string>>(new Set());
  const pathSearchDebounceRef = useRef<number | null>(null);
  const [tagTrees, setTagTrees] = useState<Record<TaxonomyCategory, TreeNode[]>>(
    {} as Record<TaxonomyCategory, TreeNode[]>,
  );
  const [tagFields, setTagFields] = useState<Record<TaxonomyCategory, string>>(
    {} as Record<TaxonomyCategory, string>,
  );
  const [automaticFolderTags, setAutomaticFolderTags] = useState<
    Partial<Record<TaxonomyCategory, ITaxonomyTag>>
  >({});
  const [metadataLoading, setMetadataLoading] = useState(true);
  const [uploadFiles, setUploadFiles] = useState<IUploadFileItem[]>([]);
  const [bulkTagCategory, setBulkTagCategory] =
    useState<TaxonomyCategory | null>(null);
  const [bulkTagTermIds, setBulkTagTermIds] = useState<string[]>([]);
  const [bulkTagPickerResetKey, setBulkTagPickerResetKey] = useState(0);
  const [isDragOver, setIsDragOver] = useState(false);
  const [pathErrorFileIds, setPathErrorFileIds] = useState<string[]>([]);
  const [duplicatePathFileIds, setDuplicatePathFileIds] = useState<string[]>(
    [],
  );
  const [invalidFolderPathFileIds, setInvalidFolderPathFileIds] = useState<
    string[]
  >([]);
  const [uploadPathMode, setUploadPathMode] =
    useState<BulkUploadPathMode | null>(null);
  const [samePathFolderKey, setSamePathFolderKey] = useState("");
  const [samePathExpandedKeys, setSamePathExpandedKeys] = useState<
    Record<string, boolean>
  >({});
  const fileInputRef = useRef<HTMLInputElement>(null);
  const isMountedRef = useRef(true);
  const tagFieldsRef = useRef(tagFields);
  const tagTreesRef = useRef(tagTrees);
  const fileGridScrollRef = useRef<HTMLDivElement>(null);

  tagFieldsRef.current = tagFields;
  tagTreesRef.current = tagTrees;

  const structureRelativePaths = useMemo(
    () =>
      flattenFolderStructureRelativePaths(
        folderStructure as IFolderStructureNode[],
      ),
    [],
  );

  // Different Path: SharePoint loan numbers only; real SP subfolders load on demand.
  useEffect(() => {
    setPathDropdownOptions(buildLoanRootDropdownOptions(loanFolders));
    loanSubfolderCacheRef.current = new Map();
    loanSubfolderLoadingRef.current = new Set();
    setLoadedLoanRootPaths([]);
  }, [loanFolders]);

  const mergePathDropdownOptions = useCallback(
    (extraOptions: IPathDropdownOption[]): void => {
      setPathDropdownOptions((previous) => {
        const byValue = new Map(
          previous.map((option) => [option.value, option] as const),
        );
        for (const option of extraOptions) {
          byValue.set(option.value, option);
        }
        return Array.from(byValue.values()).sort((left, right) =>
          left.label.localeCompare(right.label, undefined, {
            sensitivity: "base",
          }),
        );
      });
    },
    [],
  );

  // Load real SharePoint folders under selected/matched loans only (scoped = no 21k threshold).
  const ensureLoanSubfoldersFromSharePoint = useCallback(
    async (loans: ILoanFolder[]): Promise<void> => {
      const uniqueLoans = loans.filter(
        (loan, index, list) =>
          !!loan?.name &&
          list.findIndex((item) => item.name === loan.name) === index,
      );
      if (!uniqueLoans.length) return;

      for (const loan of uniqueLoans) {
        const cached = loanSubfolderCacheRef.current.get(loan.name);
        if (cached) {
          mergePathDropdownOptions(cached);
        }
      }

      const loansToLoad = uniqueLoans.filter(
        (loan) =>
          !loanSubfolderCacheRef.current.has(loan.name) &&
          !loanSubfolderLoadingRef.current.has(loan.name),
      );
      if (!loansToLoad.length) return;

      setLoadingPathSubfolders(true);
      try {
        await Promise.all(
          loansToLoad.map(async (loan) => {
            loanSubfolderLoadingRef.current.add(loan.name);
            try {
              const subfolders =
                await loadSharePointSubfolderOptionsForLoan(loan);
              loanSubfolderCacheRef.current.set(loan.name, subfolders);
              if (isMountedRef.current) {
                mergePathDropdownOptions(subfolders);
                setLoadedLoanRootPaths((previous) => {
                  const root = normalizeSharePointPath(loan.fileRef);
                  return previous.includes(root)
                    ? previous
                    : [...previous, root];
                });
              }
            } catch (error) {
              console.error(
                `Failed to load SharePoint folders for ${loan.name}:`,
                error,
              );
              // Cache empty so we do not hammer SharePoint on every click.
              loanSubfolderCacheRef.current.set(loan.name, []);
              if (isMountedRef.current) {
                setLoadedLoanRootPaths((previous) => {
                  const root = normalizeSharePointPath(loan.fileRef);
                  return previous.includes(root)
                    ? previous
                    : [...previous, root];
                });
              }
            } finally {
              loanSubfolderLoadingRef.current.delete(loan.name);
            }
          }),
        );
      } finally {
        if (isMountedRef.current) {
          setLoadingPathSubfolders(loanSubfolderLoadingRef.current.size > 0);
        }
      }
    },
    [mergePathDropdownOptions],
  );

  const handlePathDropdownSearchChange = useCallback(
    (searchText: string): void => {
      if (pathSearchDebounceRef.current) {
        window.clearTimeout(pathSearchDebounceRef.current);
      }
      const query = searchText.trim().toLowerCase();
      if (!query) return;

      pathSearchDebounceRef.current = window.setTimeout(() => {
        const matchedLoans = loanFolders
          .filter((loan) => loan.name.toLowerCase().includes(query))
          .slice(0, 5);
        void ensureLoanSubfoldersFromSharePoint(matchedLoans);
      }, 200);
    },
    [loanFolders, ensureLoanSubfoldersFromSharePoint],
  );

  const handlePathDropdownOpen = useCallback(
    (currentValue: string): void => {
      const loan = currentValue
        ? findLoanFolderForPath(currentValue, loanFolders)
        : undefined;
      if (loan) {
        void ensureLoanSubfoldersFromSharePoint([loan]);
      }
    },
    [loanFolders, ensureLoanSubfoldersFromSharePoint],
  );

  const handleRequestLoanSubfolders = useCallback(
    (loanRootPath: string): void => {
      const loan = findLoanFolderForPath(loanRootPath, loanFolders);
      if (loan) {
        void ensureLoanSubfoldersFromSharePoint([loan]);
      }
    },
    [loanFolders, ensureLoanSubfoldersFromSharePoint],
  );

  const loanRootDropdownValues = useMemo(
    () => buildLoanRootDropdownOptions(loanFolders).map((option) => option.value),
    [loanFolders],
  );

  const folderStructureTree = useMemo(
    () => buildFolderStructureTreeNodes(folderStructure as IFolderStructureNode[]),
    [],
  );

  const samePathUploadPreview = useMemo(() => {
    if (!samePathFolderKey) return "";
    return `*/${samePathFolderKey}`;
  }, [samePathFolderKey]);

  const samePathSelectionKeys = useMemo<string | null>(
    () => samePathFolderKey || null,
    [samePathFolderKey],
  );

  const renderSamePathFolderNode = useCallback(
    (node: TreeNode, options: { expanded: boolean }) => (
      <SamePathFolderNodeTemplate
        node={node}
        expanded={options.expanded}
        isSelected={samePathFolderKey === String(node.key)}
      />
    ),
    [samePathFolderKey],
  );

  const handleSamePathToggle = useCallback(
    (event: { value: Record<string, boolean> }) => {
      setSamePathExpandedKeys(event.value);
    },
    [],
  );

  // Load loan folders first so slow taxonomy APIs do not block the whole tab.
  const initializeBulkUploadData = useCallback(async (): Promise<void> => {
    try {
      setLoader(true);
      const list = sp.web.lists.getByTitle(listNames.loan);
      const rootFolder = await withSharePointRetry(() => list.rootFolder());

      const response: any = await withSharePointRetry(() =>
        list.renderListDataAsStream({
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
              <FieldRef Name="${loanLibraryFields.sponsorName}" />
            </ViewFields>
            <RowLimit>2000</RowLimit>
          </View>
        `,
          FolderServerRelativeUrl: rootFolder.ServerRelativeUrl,
        }),
      );

      const folders: ILoanFolder[] = (response.Row || [])
        .map((item: any) => ({
          name: String(item.FileLeafRef || "").trim(),
          fileRef: normalizeSharePointPath(String(item.FileRef || "")),
          sponsorId: parseLoanSponsorLookup(item).id || null,
        }))
        .filter(
          (folder: ILoanFolder) =>
            !!folder.name &&
            !!folder.fileRef &&
            !shouldSkipFolderName(folder.name),
        );

      if (!isMountedRef.current) return;
      setLoanFolders(folders);
      setPathOptionsReady(true);
      setLoader(false);

      // Metadata is needed only after files are mapped, so load it in parallel
      // without keeping the initial page loader visible.
      setMetadataLoading(true);
      const [metadataResult, automaticTagsResult] = await Promise.all([
        loadManagedMetadataTagTreesCached()
          .then((metadata) => ({ metadata, error: null as unknown }))
          .catch((error: unknown) => ({ metadata: null, error })),
        loadAutomaticFolderTagsCached()
          .then((tags) => ({ tags, error: null as unknown }))
          .catch((error: unknown) => ({
            tags: {} as Partial<Record<TaxonomyCategory, ITaxonomyTag>>,
            error,
          })),
      ]);

      if (!isMountedRef.current) return;
      if (metadataResult.metadata) {
        setTagTrees(metadataResult.metadata.trees);
        setTagFields(metadataResult.metadata.fields);
      } else {
        console.error("loadManagedMetadata error:", metadataResult.error);
      }

      setAutomaticFolderTags(automaticTagsResult.tags);
      if (automaticTagsResult.error) {
        console.error(
          "loadAutomaticFolderTags error:",
          automaticTagsResult.error,
        );
      }
      setMetadataLoading(false);
    } catch (error) {
      console.error("loadLoanFolders error:", error);
      if (isMountedRef.current) {
        toastFunc("error", "Error", "Failed to load loan folders");
        setPathOptionsReady(false);
        setMetadataLoading(false);
        setLoader(false);
      }
    } finally {
      if (isMountedRef.current) setLoader(false);
    }
  }, []);

  useEffect(() => {
    isMountedRef.current = true;
    void initializeBulkUploadData();
    return () => {
      isMountedRef.current = false;
    };
  }, [initializeBulkUploadData]);

  // Verify that a target folder path exists in SharePoint.
  const doesFolderPathExist = async (folderPath: string): Promise<boolean> => {
    const serverRelativePath = ensureServerRelativePath(folderPath);
    if (!serverRelativePath) return false;

    try {
      const folder: any = await sp.web
        .getFolderByServerRelativePath(serverRelativePath)
        .select("Exists", "ServerRelativeUrl")();
      return (
        folder?.Exists !== false &&
        !!String(folder?.ServerRelativeUrl || "").trim()
      );
    } catch {
      return false;
    }
  };

  // Different Path: no automatic path from file name — user selects path only.
  // Loan number + subfolder come from the selected path for upload.
  const createUploadQueueItem = (file: File): IUploadFileItem => {
    return {
      id: createTemporaryUploadId(),
      file,
      fileName: file.name,
      pathKey: "",
      folderPath: "",
      sponsorId: null,
      tagCategory: null,
      tags: [],
      pathVerified: false,
    };
  };

  // Files
  // Add files with count limits and path auto-suggestions.
  const addFilesToUploadQueue = (files: File[]): void => {
    if (!files.length) return;

    if (uploadPathMode === "same") {
      if (!loanFolders.length) {
        toastFunc(
          "warn",
          "Warning",
          "Loan folders are still loading. Please wait and try again.",
        );
        return;
      }
    } else if (!pathOptionsReady || !loanFolders.length) {
      toastFunc(
        "warn",
        "Warning",
        "Folder paths are still loading. Please wait and try again.",
      );
      return;
    }

    if (metadataLoading) {
      toastFunc(
        "info",
        "Please wait",
        "Managed metadata is still loading.",
      );
      return;
    }

    const remaining = MAX_FILES - uploadFiles.length;
    if (remaining <= 0) {
      toastFunc("warn", "Warning", `Maximum ${MAX_FILES} files allowed`);
      return;
    }

    const toAdd = files.slice(0, remaining);
    if (files.length > remaining) {
      toastFunc(
        "warn",
        "Warning",
        `Only ${remaining} more file(s) can be added`,
      );
    }

    const accepted: IUploadFileItem[] = [];
    const duplicateNames: string[] = [];

    toAdd.forEach((file) => {
      const item =
        uploadPathMode === "same"
          ? createSamePathUploadQueueItem(
              file,
              samePathFolderKey,
              loanFolders,
              automaticFolderTags,
              structureRelativePaths,
            )
          : createUploadQueueItem(file);

      const conflictsExisting = uploadFiles.some((existing) =>
        isSameFileSamePath(existing, item),
      );
      const conflictsAccepted = accepted.some((existing) =>
        isSameFileSamePath(existing, item),
      );

      if (item.folderPath && (conflictsExisting || conflictsAccepted)) {
        duplicateNames.push(file.name);
        return;
      }

      accepted.push(item);
    });

    if (duplicateNames.length) {
      const preview = Array.from(new Set(duplicateNames))
        .slice(0, 3)
        .map((name) => `"${name}"`)
        .join(", ");
      toastFunc(
        "warn",
        "Duplicate file path",
        duplicateNames.length === 1
          ? `${preview} is already mapped to the same folder path.`
          : `${duplicateNames.length} file(s) skipped — already mapped to the same folder path: ${preview}.`,
      );
    }

    if (!accepted.length) return;

    setUploadFiles((prev) => {
      const combined = [...prev, ...accepted];
      if (uploadPathMode === "same" && samePathFolderKey) {
        // Validate loan# + selected subfolder immediately for newly added files.
        window.setTimeout(() => {
          void (async () => {
            const mappedFiles = combined.filter((item) => !!item.folderPath);
            if (!mappedFiles.length) return;

            setVerifyingPaths(true);
            try {
              const uniquePaths = Array.from(
                new Set(
                  mappedFiles
                    .map((item) => ensureServerRelativePath(item.folderPath))
                    .filter((path) => !!path),
                ),
              );

              const pathResults = await Promise.all(
                uniquePaths.map(async (path) => ({
                  path,
                  verified: await doesFolderPathExist(path),
                })),
              );

              if (!isMountedRef.current) return;

              const failedPaths = pathResults
                .filter((result) => !result.verified)
                .map((result) => result.path);
              const verifiedMap = new Map(
                pathResults.map((result) => [result.path, result.verified]),
              );

              setUploadFiles((current) =>
                current.map((item) => {
                  const normalizedPath = ensureServerRelativePath(
                    item.folderPath,
                  );
                  return {
                    ...item,
                    pathVerified: normalizedPath
                      ? !!verifiedMap.get(normalizedPath)
                      : item.pathVerified,
                  };
                }),
              );

              setInvalidFolderPathFileIds(
                mappedFiles
                  .filter((item) => {
                    const normalizedPath = ensureServerRelativePath(
                      item.folderPath,
                    );
                    return (
                      normalizedPath && failedPaths.includes(normalizedPath)
                    );
                  })
                  .map((item) => item.id),
              );

              if (failedPaths.length) {
                const labels = Array.from(
                  new Set(
                    failedPaths.map((folderPath) =>
                      formatSamePathFromFolderPath(folderPath, loanFolders),
                    ),
                  ),
                ).slice(0, 5);

                toastFunc(
                  "error",
                  "Folder does not exist",
                  labels.length === 1
                    ? `Subfolder does not exist under this loan number: ${labels[0]}. Create this folder in SharePoint and try again.`
                    : `These loan subfolders do not exist in SharePoint: ${labels.join(", ")}. Please create the folders and try again.`,
                );
              }
            } finally {
              if (isMountedRef.current) {
                setVerifyingPaths(false);
              }
            }
          })();
        }, 0);
      }
      return combined;
    });
    setDuplicatePathFileIds([]);
  };

  // Handle file input selection events.
  const handleFileSelect = (e: React.ChangeEvent<HTMLInputElement>): void => {
    if (e.target.files?.length) {
      addFilesToUploadQueue(Array.from(e.target.files));
    }
    e.target.value = "";
  };

  // Handle drag-drop file upload area events.
  const handleDrop = (e: React.DragEvent<HTMLDivElement>): void => {
    e.preventDefault();
    setIsDragOver(false);
    if (e.dataTransfer.files?.length) {
      addFilesToUploadQueue(Array.from(e.dataTransfer.files));
    }
  };

  // Path
  // Update file path mapping and reset path verification.
  const updateUploadDestination = (id: string, pathKey: string): void => {
    const option = resolvePathOption(
      pathKey,
      loanFolders,
      structureRelativePaths,
    );
    const folderPath = normalizeSharePointPath(
      option?.folderPath || pathKey || "",
    );
    const current = uploadFiles.find((item) => item.id === id);
    const nextPathKey = option?.key || folderPath;

    if (
      current &&
      folderPath &&
      uploadFiles.some(
        (item) =>
          item.id !== id &&
          isSameFileSamePath(item, {
            fileName: current.fileName,
            folderPath,
            pathKey: nextPathKey,
          }),
      )
    ) {
      const conflictingIds = uploadFiles
        .filter(
          (item) =>
            item.id === id ||
            isSameFileSamePath(item, {
              fileName: current.fileName,
              folderPath,
              pathKey: nextPathKey,
            }),
        )
        .map((item) => item.id);
      setDuplicatePathFileIds(conflictingIds);
      toastFunc(
        "warn",
        "Duplicate file path",
        `"${current.fileName}" is already mapped to this folder path. Choose a different path.`,
      );
      return;
    }

    const tagCategory = determineTagCategoryFromFolderPath(folderPath);
    const automaticTag = tagCategory
      ? automaticFolderTags[tagCategory]
      : undefined;
    const next = uploadFiles.map((item) =>
      item.id === id
        ? {
            ...item,
            pathKey: nextPathKey,
            folderPath,
            sponsorId: option?.sponsorId ?? null,
            tagCategory,
            tags: automaticTag ? [{ ...automaticTag }] : [],
            pathVerified: false,
          }
        : item,
    );
    setUploadFiles(next);
    setDuplicatePathFileIds(getDuplicateSamePathFileIds(next));
    if (folderPath) {
      setPathErrorFileIds((prev) => prev.filter((fileId) => fileId !== id));
    }
  };

  // Tags
  // Update the selected taxonomy category for one file (click again to clear).
  const updateUploadTagCategory = (
    id: string,
    category: TaxonomyCategory,
  ): void => {
    setUploadFiles((prev) =>
      prev.map((item) => {
        if (item.id !== id) return item;
        if (item.tagCategory === category) {
          return {
            ...item,
            tagCategory: null,
            tags: [],
          };
        }
        return {
          ...item,
          tagCategory: category,
          tags: [],
        };
      }),
    );
  };

  // Tags
  // Update selected taxonomy terms for one file item.
  const updateUploadTags = (id: string, termIds: string[]): void => {
    setUploadFiles((prev) =>
      prev.map((item) => {
        if (item.id !== id) return item;
        if (!termIds.length || !item.tagCategory) {
          return { ...item, tags: [] };
        }

        const trees = tagTreesRef.current;
        const fields = tagFieldsRef.current;
        const tags = buildTaxonomyTagPayloads(
          termIds,
          item.tagCategory,
          trees,
          fields,
        );

        return { ...item, tags };
      }),
    );
  };

  // Remove one file from upload queue.
  const removeFileFromUploadQueue = (id: string): void => {
    const next = uploadFiles.filter((item) => item.id !== id);
    setUploadFiles(next);
    setPathErrorFileIds((prev) => prev.filter((fileId) => fileId !== id));
    setDuplicatePathFileIds(getDuplicateSamePathFileIds(next));
  };

  // Reset wizard state and clear all upload files.
  const clearUploadQueue = (): void => {
    setUploadFiles([]);
    setPathErrorFileIds([]);
    setDuplicatePathFileIds([]);
    setInvalidFolderPathFileIds([]);
    setBulkTagCategory(null);
    setBulkTagTermIds([]);
    setVerifyingPaths(false);
    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
  };

  const resetWizardToStart = (): void => {
    clearUploadQueue();
    setUploadPathMode(null);
    setSamePathFolderKey("");
    setSamePathExpandedKeys({});
    setActiveStep(1);
  };

  // Back from file mapping: drop uploaded files so mode re-entry starts clean.
  const goBackToPathModeStep = (): void => {
    clearUploadQueue();
    setSamePathFolderKey("");
    setSamePathExpandedKeys({});
    setUploadPathMode(null);
    setActiveStep(1);
  };

  const handleUploadPathModeChange = (mode: BulkUploadPathMode): void => {
    // Always clear prior upload data when choosing Same/Different Path.
    clearUploadQueue();
    setSamePathFolderKey("");
    setSamePathExpandedKeys({});
    setUploadPathMode(mode);
  };

  const handleSamePathFolderSelect = useCallback(
    (structureRelativePath: string): void => {
      if (!structureRelativePath) return;

      setSamePathFolderKey(structureRelativePath);
      setInvalidFolderPathFileIds([]);

      if (!uploadFiles.length) {
        return;
      }

      const next = remapSamePathUploadItems(
        uploadFiles,
        structureRelativePath,
        loanFolders,
        automaticFolderTags,
        structureRelativePaths,
      );
      setUploadFiles(next);
      setPathErrorFileIds([]);
      setDuplicatePathFileIds(getDuplicateSamePathFileIds(next));

      // Immediately check loan# + selected subfolder exists in SharePoint.
      void (async () => {
        const mappedFiles = next.filter((item) => !!item.folderPath);
        if (!mappedFiles.length) return;

        setVerifyingPaths(true);
        try {
          const uniquePaths = Array.from(
            new Set(
              mappedFiles
                .map((item) => ensureServerRelativePath(item.folderPath))
                .filter((path) => !!path),
            ),
          );

          const pathResults = await Promise.all(
            uniquePaths.map(async (path) => ({
              path,
              verified: await doesFolderPathExist(path),
            })),
          );

          if (!isMountedRef.current) return;

          const failedPaths = pathResults
            .filter((result) => !result.verified)
            .map((result) => result.path);
          const verifiedMap = new Map(
            pathResults.map((result) => [result.path, result.verified]),
          );

          setUploadFiles((prev) =>
            prev.map((item) => {
              const normalizedPath = ensureServerRelativePath(item.folderPath);
              return {
                ...item,
                pathVerified: !!verifiedMap.get(normalizedPath),
              };
            }),
          );

          const invalidIds = mappedFiles
            .filter((item) => {
              const normalizedPath = ensureServerRelativePath(item.folderPath);
              return normalizedPath && failedPaths.includes(normalizedPath);
            })
            .map((item) => item.id);

          setInvalidFolderPathFileIds(invalidIds);

          if (failedPaths.length) {
            const labels = Array.from(
              new Set(
                failedPaths.map((folderPath) =>
                  formatSamePathFromFolderPath(folderPath, loanFolders),
                ),
              ),
            ).slice(0, 5);

            toastFunc(
              "error",
              "Folder does not exist",
              labels.length === 1
                ? `Subfolder does not exist under this loan number: ${labels[0]}. Create this folder in SharePoint and try again.`
                : `These loan subfolders do not exist in SharePoint: ${labels.join(", ")}. Please create the folders and try again.`,
            );
          }
        } finally {
          if (isMountedRef.current) {
            setVerifyingPaths(false);
          }
        }
      })();
    },
    [automaticFolderTags, loanFolders, structureRelativePaths, uploadFiles],
  );

  const resolveSamePathSelectionKey = (
    value: TreeSelectionEvent["value"],
  ): string | undefined => {
    if (!value) {
      return undefined;
    }

    if (typeof value === "string") {
      return value;
    }

    if (typeof value === "object") {
      return Object.keys(value).find(
        (key) => !!(value as Record<string, boolean>)[key],
      );
    }

    return undefined;
  };

  const handleSamePathSelectionChange = useCallback(
    (event: TreeSelectionEvent) => {
      const selectedKey = resolveSamePathSelectionKey(event.value);

      if (!selectedKey) {
        return;
      }

      handleSamePathFolderSelect(selectedKey);

      const node = findFolderStructureNode(folderStructureTree, selectedKey);
      if (node?.children?.length) {
        setSamePathExpandedKeys((previousKeys) =>
          previousKeys[selectedKey]
            ? previousKeys
            : { ...previousKeys, [selectedKey]: true },
        );
      }
    },
    [folderStructureTree, handleSamePathFolderSelect],
  );

  // Bulk
  // Apply selected bulk tag to all queued files.
  const applyBulkTagsToAllFiles = (): void => {
    if (!bulkTagCategory || !bulkTagTermIds.length) {
      toastFunc("warn", "Warning", "Select a category and at least one tag");
      return;
    }

    const tags = buildTaxonomyTagPayloads(
      bulkTagTermIds,
      bulkTagCategory,
      tagTrees,
      tagFields,
    );

    if (!tags.length) {
      toastFunc("error", "Error", "Selected tags are invalid");
      return;
    }

    setUploadFiles((prev) =>
      prev.map((item) => ({
        ...item,
        tagCategory: bulkTagCategory,
        tags: [...tags],
      })),
    );

    // Reset bulk apply bar so category pills + dropdown clear after apply.
    setBulkTagCategory(null);
    setBulkTagTermIds([]);
    setBulkTagPickerResetKey((k) => k + 1);

    toastFunc(
      "success",
      "Success",
      `${tags.length} tag(s) applied to ${uploadFiles.length} file(s).`,
    );
  };

  // Resolve display label for selected folder path.
  const getFolderPathDisplayLabel = (folderPath: string): string => {
    if (uploadPathMode === "same") {
      return formatSamePathFromFolderPath(folderPath, loanFolders);
    }

    return (
      resolvePathOption(folderPath, loanFolders, structureRelativePaths)
        ?.label || formatFolderPathLabel(folderPath, loanFolders)
    );
  };

  // Verify all selected folder paths before tags/submit.
  const verifyAllFolderPaths = async (
    files: IUploadFileItem[] = uploadFiles,
  ): Promise<{
    allValid: boolean;
    failedPaths: string[];
  }> => {
    const uniquePaths = Array.from(
      new Set(
        files
          .map((item) => ensureServerRelativePath(item.folderPath))
          .filter((path) => !!path),
      ),
    );

    if (!uniquePaths.length) {
      return { allValid: false, failedPaths: [] };
    }

    const pathResults = await Promise.all(
      uniquePaths.map(async (path) => ({
        path,
        verified: await doesFolderPathExist(path),
      })),
    );

    const verifiedMap = new Map(
      pathResults.map((result) => [result.path, result.verified]),
    );
    const failedPaths = pathResults
      .filter((result) => !result.verified)
      .map((result) => result.path);

    setUploadFiles((prev) =>
      prev.map((item) => {
        const normalizedPath = ensureServerRelativePath(item.folderPath);
        return {
          ...item,
          pathVerified: !!verifiedMap.get(normalizedPath),
        };
      }),
    );

    setInvalidFolderPathFileIds(
      files
        .filter((item) => {
          const normalizedPath = ensureServerRelativePath(item.folderPath);
          return normalizedPath && failedPaths.includes(normalizedPath);
        })
        .map((item) => item.id),
    );

    return {
      allValid: failedPaths.length === 0,
      failedPaths,
    };
  };

  const showFolderDoesNotExistMessage = (failedPaths: string[]): void => {
    const labels = Array.from(
      new Set(
        failedPaths.map((folderPath) => getFolderPathDisplayLabel(folderPath)),
      ),
    ).slice(0, 5);

    if (!labels.length) {
      toastFunc(
        "error",
        "Folder does not exist",
        "This subfolder does not exist under the loan number in SharePoint. Please create the folder and try again.",
      );
      return;
    }

    toastFunc(
      "error",
      "Folder does not exist",
      labels.length === 1
        ? `Subfolder does not exist under this loan number: ${labels[0]}. Create this folder in SharePoint and try again.`
        : `These loan subfolders do not exist in SharePoint: ${labels.join(", ")}. Please create the folders and try again.`,
    );
  };

  const verifyFolderPathsFirst = async (
    files: IUploadFileItem[] = uploadFiles,
  ): Promise<boolean> => {
    const hasMappedPaths = files.some((item) => !!item.folderPath);
    if (!hasMappedPaths) {
      toastFunc(
        "warn",
        "Path required",
        "Select a folder path before continuing.",
      );
      return false;
    }

    const { allValid, failedPaths } = await verifyAllFolderPaths(files);
    if (!allValid) {
      showFolderDoesNotExistMessage(failedPaths);
      return false;
    }

    setInvalidFolderPathFileIds([]);
    return true;
  };

  // Validate
  // Validate path mode selection before upload step.
  const validateUploadModeStep = (): boolean => {
    if (!uploadPathMode) {
      toastFunc("warn", "Warning", "Select an upload path type to continue");
      return false;
    }
    return true;
  };

  // Validate
  // Validate step one inputs before opening tags step.
  const validateFileMappingStep = (): boolean => {
    if (!uploadFiles.length) {
      toastFunc("warn", "Warning", "Add at least one file to continue");
      return false;
    }

    if (uploadPathMode === "same") {
      if (!samePathFolderKey) {
        toastFunc(
          "warn",
          "Folder path required",
          "Select a folder from the folder structure (e.g. Asset Management → Underwriting).",
        );
        return false;
      }

      const missingLoanFiles = uploadFiles.filter(
        (file) => !parseLoanNumberFromFileName(file.file.name, loanFolders),
      );

      if (missingLoanFiles.length) {
        const missingIds = missingLoanFiles.map((file) => file.id);
        setPathErrorFileIds(missingIds);
        setDuplicatePathFileIds([]);

        const unknownLoanFiles = missingLoanFiles.filter((file) =>
          !!extractLoanNumberCandidateFromFileName(file.file.name),
        );
        const formatInvalidFiles = missingLoanFiles.filter(
          (file) => !extractLoanNumberCandidateFromFileName(file.file.name),
        );

        if (unknownLoanFiles.length && !formatInvalidFiles.length) {
          const sample = extractLoanNumberCandidateFromFileName(
            unknownLoanFiles[0].file.name,
          );
          toastFunc(
            "error",
            "Loan number not found",
            unknownLoanFiles.length === 1
              ? `Loan number "${sample}" does not exist in SharePoint. Please use a loan number from the library.`
              : `${unknownLoanFiles.length} files use loan numbers that do not exist in SharePoint (e.g. "${sample}").`,
          );
        } else if (formatInvalidFiles.length && !unknownLoanFiles.length) {
          toastFunc(
            "warn",
            "Loan number required",
            formatInvalidFiles.length === 1
              ? `"${formatInvalidFiles[0].file.name}" must start with a loan number, then a space, hyphen, or underscore.`
              : `${formatInvalidFiles.length} files are missing a loan number prefix.`,
          );
        } else {
          toastFunc(
            "error",
            "Loan number error",
            `${unknownLoanFiles.length} file(s) have a loan number not in SharePoint, and ${formatInvalidFiles.length} file(s) have an invalid file name format.`,
          );
        }

        window.setTimeout(() => {
          const firstErrorCard = fileGridScrollRef.current?.querySelector(
            `[data-file-id="${missingIds[0]}"]`,
          ) as HTMLElement | null;
          firstErrorCard?.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }, 50);

        return false;
      }
    }

    const missingPathFiles = uploadFiles.filter(
      (file) => !file.pathKey || !file.folderPath,
    );

    if (missingPathFiles.length) {
      const missingIds = missingPathFiles.map((file) => file.id);
      setPathErrorFileIds(missingIds);
      setDuplicatePathFileIds([]);

      const previewNames = missingPathFiles
        .slice(0, 3)
        .map((file) => `"${file.fileName}"`)
        .join(", ");
      const moreCount = missingPathFiles.length - 3;

      if (uploadPathMode === "same") {
        const pathExamples = missingPathFiles
          .slice(0, 3)
          .map((file) => {
            const loanNumber = parseLoanNumberFromFileName(
              file.file.name,
              loanFolders,
            );
            return loanNumber && samePathFolderKey
              ? formatSamePathDisplayLabel(loanNumber, samePathFolderKey)
              : `"${file.fileName}"`;
          })
          .join(", ");

        toastFunc(
          "warn",
          "Folder path not found",
          missingPathFiles.length === 1
            ? `Could not resolve upload path ${pathExamples}. Verify the loan folder exists in SharePoint.`
            : `${missingPathFiles.length} files could not be mapped (${pathExamples}${moreCount > 0 ? `, and ${moreCount} more` : ""}). Verify loan folders exist in SharePoint.`,
        );
      } else {
        toastFunc(
          "warn",
          "Path required",
          moreCount > 0
            ? `${missingPathFiles.length} files need a folder path. Missing: ${previewNames}, and ${moreCount} more.`
            : missingPathFiles.length === 1
              ? `${previewNames} needs a folder path. Select Path / Location to continue.`
              : `${missingPathFiles.length} files need a folder path: ${previewNames}.`,
        );
      }

      window.setTimeout(() => {
        const firstErrorCard = fileGridScrollRef.current?.querySelector(
          `[data-file-id="${missingIds[0]}"]`,
        ) as HTMLElement | null;
        firstErrorCard?.scrollIntoView({ behavior: "smooth", block: "nearest" });
      }, 50);

      return false;
    }

    const duplicateIds = getDuplicateSamePathFileIds(uploadFiles);
    if (duplicateIds.length) {
      setPathErrorFileIds([]);
      setDuplicatePathFileIds(duplicateIds);

      const duplicateFiles = uploadFiles.filter((file) =>
        duplicateIds.includes(file.id),
      );
      const uniqueNames = Array.from(
        new Set(duplicateFiles.map((file) => file.fileName)),
      );
      const previewNames = uniqueNames
        .slice(0, 3)
        .map((name) => `"${name}"`)
        .join(", ");

      toastFunc(
        "warn",
        "Duplicate file path",
        uniqueNames.length === 1
          ? `${previewNames} is mapped to the same folder more than once. Change one path or remove the duplicate.`
          : `Same file name cannot be mapped to the same folder twice: ${previewNames}.`,
      );

      window.setTimeout(() => {
        const firstErrorCard = fileGridScrollRef.current?.querySelector(
          `[data-file-id="${duplicateIds[0]}"]`,
        ) as HTMLElement | null;
        firstErrorCard?.scrollIntoView({ behavior: "smooth", block: "nearest" });
      }, 50);

      return false;
    }

    setPathErrorFileIds([]);
    setDuplicatePathFileIds([]);
    return true;
  };

  // Validate all requirements before showing the upload progress popup.
  const validateBeforeSubmit = async (): Promise<boolean> => {
    if (!uploadFiles.length) {
      toastFunc("warn", "No files to upload", "Add at least one file before submitting.");
      return false;
    }

    if (!validateFileMappingStep()) {
      return false;
    }

    // Path existence check runs first before upload popup.
    if (!(await verifyFolderPathsFirst())) {
      return false;
    }

    return true;
  };

  // Steps
  // Move from path mode step to upload step.
  const navigateFromModeStep = (): void => {
    if (!validateUploadModeStep()) return;
    setActiveStep(2);
  };

  // Steps
  // Move from mapping step to tag assignment step.
  const navigateToTagAssignmentStep = async (): Promise<void> => {
    if (!validateFileMappingStep() || verifyingPaths) return;

    setVerifyingPaths(true);
    try {
      if (!(await verifyFolderPathsFirst())) {
        return;
      }

      setActiveStep(3);
    } finally {
      setVerifyingPaths(false);
    }
  };

  // Steps
  // Move from tag step to review step (tags are optional).
  const navigateToReviewStep = async (): Promise<void> => {
    if (verifyingPaths) return;

    setVerifyingPaths(true);
    try {
      if (!(await verifyFolderPathsFirst())) {
        return;
      }

      setActiveStep(4);
    } finally {
      setVerifyingPaths(false);
    }
  };

  // Submit
  // Run all validations first; only show upload popup when everything passes.
  const handleSubmit = async (): Promise<void> => {
    if (!uploadFiles.length || submitting || verifyingPaths) return;

    setVerifyingPaths(true);
    try {
      const isValid = await validateBeforeSubmit();
      if (!isValid) return;
    } finally {
      setVerifyingPaths(false);
    }

    setSubmitting(true);
    setUploadProgress({
      total: uploadFiles.length,
      completed: 0,
      successCount: 0,
      failCount: 0,
      currentFileName: uploadFiles[0]?.fileName || "",
      phase: "uploading",
    });

    try {
      const results = await runTasksWithConcurrency(
        uploadFiles,
        UPLOAD_CONCURRENCY,
        async (item) => {
          setUploadProgress((prev) =>
            prev
              ? {
                  ...prev,
                  currentFileName: item.fileName,
                }
              : null,
          );

          const result = await uploadFileWithMetadata(item);

          setUploadProgress((prev) =>
            prev
              ? {
                  ...prev,
                  completed: prev.completed + 1,
                  successCount: prev.successCount + (result.success ? 1 : 0),
                  failCount: prev.failCount + (result.success ? 0 : 1),
                  currentFileName: item.fileName,
                }
              : null,
          );

          return result;
        },
      );

      const successCount = results.filter((result) => result.success).length;
      const failCount = results.length - successCount;

      setUploadProgress((prev) =>
        prev ? { ...prev, phase: "complete" } : null,
      );

      if (successCount > 0) {
        toastFunc(
          "success",
          "Success",
          `${successCount} file(s) uploaded successfully`,
        );
      }

      if (failCount > 0) {
        const failedResults = results.filter((result) => !result.success);
        const folderMissingResults = failedResults.filter(
          (result) =>
            result.folderNotFound ||
            isSharePointFolderNotFoundError(result.error),
        );

        if (folderMissingResults.length > 0) {
          const failedPaths = Array.from(
            new Set(
              uploadFiles
                .filter((item) =>
                  failedResults.some(
                    (result) => result.fileName === item.fileName,
                  ),
                )
                .map((item) => ensureServerRelativePath(item.folderPath))
                .filter((path) => !!path),
            ),
          );

          setInvalidFolderPathFileIds(
            uploadFiles
              .filter((item) =>
                failedResults.some(
                  (result) => result.fileName === item.fileName,
                ),
              )
              .map((item) => item.id),
          );

          showFolderDoesNotExistMessage(failedPaths);
        } else {
          const failedNames = failedResults
            .slice(0, 3)
            .map((result) => result.fileName)
            .join(", ");
          const suffix =
            failCount > 3 ? ` and ${failCount - 3} more` : "";

          toastFunc(
            "error",
            "Upload failed",
            `${failCount} file(s) failed to upload${failedNames ? `: ${failedNames}${suffix}` : ""}`,
          );
        }
      }

      if (successCount > 0 && failCount === 0) {
        await new Promise((resolve) => setTimeout(resolve, 800));
        resetWizardToStart();
      }
    } finally {
      setSubmitting(false);
      setUploadProgress(null);
    }
  };

  // Cancel the workflow and reset wizard to first step.
  const handleCancel = (): void => {
    resetWizardToStart();
  };

  // Render one step indicator in the top progress bar.
  const renderStepIndicator = (
    step: number,
    label: string,
  ): React.ReactElement => {
    const isCompleted = activeStep > step;
    const isActive = activeStep === step;

    return (
      <div
        className={`${styles.step} ${isActive ? styles.active : ""} ${
          isCompleted ? styles.completed : ""
        }`}
      >
        <div className={styles.circle}>
          {isCompleted ? <i className="pi pi-check" /> : step}
        </div>
        <span>{label}</span>
      </div>
    );
  };

  const allPathsVerified = uploadFiles.every((f) => f.pathVerified);
  const taggedFileCount = uploadFiles.filter((file) => file.tags.length > 0)
    .length;

  const renderSubmitProgress = (): React.ReactElement | null => {
    if (!uploadProgress) return null;

    const percent = uploadProgress.total
      ? Math.round((uploadProgress.completed / uploadProgress.total) * 100)
      : 0;
    const isComplete = uploadProgress.phase === "complete";

    if (typeof document === "undefined") return null;

    return createPortal(
      <div className={styles.submitOverlay} role="dialog" aria-modal="true">
        <div className={styles.submitProgressCard}>
          <div className={styles.submitProgressHeader}>
            <div
              className={`${styles.submitProgressSpinner} ${
                isComplete ? styles.submitProgressSpinnerDone : ""
              }`}
            >
              {isComplete ? (
                <i className="pi pi-check" />
              ) : (
                <i className="pi pi-cloud-upload" />
              )}
            </div>
            <div>
              <h3 className={styles.submitProgressTitle}>
                {isComplete ? "Upload complete" : "Uploading files"}
              </h3>
              <p className={styles.submitProgressSubtitle}>
                {isComplete
                  ? `${uploadProgress.successCount} of ${uploadProgress.total} files uploaded successfully`
                  : `Processing ${uploadProgress.completed} of ${uploadProgress.total} files`}
              </p>
            </div>
          </div>

          <div className={styles.submitProgressBarTrack}>
            <div
              className={styles.submitProgressBarFill}
              style={{ width: `${percent}%` }}
            />
          </div>

          <div className={styles.submitProgressMeta}>
            <span>{percent}%</span>
            <span>
              {uploadProgress.successCount} succeeded
              {uploadProgress.failCount > 0
                ? ` • ${uploadProgress.failCount} failed`
                : ""}
            </span>
          </div>

          {!isComplete && uploadProgress.currentFileName && (
            <div className={styles.submitProgressCurrent}>
              <span className={styles.submitProgressCurrentLabel}>
                Current file
              </span>
              <span
                className={styles.submitProgressCurrentName}
                title={uploadProgress.currentFileName}
              >
                {uploadProgress.currentFileName}
              </span>
            </div>
          )}

          <p className={styles.submitProgressHint}>
            {isComplete
              ? "Finishing up..."
              : "Please keep this page open until the upload finishes."}
          </p>
        </div>
      </div>,
      document.body,
    );
  };

  if (loader && !uploadFiles.length && activeStep === 2) {
    return <Loader />;
  }

  const renderDifferentPathUploadStep = (): React.ReactElement => (
    <>
      <div
        className={`${styles.uploadArea} ${isDragOver ? styles.dragOver : ""}`}
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragOver(true);
        }}
        onDragLeave={() => setIsDragOver(false)}
        onDrop={handleDrop}
        onClick={() => fileInputRef.current?.click()}
        role="button"
        tabIndex={0}
        onKeyDown={(e) => {
          if (e.key === "Enter" || e.key === " ") {
            fileInputRef.current?.click();
          }
        }}
      >
        <i className={`pi pi-upload ${styles.uploadIcon}`} />
        <div className={styles.uploadTitle}>
          Click or drag files here to upload
        </div>
        <div className={styles.uploadText}>
          Supports up to {MAX_FILES} files — path auto-suggested from
          filename prefix
        </div>
        <input
          ref={fileInputRef}
          type="file"
          multiple
          className={styles.hiddenInput}
          onChange={handleFileSelect}
        />
      </div>

      {uploadFiles.length > 0 && (
        <div className={styles.fileGridScroll} ref={fileGridScrollRef}>
          {pathErrorFileIds.length > 0 && (
            <div className={styles.pathValidationBanner} role="alert">
              <i className="pi pi-exclamation-circle" />
              <span>
                {pathErrorFileIds.length === 1
                  ? "1 file is missing a folder path. Highlighted below."
                  : `${pathErrorFileIds.length} files are missing a folder path. Highlighted below.`}
              </span>
            </div>
          )}
          {duplicatePathFileIds.length > 0 && (
            <div className={styles.pathValidationBanner} role="alert">
              <i className="pi pi-exclamation-circle" />
              <span>
                Same file name cannot be mapped to the same folder more than
                once. Highlighted below.
              </span>
            </div>
          )}
          <div className={styles.fileMapTable}>
            <div className={styles.fileMapHeader}>
              <span>File</span>
              <span>Path / Location</span>
              <span>Status</span>
              <span />
            </div>
            {uploadFiles.map((item) => {
              const hasPathError = pathErrorFileIds.includes(item.id);
              const hasDuplicatePathError = duplicatePathFileIds.includes(
                item.id,
              );
              const hasMappingError = hasPathError || hasDuplicatePathError;
              return (
                <div
                  key={item.id}
                  data-file-id={item.id}
                  className={`${styles.fileMapRow} ${
                    hasMappingError ? styles.fileMapRowError : ""
                  }`}
                >
                  <div className={styles.fileMapFile}>
                    <i
                      className={`${getFileIconClassName(item.fileName)} ${styles.fileTypeIcon}`}
                    />
                    <span className={styles.fileName} title={item.fileName}>
                      {item.fileName}
                    </span>
                  </div>

                  <div className={styles.fileMapPath}>
                    <UploadPathDropdown
                      value={item.pathKey}
                      options={pathDropdownOptions}
                      loanRootValues={loanRootDropdownValues}
                      loadedLoanRootValues={loadedLoanRootPaths}
                      hasError={hasMappingError}
                      disabled={!pathDropdownOptions.length}
                      loadingSubfolders={loadingPathSubfolders}
                      onSearchChange={handlePathDropdownSearchChange}
                      onOpen={handlePathDropdownOpen}
                      onRequestLoanSubfolders={handleRequestLoanSubfolders}
                      onChange={(pathKey) =>
                        updateUploadDestination(item.id, pathKey)
                      }
                    />
                  </div>

                  <div className={styles.fileMapStatus}>
                    {hasPathError && (
                      <span className={styles.pathErrorBadge}>Path needed</span>
                    )}
                    {hasDuplicatePathError && (
                      <span className={styles.pathErrorBadge}>Duplicate</span>
                    )}
                    {!hasMappingError && item.pathKey && (
                      <span className={styles.fileMapOkBadge}>Ready</span>
                    )}
                  </div>

                  <div className={styles.fileMapActions}>
                    <button
                      type="button"
                      className={styles.removeBtn}
                      onClick={() => removeFileFromUploadQueue(item.id)}
                      aria-label="Remove file"
                      title="Remove"
                    >
                      <i className="pi pi-times" />
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      <div className={styles.stepFooter}>
        <Button
          label="← Back"
          outlined
          className={styles.backBtn}
          onClick={goBackToPathModeStep}
        />
        {uploadFiles.length > 0 && (
          <Button
            label="Clear all"
            outlined
            className={styles.clearBtn}
            onClick={clearUploadQueue}
          />
        )}
        <Button
          label={verifyingPaths ? "Verifying folders..." : "Next: Assign Tags →"}
          className={styles.primaryBtn}
          icon={verifyingPaths ? "pi pi-spin pi-spinner" : undefined}
          onClick={() => void navigateToTagAssignmentStep()}
          disabled={!uploadFiles.length || verifyingPaths}
        />
      </div>
    </>
  );

  const renderSamePathUploadStep = (): React.ReactElement => (
    <>
      <div className={styles.samePathStep}>
        <div className={styles.samePathFilesColumn}>
          <p className={styles.copyMoveSectionLabel}>Uploaded Files</p>
          <p className={styles.copyMoveHint}>
            Files show here with loan number and destination path.
          </p>
          {uploadFiles.length > 0 ? (
            <div className={styles.fileGridScroll} ref={fileGridScrollRef}>
              {!samePathFolderKey && (
                <div className={styles.pathValidationBanner} role="alert">
                  <i className="pi pi-exclamation-circle" />
                  <span>
                    Select a folder path from the folder structure (e.g. Asset
                    Management → Underwriting).
                  </span>
                </div>
              )}
              {uploadFiles.some(
                (file) =>
                  getSamePathFileIssue(
                    file,
                    loanFolders,
                    samePathFolderKey,
                    invalidFolderPathFileIds,
                  ) === "loan_not_in_backend",
              ) && (
                <div className={styles.pathValidationBanner} role="alert">
                  <i className="pi pi-exclamation-circle" />
                  <span>
                    One or more file names use a loan number that does not exist
                    in SharePoint. Use a loan number from the library.
                  </span>
                </div>
              )}
              {uploadFiles.some(
                (file) =>
                  getSamePathFileIssue(
                    file,
                    loanFolders,
                    samePathFolderKey,
                    invalidFolderPathFileIds,
                  ) === "missing_loan_number",
              ) && (
                <div className={styles.pathValidationBanner} role="alert">
                  <i className="pi pi-exclamation-circle" />
                  <span>
                    One or more files are missing a loan number prefix. Start
                    the file name with a loan number, then a space, hyphen, or
                    underscore.
                  </span>
                </div>
              )}
              {uploadFiles.some(
                (file) =>
                  getSamePathFileIssue(
                    file,
                    loanFolders,
                    samePathFolderKey,
                    invalidFolderPathFileIds,
                  ) === "unresolved_path",
              ) && (
                <div className={styles.pathValidationBanner} role="alert">
                  <i className="pi pi-exclamation-circle" />
                  <span>
                    One or more folder paths could not be resolved. Verify the
                    loan folder exists in SharePoint.
                  </span>
                </div>
              )}
              {uploadFiles.some(
                (file) =>
                  getSamePathFileIssue(
                    file,
                    loanFolders,
                    samePathFolderKey,
                    invalidFolderPathFileIds,
                  ) === "folder_not_in_sharepoint",
              ) && (
                <div className={styles.pathValidationBanner} role="alert">
                  <i className="pi pi-exclamation-circle" />
                  <span>
                    Selected subfolder does not exist under one or more loan
                    numbers in SharePoint. Create the folder and try again.
                  </span>
                </div>
              )}
              {duplicatePathFileIds.length > 0 && (
                <div className={styles.pathValidationBanner} role="alert">
                  <i className="pi pi-exclamation-circle" />
                  <span>
                    Same file name cannot be uploaded to the same folder more
                    than once. Highlighted below.
                  </span>
                </div>
              )}
              <div className={styles.fileMapTable}>
                <div
                  className={`${styles.fileMapHeader} ${styles.fileMapHeaderPathOnly}`}
                >
                  <span>File</span>
                  <span>Destination</span>
                  <span>Status</span>
                  <span />
                </div>
                {uploadFiles.map((item) => {
                  const loanNumber = parseLoanNumberFromFileName(
                    item.file.name,
                    loanFolders,
                  );
                  const loanCandidate =
                    loanNumber ||
                    extractLoanNumberCandidateFromFileName(item.file.name);
                  const fileIssue = getSamePathFileIssue(
                    item,
                    loanFolders,
                    samePathFolderKey,
                    invalidFolderPathFileIds,
                  );
                  const hasDuplicatePathError = duplicatePathFileIds.includes(
                    item.id,
                  );
                  const hasMappingError = !!fileIssue || hasDuplicatePathError;
                  const resolvedPath = item.folderPath
                    ? formatSamePathFromFolderPath(item.folderPath, loanFolders)
                    : loanNumber && samePathFolderKey
                      ? formatSamePathDisplayLabel(
                          loanNumber,
                          samePathFolderKey,
                        )
                      : fileIssue === "loan_not_in_backend" && loanCandidate
                        ? `Loan ${loanCandidate} not in SharePoint`
                        : loanNumber
                          ? "Select a folder path"
                          : "Loan number not found in file name";
                  const issueMessage = fileIssue
                    ? getSamePathFileIssueMessage(
                        fileIssue,
                        loanNumber,
                        samePathFolderKey,
                        item.folderPath,
                        loanFolders,
                        item.file.name,
                      )
                    : "";
                  const isPathPlaceholder =
                    !item.folderPath &&
                    (!loanNumber || !samePathFolderKey);

                  return (
                    <div
                      key={item.id}
                      data-file-id={item.id}
                      className={`${styles.fileMapRow} ${styles.fileMapRowPathOnly} ${
                        hasMappingError ? styles.fileMapRowError : ""
                      }`}
                    >
                      <div className={styles.fileMapFile}>
                        <i
                          className={`${getFileIconClassName(item.fileName)} ${styles.fileTypeIcon}`}
                        />
                        <span className={styles.fileName} title={item.fileName}>
                          {item.fileName}
                        </span>
                      </div>

                      <div className={styles.fileMapPath}>
                        <div
                          className={`${styles.fileMapResolvedPath} ${
                            isPathPlaceholder
                              ? styles.fileMapResolvedPathMuted
                              : ""
                          }`}
                          title={issueMessage || resolvedPath}
                        >
                          {resolvedPath}
                        </div>
                      </div>

                      <div className={styles.fileMapStatus}>
                        {fileIssue === "loan_not_in_backend" && (
                          <span className={styles.pathErrorBadge}>
                            Loan not in SharePoint
                          </span>
                        )}
                        {fileIssue === "missing_loan_number" && (
                          <span className={styles.pathErrorBadge}>
                            Loan needed
                          </span>
                        )}
                        {fileIssue === "missing_folder_selection" && (
                          <span className={styles.pathErrorBadge}>
                            Path needed
                          </span>
                        )}
                        {fileIssue === "unresolved_path" && (
                          <span className={styles.pathErrorBadge}>
                            Path not found
                          </span>
                        )}
                        {fileIssue === "folder_not_in_sharepoint" && (
                          <span className={styles.pathErrorBadge}>
                            No backend subfolder
                          </span>
                        )}
                        {hasDuplicatePathError && (
                          <span className={styles.pathErrorBadge}>Duplicate</span>
                        )}
                        {verifyingPaths &&
                          !fileIssue &&
                          !hasDuplicatePathError &&
                          !!item.folderPath && (
                          <span className={styles.pathErrorBadge}>
                            Checking…
                          </span>
                        )}
                        {!hasMappingError &&
                          !verifyingPaths &&
                          item.folderPath && (
                          <span className={styles.fileMapOkBadge}>Ready</span>
                        )}
                      </div>

                      <div className={styles.fileMapActions}>
                        <button
                          type="button"
                          className={styles.removeBtn}
                          onClick={() => removeFileFromUploadQueue(item.id)}
                          aria-label="Remove file"
                          title="Remove"
                        >
                          <i className="pi pi-times" />
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>
          ) : (
            <div className={styles.samePathEmptyFiles}>
              Uploaded files will appear here with their loan number and path.
            </div>
          )}
        </div>

        <div className={styles.samePathControlsColumn}>
          <div
            className={`${styles.uploadArea} ${styles.uploadAreaNarrow} ${
              isDragOver ? styles.dragOver : ""
            }`}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragOver(true);
            }}
            onDragLeave={() => setIsDragOver(false)}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current?.click()}
            role="button"
            tabIndex={0}
            onKeyDown={(e) => {
              if (e.key === "Enter" || e.key === " ") {
                fileInputRef.current?.click();
              }
            }}
          >
            <i className={`pi pi-upload ${styles.uploadIcon}`} />
            <div className={styles.uploadAreaNarrowBody}>
              <div className={styles.uploadTitle}>
                Click or drag files here to upload
              </div>
              <div className={styles.uploadText}>
                Supports up to {MAX_FILES} files — start the file name with a
                loan number, then a space, hyphen, or underscore (e.g.
                3031101_Appraisal.pdf, 3031101 Appraisal.pdf, or
                3031101-Appraisal.pdf)
              </div>
            </div>
            <input
              ref={fileInputRef}
              type="file"
              multiple
              className={styles.hiddenInput}
              onChange={handleFileSelect}
            />
          </div>

          <div className={styles.samePathFolderPanel}>
            <p className={styles.copyMoveSectionLabel}>Select Folder Path</p>
            <p className={styles.copyMoveHint}>
              One folder path applies to all files. Each file&apos;s loan number
              is read from its file name.
            </p>
            {samePathUploadPreview && (
              <div className={styles.samePathPreview}>
                <div>
                  <strong>Upload Path:</strong> {samePathUploadPreview}
                </div>
                <div>
                  <strong>File Name:</strong> original file name (unchanged)
                </div>
              </div>
            )}
            <div className={styles.copyMoveTreePanel}>
              <Tree
                value={folderStructureTree}
                expandedKeys={samePathExpandedKeys}
                onToggle={handleSamePathToggle}
                selectionMode="single"
                selectionKeys={samePathSelectionKeys}
                onSelectionChange={handleSamePathSelectionChange}
                metaKeySelection={false}
                nodeTemplate={renderSamePathFolderNode}
                className={styles.copyMoveTree}
              />
            </div>
          </div>
        </div>
      </div>

      <div className={styles.stepFooter}>
        <Button
          label="← Back"
          outlined
          className={styles.backBtn}
          onClick={goBackToPathModeStep}
        />
        {uploadFiles.length > 0 && (
          <Button
            label="Clear all"
            outlined
            className={styles.clearBtn}
            onClick={clearUploadQueue}
          />
        )}
        <Button
          label={verifyingPaths ? "Verifying folders..." : "Next: Assign Tags →"}
          className={styles.primaryBtn}
          icon={verifyingPaths ? "pi pi-spin pi-spinner" : undefined}
          onClick={() => void navigateToTagAssignmentStep()}
          disabled={!uploadFiles.length || verifyingPaths}
        />
      </div>
    </>
  );

  return (
    <div className={styles.bulkUploadWrapper}>
      {renderSubmitProgress()}

      <div className={styles.stepper}>
        {renderStepIndicator(1, "Upload Files")}
        <div className={styles.connector} />
        {renderStepIndicator(2, "Select & Map Files")}
        <div className={styles.connector} />
        {renderStepIndicator(3, "Assign Tags")}
        <div className={styles.connector} />
        {renderStepIndicator(4, "Review & Submit")}
      </div>

      {/* ─── Step 1: Upload Path Mode ───────────────────────────────────── */}
      {activeStep === 1 && (
        <div className={styles.stepContent}>
          <div className={styles.pathModeSection}>
            <div className={styles.pathModeHeader}>
              <h3 className={styles.pathModeTitle}>How would you like to upload?</h3>
            </div>

            <div className={styles.pathModeOptions} role="radiogroup" aria-label="Upload path type">
              {PATH_MODE_OPTIONS.map((option) => {
                const isSelected = uploadPathMode === option.value;
                return (
                  <button
                    key={option.value}
                    type="button"
                    role="radio"
                    aria-checked={isSelected}
                    className={`${styles.pathModeOption} ${
                      isSelected ? styles.pathModeOptionSelected : ""
                    }`}
                    onClick={() =>
                      handleUploadPathModeChange(option.value)
                    }
                  >
                    <span className={styles.pathModeOptionIconWrap}>
                      <i className={`${option.icon} ${styles.pathModeOptionIcon}`} />
                    </span>
                    <span className={styles.pathModeOptionBody}>
                      <span className={styles.pathModeOptionTitle}>
                        {option.title}
                      </span>
                      <span className={styles.pathModeOptionDesc}>
                        {option.description}
                      </span>
                      <span className={styles.pathModeOptionExample}>
                        {option.example}
                      </span>
                    </span>
                    <span
                      className={`${styles.pathModeOptionCheck} ${
                        isSelected ? styles.pathModeOptionCheckSelected : ""
                      }`}
                      aria-hidden="true"
                    >
                      {isSelected ? <i className="pi pi-check" /> : null}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>

          <div className={styles.stepFooter}>
            <Button
              label="Next →"
              className={styles.primaryBtn}
              onClick={navigateFromModeStep}
              disabled={!uploadPathMode}
            />
          </div>
        </div>
      )}

      {/* ─── Step 2: Select & Map Files ─────────────────────────────────── */}
      {activeStep === 2 && (
        <div className={styles.stepContent}>
          {uploadPathMode === "same"
            ? renderSamePathUploadStep()
            : renderDifferentPathUploadStep()}
        </div>
      )}

      {/* ─── Step 3: Assign Tags ────────────────────────────────────────── */}
      {activeStep === 3 && (
        <div className={styles.stepContent}>
          <div className={styles.bulkTagBar}>
            <span className={styles.bulkTagLabel}>Apply tags:</span>
            <div className={styles.tagPills}>
              {TAXONOMY_CATEGORIES.map((tag) => (
                <button
                  key={tag}
                  type="button"
                  className={`${styles.tagPill} ${
                    bulkTagCategory === tag ? styles.tagPillActive : ""
                  }`}
                  data-active={bulkTagCategory === tag ? "true" : "false"}
                  aria-pressed={bulkTagCategory === tag}
                  onClick={() => {
                    // Click active category again to clear (no tag).
                    if (bulkTagCategory === tag) {
                      setBulkTagCategory(null);
                      setBulkTagTermIds([]);
                      setBulkTagPickerResetKey((k) => k + 1);
                      return;
                    }
                    setBulkTagCategory(tag);
                    setBulkTagTermIds([]);
                    setBulkTagPickerResetKey((k) => k + 1);
                  }}
                  title={
                    bulkTagCategory === tag
                      ? "Click again to clear category"
                      : `Select ${tag}`
                  }
                >
                  {tag}
                </button>
              ))}
            </div>
            <div className={styles.bulkTagPicker}>
              <TaxonomyTagPicker
                key={`bulk-${bulkTagCategory || "none"}-${bulkTagPickerResetKey}`}
                category={bulkTagCategory}
                tree={bulkTagCategory ? tagTrees[bulkTagCategory] || [] : []}
                value={bulkTagTermIds}
                placeholder="— select managed metadata tags —"
                disabled={!bulkTagCategory}
                onChange={setBulkTagTermIds}
              />
            </div>
            <Button
              label="Apply to all files"
              outlined
              className={styles.applyAllBtn}
              onClick={applyBulkTagsToAllFiles}
            />
          </div>

          <p className={styles.sectionHint}>Or assign tags per file:</p>

          <div className={styles.fileGridScroll}>
            <div className={styles.fileGrid}>
            {uploadFiles.map((item) => (
              <div key={item.id} className={styles.fileCard}>
                <div className={styles.fileCardHeader}>
                  <i
                    className={`${getFileIconClassName(item.fileName)} ${styles.fileTypeIcon}`}
                  />
                  <span className={styles.fileName} title={item.fileName}>
                    {item.fileName}
                  </span>
                </div>
                {item.folderPath && (
                  <div className={styles.reviewPath} title={item.folderPath}>
                    {getFolderPathDisplayLabel(item.folderPath)}
                  </div>
                )}
                <label className={styles.fieldLabel}>Tag category</label>
                <div className={styles.tagPills}>
                  {TAXONOMY_CATEGORIES.map((tag) => (
                    <button
                      key={`${item.id}-${tag}`}
                      type="button"
                      className={`${styles.tagPill} ${
                        item.tagCategory === tag ? styles.tagPillActive : ""
                      }`}
                      data-active={item.tagCategory === tag ? "true" : "false"}
                      aria-pressed={item.tagCategory === tag}
                      onClick={() => updateUploadTagCategory(item.id, tag)}
                      title={
                        item.tagCategory === tag
                          ? "Click again to clear category"
                          : `Select ${tag}`
                      }
                    >
                      {tag}
                    </button>
                  ))}
                </div>
                <label className={styles.fieldLabel}>
                  Tag
                  {item.tagCategory ? ` (${item.tagCategory})` : ""}
                </label>
                <TaxonomyTagPicker
                  key={`${item.id}-${item.tagCategory || "none"}`}
                  category={item.tagCategory}
                  tree={
                    item.tagCategory ? tagTrees[item.tagCategory] || [] : []
                  }
                  value={item.tags.map((tag) => tag.termId)}
                  displayLabels={item.tags.map((tag) => tag.label)}
                  onChange={(termIds) => updateUploadTags(item.id, termIds)}
                />
              </div>
            ))}
            </div>
          </div>

          <div className={styles.stepFooter}>
            <Button
              label="← Back"
              outlined
              className={styles.backBtn}
              onClick={() => setActiveStep(2)}
            />
            <Button
              label={verifyingPaths ? "Verifying paths..." : "Next: Review →"}
              className={styles.primaryBtn}
              icon={verifyingPaths ? "pi pi-spin pi-spinner" : undefined}
              onClick={() => void navigateToReviewStep()}
              disabled={verifyingPaths}
            />
          </div>
        </div>
      )}

      {/* ─── Step 4: Review & Submit ────────────────────────────────────── */}
      {activeStep === 4 && (
        <div className={styles.stepContent}>
          <h3 className={styles.reviewTitle}>
            Review {uploadFiles.length} file
            {uploadFiles.length !== 1 ? "s" : ""} before submitting
          </h3>

          <div className={styles.reviewPanel}>
            <div className={styles.reviewPanelHeader}>
              <span>{uploadFiles.length} files ready to upload</span>
              <span className={styles.reviewStatus}>
                {allPathsVerified ? "All paths verified" : "Paths pending"}
                {" • "}
                {taggedFileCount > 0
                  ? `${taggedFileCount} file${taggedFileCount !== 1 ? "s" : ""} tagged`
                  : "Tags optional"}
              </span>
            </div>

            <div className={styles.reviewList}>
              {uploadFiles.map((item) => (
                <div key={item.id} className={styles.reviewRow}>
                  <div className={styles.reviewFileInfo}>
                    <i
                      className={`${getFileIconClassName(item.fileName)} ${styles.fileTypeIcon}`}
                    />
                    <span title={item.fileName}>{item.fileName}</span>
                  </div>
                  <div className={styles.reviewMeta}>
                    <span className={styles.reviewPath}>
                      {getFolderPathDisplayLabel(item.pathKey)}
                    </span>
                    {item.tags.length > 0 && (
                      <span className={styles.reviewTag}>
                        {item.tags.map((tag) => tag.label).join(", ")}
                      </span>
                    )}
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className={styles.stepFooter}>
            <Button
              label="← Back"
              outlined
              className={styles.backBtn}
              onClick={() => setActiveStep(3)}
            />
            <div className={styles.reviewActions}>
              <Button
                label="Cancel"
                outlined
                className={styles.cancelBtn}
                onClick={handleCancel}
              />
              <Button
                label={
                  verifyingPaths
                    ? "Checking..."
                    : submitting
                      ? `Uploading ${uploadProgress?.completed || 0} of ${uploadFiles.length}...`
                      : `Submit ${uploadFiles.length} File${
                          uploadFiles.length !== 1 ? "s" : ""
                        }`
                }
                icon={
                  verifyingPaths || submitting
                    ? "pi pi-spin pi-spinner"
                    : "pi pi-check"
                }
                className={styles.primaryBtn}
                onClick={() => void handleSubmit()}
                disabled={submitting || verifyingPaths}
              />
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default BulkUpload;
