import { invalidInput } from './errors';
import type { DefinedName } from './xml-templates';
import type {
  DefinedNameInput,
  PageSetup,
  SheetProtection,
  SheetView,
  WorkbookProtection,
} from './types';

export interface SheetViewPart {
  readonly kind: 'sheetView';
  readonly view: SheetView;
  readonly viewAttributes: string;
  readonly sheetPrXml: string;
}

export interface PageSetupPart {
  readonly kind: 'pageSetup';
  readonly setup: PageSetup;
  readonly sheetPrXml: string;
  readonly pageXml: string;
  readonly printNames: (sheetName: string, sheetIndex: number) => DefinedName[];
}

export interface DefinedNamesPart {
  readonly kind: 'definedNames';
  readonly names: readonly DefinedNameInput[];
  readonly resolve: (sheetNames: string[]) => DefinedName[];
}

export interface SheetProtectionPart {
  readonly kind: 'sheetProtection';
  readonly protection: SheetProtection;
  readonly xml: string;
}

export interface WorkbookProtectionPart {
  readonly kind: 'workbookProtection';
  readonly protection: WorkbookProtection;
  readonly xml: string;
}

type Part =
  | SheetViewPart
  | PageSetupPart
  | DefinedNamesPart
  | SheetProtectionPart
  | WorkbookProtectionPart;

export const checkPart = <T extends Part>(value: unknown, kind: T['kind']): T | undefined => {
  if (value === undefined) return undefined;
  if (typeof value !== 'object' || value === null || (value as Part).kind !== kind) {
    throw invalidInput(`Create ${kind} with ${kind}() from excel-bridge`);
  }
  return value as T;
};

export const sheetPrXml = (view?: SheetViewPart, page?: PageSetupPart): string => {
  const children = (view?.sheetPrXml ?? '') + (page?.sheetPrXml ?? '');
  return children ? `\n  <sheetPr>${children}</sheetPr>` : '';
};

export const printDefinedNames = (
  sheetNames: string[],
  pages: Array<PageSetupPart | undefined>
): DefinedName[] =>
  pages.flatMap((page, index) => page?.printNames(sheetNames[index], index) ?? []);
