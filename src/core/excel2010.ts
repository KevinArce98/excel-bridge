import { EXCEL_2010_ICON_SET, ICON_SET } from './rule-names';
import type { IconSetIcon } from './types';

export const X14_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';

export const XM_NAMESPACE = 'http://schemas.microsoft.com/office/excel/2006/main';

export const RULE_LINK_URI = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}';

export const CONDITIONAL_FORMATTINGS_URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';

export const NEGATIVE_BAR_COLOR = '#FF0000';

export const AXIS_COLOR = '#000000';

export const DEFAULT_MIN_LENGTH = 10;

export const DEFAULT_MAX_LENGTH = 90;

export const iconCount = (set: string): number => (set === 'NoIcons' ? 1 : Number(set[0]));

export const isIcon = (icon: IconSetIcon): boolean =>
  (icon?.set === 'NoIcons' || ICON_SET.test(icon?.set) || EXCEL_2010_ICON_SET.test(icon?.set)) &&
  Number.isInteger(icon.index) &&
  icon.index >= 0 &&
  icon.index < iconCount(icon.set);
