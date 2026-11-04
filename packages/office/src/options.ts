import type {
  OfficeFontOptions,
  OfficeHyperlinkActivateEvent,
  OfficeWarning,
} from './publicTypes';
/** 原生音视频保留外部资源默认禁止的策略。 */
export interface OfficeMediaOptions {
  allowExternal?: boolean;
  download?: boolean;
}
/** Office 专属解析选项不进入通用 Core；解析与原生视图均不依赖宿主框架。 */
export interface OfficeOptions {
  fonts?: OfficeFontOptions;
  media?: false | OfficeMediaOptions;
  onWarning?(warning: OfficeWarning): void;
  onHyperlinkActivate?(event: OfficeHyperlinkActivateEvent): void;
  worker?: 'auto' | 'always' | 'never';
  workerFactory?: () => Worker;
  /**
   * 电子表格数字格式使用的 BCP 47 语言，默认 en-US。
   * 格式代码里的 `[$SYM-LCID]` 在未显式传入时优先决定分隔符。
   */
  numberLocale?: string;
  resourcePolicy?: {
    maxFileBytes?: number;
    timeoutMs?: number;
    maxArchiveEntries?: number;
    maxArchiveEntryBytes?: number;
    maxArchiveInflatedBytes?: number;
    maxCompressionRatio?: number;
  };
}
