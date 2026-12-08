import type { HostApp, OfficeContextSnapshot, ProposedAction } from '../types/geminiAgent';
import {
  applyExcelAction,
  clearGeminiAgentHighlights,
  jumpToExcelCitation,
  readExcelContext,
  revertExcelAction,
} from './excelAdapter';
import { applyOutlookAction, readOutlookContext } from './outlookAdapter';
import {
  applyPowerPointAction,
  jumpToPowerPointCitation,
  readPowerPointContext,
  revertPowerPointAction,
} from './powerpointAdapter';
import { applyWordAction, jumpToWordCitation, readWordContext, revertWordAction } from './wordAdapter';

declare const Office: any;

export interface OfficeHostBridge {
  mode: 'office_live' | 'simulator';
  hostApp: HostApp;
  getContext: () => Promise<OfficeContextSnapshot>;
  applyAction: (action: ProposedAction, selectedEditIndices?: number[]) => Promise<string>;
  revertAction?: (action: ProposedAction) => Promise<string>;
  clearHighlights?: () => Promise<string>;
  navigateCitation?: (app: HostApp, ref: string) => Promise<void>;
}

export function detectLiveOfficeHost(): HostApp | null {
  try {
    if (typeof Office === 'undefined' || !Office.context || !Office.context.host) {
      return null;
    }
    const h = String(Office.context.host).toLowerCase();
    if (h.includes('excel')) return 'excel';
    if (h.includes('powerpoint')) return 'powerpoint';
    if (h.includes('word')) return 'word';
    if (h.includes('outlook')) return 'outlook';
  } catch {
    return null;
  }
  return null;
}

export function createLiveOfficeBridge(hostApp: HostApp): OfficeHostBridge {
  return {
    mode: 'office_live',
    hostApp,
    getContext: async () => {
      if (hostApp === 'excel') return readExcelContext();
      if (hostApp === 'word') return readWordContext();
      if (hostApp === 'powerpoint') return readPowerPointContext();
      return readOutlookContext();
    },
    applyAction: async (action: ProposedAction, selectedEditIndices?: number[]) => {
      if (hostApp === 'excel') return applyExcelAction(action, selectedEditIndices);
      if (hostApp === 'word') return applyWordAction(action);
      if (hostApp === 'powerpoint') return applyPowerPointAction(action);
      return applyOutlookAction(action);
    },
    revertAction: async (action: ProposedAction) => {
      if (hostApp === 'excel') return revertExcelAction(action);
      if (hostApp === 'word') return revertWordAction(action);
      if (hostApp === 'powerpoint') return revertPowerPointAction(action);
      return 'Action status reverted.';
    },
    clearHighlights: async () => {
      if (hostApp === 'excel') return clearGeminiAgentHighlights();
      return '';
    },
    navigateCitation: async (app: HostApp, ref: string) => {
      if (app === 'excel' && hostApp === 'excel') {
        await jumpToExcelCitation(ref);
      } else if (app === 'word' && hostApp === 'word') {
        await jumpToWordCitation(ref);
      } else if (app === 'powerpoint' && hostApp === 'powerpoint') {
        await jumpToPowerPointCitation(ref);
      }
    },
  };
}
