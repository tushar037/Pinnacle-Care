import type { ChartSpec, CleaningRuleConfig, ExcelThemeId, SheetRow } from '../types/sheet';

export type LiveBroadcastMessage =
  | { type: 'cell_update'; senderId: string; datasetId: string; rowId: string; colIndex: number; value: string }
  | { type: 'row_add'; senderId: string; datasetId: string; row: SheetRow }
  | { type: 'row_delete'; senderId: string; datasetId: string; rowId: string }
  | { type: 'row_replace'; senderId: string; datasetId: string; row: SheetRow }
  | { type: 'meta_update'; senderId: string; datasetId: string; title: string; subtitle: string }
  | { type: 'theme_update'; senderId: string; datasetId: string; themeId: ExcelThemeId }
  | { type: 'charts_update'; senderId: string; datasetId: string; charts: ChartSpec[] }
  | { type: 'rules_update'; senderId: string; datasetId: string; rules: CleaningRuleConfig[]; rows: SheetRow[] };

const CHANNEL_NAME = 'sheetcraft_live_sync_v1';

export type LiveBroadcastPayload =
  | { type: 'cell_update'; datasetId: string; rowId: string; colIndex: number; value: string }
  | { type: 'row_add'; datasetId: string; row: SheetRow }
  | { type: 'row_delete'; datasetId: string; rowId: string }
  | { type: 'row_replace'; datasetId: string; row: SheetRow }
  | { type: 'meta_update'; datasetId: string; title: string; subtitle: string }
  | { type: 'theme_update'; datasetId: string; themeId: ExcelThemeId }
  | { type: 'charts_update'; datasetId: string; charts: ChartSpec[] }
  | { type: 'rules_update'; datasetId: string; rules: CleaningRuleConfig[]; rows: SheetRow[] };

export function createLiveChannel(onMessage: (msg: LiveBroadcastMessage) => void) {
  const senderId = `tab-${Math.random().toString(36).slice(2, 10)}`;
  if (typeof BroadcastChannel === 'undefined') {
    return {
      senderId,
      post: (_payload: LiveBroadcastPayload) => {},
      close: () => {},
    };
  }

  const channel = new BroadcastChannel(CHANNEL_NAME);
  channel.onmessage = (event: MessageEvent<LiveBroadcastMessage>) => {
    const data = event.data;
    if (!data || data.senderId === senderId) return;
    onMessage(data);
  };

  return {
    senderId,
    post: (payload: LiveBroadcastPayload) => {
      try {
        channel.postMessage({ ...payload, senderId } as LiveBroadcastMessage);
      } catch {
        // Ignore serialization issues
      }
    },
    close: () => {
      channel.close();
    },
  };
}
