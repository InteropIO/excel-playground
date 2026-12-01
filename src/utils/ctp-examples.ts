import { CTPDescriptor, OHLCDescriptor } from '../io-excel-service';

export const generateOhlc = (count = 100): OHLCDescriptor[] => {
  const d = new Date(2025, 0, 1, 10);
  let p = 100;
  return Array.from({ length: count }, () => {
    const o = p;
    const h = o + Math.random() * 5;
    const l = o - Math.random() * 5;
    const c = l + Math.random() * (h - l);
    const r = { open: o, high: h, low: l, close: c, dateTime: d.toISOString() };
    d.setDate(d.getDate() + 1);
    p = c;
    return r;
  });
};

export const validationScrollBox = (): CTPDescriptor => ({
  id: 'validationScrollBox',
  title: 'Validation',
  dockPosition: 'msoCTPDockPositionLeft',
  ui: {
    type: 'ScrollBox',
    id: 'validationScrollBox',
    backColor: '#2E2E2E',
    children: Array.from({ length: 25 }, (_, i) => ({
      type: 'Label' as const,
      id: `lbl${i + 1}`,
      text: `A${i + 1} should be a positive int`,
      foreColor: '#FF0000'
    }))
  }
});

export const buttonBox = (): CTPDescriptor => ({
  id: 'buttonBox',
  title: 'Actions',
  dockPosition: 'msoCTPDockPositionRight',
  ui: {
    type: 'Panel',
    children: [
      { type: 'Button', id: 'btn1', text: 'Send something', callback: { callbackId: 'cor1' } },
      { type: 'Button', id: 'btn2', text: 'Send more', callback: { callbackId: 'cor2' } },
      { type: 'Button', id: 'btn3', text: 'Validate', callback: { callbackId: 'cor3' } }
    ]
  }
});

const pricingPanel = (id: string, backColor: string, text: string) => ({
  type: 'Panel' as const,
  id: `pnl${id}`,
  backColor,
  margin: { top: 5, bottom: 5, left: 5, right: 5 },
  children: [
    {
      type: 'Button' as const,
      id: `btn${id}`,
      text,
      margin: { top: 5, bottom: 5, left: 10, right: 10 },
      callback: { callbackId: `pricing-${id.toLowerCase()}` }
    }
  ]
});

export const pricingPanelCtp = (): CTPDescriptor => ({
  id: 'pricingPanelCTP',
  title: 'Pricing Systems',
  dockPosition: 'msoCTPDockPositionLeft',
  visible: true,
  ui: {
    type: 'Panel',
    id: 'mainPanel',
    margin: { top: 10, left: 10, bottom: 10, right: 10 },
    children: [
      pricingPanel('Bloomberg', '#FFE0E0', 'Bloomberg Pricing'),
      { type: 'Border', id: 'sep1', margin: { top: 2, bottom: 2 } },
      pricingPanel('Fidessa', '#E0FFE0', 'Fidessa Pricing'),
      { type: 'Border', id: 'sep2', margin: { top: 2, bottom: 2 } },
      pricingPanel('Redburn', '#E0E0FF', 'Redburn Pricing')
    ]
  }
});

export const plotCandles = (): CTPDescriptor => ({
  id: 'plot1',
  title: 'Plot Systems',
  dockPosition: 'msoCTPDockPositionTop',
  visible: true,
  ui: {
    type: 'Plot',
    minHeight: 200,
    plot: { ohlc: generateOhlc() }
  }
});

export const plotBars = (): CTPDescriptor => ({
  id: 'plotBars',
  title: 'Plot Bars',
  dockPosition: 'msoCTPDockPositionTop',
  ui: {
    type: 'Plot',
    minHeight: 200,
    plot: {
      title: 'Sales by quarter',
      bars: ['Q1', 'Q2', 'Q3', 'Q4'].map((label, i) => ({
        position: i + 1,
        value: [120, 90, 150, 110][i],
        label
      }))
    }
  }
});

export const webViewCtp = (url = 'https://interop.io'): CTPDescriptor => ({
  id: 'webViewCTP',
  title: 'Web',
  dockPosition: 'msoCTPDockPositionRight',
  ui: {
    type: 'WebView',
    id: 'webView',
    text: url
  }
});
