/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
type ChartPreview = { node: HTMLElement; render: () => HTMLElement };

export function mountSheetChartViewport(viewport: HTMLElement, charts: ChartPreview[]): () => void {
  const preview = new Map(charts.map(chart => [chart.node, chart]));
  const pending = new Map<HTMLElement, number>();
  const visible = (node: HTMLElement) => {
    const view = viewport.getBoundingClientRect();
    const chart = node.getBoundingClientRect();
    return viewport.isConnected && node.isConnected && chart.width > 0 && chart.height > 0
      && chart.left < view.right && view.left < chart.right && chart.top < view.bottom && view.top < chart.bottom;
  };
  const cancel = (node: HTMLElement) => {
    const id = pending.get(node);
    if (id !== undefined) cancelIdleCallback(id);
    pending.delete(node);
    if (preview.has(node)) node.dataset.chartPreview = 'waiting';
  };
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      const node = entry.target;
      if (!(node instanceof HTMLElement)) continue;
      const chart = preview.get(node);
      if (!chart) continue;
      if (!entry.isIntersecting || !visible(node)) {
        cancel(node);
        continue;
      }
      if (pending.has(node)) continue;
      const id = requestIdleCallback(function paintChart() {
        if (pending.get(node) !== id) return;
        pending.delete(node);
        if (!visible(node)) {
          node.dataset.chartPreview = 'waiting';
          return;
        }
        node.prepend(chart.render());
        node.dataset.chartPreview = 'painted';
        observer.unobserve(node);
        preview.delete(node);
      }, { timeout: 250 });
      pending.set(node, id);
      node.dataset.chartPreview = 'queued';
    }
  }, { root: viewport });
  for (const { node } of charts) {
    node.dataset.chartPreview = 'waiting';
    observer.observe(node);
  }
  return () => {
    for (const node of pending.keys()) cancel(node);
    observer.disconnect();
    preview.clear();
  };
}
