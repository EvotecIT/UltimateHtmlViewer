import { IGzipReportProgress } from './ReportHtmlResponseHelper';

export function createGzipReportProgress(
  container: HTMLElement,
  controller: AbortController,
  actionClass: string,
): { update: (progress: IGzipReportProgress) => void; remove: () => void } {
  let panel: HTMLDivElement | undefined;
  let status: HTMLSpanElement | undefined;
  let lastMiB: number | undefined;
  return {
    update: ({ inflatedBytes }) => {
      if (controller.signal.aborted) {
        return;
      }
      if (!panel) {
        panel = document.createElement('div');
        panel.className = actionClass;
        status = document.createElement('span');
        status.setAttribute('role', 'status');
        const cancel = document.createElement('button');
        cancel.type = 'button';
        cancel.textContent = 'Cancel';
        cancel.addEventListener('click', () => controller.abort(), { once: true });
        panel.append(status, ' ', cancel);
        container.appendChild(panel);
      }
      const mib = Math.floor(inflatedBytes / (1024 * 1024));
      if (status && lastMiB !== mib) {
        status.textContent = mib > 0 ? `Opening gzip report… ${mib} MiB expanded` : 'Opening gzip report…';
        lastMiB = mib;
      }
    },
    remove: () => panel?.remove(),
  };
}
