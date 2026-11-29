import React, { useState } from 'react';
import { ArrowUpRight, X } from 'lucide-react';

const EXCEL_TEMPLATE_CTA_URL =
  'https://theseusworkshop.com/l/qihgnj?utm_source=github&utm_medium=repo_about&utm_campaign=lead_magnet&utm_content=travel-agency-accounting-excel-template';

export const StickyCtaBar: React.FC = () => {
  const [isDismissed, setIsDismissed] = useState(false);

  if (isDismissed) {
    return null;
  }

  return (
    <aside
      aria-label="Free Early-Access Excel Template"
      className="sticky top-[56px] z-20 w-full bg-[var(--color-bg)] border-b border-[var(--color-border)]"
    >
      <div className="w-full max-w-[1400px] mx-auto px-4 sm:px-10 py-1.5 flex items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 min-w-0 text-[11.5px] text-[var(--color-muted)] leading-snug">
          <span className="truncate sm:whitespace-normal">
            Browser sandbox — Download the offline SMB B2B Travel Agency Excel template (.xlsx) with{' '}
            <span className="text-[var(--color-primary)] font-medium">Free Early Access</span>.
          </span>

          <a
            href={EXCEL_TEMPLATE_CTA_URL}
            target="_blank"
            rel="noopener noreferrer"
            className="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-[var(--insight-bg)] border border-[rgba(34,81,255,0.2)] text-[var(--color-accent)] font-medium hover:bg-[rgba(34,81,255,0.1)] transition-colors whitespace-nowrap"
          >
            <span>Get Free Early Access (.xlsx)</span>
            <ArrowUpRight className="w-3 h-3" />
          </a>
        </div>

        <button
          type="button"
          onClick={() => setIsDismissed(true)}
          aria-label="Dismiss notice"
          title="Dismiss notice"
          className="p-1 rounded text-[var(--color-muted)]/70 hover:text-[var(--color-primary)] transition-colors cursor-pointer shrink-0"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
    </aside>
  );
};
