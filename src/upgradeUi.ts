/**
 * Shared Free vs Pro comparison table, bundle CTA, inline license feedback,
 * and gentle one-time milestone notice helpers.
 * Pure DOM (Obsidian createDiv/createEl helpers only), zero telemetry, no network.
 */

export const OBSIDIAN_BUNDLE_URL = 'https://formchime.com/obsidian-bundle/';
export const BUNDLE_BUTTON_LABEL = 'All 6 plugins – US$39 (save $37)';

export interface ComparisonSpec {
	proTitle: string;
	freeItems: readonly string[];
	proItems: readonly string[];
}

export interface LicenseFeedbackState {
	isPro: boolean;
	status: string;
	message: string;
	graceDaysLeft: number;
	hasKey: boolean;
}

export interface MilestoneOfferInput {
	isPro: boolean;
	dismissed: boolean;
	freeUseCount: number;
	threshold: number;
}

export interface MilestoneNoticeSpec {
	text: string;
	proLabel: string;
}

export function shouldShowMilestoneOffer(i: MilestoneOfferInput): boolean {
	return !i.isPro && !i.dismissed && i.freeUseCount >= i.threshold;
}

export function renderComparisonTable(parent: HTMLElement, spec: ComparisonSpec): HTMLElement {
	parent.querySelectorAll('.fc-compare-wrap').forEach((el) => el.remove());
	const wrap = parent.createDiv({ cls: 'fc-compare-wrap' });
	const table = wrap.createEl('table', { cls: 'fc-compare-table' });
	const thead = table.createEl('thead');
	const hrow = thead.createEl('tr');
	hrow.createEl('th', { text: 'Free (included)' });
	hrow.createEl('th', { text: spec.proTitle, cls: 'fc-compare-pro-col' });
	const tbody = table.createEl('tbody');
	const count = Math.max(spec.freeItems.length, spec.proItems.length);
	for (let i = 0; i < count; i++) {
		const tr = tbody.createEl('tr');
		const freeText = spec.freeItems[i] ?? '';
		const proText = spec.proItems[i] ?? '';
		const tdFree = tr.createEl('td');
		if (freeText) {
			tdFree.createSpan({ cls: 'fc-check-free', text: '✓ ' });
			tdFree.appendText(freeText);
		}
		const tdPro = tr.createEl('td', { cls: 'fc-compare-pro-col' });
		if (proText) {
			tdPro.createSpan({ cls: 'fc-check-pro', text: '✓ ' });
			tdPro.appendText(proText);
		}
	}
	wrap.createDiv({
		cls: 'fc-compare-foot',
		text: 'One-time payment · 5 devices · all future updates · 14-day full refund',
	});
	return wrap;
}

export function appendBundleButton(parent: HTMLElement, openUrl: (url: string) => void): HTMLElement {
	parent.querySelectorAll('.fc-bundle-row').forEach((el) => el.remove());
	const row = parent.createDiv({ cls: 'fc-bundle-row' });
	const btn = row.createEl('button', {
		cls: 'fc-bundle-btn',
		text: BUNDLE_BUTTON_LABEL,
		attr: { type: 'button' },
	});
	btn.addEventListener('click', (e) => {
		e.preventDefault();
		e.stopPropagation();
		openUrl(OBSIDIAN_BUNDLE_URL);
	});
	row.createSpan({
		cls: 'fc-bundle-note',
		text: 'Includes Importwise, Streakwise, Docxwise, Passagewise, Sheetwise & Binderwise.',
	});
	return row;
}

export function renderLicenseFeedback(parent: HTMLElement, state: LicenseFeedbackState): HTMLElement | null {
	parent.querySelectorAll('.fc-license-feedback').forEach((el) => el.remove());
	if (state.isPro) {
		const days = state.graceDaysLeft;
		const el = parent.createDiv({
			cls: 'fc-license-feedback fc-license-ok',
			text: `✓ Pro is active · works offline for ${days} more day${days === 1 ? '' : 's'}.`,
		});
		return el;
	}
	if (state.status === 'invalid') {
		const reason = state.message ? ` ${state.message}` : ' Check for typos or manage devices at polar.sh/formchime/portal.';
		const el = parent.createDiv({
			cls: 'fc-license-feedback fc-license-err',
			text: `✕ License key not active.${reason}`,
		});
		return el;
	}
	if (state.hasKey && state.message) {
		const el = parent.createDiv({
			cls: 'fc-license-feedback fc-license-warn',
			text: state.message,
		});
		return el;
	}
	return null;
}

export function renderMilestoneNotice(
	parent: DocumentFragment | HTMLElement,
	spec: MilestoneNoticeSpec,
	actions: { openPro: () => void; openBundle: () => void; dismiss: () => void },
): HTMLElement {
	const box = parent.createDiv({ cls: 'fc-milestone-notice' });
	box.createDiv({ cls: 'fc-milestone-text', text: spec.text });
	const row = box.createDiv({ cls: 'fc-milestone-actions' });
	row.createEl('button', { cls: 'mod-cta', text: spec.proLabel, attr: { type: 'button' } })
		.addEventListener('click', actions.openPro);
	row.createEl('button', { text: 'All 6 plugins – US$39', attr: { type: 'button' } })
		.addEventListener('click', actions.openBundle);
	row.createEl('button', { text: 'Dismiss', attr: { type: 'button' } })
		.addEventListener('click', actions.dismiss);
	return box;
}
