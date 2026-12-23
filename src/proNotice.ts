/**
 * Pro prompt on a Notice: once per Obsidian session, never for Pro users,
 * and never again after "Don't show again" (stored in data.json).
 * Nothing is sent anywhere.
 */

export const SEE_PRO_LABEL = 'See Sheetwise Pro';
export const DONT_SHOW_AGAIN_LABEL = "Don't show again";
export const CROSS_PLUGIN_LINE = 'Moving other files? Importwise imports Word/Google Docs, Binderwise imports Scrivener projects, Passagewise imports ebook highlights.';
export const PASSAGEWISE_PLUGIN_URL = 'obsidian://show-plugin?id=passagewise';
export const IMPORTWISE_PLUGIN_URL = 'obsidian://show-plugin?id=importwise';
export const BINDERWISE_PLUGIN_URL = 'obsidian://show-plugin?id=binderwise';

export interface ProPromptGate {
	isPro: boolean;
	dismissed: boolean;
	shownThisSession: boolean;
}

/** Whether the Pro prompt (and the cross-plugin line under it) may appear. */
export function shouldShowProPrompt(g: ProPromptGate): boolean {
	return !g.isPro && !g.dismissed && !g.shownThisSession;
}

/** Line for a free single-table import of a workbook with more than one sheet. */
export function multiSheetOfferText(sheetCount: number): string | null {
	if (sheetCount <= 1) return null;
	return 'This workbook has ' + sheetCount + ' sheets; Sheetwise Pro imports all of them at once.';
}

interface NoticeParent {
	createDiv(o?: { cls?: string; text?: string }): NoticeParent;
	createEl(tag: 'button' | 'a', o?: { cls?: string; text?: string; href?: string; attr?: Record<string, string> }): NoticeParent;
	appendText(text: string): void;
	addEventListener(type: 'click', l: () => void): void;
}

/**
 * Appends the Pro line, See Sheetwise Pro / Don't show again, and one
 * cross-plugin line. Call only when shouldShowProPrompt is true.
 */
export function renderProPrompt<T extends NoticeParent>(
	parent: T,
	prompt: string,
	actions: { open: () => void; dismiss: () => void },
): T {
	const box = parent.createDiv({ cls: 'sheetwise-notice-pro' }) as T;
	box.createDiv({ cls: 'sheetwise-notice-text', text: prompt });
	const row = box.createDiv({ cls: 'sheetwise-notice-actions' }) as T;
	row.createEl('button', { cls: 'mod-cta', text: SEE_PRO_LABEL, attr: { type: 'button' } }).addEventListener('click', actions.open);
	row.createEl('button', { text: DONT_SHOW_AGAIN_LABEL, attr: { type: 'button' } }).addEventListener('click', actions.dismiss);
	const more = box.createDiv({ cls: 'sheetwise-notice-more' }) as T;
	more.appendText('Moving other files? ');
	more.createEl('a', { text: 'Importwise', href: IMPORTWISE_PLUGIN_URL });
	more.appendText(' imports Word/Google Docs, ');
	more.createEl('a', { text: 'Binderwise', href: BINDERWISE_PLUGIN_URL });
	more.appendText(' imports Scrivener projects, ');
	more.createEl('a', { text: 'Passagewise', href: PASSAGEWISE_PLUGIN_URL });
	more.appendText(' imports ebook highlights.');
	return box;
}
