import * as mammoth from 'mammoth';
import { getDocument, GlobalWorkerOptions, version } from 'pdfjs-dist';
import {
    downloadDriveItemContent,
    listFolderFiles,
    listMatchingSubfolderFiles,
    type SharePointFileRef,
    type SiblingFileInfo,
} from './msGraphConfig';

GlobalWorkerOptions.workerSrc = `${import.meta.env.BASE_URL}pdf.worker.min.js?v=${version}`;

type ArticleMeta = {
    title?: string;
    author?: string;
    category?: string;
};

type Log = { doLog: (msg: string, isError?: boolean) => void };

export type PublishArticleText = {
    source: string;
    text: string;
};

export type PublishArticleSearch = PublishArticleText & {
    charCount: number;
    terms: string[];
};

const META_LINE = /^(作者|日期|类别|Author|Date|Category|称呼)[：:\s]/i;
const STOP_START = /^(我们|他们|她们|你们|这个|那个|一个|可以|因为|所以|如果|但是|然而|不是|自己|这样|那样|什么|怎么|没有|已经|还是|或者|以及|并且|因此|于是|就是|也是|还要)/;

const PUBLISH_LICENSE = '《恩语》发布授权许可';

function pickSignedPdf(files: SiblingFileInfo[]): SiblingFileInfo | undefined {
    return files.find((file) => /_signed\.pdf$/i.test(file.name));
}

function compactHead(text: string, length = 160): string {
    return collapseCjkSpaces(text).replace(/\s+/g, '').slice(0, length);
}

function openingHasPublishLicense(text: string): boolean {
    return compactHead(text, 400).includes(PUBLISH_LICENSE);
}

function nameLooksLikeLicensePdf(name: string): boolean {
    const compact = name.replace(/\s+/g, '');
    return /\.pdf$/i.test(name) && (compact.includes('发布授权许可') || compact.includes('文章开头'));
}

function pickPdf(files: SiblingFileInfo[]): SiblingFileInfo | undefined {
    return pickSignedPdf(files) || files.find((file) => /\.pdf$/i.test(file.name));
}

function pickDocx(files: SiblingFileInfo[]): SiblingFileInfo | undefined {
    return files.find((file) => /\.docx$/i.test(file.name) && !file.name.startsWith('~$'));
}

async function extractDocxText(buffer: ArrayBuffer): Promise<string> {
    const result = await mammoth.extractRawText({ arrayBuffer: buffer });
    return collapseCjkSpaces((result.value || '')
        .replace(/[ \t]+/g, ' ')
        .replace(/\n{3,}/g, '\n\n')
        .trim());
}

async function listPublishFiles(msToken: string, mainFolder: string): Promise<SiblingFileInfo[]> {
    try {
        const files = await listFolderFiles(msToken, mainFolder, '4 Publish');
        if (files.length) return files;
    } catch {
        // Folder name may differ slightly (spacing / punctuation).
    }
    return listMatchingSubfolderFiles(msToken, mainFolder, /4\s*publish/i);
}

export async function extractPdfText(buffer: ArrayBuffer, pageLimit = 8): Promise<string> {
    const task = getDocument({ data: new Uint8Array(buffer) });
    const pdf = await task.promise;
    const pages: string[] = [];
    const maxPages = Math.min(pdf.numPages, pageLimit);
    for (let i = 1; i <= maxPages; i++) {
        const page = await pdf.getPage(i);
        const content = await page.getTextContent();
        const parts: string[] = [];
        let lastY: number | null = null;
        for (const item of content.items) {
            if (!('str' in item)) continue;
            const y = Array.isArray(item.transform) ? item.transform[5] : undefined;
            if (lastY != null && typeof y === 'number' && Math.abs(y - lastY) > 8) {
                parts.push('\n');
            }
            parts.push(item.str);
            if ('hasEOL' in item && item.hasEOL) parts.push('\n');
            if (typeof y === 'number') lastY = y;
        }
        const text = parts.join('').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
        if (text) pages.push(text);
    }
    return collapseCjkSpaces(pages.join('\n\n').trim());
}

async function extractPdfOpening(buffer: ArrayBuffer): Promise<string> {
    const task = getDocument({ data: new Uint8Array(buffer) });
    const pdf = await task.promise;
    const page = await pdf.getPage(1);
    const content = await page.getTextContent();
    const text = content.items
        .map((item) => ('str' in item ? item.str : ''))
        .join('');
    return collapseCjkSpaces(text);
}

/** `*_signed.pdf`, or a PDF whose name or opening is 《恩语》发布授权许可. */
export async function pickDefaultPublishSample(
    msToken: string,
    files: SiblingFileInfo[],
): Promise<SiblingFileInfo | undefined> {
    const signed = pickSignedPdf(files);
    if (signed) return signed;
    const named = files.find((file) => nameLooksLikeLicensePdf(file.name));
    if (named) return named;
    for (const file of files) {
        if (!/\.pdf$/i.test(file.name)) continue;
        try {
            const opening = await extractPdfOpening(await downloadDriveItemContent(msToken, file));
            if (openingHasPublishLicense(opening)) return file;
        } catch {
            // Unreadable PDF is not the 范本.
        }
    }
    return pickPdf(files) || pickDocx(files);
}

/** PDF/docx extraction often inserts a space between every Chinese character. */
function collapseCjkSpaces(text: string): string {
    return text.replace(/([\u4e00-\u9fff])[ \t]+(?=[\u4e00-\u9fff])/g, '$1');
}

function compactText(value: string): string {
    return value.replace(/\s+/g, '').trim();
}

/** The signed PDF starts with the 《恩语》 publish-permission form, not the article. */
function isAuthorizationSentence(text: string): boolean {
    const compact = compactText(text);
    if (!compact) return false;
    if (/发布授权许可|我授权|非独家|免版税|保留版权|保留本文/.test(compact)) return true;
    return /Iauthorize|royalty-?free|non-?exclusive|noncommercialministry|retainthecopyright|AIgeneratednarration|WordsofBlessing|AtlantaChineseChristian/i.test(compact);
}

/** English clauses of that form, before the article starts. "to publish…", "digital publications…". */
function isLeadingLicenseFragment(text: string): boolean {
    const compact = compactText(text);
    const chinese = (compact.replace(/恩语/g, '').match(/[\u4e00-\u9fff]/g) || []).length;
    if (chinese >= 8) return false;
    return /publish|authoriz|copyright|ministry|narration|perpetual|exclusive|royalty|distribut|publication|Blessing/i.test(compact);
}

function stripAuthorization(text: string): string {
    const source = collapseCjkSpaces(text);
    const parts = source.split(/(?<=[。！？\n])/);
    let skippingLeading = true;
    const kept: string[] = [];
    for (const part of parts) {
        if (!compactText(part)) continue;
        if (isAuthorizationSentence(part) || (skippingLeading && isLeadingLicenseFragment(part))) {
            continue;
        }
        skippingLeading = false;
        kept.push(part);
    }
    const result = kept.join('').trim();
    return result || source;
}

function sameCompact(a: string, b: string): boolean {
    return !!a && !!b && compactText(a) === compactText(b);
}

function categoryFromArticle(text: string): string {
    const match = collapseCjkSpaces(text).match(/(?:类别|Category)\s*[：:]\s*([^\n\r]{2,20})/i);
    return (match?.[1] || '').replace(/\s+/g, ' ').trim();
}

/** Drop 弟兄/姐妹 so a name still matches the author's other posts. */
function bareAuthorName(author: string): string {
    return author.replace(/\s+/g, '').replace(/(弟兄|姐妹|姊妹|传道|牧师|师母|长老)$/, '').trim();
}

export function extractArticleSearchTerms(text: string, meta: ArticleMeta = {}): string[] {
    const source = stripAuthorization(text);
    const terms: string[] = [];
    const seen = new Set<string>();
    const add = (raw: string) => {
        const value = raw.replace(/\s+/g, ' ').trim();
        const compact = value.replace(/\s+/g, '');
        if (compact.length < 2 || seen.has(compact)) return;
        seen.add(compact);
        terms.push(value);
    };

    add(meta.category || '');
    add(categoryFromArticle(source));
    add(bareAuthorName(meta.author || ''));
    for (const match of source.matchAll(/《([^》]{2,20})》/g)) {
        if (match[1] === '恩语') continue;
        add(match[1]);
    }

    const title = (meta.title || '').replace(/\s+/g, '').trim();
    const author = bareAuthorName(meta.author || '');
    const body = source
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter((line) => line && !META_LINE.test(line) && !sameCompact(line, title) && !sameCompact(line, author))
        .join('\n');
    const sentences = body
        .split(/[。！？；\n]+/)
        .map((sentence) => sentence.replace(/\s+/g, '').trim())
        .filter((sentence) => {
            if (sentence.length < 8) return false;
            if (sameCompact(sentence, title) || sameCompact(sentence, author)) return false;
            return true;
        });

    for (const sentence of sentences.slice(0, 8)) {
        let chunk = sentence.slice(0, 6);
        if (STOP_START.test(chunk) && sentence.length > 8) {
            chunk = sentence.slice(2, 8);
        }
        if (chunk.length >= 4) add(chunk);
        if (terms.length >= 8) break;
    }

    return terms.slice(0, 8);
}

function splitSentences(text: string): string[] {
    return (text.match(/[^。！？]+[。！？]?/g) || [])
        .map((sentence) => sentence.replace(/\s+/g, '').trim())
        .filter((sentence) => sentence.length >= 8);
}

function isMetaOrHeading(line: string, meta: ArticleMeta): boolean {
    const compact = line.replace(/\s+/g, '').trim();
    if (!compact) return true;
    if (META_LINE.test(compact)) return true;
    if (sameCompact(compact, meta.title || '')) return true;
    if (sameCompact(compact, meta.author || '') || sameCompact(compact, bareAuthorName(meta.author || ''))) return true;
    if (/^(前言|后记|序|引言|结语|摘要|概要)$/.test(compact)) return true;
    return false;
}

function isProseSentence(sentence: string, meta: ArticleMeta): boolean {
    const compact = sentence.replace(/\s+/g, '').trim();
    if (compact.length < 15) return false;
    if (isAuthorizationSentence(compact)) return false;
    return !isMetaOrHeading(compact, meta);
}

function joinSentences(sentences: string[]): string {
    return sentences
        .map((sentence) => {
            const text = sentence.trim();
            return /[。！？]$/.test(text) ? text : `${text}。`;
        })
        .join('');
}

function bodyParagraphs(text: string, meta: ArticleMeta): string[] {
    return text
        .split(/\n+/)
        .map((line) => line.replace(/[ \t]+/g, ' ').trim())
        .filter((line) => !isMetaOrHeading(line, meta));
}

const OPENING_STORY = /^(今天|今日|那天|有一天|有一次|记得|早上|早晨|晚上|前几天|那天晚上)/;
const HIGHLIGHT_HINT = /神|主|圣经|信心|祷告|恩典|十字架|耶稣|圣灵|《/;

function allProseSentences(text: string, meta: ArticleMeta): string[] {
    return bodyParagraphs(text, meta).flatMap((paragraph) =>
        splitSentences(paragraph).filter((sentence) => isProseSentence(sentence, meta)));
}

function highlightScore(sentence: string): number {
    const compact = sentence.replace(/\s+/g, '');
    if (OPENING_STORY.test(compact)) return -10;
    if (compact.length < 18 || compact.length > 90) return -5;
    let score = 0;
    if (HIGHLIGHT_HINT.test(compact)) score += 4;
    if (/《[^》]{2,20}》/.test(sentence)) score += 3;
    if (compact.length >= 24 && compact.length <= 70) score += 2;
    return score;
}

function canUseInHighlight(sentence: string): boolean {
    return !OPENING_STORY.test(sentence.replace(/\s+/g, ''));
}

/** Up to 5 consecutive sentences around a highlight, not the whole article. */
function pickHighlight(text: string, meta: ArticleMeta): string | null {
    const sentences = allProseSentences(text, meta);
    if (sentences.length === 0) return null;

    const ranked = sentences
        .map((sentence, index) => ({ sentence, index, score: highlightScore(sentence) }))
        .filter((item) => item.score > 0)
        .sort((a, b) => b.score - a.score || a.index - b.index);

    const center = ranked[0]?.index ?? sentences.findIndex((sentence) => canUseInHighlight(sentence));
    if (center < 0) return null;

    const picked: string[] = [];
    for (let i = center; i < sentences.length && picked.length < 5; i++) {
        if (!canUseInHighlight(sentences[i])) break;
        picked.push(sentences[i]);
    }
    for (let i = center - 1; i >= 0 && picked.length < 3; i--) {
        if (!canUseInHighlight(sentences[i])) break;
        picked.unshift(sentences[i]);
    }
    if (picked.length === 0) return null;
    return joinSentences(picked.slice(0, 5));
}

function writeOwnAbstract(text: string, meta: ArticleMeta): string {
    const title = (meta.title || '').trim();
    const author = (meta.author || '').trim();
    const category = (meta.category || '').trim();
    const books = [...new Set([...text.matchAll(/《([^》]{2,20})》/g)].map((match) => match[1]))].slice(0, 2);
    const written: string[] = [];

    if (title && category) {
        written.push(`这是一篇「${category}」文章，题目是「${title}」`);
    } else if (title) {
        written.push(`本文题目是「${title}」`);
    } else if (category) {
        written.push(`这是一篇关于「${category}」的文章`);
    } else {
        written.push('这是一篇恩语网刊文章');
    }

    written.push(author
        ? `作者${author}在文中分享了自己的经历与思考`
        : '作者在文中分享了相关的经历与思考');

    if (books.length >= 2) {
        written.push(`文章提到《${books[0]}》与《${books[1]}》，并把经文里的看见写进日常处境`);
    } else if (books.length === 1) {
        written.push(`文章围绕《${books[0]}》展开，把经文与生活连在一起谈`);
    } else {
        written.push('文章把信仰里的看见，写进日常的处境与选择里');
    }

    written.push('读者可以从中思想神的带领，以及如何在生活中回应');
    return joinSentences(written.slice(0, 5));
}

/** A short highlight from the article, or a brief written 摘要. */
export function extractArticleAbstract(text: string, meta: ArticleMeta = {}): { abstract: string; foundParagraph: boolean } {
    const source = stripAuthorization(text);
    const excerpt = pickHighlight(source, meta);
    if (excerpt) {
        return { abstract: excerpt, foundParagraph: true };
    }
    const lines = bodyParagraphs(source, meta);
    if (lines.join('').replace(/\s+/g, '').length >= 8) {
        return { abstract: joinSentences(lines.slice(0, 5)), foundParagraph: true };
    }
    return { abstract: writeOwnAbstract(source, meta), foundParagraph: false };
}

function escapeHtml(text: string): string {
    return text
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
}

const BREAK_BOLD = '</b></strong></h1></h2></h3></h4></h5>';
const INDENT = '&nbsp;&nbsp;&nbsp;&nbsp;';

export function formatArticleAbstractHtml(abstract: string): string {
    const text = abstract.trim() ? escapeHtml(abstract) : '（未能生成文章摘要）';
    return `${BREAK_BOLD}<br>${INDENT}${text}`;
}

export const PUBLISH_SAMPLE_MISSING = '没有找到范本。请检查 Publish 文件夹并选择一个文档。';

/** Text of the document chosen as the 发布 范本. */
export async function readPickedArticleText(
    msToken: string,
    file: SharePointFileRef,
    log?: Log,
): Promise<PublishArticleText> {
    const name = file.name || 'file';
    log?.doLog(`processOperation: reading 范本 ${name}`);
    const buffer = await downloadDriveItemContent(msToken, file);
    const text = /\.docx$/i.test(name)
        ? await extractDocxText(buffer)
        : /\.pdf$/i.test(name)
            ? await extractPdfText(buffer)
            : '';
    if (text.length < 8) {
        throw new Error(`Could not extract article text from ${name}`);
    }
    return { source: name, text };
}

export async function readPublishArticleText(
    msToken: string,
    mainFolder: string,
    log?: Log,
): Promise<PublishArticleText> {
    const files = await listPublishFiles(msToken, mainFolder);
    const docx = pickDocx(files);
    const pdf = pickPdf(files);
    if (!docx && !pdf) {
        throw new Error('No docx or pdf in 4 Publish');
    }

    let docxText = '';
    if (docx) {
        log?.doLog(`processOperation: reading publish article text from ${docx.name}`);
        try {
            docxText = await extractDocxText(await downloadDriveItemContent(msToken, docx));
        } catch (error) {
            log?.doLog(`processOperation: could not read ${docx.name}: ${(error as Error)?.message || String(error)}`, true);
        }
    }
    if (docxText.length >= 20) {
        return { source: docx!.name, text: docxText };
    }

    let pdfText = '';
    if (pdf) {
        log?.doLog(`processOperation: reading publish article ${pdf.name}`);
        try {
            pdfText = await extractPdfText(await downloadDriveItemContent(msToken, pdf));
        } catch (error) {
            log?.doLog(`processOperation: could not read ${pdf.name}: ${(error as Error)?.message || String(error)}`, true);
        }
    }

    const best = docxText.length >= pdfText.length
        ? { source: docx?.name || '', text: docxText }
        : { source: pdf?.name || '', text: pdfText };
    if (best.text.length >= 8 && best.source) {
        return { source: best.source, text: best.text };
    }
    throw new Error(`Could not extract article text from 4 Publish (${docx?.name || pdf?.name || 'no file'})`);
}

export async function readPublishArticleForSearch(
    msToken: string,
    mainFolder: string,
    meta: ArticleMeta,
    log?: Log,
): Promise<PublishArticleSearch> {
    const article = await readPublishArticleText(msToken, mainFolder, log);
    return {
        ...article,
        charCount: article.text.length,
        terms: extractArticleSearchTerms(article.text, meta),
    };
}
