import { Document, Packer, Paragraph, TextRun } from 'docx';
import { extractPdfText } from './readPublishArticle';

const CJK = /[\u4e00-\u9fff]/;

function joinLine(current: string, line: string): string {
    if (!current) return line;
    const left = current.slice(-1);
    const right = line[0] || '';
    if (CJK.test(left) && CJK.test(right)) return current + line;
    return `${current} ${line}`;
}

const SENTENCE_END = /[。！？.!?]$/;

/** A short line with no sentence ending is a title or name, not a wrapped body line. */
function isShortHeading(line: string): boolean {
    return line.length <= 16 && !SENTENCE_END.test(line);
}

/** PDF text is one visual line per row. Join wrapped rows into paragraphs. */
export function pdfTextToParagraphs(text: string): string[] {
    const paragraphs: string[] = [];
    for (const block of text.split(/\n{2,}/)) {
        const lines = block.split(/\n/).map((line) => line.trim()).filter(Boolean);
        let current = '';
        for (const line of lines) {
            if (isShortHeading(line)) {
                if (current) paragraphs.push(current);
                paragraphs.push(line);
                current = '';
                continue;
            }
            current = joinLine(current, line);
            if (SENTENCE_END.test(line)) {
                paragraphs.push(current);
                current = '';
            }
        }
        if (current) paragraphs.push(current);
    }
    return paragraphs;
}

function isHeading(text: string): boolean {
    return text.length <= 40 && !/[。！？.!?]$/.test(text);
}

/** Read the PDF's text layer and save it as a .docx. Images and the original layout are not kept. */
export async function convertPdfFileToDocx(file: File): Promise<File> {
    let text = '';
    try {
        text = await extractPdfText(await file.arrayBuffer(), 500);
    } catch (error) {
        const reason = error instanceof Error ? error.message : String(error);
        throw new Error(`无法读取「${file.name}」：${reason}`);
    }
    const paragraphs = pdfTextToParagraphs(text);
    if (paragraphs.join('').replace(/\s+/g, '').length < 8) {
        throw new Error(`「${file.name}」里没有可复制的文字，不能转成 Word。扫描件需要先做文字识别。`);
    }
    const doc = new Document({
        sections: [{
            children: paragraphs.map((paragraph) => new Paragraph({
                spacing: { after: 160, line: 360 },
                indent: isHeading(paragraph) ? undefined : { firstLine: 480 },
                children: [new TextRun({
                    text: paragraph,
                    size: 24,
                    font: { ascii: 'Times New Roman', hAnsi: 'Times New Roman', eastAsia: '宋体' },
                })],
            })),
        }],
    });
    const blob = await Packer.toBlob(doc);
    const base = file.name.replace(/\.pdf$/i, '').trim() || 'document';
    return new File([blob], `${base}.docx`, {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
}
