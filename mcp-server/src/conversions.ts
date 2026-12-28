import { Document, LevelFormat, Packer } from 'docx';
import { escapeText } from 'entities';
import type { PaperFormat, PDFOptions } from 'puppeteer-core';
import { unified } from 'unified';
import remarkParse from 'remark-parse';
import remarkGfm from 'remark-gfm';
import remarkMath from 'remark-math';
import remarkStringify from 'remark-stringify';
import remarkRehype from 'remark-rehype';
import rehypeKatex from 'rehype-katex';
import rehypeStringify from 'rehype-stringify';
import {
    cleanMarkdownText, generateCSV, generateJSON, generateXML, generateXLSXIndex,
    parseMarkdownToDocx, parseMarkdownToLaTeX, parseMarkdownToRTF,
} from './core-exports.js';
import {
    markdownToSlack, markdownToDiscord, markdownToJira, markdownToConfluence,
    markdownToAsciiDoc, markdownToRST, markdownToMediaWiki, markdownToBBCode,
    markdownToTextile, markdownToOrgMode,
} from './platform-converters.js';
import { markdownToEmailHtml } from './email-html.js';

// The CLI and serverless builds use different Puppeteer releases. Only the
// public operations needed by the renderer have to match across versions.
interface RenderBrowser {
    newPage(): Promise<{
        setContent(html: string): Promise<void>;
        pdf(options: Pick<PDFOptions, 'format' | 'margin'>): Promise<Uint8Array>;
        screenshot(options: { fullPage: true }): Promise<Uint8Array>;
        close(): Promise<void>;
    }>;
    close(): Promise<void>;
}

export interface ConversionOptions {
    getBrowser: () => Promise<RenderBrowser>;
    max_input_bytes: number;
    default_title: string;
    pdf_page_format?: string;
    pdf_margin?: string;
    html_theme?: string;
}

export const batchExtensions = {
    txt: 'txt', csv: 'csv', json: 'json', xml: 'xml', xlsx: 'xlsx',
    latex: 'tex', rtf: 'rtf', docx: 'docx', pdf: 'pdf', html: 'html',
    md: 'md', email_html: 'email.html',
    slack: 'slack.txt', discord: 'discord.txt', jira: 'jira.txt', confluence: 'confluence.txt',
    asciidoc: 'adoc', rst: 'rst', mediawiki: 'mediawiki.txt', bbcode: 'bbcode.txt',
    textile: 'textile.txt', orgmode: 'org',
};
export type BatchFormat = keyof typeof batchExtensions;

export function isBatchFormat(format: string): format is BatchFormat {
    return Object.hasOwn(batchExtensions, format);
}

const parser = unified().use(remarkParse).use(remarkGfm).use(remarkMath);
const harmonizer = parser().use(remarkStringify, {
    bullet: '-', fence: '`', fences: true, incrementListMarker: true, listItemIndent: 'one',
});
const htmlProcessor = parser().use(remarkRehype).use(rehypeKatex).use(rehypeStringify);

export async function harmonize(markdown: string) {
    return String(await harmonizer.process(markdown));
}

export async function renderHtml(markdown: string, title: string, theme?: string) {
    const body = String(await htmlProcessor.process(markdown));
    const dark = theme === 'dark';
    const border = dark ? '#334155' : '#ddd';
    const stylesheet = body.includes('class="katex"')
        ? '<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/katex@0.16.27/dist/katex.min.css">'
        : '';
    return `<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>${escapeText(title)}</title>
    ${stylesheet}
    <style>
        body { font-family: system-ui, -apple-system, sans-serif; padding: 40px; line-height: 1.6; max-width: 800px; margin: 0 auto; ${dark ? 'background: #1a1a2e; color: #e0e0e0;' : 'background: white; color: #1a1a1a;'} }
        img { max-width: 100%; }
        pre, code { background: ${dark ? '#16213e' : '#f4f4f4'}; border-radius: 5px; }
        pre { padding: 15px; overflow-x: auto; }
        code { padding: 2px 4px; }
        table { border-collapse: collapse; width: 100%; margin: 1em 0; }
        th, td { border: 1px solid ${border}; padding: 8px; text-align: left; }
        th { background-color: ${dark ? '#0f3460' : '#f2f2f2'}; }
        blockquote { border-left: 4px solid ${border}; margin: 0; padding-left: 1em; color: ${dark ? '#94a3b8' : '#666'}; }
    </style>
</head>
<body>${body}</body>
</html>`;
}

// Share one lazy browser launch across the PDFs in a request.
export class Converter {
    private browser?: Promise<RenderBrowser>;
    private options: ConversionOptions;

    constructor(options: ConversionOptions) {
        this.options = options;
    }

    async close() {
        // A launch failure has already been reported by the affected conversion.
        const browser = await this.browser?.catch(() => undefined);
        await browser?.close();
    }

    async convert(format: BatchFormat | 'png', markdown: string, title: string): Promise<string | Buffer> {
        switch (format) {
            case 'txt': return cleanMarkdownText(markdown);
            case 'md': return markdown;
            case 'csv': return generateCSV(markdown);
            case 'json': return generateJSON(markdown, title);
            case 'xml': return generateXML(markdown, title);
            case 'xlsx': return generateXLSXIndex(markdown);
            case 'latex': return parseMarkdownToLaTeX(markdown);
            case 'rtf': return parseMarkdownToRTF(markdown);
            case 'email_html': return markdownToEmailHtml(markdown);
            case 'slack': return markdownToSlack(markdown);
            case 'discord': return markdownToDiscord(markdown);
            case 'jira': return markdownToJira(markdown);
            case 'confluence': return markdownToConfluence(markdown);
            case 'asciidoc': return markdownToAsciiDoc(markdown);
            case 'rst': return markdownToRST(markdown);
            case 'mediawiki': return markdownToMediaWiki(markdown);
            case 'bbcode': return markdownToBBCode(markdown);
            case 'textile': return markdownToTextile(markdown);
            case 'orgmode': return markdownToOrgMode(markdown);
            case 'docx': {
                const { elements, footnotes } = parseMarkdownToDocx(markdown);
                const doc = new Document({
                    title, sections: [{ children: elements }], footnotes,
                    numbering: { config: [{
                        reference: 'default-numbering',
                        levels: Array.from({ length: 9 }, (_, level) => ({
                            level, format: LevelFormat.DECIMAL, text: `%${level + 1}.`,
                            style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
                        })),
                    }] },
                });
                return Packer.toBuffer(doc);
            }
            case 'html': return renderHtml(markdown, title, this.options.html_theme);
            case 'png':
            case 'pdf': {
                this.browser ??= this.options.getBrowser();
                const browser = await this.browser;
                const page = await browser.newPage();
                try {
                    await page.setContent(await renderHtml(markdown, title, this.options.html_theme));
                    if (format === 'png') return Buffer.from(await page.screenshot({ fullPage: true }));
                    const m = this.options.pdf_margin;
                    return Buffer.from(await page.pdf({
                        format: (this.options.pdf_page_format || 'A4') as PaperFormat,
                        margin: m ? { top: m, right: m, bottom: m, left: m } : undefined,
                    }));
                } finally {
                    await page.close();
                }
            }
        }
    }
}
