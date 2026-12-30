import { z } from 'zod/v3';
import { batchExtensions, isBatchFormat, type BatchFormat, type Converter, type ConversionOptions } from './conversions.js';

// Only the local transport supplies this capability. Never take it from tool arguments.
export interface FileOutput {
    createDocument(base: string, title: string): Promise<{ directory: string; name: string }>;
    save(relativePath: string, content: string | Buffer, format: BatchFormat | 'png'): Promise<string>;
}

export const inlineBatchTool = {
    name: 'batch_convert',
    description: 'Convert each Markdown document in items to each requested format. ' +
        'Results are independent per document and format. Returns text or complete base64 for binary files.',
    inputSchema: {
        type: 'object' as const,
        properties: {
            items: {
                type: 'array', minItems: 1,
                items: {
                    type: 'object',
                    properties: {
                        markdown: { type: 'string', minLength: 1, description: 'Markdown source text.' },
                        title: { type: 'string', description: 'Optional document title for metadata and filenames.' },
                    },
                    required: ['markdown'],
                },
            },
            formats: {
                type: 'array', minItems: 1,
                description: `Target formats include ${Object.keys(batchExtensions).join(', ')}. Also accepts email for email_html.`,
                items: { type: 'string', enum: [...Object.keys(batchExtensions), 'email'] },
            },
        },
        required: ['items', 'formats'],
    },
    annotations: {
        title: 'Batch Convert Markdown', readOnlyHint: true, destructiveHint: false,
        idempotentHint: false, openWorldHint: true,
    },
};

export const batchTool = {
    ...inlineBatchTool,
    description: inlineBatchTool.description + ' Set output_dir to save files locally instead.',
    inputSchema: {
        ...inlineBatchTool.inputSchema,
        properties: {
            ...inlineBatchTool.inputSchema.properties,
            output_dir: {
                type: 'string', minLength: 1,
                description: 'Relative directory under the export root. Use "." for the root. Creates a new directory per document with numeric suffixes for duplicates.',
            },
        },
    },
    annotations: { ...inlineBatchTool.annotations, readOnlyHint: false },
};

const itemSchema = z.object({ markdown: z.string().min(1), title: z.string().optional() });

export function validateSize(input: string, maxBytes: number) {
    if (Buffer.byteLength(input, 'utf8') > maxBytes) {
        throw new Error(`Input too large: content exceeds the ${maxBytes} byte limit. Please split the document into smaller sections.`);
    }
}

interface BatchResult {
    title: string;
    format: string;
    success: boolean;
    file_path?: string;
    file_size_bytes?: number;
    content?: string;
    error?: string;
}

export async function batchConvert(args: Record<string, unknown>, converter: Converter, options: ConversionOptions, files?: FileOutput) {
    const { items, formats, output_dir: outputDir } = args;
    if (!Array.isArray(items) || !items.length) {
        throw new Error("'items' must be a non-empty array of objects with 'markdown' field");
    }
    if (!Array.isArray(formats) || !formats.length || formats.some(f => typeof f !== 'string' || !f.trim())) {
        throw new Error("'formats' must be a non-empty array of format strings");
    }
    if (outputDir !== undefined && (typeof outputDir !== 'string' || !outputDir.trim())) {
        throw new Error("'output_dir' must be a non-empty directory path");
    }
    if (outputDir && !files) throw new Error('File output is unavailable over HTTP. Omit output_dir for inline results.');

    const results: BatchResult[] = [];
    for (const item of items) {
        const parsed = itemSchema.safeParse(item);
        const title: string = (typeof item?.title === 'string' && item.title) || options.default_title;
        try {
            if (!parsed.success) {
                throw new Error(parsed.error.issues[0].path[0] === 'title'
                    ? 'Document title must be a string' : 'Missing markdown content or invalid markdown type');
            }
            validateSize(parsed.data.markdown, options.max_input_bytes);
        } catch (error) {
            for (const format of formats) {
                results.push({ title, format, success: false, error: error instanceof Error ? error.message : String(error) });
            }
            continue;
        }

        let destination: Awaited<ReturnType<FileOutput['createDocument']>> | undefined;
        const counts = new Map<string, number>();
        for (const format of formats) {
            try {
                const fmt = format === 'email' ? 'email_html' : format;
                if (!isBatchFormat(fmt)) throw new Error(`Unsupported format: ${format}`);
                const content = await converter.convert(fmt, parsed.data.markdown, title);
                if (outputDir && files) {
                    destination ??= await files.createDocument(outputDir, title);
                    const count = (counts.get(fmt) ?? 0) + 1;
                    counts.set(fmt, count);
                    const filename = `${destination.name}${count > 1 ? '_' + count : ''}.${batchExtensions[fmt]}`;
                    const filePath = await files.save(`${destination.directory}/${filename}`, content, fmt);
                    results.push({ title, format, success: true, file_path: filePath, file_size_bytes: Buffer.byteLength(content) });
                } else if (Buffer.isBuffer(content)) {
                    results.push({ title, format, success: true, file_size_bytes: content.length, content: content.toString('base64') });
                } else {
                    results.push({ title, format, success: true, content });
                }
            } catch (error) {
                results.push({ title, format, success: false, error: error instanceof Error ? error.message : String(error) });
            }
        }
    }
    const successful = results.filter(result => result.success).length;
    const summary = {
        total_conversions: results.length, successful, failed: results.length - successful,
        items_processed: items.length, formats_requested: formats.length,
    };
    return { summary, results };
}
