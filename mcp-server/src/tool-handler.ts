import { z } from 'zod/v3';
import { batchConvert, batchTool, validateSize, type FileOutput } from './batch-convert.js';
import { Converter, harmonize, isBatchFormat, renderHtml, type BatchFormat, type ConversionOptions } from './conversions.js';
import { htmlToMarkdown } from './html-import.js';
import { repairMarkdown, lintMarkdown } from './markdown-repair.js';
import { extractCodeBlocks, extractLinks, generateTOC, analyzeDocument, extractStructure } from './document-analysis.js';

const text = (value: string) => ({ content: [{ type: 'text' as const, text: value }] });
const json = (value: unknown) => text(JSON.stringify(value, null, 2));

async function output(content: string | Buffer, format: BatchFormat | 'png', files?: FileOutput, outputPath?: string) {
    if (outputPath && files) {
        const filePath = await files.save(outputPath, content, format);
        return json({
            success: true, message: `Successfully saved to ${filePath}`,
            file_path: filePath, file_size_bytes: Buffer.byteLength(content), format,
        });
    }
    if (typeof content === 'string') return text(content);

    // Single-file tools return metadata. Batch results carry complete files.
    return json({
        success: true, format, file_size_bytes: content.length,
        description: `Generated ${format.toUpperCase()} binary content`,
        hint: files ? `Call this tool again with 'output_path' to save the file as output.${format}.`
            : format === 'png' ? 'Use the local stdio server to save a full PNG.'
                : `Use batch_convert with format '${format}' for the complete base64 file.`,
        base64_preview: content.subarray(0, 75).toString('base64') + '...',
        full_base64_length: Math.ceil(content.length / 3) * 4,
    });
}

const documentOptions = z.object({
    output_path: z.string().min(1).optional(),
    title: z.string().optional(),
    harmonize: z.boolean().optional(),
    max_depth: z.number().int().min(1).max(6).optional(),
});

export async function callTool(name: string, args: Record<string, unknown> = {}, options: ConversionOptions, files?: FileOutput) {
    const converter = new Converter(options);
    try {
        if (!files && (args.output_path !== undefined || args.output_dir !== undefined)) {
            throw new Error('File output is unavailable over HTTP. Omit output_path and output_dir for inline results.');
        }
        // Batch documents have their own markdown fields, never a top-level one.
        if (name === batchTool.name) {
            const result = await batchConvert(args, converter, options, files);
            return { ...json(result), ...(result.summary.successful === 0 && { isError: true }) };
        }

        const parsed = documentOptions.safeParse(args);
        if (!parsed.success) {
            const issue = parsed.error.issues[0];
            throw new Error(`Invalid ${issue.path.join('.')}: ${issue.message}`);
        }
        const { output_path: outputPath, title, harmonize: normalize, max_depth: depth } = parsed.data;
        if (name === 'html_to_markdown') {
            if (typeof args.html !== 'string' || !args.html) throw new Error('HTML content is required');
            validateSize(args.html, options.max_input_bytes);
            return await output(htmlToMarkdown(args.html), 'md', files, outputPath);
        }

        const { markdown } = args;
        if (typeof markdown !== 'string' || !markdown) throw new Error('Markdown content is required');
        validateSize(markdown, options.max_input_bytes);

        switch (name) {
            case 'generate_html': return text(await renderHtml(markdown, title || options.default_title, options.html_theme));
            case 'repair_markdown': return await output(repairMarkdown(markdown), 'md', files, outputPath);
            case 'lint_markdown': return json(lintMarkdown(markdown));
            case 'extract_code_blocks': return json(extractCodeBlocks(markdown));
            case 'extract_links': return json(extractLinks(markdown));
            case 'generate_toc': return text(generateTOC(markdown, depth));
            case 'analyze_document': return json(analyzeDocument(markdown));
            case 'extract_structure': return json(extractStructure(markdown));
            case 'harmonize_markdown': return await output(await harmonize(markdown), 'md', files, outputPath);
            case 'convert_to_md': return await output(normalize ? await harmonize(markdown) : markdown, 'md', files, outputPath);
        }

        const format = name.slice('convert_to_'.length);
        if (!name.startsWith('convert_to_') || (format !== 'image' && !isBatchFormat(format))) {
            throw new Error(`Unknown tool: ${name}`);
        }
        const target = format === 'image' ? 'png' : format;
        const content = await converter.convert(target, markdown, title || options.default_title);
        return await output(content, target, files, outputPath);
    } catch (error) {
        return { ...text(`Error: ${error instanceof Error ? error.message : String(error)}`), isError: true };
    } finally {
        await converter.close();
    }
}
