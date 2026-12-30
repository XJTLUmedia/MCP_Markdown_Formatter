import { lstat } from 'node:fs/promises';
import { homedir } from 'node:os';
import * as path from 'node:path';
import { FsSafeError, root, type Root } from '@openclaw/fs-safe';
import { createDirectory } from '@openclaw/fs-safe/advanced';
import { splitSafeRelativePath } from '@openclaw/fs-safe/path';
import sanitizeFilename from 'sanitize-filename';
import type { FileOutput } from './batch-convert.js';
import { batchExtensions } from './conversions.js';

// The operator chooses the root. Bind its real path and identity once, lazily,
// so inline-only conversions never create directories.
async function openExportRoot() {
    const configured = process.env.MCP_OUTPUT_ROOT;
    const policy = { mutationSymlinks: 'reject' } as const;
    if (configured !== undefined) {
        if (!path.isAbsolute(configured)) throw new Error('MCP_OUTPUT_ROOT must be an absolute directory path.');
        const location = path.resolve(configured);
        if (!(await lstat(location)).isDirectory()) {
            throw new Error('MCP_OUTPUT_ROOT must be an existing directory, not a file or symlink.');
        }
        const folder = await root(location, policy);
        if (folder.rootReal === path.parse(folder.rootReal).root) {
            throw new Error('MCP_OUTPUT_ROOT must be a dedicated export directory.');
        }
        return folder;
    }
    const home = await root(homedir(), policy);
    await home.mkdir('Markdown-Exports', { private: true });
    return root(path.join(home.rootReal, 'Markdown-Exports'), policy);
}

let exportRoot: Promise<Root> | undefined;
function getExportRoot() {
    return exportRoot ??= openExportRoot().catch(error => {
        exportRoot = undefined;
        throw error;
    });
}

function relativeName(input: string) {
    const parts = splitSafeRelativePath(input.replaceAll('\\', '/'));
    if (parts.some(part => part.startsWith('.') || part === '~' || sanitizeFilename(part) !== part)) {
        throw new Error('Use a relative export path without hidden or reserved names.');
    }
    return parts.join('/');
}

export const localOutput: FileOutput = {
    async createDocument(base, title) {
        const parent = relativeName(base);
        const folder = await getExportRoot();
        if (parent) await folder.mkdir(parent);
        else await folder.ensureRoot();
        const parentPath = parent ? await folder.resolve(parent) : folder.rootReal;
        // Reserve a fresh directory exclusively, including for simultaneous batches.
        const safe = sanitizeFilename(title, { replacement: '_' }).replace(/^[.~]/, '_');
        const stem = Buffer.byteLength(safe) > 220 ? 'document' : safe || 'document';
        for (let i = 1; ; i++) {
            const name = i === 1 ? stem : `${stem}_${i}`;
            try {
                await createDirectory(path.join(parentPath, name), { mode: 0o700 });
                return { directory: parent ? `${parent}/${name}` : name, name };
            } catch (error) {
                if (!(error instanceof FsSafeError && error.code === 'already-exists')) throw error;
            }
        }
    },

    async save(relativePath, content, format) {
        const filename = relativeName(relativePath);
        const suffix = format === 'png' ? 'png' : batchExtensions[format].split('.').at(-1);
        if (path.posix.extname(filename).toLowerCase() !== `.${suffix}`) {
            throw new Error(`Use a .${suffix} filename for ${format} output.`);
        }
        const folder = await getExportRoot();
        await folder.create(filename, content);
        return path.join(folder.rootReal, filename);
    },
};
