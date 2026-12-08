/**
 * File-related tool handlers: list files shared in a conversation, download a
 * file (shared file or assignment attachment) via Microsoft Graph, and view an
 * image pasted into a message.
 */

import { z } from 'zod';
import type { Tool } from '@modelcontextprotocol/sdk/types.js';
import type { RegisteredTool, ToolResult } from './index.js';
import { handleApiResult } from './index.js';
import { getSharedFiles } from '../api/files-api.js';
import { downloadFile } from '../api/graph-files-api.js';
import { getInlineImage } from '../api/ams-api.js';
import {
  DEFAULT_FILES_PAGE_SIZE,
  MAX_FILES_PAGE_SIZE,
  MAX_INLINE_IMAGE_BYTES,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Schemas
// ─────────────────────────────────────────────────────────────────────────────

export const GetSharedFilesInputSchema = z.object({
  conversationId: z.string().min(1),
  pageSize: z.number().min(1).max(MAX_FILES_PAGE_SIZE).optional().default(DEFAULT_FILES_PAGE_SIZE),
  skipToken: z.string().optional(),
});

export const DownloadFileInputSchema = z.object({
  url: z.string().url(),
  outputPath: z.string().min(1),
});

export const GetImageInputSchema = z.object({
  url: z.string().min(1),
  size: z.enum(['preview', 'full']).optional().default('preview'),
});

// ─────────────────────────────────────────────────────────────────────────────
// Tool Definitions
// ─────────────────────────────────────────────────────────────────────────────

const getSharedFilesToolDefinition: Tool = {
  name: 'teams_get_shared_files',
  description: 'Get files and links shared in a Teams conversation. Returns file names, URLs, extensions, sizes, and who shared them. Works for channels, group chats, 1:1 chats, and meeting chats. Use the conversationId from other tools (teams_get_favorites, teams_search, teams_find_channel, teams_get_chat). Supports pagination via skipToken for conversations with many files. To save the contents of a File item locally, pass its webUrl to teams_download_file.',
  inputSchema: {
    type: 'object',
    properties: {
      conversationId: {
        type: 'string',
        description: 'The conversation ID to get shared files for (e.g., "19:abc@thread.tacv2" for a channel, or a chat conversation ID).',
      },
      pageSize: {
        type: 'number',
        description: `Number of items per page (default: ${DEFAULT_FILES_PAGE_SIZE}, max: ${MAX_FILES_PAGE_SIZE})`,
      },
      skipToken: {
        type: 'string',
        description: 'Continuation token from a previous response to get the next page of results.',
      },
    },
    required: ['conversationId'],
  },
};

// ─────────────────────────────────────────────────────────────────────────────
// Handlers
// ─────────────────────────────────────────────────────────────────────────────

async function handleGetSharedFiles(
  input: z.infer<typeof GetSharedFilesInputSchema>
): Promise<ToolResult> {
  const result = await getSharedFiles(input.conversationId, {
    pageSize: input.pageSize,
    skipToken: input.skipToken,
  });

  return handleApiResult(result, (value) => ({
    conversationId: value.conversationId,
    returned: value.returned,
    files: value.files,
    ...(value.skipToken ? { skipToken: value.skipToken, hasMore: true } : { hasMore: false }),
  }));
}

// ─────────────────────────────────────────────────────────────────────────────
// Exports
// ─────────────────────────────────────────────────────────────────────────────

export const getSharedFilesTool: RegisteredTool<typeof GetSharedFilesInputSchema> = {
  definition: getSharedFilesToolDefinition,
  schema: GetSharedFilesInputSchema,
  handler: handleGetSharedFiles,
};

const downloadFileToolDefinition: Tool = {
  name: 'teams_download_file',
  description:
    "Download a Teams file to a local path. Accepts the webUrl of a File item from teams_get_shared_files (SharePoint/OneDrive: chat uploads and channel files, including Doc.aspx viewer links), or the fileUrl of an assignment attachment or submission file from teams_get_assignment (a Microsoft Graph drive-item URL). Link items, Microsoft Forms and non-SharePoint URLs are not files and cannot be downloaded. Saves the raw file to an absolute path on the MCP server machine and returns its name, size, content type and SHA-256. The parent directory must exist and existing files are never overwritten. Streams to disk with no size limit; a transfer that stalls for 30 seconds is cancelled and the partial file removed. Respects the owner's download block. Uses Microsoft Graph via the existing Teams session (no extra sign-in); if Graph is unavailable only this tool fails, and no other Teams tool is affected.",
  inputSchema: {
    type: 'object',
    properties: {
      url: { type: 'string', description: "A File item's webUrl from teams_get_shared_files, or an attachment's fileUrl from teams_get_assignment." },
      outputPath: { type: 'string', description: 'Absolute destination file path on the MCP server machine. Must not already exist; the parent directory must exist.' },
    },
    required: ['url', 'outputPath'],
  },
};

async function handleDownloadFile(
  input: z.infer<typeof DownloadFileInputSchema>
): Promise<ToolResult> {
  const result = await downloadFile(input.url, input.outputPath);
  return handleApiResult(result, (value) => ({ ...value }));
}

export const downloadFileTool: RegisteredTool<typeof DownloadFileInputSchema> = {
  definition: downloadFileToolDefinition,
  schema: DownloadFileInputSchema,
  handler: handleDownloadFile,
};

const getImageToolDefinition: Tool = {
  name: 'teams_get_image',
  description:
    `View an image pasted into a Teams message. Messages from teams_get_thread, teams_get_message, teams_get_activity and teams_get_saved_messages list their pasted images in images (content marks each one as [image N]); pass an entry's url here to get the picture itself as image content you can look at, plus its id, type, pixel size and byte size. size "preview" (default) is the ~800px JPEG Teams shows in the chat, enough to read text in screenshots; "full" is the original upload, often a PNG over 1 MB (max ${MAX_INLINE_IMAGE_BYTES / 1024 / 1024} MB). Only Teams image-service URLs are accepted. Access follows the conversation: an image from a chat you are not in is refused. Files attached to a message are not pasted images: use teams_get_shared_files and teams_download_file for those.`,
  inputSchema: {
    type: 'object',
    properties: {
      url: { type: 'string', description: "The url of an entry in a message's images (a Teams image-service view URL)." },
      size: { type: 'string', enum: ['preview', 'full'], description: 'preview (default, ~800px JPEG) or full (original upload).' },
    },
    required: ['url'],
  },
};

async function handleGetImage(
  input: z.infer<typeof GetImageInputSchema>
): Promise<ToolResult> {
  const result = await getInlineImage(input.url, input.size);
  if (!result.ok) return { success: false, error: result.error };
  const { bytes, ...meta } = result.value;
  return {
    success: true,
    data: { ...meta, sizeBytes: bytes.byteLength },
    images: [{ data: Buffer.from(bytes).toString('base64'), mimeType: meta.mimeType }],
  };
}

export const getImageTool: RegisteredTool<typeof GetImageInputSchema> = {
  definition: getImageToolDefinition,
  schema: GetImageInputSchema,
  handler: handleGetImage,
};

/** All file-related tools. */
export const fileTools = [getSharedFilesTool, downloadFileTool, getImageTool];
