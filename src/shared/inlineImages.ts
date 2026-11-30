/* global Office */

/*
 * Inline mail images in read mode: Outlook's item.body.getAsync("html")
 * returns embedded images as <img src="cid:..."> references into the
 * message's MIME parts. Those URIs only resolve inside Outlook's own
 * rendering context; in the add-in's result dialog (a separate document on
 * the add-in's origin) they render as broken images. This module rewrites
 * cid: sources into self-contained data: URIs by fetching the referenced
 * attachments via the Office attachments API (Mailbox 1.8
 * getAttachmentContentAsync, availability checked at runtime), so the
 * translated mail copy shows the same inline images as the original.
 *
 * blob: image URLs (seen in some hosts) cannot be rescued: they belong to
 * Outlook's document/origin and the add-in cannot read their bytes, so those
 * stay broken. External https: images already work.
 *
 * The rewrite must ONLY be applied to HTML rendered in the add-in's own
 * documents (dialog copies) - never to HTML written back into a compose
 * body, where cid: references must stay untouched for Outlook.
 */

export interface RewriteInlineImagesResult {
  html: string;
  /** Total cid: src references found in the document. */
  references: number;
  /** Unique content ids referenced. */
  uniqueCids: number;
  /** References replaced with a self-contained data: URI. */
  resolved: number;
  /** References with no fetchable attachment (left as cid:). */
  unresolved: number;
  /** References skipped because the image exceeded a size cap (left as cid:). */
  skippedOversize: number;
}

/*
 * Resolves a MIME content id to a data: URI (e.g.
 * "data:image/png;base64,AAA..."). Return null/undefined (or throw) when the
 * image cannot be fetched; the reference is then left untouched.
 */
export type InlineImageResolver = (contentId: string) => Promise<string | null>;

/* Matches src="cid:...", src='cid:...' and unquoted src=cid:... forms. */
const CID_SRC_PATTERN = /\ssrc\s*=\s*(?:"cid:([^"]*)"|'cid:([^']*)'|cid:([^\s>]+))/gi;

/* ~6MB binary per image and ~30MB total keeps dialog payloads sane even for
 * photo-heavy mails while covering normal signature logos and screenshots. */
const DEFAULT_MAX_IMAGE_CHARS = 8_000_000;
const DEFAULT_TOTAL_BUDGET_CHARS = 40_000_000;

export function findCidReferences(html: string): string[] {
  const found: string[] = [];
  if (!html || html.toLowerCase().indexOf("cid:") === -1) {
    return found;
  }

  CID_SRC_PATTERN.lastIndex = 0;
  let match = CID_SRC_PATTERN.exec(html);
  while (match !== null) {
    const cid = match[1] ?? match[2] ?? match[3] ?? "";
    if (cid && !found.includes(cid)) {
      found.push(cid);
    }
    match = CID_SRC_PATTERN.exec(html);
  }

  return found;
}

function escapeRegExp(input: string): string {
  return input.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function cidPatternFor(contentId: string): RegExp {
  return new RegExp(
    `(\\ssrc\\s*=\\s*)(?:"cid:${escapeRegExp(contentId)}"|'cid:${escapeRegExp(
      contentId
    )}'|cid:${escapeRegExp(contentId)}(?=[\\s>]))`,
    "gi"
  );
}

export async function rewriteInlineCidImages(
  html: string,
  resolve: InlineImageResolver,
  options?: {
    maxImageChars?: number;
    totalBudgetChars?: number;
  }
): Promise<RewriteInlineImagesResult> {
  const maxImageChars =
    options?.maxImageChars !== undefined ? options.maxImageChars : DEFAULT_MAX_IMAGE_CHARS;
  const totalBudgetChars =
    options?.totalBudgetChars !== undefined ? options.totalBudgetChars : DEFAULT_TOTAL_BUDGET_CHARS;

  const contentIds = findCidReferences(html);
  const result: RewriteInlineImagesResult = {
    html,
    references: 0,
    uniqueCids: contentIds.length,
    resolved: 0,
    unresolved: 0,
    skippedOversize: 0,
  };

  if (contentIds.length === 0) {
    return result;
  }

  let output = html;
  let budget = totalBudgetChars;

  for (const contentId of contentIds) {
    const pattern = cidPatternFor(contentId);
    const refs = (output.match(pattern) || []).length;
    result.references += refs;
    if (refs === 0) {
      continue;
    }

    let dataUri: string | null = null;
    try {
      dataUri = await resolve(contentId);
    } catch {
      dataUri = null;
    }

    if (!dataUri) {
      result.unresolved += refs;
      continue;
    }

    if (dataUri.length > maxImageChars || dataUri.length > budget) {
      result.skippedOversize += refs;
      continue;
    }

    // Function-form replacement: the data URI must never be interpreted for
    // $ patterns (base64 cannot contain $, but a custom resolver could).
    output = output.replace(pattern, (_match, prefix: string) => `${prefix}"${dataUri}"`);
    budget -= dataUri.length;
    result.resolved += refs;
  }

  result.html = output;
  return result;
}

/*
 * Read-mode rewrite of cid: inline images using the current mail item's
 * attachments. Never throws; on any unavailable API or error the html is
 * returned unchanged (broken images, but the translation proceeds).
 */
export async function resolveInlineImagesInHtml(html: string): Promise<RewriteInlineImagesResult> {
  const contentIds = findCidReferences(html);
  if (contentIds.length === 0) {
    return {
      html,
      references: 0,
      uniqueCids: 0,
      resolved: 0,
      unresolved: 0,
      skippedOversize: 0,
    };
  }

  const attachmentsByCid = new Map<string, { id: string; contentType: string }>();

  try {
    if (typeof Office === "undefined" || !Office.context || !Office.context.mailbox) {
      return rewriteWithNoResolver(html);
    }

    const item = Office.context.mailbox.item as unknown as {
      attachments?: Array<{
        id?: string;
        contentId?: string;
        contentType?: string;
      }>;
      getAttachmentContentAsync?: (
        attachmentId: string,
        callback: (asyncResult: Office.AsyncResult<unknown>) => void
      ) => void;
    };

    const requirements = Office.context.requirements as {
      isSetSupported?: (name: string, minVersion: string) => boolean;
    } | null;

    if (
      !item ||
      typeof item.getAttachmentContentAsync !== "function" ||
      (requirements &&
        typeof requirements.isSetSupported === "function" &&
        !requirements.isSetSupported("Mailbox", "1.8"))
    ) {
      return rewriteWithNoResolver(html);
    }

    const attachments = Array.isArray(item.attachments) ? item.attachments : [];
    for (const attachment of attachments) {
      if (attachment && attachment.id && attachment.contentId) {
        attachmentsByCid.set(attachment.contentId.toLowerCase(), {
          id: attachment.id,
          contentType: attachment.contentType || "image/png",
        });
      }
    }

    const resolve: InlineImageResolver = async (contentId) => {
      const attachment = attachmentsByCid.get(contentId.toLowerCase());
      if (!attachment) {
        return null;
      }
      if (!/^image\//i.test(attachment.contentType)) {
        return null;
      }

      const content = await new Promise<{ format?: string; content?: string }>(
        (resolveContent, rejectContent) => {
          item.getAttachmentContentAsync!(attachment.id, (asyncResult) => {
            if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
              resolveContent(asyncResult.value as { format?: string; content?: string });
            } else {
              rejectContent(
                new Error(asyncResult.error?.message || "Failed to load attachment content.")
              );
            }
          });
        }
      );

      if (
        !content ||
        content.format !== "base64" ||
        typeof content.content !== "string" ||
        !content.content
      ) {
        return null;
      }

      return `data:${attachment.contentType};base64,${content.content}`;
    };

    return await rewriteInlineCidImages(html, resolve);
  } catch {
    return rewriteWithNoResolver(html);
  }
}

function rewriteWithNoResolver(html: string): Promise<RewriteInlineImagesResult> {
  return rewriteInlineCidImages(html, async () => null);
}
