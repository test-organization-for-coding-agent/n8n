import type { FetchMessageObject, FetchQueryObject, MessageStructureObject } from 'imapflow';

import { parseHeaders } from './headers';
import type { FetchOptions, Message } from './types';

/** One leaf of a message's MIME tree. Type, subtype, disposition and parameter keys arrive lowercased. */
export interface MessagePart {
	partID: string;
	type: string;
	subtype: string;
	params: Record<string, string> | null;
	disposition: {
		type: string;
		params: Record<string, string> | null;
	} | null;
}

/** imapflow keys its body-part map by the lowercased section name it was asked for. */
const TEXT_SECTION = 'text';

export function toFetchQuery(options: FetchOptions): FetchQueryObject {
	return {
		uid: true,
		flags: true,
		internalDate: true,
		size: true,
		...(options.source && { source: true }),
		...(options.headers && { headers: true }),
		...(options.text && { bodyParts: [TEXT_SECTION] }),
		...(options.bodyStructure && { bodyStructure: true }),
	};
}

export function toMessage(fetched: FetchMessageObject): Message {
	return {
		uid: fetched.uid,
		flags: [...(fetched.flags ?? [])],
		date: fetched.internalDate ? new Date(fetched.internalDate) : undefined,
		size: fetched.size,
		source: fetched.source,
		headers: fetched.headers && parseHeaders(fetched.headers),
		text: fetched.bodyParts?.get(TEXT_SECTION)?.toString('utf8'),
		bodyStructure: fetched.bodyStructure,
	};
}

/**
 * Depth-first: callers name attachments by their position here, and take the body from
 * the first `text/<subtype>` hit, so the order is load-bearing.
 *
 * `message/rfc822` is returned as a leaf; its encapsulated message hangs off `childNodes`
 * but is only ever downloaded whole.
 */
export function toMessageParts(node: MessageStructureObject): MessagePart[] {
	const [type = '', subtype = ''] = (node.type ?? '').split('/');

	if (type === 'multipart') return (node.childNodes ?? []).flatMap(toMessageParts);

	// a leaf without a subtype is a malformed multipart, which has no part of its own to fetch
	if (!subtype) return [];

	return [
		{
			// imapflow leaves `part` unset on the root of a single-part message
			partID: node.part ?? '1',
			type,
			subtype,
			params: node.parameters ?? null,
			disposition: node.disposition
				? { type: node.disposition, params: node.dispositionParameters ?? null }
				: null,
		},
	];
}
