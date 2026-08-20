import { EventEmitter } from 'events';
import {
	ImapFlow,
	type ExistsEvent,
	type FetchMessageObject,
	type FetchQueryObject,
	type FlagsEvent,
	type ImapFlowOptions,
	type ListResponse,
	type MailboxObject,
	type SearchObject,
} from 'imapflow';

import { ConnectionLostError } from './errors';
import { attachmentPartIDs, bodyPartID } from './message';

const LOGOUT_GRACE_PERIOD = 2000;

/** imapflow issues one sequential partial FETCH per chunk; its 64 KB default is a lot of round trips. */
const DOWNLOAD_CHUNK_SIZE = 1024 * 1024;

export interface Attachment {
	partID: string;
	/** MIME-decoded, and falling back to the Content-Type name when the disposition carries none. */
	filename?: string;
	contentType?: string;
	/** Transfer-encoding already decoded. */
	content: Buffer;
}

export class ImapSimple extends EventEmitter {
	static async connect(options: ImapFlowOptions): Promise<ImapSimple> {
		const client = new ImapFlow({ logger: false, ...options });

		await client.connect();

		return new ImapSimple(client);
	}

	/** Takes an already connected client; `connect` is how callers get one. */
	constructor(private readonly client: ImapFlow) {
		super();

		this.client.on('error', (error: Error) => {
			if (this.listenerCount('error') > 0) this.emit('error', error);
		});
		this.client.on('close', () => this.emit('close'));
		this.client.on('exists', (data) => this.emit('exists', data));
		this.client.on('flags', (data) => this.emit('flags', data));
	}

	override on(event: 'error', listener: (error: Error) => void): this;
	override on(event: 'close', listener: () => void): this;
	override on(event: 'exists', listener: (data: ExistsEvent) => void): this;
	override on(event: 'flags', listener: (data: FlagsEvent) => void): this;
	override on(event: string, listener: (...args: never[]) => void): this {
		return super.on(event, listener as (...args: unknown[]) => void);
	}

	/**
	 * imapflow settles some commands with a falsy value rather than rejecting when
	 * the connection dies under them, which would otherwise read as an empty result.
	 */
	private assertRan<T>(result: T | false | null | undefined, command: string): T {
		if (result === false || result === null || result === undefined) {
			if (!this.client.usable) throw new ConnectionLostError();
			throw new Error(`IMAP ${command} did not complete`);
		}
		return result;
	}

	async search(
		criteria: SearchObject,
		query: FetchQueryObject,
		/** Fetch at most this many of the oldest matches. */
		limit?: number,
	): Promise<FetchMessageObject[]> {
		const found = await this.client.search(criteria, { uid: true });
		const uids = this.assertRan(Array.isArray(found) ? found : undefined, 'SEARCH');
		if (uids.length === 0) return [];

		// oldest first, because imapflow returns SEARCH results in ascending UID order
		const wanted = limit && limit > 0 ? uids.slice(0, limit) : uids;
		const messages: FetchMessageObject[] = [];

		for await (const fetched of this.client.fetch(wanted, query, { uid: true })) {
			messages.push(fetched);
		}

		// `fetch` yields nothing at all when the mailbox went away under it, which
		// would otherwise read as "no new mail" and lose the batch silently.
		if (messages.length === 0 && !this.client.usable) throw new ConnectionLostError();

		return messages;
	}

	/** The `text/<subtype>` body, or `''` when the message has none the server will hand over. */
	async downloadText(message: FetchMessageObject, subtype: string): Promise<string> {
		const partID = message.bodyStructure && bodyPartID(message.bodyStructure, subtype);
		if (!partID) return '';

		try {
			return (await this.downloadPart(message.uid, partID)).content.toString('utf8');
		} catch (error) {
			if (error instanceof ConnectionLostError) throw error;
			if (!this.client.usable) throw new ConnectionLostError();
			return '';
		}
	}

	/** In canonical part-number order. */
	async downloadAttachments(message: FetchMessageObject): Promise<Attachment[]> {
		const structure = message.bodyStructure;
		const partIDs = structure ? attachmentPartIDs(structure) : [];
		if (!structure || partIDs.length === 0) return [];

		// A message that is itself the attachment has no part number of its own, so `partIDOf`
		// supplied one. Only `download` resolves that to TEXT; `downloadMany` would ask for
		// BODY[1] and can come back empty, aborting the batch instead of yielding the attachment.
		if (partIDs.length === 1 && structure.part === undefined) {
			const partID = partIDs[0];
			return [{ partID, ...(await this.downloadPart(message.uid, partID)) }];
		}

		const downloaded = await this.client.downloadMany(String(message.uid), partIDs, { uid: true });

		return partIDs.map((partID) => {
			const part = downloaded[partID];
			return {
				partID,
				filename: part?.meta?.filename,
				contentType: part?.meta?.contentType,
				content: this.assertRan(part?.content, 'FETCH'),
			};
		});
	}

	/**
	 * One part at a time, because it is `download` rather than `downloadMany` that converts the
	 * charset to UTF-8, resolves `format=flowed`, and knows a single-part message answers on
	 * TEXT rather than on part 1. imapflow decodes the transfer-encoding as it streams.
	 */
	private async downloadPart(
		uid: number,
		partID: string,
	): Promise<{ content: Buffer; filename?: string; contentType?: string }> {
		const downloaded = await this.client.download(String(uid), partID, {
			uid: true,
			chunkSize: DOWNLOAD_CHUNK_SIZE,
		});

		const content = this.assertRan(downloaded?.content, 'FETCH');

		const chunks: Buffer[] = [];
		for await (const chunk of content) {
			chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as string));
		}

		return {
			content: Buffer.concat(chunks),
			filename: downloaded?.meta?.filename,
			contentType: downloaded?.meta?.contentType,
		};
	}

	async addFlags(uids: number[], flags: string[]): Promise<void> {
		if (uids.length === 0) return;

		const applied = await this.client.messageFlagsAdd(uids.join(','), flags, { uid: true });

		// A matching-nothing STORE still reports true, so `false` is always a refusal —
		// a read-only mailbox, or one whose PERMANENTFLAGS omits the flag.
		this.assertRan(applied || undefined, 'STORE');
	}

	async list(): Promise<ListResponse[]> {
		const boxes = await this.client.list();
		if (boxes.length === 0 && !this.client.usable) throw new ConnectionLostError();
		return boxes;
	}

	async openBox(boxName: string): Promise<MailboxObject> {
		const opened = await this.client.mailboxOpen(boxName);
		return this.assertRan(opened || undefined, 'SELECT');
	}

	/** Disconnects. Returns immediately; the connection is gone shortly after. */
	end(): void {
		this.client.removeAllListeners();

		this.client.once('close', () => this.emit('close'));
		this.client.on('error', () => {});

		const teardown = setTimeout(() => this.client.close(), LOGOUT_GRACE_PERIOD);
		teardown.unref();

		void this.client
			.logout()
			.catch(() => this.client.close())
			.finally(() => clearTimeout(teardown));
	}
}
