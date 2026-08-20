import type { FlagsEvent, MessageStructureObject } from 'imapflow';
import type { ConnectionOptions } from 'tls';

export interface ImapSimpleOptions {
	imap: {
		user: string;
		password: string;
		host: string;
		port: number;
		tls?: boolean;
		tlsOptions?: ConnectionOptions;
		/** Milliseconds allowed to establish the connection and read the greeting. */
		authTimeout?: number;

		/**
		 * How often to break and restart IDLE. imapflow holds a single IDLE open
		 * indefinitely unless told otherwise, so leaving this unset means an idle
		 * connection exchanges no bytes at all and a dead one looks identical.
		 */
		idleInterval?: number;
	};

	/**
	 * Milliseconds to wait for a server response before treating the connection as
	 * dead, reporting `error` and closing.
	 *
	 * An open IDLE suspends this, so it only bites once IDLE is broken — which makes it
	 * useless without `idleInterval`. imapflow spends the first timeout on a recovery NOOP,
	 * so a dead connection is reported after two of them.
	 */
	inactivityTimeout?: number;

	/** Called with the number of newly arrived messages in the open mailbox. */
	onMail?: (numNewMail: number) => void;

	/** Called when message metadata (e.g. flags) changes externally. */
	onUpdate?: (info: FlagsEvent) => void;
}

/** Which parts of a message to retrieve; each one lands on the `Message` field of the same name. */
export interface FetchOptions {
	/** The entire message, headers included, exactly as stored. */
	source?: boolean;
	headers?: boolean;
	text?: boolean;
	/** Required by `downloadText` and `downloadAttachments`. */
	bodyStructure?: boolean;
}

export interface Message {
	uid: number;
	flags: string[];
	date?: Date;
	size?: number;
	source?: Buffer;
	/** Names lowercased, values MIME-decoded. */
	headers?: Record<string, string[]>;
	/** Everything after the headers, still transfer-encoded. */
	text?: string;
	bodyStructure?: MessageStructureObject;
}

export interface Attachment {
	filename?: string;
	/** Transfer-encoding and charset already decoded. */
	content: Buffer;
}
