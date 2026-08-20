import { ImapFlow } from 'imapflow';

import { ImapSimple } from './imap-simple';
import type { ImapSimpleOptions } from './types';

export async function connect(options: ImapSimpleOptions): Promise<ImapSimple> {
	const { imap } = options;

	const client = new ImapFlow({
		host: imap.host,
		port: imap.port,
		secure: imap.tls ?? false,
		tls: imap.tlsOptions,
		auth: { user: imap.user, pass: imap.password },
		maxIdleTime: imap.idleInterval,
		socketTimeout: options.inactivityTimeout,
		connectionTimeout: imap.authTimeout,
		greetingTimeout: imap.authTimeout,
		logger: false,
	});

	await client.connect();

	return new ImapSimple(client, options);
}

export { type SearchCriteria } from './search-criteria';
export * from './imap-simple';
export * from './errors';
export type * from './types';
