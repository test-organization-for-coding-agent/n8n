import type { ImapFlowOptions } from '@n8n/imap';
import type { ICredentialDataDecryptedObject } from 'n8n-workflow';
import type { ConnectionOptions } from 'tls';

/** Milliseconds allowed to establish the connection and read the greeting. */
const AUTH_TIMEOUT = 20_000;

export interface ImapCredentials {
	host: string;
	port: number;
	secure: boolean;
	user: string;
	password: string;
	allowUnauthorizedCerts?: boolean;
}

interface Timeouts {
	/** How often IDLE is broken and restarted. */
	maxIdleTime?: number;
	/** How long a silent server is tolerated once IDLE has been broken. */
	socketTimeout?: number;
}

export function toImapFlowOptions(
	credentials: ImapCredentials,
	timeouts: Timeouts = {},
): ImapFlowOptions {
	const host = credentials.host.trim();
	const tls: ConnectionOptions = {};

	if (credentials.allowUnauthorizedCerts) tls.rejectUnauthorized = false;
	if (credentials.secure) tls.servername = host;

	return {
		host,
		port: credentials.port,
		secure: credentials.secure,
		doSTARTTLS: false,
		auth: { user: credentials.user, pass: credentials.password },
		connectionTimeout: AUTH_TIMEOUT,
		greetingTimeout: AUTH_TIMEOUT,
		...(Object.keys(tls).length > 0 && { tls }),
		...timeouts,
	};
}

/** v1 reads its credentials untyped, and takes the certificate policy from a node option. */
export function toImapCredentials(
	credentials: ICredentialDataDecryptedObject,
	allowUnauthorizedCerts = false,
): ImapCredentials {
	return {
		host: credentials.host as string,
		port: credentials.port as number,
		secure: credentials.secure as boolean,
		user: credentials.user as string,
		password: credentials.password as string,
		allowUnauthorizedCerts,
	};
}
