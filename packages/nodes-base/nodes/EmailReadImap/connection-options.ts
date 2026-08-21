import type { ImapConnectionOptions } from '@n8n/imap';

/** The IMAP credential as it arrives: typed in v2, an untyped bag in v1. */
type RawImapCredentials = Partial<
	Record<'host' | 'port' | 'secure' | 'user' | 'password' | 'allowUnauthorizedCerts', unknown>
>;

/** v1 has no `allowUnauthorizedCerts` on the credential and takes it from a node option instead. */
export function toImapCredentials(
	credentials: RawImapCredentials,
	allowUnauthorizedCerts = false,
): ImapConnectionOptions {
	return {
		host: credentials.host as string,
		port: credentials.port as number,
		secure: credentials.secure as boolean,
		user: credentials.user as string,
		password: credentials.password as string,
		allowUnauthorizedCerts: credentials.allowUnauthorizedCerts === true || allowUnauthorizedCerts,
	};
}
