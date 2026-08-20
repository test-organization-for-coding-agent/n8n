export class ConnectionLostError extends Error {
	constructor() {
		super('Connection to the IMAP server was lost');
	}
}
