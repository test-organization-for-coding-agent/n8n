/** Thrown when the connection died while a command was in flight, or before one could be sent. */
export class ConnectionLostError extends Error {
	constructor() {
		super('Connection to the IMAP server was lost');
	}
}
