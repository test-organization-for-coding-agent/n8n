export class ConnectionLostError extends Error {
	constructor() {
		super('Connection to the IMAP server was lost');
	}
}

export class ReconnectTimeoutError extends Error {
	constructor() {
		super('Reconnecting to the IMAP server timed out');
	}
}
