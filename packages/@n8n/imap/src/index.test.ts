import { EventEmitter } from 'events';
import { ImapFlow, type ImapFlowOptions } from 'imapflow';

import { connect } from './index';
import type { ImapSimpleOptions } from './types';

vi.mock('imapflow', () => ({ ImapFlow: vi.fn() }));

class FakeImapFlow extends EventEmitter {
	connect = vi.fn().mockResolvedValue(undefined);

	constructor(readonly options: ImapFlowOptions) {
		super();
	}
}

const IDLE_INTERVAL = 1000;
const INACTIVITY_TIMEOUT = 4000;

let client: FakeImapFlow;

const imapOptions = (overrides: Partial<ImapSimpleOptions['imap']> = {}) => ({
	user: 'user',
	password: 'password',
	host: 'imap.example.com',
	port: 993,
	tls: true,
	tlsOptions: { rejectUnauthorized: false },
	authTimeout: 20000,
	idleInterval: IDLE_INTERVAL,
	...overrides,
});

const openConnection = async (options: Partial<ImapSimpleOptions> = {}) =>
	await connect({
		imap: imapOptions(),
		inactivityTimeout: INACTIVITY_TIMEOUT,
		...options,
	});

beforeEach(() => {
	vi.mocked(ImapFlow).mockImplementation(function (options) {
		client = new FakeImapFlow(options);
		return client as unknown as ImapFlow;
	});
});

describe('connect', () => {
	it('maps the options onto imapflow', async () => {
		await openConnection();

		expect(client.options).toMatchObject({
			host: 'imap.example.com',
			port: 993,
			secure: true,
			tls: { rejectUnauthorized: false },
			auth: { user: 'user', pass: 'password' },
			maxIdleTime: IDLE_INTERVAL,
			socketTimeout: INACTIVITY_TIMEOUT,
			connectionTimeout: 20000,
			greetingTimeout: 20000,
		});
	});

	it('connects in the clear when tls is unset', async () => {
		await openConnection({ imap: imapOptions({ tls: undefined }) });

		expect(client.options.secure).toBe(false);
	});
});
