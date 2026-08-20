import { EventEmitter } from 'events';
import type {
	ICredentialsDecrypted,
	ICredentialTestFunctions,
	IDataObject,
	INode,
	INodeTypeBaseDescription,
	ITriggerFunctions,
} from 'n8n-workflow';
import { NodeOperationError } from 'n8n-workflow';
import type { Mock } from 'vitest';
import { mock } from 'vitest-mock-extended';

import { type ICredentialsDataImap } from '@credentials/Imap.credentials';

import { EmailReadImapV2 } from './EmailReadImapV2.node';
import { getNewEmails } from './utils';

const { connectMock } = vi.hoisted(() => ({ connectMock: vi.fn() }));

vi.mock('@n8n/imap', () => ({ ImapSimple: { connect: connectMock } }));
vi.mock('./utils', () => ({ getNewEmails: vi.fn() }));

const fetched = vi.mocked(getNewEmails);

const neverSettles = async <T>(): Promise<T> => await new Promise<T>(() => {});

const createConnection = () =>
	Object.assign(new EventEmitter(), {
		openBox: vi.fn().mockResolvedValue({}),
		end: vi.fn(),
		list: vi.fn().mockResolvedValue([]),
		search: vi.fn().mockResolvedValue([]),
		downloadText: vi.fn(),
		downloadAttachments: vi.fn(),
		addFlags: vi.fn().mockResolvedValue(undefined),
	});

type MockConnection = ReturnType<typeof createConnection>;

describe('EmailReadImapV2', () => {
	const staticData: IDataObject = {};

	const triggerFunctions = mock<ITriggerFunctions>({
		helpers: {
			createDeferredPromise: vi.fn().mockImplementation(() => {
				let resolve!: () => void;
				let reject!: (e: Error) => void;
				const promise = new Promise<void>((res, rej) => {
					resolve = res;
					reject = rej;
				});
				return { promise, resolve, reject };
			}),
		},
	});

	const credentials: ICredentialsDataImap = {
		host: 'imap.test.com',
		port: 993,
		user: 'user',
		password: 'password',
		secure: true,
		allowUnauthorizedCerts: false,
	};

	const baseDescription: INodeTypeBaseDescription = {
		displayName: 'EmailReadImapV2',
		name: 'emailReadImapV2',
		icon: 'fa:inbox',
		group: ['trigger'],
		description: 'Test',
	};

	/** Minutes; the node turns this into a setInterval. */
	const FORCE_RECONNECT = 1;
	const RECONNECT_INTERVAL_MS = FORCE_RECONNECT * 60_000;

	const startTrigger = async (options: IDataObject = { forceReconnect: FORCE_RECONNECT }) => {
		triggerFunctions.getNodeParameter.mockImplementation(((param: string) => {
			const values: Record<string, unknown> = {
				mailbox: 'INBOX',
				postProcessAction: 'nothing',
				options,
			};
			return values[param];
		}) as typeof triggerFunctions.getNodeParameter);

		return await new EmailReadImapV2(baseDescription).trigger.call(triggerFunctions);
	};

	beforeEach(() => {
		vi.useFakeTimers();
		Object.keys(staticData).forEach((key) => delete staticData[key]);
		connectMock.mockReset();
		fetched.mockReset().mockResolvedValue(undefined);

		triggerFunctions.getCredentials.calledWith('imap').mockResolvedValue(credentials);
		triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion: 2.1 }));
		triggerFunctions.getWorkflowStaticData.calledWith('node').mockReturnValue(staticData);
		triggerFunctions.logger.debug = vi.fn();
		triggerFunctions.logger.error = vi.fn();
		triggerFunctions.logger.warn = vi.fn();
		(triggerFunctions as { emitError: Mock }).emitError = vi.fn();
	});

	afterEach(() => {
		vi.useRealTimers();
		vi.clearAllMocks();
	});

	// Every test here mocks @n8n/imap wholesale, so nothing else would notice the node
	// dropping the options that make a wedged connection detectable.
	it('asks @n8n/imap to watch the connection for inactivity', async () => {
		connectMock.mockResolvedValueOnce(createConnection());

		await startTrigger();

		expect(connectMock).toHaveBeenCalledWith(
			expect.objectContaining({
				socketTimeout: expect.any(Number),
				maxIdleTime: expect.any(Number),
			}),
		);
	});

	describe('backlog and arrivals', () => {
		// The mailbox reports what it already holds on SELECT, not as an arrival, so nothing
		// would look at a backlog if the node only listened for `exists`.
		it('drains a mailbox that already holds mail when the trigger activates', async () => {
			const connection = createConnection();
			connection.openBox.mockResolvedValue({ exists: 3 });
			connectMock.mockResolvedValueOnce(connection);

			await startTrigger();

			await vi.waitFor(() => expect(fetched).toHaveBeenCalled());
		});

		it('leaves an empty mailbox alone', async () => {
			const connection = createConnection();
			connection.openBox.mockResolvedValue({ exists: 0 });
			connectMock.mockResolvedValueOnce(connection);

			await startTrigger();

			expect(fetched).not.toHaveBeenCalled();
		});

		it('fetches when the server announces an arrival', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger();

			connection.emit('exists', { path: 'INBOX', count: 2, prevCount: 1 });

			await vi.waitFor(() => expect(fetched).toHaveBeenCalled());
		});

		it('ignores an exists event that only reports expunged messages', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger();

			connection.emit('exists', { path: 'INBOX', count: 1, prevCount: 3 });

			expect(fetched).not.toHaveBeenCalled();
		});
	});

	describe('overlapping arrivals', () => {
		it('runs one fetch at a time', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);

			let active = 0;
			let peak = 0;
			fetched.mockImplementation(async () => {
				peak = Math.max(peak, ++active);
				await new Promise((resolve) => setTimeout(resolve, 50));
				active--;
			});

			await startTrigger({});
			connection.emit('exists', { path: 'INBOX', count: 2, prevCount: 1 });
			connection.emit('exists', { path: 'INBOX', count: 3, prevCount: 2 });
			await vi.advanceTimersByTimeAsync(500);

			expect(fetched).toHaveBeenCalledTimes(2);
			expect(peak).toBe(1);
		});

		it('keeps fetching after one arrival fails', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			fetched.mockRejectedValueOnce(new Error('NO [SERVERBUG]')).mockResolvedValue(undefined);

			await startTrigger({});
			connection.emit('exists', { path: 'INBOX', count: 2, prevCount: 1 });
			await vi.advanceTimersByTimeAsync(100);
			connection.emit('exists', { path: 'INBOX', count: 3, prevCount: 2 });
			await vi.advanceTimersByTimeAsync(100);

			expect(fetched).toHaveBeenCalledTimes(2);
		});
	});

	describe('search criteria', () => {
		it('does not accumulate UID filters across arrivals', async () => {
			const criteriaPerFetch: unknown[][] = [];
			fetched.mockImplementation(async function (this: ITriggerFunctions, { searchCriteria }) {
				criteriaPerFetch.push([...searchCriteria]);
				// Past the first fetch the node takes the UID path rather than the SINCE one.
				const data = this.getWorkflowStaticData('node');
				data.lastMessageUid = ((data.lastMessageUid as number) ?? 0) + 1;
			});

			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger({ trackLastMessageId: true });

			for (let i = 0; i < 11; i++) {
				connection.emit('exists', { path: 'INBOX', count: 2, prevCount: 1 });
				await vi.waitFor(() => expect(criteriaPerFetch).toHaveLength(i + 1));
			}

			const last = criteriaPerFetch[criteriaPerFetch.length - 1];
			expect(last.filter((c) => Array.isArray(c) && c[0] === 'UID')).toHaveLength(1);
		});
	});

	describe('a connection that fails', () => {
		it('reports the error to the error workflow', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger();

			const error = Object.assign(new Error('read ECONNRESET'), { code: 'ECONNRESET' });
			connection.emit('error', error);

			expect(triggerFunctions.emitError).toHaveBeenCalledWith(error);
		});

		it('reports an actionable error when the server closes without one', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger();

			connection.emit('close', false);

			const emitted = (triggerFunctions.emitError as Mock).mock.calls[0][0] as NodeOperationError;
			expect(emitted).toBeInstanceOf(NodeOperationError);
			expect(emitted.message).toBe('IMAP connection closed unexpectedly');
			expect(emitted.description).toContain('retry reactivating the workflow');
		});

		it('reports once when the error is followed by a close', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger();

			connection.emit('error', new Error('read ECONNRESET'));
			connection.emit('close', true);

			expect(triggerFunctions.emitError).toHaveBeenCalledTimes(1);
		});

		it('stops listening once the connection is gone', async () => {
			const connection = createConnection();
			connectMock.mockResolvedValueOnce(connection);
			await startTrigger();

			expect(connection.listenerCount('close')).toBeGreaterThanOrEqual(1);
			expect(connection.listenerCount('error')).toBeGreaterThanOrEqual(1);

			connection.emit('error', new Error('read ECONNRESET'));
			connection.emit('close', true);

			expect(connection.listenerCount('close')).toBe(0);
			expect(connection.listenerCount('error')).toBe(0);
		});
	});

	describe('forced reconnect against an unresponsive socket', () => {
		it('replaces the connection even when ending the dead one throws', async () => {
			const dead = createConnection();
			dead.end.mockImplementation(() => {
				throw new Error('connection already ended');
			});
			const fresh = createConnection();
			connectMock.mockResolvedValueOnce(dead).mockResolvedValueOnce(fresh);

			await startTrigger();
			await vi.advanceTimersByTimeAsync(RECONNECT_INTERVAL_MS + 1_000);

			expect(dead.end).toHaveBeenCalled();
			expect(connectMock).toHaveBeenCalledTimes(2);
			expect(fresh.openBox).toHaveBeenCalledWith('INBOX');
		});

		it('reports the failure to the error workflow when re-establishing fails', async () => {
			const dead = createConnection();
			connectMock
				.mockResolvedValueOnce(dead)
				.mockRejectedValueOnce(new Error('getaddrinfo ENOTFOUND imap.test.com'));

			await startTrigger();
			await vi.advanceTimersByTimeAsync(RECONNECT_INTERVAL_MS + 60_000);

			expect(triggerFunctions.emitError).toHaveBeenCalledWith(
				expect.objectContaining({ message: expect.stringContaining('ENOTFOUND') }),
			);
		});

		it('reports a stuck reconnect once, and stays quiet about the connection it discarded', async () => {
			const dead = createConnection();
			connectMock.mockResolvedValueOnce(dead).mockImplementation(neverSettles);

			await startTrigger();
			await vi.advanceTimersByTimeAsync(RECONNECT_INTERVAL_MS + 60_000);

			expect(triggerFunctions.emitError).toHaveBeenCalledTimes(1);
			expect(triggerFunctions.emitError).toHaveBeenCalledWith(
				expect.objectContaining({ message: 'Reconnecting to the IMAP server timed out' }),
			);

			// The node tore this one down itself, so its close is expected rather than a failure
			dead.emit('close', false);
			await vi.advanceTimersByTimeAsync(60_000);

			expect(triggerFunctions.emitError).toHaveBeenCalledTimes(1);
		});
	});

	describe('credential test', () => {
		const runCredentialTest = async (connection: MockConnection) => {
			connectMock.mockResolvedValue(connection);

			return await new EmailReadImapV2(
				baseDescription,
			).methods.credentialTest.imapConnectionTest.call(mock<ICredentialTestFunctions>(), {
				data: credentials,
			} as unknown as ICredentialsDecrypted);
		};

		// An abandoned connection reports its own socket timeout minutes later, long
		// after the test has returned its verdict.
		it('ends the connection it opened', async () => {
			const connection = createConnection();

			expect(await runCredentialTest(connection)).toMatchObject({ status: 'OK' });
			expect(connection.end).toHaveBeenCalled();
		});

		it('ends the connection even when the command fails', async () => {
			const connection = createConnection();
			connection.list.mockRejectedValue(new Error('NO permission denied'));

			expect(await runCredentialTest(connection)).toMatchObject({ status: 'Error' });
			expect(connection.end).toHaveBeenCalled();
		});
	});

	describe('closeFunction', () => {
		const settle = async (connection: MockConnection) => {
			connectMock.mockResolvedValueOnce(connection);

			const { closeFunction } = await startTrigger({});
			let settled = false;
			void closeFunction!().then(
				() => (settled = true),
				() => (settled = true),
			);
			await vi.advanceTimersByTimeAsync(120_000);
			return settled;
		};

		it('settles so deactivation cannot wedge', async () => {
			expect(await settle(createConnection())).toBe(true);
		});

		it('ends the connection', async () => {
			const connection = createConnection();
			await settle(connection);
			expect(connection.end).toHaveBeenCalled();
		});

		it('settles even when ending the connection throws', async () => {
			const connection = createConnection();
			connection.end.mockImplementation(() => {
				throw new Error('connection already ended');
			});

			expect(await settle(connection)).toBe(true);
			expect(connection.end).toHaveBeenCalled();
		});
	});
});
