import {
	ImapSimple,
	parseHeaders,
	type FetchMessageObject,
	type FetchQueryObject,
} from '@n8n/imap';
import type { Source as ParserSource } from 'mailparser';
import { simpleParser } from 'mailparser';
import type {
	ITriggerFunctions,
	IBinaryKeyData,
	ICredentialDataDecryptedObject,
	ICredentialsDecrypted,
	ICredentialTestFunctions,
	IDataObject,
	INodeCredentialTestResult,
	INodeExecutionData,
	INodeType,
	INodeTypeBaseDescription,
	INodeTypeDescription,
	ITriggerResponse,
} from 'n8n-workflow';
import { NodeConnectionTypes, NodeOperationError } from 'n8n-workflow';

import { toImapCredentials, toImapFlowOptions } from '../connection-options';
import { toSearchObject, type SearchCriteria } from '../search-criteria';

async function parseRawEmail(
	this: ITriggerFunctions,
	messageEncoded: ParserSource,
	dataPropertyNameDownload: string,
): Promise<INodeExecutionData> {
	const responseData = await simpleParser(messageEncoded);
	const headers: IDataObject = {};
	for (const header of responseData.headerLines) {
		headers[header.key] = header.line;
	}

	const binaryData: IBinaryKeyData = {};
	for (const [i, attachment] of (responseData.attachments ?? []).entries()) {
		binaryData[`${dataPropertyNameDownload}${i}`] = await this.helpers.prepareBinaryData(
			attachment.content,
			attachment.filename,
			attachment.contentType,
		);
	}

	return {
		json: { ...responseData, headers, headerLines: undefined, attachments: undefined },
		binary: Object.keys(binaryData).length ? binaryData : undefined,
	} as INodeExecutionData;
}

/** Headers an item carries at the top level; every other header goes under `metadata`. */
const TOP_LEVEL_HEADERS = ['cc', 'date', 'from', 'subject', 'to'];

/** Turns one message into an item, in the shape the chosen format calls for. */
type ItemBuilder = (message: FetchMessageObject) => Promise<INodeExecutionData | undefined>;

function itemBuilderFor(
	this: ITriggerFunctions,
	format: string,
	imapConnection: ImapSimple,
): ItemBuilder {
	const attachmentPrefix = () =>
		this.getNodeParameter('dataPropertyAttachmentsPrefixName') as string;

	if (format === 'resolved') {
		const prefix = attachmentPrefix();

		return async (message) => {
			if (message.source === undefined) {
				throw new NodeOperationError(this.getNode(), 'Email part could not be parsed.');
			}
			return await parseRawEmail.call(this, message.source, prefix);
		};
	}

	if (format === 'simple') {
		const downloadAttachments = this.getNodeParameter('downloadAttachments') as boolean;
		const prefix = downloadAttachments ? attachmentPrefix() : '';

		return async (message) => {
			const json: IDataObject = {
				textHtml: await imapConnection.downloadText(message, 'html'),
				textPlain: await imapConnection.downloadText(message, 'plain'),
				metadata: {} as IDataObject,
			};

			const headers = message.headers ? parseHeaders(message.headers) : {};
			for (const [name, values] of Object.entries(headers)) {
				if (!values.length) continue;
				if (TOP_LEVEL_HEADERS.includes(name)) json[name] = values[0];
				else (json.metadata as IDataObject)[name] = values[0];
			}

			const item: INodeExecutionData = { json };

			if (downloadAttachments) {
				const attachments = await imapConnection.downloadAttachments(message);
				const binaries = await Promise.all(
					attachments.map(
						async ({ content, filename, contentType }) =>
							await this.helpers.prepareBinaryData(content, filename, contentType),
					),
				);

				if (binaries.length) {
					item.binary = Object.fromEntries(binaries.map((binary, i) => [`${prefix}${i}`, binary]));
				}
			}

			return item;
		};
	}

	if (format === 'raw') {
		return async (message) => {
			const raw = message.bodyParts?.get('text')?.toString('utf8');
			if (raw === undefined) {
				throw new NodeOperationError(this.getNode(), 'Email part could not be parsed.');
			}
			return { json: { raw } };
		};
	}

	return async () => undefined;
}

/** How often IDLE is broken and restarted, and so the longest a healthy connection stays silent. */
const IDLE_INTERVAL = 120_000;

/**
 * How long a silent server is tolerated once IDLE has been broken. Worst-case
 * detection is therefore `IDLE_INTERVAL + INACTIVITY_TIMEOUT`.
 */
const INACTIVITY_TIMEOUT = 120_000;

const versionDescription: INodeTypeDescription = {
	displayName: 'Email Trigger (IMAP)',
	name: 'emailReadImap',
	icon: 'fa:inbox',
	group: ['trigger'],
	version: 1,
	description: 'Triggers the workflow when a new email is received',
	eventTriggerDescription: 'Waiting for you to receive an email',
	defaults: {
		name: 'Email Trigger (IMAP)',
		color: '#44AA22',
	},
	triggerPanel: {
		header: '',
		executionsHelp: {
			inactive:
				"<b>While building your workflow</b>, click the 'execute step' button, then send an email to make an event happen. This will trigger an execution, which will show up in this editor.<br /> <br /><b>Once you're happy with your workflow</b>, publish it. Then every time an email is received, the workflow will execute. These executions will show up in the <a data-key='executions'>executions list</a>, but not in the editor.",
			active:
				"<b>While building your workflow</b>, click the 'execute step' button, then send an email to make an event happen. This will trigger an execution, which will show up in this editor.<br /> <br /><b>Your workflow will also execute automatically</b>, since it's activated. Every time an email is received, this node will trigger an execution. These executions will show up in the <a data-key='executions'>executions list</a>, but not in the editor.",
		},
		activationHint:
			'Once you’ve finished building your workflow, publish it to have it also listen continuously (you just won’t see those executions here).',
	},

	inputs: [],
	outputs: [NodeConnectionTypes.Main],
	credentials: [
		{
			name: 'imap',
			required: true,
			testedBy: 'imapConnectionTest',
		},
	],
	properties: [
		{
			displayName: 'Mailbox Name',
			name: 'mailbox',
			type: 'string',
			default: 'INBOX',
		},
		{
			displayName: 'Action',
			name: 'postProcessAction',
			type: 'options',
			options: [
				{
					name: 'Mark as Read',
					value: 'read',
				},
				{
					name: 'Nothing',
					value: 'nothing',
				},
			],
			default: 'read',
			description:
				'What to do after the email has been received. If "nothing" gets selected it will be processed multiple times.',
		},
		{
			displayName: 'Download Attachments',
			name: 'downloadAttachments',
			type: 'boolean',
			default: false,
			displayOptions: {
				show: {
					format: ['simple'],
				},
			},
			description:
				'Whether attachments of emails should be downloaded. Only set if needed as it increases processing.',
		},
		{
			displayName: 'Format',
			name: 'format',
			type: 'options',
			options: [
				{
					name: 'RAW',
					value: 'raw',
					description:
						'Returns the full email message data with body content in the raw field as a base64url encoded string; the payload field is not used',
				},
				{
					name: 'Resolved',
					value: 'resolved',
					description:
						'Returns the full email with all data resolved and attachments saved as binary data',
				},
				{
					name: 'Simple',
					value: 'simple',
					description:
						'Returns the full email; do not use if you wish to gather inline attachments',
				},
			],
			default: 'simple',
			description: 'The format to return the message in',
		},
		{
			displayName: 'Property Prefix Name',
			name: 'dataPropertyAttachmentsPrefixName',
			type: 'string',
			default: 'attachment_',
			displayOptions: {
				show: {
					format: ['resolved'],
				},
			},
			description:
				'Prefix for name of the binary property to which to write the attachments. An index starting with 0 will be added. So if name is "attachment_" the first attachment is saved to "attachment_0"',
		},
		{
			displayName: 'Property Prefix Name',
			name: 'dataPropertyAttachmentsPrefixName',
			type: 'string',
			default: 'attachment_',
			displayOptions: {
				show: {
					format: ['simple'],
					downloadAttachments: [true],
				},
			},
			description:
				'Prefix for name of the binary property to which to write the attachments. An index starting with 0 will be added. So if name is "attachment_" the first attachment is saved to "attachment_0"',
		},
		{
			displayName: 'Options',
			name: 'options',
			type: 'collection',
			placeholder: 'Add option',
			default: {},
			options: [
				{
					displayName: 'Custom Email Rules',
					name: 'customEmailConfig',
					type: 'string',
					default: '["UNSEEN"]',
					description:
						'Custom email fetching rules. See <a href="https://github.com/mscdex/node-imap">node-imap</a>\'s search function for more details.',
				},
				{
					displayName: 'Ignore SSL Issues (Insecure)',
					name: 'allowUnauthorizedCerts',
					type: 'boolean',
					default: false,
					description: 'Whether to connect even if SSL certificate validation is not possible',
				},
				{
					displayName: 'Force Reconnect',
					name: 'forceReconnect',
					type: 'number',
					default: 60,
					description: 'Sets an interval (in minutes) to force a reconnection',
				},
			],
		},
	],
};

/** The IMAP error codes worth reacting to arrive on the Error itself, not in its message. */
const codeOf = (error: Error) =>
	'code' in error && typeof error.code === 'string' ? error.code.toUpperCase() : 'UNKNOWN';

/** imapflow answers with the UID whether or not it is asked for, so no entry requests it. */
const FETCH_QUERY: Record<string, FetchQueryObject> = {
	resolved: { source: true },
	simple: { headers: true, bodyStructure: true },
	raw: { bodyParts: ['text'] },
};

export class EmailReadImapV1 implements INodeType {
	description: INodeTypeDescription;

	constructor(baseDescription: INodeTypeBaseDescription) {
		this.description = {
			...baseDescription,
			...versionDescription,
		};
	}

	methods = {
		credentialTest: {
			async imapConnectionTest(
				this: ICredentialTestFunctions,
				credential: ICredentialsDecrypted,
			): Promise<INodeCredentialTestResult> {
				const credentials = credential.data as ICredentialDataDecryptedObject;
				let connection: ImapSimple | undefined;
				try {
					const config = toImapFlowOptions(toImapCredentials(credentials));
					connection = await ImapSimple.connect(config);
					await connection.list();
				} catch (error) {
					return {
						status: 'Error',
						message: error.message,
					};
				} finally {
					connection?.end();
				}
				return {
					status: 'OK',
					message: 'Connection successful!',
				};
			},
		},
	};

	async trigger(this: ITriggerFunctions): Promise<ITriggerResponse> {
		const credentials = await this.getCredentials('imap');

		const mailbox = this.getNodeParameter('mailbox') as string;
		const postProcessAction = this.getNodeParameter('postProcessAction') as string;
		const options = this.getNodeParameter('options', {}) as IDataObject;

		const staticData = this.getWorkflowStaticData('node');
		this.logger.debug('Loaded static data for node "EmailReadImap"', { staticData });

		let connection: ImapSimple;
		let closeFunctionWasCalled = false;
		/** Connections the node itself threw away; their `close` is expected, not a failure. */
		const discardedConnections = new WeakSet<ImapSimple>();

		// Returns all the new unseen messages
		const getNewEmails = async (
			imapConnection: ImapSimple,
			searchCriteria: SearchCriteria[],
		): Promise<INodeExecutionData[]> => {
			const format = this.getNodeParameter('format', 0) as string;
			const buildItem = itemBuilderFor.call(this, format, imapConnection);

			const results = await imapConnection.search(
				toSearchObject(searchCriteria),
				FETCH_QUERY[format] ?? {},
			);

			const newEmails: INodeExecutionData[] = [];

			for (const message of results) {
				const lastMessageUid = staticData.lastMessageUid as number | undefined;
				if (lastMessageUid !== undefined && message.uid <= lastMessageUid) continue;

				const item = await buildItem(message);
				if (!item) continue;

				staticData.lastMessageUid = message.uid;
				newEmails.push(item);
			}

			// only mark messages as seen once processing has finished
			if (postProcessAction === 'read' && results.length > 0) {
				await imapConnection.addFlags(
					results.map((message) => message.uid),
					['\\SEEN'],
				);
			}
			return newEmails;
		};

		const returnedPromise = this.helpers.createDeferredPromise();

		const openMailbox = async (conn: ImapSimple) => {
			const { exists } = await conn.openBox(mailbox);
			// imapflow folds the mailbox's backlog into the SELECT response rather than reporting
			// it as an arrival, so a reconnect would otherwise never look at what is already there.
			if (exists > 0) conn.emit('exists', { path: mailbox, count: exists, prevCount: 0 });
		};

		let searchCriteria: SearchCriteria[] = ['UNSEEN'];
		if (options.customEmailConfig !== undefined) {
			try {
				searchCriteria = JSON.parse(options.customEmailConfig as string) as SearchCriteria[];
			} catch (error) {
				throw new NodeOperationError(this.getNode(), 'Custom email config is not valid JSON.');
			}
		}

		const fetchNewEmails = async (conn: ImapSimple) => {
			const currentSearchCriteria = [...searchCriteria];

			if (staticData.lastMessageUid !== undefined) {
				currentSearchCriteria.push(['UID', `${staticData.lastMessageUid as number}:*`]);
				/**
				 * A short explanation about UIDs and how they work
				 * can be found here: https://dev.to/kehers/imap-new-messages-since-last-check-44gm
				 * TL;DR:
				 * - You cannot filter using ['UID', 'CURRENT ID + 1:*'] because IMAP
				 * won't return correct results if current id + 1 does not yet exist.
				 * - UIDs can change but this is not being treated here.
				 * If the mailbox is recreated (lets say you remove all emails, remove
				 * the mail box and create another with same name, UIDs will change)
				 * - You can check if UIDs changed in the above example
				 * by checking UIDValidity.
				 */
				this.logger.debug('Querying for new messages on node "EmailReadImap"', {
					searchCriteria: currentSearchCriteria,
				});
			}

			try {
				const returnData = await getNewEmails(conn, currentSearchCriteria);
				if (returnData.length) {
					this.emit([returnData]);
				}
			} catch (error) {
				this.logger.error('Email Read Imap node encountered an error fetching new emails', {
					error,
				});
				if (discardedConnections.has(conn)) return;
				// Wait with resolving till the returnedPromise got resolved, else n8n will be unhappy
				// if it receives an error before the workflow got activated
				await returnedPromise.promise.then(() => {
					this.emitError(error as Error);
				});
			}
		};

		let inFlight: Promise<void> = Promise.resolve();

		const queueFetch = (conn: ImapSimple) => {
			const done = inFlight.then(async () => await fetchNewEmails(conn));
			inFlight = done.catch(() => {});
			void done.catch((error: Error) => conn.emit('error', error));
		};

		const establishConnection = async (): Promise<ImapSimple> => {
			const config = toImapFlowOptions(
				toImapCredentials(credentials, options.allowUnauthorizedCerts === true),
				{ maxIdleTime: IDLE_INTERVAL, socketTimeout: INACTIVITY_TIMEOUT },
			);

			return await ImapSimple.connect(config).then((conn) => {
				let errorReported = false;

				conn.on('exists', ({ count, prevCount }) => {
					if (count > prevCount) queueFetch(conn);
				});

				conn.on('close', () => {
					if (closeFunctionWasCalled) {
						this.logger.debug('Email Read Imap: Shutting down workflow - connected closed');
					} else if (discardedConnections.has(conn)) {
						this.logger.debug('Email Read Imap: Connected closed for forced reconnecting');
					} else if (!errorReported) {
						this.logger.error('Email Read Imap: Connected closed unexpectedly');
						this.emitError(
							new NodeOperationError(this.getNode(), 'IMAP connection closed unexpectedly', {
								description:
									'The IMAP server closed the connection without reporting an error, usually because the server (or a proxy/firewall) periodically closes long-lived connections, or was temporarily unavailable. n8n will automatically retry reactivating the workflow.',
							}),
						);
					}
					conn.removeAllListeners();
				});

				conn.on('error', async (error) => {
					errorReported = true;
					const errorCode = codeOf(error);
					if (['ECONNRESET', 'EPIPE'].includes(errorCode)) {
						this.logger.debug(`IMAP connection was reset (${errorCode}) - reconnecting.`, {
							error,
						});
						try {
							await replaceConnection();
							return;
						} catch (e) {
							this.logger.error('IMAP reconnect did fail', { error: e });
						}
					} else {
						this.logger.error('Email Read Imap node encountered a connection error', { error });
					}
					this.emitError(error);
				});
				return conn;
			});
		};

		const disconnect = (target: ImapSimple) => {
			discardedConnections.add(target);
			try {
				target.end();
			} catch (error) {
				this.logger.warn('Email Read Imap: Could not end the connection cleanly', { error });
			}
		};

		const replaceConnection = async () => {
			disconnect(connection);
			connection = await establishConnection();
			await openMailbox(connection);
		};

		connection = await establishConnection();

		await openMailbox(connection);

		let reconnectionInterval: NodeJS.Timeout | undefined;

		if (options.forceReconnect !== undefined) {
			reconnectionInterval = setInterval(
				() => {
					this.logger.debug('Forcing reconnection of IMAP node.');
					void replaceConnection().catch((error: unknown) => {
						this.logger.error('Email Read Imap: Forced reconnect failed', { error });
						this.emitError(error instanceof Error ? error : new Error(String(error)));
					});
				},
				(options.forceReconnect as number) * 1000 * 60,
			);
		}

		const closeFunction = async () => {
			closeFunctionWasCalled = true;
			if (reconnectionInterval) {
				clearInterval(reconnectionInterval);
			}
			disconnect(connection);
		};

		// Resolve returned-promise so that waiting errors can be emitted
		returnedPromise.resolve();

		return {
			closeFunction,
		};
	}
}
