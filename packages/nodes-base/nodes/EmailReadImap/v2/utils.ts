import { type FetchOptions, type ImapSimple, type Message } from '@n8n/imap';
import { simpleParser, type Source as ParserSource } from 'mailparser';
import {
	type INodeExecutionData,
	type IDataObject,
	type ITriggerFunctions,
	deepCopy,
	NodeOperationError,
	type IBinaryKeyData,
} from 'n8n-workflow';

import { toSearchObject, type SearchCriteria } from '../search-criteria';

async function parseRawEmail(
	this: ITriggerFunctions,
	messageEncoded: ParserSource,
	dataPropertyNameDownload: string,
): Promise<INodeExecutionData> {
	const responseData = await simpleParser(messageEncoded);
	const headers: IDataObject = {};
	const additionalData: IDataObject = {};

	for (const header of responseData.headerLines) {
		headers[header.key] = header.line;
	}

	additionalData.headers = headers;
	additionalData.headerLines = undefined;

	const binaryData: IBinaryKeyData = {};
	if (responseData.attachments) {
		for (let i = 0; i < responseData.attachments.length; i++) {
			const attachment = responseData.attachments[i];
			binaryData[`${dataPropertyNameDownload}${i}`] = await this.helpers.prepareBinaryData(
				attachment.content,
				attachment.filename,
				attachment.contentType,
			);
		}

		additionalData.attachments = undefined;
	}

	const json: IDataObject = { ...responseData, ...additionalData };

	return {
		// v2.2+ deep-serializes the mail so the Date and any other non-JSON values stay JSON-safe
		json: this.getNode().typeVersion >= 2.2 ? deepCopy(json) : json,
		binary: Object.keys(binaryData).length ? binaryData : undefined,
	} as INodeExecutionData;
}

const EMAIL_BATCH_SIZE = 20;

const FETCH_OPTIONS: Record<string, FetchOptions> = {
	resolved: { source: true },
	simple: { headers: true, bodyStructure: true },
	raw: { text: true },
};

export async function getNewEmails(
	this: ITriggerFunctions,
	{
		onEmailBatch,
		imapConnection,
		postProcessAction,
		searchCriteria,
	}: {
		imapConnection: ImapSimple;
		searchCriteria: SearchCriteria[];
		postProcessAction: string;
		onEmailBatch: (data: INodeExecutionData[]) => Promise<void>;
	},
) {
	const format = this.getNodeParameter('format', 0) as string;

	const fetchOptions = FETCH_OPTIONS[format] ?? {};

	let results: Message[] = [];
	let maxUid = 0;

	const staticData = this.getWorkflowStaticData('node');
	const limit = this.getNode().typeVersion >= 2.1 ? EMAIL_BATCH_SIZE : undefined;

	do {
		if (maxUid) {
			searchCriteria = searchCriteria.filter((criteria: SearchCriteria) => {
				if (Array.isArray(criteria)) {
					return !['UID', 'SINCE'].includes(criteria[0]);
				}
				return true;
			});

			searchCriteria.push(['UID', `${maxUid}:*`]);
		}
		results = await imapConnection.search(toSearchObject(searchCriteria), fetchOptions, limit);

		this.logger.debug(`Process ${results.length} new emails in node "EmailReadImap"`);

		const newEmails: INodeExecutionData[] = [];
		const processedUids: number[] = [];
		let newEmail: INodeExecutionData;
		let propertyName: string;

		// All properties get by default moved to metadata except the ones
		// which are defined here which get set on the top level.
		const topLevelProperties = ['cc', 'date', 'from', 'subject', 'to'];

		if (format === 'resolved') {
			const dataPropertyAttachmentsPrefixName = this.getNodeParameter(
				'dataPropertyAttachmentsPrefixName',
			) as string;

			for (const message of results) {
				const lastMessageUid = this.getWorkflowStaticData('node').lastMessageUid as number;
				if (lastMessageUid !== undefined && message.uid <= lastMessageUid) {
					continue;
				}

				// Track the maximum UID to update staticData later
				if (message.uid > maxUid) {
					maxUid = message.uid;
				}
				if (message.source === undefined) {
					throw new NodeOperationError(this.getNode(), 'Email part could not be parsed.');
				}
				const parsedEmail = await parseRawEmail.call(
					this,
					message.source,
					dataPropertyAttachmentsPrefixName,
				);

				parsedEmail.json.attributes = {
					uid: message.uid,
				};

				newEmails.push(parsedEmail);
				processedUids.push(message.uid);
			}
		} else if (format === 'simple') {
			const downloadAttachments = this.getNodeParameter('downloadAttachments') as boolean;

			let dataPropertyAttachmentsPrefixName = '';
			if (downloadAttachments) {
				dataPropertyAttachmentsPrefixName = this.getNodeParameter(
					'dataPropertyAttachmentsPrefixName',
				) as string;
			}

			for (const message of results) {
				const lastMessageUid = this.getWorkflowStaticData('node').lastMessageUid as number;
				if (lastMessageUid !== undefined && message.uid <= lastMessageUid) {
					continue;
				}

				// Track the maximum UID to update staticData later
				if (message.uid > maxUid) {
					maxUid = message.uid;
				}
				const messageBody = message.headers;

				if (!messageBody) {
					this.logger.warn(`Skipping email UID ${message.uid}: HEADER part missing or empty`);
					continue;
				}

				newEmail = {
					json: {
						textHtml: await imapConnection.downloadText(message, 'html'),
						textPlain: await imapConnection.downloadText(message, 'plain'),
						metadata: {} as IDataObject,
						attributes: {
							uid: message.uid,
						} as IDataObject,
					},
				};

				for (propertyName of Object.keys(messageBody)) {
					if (messageBody[propertyName].length) {
						if (topLevelProperties.includes(propertyName)) {
							newEmail.json[propertyName] = messageBody[propertyName][0];
						} else {
							(newEmail.json.metadata as IDataObject)[propertyName] = messageBody[propertyName][0];
						}
					}
				}

				if (downloadAttachments) {
					const attachments = await imapConnection.downloadAttachments(message);
					const binaries = await Promise.all(
						attachments.map(
							async ({ content, filename }) =>
								await this.helpers.prepareBinaryData(content, filename),
						),
					);

					if (binaries.length) {
						newEmail.binary = {};
						binaries.forEach((binary, i) => {
							newEmail.binary![`${dataPropertyAttachmentsPrefixName}${i}`] = binary;
						});
					}
				}

				newEmails.push(newEmail);
				processedUids.push(message.uid);
			}
		} else if (format === 'raw') {
			for (const message of results) {
				const lastMessageUid = this.getWorkflowStaticData('node').lastMessageUid as number;
				if (lastMessageUid !== undefined && message.uid <= lastMessageUid) {
					continue;
				}

				// Track the maximum UID to update staticData later
				if (message.uid > maxUid) {
					maxUid = message.uid;
				}
				if (message.text === undefined) {
					throw new NodeOperationError(this.getNode(), 'Email part could not be parsed.');
				}
				// Return base64 string
				newEmail = {
					json: {
						raw: message.text,
					},
				};

				newEmails.push(newEmail);
				processedUids.push(message.uid);
			}
		}

		if (postProcessAction === 'read' && processedUids.length > 0) {
			await imapConnection.addFlags(processedUids, '\\SEEN');
		}

		await onEmailBatch(newEmails);

		if (maxUid > ((staticData.lastMessageUid as number) ?? 0)) {
			staticData.lastMessageUid = maxUid;
		}
	} while (results.length >= EMAIL_BATCH_SIZE);
}
