import { type ImapSimple } from '@n8n/imap';
import { mock, mockDeep } from 'vitest-mock-extended';
import { returnJsonArray } from 'n8n-core';
import type { INode, ITriggerFunctions, IDataObject } from 'n8n-workflow';

import { getNewEmails } from '../../v2/utils';

describe('Test IMap V2 utils', () => {
	afterEach(() => vi.resetAllMocks());

	describe('getNewEmails', () => {
		const triggerFunctions = mockDeep<ITriggerFunctions>({
			helpers: { returnJsonArray },
		});

		const message = {
			uid: 873,
			source: 'Body content',
			headers: { subject: ['Hello'] },
			text: 'txt',
		};

		const imapConnection = mock<ImapSimple>({
			search: vi.fn().mockResolvedValue([message]),
			downloadText: vi.fn().mockResolvedValue('text'),
			downloadAttachments: vi.fn().mockResolvedValue([]),
		});

		it('should return new emails', async () => {
			const expectedResults = [
				{
					format: 'resolved',
					expected: {
						json: {
							attachments: undefined,
							headers: { '': 'Body content' },
							headerLines: undefined,
							html: false,
							attributes: {
								uid: 873,
							},
						},
						binary: undefined,
					},
				},
				{
					format: 'simple',
					expected: {
						json: {
							textHtml: 'text',
							textPlain: 'text',
							metadata: {},
							subject: 'Hello',
							attributes: {
								uid: 873,
							},
						},
					},
				},
				{
					format: 'raw',
					expected: {
						json: { raw: 'txt' },
					},
				},
			];

			expectedResults.forEach(async (expectedResult) => {
				triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion: 2.1 }));
				triggerFunctions.getNodeParameter
					.calledWith('format')
					.mockReturnValue(expectedResult.format);
				triggerFunctions.getNodeParameter
					.calledWith('dataPropertyAttachmentsPrefixName')
					.mockReturnValue('resolved');
				triggerFunctions.getWorkflowStaticData.mockReturnValue({});

				const onEmailBatch = vi.fn();
				await getNewEmails.call(triggerFunctions, {
					imapConnection,
					searchCriteria: ['UNSEEN'],
					postProcessAction: '',
					onEmailBatch,
				});

				expect(onEmailBatch).toHaveBeenCalledTimes(1);
				expect(onEmailBatch).toHaveBeenCalledWith([expectedResult.expected]);
			});
		});

		const rawEmailWithDate = 'Date: Wed, 01 Jan 2020 12:00:00 +0000\r\nSubject: Hello\r\n\r\nBody';

		const resolveEmailWithDate = async (typeVersion: number) => {
			const messageWithDate = { uid: 950, source: rawEmailWithDate };
			const localConnection = mock<ImapSimple>({
				search: vi.fn().mockResolvedValue([messageWithDate]),
			});

			triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion }));
			triggerFunctions.getNodeParameter.calledWith('format').mockReturnValue('resolved');
			triggerFunctions.getNodeParameter
				.calledWith('dataPropertyAttachmentsPrefixName')
				.mockReturnValue('resolved');
			triggerFunctions.getWorkflowStaticData.mockReturnValue({});

			const onEmailBatch = vi.fn();
			await getNewEmails.call(triggerFunctions, {
				imapConnection: localConnection,
				searchCriteria: ['UNSEEN'],
				postProcessAction: '',
				onEmailBatch,
			});
			return onEmailBatch.mock.calls[0][0][0] as { json: { date: unknown } };
		};

		it('should return the mail date as an ISO string in resolved format on version 2.2', async () => {
			const item = await resolveEmailWithDate(2.2);
			expect(item.json.date).toBe('2020-01-01T12:00:00.000Z');
		});

		it('should keep the mail date as a Date object in resolved format before version 2.2', async () => {
			const item = await resolveEmailWithDate(2.1);
			expect(item.json.date).toBeInstanceOf(Date);
		});

		it('should skip emails with missing HEADER part in simple format', async () => {
			const messageWithoutHeader = { uid: 900, text: 'txt' };

			const localConnection = mock<ImapSimple>({
				search: vi.fn().mockResolvedValue([messageWithoutHeader]),
			});

			triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion: 2.1 }));
			triggerFunctions.getNodeParameter.calledWith('format').mockReturnValue('simple');
			triggerFunctions.getNodeParameter.calledWith('downloadAttachments').mockReturnValue(false);
			triggerFunctions.getWorkflowStaticData.mockReturnValue({});

			const onEmailBatch = vi.fn();
			await getNewEmails.call(triggerFunctions, {
				imapConnection: localConnection,
				searchCriteria: ['UNSEEN'],
				postProcessAction: 'nothing',
				onEmailBatch,
			});

			expect(onEmailBatch).toHaveBeenCalledWith([]);
			expect(triggerFunctions.logger.warn).toHaveBeenCalledWith(
				expect.stringContaining('HEADER part missing'),
			);
		});

		it('should only mark processed emails as read, not filtered-out ones', async () => {
			const staticData: IDataObject = { lastMessageUid: 873 };
			const messages = [
				{
					uid: 870,
					headers: { from: ['a@b.com'] },
					text: 'txt',
				},
				{
					uid: 873,
					headers: { from: ['b@b.com'] },
					text: 'txt',
				},
				{
					uid: 875,
					headers: { from: ['c@b.com'] },
					text: 'txt',
				},
			];

			const localConnection = mock<ImapSimple>({
				search: vi.fn().mockResolvedValue(messages),
			});

			triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion: 2.1 }));
			triggerFunctions.getNodeParameter.calledWith('format').mockReturnValue('simple');
			triggerFunctions.getNodeParameter.calledWith('downloadAttachments').mockReturnValue(false);
			triggerFunctions.getWorkflowStaticData.mockReturnValue(staticData);

			const onEmailBatch = vi.fn();
			await getNewEmails.call(triggerFunctions, {
				imapConnection: localConnection,
				searchCriteria: ['UNSEEN'],
				postProcessAction: 'read',
				onEmailBatch,
			});

			expect(localConnection.addFlags).toHaveBeenCalledTimes(1);
			expect(localConnection.addFlags).toHaveBeenCalledWith([875], '\\SEEN');
			expect(onEmailBatch).toHaveBeenCalledWith([
				expect.objectContaining({
					json: expect.objectContaining({
						attributes: { uid: 875 },
					}),
				}),
			]);
		});

		it('should not call addFlags when all messages are filtered out', async () => {
			const staticData: IDataObject = { lastMessageUid: 873 };
			const messages = [
				{
					uid: 873,
					headers: { from: ['a@b.com'] },
					text: 'txt',
				},
			];

			const localConnection = mock<ImapSimple>({
				search: vi.fn().mockResolvedValue(messages),
			});

			triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion: 2.1 }));
			triggerFunctions.getNodeParameter.calledWith('format').mockReturnValue('simple');
			triggerFunctions.getNodeParameter.calledWith('downloadAttachments').mockReturnValue(false);
			triggerFunctions.getWorkflowStaticData.mockReturnValue(staticData);

			const onEmailBatch = vi.fn();
			await getNewEmails.call(triggerFunctions, {
				imapConnection: localConnection,
				searchCriteria: ['UNSEEN'],
				postProcessAction: 'read',
				onEmailBatch,
			});

			expect(localConnection.addFlags).not.toHaveBeenCalled();
			expect(onEmailBatch).toHaveBeenCalledWith([]);
		});

		it('should update lastMessageUid between batch iterations to prevent duplicates', async () => {
			const staticData: IDataObject = {};
			const batch1 = Array.from({ length: 20 }, (_, i) => ({
				uid: i + 1,
				headers: { from: [`user${i}@test.com`] },
				text: 'txt',
			}));
			const batch2 = [
				{
					uid: 20,
					headers: { from: ['user20@test.com'] },
					text: 'txt',
				},
				{
					uid: 21,
					headers: { from: ['user21@test.com'] },
					text: 'txt',
				},
			];

			const localConnection = mock<ImapSimple>({
				search: vi.fn().mockResolvedValueOnce(batch1).mockResolvedValueOnce(batch2),
			});

			triggerFunctions.getNode.mockReturnValue(mock<INode>({ typeVersion: 2.1 }));
			triggerFunctions.getNodeParameter.calledWith('format').mockReturnValue('simple');
			triggerFunctions.getNodeParameter.calledWith('downloadAttachments').mockReturnValue(false);
			triggerFunctions.getWorkflowStaticData.mockReturnValue(staticData);

			const allBatchedUids: number[][] = [];
			const onEmailBatch = vi.fn().mockImplementation((data) => {
				allBatchedUids.push(
					data.map((item: { json: { attributes: { uid: number } } }) => item.json.attributes.uid),
				);
			});

			await getNewEmails.call(triggerFunctions, {
				imapConnection: localConnection,
				searchCriteria: ['UNSEEN'],
				postProcessAction: 'nothing',
				onEmailBatch,
			});

			expect(onEmailBatch).toHaveBeenCalledTimes(2);

			const allEmittedUids = allBatchedUids.flat();
			const uniqueUids = new Set(allEmittedUids);
			expect(allEmittedUids.length).toBe(uniqueUids.size);

			expect(allBatchedUids[0]).toHaveLength(20);
			expect(allBatchedUids[1]).toEqual([21]);
			expect(staticData.lastMessageUid).toBe(21);
		});
	});
});
