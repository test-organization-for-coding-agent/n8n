import { EventEmitter } from 'events';

import { ImapSimple, type ImapTransport } from './imap-simple';

const RECONNECT_TIMEOUT = 45_000;
const REPLACE_INTERVAL = 5 * 60 * 1000;

class FakeTransport extends EventEmitter {
	usable = true;

	connect = vi.fn().mockResolvedValue(undefined);

	mailboxOpen = vi.fn().mockResolvedValue({ exists: 0 });

	logout = vi.fn().mockResolvedValue(true);

	close = vi.fn();
}

const neverSettles = async <T>(): Promise<T> => await new Promise<T>(() => {});

const openWatching = async (
	createTransport: () => ImapTransport,
	overrides: { interval?: number } = {},
) =>
	await ImapSimple.connectWith(createTransport, {
		mailbox: 'INBOX',
		timeout: RECONNECT_TIMEOUT,
		...overrides,
	});

/** Hands out each transport in turn, reusing the last once the list runs out. */
const handOut = (...transports: FakeTransport[]) => {
	let index = 0;
	return () => transports[Math.min(index++, transports.length - 1)] as unknown as ImapTransport;
};

beforeEach(() => vi.useFakeTimers());
afterEach(() => vi.useRealTimers());

describe('reconnecting', () => {
	it('restores itself when the transport drops', async () => {
		const [first, second] = [new FakeTransport(), new FakeTransport()];
		const onClose = vi.fn();
		const onReconnect = vi.fn();

		const connection = await openWatching(handOut(first, second));
		connection.onClose(onClose).onReconnect(onReconnect);

		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);

		expect(onReconnect).toHaveBeenCalledTimes(1);
		expect(second.mailboxOpen).toHaveBeenCalledWith('INBOX');
		expect(onClose).not.toHaveBeenCalled();
	});

	it('keeps the same connection, so a handler registered once still runs', async () => {
		const [first, second] = [new FakeTransport(), new FakeTransport()];
		const onArrival = vi.fn().mockResolvedValue(undefined);

		const connection = await openWatching(handOut(first, second));
		connection.onArrival(onArrival);

		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);
		second.emit('exists', { path: 'INBOX', count: 2, prevCount: 1 });
		await vi.advanceTimersByTimeAsync(1);

		expect(onArrival).toHaveBeenCalledWith({ count: 2, prevCount: 1 });
	});

	it('drains the backlog the reopened mailbox reports', async () => {
		const [first, second] = [new FakeTransport(), new FakeTransport()];
		second.mailboxOpen.mockResolvedValue({ exists: 4 });
		const onArrival = vi.fn().mockResolvedValue(undefined);

		const connection = await openWatching(handOut(first, second));
		connection.onArrival(onArrival);

		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);

		expect(onArrival).toHaveBeenCalledWith({ count: 4, prevCount: 0 });
	});

	it('does not report the errors it recovers from', async () => {
		const [first, second] = [new FakeTransport(), new FakeTransport()];
		const onError = vi.fn();

		const connection = await openWatching(handOut(first, second));
		connection.onError(onError);

		first.emit('error', new Error('read ECONNRESET'));
		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);

		expect(onError).not.toHaveBeenCalled();
	});

	it('reports and closes when it cannot get back', async () => {
		const first = new FakeTransport();
		const onError = vi.fn();
		const onClose = vi.fn();
		let handedOutFirst = false;

		const connection = await openWatching(() => {
			if (handedOutFirst) throw new Error('getaddrinfo ENOTFOUND imap.test.com');
			handedOutFirst = true;
			return first as unknown as ImapTransport;
		});
		connection.onError(onError).onClose(onClose);

		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);

		const reported = onError.mock.calls[0][0] as Error;
		expect(reported.message).toContain('ENOTFOUND');
		expect(onClose).toHaveBeenCalledWith('error');
	});

	it('gives up on an attempt that outlives the timeout', async () => {
		const first = new FakeTransport();
		const onError = vi.fn();
		const onClose = vi.fn();
		let handedOutFirst = false;

		const connection = await openWatching(() => {
			if (handedOutFirst) return { connect: neverSettles } as unknown as ImapTransport;
			handedOutFirst = true;
			return first as unknown as ImapTransport;
		});
		connection.onError(onError).onClose(onClose);

		first.emit('close');
		await vi.advanceTimersByTimeAsync(RECONNECT_TIMEOUT + 1);

		expect(onError).toHaveBeenCalledWith(
			expect.objectContaining({ message: 'Reconnecting to the IMAP server timed out' }),
		);
		expect(onClose).toHaveBeenCalledWith('error');
	});

	it('stays silent once it has closed for good', async () => {
		const first = new FakeTransport();
		const onClose = vi.fn();
		let handedOutFirst = false;

		const connection = await openWatching(() => {
			if (handedOutFirst) throw new Error('still down');
			handedOutFirst = true;
			return first as unknown as ImapTransport;
		});
		connection.onClose(onClose);

		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);
		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);

		expect(onClose).toHaveBeenCalledTimes(1);
	});

	it('does not try to restore a connection the caller ended', async () => {
		const [first, second] = [new FakeTransport(), new FakeTransport()];
		const onClose = vi.fn();

		const connection = await openWatching(handOut(first, second));
		connection.onClose(onClose);

		connection.end();
		first.emit('close');
		await vi.advanceTimersByTimeAsync(1);

		expect(onClose).toHaveBeenCalledWith('ended');
		expect(second.connect).not.toHaveBeenCalled();
	});

	describe('on a schedule', () => {
		it('replaces the transport on the interval', async () => {
			const [first, second] = [new FakeTransport(), new FakeTransport()];
			const onReconnect = vi.fn();

			const connection = await openWatching(handOut(first, second), {
				interval: REPLACE_INTERVAL,
			});
			connection.onReconnect(onReconnect);

			await vi.advanceTimersByTimeAsync(REPLACE_INTERVAL + 1);

			expect(first.close).toHaveBeenCalled();
			expect(onReconnect).toHaveBeenCalledTimes(1);
			expect(second.mailboxOpen).toHaveBeenCalledWith('INBOX');
		});

		it('does not let a slow replace stack up behind the next tick', async () => {
			// A replace that outlasts its own interval; a naive interval timer would double up.
			const TICK = 10_000;
			const REPLACE_DURATION = 3 * TICK;
			const startedAt: number[] = [];
			const createTransport = vi.fn(() => {
				const transport = new FakeTransport();
				// The first connect must settle without the clock being driven, so only the
				// replacements are slow.
				if (startedAt.length > 0) {
					transport.connect.mockImplementation(
						async () => await new Promise((resolve) => setTimeout(resolve, REPLACE_DURATION)),
					);
				}
				startedAt.push(Date.now());
				return transport as unknown as ImapTransport;
			});

			await ImapSimple.connectWith(createTransport, {
				mailbox: 'INBOX',
				interval: TICK,
				timeout: 10 * REPLACE_DURATION,
			});
			await vi.advanceTimersByTimeAsync(10 * TICK);

			expect(startedAt.length).toBeGreaterThan(2);
			// The first gap is just the tick; every later one waits out the replace before it.
			for (let i = 2; i < startedAt.length; i++) {
				expect(startedAt[i] - startedAt[i - 1]).toBeGreaterThanOrEqual(TICK + REPLACE_DURATION);
			}
		});

		it('closes instead of piling attempts up when a scheduled replace hangs', async () => {
			const first = new FakeTransport();
			const onError = vi.fn();
			const onClose = vi.fn();
			let attempts = 0;
			const createTransport = vi.fn(() => {
				if (attempts++ === 0) return first as unknown as ImapTransport;
				return { connect: neverSettles } as unknown as ImapTransport;
			});

			const connection = await ImapSimple.connectWith(createTransport, {
				mailbox: 'INBOX',
				interval: REPLACE_INTERVAL,
				timeout: RECONNECT_TIMEOUT,
			});
			connection.onError(onError).onClose(onClose);

			await vi.advanceTimersByTimeAsync(REPLACE_INTERVAL * 4);

			expect(onError).toHaveBeenCalledTimes(1);
			expect(onClose).toHaveBeenCalledExactlyOnceWith('error');
			expect(createTransport).toHaveBeenCalledTimes(2);
		});

		it('stops replacing once the caller ends it', async () => {
			const transport = new FakeTransport();
			const createTransport = vi.fn(() => transport as unknown as ImapTransport);

			const connection = await ImapSimple.connectWith(createTransport, {
				mailbox: 'INBOX',
				interval: REPLACE_INTERVAL,
			});
			connection.end();
			await vi.advanceTimersByTimeAsync(REPLACE_INTERVAL * 3);

			expect(createTransport).toHaveBeenCalledTimes(1);
		});
	});
});
