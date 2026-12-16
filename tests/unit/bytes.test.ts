import { describe, expect, it } from 'vitest';
import { compactBytes, equalBytes, sha256Hex } from '../../src/core/bytes';

describe('byte helpers', () => {
	it('copies only the valid range when the input is a sub-view', () => {
		const source = Uint8Array.of(90, 65, 66, 91).subarray(1, 3);
		expect([...new Uint8Array(Uint8Array.from(source).buffer)]).toEqual([65, 66]);
		expect([...compactBytes(source)]).toEqual([65, 66]);
		expect(equalBytes(source, Uint8Array.of(65, 66))).toBe(true);
	});

	it('compares lengths and all bytes', () => {
		expect(equalBytes(Uint8Array.of(1, 2), Uint8Array.of(1, 2, 3))).toBe(false);
		expect(equalBytes(Uint8Array.of(1, 2), Uint8Array.of(1, 3))).toBe(false);
		expect(equalBytes(new Uint8Array(0), new Uint8Array(0))).toBe(true);
	});

	it('hashes the empty string and abc with standard SHA-256', () => {
		const encoder = new TextEncoder();
		expect(sha256Hex(new Uint8Array(0))).toBe(
			'e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855',
		);
		expect(sha256Hex(encoder.encode('abc'))).toBe(
			'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad',
		);
	});

	it('hashes a message spanning multiple blocks', () => {
		const input = new TextEncoder().encode('a'.repeat(1000));
		expect(sha256Hex(input)).toBe(
			'41edece42d63e8d9bf515a9ba6932e1c20cbc9f5a5d134645adb5db1b9737ea3',
		);
	});
});
