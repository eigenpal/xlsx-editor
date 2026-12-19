/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Frame codec of the worker transport (server-workbook-calculation task 1.3, design section 6).
import { describe, expect, test } from 'bun:test';
import {
  FrameDecoder,
  type FrameHeader,
  HEADER_BYTES,
  type HeaderFault,
  type HeaderVerdict,
  ackPayload,
  cancelPayload,
  channelCode,
  channelFromCode,
  creditPayload,
  decodeAck,
  decodeCancel,
  decodeCredit,
  decodeHeader,
  decodeHello,
  encodeHeader,
  helloPayload,
} from '../frame';

function collect(verdict: (header: FrameHeader) => HeaderVerdict = () => 'buffer') {
  const frames: { header: FrameHeader; payload: Uint8Array | null }[] = [];
  const faults: HeaderFault[] = [];
  const decoder = new FrameDecoder({
    header: verdict,
    frame: (header, payload) => {
      frames.push({ header, payload: payload === null ? null : payload.slice() });
      return true;
    },
    fault: (fault) => faults.push(fault),
  });
  return { decoder, frames, faults };
}

const DATA: FrameHeader = { kind: 'data', channel: 1, exchange: 7, seq: 3, length: 5 };

describe('frame header', () => {
  test('round-trips every field big-endian', () => {
    const header: FrameHeader = {
      kind: 'open',
      channel: 2,
      exchange: 0xfffffffe,
      seq: 0x01020304,
      length: 65_540,
    };
    const encoded = encodeHeader(header);
    expect(encoded.length).toBe(HEADER_BYTES);
    expect([...encoded.subarray(0, 4)]).toEqual([0x58, 0x54, 1, 2]);
    expect(decodeHeader(encoded)).toEqual({ ok: true, header });
  });

  test('refuses a bad magic, version, kind or reserved byte before the payload', () => {
    const cases: [number, number, HeaderFault][] = [
      [0, 0x00, 'bad-magic'],
      [2, 2, 'version-mismatch'],
      [3, 9, 'bad-kind'],
      [3, 0, 'bad-kind'],
      [5, 1, 'bad-reserved'],
      [7, 1, 'bad-reserved'],
    ];
    for (const [offset, value, fault] of cases) {
      const encoded = encodeHeader(DATA);
      encoded[offset] = value;
      expect(decodeHeader(encoded)).toEqual({ ok: false, fault });
    }
  });
});

describe('frame decoder', () => {
  test('reassembles frames split at every byte boundary and copies payloads', () => {
    const payload = Uint8Array.of(1, 2, 3, 4, 5);
    const stream = new Uint8Array([
      ...encodeHeader(DATA),
      ...payload,
      ...encodeHeader({ ...DATA, kind: 'end', length: 0 }),
    ]);
    for (let size = 1; size <= stream.length; size += 1) {
      const { decoder, frames } = collect();
      for (let offset = 0; offset < stream.length; offset += size)
        decoder.push(stream.subarray(offset, offset + size));
      expect(frames.map((frame) => frame.header.kind)).toEqual(['data', 'end']);
      expect([...(frames[0].payload as Uint8Array)]).toEqual([1, 2, 3, 4, 5]);
      expect(frames[0].payload?.buffer).not.toBe(stream.buffer);
    }
  });

  test('skips a payload without buffering it', () => {
    const { decoder, frames } = collect(() => 'skip');
    decoder.push(new Uint8Array([...encodeHeader(DATA), 9, 9, 9, 9, 9]));
    expect(frames).toEqual([{ header: DATA, payload: null }]);
  });

  test('stops on a fault or a stop verdict and ignores later bytes', () => {
    const bad = encodeHeader(DATA);
    bad[0] = 0;
    const faulted = collect();
    faulted.decoder.push(new Uint8Array([...bad, ...encodeHeader(DATA)]));
    expect(faulted.faults).toEqual(['bad-magic']);
    expect(faulted.frames).toEqual([]);
    expect(faulted.decoder.isStopped).toBe(true);

    let allocations = 0;
    const stopped = collect(() => {
      allocations += 1;
      return 'stop';
    });
    // A header that claims 4 GiB is refused before a payload byte is read.
    stopped.decoder.push(encodeHeader({ ...DATA, length: 0xffff_ffff }));
    stopped.decoder.push(new Uint8Array(64));
    expect(allocations).toBe(1);
    expect(stopped.frames).toEqual([]);
  });
});

describe('control payloads', () => {
  test('round-trip and refuse unknown codes', () => {
    expect(decodeCancel(cancelPayload('consumer-blocked'))).toBe('consumer-blocked');
    expect(decodeCancel(Uint8Array.of(0))).toBeUndefined();
    expect(decodeCancel(Uint8Array.of(7))).toBeUndefined();
    expect(decodeCancel(Uint8Array.of(1, 1))).toBeUndefined();
    expect(decodeAck(ackPayload('consumed'))).toBe('consumed');
    expect(decodeAck(ackPayload('cancelled'))).toBe('cancelled');
    expect(decodeAck(Uint8Array.of(3))).toBeUndefined();
    expect(decodeCredit(creditPayload(3))).toBe(3);
    expect(decodeCredit(Uint8Array.of(1))).toBeUndefined();
    expect(decodeHello(helloPayload('responder', 0xdeadbeef))).toEqual({
      role: 'responder',
      fingerprint: 0xdeadbeef,
    });
    const reserved = helloPayload('initiator', 1);
    reserved[2] = 1;
    expect(decodeHello(reserved)).toBeUndefined();
    expect(channelFromCode(channelCode('diagnostic'))).toBe('diagnostic');
    expect(channelFromCode(0)).toBeUndefined();
    expect(channelFromCode(4)).toBeUndefined();
  });
});
