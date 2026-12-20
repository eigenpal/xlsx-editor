import { test, expect } from 'bun:test';
import { demoArgs } from './demo';

test('the example starts only a complete connected session with both pins', () => {
  const flags = [
    '--seccomp',
    '/work/profile.json',
    '--seccomp-sha256',
    'a'.repeat(64),
    '--profile-sha256',
    'b'.repeat(64),
  ];
  expect(demoArgs(flags)).toEqual(['--kind', 'connected', ...flags]);
  for (const args of [
    [],
    flags.slice(0, 4),
    [...flags, '--case', 'connected-manual'],
    [...flags, '--kind', 'limits'],
    [...flags, '--port', '8000'],
    [...flags.slice(0, 5), 'bad'],
  ])
    expect(demoArgs(args)).toBeNull();
});
