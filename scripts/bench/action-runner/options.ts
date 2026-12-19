import { UsageError } from '../args.ts';
import { safeRevision } from '../action-inventory/source-tree.ts';
import { catalog, FIXTURE_NAMES } from './catalog.ts';

export const HELP = `bun run check:reads [--staged | --watch] [--base <revision>] [--json]
bun run bench:actions --work [--case <id>] [--fixture <id>] [--compare <report>] [--json]
bun run bench:actions --trace --case <id> [--fixture <id>] [--json]
bun run bench:actions --coverage [--browser] --list [--base <revision>] [--json]
bun run bench:actions --consumers --list [--base <revision>] [--json]
bun run bench:actions --profile --controlled --self-test [--json]
bun run bench:actions --profile --builds [--json]
The work and trace commands also take --seed, --samples and --warmup.
Fixtures: ${Array.from(FIXTURE_NAMES).join(', ')}.
Default cases: ${catalog('grid.500')
  .map((c) => c.id)
  .join(', ')}.`;

const modes = ['--work', '--trace', '--coverage', '--consumers', '--reads'] as const;
const pairs = ['--case', '--fixture', '--compare', '--samples', '--warmup', '--seed', '--base'];
const switches: readonly string[] = [
  ...modes,
  '--browser',
  '--list',
  '--staged',
  '--watch',
  '--json',
];

function refuse(message: string): never {
  throw new UsageError(message + ' Use --help for the supported options.');
}

export function options(args: readonly string[]) {
  const values = new Map<string, string>();
  for (let i = 0; i < args.length; i++) {
    const flag = args[i]!;
    if (values.has(flag)) refuse('Duplicate option.');
    if (switches.includes(flag)) values.set(flag, '');
    else if (pairs.includes(flag)) {
      const value = args[++i];
      if (!value || value.startsWith('-') || value.length > 512 || /[\u0000-\u001f]/u.test(value))
        refuse('Missing or invalid option value.');
      values.set(flag, value);
    } else refuse('Unknown option.');
  }
  const enabled = modes.filter((mode) => values.has(mode));
  const mode = enabled[0];
  if (!mode || enabled.length !== 1) refuse('Choose one command.');
  const allowed = new Set<string>([mode, '--json']);
  switch (mode) {
    case '--work':
    case '--trace':
      for (const f of ['--case', '--fixture', '--samples', '--warmup', '--seed']) allowed.add(f);
      if (mode === '--work') allowed.add('--compare');
      else if (!values.has('--case')) refuse('A trace needs one case.');
      break;
    case '--reads':
      for (const f of ['--staged', '--watch', '--base']) allowed.add(f);
      if (values.has('--staged') && values.has('--watch')) refuse('Choose staged or watch.');
      break;
    case '--coverage':
    case '--consumers':
      if (mode === '--coverage') allowed.add('--browser');
      allowed.add('--base');
      allowed.add('--list');
      if (!values.has('--list')) refuse('The inventory command needs --list.');
      break;
  }
  for (const name of values.keys())
    if (!allowed.has(name)) refuse('Unsupported option combination.');
  const whole = (flag: string, fallback: number, min: number, max: number) => {
    const value = values.get(flag);
    if (value === undefined) return fallback;
    if (!/^(?:0|[1-9][0-9]{0,8})$/.test(value) || Number(value) < min || Number(value) > max)
      refuse('Out of range. ' + flag + ' takes a whole number from ' + min + ' to ' + max + '.');
    return Number(value);
  };
  const fixture = values.get('--fixture') ?? 'grid.500';
  if (!FIXTURE_NAMES.has(fixture)) refuse('Unknown fixture.');
  const all = catalog(fixture);
  const cases = all.filter((row) => !values.has('--case') || values.get('--case') === row.id);
  if (!cases.length) refuse('No matching action for this fixture.');
  const base = values.get('--base') ?? (values.has('--staged') ? 'HEAD' : 'origin/main');
  if (!safeRevision(base)) refuse('Invalid base revision.');
  const samples = whole('--samples', 1, 1, 100);
  if (cases.length * samples > 200) refuse('Use one case for this sample count.');
  return {
    mode,
    json: values.has('--json'),
    fixture,
    cases,
    base,
    samples,
    warmup: whole('--warmup', 0, 0, 10),
    seed: whole('--seed', 7, 0, 999_999_999),
    watch: values.has('--watch'),
    browser: values.has('--browser'),
    staged: values.has('--staged'),
    compare: values.get('--compare'),
  };
}
export type Options = ReturnType<typeof options>;

/** The controlled runs start in their own process without the local DOM harness. */
export function profile(args: readonly string[]): string[] | undefined {
  if (!args.includes('--profile')) return;
  const flags = new Set(args);
  if (flags.size !== args.length) refuse('Duplicate option.');
  flags.delete('--profile');
  const output = flags.delete('--json') ? ['--json'] : [];
  if (flags.size === 1 && flags.has('--builds')) return ['builds', ...output];
  if (flags.size === 2 && flags.has('--controlled') && flags.has('--self-test'))
    return ['response', '--self-test', ...output];
  return refuse('Choose the controlled self-test or the build comparison.');
}
