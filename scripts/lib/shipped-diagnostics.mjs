// The diagnostics that a shipped build must not hold (change `workbook-action-performance`, task
// 4.4; design.md, "Initial measurements and missing counters": "Keep attribution, stack
// inspection and the read inventory in test wrappers. Verify their absence in built packages";
// diagnostics.md, "Evidence boundaries"). Two checks read it: the shipping bundles of the core
// entries (`scripts/bench/action/bundle-exclusion.test.ts`) and the built artifacts of every
// package (`scripts/check-package-artifacts.mjs`).
// - The diagnostic state is the top-level state of a module that a test recorder of that module
//   reads (a function named `*TestRecorder`, declared or assigned to a variable), directly or
//   through the top-level functions of that module: its counters, its registries and its test
//   limits. It is found from the sources each time, so a new recorder is covered with no list to
//   edit. A recorder in a form whose state the parse cannot follow, or that reads a value that its
//   module imports, is refused with an error.
// - A shipped file holds that state when it declares one of its names at the top level, or the
//   name with a number that a bundler adds to keep two names apart. The names come from a parse
//   of the file, not from a text search, so a local variable or a string of the same text does
//   not count.
// - A stack capture is a use of the stack API, or a read of a member or a key `stack`. The check
//   is conservative: the one control is a parser stack, an array `stack` property that a parser
//   receiver declares and that the file reads as an array. A read of the stack of a new error, or
//   of a variable or a parameter that holds one, counts even there; names resolve by scope. It
//   is found in the same parse, so the arguments of the error and the parentheses around it do
//   not hide it.
import { readdirSync, readFileSync, statSync } from 'node:fs';
import path from 'node:path';
import ts from 'typescript';

/** Every source file of the packages, without the tests. */
export function packageSources(root) {
  const out = [];
  const walk = (dir) => {
    for (const name of readdirSync(dir)) {
      if (name === 'node_modules' || name === 'dist' || name === '__tests__' || name === 'test')
        continue;
      const file = path.join(dir, name);
      if (statSync(file).isDirectory()) walk(file);
      else if (/\.(?:[cm]?[jt]sx?|vue)$/.test(name) && !/\.test\./.test(name)) out.push(file);
    }
  };
  for (const pkg of readdirSync(path.join(root, 'packages'))) {
    const src = path.join(root, 'packages', pkg, 'src');
    let isDirectory = false;
    try {
      isDirectory = statSync(src).isDirectory();
    } catch {
      // A package with no source folder has nothing to check.
    }
    if (isDirectory) walk(src);
  }
  return out;
}

const parse = (fileName, code) =>
  ts.createSourceFile(
    fileName,
    code,
    ts.ScriptTarget.Latest,
    true,
    /\.[jt]sx$/.test(fileName) ? ts.ScriptKind.TSX : ts.ScriptKind.TS
  );

/** The names that the top-level statements of `code` declare. */
export function topLevelNames(code, fileName = 'bundle.js') {
  return namesOf(parse(fileName, code));
}

function namesOf(source) {
  const names = new Set();
  const bind = (name) => {
    if (ts.isIdentifier(name)) names.add(name.text);
    else for (const e of name.elements) if (!ts.isOmittedExpression(e)) bind(e.name);
  };
  for (const s of source.statements) {
    if (ts.isVariableStatement(s)) for (const d of s.declarationList.declarations) bind(d.name);
    else if ((ts.isFunctionDeclaration(s) || ts.isClassDeclaration(s)) && s.name)
      names.add(s.name.text);
  }
  return names;
}

/**
 * Each test recorder of the package sources, with the top-level names of its module that it
 * reads. A recorder is a function declaration, or a variable whose value is a function, named
 * `*TestRecorder`. Its state is each top-level variable, class, enum or namespace that it reads,
 * directly or through a top-level function of the same module that it calls or returns, at any
 * depth. A function is read whole: its parameters, their default values and its body, but not its
 * types. A top-level variable is state also when a binding pattern declares it, and so is each
 * top-level name that the value of read state reads: in an object, an array, a class or a
 * function in it. A value in parentheses or with a
 * type-only form (`as`, `satisfies`, `<T>`, `!`) is read as the value. Each script kind is read
 * (`.ts`, `.tsx`, `.mts`, `.cts`, `.js`, `.jsx`, `.mjs`, `.cjs`). A recorder in another form, in
 * a component file, or that reads a value that its module imports, is refused with an error,
 * because its state cannot be found.
 */
export function recorderState(root) {
  const out = [];
  for (const file of packageSources(root)) {
    const code = readFileSync(file, 'utf8');
    if (!/TestRecorder\b/.test(code)) continue;
    const relative = path.relative(root, file);
    const refuse = (name, why) => {
      throw new Error(`${relative}: the test recorder ${name} ${why}, so its state is unknown`);
    };
    // A component file holds its script in a template block, which the parse does not read.
    if (/\.vue$/.test(file)) refuse('in this file', 'is in a component file');
    const source = parse(file, code);
    checkRecorderForms(source, refuse);
    // The top-level functions of the module, by name, and its other top-level declarations, each
    // with its value: a variable, a class, an enum or a namespace. The values that the module
    // imports are state of another module, which this parse does not read.
    const functions = new Map();
    const state = new Map();
    const imported = new Set();
    const bindState = (name, value) => {
      if (ts.isIdentifier(name)) {
        if (isRecorder(name.text)) refuse(name.text, 'has no function value');
        state.set(name.text, value);
      } else
        for (const e of name.elements) if (!ts.isOmittedExpression(e)) bindState(e.name, value);
    };
    for (const s of source.statements) {
      if (ts.isFunctionDeclaration(s) && s.name) {
        if (s.body) functions.set(s.name.text, s);
      } else if (ts.isClassDeclaration(s) && s.name && isRecorder(s.name.text)) {
        refuse(s.name.text, 'is a class');
      } else if (
        (ts.isClassDeclaration(s) || ts.isEnumDeclaration(s) || ts.isModuleDeclaration(s)) &&
        s.name &&
        ts.isIdentifier(s.name)
      ) {
        state.set(s.name.text, s);
      } else if (ts.isImportDeclaration(s) && s.importClause && !s.importClause.isTypeOnly) {
        const { name, namedBindings } = s.importClause;
        if (name) imported.add(name.text);
        if (namedBindings && ts.isNamespaceImport(namedBindings))
          imported.add(namedBindings.name.text);
        else if (namedBindings)
          for (const e of namedBindings.elements) if (!e.isTypeOnly) imported.add(e.name.text);
      } else if (ts.isVariableStatement(s)) {
        for (const d of s.declarationList.declarations) {
          const value = d.initializer && bare(d.initializer);
          if (ts.isIdentifier(d.name) && value && isFunctionValue(value))
            functions.set(d.name.text, value);
          else bindState(d.name, d.initializer);
        }
      } else if (ts.isExportDeclaration(s) && s.exportClause && ts.isNamedExports(s.exportClause)) {
        // `export { f as aTestRecorder }`: a recorder under another name.
        for (const e of s.exportClause.elements)
          if (e.propertyName && isRecorder(e.name.text) && !isRecorder(e.propertyName.text))
            refuse(e.name.text, 'is exported under another name');
      }
    }
    for (const [name, fn] of functions) {
      if (!isRecorder(name)) continue;
      const read = new Set();
      const followed = new Set([name]);
      const visit = (node) => {
        // A type has no value at run time; the expression of a heritage clause does.
        if (ts.isTypeNode(node) && !ts.isExpressionWithTypeArguments(node)) return;
        if (ts.isIdentifier(node)) {
          // In work.summaries the binding is work. A separate cache named summaries may
          // ship. Computed keys and shorthand properties still read their bindings.
          const owner = node.parent;
          if (
            (ts.isPropertyAccessExpression(owner) ||
              ts.isPropertyAssignment(owner) ||
              ts.isMethodDeclaration(owner)) &&
            owner.name === node
          )
            return;
          // State that holds other state, in an object, an array or a function in it: the value
          // is read too.
          if (state.has(node.text)) {
            if (!read.has(node.text) && state.get(node.text)) {
              read.add(node.text);
              visit(state.get(node.text));
            }
            read.add(node.text);
          } else if (functions.has(node.text) && !followed.has(node.text)) {
            followed.add(node.text);
            visit(functions.get(node.text));
          } else if (imported.has(node.text)) {
            refuse(name, `reads ${node.text}, which another module declares`);
          }
        }
        ts.forEachChild(node, visit);
      };
      // The whole function: a default value of a parameter can read the state too.
      visit(fn);
      out.push({ file: relative, recorder: name, state: [...read].sort() });
    }
  }
  return out;
}

const isRecorder = (name) => /TestRecorder$/.test(name);

// Only top-level functions and variables enter the state graph. A recorder defined elsewhere
// could keep a registry live through a second export even if the build drops the recorder.
function checkRecorderForms(source, refuse) {
  const visit = (node) => {
    if (ts.isTypeNode(node)) return;
    let name;
    if (ts.isBinaryExpression(node) && ts.isAssignmentOperator(node.operatorToken.kind)) {
      const target = bare(node.left);
      name = ts.isIdentifier(target) ? target.text : memberOf(target);
    } else if (
      ts.isMethodDeclaration(node) ||
      ts.isPropertyDeclaration(node) ||
      ts.isPropertyAssignment(node) ||
      ts.isGetAccessorDeclaration(node) ||
      ts.isSetAccessorDeclaration(node) ||
      ts.isClassLike(node) ||
      ts.isFunctionExpression(node) ||
      ts.isBindingElement(node) ||
      ts.isParameter(node) ||
      (ts.isFunctionDeclaration(node) && node.parent !== source) ||
      (ts.isVariableDeclaration(node) &&
        (!ts.isVariableStatement(node.parent.parent) || node.parent.parent.parent !== source))
    ) {
      name = node.name && ts.isPrivateIdentifier(node.name) ? node.name.text : keyOf(node.name);
    }
    if (name && isRecorder(name)) refuse(name, 'is not a top-level function or function variable');
    ts.forEachChild(node, visit);
  };
  visit(source);
}

/** True for a function expression or an arrow function. */
const isFunctionValue = (node) => ts.isArrowFunction(node) || ts.isFunctionExpression(node);

/** The members of the stack API: a call or a setting of any of them captures a stack. */
const STACK_API = new Set(['captureStackTrace', 'prepareStackTrace', 'stackTraceLimit']);

/**
 * `node` without what does not change its value: the parentheses around it, a type-only form
 * (`as`, `satisfies`, `<T>`, `!`), and every operand of a comma expression but the last.
 */
function bare(node) {
  for (;;) {
    if (
      ts.isParenthesizedExpression(node) ||
      ts.isAsExpression(node) ||
      ts.isSatisfiesExpression(node) ||
      ts.isTypeAssertionExpression(node) ||
      ts.isNonNullExpression(node)
    )
      node = node.expression;
    else if (ts.isBinaryExpression(node) && node.operatorToken.kind === ts.SyntaxKind.CommaToken)
      node = node.right;
    else return node;
  }
}

/** True when `node` makes a new error: `new Error(...)` or `Error(...)`, of any error class. */
function makesError(node) {
  const n = bare(node);
  if (!ts.isNewExpression(n) && !ts.isCallExpression(n)) return false;
  const callee = bare(n.expression);
  const name = ts.isIdentifier(callee)
    ? callee.text
    : ts.isPropertyAccessExpression(callee)
      ? callee.name.text
      : '';
  return /Error$/.test(name);
}

/** The member name of a property access, or of an element access by a string. */
function memberOf(node) {
  if (ts.isPropertyAccessExpression(node)) return node.name.text;
  if (ts.isElementAccessExpression(node) && ts.isStringLiteralLike(node.argumentExpression))
    return node.argumentExpression.text;
  return undefined;
}

/** The operators whose value is one of their operands: `??`, `||` and `&&`. */
const EITHER = new Set([
  ts.SyntaxKind.QuestionQuestionToken,
  ts.SyntaxKind.BarBarToken,
  ts.SyntaxKind.AmpersandAmpersandToken,
]);

/** The array members that a parser stack reads: `push`, `pop`, `length` and `at`. */
const ARRAY_READS = new Set(['push', 'pop', 'length', 'at']);

/** The text of a property name or a binding key: a name, a string, or a computed string. */
function keyOf(name) {
  if (!name) return undefined;
  if (ts.isIdentifier(name) || ts.isStringLiteralLike(name)) return name.text;
  if (ts.isComputedPropertyName(name)) {
    const key = bare(name.expression);
    if (ts.isStringLiteralLike(key)) return key.text;
  }
  return undefined;
}

/** The nodes with a scope of their own for their parameters and their `var` declarations. */
function isFunctionLike(node) {
  return (
    ts.isFunctionDeclaration(node) ||
    ts.isFunctionExpression(node) ||
    ts.isArrowFunction(node) ||
    ts.isMethodDeclaration(node) ||
    ts.isConstructorDeclaration(node) ||
    ts.isGetAccessorDeclaration(node) ||
    ts.isSetAccessorDeclaration(node) ||
    ts.isClassStaticBlockDeclaration(node)
  );
}

/** The nodes with a scope of their own: a block that is not a function body, and the rest. */
function hasScope(node) {
  return (
    ts.isSourceFile(node) ||
    isFunctionLike(node) ||
    (ts.isBlock(node) && !isFunctionLike(node.parent)) ||
    ts.isCatchClause(node) ||
    ts.isForStatement(node) ||
    ts.isForInStatement(node) ||
    ts.isForOfStatement(node) ||
    ts.isCaseBlock(node)
  );
}

/** Whether `node` is `this.stack`. */
const isThisStack = (node) =>
  memberOf(node) === 'stack' && bare(node.expression).kind === ts.SyntaxKind.ThisKeyword;

/**
 * Whether a class, or a function used as a constructor, declares a parser stack on its instances:
 * a field `stack` whose value is an array literal, or `this.stack = [...]` in its own code.
 */
function declaresStackOn(owner) {
  let found = false;
  const visit = (n) => {
    if (found) return;
    if (
      n !== owner &&
      (ts.isClassLike(n) || ts.isFunctionDeclaration(n) || ts.isFunctionExpression(n))
    )
      return;
    const value =
      ts.isPropertyDeclaration(n) && n.parent === owner
        ? keyOf(n.name) === 'stack' && n.initializer
        : ts.isBinaryExpression(n) &&
          n.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
          isThisStack(bare(n.left)) &&
          n.right;
    if (value && ts.isArrayLiteralExpression(bare(value))) found = true;
    else ts.forEachChild(n, visit);
  };
  visit(owner);
  return found;
}

/** Whether an object literal has a property `stack` whose value is an array literal. */
const holdsArrayStack = (node) =>
  node.properties.some(
    (p) =>
      ts.isPropertyAssignment(p) &&
      keyOf(p.name) === 'stack' &&
      ts.isArrayLiteralExpression(bare(p.initializer))
  );

/**
 * The names that each scope of a parsed file declares, and the facts of each name: whether it
 * holds a new error, whether it is a function that returns one, whether it holds a parser (an
 * object with a parser stack), and whether it is a class or a constructor of parsers. A name
 * resolves in the nearest scope that declares it, so a local name of the same text hides an
 * outer one, and a name that no scope declares has no facts. A parameter takes the facts of the
 * arguments of each direct call of its function.
 */
function bindingsOf(source) {
  const scopes = new Map();
  const scopeOf = (node) => {
    for (let n = node; n; n = n.parent) {
      const scope = scopes.get(n);
      if (scope) return scope;
    }
    return undefined;
  };
  const functionScopeOf = (node) => {
    let n = node;
    while (n.parent && !isFunctionLike(n) && !ts.isSourceFile(n)) n = n.parent;
    return scopes.get(n);
  };
  const resolve = (id) => {
    for (let scope = scopeOf(id); scope; scope = scope.parent) {
      const decl = scope.names.get(id.text);
      if (decl) return decl;
    }
    return undefined;
  };
  const declare = (scope, id, fn) => {
    const decl = { error: false, maker: false, parser: false, parserClass: false, fn };
    scope?.names.set(id.text, decl);
    return decl;
  };
  const bindAll = (scope, name, caught) => {
    if (ts.isIdentifier(name)) declare(scope, name).error = caught;
    else
      for (const e of name.elements) if (!ts.isOmittedExpression(e)) bindAll(scope, e.name, caught);
  };
  // The bindings with a value, the assignments, and the functions, for the facts below.
  const inits = [];
  const assignments = [];
  const makers = [];
  const calls = [];
  const params = new Map();
  const add = (node) => {
    if (hasScope(node)) scopes.set(node, { parent: scopeOf(node.parent), names: new Map() });
    if (ts.isVariableDeclaration(node) && !ts.isCatchClause(node.parent)) {
      const list = node.parent;
      const block = ts.isVariableDeclarationList(list) && list.flags & ts.NodeFlags.BlockScoped;
      const scope = block ? scopeOf(list) : functionScopeOf(list);
      const value = node.initializer && bare(node.initializer);
      if (ts.isIdentifier(node.name) && value && isFunctionValue(value)) {
        const decl = declare(scope, node.name, value);
        decl.parserClass = ts.isFunctionExpression(value) && declaresStackOn(value);
        makers.push(decl);
      } else bindAll(scope, node.name, false);
      if (node.initializer) inits.push([node.name, node.initializer]);
    } else if (ts.isParameter(node)) {
      const scope = scopes.get(node.parent);
      if (ts.isIdentifier(node.name)) {
        const list = params.get(node.parent) ?? [];
        list[node.parent.parameters.indexOf(node)] = declare(scope, node.name);
        params.set(node.parent, list);
      } else bindAll(scope, node.name, false);
      if (node.initializer) inits.push([node.name, node.initializer]);
    } else if (ts.isFunctionDeclaration(node) && node.name && node.body) {
      const decl = declare(scopeOf(node.parent), node.name, node);
      decl.parserClass = declaresStackOn(node);
      makers.push(decl);
    } else if (ts.isClassDeclaration(node) && node.name) {
      declare(scopeOf(node.parent), node.name).parserClass = declaresStackOn(node);
    } else if (ts.isCatchClause(node) && node.variableDeclaration) {
      // The value of a catch clause is what a statement threw: an error, as a rule.
      bindAll(scopes.get(node), node.variableDeclaration.name, true);
    } else if (ts.isImportClause(node) && node.name) {
      declare(scopeOf(node), node.name);
    } else if (ts.isImportSpecifier(node) || ts.isNamespaceImport(node)) {
      declare(scopeOf(node), node.name);
    } else if (
      ts.isBinaryExpression(node) &&
      node.operatorToken.kind === ts.SyntaxKind.EqualsToken
    ) {
      assignments.push([node.left, node.right]);
    } else if (ts.isCallExpression(node)) {
      calls.push(node);
    }
    ts.forEachChild(node, add);
  };
  add(source);
  const isError = (node) => {
    const n = bare(node);
    if (makesError(n)) return true;
    if (ts.isIdentifier(n)) return resolve(n)?.error === true;
    if (ts.isConditionalExpression(n)) return isError(n.whenTrue) || isError(n.whenFalse);
    if (ts.isBinaryExpression(n) && EITHER.has(n.operatorToken.kind))
      return isError(n.left) || isError(n.right);
    if (ts.isCallExpression(n)) {
      const callee = bare(n.expression);
      return ts.isIdentifier(callee) && resolve(callee)?.maker === true;
    }
    return false;
  };
  // `this` in a class or an object literal that declares a parser stack, or in a constructor of
  // parsers or a method that its prototype holds.
  const thisIsParser = (node) => {
    for (let p = node.parent; p; p = p.parent) {
      if (ts.isClassLike(p)) return declaresStackOn(p);
      if (ts.isObjectLiteralExpression(p)) return holdsArrayStack(p);
      if (ts.isFunctionDeclaration(p) || ts.isFunctionExpression(p)) {
        if (declaresStackOn(p)) return true;
        const owner = p.parent;
        if (!ts.isBinaryExpression(owner) || bare(owner.right) !== p) return false;
        const target = bare(owner.left);
        const proto = ts.isPropertyAccessExpression(target) && bare(target.expression);
        const ctor = proto && memberOf(proto) === 'prototype' && bare(proto.expression);
        return !!ctor && ts.isIdentifier(ctor) && resolve(ctor)?.parserClass === true;
      }
    }
    return false;
  };
  const isParser = (node) => {
    const n = bare(node);
    if (n.kind === ts.SyntaxKind.ThisKeyword) return thisIsParser(n);
    if (ts.isIdentifier(n)) return resolve(n)?.parser === true;
    if (ts.isObjectLiteralExpression(n)) return holdsArrayStack(n);
    if (!ts.isNewExpression(n)) return false;
    const callee = bare(n.expression);
    return ts.isIdentifier(callee) && resolve(callee)?.parserClass === true;
  };
  // The return values of each function, without those of the functions inside it.
  const returnsOf = (fn) => {
    if (!fn.body) return [];
    if (!ts.isBlock(fn.body)) return [fn.body];
    const values = [];
    const walk = (node) => {
      if (ts.isReturnStatement(node) && node.expression) values.push(node.expression);
      if (!isFunctionLike(node)) ts.forEachChild(node, walk);
    };
    ts.forEachChild(fn.body, walk);
    return values;
  };
  const returns = new Map(makers.map((decl) => [decl, returnsOf(decl.fn)]));
  // The facts only turn true, so the loop ends: at most once more than there are names.
  let changed = true;
  const mark = (decl, key) => {
    if (!decl || decl[key]) return;
    decl[key] = true;
    changed = true;
  };
  // A name, or each name of an array pattern with an array literal, by position.
  const bindFacts = (name, value) => {
    const v = bare(value);
    if (ts.isIdentifier(name)) {
      // A name that no scope declares is a global of the file.
      const decl = () => resolve(name) ?? declare(scopes.get(source), name);
      if (isError(v)) mark(decl(), 'error');
      if (isParser(v)) mark(decl(), 'parser');
      if (ts.isClassExpression(v) && declaresStackOn(v)) mark(decl(), 'parserClass');
    } else if (
      (ts.isArrayBindingPattern(name) || ts.isArrayLiteralExpression(name)) &&
      ts.isArrayLiteralExpression(v)
    ) {
      name.elements.forEach((e, i) => {
        const item = v.elements[i];
        if (!item || ts.isOmittedExpression(e) || ts.isSpreadElement(item)) return;
        bindFacts(ts.isBindingElement(e) ? e.name : e, item);
      });
    }
  };
  while (changed) {
    changed = false;
    for (const [name, value] of inits) bindFacts(name, value);
    for (const [left, right] of assignments) bindFacts(bare(left), right);
    for (const [decl, values] of returns) if (values.some(isError)) mark(decl, 'maker');
    for (const call of calls) {
      const callee = bare(call.expression);
      const list = ts.isIdentifier(callee) && params.get(resolve(callee)?.fn);
      if (!list) continue;
      call.arguments.forEach((arg, i) => {
        if (isError(arg)) mark(list[i], 'error');
        if (isParser(arg)) mark(list[i], 'parser');
      });
    }
  }
  return { isError, isParser };
}

/**
 * The stack captures of a parsed file. The check is conservative: each read of a member or a key
 * `stack` counts, at any depth of a pattern, and so does each use of the stack API. The one
 * control is a parser stack (a bracket stack, a stack of open elements) on a parser receiver: a
 * new instance of a class that declares an array `stack`, `this` in its code, an object literal
 * with one, or a name or a parameter that holds one (`bindingsOf`). An array read of its `stack`
 * member (`push`, `pop`, `length`, `at`, an index), its array value, and the binding of `stack`
 * from that `this` do not count. A read of the stack of a new error, or of a name that holds one,
 * and a split of a stack count even there. The parse skips strings and comments.
 */
function capturesOf(source) {
  const { isError, isParser } = bindingsOf(source);
  const found = [];
  // An array read of the `stack` member of a parser receiver.
  const arrayRead = (node) => {
    const owner = node.parent;
    if (!owner || !isParser(node.expression) || isError(node.expression)) return false;
    if (ts.isElementAccessExpression(owner) && owner.expression === node)
      return !ts.isStringLiteralLike(owner.argumentExpression);
    if (ts.isPropertyAccessExpression(owner) && owner.expression === node)
      return ARRAY_READS.has(owner.name.text);
    return (
      ts.isBinaryExpression(owner) &&
      owner.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
      owner.left === node &&
      ts.isArrayLiteralExpression(bare(owner.right))
    );
  };
  // The `stack` keys of an assignment pattern, at any depth, but of a parser stack bound from
  // `this`. A binding pattern is visited element by element below.
  const patternReads = (name, value) => {
    const v = value && bare(value);
    if (ts.isObjectBindingPattern(name)) {
      if (v && v.kind === ts.SyntaxKind.ThisKeyword && isParser(v)) return;
      for (const e of name.elements) if (keyOf(e.propertyName ?? e.name) === 'stack') found.push(e);
    } else if (ts.isObjectLiteralExpression(name)) {
      if (v && v.kind === ts.SyntaxKind.ThisKeyword && isParser(v)) return;
      for (const p of name.properties) {
        if (ts.isShorthandPropertyAssignment(p) || ts.isPropertyAssignment(p))
          if (keyOf(p.name) === 'stack') found.push(p);
        // A nested target: `{ error: { stack: text } } = e`, also with a default value.
        let target = ts.isPropertyAssignment(p) ? bare(p.initializer) : undefined;
        if (target && ts.isBinaryExpression(target)) target = bare(target.left);
        if (target) patternReads(target, undefined);
      }
    } else if (ts.isArrayLiteralExpression(name)) {
      for (const e of name.elements) {
        let target = ts.isSpreadElement(e) ? bare(e.expression) : bare(e);
        if (ts.isBinaryExpression(target)) target = bare(target.left);
        patternReads(target, undefined);
      }
    }
  };
  const visit = (node) => {
    const member = memberOf(node);
    // The name of a member access is read with the access, not alone.
    const named =
      node.parent && ts.isPropertyAccessExpression(node.parent) && node.parent.name === node;
    const api = ts.isIdentifier(node) && !named ? node.text : member;
    if (api !== undefined && STACK_API.has(api)) found.push(node);
    else if (member === 'stack') {
      const split = node.parent && memberOf(node.parent) === 'split';
      if (isError(node.expression) || split || !arrayRead(node)) found.push(node);
    } else if (
      ts.isVariableDeclaration(node) ||
      ts.isParameter(node) ||
      ts.isBindingElement(node)
    ) {
      // `const { stack } = e`, `function f({ stack } = e)`, also without a value.
      if (!ts.isIdentifier(node.name)) patternReads(node.name, node.initializer);
    } else if (
      // `({ stack } = e)`, `[{ stack }] = [e]`: an assignment pattern.
      ts.isBinaryExpression(node) &&
      node.operatorToken.kind === ts.SyntaxKind.EqualsToken
    ) {
      patternReads(bare(node.left), node.right);
    }
    ts.forEachChild(node, visit);
  };
  visit(source);
  return found.map((n) => n.getText(source).slice(0, 80));
}

/** The stack captures of `code`: a call or a setting of the stack API, or a read of a stack. */
export function stackCaptures(code, fileName = 'bundle.js') {
  return capturesOf(parse(fileName, code));
}

const escape = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * The diagnostic state that `code` declares at the top level, as `file name (declared name)`, and
 * its stack captures, as `stack capture: text`.
 */
export function shippedDiagnostics(code, recorders, fileName = 'bundle.js') {
  const source = parse(fileName, code);
  const names = [...namesOf(source)];
  const found = [];
  for (const r of recorders)
    for (const name of r.state) {
      const own = new RegExp(`^${escape(name)}\\d*$`);
      for (const declared of names)
        if (own.test(declared)) found.push(`${r.file} ${name} (${declared})`);
    }
  for (const capture of capturesOf(source)) found.push(`stack capture: ${capture}`);
  return found;
}
