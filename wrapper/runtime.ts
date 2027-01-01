// How the wrapper reaches Node.js, which is absent in browsers.

import { __napiBindingTarget } from './native.ts';

/**
 * Returns `process` on Node.js and `undefined` in browsers.
 *
 * Node.js built-in modules are looked up with `process.getBuiltinModule()` when
 * a method that needs them runs, instead of being imported, so this module also
 * loads in browsers. It returns the same module objects an import would, which
 * keeps their functions replaceable (tests stub `os.tmpdir`, for example).
 */
export function nodeProcess(): NodeJS.Process | undefined {
  const candidate = globalThis.process;
  return typeof candidate?.getBuiltinModule === 'function' ? candidate : undefined;
}

/**
 * Prepares a file path for the native binding.
 *
 * The WebAssembly build reaches the file system through WASI, which resolves a
 * relative path against `/` instead of the working directory, so on Node.js the
 * path is made absolute first. That gives relative paths the same meaning in
 * both builds. The native addon gets the path unchanged.
 */
export function bindingPath(path: string): string {
  if (__napiBindingTarget === 'native') {
    return path;
  }
  return nodeProcess()?.getBuiltinModule('node:path').resolve(path) ?? path;
}

export function isErrnoException(error: unknown): error is NodeJS.ErrnoException {
  return error instanceof Error && 'code' in error;
}
