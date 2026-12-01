// Werkbook engine: the loader of the WASM module.
//
// loadEngine() loads werkbook.wasm and the Go support script (wasm_exec.js),
// starts the module and returns an engine. An engine makes sessions. A
// session holds one workbook and has the functions of the JavaScript API
// contract in web/README.md.
//
// This module imports no other module and does not use the DOM, so it also
// runs in Node (web/smoke/smoke.mjs) and can be used with no editor.
//
// It leaves no name on the global object, with one exception: `fs`. A page
// can then have this module and a different Go program, and code of the page
// that looks for `process` does not find the stand-in of wasm_exec.js.
//
//   - `Go`: wasm_exec.js defines the class as a global. The loader takes it
//     and puts back the value that the global had.
//   - `process` and `path`: wasm_exec.js sets stand-ins where the host has
//     none. The Go runtime reads them one time, when it starts, so they are
//     globals only for the start of a module.
//   - The ready function: the module gets the engine to the loader through a
//     global function with a name that is used one time. The name goes to the
//     module in the environment variable WERKBOOK_READY.
//   - `fs`: wasm_exec.js reads this global each time that the Go program
//     writes a line (a panic message, for example), so its stand-in stays.

const DEFAULT_TIMEOUT_MS = 30000;
const READY_ENV = 'WERKBOOK_READY';
// The globals that the Go runtime reads only when it starts.
const START_GLOBALS = ['process', 'path'];

const runtimes = new Map(); // URL of wasm_exec.js -> Promise of { Go, standIns }
let readyCount = 0;

const messageOf = (err) => (err && err.message ? err.message : String(err));

function fileName(url) {
  const parts = String(url).split(/[?#]/)[0].split('/');
  return parts[parts.length - 1] || String(url);
}

// restoreGlobal gives the global `name` the state that `before` has: the
// property descriptor from before a change, or undefined for no property.
function restoreGlobal(name, before) {
  if (before) Object.defineProperty(globalThis, name, before);
  else delete globalThis[name];
}

// loadRuntime imports wasm_exec.js one time and takes what it put on the
// global object.
function loadRuntime(url) {
  const key = String(url);
  if (!runtimes.has(key)) {
    const names = ['Go', ...START_GLOBALS];
    const before = new Map(names.map((name) => [name, Object.getOwnPropertyDescriptor(globalThis, name)]));
    const values = new Map(names.map((name) => [name, globalThis[name]]));
    const loaded = import(key).then(
      () => {
        const Go = globalThis.Go;
        const standIns = {};
        for (const name of START_GLOBALS) {
          if (globalThis[name] !== values.get(name)) standIns[name] = globalThis[name];
        }
        for (const name of names) {
          if (globalThis[name] !== values.get(name)) restoreGlobal(name, before.get(name));
        }
        if (typeof Go !== 'function') throw new Error(`${fileName(url)} did not define the Go class.`);
        return { Go, standIns };
      },
      (err) => {
        runtimes.delete(key); // the next call tries again
        throw new Error(`${fileName(url)} did not load: ${messageOf(err)}`);
      },
    );
    runtimes.set(key, loaded);
  }
  return runtimes.get(key);
}

// installStandIns sets the stand-ins as globals where the host has none. It
// returns the function that removes them.
function installStandIns(standIns) {
  const undo = [];
  for (const name of Object.keys(standIns)) {
    if (globalThis[name]) continue;
    const before = Object.getOwnPropertyDescriptor(globalThis, name);
    globalThis[name] = standIns[name];
    undo.push(() => restoreGlobal(name, before));
  }
  return () => {
    while (undo.length) undo.pop()();
  };
}

const isBytes = (v) => v instanceof ArrayBuffer || ArrayBuffer.isView(v);

// compile makes the WebAssembly.Module. source is absent (fetch the URL),
// the bytes of the module, a WebAssembly.Module, or a Response or a promise
// of one.
async function compile(source, url) {
  try {
    if (source instanceof WebAssembly.Module) return source;
    if (isBytes(source)) return await WebAssembly.compile(source);
    const res = await (source || fetch(url));
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    // Streaming needs the type application/wasm. A host that serves the file
    // with a different type still works: the module then compiles from the
    // complete bytes.
    const type = (res.headers.get('content-type') || '').split(';')[0].trim().toLowerCase();
    if (type === 'application/wasm' && typeof WebAssembly.compileStreaming === 'function') {
      return await WebAssembly.compileStreaming(res);
    }
    return await WebAssembly.compile(await res.arrayBuffer());
  } catch (err) {
    const what = source ? 'The WebAssembly module' : fileName(url);
    throw new Error(`${what} did not load: ${messageOf(err)}`);
  }
}

// makeSession makes one session object: a function for each name of the
// contract, and close(). The functions do not throw: an error of the call
// itself (the Go program stopped) is an { ok: false, error } result too.
function makeSession(raw, names) {
  const id = raw.newSession();
  const session = {};
  for (const name of names) {
    session[name] = (...args) => {
      try {
        return raw.call(id, name, ...args);
      } catch (err) {
        return { ok: false, error: messageOf(err) };
      }
    };
  }
  session.close = () => {
    try {
      raw.closeSession(id);
    } catch (err) {
      // The Go program stopped: there is no session to close.
    }
  };
  return Object.freeze(session);
}

// loadEngine loads and starts the WASM module.
//
// options:
//   wasmUrl?: string | URL  // where werkbook.wasm is. Default: one directory
//                           // above this module, where "make web" puts it.
//   wasm?: BufferSource | WebAssembly.Module | Response | Promise<Response>
//                           // the module itself, in the place of a fetch of
//                           // wasmUrl (Node, or a host with its own fetch)
//   wasmExecUrl?: string | URL  // where wasm_exec.js is. It must be the
//                           // file of the Go version that built the module.
//                           // Default: one directory above this module.
//   timeoutMs?: number      // the time that the complete load can take: the
//                           // two files and the start. Default: 30000.
//
// It returns a promise of an engine:
//   {
//     version: string,       // the version of the werkbook library
//     functions: string[],   // the names of the session functions
//     createSession(): Session,
//     exited: Promise<Error | undefined>,
//   }
//
// createSession() makes a session with an empty workbook. A session has the
// functions of the contract (session.open(bytes), session.getRange(...)) and
// close(), which lets the engine free the workbook. After close(), each
// function of the session returns { ok: false, error }. Sessions do not
// share a workbook, an undo history or a clipboard.
//
// exited resolves when the Go program stops, which is not usual: with
// undefined for a stop with no error, with the Error for a crash. It does
// not reject. All sessions of the engine are then unusable.
//
// The promise of loadEngine rejects with an Error whose message says what
// did not load. Each call makes a new instance of the module with its own
// memory, so a page usually calls loadEngine one time and makes one session
// for each workbook.
export function loadEngine(options = {}) {
  return new Promise((resolve, reject) => {
    const timeoutMs = options.timeoutMs > 0 ? options.timeoutMs : DEFAULT_TIMEOUT_MS;
    let settled = false;
    let cleanUp = () => {}; // removes what the start put on the global object

    // settle ends the load one time.
    const settle = (err, engine) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      cleanUp();
      if (err) reject(err);
      else resolve(engine);
    };

    // The time is for the complete load: the two files and the start.
    const timer = setTimeout(() => settle(new Error('The module did not become ready in time.')), timeoutMs);

    prepare(options).then((parts) => {
      // After the time ran out, the program does not start.
      if (!settled) start(parts, settle, (fn) => { cleanUp = fn; });
    }, settle);
  });
}

// prepare gets the Go class and an instance of the module that did not
// start yet.
async function prepare(options) {
  if (typeof WebAssembly !== 'object' || typeof WebAssembly.instantiate !== 'function') {
    throw new Error('This environment does not support WebAssembly.');
  }
  const wasmUrl = options.wasmUrl || new URL('../werkbook.wasm', import.meta.url);
  const wasmExecUrl = options.wasmExecUrl || new URL('../wasm_exec.js', import.meta.url);
  const [runtime, module] = await Promise.all([loadRuntime(wasmExecUrl), compile(options.wasm, wasmUrl)]);
  const go = new runtime.Go();
  try {
    return { runtime, go, instance: await WebAssembly.instantiate(module, go.importObject) };
  } catch (err) {
    // The usual cause: wasm_exec.js is of a different Go version.
    throw new Error(`The WebAssembly module did not start: ${messageOf(err)}`);
  }
}

// start runs the Go program and gives its engine to settle. onGlobals gets
// the function that removes what start put on the global object.
function start({ runtime, go, instance }, settle, onGlobals) {
  const readyName = `__werkbookReady${++readyCount}_${Math.random().toString(36).slice(2)}`;
  let ready = false;
  let resolveExited;
  const exited = new Promise((r) => {
    resolveExited = r;
  });

  globalThis[readyName] = (raw) => {
    if (ready) return;
    if (!raw || typeof raw.call !== 'function' || !raw.functions) {
      settle(new Error('The module did not give an engine.'));
      return;
    }
    ready = true;
    const names = Object.freeze(Array.from(raw.functions));
    settle(null, Object.freeze({
      version: String(raw.version || ''),
      functions: names,
      createSession: () => makeSession(raw, names),
      exited,
    }));
  };
  go.env[READY_ENV] = readyName;
  const removeStandIns = installStandIns(runtime.standIns);
  onGlobals(() => {
    delete globalThis[readyName];
    removeStandIns();
  });

  // The Go program runs to its first wait in this call: the runtime reads
  // the globals, and main calls the ready function. The promise of run
  // resolves only when the program stops.
  go.run(instance).then(
    () => {
      if (ready) resolveExited(undefined);
      else settle(new Error('The module stopped before it was ready.'));
    },
    (err) => {
      const error = err instanceof Error ? err : new Error(messageOf(err));
      if (ready) resolveExited(error);
      else settle(new Error(`The module stopped before it was ready: ${error.message}`));
    },
  );
}
