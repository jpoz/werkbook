# web smoke test

`smoke.mjs` loads the built `werkbook.wasm` in Node with the loader of the
editor (`../static/js/engine.js`) and checks the JavaScript API contract of
`../README.md`: the engine and its sessions, argument decoding, result shapes
and errors.
Run it with `make web-smoke` (it builds first), or
`node web/smoke/smoke.mjs web/static` after `make web`.
It prints one line for each check and exits with code 1 on the first failure.
