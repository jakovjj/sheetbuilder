#!/usr/bin/env node
import { main } from '../src/cli.js';

main().then((code) => { process.exitCode = code; }, (e) => {
    process.stderr.write(`sheetbuilder: ${e?.message || e}\n`);
    process.exitCode = 1;
});
