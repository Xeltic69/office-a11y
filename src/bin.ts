#!/usr/bin/env node
import { main } from './cli.js';

main(process.argv.slice(2))
  .then((code) => {
    process.exitCode = code;
  })
  .catch((e: unknown) => {
    process.stderr.write(`office-a11y: ${e instanceof Error ? e.message : String(e)}\n`);
    process.exitCode = 2;
  });
