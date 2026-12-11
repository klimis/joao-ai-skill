process.argv[2] = process.argv.includes('--before') ? 'before' : process.argv.includes('--final') ? 'final' : 'build';
await import('./tests/redo_20261210/build_redo.mjs');
