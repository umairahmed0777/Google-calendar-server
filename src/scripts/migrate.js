#!/usr/bin/env node

import { runMigrations, rollbackMigration } from '../utils/runMigrations.js';

const command = process.argv[2];

async function main() {
  try {
    if (command === 'rollback') {
      await rollbackMigration();
    } else if (command === 'up' || !command) {
      await runMigrations();
    } else {
      console.error('Unknown command. Use "up" (default) or "rollback"');
      process.exit(1);
    }
    process.exit(0);
  } catch (error) {
    console.error('Migration failed:', error);
    process.exit(1);
  }
}

main();

