import { Sequelize, DataTypes } from 'sequelize';
import { readdir } from 'fs/promises';
import { join, dirname } from 'path';
import { fileURLToPath } from 'url';
import dotenv from 'dotenv';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

// Create Sequelize instance for migrations
const sequelize = new Sequelize(
  process.env.DB_NAME || 'calendar_db',
  process.env.DB_USER || 'postgres',
  process.env.DB_PASSWORD || '',
  {
    host: process.env.DB_HOST || 'localhost',
    port: process.env.DB_PORT || 5432,
    dialect: 'postgres',
    logging: process.env.NODE_ENV === 'development' ? console.log : false,
  }
);

// Migration tracking table
const MIGRATIONS_TABLE = 'SequelizeMeta';

/**
 * Run all pending migrations
 */
export async function runMigrations() {
  try {
    // Authenticate database connection
    await sequelize.authenticate();
    console.log('✅ Database connection established for migrations.');

    // Create migrations tracking table if it doesn't exist
    const queryInterface = sequelize.getQueryInterface();
    const [results] = await sequelize.query(`
      SELECT EXISTS (
        SELECT FROM information_schema.tables 
        WHERE table_schema = 'public' 
        AND table_name = '${MIGRATIONS_TABLE}'
      );
    `);

    if (!results[0].exists) {
      await queryInterface.createTable(MIGRATIONS_TABLE, {
        name: {
          type: DataTypes.STRING,
          allowNull: false,
          primaryKey: true,
        },
      });
      console.log('✅ Created migrations tracking table.');
    }

    // Get all migration files
    const migrationsDir = join(__dirname, '../migrations');
    const files = await readdir(migrationsDir);
    const migrationFiles = files
      .filter(file => file.endsWith('.js'))
      .sort();

    // Get already executed migrations
    const [executedMigrations] = await sequelize.query(
      `SELECT name FROM "${MIGRATIONS_TABLE}"`
    );
    const executedNames = executedMigrations.map(m => m.name);

    // Run pending migrations
    let executedCount = 0;
    for (const file of migrationFiles) {
      if (executedNames.includes(file)) {
        console.log(`⏭️  Migration ${file} already executed, skipping.`);
        continue;
      }

      console.log(`🔄 Running migration: ${file}`);
      
      const migrationPath = join(migrationsDir, file);
      const migrationUrl = `file://${migrationPath}`;
      const migration = await import(migrationUrl);
      const migrationModule = migration.default || migration;

      // Run migration up
      await migrationModule.up(queryInterface, Sequelize);

      // Record migration
      await sequelize.query(
        `INSERT INTO "${MIGRATIONS_TABLE}" (name) VALUES ($1)`,
        {
          bind: [file],
        }
      );

      executedCount++;
      console.log(`✅ Migration ${file} completed.`);
    }

    if (executedCount === 0) {
      console.log('✅ All migrations are up to date.');
    } else {
      console.log(`✅ Successfully ran ${executedCount} migration(s).`);
    }

    await sequelize.close();
  } catch (error) {
    console.error('❌ Migration error:', error);
    await sequelize.close();
    throw error;
  }
}

/**
 * Rollback last migration
 */
export async function rollbackMigration() {
  try {
    await sequelize.authenticate();
    const queryInterface = sequelize.getQueryInterface();

    // Get last executed migration
    const [executedMigrations] = await sequelize.query(
      `SELECT name FROM "${MIGRATIONS_TABLE}" ORDER BY name DESC LIMIT 1`
    );

    if (executedMigrations.length === 0) {
      console.log('ℹ️  No migrations to rollback.');
      return;
    }

    const lastMigration = executedMigrations[0].name;
    console.log(`🔄 Rolling back migration: ${lastMigration}`);

    // Import and run down migration
    const migrationsDir = join(__dirname, '../migrations');
    const migrationPath = join(migrationsDir, lastMigration);
    const migrationUrl = `file://${migrationPath}`;
    const migration = await import(migrationUrl);
    const migrationModule = migration.default || migration;

    await migrationModule.down(queryInterface, Sequelize);

    // Remove from tracking table
    await sequelize.query(
      `DELETE FROM "${MIGRATIONS_TABLE}" WHERE name = $1`,
      {
        bind: [lastMigration],
      }
    );

    console.log(`✅ Successfully rolled back ${lastMigration}.`);
    await sequelize.close();
  } catch (error) {
    console.error('❌ Rollback error:', error);
    await sequelize.close();
    throw error;
  }
}

