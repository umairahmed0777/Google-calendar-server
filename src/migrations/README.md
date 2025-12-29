# Database Migrations

This directory contains Sequelize migration files for managing database schema changes.

## Migration Files

- `001-create-users-table.js` - Creates the `users` table
- `002-create-oauth-tokens-table.js` - Creates the `oauth_tokens` table

## Running Migrations

Migrations are automatically run when the server starts. You can also run them manually:

```bash
# Run all pending migrations
npm run migrate

# Rollback the last migration
npm run migrate:rollback
```

## Creating New Migrations

To create a new migration file manually, follow this naming convention:
- `XXX-description.js` where XXX is a sequential number

Example migration structure:

```javascript
export default {
  async up(queryInterface, Sequelize) {
    // Migration code here
  },

  async down(queryInterface, Sequelize) {
    // Rollback code here
  },
};
```

## Migration Tracking

Migrations are tracked in the `SequelizeMeta` table, which stores the names of executed migrations. This ensures each migration runs only once.

