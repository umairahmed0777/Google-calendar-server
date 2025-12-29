export default {
  async up(queryInterface, Sequelize) {
    await queryInterface.createTable('oauth_tokens', {
      id: {
        type: Sequelize.UUID,
        defaultValue: Sequelize.UUIDV4,
        primaryKey: true,
        allowNull: false,
      },
      user_id: {
        type: Sequelize.UUID,
        allowNull: false,
        references: {
          model: 'users',
          key: 'id',
        },
        onUpdate: 'CASCADE',
        onDelete: 'CASCADE',
      },
      provider: {
        type: Sequelize.STRING,
        allowNull: false,
        defaultValue: 'google',
      },
      access_token: {
        type: Sequelize.TEXT,
        allowNull: false,
      },
      refresh_token: {
        type: Sequelize.TEXT,
        allowNull: true,
      },
      expires_at: {
        type: Sequelize.DATE,
        allowNull: true,
      },
      token_type: {
        type: Sequelize.STRING,
        defaultValue: 'Bearer',
      },
      scope: {
        type: Sequelize.TEXT,
        allowNull: true,
      },
      created_at: {
        type: Sequelize.DATE,
        allowNull: false,
        defaultValue: Sequelize.literal('CURRENT_TIMESTAMP'),
      },
      updated_at: {
        type: Sequelize.DATE,
        allowNull: false,
        defaultValue: Sequelize.literal('CURRENT_TIMESTAMP'),
      },
    });

    // Create unique index for user_id + provider combination
    await queryInterface.addIndex('oauth_tokens', ['user_id', 'provider'], {
      unique: true,
      name: 'oauth_tokens_user_provider_unique',
    });

    // Create index for user_id for faster lookups
    await queryInterface.addIndex('oauth_tokens', ['user_id'], {
      name: 'oauth_tokens_user_id_idx',
    });

    // Create index for provider
    await queryInterface.addIndex('oauth_tokens', ['provider'], {
      name: 'oauth_tokens_provider_idx',
    });
  },

  async down(queryInterface, Sequelize) {
    await queryInterface.dropTable('oauth_tokens');
  },
};

