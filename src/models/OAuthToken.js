import { DataTypes } from 'sequelize';
import sequelize from '../config/database.js';
import User from './User.js';

const OAuthToken = sequelize.define('OAuthToken', {
  id: {
    type: DataTypes.UUID,
    defaultValue: DataTypes.UUIDV4,
    primaryKey: true,
  },
  userId: {
    type: DataTypes.UUID,
    allowNull: false,
    references: {
      model: User,
      key: 'id',
    },
    onDelete: 'CASCADE',
  },
  provider: {
    type: DataTypes.STRING,
    allowNull: false,
    defaultValue: 'google',
    validate: {
      isIn: [['google', 'outlook', 'teams', 'microsoft', 'apple']], // Extensible for future providers
    },
  },
  accessToken: {
    type: DataTypes.TEXT,
    allowNull: false,
  },
  refreshToken: {
    type: DataTypes.TEXT,
    allowNull: true, // Some providers might not provide refresh tokens
  },
  expiresAt: {
    type: DataTypes.DATE,
    allowNull: true,
  },
  tokenType: {
    type: DataTypes.STRING,
    defaultValue: 'Bearer',
  },
  scope: {
    type: DataTypes.TEXT,
    allowNull: true,
  },
}, {
  tableName: 'oauth_tokens',
  timestamps: true,
  underscored: true,
  indexes: [
    {
      unique: true,
      fields: ['user_id', 'provider'], // One token per user per provider
    },
  ],
});

// Associations will be defined in models/index.js to avoid circular dependencies

export default OAuthToken;

