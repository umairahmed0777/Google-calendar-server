import sequelize from '../config/database.js';
import User from './User.js';
import OAuthToken from './OAuthToken.js';

// Initialize all models
const models = {
  User,
  OAuthToken,
  sequelize,
};

// Define associations (after models are imported)
OAuthToken.belongsTo(User, { foreignKey: 'userId', as: 'user' });
User.hasMany(OAuthToken, { foreignKey: 'userId', as: 'tokens' });

// Initialize database connection (migrations should be run separately)
export const initializeDatabase = async () => {
  try {
    await sequelize.authenticate();
    console.log('✅ Database connection established successfully.');
  } catch (error) {
    console.error('❌ Unable to connect to the database:', error);
    throw error;
  }
};

// Legacy sync function (use migrations instead)
export const syncDatabase = async (force = false) => {
  try {
    await sequelize.authenticate();
    console.log('✅ Database connection established successfully.');

    // Sync models (create tables) - only use in development
    if (process.env.NODE_ENV === 'development' && force) {
      console.warn('⚠️  Using sync with force=true. This will drop all tables!');
      await sequelize.sync({ force });
      console.log('✅ Database models synchronized.');
    } else {
      console.log('ℹ️  Using migrations for database schema. Run migrations separately.');
    }
  } catch (error) {
    console.error('❌ Unable to connect to the database:', error);
    throw error;
  }
};

export default models;

