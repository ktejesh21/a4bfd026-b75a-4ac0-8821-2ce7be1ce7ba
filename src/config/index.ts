import path from 'path';
import * as dotenv from 'dotenv';

dotenv.config({ path: path.resolve(__dirname, '../../.env') });

// Global Configuration
const global = {
  env: process.env.NODE_ENV,
  mongo: {
    uri: process.env.MONGO_URI,
  },
  mail: {
    clientId: process.env.MAIL_CLIENT_ID as string,
    authority: process.env.MAIL_AUTHORITY as string,
    clientSecret: process.env.MAIL_CLIENT_SECRET as string,
    userId: process.env.MAIL_USER_ID as string,
    password: process.env.MAIL_PASSWORD as string,
    authorizedSenders: ['vijay.kuppasgoudar@intel.com','upasona.paul@intel.com', 'k.tejesh@intel.com', 'v.umesh.kumar.raju@intel.com'],
    technicalContacts: ['k.tejesh@intel.com'],
  },
};

// Development-Specific Configuration
const development = {};

// Production-Specific Configuration
const production = {};

// Load environment dependent configuration
const config = {
  ...global,
  ...(global.env === 'production' ? production : development),
};

export default config;
