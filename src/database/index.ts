import path from 'path';
import mongoose from 'mongoose';
import config from '../config';

const connectDB = async () => {
  try {
    mongoose.set('strictQuery', false);
    const connection = await mongoose.connect(config.mongo.uri as string, {
      tls: true,
      tlsCAFile: path.resolve(__dirname, '../../certificate-chain.crt'),
      checkServerIdentity: () => undefined,
    });
    console.info(`Connected to MongoDB - ${connection.connection.host}`);
  } catch (e: unknown) {
    console.error(e);
  }
};

export default connectDB;
