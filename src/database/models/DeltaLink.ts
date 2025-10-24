import { Schema, model } from 'mongoose';

export interface DeltaLinkInterface {
  deltaLink: string;
  lastUpdatedOn: Date;
}

const DeltaLinkSchema = new Schema<DeltaLinkInterface>({
  deltaLink: { type: String, required: true },
  lastUpdatedOn: {
    type: Date,
    default: () => new Date(),
    required: true,
  },
});

const DeltaLink = model<DeltaLinkInterface>('DeltaLink', DeltaLinkSchema, 'deltaLinks');

export default DeltaLink;
