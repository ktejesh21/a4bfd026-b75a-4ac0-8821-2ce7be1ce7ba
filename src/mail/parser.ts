import path from 'path';
import axios from 'axios';
import { promises as fs, writeFileSync } from 'fs';
// Modules
import config from '../config';
import DeltaLink from '../database/models/DeltaLink';
import compareCadence from '../services/cadenceService';
import compareTensilica from '../services/tensilicaService';
import { acquireToken, replyToEmail, sendErrorEmail } from '.';

const saveAttachments = async (userId: string, token: string, messageId: string) => {
  if (!userId) throw new Error('Cannot save attachments: User ID is missing');
  if (!token) throw new Error('Cannot save attachments: Access token is missing');
  if (!messageId) throw new Error('Cannot save attachments: Message ID is missing');

  const response = await axios.get(
    `https://graph.microsoft.com/v1.0/users/${userId}/messages/${messageId}/attachments`,
    {
      headers: {
        Authorization: `Bearer ${token}`,
      },
    },
  );
  if (!response?.data?.value) throw new Error('Attachments not found');

  const excelAttachments = response.data.value
    .filter((attachment: any) =>
      [
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.ms-excel',
      ].includes(attachment.contentType),
    )
    .filter((attachment: any) => {
      // Normalize attachment names: replace underscores with spaces
      const normalizedName = attachment.name.replace(/_/g, ' ');
      return ['Old Tensilica.xlsx', 'New Tensilica.xlsx', 'Old Cadence.xlsx', 'New Cadence.xlsx'].includes(
        normalizedName,
      );
    })
    .map((attachment: any) => {
      // Normalize the attachment name for consistent file naming
      return {
        ...attachment,
        name: attachment.name.replace(/_/g, ' '),
      };
    });
  if (excelAttachments.length < 2) throw new Error('Attachments not found');

  // Check if attachments include both old and new file
  let isCadence = false;
  let isTensilica = false;
  const attachmentNames = excelAttachments.map((attachment: any) => attachment.name);

  if (
    attachmentNames.includes('Old Tensilica.xlsx') &&
    attachmentNames.includes('New Tensilica.xlsx')
  ) {
    isTensilica = true;
  }

  if (
    attachmentNames.includes('Old Cadence.xlsx') &&
    attachmentNames.includes('New Cadence.xlsx')
  ) {
    isCadence = true;
  }

  if (!isTensilica && !isCadence) {
    throw new Error('Attachments not found');
  }

  // Save attachments
  const paths: string[] = [];
  for (const attachment of excelAttachments) {
    const filePath = path.resolve(__dirname, `../../data/${attachment.name}`);
    writeFileSync(filePath, Buffer.from(attachment.contentBytes, 'base64') as any);
    paths.push(filePath);
  }

  return { isCadence, isTensilica, paths };
};

const replyWithChangeSummary = async (userId, token, message, outputFilePath) => {
  //Send change summary back as attachment
  const bccRecipients = config.mail.technicalContacts.map((address) => {
    return { emailAddress: { address } };
  });

  const attachments: {
    '@odata.type': string;
    name: any;
    contentBytes: any;
  }[] = [];

  for (const file of outputFilePath) {
    const fileContents = await fs.readFile(file, { encoding: 'base64' });
    const fileName = path.basename(file);

    attachments.push({
      '@odata.type': 'microsoft.graph.fileAttachment',
      name: fileName,
      contentBytes: fileContents,
    });
  }

  const replyMessage = {
    bccRecipients,
    attachments,
  };
  const comment = 'PFA the change summary for the specified price books\n';

  await replyToEmail(userId, token, message.id, replyMessage, comment);
  console.info('REPLIED TO EMAIL WITH CHANGE SUMMARY');

  for (const file of outputFilePath) {
    await fs.unlink(file);
  }
};

export interface Message {
  id: string;
  subject: string;
  sender: { emailAddress: { address: string } };
  receivedDateTime: string;
  hasAttachments: boolean;
}

/**
 * @todo: Reply with error message if required attachments are missing
 */
const parseEmail = async (userId: string, token: string, message: Message) => {
  try {
    // Only parse emails with 'Price Book' in the subject
    if (!message.subject || !message.subject.toLowerCase().includes('price book')) return;

    // Only parse emails sent by an authorized sender
    const sender = message.sender?.emailAddress?.address;
    if (!sender || !config.mail.authorizedSenders.includes(sender)) return;

    console.info(`PARSING EMAIL WITH ID: ${message.id}`);
    if (!message.hasAttachments) throw new Error('The email does not contain any attachments');

    const { isCadence, isTensilica, paths } = await saveAttachments(userId, token, message.id);

    const outputFilePaths: string[] = [];
    if (isCadence) {
      const outputFilePath = await compareCadence();
      outputFilePaths.push(outputFilePath);
    }

    if (isTensilica) {
      const outputFilePath = await compareTensilica();
      outputFilePaths.push(outputFilePath);
    }

    await replyWithChangeSummary(userId, token, message, outputFilePaths);

    for (const filePath of paths) {
      await fs.unlink(filePath);
    }
  } catch (error: any) {
    const errorMessage =
      `The following email could not be parsed:\nID: ${message.id}\nSUBJECT: ${message.subject}\n\n` +
      error.toString();
    console.error(errorMessage);
    await sendErrorEmail(errorMessage);
  }
};

const runEmailParser = async () => {
  try {
    console.info('CHECKING FOR NEW EMAILS');

    // Acquire Token
    const userId = config.mail.userId;
    const password = config.mail.password;
    const token = await acquireToken(userId, password);
    if (userId === null) throw new Error('Could not obtain inbox delta: User ID missing');
    if (token === null) throw new Error('Could not obtain inbox delta: Access token missing');

    const defaultUrl = `https://graph.microsoft.com/v1.0/users/${userId}/mailfolders/inbox/messages/delta?changeType=created`;
    const document = await DeltaLink.find().sort('-lastUpdatedOn').limit(1).lean();
    const previousDeltaLink = document?.[0]?.deltaLink;
    const url = previousDeltaLink || defaultUrl;

    const options = {
      method: 'GET',
      url: url,
      headers: {
        Authorization: `Bearer ${token}`,
        Prefer: `outlook.body-content-type='text'`,
      },
    };

    let deltaLink;
    let nextLink;

    while (!deltaLink) {
      const response = await axios.request(options);
      nextLink = response.data['@odata.nextLink'];
      deltaLink = response.data['@odata.deltaLink'];
      const value = response.data.value;

      console.info(`FOUND ${value.length} NEW EMAILS`);
      for (let i = 0; i < value.length; i++) {
        await parseEmail(userId, token, value[i]);
      }
      options.url = nextLink as string;
    }

    if (deltaLink !== previousDeltaLink) {
      const result = await new DeltaLink({
        deltaLink,
      }).save();
      console.info(`DELTA TOKEN UPDATED: \n${result}`);
    }
    console.info('COMPLETED CHECKING FOR NEW EMAILS');
  } catch (error: any) {
    const errorMessage = `Error thrown while checking for new emails:\n${error.toString()}`;
    console.error(errorMessage);
    await sendErrorEmail(errorMessage);
  }
};

export { runEmailParser as default, parseEmail };
