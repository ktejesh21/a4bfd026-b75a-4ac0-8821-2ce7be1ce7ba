import axios from 'axios';
import config from '../config';
import * as msal from '@azure/msal-node';

const acquireToken = async (username: string, password: string): Promise<string | null> => {
  const confidentialClientApplication = new msal.ConfidentialClientApplication({
    auth: {
      clientId: config.mail.clientId,
      authority: config.mail.authority,
      clientSecret: config.mail.clientSecret,
    },
  });

  const response = await confidentialClientApplication.acquireTokenByUsernamePassword({
    scopes: ['user.read', 'mail.read', 'mail.readwrite', 'mail.send', 'mail.read.shared', 'mail.readwrite.shared'],
    username,
    password,
  });

  if (response && response.accessToken) {
    return response.accessToken;
  } else {
    throw 'Token acquisition failed. Response from authority did not contain token';
  }
};

const sendMail = async (userId: string, token: string | null, message: object) => {
  if (token === null) throw 'Email was NOT sent: Access token missing';
  const options = {
    method: 'POST',
    url: `https://graph.microsoft.com/v1.0/users/${userId}/sendMail`,
    headers: {
      Authorization: `Bearer ${token}`,
      'content-type': 'application/json',
    },
    data: { message },
  };

  await axios.request(options);
};

const replyToEmail = async (
  userId: string,
  token: string | null,
  originalMessageId: string,
  message: object,
  comment: string,
) => {
  if (token === null) throw new Error('Could not replay: Access token missing');
  if (!originalMessageId) throw new Error('Could not replay: Original Message ID is missing');

  const options = {
    method: 'POST',
    url: `https://graph.microsoft.com/v1.0/users/${userId}/messages/${originalMessageId}/reply`,
    headers: {
      Authorization: `Bearer ${token}`,
      'content-type': 'application/json',
    },
    data: { message, comment },
  };

  await axios.request(options);
};

const sendErrorEmail = async (errorMessage: any) => {
  try {
    // Acquire Token
    const userId = config.mail.userId;
    const password = config.mail.password;
    const token = await acquireToken(userId, password);

    // Prepare email
    const currentDateTime = new Date().toLocaleString('en', { timeZone: 'Asia/Kolkata' });
    const content = `The Price Book Automation application encountered the following error at ${currentDateTime} IST:\n\n${errorMessage.toString()}`;
    const toRecipients = config.mail.technicalContacts.map((address) => {
      return { emailAddress: { address } };
    });

    const message = {
      subject: 'ERROR: Price Book Automation',
      body: {
        contentType: 'Text',
        content,
      },
      toRecipients,
    };
    // Send email
    await sendMail(userId, token, message);
  } catch (error) {
    console.error(error);
  }
};

export { acquireToken, sendMail, replyToEmail, sendErrorEmail };
