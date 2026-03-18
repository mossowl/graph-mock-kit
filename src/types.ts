export type GraphUser = {
  id: string;
  displayName: string;
  givenName?: string;
  surname?: string;
  mail: string;
  userPrincipalName: string;
  jobTitle?: string;
};

export type GraphMessage = {
  id: string;
  subject: string;
  bodyPreview: string;
  from: {
    emailAddress: {
      name: string;
      address: string;
    };
  };
  receivedDateTime: string;
  isRead: boolean;
};

export type MockGraphStore = {
  users: GraphUser[];
  messages: GraphMessage[];
};

export type MockGraphClientOptions = {
  users?: GraphUser[];
  messages?: GraphMessage[];
  meId?: string;
};
