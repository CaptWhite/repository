// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import React, {
  useContext,
  createContext,
  useState,
  MouseEventHandler,
  useEffect,
  useRef
} from 'react';
import { AuthCodeMSALBrowserAuthenticationProvider } from '@microsoft/microsoft-graph-client/authProviders/authCodeMsalBrowser';
import { InteractionType, PublicClientApplication } from '@azure/msal-browser';
import { useMsal } from '@azure/msal-react';

import { getUser } from './GraphService';
import config from './Config';

// <AppContextSnippet>
export interface AppUser {
  displayName?: string,
  email?: string,
  avatar?: string,
  timeZone?: string,
  timeFormat?: string
};

export interface AppError {
  message: string,
  debug?: string
};

type AppContext = {
  user?: AppUser;
  error?: AppError;
  signIn?: MouseEventHandler<HTMLElement>;
  signOut?: MouseEventHandler<HTMLElement>;
  displayError?: Function;
  clearError?: Function;
  authProvider?: AuthCodeMSALBrowserAuthenticationProvider;
}

const appContext = createContext<AppContext>({
  user: undefined,
  error: undefined,
  signIn: undefined,
  signOut: undefined,
  displayError: undefined,
  clearError: undefined,
  authProvider: undefined
});

export function useAppContext(): AppContext {
  return useContext(appContext);
}

interface ProvideAppContextProps {
  children: React.ReactNode;
}

export default function ProvideAppContext({ children }: ProvideAppContextProps) {
  const auth = useProvideAppContext();
  return (
    <appContext.Provider value={auth}>
      {children}
    </appContext.Provider>
  );
}
// </AppContextSnippet>

function useProvideAppContext() {
  const msal = useMsal();
  const [user, setUser] = useState<AppUser | undefined>(undefined);
  const [error, setError] = useState<AppError | undefined>(undefined);
  const checkedAccountRef = useRef<string>();

  const displayError = (message: string, debug?: string) => {
    setError({ message, debug });
  }

  const clearError = () => {
    setError(undefined);
  }

  // <AuthProviderSnippet>
  // Used by the Graph SDK to authenticate API calls
  const authProvider = new AuthCodeMSALBrowserAuthenticationProvider(
    msal.instance as PublicClientApplication,
    {
      account: msal.instance.getActiveAccount()!,
      scopes: config.scopes,
      interactionType: InteractionType.Popup
    }
  );

  const userAuthProvider = new AuthCodeMSALBrowserAuthenticationProvider(
    msal.instance as PublicClientApplication,
    {
      account: msal.instance.getActiveAccount()!,
      scopes: config.userScopes,
      interactionType: InteractionType.Popup
    }
  );
  // </AuthProviderSnippet>

  // <UseEffectSnippet>
  useEffect(() => {
    const checkUser = async () => {
      if (!user) {
        try {
          // Check if user is already signed in
          const account = msal.instance.getActiveAccount();
          if (account && checkedAccountRef.current !== account.homeAccountId) {
            checkedAccountRef.current = account.homeAccountId;
            // Get the user from Microsoft Graph
            const signedInUser = await getUser(userAuthProvider);

            setUser({
              displayName: signedInUser.displayName || '',
              email: signedInUser.mail || signedInUser.userPrincipalName || '',
              timeFormat: signedInUser.mailboxSettings?.timeFormat || 'h:mm a',
              timeZone: signedInUser.mailboxSettings?.timeZone || 'UTC'
            });
          }
        } catch (err: any) {
          displayError(err.message);
        }
      }
    };
    checkUser();
  }, [user, msal.instance]);
  // </UseEffectSnippet>

  // <SignInSnippet>
  const signIn = async () => {
    try {
      const loginResult = await msal.instance.loginPopup({
        scopes: config.scopes,
        prompt: 'consent'
      });

      if (loginResult.account) {
        msal.instance.setActiveAccount(loginResult.account);
      }

      // Use the account returned by the interactive login to acquire the user.
      const loginAuthProvider = new AuthCodeMSALBrowserAuthenticationProvider(
        msal.instance as PublicClientApplication,
        {
          account: loginResult.account!,
          scopes: config.userScopes,
          interactionType: InteractionType.Popup
        }
      );
      const signedInUser = await getUser(loginAuthProvider);

      setUser({
        displayName: signedInUser.displayName || '',
        email: signedInUser.mail || signedInUser.userPrincipalName || '',
        timeFormat: signedInUser.mailboxSettings?.timeFormat || '',
        timeZone: signedInUser.mailboxSettings?.timeZone || 'UTC'
      });
      checkedAccountRef.current = loginResult.account?.homeAccountId;
    } catch (err: any) {
      displayError(err?.message || 'No se pudo completar el inicio de sesión.');
    }
  };
  // </SignInSnippet>

  // <SignOutSnippet>
  const signOut = async () => {
    await msal.instance.logoutPopup();
    setUser(undefined);
    checkedAccountRef.current = undefined;
  };
  // </SignOutSnippet>

  return {
    user,
    error,
    signIn,
    signOut,
    displayError,
    clearError,
    authProvider
  };
}
