import { AlertCircle, LoaderCircle, LockKeyhole } from "lucide-react";
import type { ReactNode } from "react";

export function AccessScreen({ children }: { children: ReactNode }) {
  return (
    <main className="access-screen">
      <section className="access-card">
        <img src="/icons/outpost.svg" alt="" />
        <p className="eyebrow">Scout outing planner</p>
        {children}
      </section>
    </main>
  );
}

export function LoadingScreen() {
  return (
    <AccessScreen>
      <LoaderCircle className="loading-icon" size={24} />
      <h1>Loading your unit</h1>
      <p>Your private planning workspace is opening.</p>
    </AccessScreen>
  );
}

export function GoogleSignInScreen({
  onSignIn,
  error,
}: {
  onSignIn: () => void;
  error: string;
}) {
  return (
    <AccessScreen>
      <h1>Welcome to Outpost</h1>
      <p>
        Sign in with Google to open a unit workspace. Access is granted by a
        unit leader.
      </p>
      {error && (
        <div className="access-error">
          <AlertCircle size={16} />
          <span>{error}</span>
        </div>
      )}
      <button
        className="primary-button google-signin"
        type="button"
        onClick={onSignIn}
      >
        <span className="google-g">G</span>Continue with Google
      </button>
      <p className="access-footnote">
        <LockKeyhole size={13} /> Unit membership is checked on the server for
        every request.
      </p>
    </AccessScreen>
  );
}

export function NoUnitAccessScreen({
  email,
  error,
  onSignOut,
}: {
  email: string;
  error: string;
  onSignOut: () => void;
}) {
  return (
    <AccessScreen>
      <h1>No unit access yet</h1>
      <p>
        {email
          ? `${email} is signed in, but is not yet a member of a unit workspace.`
          : "This account is not yet a member of a unit workspace."}
      </p>
      <p>
        A project owner must add this Google account to an existing unit before
        its roster or outing plans are available.
      </p>
      {error && (
        <div className="access-error">
          <AlertCircle size={16} />
          <span>{error}</span>
        </div>
      )}
      <button className="quiet-button" type="button" onClick={onSignOut}>
        Sign out
      </button>
    </AccessScreen>
  );
}

export function WorkspaceErrorScreen({
  error,
  onSignOut,
}: {
  error: string;
  onSignOut: () => void;
}) {
  return (
    <AccessScreen>
      <h1>Couldn’t load the unit workspace</h1>
      <p>
        No local roster was opened. Check the connection and workspace
        permissions, then try again.
      </p>
      {error && (
        <div className="access-error">
          <AlertCircle size={16} />
          <span>{error}</span>
        </div>
      )}
      <div className="dialog-actions">
        <button className="quiet-button" type="button" onClick={onSignOut}>
          Sign out
        </button>
        <button
          className="primary-button"
          type="button"
          onClick={() => window.location.reload()}
        >
          Try again
        </button>
      </div>
    </AccessScreen>
  );
}
