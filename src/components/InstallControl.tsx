import { Download, Share } from "lucide-react";
import { useEffect, useState } from "react";

interface BeforeInstallPromptEvent extends Event {
  prompt(): Promise<void>;
  readonly userChoice: Promise<{ outcome: "accepted" | "dismissed" }>;
}

function isStandalone() {
  return (
    (typeof window.matchMedia === "function" &&
      window.matchMedia("(display-mode: standalone)").matches) ||
    ("standalone" in navigator && Boolean(navigator.standalone))
  );
}

function isIosSafari() {
  return (
    /iphone|ipad|ipod/i.test(navigator.userAgent) &&
    /safari/i.test(navigator.userAgent) &&
    !/crios|fxios|edgios/i.test(navigator.userAgent)
  );
}

export default function InstallControl() {
  const [installPrompt, setInstallPrompt] =
    useState<BeforeInstallPromptEvent | null>(null);
  const [showHelp, setShowHelp] = useState(false);
  const [installed, setInstalled] = useState(isStandalone);

  useEffect(() => {
    const capturePrompt = (event: Event) => {
      event.preventDefault();
      setInstallPrompt(event as BeforeInstallPromptEvent);
    };
    const markInstalled = () => {
      setInstalled(true);
      setInstallPrompt(null);
      setShowHelp(false);
    };
    window.addEventListener("beforeinstallprompt", capturePrompt);
    window.addEventListener("appinstalled", markInstalled);
    return () => {
      window.removeEventListener("beforeinstallprompt", capturePrompt);
      window.removeEventListener("appinstalled", markInstalled);
    };
  }, []);

  if (installed) return null;

  const handleClick = async () => {
    if (!installPrompt) {
      setShowHelp((visible) => !visible);
      return;
    }
    await installPrompt.prompt();
    const choice = await installPrompt.userChoice;
    if (choice.outcome === "accepted") setInstalled(true);
    setInstallPrompt(null);
  };

  return (
    <div className="install-control">
      <button
        className="quiet-button install-button"
        type="button"
        onClick={() => void handleClick()}
        aria-label="Install Outpost"
        aria-expanded={showHelp}
      >
        <Download size={17} aria-hidden="true" />
        <span>Install</span>
      </button>
      {showHelp && (
        <aside className="install-popover" role="status">
          <div className="popover-heading">
            <div className="icon-tile">
              <Download size={18} aria-hidden="true" />
            </div>
            <div>
              <strong>Add Outpost to your home screen</strong>
              <p>Open your camp plan quickly, even at camp.</p>
            </div>
          </div>
          {installPrompt ? (
            <button
              type="button"
              className="primary-button compact-button"
              onClick={() => void handleClick()}
            >
              Install app
            </button>
          ) : isIosSafari() ? (
            <p className="install-instructions">
              <Share size={15} aria-hidden="true" /> Tap <b>Share</b>, then
              choose <b>Add to Home Screen</b>.
            </p>
          ) : (
            <p className="install-instructions">
              Use your browser menu and choose <b>Install app</b> or{" "}
              <b>Add to Home Screen</b>.
            </p>
          )}
          <button
            type="button"
            className="popover-dismiss"
            onClick={() => setShowHelp(false)}
          >
            Close
          </button>
        </aside>
      )}
    </div>
  );
}
