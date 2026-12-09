import '@fontsource/ibm-plex-sans-arabic/400.css';
import '@fontsource/ibm-plex-sans-arabic/500.css';
import '@fontsource/ibm-plex-sans-arabic/600.css';
import '@fontsource/ibm-plex-sans-arabic/700.css';
import {createRoot} from 'react-dom/client';
import {registerSW} from 'virtual:pwa-register';
import App from './App.tsx';
import './index.css';

const hasNativeBridge = Boolean(
  (window as unknown as {AndroidBridge?: unknown}).AndroidBridge ||
    (window as unknown as {webkit?: {messageHandlers?: {iosBridge?: unknown}}}).webkit
      ?.messageHandlers?.iosBridge
);

if ('serviceWorker' in navigator && !hasNativeBridge) {
  const hadController = Boolean(navigator.serviceWorker.controller);
  let reloaded = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => {
    if (hadController && !reloaded) {
      reloaded = true;
      window.location.reload();
    }
  });
  registerSW({immediate: true});
}

createRoot(document.getElementById('root')!).render(<App />);
