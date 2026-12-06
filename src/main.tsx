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
  registerSW({immediate: true});
}

createRoot(document.getElementById('root')!).render(<App />);
