import { createRoot } from 'react-dom/client';
import { registerSW } from 'virtual:pwa-register';
import App from './App.tsx';
import './index.css';

if (typeof window !== 'undefined') {
  registerSW({
    immediate: true,
    onRegisterError() {
      // Ignore SW registration rejection in restricted preview iframes
    },
  });
}

createRoot(document.getElementById('root')!).render(<App />);
