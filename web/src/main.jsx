import { createRoot } from 'react-dom/client';
import App from './App.jsx';
import { startTheme } from './themes/index.js';
import './ui/base.css';
import './ui/app.css';

startTheme().then(() => createRoot(document.getElementById('root')).render(<App />));
