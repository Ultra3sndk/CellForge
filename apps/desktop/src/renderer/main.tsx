/**
 * Renderer entry point.
 *
 * Mounts the application shell. Everything the shell needs from the operating
 * system arrives through the preload bridge declared in `src/shared/ipc.ts`.
 */

import { createRoot } from 'react-dom/client';
import '@cellforge/grid-ui/styles.css';

import { App } from './App.js';

const container = document.getElementById('root');
if (container === null) throw new Error('The renderer root element is missing');

createRoot(container).render(<App />);
