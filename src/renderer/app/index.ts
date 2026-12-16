/** Entry point of the main window. */
import { UI } from './ui';

function start() {
  const ui = new UI();
  (window as any).__nw = ui; // handy in the developer tools
  ui.init();
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
else start();
