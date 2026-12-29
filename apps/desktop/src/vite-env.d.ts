/// <reference types="vite/client" />
import type { IntactDesktopApi } from '../electron/preload.js';

declare global {
  interface Window {
    intactApi: IntactDesktopApi;
  }
}
