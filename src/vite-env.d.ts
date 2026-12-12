/// <reference types="vite/client" />

import type { BrokerPdfBridge } from "../electron/types";

declare global {
  interface Window {
    brokerPdf?: BrokerPdfBridge;
  }
}
