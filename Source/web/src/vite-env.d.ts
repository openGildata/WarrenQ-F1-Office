/// <reference types="vite/client" />

interface Window {
  __officeHost?: {
    isReady: () => boolean;
    isDirty: () => boolean;
  };
  DocsAPI?: { DocEditor: {
    version(): string;
    new (containerId: string, options: object): import("../../vendor/WarrenQ.Office.Web/internal/editor/types").DocEditor;
  } };
}

declare module "exceljs/dist/exceljs.min" {
  export const Workbook: typeof import("exceljs").Workbook;
  const browser: { Workbook: typeof import("exceljs").Workbook };
  export default browser;
}
