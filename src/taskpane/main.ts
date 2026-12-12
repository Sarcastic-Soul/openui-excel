/** The add-in's task pane inside Excel: the same panel as the preview, writing to the real workbook. */
import "../app/styles.css";
import { createDemoTools } from "../../demo/tools";
import { mountPanel } from "../app/panel";
import { programs } from "../app/programs";
import { OfficeWorkbook } from "../office/office-workbook";

Office.onReady(async (info) => {
  const pane = document.getElementById("pane")!;
  if (info.host !== Office.HostType.Excel) {
    pane.textContent = "Open this add-in in Excel.";
    return;
  }
  if (!Office.context.requirements.isSetSupported("ExcelApi", "1.8")) {
    pane.textContent = "This add-in needs Excel JavaScript API 1.8 or newer (Excel on the web, Microsoft 365, Excel 2019+).";
    return;
  }
  const workbook = new OfficeWorkbook();
  await workbook.start();
  mountPanel(pane, { port: workbook, programs, toolProvider: createDemoTools() });
});
