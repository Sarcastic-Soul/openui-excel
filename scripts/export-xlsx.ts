/** npm run xlsx -- <program>: render a demo program with the fake workbook and save out/<program>.xlsx. */
import { mkdirSync } from "node:fs";
import { demo, mount } from "../test/helpers";
import { toXlsx } from "../src/xlsx/export";

const name = process.argv[2] ?? "planner";
const t = await mount(demo(name));
mkdirSync("out", { recursive: true });
await toXlsx(t.workbook.toModel()).xlsx.writeFile(`out/${name}.xlsx`);
console.log(`out/${name}.xlsx`);
t.renderer.dispose();
process.exit(0);
