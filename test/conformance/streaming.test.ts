// "Streaming equals parsing" (language.md, section 4) at the sheet level: every conformance
// program, pushed in small chunks with a render after each, must leave the workbook exactly as
// one render of the whole text does, and every intermediate batch must be valid for the fake.
import { describe, expect, it } from "vitest";
import { chunk } from "../../src/app/session";
import { FakeWorkbook } from "../../src/fake/fake-workbook";
import { SheetRenderer } from "../../src/render/renderer";
import { dirs, library, read } from "./fixture-library";
import fs from "node:fs";
import path from "node:path";
import { FIXTURES } from "./fixture-library";

async function draw(parts: string[]) {
  const workbook = new FakeWorkbook();
  const renderer = new SheetRenderer({ port: workbook, library, toolProvider: {} });
  let text = "";
  for (const part of parts) {
    text += part;
    renderer.update(text, parts.length > 1);
    await renderer.settled();
  }
  renderer.update(text, false);
  await renderer.settled();
  await new Promise((r) => setTimeout(r, 0));
  await renderer.settled();
  renderer.dispose();
  return workbook.toModel();
}

describe("sheet streaming equals one render", () => {
  for (const area of dirs()) {
    for (const name of dirs(area)) {
      const folder = path.join(FIXTURES, area, name);
      const chunks = fs.existsSync(path.join(folder, "chunks.json"))
        ? (JSON.parse(read(area, name, "chunks.json")) as string[])
        : fs.existsSync(path.join(folder, "input.oui"))
          ? chunk(read(area, name, "input.oui"), 7)
          : null;
      if (!chunks) continue;
      it(`${area}/${name}`, async () => {
        const streamed = await draw(chunks);
        const batch = await draw([chunks.join("")]);
        expect(streamed).toEqual(batch);
      });
    }
  }
});
