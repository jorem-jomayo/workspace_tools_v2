import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import vm from "node:vm";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const appSource = readFileSync(path.join(ROOT, "app.js"), "utf8");
const processSource = appSource.slice(0, appSource.indexOf("function referenceCodesFromColumnM"));
const template = readFileSync(path.join(ROOT, "demand_letter_template.csv"), "utf8");

function createVrpContext(bank, fetchCms, filename = "accounts.csv") {
  const calls = [];
  let previewRows = [];
  const elements = {
    "vrp-output": { replaceChildren() {} },
    "vrp-files": {
      files: [{
        name: filename,
        text: async () => `BANK,CH CODE,ACCOUNT NUMBER,REF CODE\n${bank},CH-1,123,REF-1\n`
      }]
    },
    "vrp-version": { value: "MC2" },
    "reference-codes": { value: "" }
  };
  const context = vm.createContext({
    document: { getElementById: (id) => elements[id] },
    fetch: async (filename) => {
      calls.push(filename);
      if (filename === "demand_letter_template.csv") {
        return { ok: true, status: 200, text: async () => template };
      }
      if (filename === "cmd_id.xlsx") return fetchCms();
      throw new Error(`Unexpected request: ${filename}`);
    }
  });
  vm.runInContext(processSource, context, { filename: "app.js" });
  context.renderDownloads = () => {};
  context.renderTable = (_target, title, _headers, rows) => {
    if (title === "Main Data Preview") previewRows = rows;
  };
  return { context, calls, getPreviewRows: () => previewRows };
}

test("PIF PROVIDENT processes without fetching the CMS ID reference file", async () => {
  const { context, calls, getPreviewRows } = createVrpContext("PIF PROVIDENT", () => {
    throw new Error("CMS ID file must not be requested");
  });

  const result = await vm.runInContext("processVrp()", context);

  assert.match(result, /1 account\(s\) processed/);
  assert.deepEqual(calls, ["demand_letter_template.csv", "amounts.csv"]);
  assert.equal(getPreviewRows()[0].cms_id, "");
});

test("non-PIF HOME LOAN banks process without CMS ID lookups", async () => {
  const { context, calls } = createVrpContext("OTHER BANK", () => {
    throw new Error("CMS ID file must not be requested");
  });

  const result = await vm.runInContext("processVrp()", context);

  assert.match(result, /1 account\(s\) processed/);
  assert.deepEqual(calls, ["demand_letter_template.csv", "amounts.csv"]);
});

test("PIF HOME LOAN still requires the CMS ID reference file", async () => {
  const { context } = createVrpContext("PIF HOME LOAN", async () => ({
    ok: false,
    status: 404
  }));

  await assert.rejects(
    vm.runInContext("processVrp()", context),
    /Could not load cmd_id\.xlsx \(HTTP 404\)/
  );
});
