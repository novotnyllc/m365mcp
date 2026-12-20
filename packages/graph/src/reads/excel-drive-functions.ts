import type { ReadSpec } from "../contracts.ts";
import { driveDisclosure, driveItem, drivePlace } from "../workbook-drive.ts";
import { calculatorSpec, dayCountSignature, typedSignatures, type Place } from "./excel.ts";

// Held calculators that reach the hosting workbook through a listed drive, at
// /drives/{drive-id}/items/{driveItem-id}/workbook/functions/<name>. They reuse the reviewed function signatures of
// the calculators on the default drive and change only the route, the names and the file bindings. The drive must
// be the caller's own business drive and the item must come from a listing of that drive, under the same file
// checks and unsaved session as the drive workbook reads.
//
// These are plain descriptors. No registry, release pin, search index or program imports this module, so nothing
// here is offered. The pinned Microsoft metadata names each operation and its ordered arguments, and the pinned
// documentation states the workbook location through the Drive API, the Files.ReadWrite right and that any
// workbook function is invoked by POST. No pinned page shows one of these functions called by drive over HTTP, and
// no per-function permission table exists, so offering them needs separate runtime evidence first.
const place: Place = {
  base: { source: "Excel", revision: "1", scope: "Files.ReadWrite", target: "drives", effect: "read", version: "v1.0",
    workbook: true, ...drivePlace },
  path: driveItem + "/workbook/functions/", op: "excel.drive.functions.",
  operationId: "drives.drive.items.driveItem.workbook.functions.",
  host: "An Excel workbook picked from the file list of your own business drive", disclosure: driveDisclosure,
  label: name => ({ en: "Calculate " + name + " with a workbook from the file list",
    es: "Calcular " + name + " con un libro de la lista de archivos", ja: "ファイル一覧から選んだブックで " + name + " を計算" }),
};

// Every reviewed signature except days360, in the order numeric, true or false, date and text.
export const driveCalculations: readonly ReadSpec[] = Object.freeze(typedSignatures.map(([name, keys, family]) =>
  Object.freeze(calculatorSpec(name, keys, family, place))));

// days360 takes its third argument as european and sends it under the service name, as on the default drive. It
// stays apart from the list above.
export const driveDayCountCalculation: ReadSpec = Object.freeze(calculatorSpec(...dayCountSignature, place));
