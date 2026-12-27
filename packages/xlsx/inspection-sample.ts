import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";

/** Expand the independent seven-item dialect fixture to both package budgets.
 * Repeated targets exercise incoming and outgoing indexes. Stored entries keep
 * decompression separate from graph and worker measurements. */
export function manyRelationships(source: Uint8Array, extra = 0) {
  const parts = unzipSync(source);
  const manifest = "[Content_Types].xml",
    root = "_rels/.rels";
  const size = 4096 - Object.keys(parts).length;
  parts[manifest] = strToU8(
    strFromU8(parts[manifest]).replace(
      "</Types>",
      '<Default Extension="bin" ContentType="application/octet-stream"/></Types>',
    ),
  );
  for (let i = 0; i < size; i++)
    parts["extras/item" + i + ".bin"] = new Uint8Array();
  const edges = [];
  for (let i = 0; i < 65536 - 4 + extra; i++)
    edges.push(
      '<Relationship Id="extra' +
        i +
        '" Type="urn:example:part" Target="extras/item' +
        (i % size) +
        '.bin"/>',
    );
  parts[root] = strToU8(
    strFromU8(parts[root]).replace(
      "</Relationships>",
      edges.join("") + "</Relationships>",
    ),
  );
  // Write the same local time to every header, including the directory.
  return zipSync(parts, { level: 0, mtime: new Date(2000, 0, 1) });
}
