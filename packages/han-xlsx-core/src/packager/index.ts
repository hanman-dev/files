// ============================================
// Packager - ZIP assembly using fflate
// ============================================

import { zipSync } from "fflate";

export interface XmlPart {
  path: string;
  content: string;
}

export class Packager {
  private _compressionLevel: number;

  constructor(compressionLevel: number = 6) {
    this._compressionLevel = compressionLevel;
  }

  pack(parts: XmlPart[]): ArrayBuffer {
    // Convert parts to fflate format
    const files: Record<string, Uint8Array> = {};

    for (const part of parts) {
      const encoder = new TextEncoder();
      files[part.path] = encoder.encode(part.content);
    }

    if (!files["[Content_Types].xml"]) {
      throw new Error("Content_Types.xml is required");
    }

    if (!files["_rels/.rels"]) {
      throw new Error("_rels/.rels is required");
    }

    // Create ZIP with specific compression level
    const level = this._compressionLevel as
      | 0
      | 1
      | 2
      | 3
      | 4
      | 5
      | 6
      | 7
      | 8
      | 9;
    const zipped = zipSync(files, { level });

    // Convert Uint8Array to ArrayBuffer
    const buffer = new ArrayBuffer(zipped.length);
    new Uint8Array(buffer).set(zipped);
    return buffer;
  }
}
