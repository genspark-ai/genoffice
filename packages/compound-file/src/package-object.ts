/**
 * The OLE "Package" object: any file carried whole inside a compound file, in
 * its Ole10Native stream, with the name it had. Office shows it as an icon
 * and hands the file to the system when it is opened.
 *
 * Both directions run in the wasm core (packages/core-wasm/rust/src/ole.rs):
 * the writer lays the compound file out as the `cfb` package did, and the
 * reader is a port of that package's.
 */
import { oleReadPackage, oleWritePackage } from '../../core-wasm/src/ole'

export interface PackagedFile {
  /** the file's own name, no folder */
  fileName: string
  data: Uint8Array
}

/** The compound file of a Package object holding `file`. */
export function writePackageObject(file: PackagedFile): Uint8Array {
  return oleWritePackage(file.fileName, file.data)
}

/** The file a Package object carries; null when the bytes are not such an object. */
export function readPackageObject(bytes: Uint8Array, maxBytes: number): PackagedFile | null {
  return oleReadPackage(bytes, maxBytes)
}
