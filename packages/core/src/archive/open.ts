import { BlobSource, BufferSource } from './source'
import { OpcPackage, type DocKind } from './opc'
import { ZipArchive } from './zip'

export type Input = Blob | ArrayBuffer | Uint8Array
export async function openPackage(input: Input, kind?: DocKind) {
  const source = input instanceof Blob ? new BlobSource(input) : new BufferSource(input)
  const pkg = new OpcPackage(await ZipArchive.open(source))
  const main = await pkg.mainPart()
  if (kind && main.kind !== kind) throw new TypeError(`Expected ${kind}, received ${main.kind}`)
  return { pkg, path: main.path, kind: main.kind }
}
