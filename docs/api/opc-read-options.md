# Opc Read Options

<!-- Generated from the public types by `pnpm run docs`. Do not edit by hand. -->

### `ReadPackageOptions`

<sub>interface</sub>

How a reader is allowed to open an OPC package. One knob today: the ceiling on what inflating it
may produce, which every reader shares because every reader inflates the same container.

```ts
interface ReadPackageOptions {
  /**
   * Maximum total uncompressed output, in bytes, produced while inflating the package.
   * The bound is enforced by a running counter as bytes are decompressed, never read from
   * the archive's (untrusted, forgeable) size headers, so a zip bomb that lies about its
   * uncompressed size is rejected all the same. Defaults to 512 MiB.
   *
   * A part of XML is refused below the bound as well when it inflates to what no workbook holds: more
   * than 128 MiB at over a hundred times its compressed size, or over ten million elements of a few
   * bytes each at over thirty times. A sheet as large as the format allows stays under twelve times.
   */
  readonly maxUncompressedBytes?: number;
}
```
