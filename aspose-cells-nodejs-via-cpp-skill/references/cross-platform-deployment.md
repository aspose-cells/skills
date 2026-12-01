# Cross-platform deployment

Aspose.Cells for Node.js via C++ is a native Node addon. Each release ships prebuilt binaries for specific operating systems and architectures; the package resolves the correct binary at install time.

## Supported platforms and architectures

Check the npm package and the GitHub release for the exact list. Typical coverage includes Windows (x64), Linux (x64 and arm64), and macOS (x64 and arm64). If your target platform/architecture is not covered by a prebuilt binary, follow the project's build instructions or host the built `.node` files privately.

Never copy a `.node` binary between machines without rebuilding for the target OS and architecture.

## Docker and Linux

Install the font packages used by the workbook. The C++ binding uses system fonts directly; missing fonts cause silent substitution, changed text widths, and different page counts in PDF/image output.

On Debian/Ubuntu images, install at minimum `fontconfig` and a font package such as `fonts-dejavu-core`. On Alpine images, verify that the prebuilt binary is compatible with Alpine's C library (musl); not all releases support Alpine natively.

Test the exact runtime image with a small workbook conversion (not only workbook creation). Creation can succeed while PDF/image rendering fails or renders wrong layouts.

## Windows server and macOS

Keep the Node.js version pinned to the range the installed package supports. On Windows Server, ensure the Visual C++ Redistributable used by the prebuilt binary is installed. On macOS, the prebuilt binaries are signed and require a supported macOS release.

## Server use

Run independent workbook jobs in isolated processes or worker contexts. Do not share one mutable `Workbook` across requests. Keep file paths job-specific, close application-level resources, and enforce timeouts and memory limits around large or untrusted files.

## Multi-platform release pipelines

If your service deploys to more than one platform, build a release matrix that tests each target OS × architecture × Node version combination. A binary that works on one platform does not imply the others; native ABI incompatibilities are common and are not surfaced by JavaScript-level code.
