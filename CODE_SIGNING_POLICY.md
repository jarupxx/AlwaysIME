# Code signing policy

## SignPath Foundation

Subject to acceptance into the SignPath Foundation program, this project intends to use the free code signing service provided by [SignPath.io](https://about.signpath.io), with a certificate provided by [SignPath Foundation](https://signpath.org).

The service will be used to sign eligible Windows release artifacts of AlwaysIME.

## What will be signed

- AlwaysIME's own executables and libraries (`.exe`, `.dll`) built from this repository, including those in the ZIP and installer packages.
- Windows installers (`.exe`) published on GitHub Releases.

Third-party binaries, such as the .NET runtime files in the self-contained installer, are not signed with this project's certificate.

## Build and signing process

- Release artifacts are built from this repository using GitHub Actions.
- Only CI-built artifacts will be submitted to SignPath for signing.
- Each release signing request requires explicit approval by the maintainer.
- The signing private key is managed by SignPath and is not stored in this repository or project infrastructure.

## Team roles

### Authors
- [jarupxx](https://github.com/jarupxx)

Trusted to modify the source code without additional review.

### Reviewers
- [jarupxx](https://github.com/jarupxx)

All changes proposed by external contributors are reviewed by the maintainer before merging.

### Approvers
- [jarupxx](https://github.com/jarupxx)

Each signing request is explicitly reviewed and approved by the maintainer.

## Distribution locations

- [GitHub Releases](https://github.com/jarupxx/AlwaysIME/releases)

## Privacy policy

This program will not transfer any information to other networked systems unless specifically requested by the user or the person installing or operating it.

For additional information, see [PRIVACY.md](https://github.com/jarupxx/AlwaysIME/blob/main/PRIVACY.md).
