# Code signing policy

## SignPath Foundation

Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by [SignPath Foundation](https://signpath.org).

This project uses SignPath Foundation's code signing service for eligible Windows release artifacts, subject to acceptance into the program.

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
