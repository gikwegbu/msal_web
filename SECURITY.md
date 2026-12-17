# Security Policy

## Supported versions

| Version | Supported |
| --- | :---: |
| `0.0.1` | ✅ |

## Reporting a vulnerability

Please **do not** report security vulnerabilities through public GitHub issues.

Instead, report them privately via GitHub Security Advisories at:
https://github.com/gikwegbu/msal_web/security/advisories/new

Include as much detail as possible:

- Steps to reproduce or a minimal proof of concept
- Affected `msal_web` version and bundled `@azure/msal-browser` version
- Browser and Flutter/Dart SDK version
- Potential impact

You should receive an acknowledgement within 72 hours. Once confirmed, a fix
will be prepared and released as a patch version alongside an advisory.

## Upstream MSAL.js vulnerabilities

If a vulnerability originates in Microsoft's `@azure/msal-browser` library, it
should also be reported to the Microsoft Security Response Center (MSRC). Once a
patched `@azure/msal-browser` release is published to npm, `msal_web` will
update its vendored bundle using `./tool/update_msal.sh` and publish a patch
release.
