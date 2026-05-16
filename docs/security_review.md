# Security Review

This repository was prepared for public portfolio use.

The sanitization process replaced or removed:

- Real e-mail addresses;
- Local Windows/OneDrive paths;
- Private organization names;
- Provider-specific names;
- Binary form layout files;
- Local export-helper modules;
- Internal references that should not be public.

## Before publishing any future VBA module

Check for:

```text
@company-domain.com
Windows user profile paths
OneDrive -
\\server\share
Client names
Account numbers
CPF / CNPJ
Private workbook names
Production file paths
Hidden credentials
```

## Recommended production practice

Keep environment-specific values in a private configuration module or workbook sheet that is not published to GitHub.
