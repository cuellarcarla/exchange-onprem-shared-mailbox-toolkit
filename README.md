# exchange-onprem-shared-mailbox-toolkit
PowerShell toolkit for permission, management and auditing shared mailboxes in Exchange On-Prem environments.

This project is focused on real-world Exchange On-Prem administration, including:
- Diagnosis of mailbox permissions
- Delegation and revocation
- Bulk operations via CSV
- Foundations for read-only auditing

⚠️ This repository contains a **sanitized and generic version** of the script.
No real infrastructure data is included.

---

## Features

- Interactive menu-based tool
- Shared mailbox permission diagnostics
- Delegation and revocation workflows
- CSV-based bulk operations
- Structured logging and exports
- Designed with production experience in mind

---

## Safety & Scope

- No hardcoded credentials
- Uses Get-Credential
- Exchange connection details must be adapted
- Some functions are placeholders or work-in-progress
- Intended as a learning and reference toolkit

---

## Status

Work in progress (WIP)

Planned improvements:
- Read-only global audit mode
- Orphan permission detection
- Performance optimizations
- Cleanup workflows based on audit results

---

## Disclaimer

This project is provided as an example.
Review and adapt before using in production environments.
