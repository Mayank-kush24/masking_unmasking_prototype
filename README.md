# PII Protection - Masking/Unmasking Prototype

A Google Apps Script project for protecting Personally Identifiable Information (PII) through masking and unmasking functionality.

## Features

- **Masking**: Automatically masks sensitive data (names, emails, phone numbers)
- **Unmasking**: Controlled unmasking with role-based access and audit logging
- **Role Management**: Role-based access control for unmasking requests
- **Audit Logging**: Comprehensive logging of all masking/unmasking operations

## Files

- `code.gs`: Main Google Apps Script code containing masking, unmasking, and access control logic

## Setup

1. Open Google Apps Script editor
2. Create a new project
3. Copy the contents of `code.gs` into the script editor
4. Set up the required Google Sheets with the following sheet names:
   - `DATA_SHEET`: Contains the data to be protected
   - `ROLE_REGISTRY`: Contains role definitions and permissions
   - `DEMASK_REQUESTS`: Tracks unmasking requests
   - `AUDIT_LOGS`: Logs all operations

## Usage

The script provides functions for:
- Masking PII data automatically
- Requesting unmasking with role-based approval
- Tracking access and expiration
- Comprehensive audit logging

