# Reusable document approval workflow — experimental module

**Status: standalone offline prototype. NOT a released feature of Attachment Librarian or a commercial PurposeBuilt service.** The existing Outlook add-in is unchanged.

## Scope
- Configurable template by document type and department; immutable template ID/version on each review
- Sequential reviewer groups, reviewer/submitter separation, revision restart, cancellation, comments, due dates
- Deterministic, append-style event records, optimistic concurrency sequence checks, aggregate status and overdue counts
- Only synthetic document identifiers and digest strings in tests. No documents, email content, credentials, Graph calls or PHI

## Local test
```
node test/workflow-core.test.js
```
No GitHub Actions required. This experimental core is intentionally not wired into `npm test` or the add-in interface until independently reviewed.

## Before any real agency deployment (BLOCKERS)
1. Build an authenticated backend/API or an agency-authorized M365 storage and concurrency boundary. Never trust user-supplied group membership, actor ID, tenant ID or timestamp. Server must derive claims from validated identity and use transactional CAS/version locking.
2. Persist versioned workflow definitions and append-only audit events with tamper-evidence; enforce tenant isolation at storage and API; protect document binaries with antivirus scanning and content-type limits.
3. Integrate Entra ID/SharePoint/Graph only following admin consent; determine GCC compatibility, permission boundaries, lawful data retention/export and customer data ownership.
4. Implement reminders, escalations, accessibility testing, recovery drills, observability, support and customer acceptance; none is provided by this prototype.
5. Demonstrate e-signature validity separately if required. A workflow approval is NOT a legally compliant electronic signature or attestation.
6. No patient data, CUI, regulated records or production access without scoped security, privacy and contractual review.
7. Do not copy Iowa DOT/CCAI sponsored software, code, designs, examples, nonpublic data or relationships into this module. Confirm business IP separation and outside-employment clearance.

## Product strategy
Start with one reusable nonclinical workflow: document submission, program review, communications review, executive signoff, change requests and exportable history. Customer onboarding should be configuration, not bespoke code. Price integrations separately and retain background platform IP in contracts.

This module was created independently as new work for PurposeBuilt's existing Microsoft 365 product family. It is not part of the employer-sponsored legislative routing project.
