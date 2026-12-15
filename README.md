# RPM Careers — Vercel + SharePoint

This branch builds with Next.js on the Node.js runtime. Web routes read and write SharePoint through Microsoft Graph. The Cloudflare build, D1 and R2 are not used by the deployed application.

## Deploy a preview on Vercel

1. Import `Sunynx/RPM-CAREERS` in Vercel. Create a preview deployment from the `vercel-migration` branch. Choose the Next.js preset, repository root and `npm run build`. Leave Output Directory on the Next.js default. Do not connect the branch to the production domain before acceptance testing.
2. Choose a stable HTTPS hostname for the preview and register `https://<preview-host>/api/auth/microsoft/callback` as a **Web** redirect URI in the Microsoft Entra application. Register the production callback separately when the production hostname is known.
3. Set these Vercel Environment Variables for the intended deployment environment. Use a separate SharePoint test site and test identity configuration for previews.

| Variable | Value |
| --- | --- |
| `HR_AUTH_PROVIDER` | `microsoft` |
| `M365_TENANT_ID` | Microsoft Entra directory ID |
| `M365_CLIENT_ID` | Microsoft Entra application client ID |
| `M365_CLIENT_SECRET` | Client Secret **Value**, configured only in Vercel |
| `HR_SESSION_SECRET` | Random secret at least 32 characters, configured only in Vercel |
| `HR_ADMIN_OBJECT_IDS` | Comma-separated Entra **user** Object IDs allowed into HR |
| `M365_SETUP_OBJECT_IDS` | Comma-separated subset of the HR Object IDs with access to `/admin` |
| `SHAREPOINT_SITE_HOSTNAME` | SharePoint hostname, without scheme |
| `SHAREPOINT_SITE_PATH` | Server-relative site path, for example `/sites/HRApplication` |
| `M365_SENDER_EMAIL` | `hradmin@royalphuketmarina.com` for production |
| `M365_RECEIPT_ENABLED` | `false` for preview. Switch to `true` after verifying the production sender |

Set both SharePoint site values explicitly in Vercel. Application-only Graph permissions must allow list/item and document access on the selected site. Prefer site-scoped access. The Admin provisioning action separately requires permission to create lists and columns. For email, the app needs application permission to send from the configured mailbox. Never commit credentials or place them in `NEXT_PUBLIC_*` variables.

4. On the preview, open `/admin`, sign in and select **ตรวจโครงสร้าง SharePoint**. This provisions the required lists and columns, including the private `RecruitmentRuntime` list. Confirm that access to the site, lists and document library is limited to authorized staff. Verify jobs, drafts, a 5 MiB CV, PDF/photo display, HR notes and status changes, then use the Admin email test with a controlled recipient.
5. Before cutover, compare SharePoint records and files with the old site. Submitted records already synced to SharePoint are read directly. Export and reconcile any D1-only drafts, company text, settings, receipt history or R2-only files separately. Applicant browser sessions are tied to their domain. Check privacy-sensitive data, the approved recruitment notice, retention policies and anonymous upload rate limits before inviting real applicants.

## Storage and access

- Submitted applications use `Applications`, `ApplicationDetails`, `ApplicationEvents`, and `HRNotes`. HR jobs use `Jobs`.
- `RecruitmentRuntime` stores private drafts, ownership of uploads, company copy, retention settings and acknowledgment history. `ApplicationDocuments` stores CVs, photos and PDFs. Unsubmitted uploads are held privately under `PendingUploads`. Configure a retention policy for abandoned uploads and runtime records, with a compatible period for active drafts.
- The browser sends at most 3.125 MiB per upload request. The API writes those chunks to a Graph upload session without returning the upload-session URL to the applicant. File viewing requires authorization before the API transfers a chunk or issues a short-lived SharePoint download redirect.
- `/admin` requires an authenticated Microsoft account present in both Object ID lists. The bulk clear action is for test environments and deletes recruitment records across statuses after confirmation. Review the selected site and backup before using it.
- On preview and production, confirm that the selected Graph application and SharePoint site point at the intended environment before loading applicant data.

## Local verification

Use Node.js 24 and run `npm ci`, then `npm run build` and `node --test tests/*.test.mjs`. The automated SharePoint and Microsoft tests use simulated provider responses and do not contact the live tenant. Run `npm run dev` using a local environment file if you need interactive testing. Microsoft sign-in and applicant cookies expect HTTPS in a deployed environment.
