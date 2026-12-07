# CareTrack CRM — Next.js + Firebase

A responsive CRM starter for managing clients and multiple manually-created blood test bookings per client. The interface works on desktop and mobile browsers and can be installed as a basic PWA. It is **not a native Android/iOS app**; a native app would be a separate Flutter/React Native client using the same Firebase backend.

## Features in this starter
- Firebase Email/Password authentication (login)
- Admin and manager roles
- Client records: name, mobile, manager, PIN, serviceability, call status and feedback
- Multiple blood test bookings for each client
- Independent booking date/time, test date/time and completion date/time per booking
- Manual booking entry, platform, status and feedback
- Dashboard counts, upcoming schedule and status updates
- Client search, Excel import for client rows, Excel export for clients/bookings
- Responsive layout and installable web-app manifest

## 1. Install and run
```bash
npm install
cp .env.local.example .env.local
# Fill in your Firebase web app configuration
npm run dev
```
Open http://localhost:3000.

## 2. Firebase setup
1. Create a project at https://console.firebase.google.com.
2. Add a Web App and copy its config values into `.env.local` (prefix each variable with `NEXT_PUBLIC_` as shown).
3. Authentication → Sign-in method → enable **Email/Password**.
4. Firestore Database → create database.
5. Firestore Rules → paste `firestore.rules` and publish.
6. Authentication → Users → Add user. Create one admin and manager accounts.
7. In Firestore, create a `users` document whose document ID is exactly the Firebase Auth UID.

Example `Admins/{uid}` document:
```json
{
  "name": "CRM Administrator",
  "email": "admin@example.com",
  "role": "admin",
  "active": true
}
```
Manager example: same fields, with `"role": "manager"`.

**Important:** Roles are security-sensitive. Do not add public sign-up or let users choose their own role. Only an administrator should provision accounts and role documents. This starter intentionally makes `users` documents read-only from the client; create/update them in Firebase Console or through a trusted Admin SDK server.

## 3. Firestore collections
- `Admins/{uid}` — name, email, role (`admin` or `manager`), active
- `clients/{clientId}` — clientName, mobile, managerUid, managerName, nonServiceable, pinCode, callStatus, feedback, createdAt, updatedAt
- `testBookings/{bookingId}` — clientId, clientName, testName, bookingDate, bookingTime, testDate, testTime, completionDate, completionTime, status, testDone, platform, feedback, createdBy, createdAt, updatedAt

One client can have any number of documents in `testBookings`, linked by `clientId`.

## 4. Spreadsheet import
The Clients page imports `.xlsx`, `.xls` and `.csv` client rows. Recognized headers include:
- `Client Name` / `clientName` / `Client`
- `Client Mobile` / `Mobile` / `mobile`
- `manager` / `Manager Name`
- `Current Pi` / `PIN`
- `Non serviceable`
- `Call Status`
- `feedback`

Import a small test file first and verify the manager names and client mapping before importing the full production sheet. Existing bookings should be imported separately after normalizing the source spreadsheet; this starter's import action imports client records only.

## 5. Role visibility note
Managers see clients assigned to their UID and bookings they created. Admin sees all records. For a production multi-manager workflow where managers must see every booking for their assigned clients (including bookings entered by other managers), move booking access checks to `clientId` ownership using Firestore `get()` rules and ensure every booking is tied to a valid client. Review rules with your security owner before production.

## 6. Production hardening checklist
- Add server-side user provisioning with Firebase Admin SDK / Cloud Functions.
- Add audit log records for every create/update/delete.
- Add pagination and server-side filters for large datasets.
- Add duplicate-mobile detection and safe spreadsheet import preview.
- Add booking edit/delete, reminder notifications and file attachments if required.
- Validate phone numbers, dates, role assignment and manager ownership.
- Set up Firebase App Check, backups, monitoring and least-privilege rules.
- Do not store patient reports or sensitive medical data unless access controls, retention and compliance requirements have been reviewed.

## Architecture
```text
Next.js responsive PWA
  ├── Authentication: Firebase Auth
  ├── UI: Clients / Bookings / Schedule / Dashboard / Team
  └── Firebase Web SDK
        ├── Firestore: users, clients, testBookings
        └── Firestore Security Rules: admin / manager access
```

## Recommended delivery phases
1. Configure Firebase and provision admin/manager accounts.
2. Validate client and multiple-test booking flows with sample data.
3. Map the complete spreadsheet headers and import historical clients/bookings.
4. Add production features: audit logs, booking edit, reminders, import preview, reports and pagination.
5. Deploy to Firebase Hosting or Vercel and test role access on real devices.
