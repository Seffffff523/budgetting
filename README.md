# Our Budget

A budgeting app for two people: income, monthly bills and debts, who paid what, and how much is left each month.

- **Online (Vercel):** data is stored in a free Upstash Redis database.
- **On your PC:** data is stored in `budget.xlsx` next to `server.js`.

Either way you can **Download Excel** and **Restore from Excel** from the sidebar (or the icons at the top on mobile).

## Run it on your PC

```
npm install
npm start
```

Open http://localhost:3000. The local logins are `owen` / `change-me-1` and `angie` / `change-me-2`. To change them, set `APP_USERS` (see below) or edit `LOCAL_USERS` in `server.js`.

## Put it online with Vercel

### 1. Upload the project

Use **either** of these:

- **With GitHub:** push this folder to a **private** GitHub repo. Then go to https://vercel.com/new, pick the repo and click **Deploy**.
- **Without GitHub:** in this folder run `npx vercel`, answer the questions, then run `npx vercel --prod`.

The first deployment will show an **"Almost there"** page. That's expected: the app needs a database and logins, which you add next.

### 2. Add the database

In your Vercel project:

1. Open **Storage** → **Create Database** → **Upstash for Redis** (the free plan is plenty).
2. Connect it to this project.

This adds the `KV_REST_API_URL` and `KV_REST_API_TOKEN` settings automatically.

### 3. Add your logins

Go to **Settings** → **Environment Variables** and add:

| Name | Value |
|---|---|
| `APP_USERS` | `owen:YourPassword:Owen,angie:HerPassword:Angie` |

The format is `username:password:Display name`, with a comma between people. Passwords can't contain `:` or `,`. The display name is what the app shows under "Paid by" and "Added by".

These settings are optional:

| Name | What it does |
|---|---|
| `SESSION_SECRET` | Any long random text. Used to sign the login cookie. Without it, the app makes one from your other settings, and changing a password logs everyone out. |
| `APP_TZ` | Time zone used for "today" and overdue badges. The default is `Asia/Manila`. |
| `APP_START_MONTH` | First month of the budget, as `YYYY-MM`. Earlier months aren't shown. The default is `2027-01`. |

### 4. Redeploy

Go to **Deployments** → **⋯** on the latest one → **Redeploy**. Then open your `*.vercel.app` link and log in.

### Move your local data online

1. On your PC, click **Download Excel**.
2. Online, click **Restore from Excel** and pick that file.

Restoring **replaces** everything online, so download a backup first if you already have data there.

## Passwords

Each person can change their own password from the **Account** page: the person icon at the top on mobile, or your name at the bottom of the sidebar on desktop. Changing it logs that person out on their other devices.

Changed passwords are stored as scrambled hashes, never as readable text. Online they're in the Redis database; on your PC they're in `.passwords.json` next to `budget.xlsx`, which git ignores. They're never included in the Excel download.

**Forgot a password?** Change that person's password in `APP_USERS` (Vercel) or `LOCAL_USERS` (`server.js`), then redeploy or restart. The password you set there works again and replaces the one they chose.

## Who can change what

- Each bill, income and spending entry belongs to whoever added it. Both of you see everything, and the totals add up both of you.
- Only the owner can pay, edit, delete or undo payments on their own bills, and only the owner can delete their own income and spending. The other person sees a lock instead.
- **Savings** is one joint fund. Either of you can put money in or take it out; you can't take out more than what's there. Money put into savings comes out of money on hand.
- Entries made before owners existed go to the person whose name was saved on them. Bills had no name, so they go to the first login in `APP_USERS` (Owen).

## Notes

- Restoring only accepts files that have the sheets **Income**, **Debts** and **Payments** (and optionally **Expenses**, which holds your spending, and **Savings**), with the columns in the same order the app writes them. You can edit amounts, dates and names in Excel and restore the file.
- Your real `budget.xlsx`, `.session-secret` and `.env` files are ignored by git, so they never get uploaded.
