# PH3020 final activity: Are we alone?

An anonymous two-question poll. Students answer on their phones; the instructor page shows the live count, then reveals the written answers (shuffled) and the Yes/No totals on the projector.

- **Student page:** `index.html`
- **Instructor page:** `instructor.html` (not linked from the student page; every action checks the passcode on the server)
- **Backend:** `apps-script/Code.gs`, deployed as a Google Apps Script web app bound to a private Google Sheet

The instructor passcode is stored only in the Apps Script project's Script Properties. It is not in this repository.

## Backend setup (one time)

1. In your personal Google account, create a Google Sheet named **PH3020 Are We Alone Responses**.
2. In the Sheet, choose **Extensions → Apps Script**. Delete the starter code, paste in all of `apps-script/Code.gs`, and click **Save**.
3. Click **Project Settings** (gear icon) → **Script properties** → **Add script property**:
   - Property: `INSTRUCTOR_PASSCODE`
   - Value: a passphrase you'll use only for this activity (12+ characters)

   Click **Save script properties**.
4. Back in the **Editor**, choose `setup` in the function menu and click **Run**. Approve the authorization prompts (choose your account → Advanced → Go to project → Allow). The log should say "Setup complete" and "Instructor passcode is set." The Sheet now has **Responses** and **Archive** tabs.
5. Click **Deploy → New deployment**. Gear icon → **Web app**. Set **Execute as: Me** and **Who has access: Anyone**. Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).
6. Send that URL to Claude.

If you change `Code.gs` later: **Deploy → Manage deployments → pencil icon → Version: New version → Deploy**. The URL stays the same.
