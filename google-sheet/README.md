# Progress in a Google Sheet

The Hebrew Writing Trainer can share statistics, progress, badges and the last 20 texts between all devices through a Google Sheet.
`Code.gs` is the script that belongs in that sheet. It is free and runs in your own Google account.

## Set it up once (on a computer)

1. Create a new Google Sheet, for example "Hebrew Writing Trainer Progress".
2. In the sheet, choose **Extensions > Apps Script**. Replace the text there with the content of [Code.gs](Code.gs) and save.
3. Choose the function `setup` in the toolbar and press **Run**. Google asks you to authorise the script. It only
   gets access to this one sheet.
4. Choose **Deploy > New deployment**, type **Web app**, execute as **Me**, access **Anyone**. Press **Deploy** and copy the web app address.
5. In the sheet, open the tab **Connect** and paste the address into cell B2.

## Connect a device

Open the sheet on the device, go to the tab **Connect** and tap the link in cell B4. The app opens and asks before it
connects. You can also use the **cloud button** at the top of the app > **Copy link for another device**. A green tick on the cloud means that the last sync succeeded.

**Keep the link private.** Whoever has it can read and change your progress. Never put it in this repo. If it got into
the wrong hands, run the function `newKey` in the script and connect your devices again.

## Good to know

- The history of all devices is combined. A text that is on two devices, for example after an import, counts once.
- **Texts** has one row per text, **Letters** the letters tried and written wrongly, **Badges** the badges with the date they were first earned.
- **Recent texts** has the last 20 texts, the same list on every device. Writing a text again moves it to the top; removing it in the app removes it everywhere.
  A script from before v10 of the app does not know this tab. Update it once as described in the last point; the tab is then made by itself.
- The tabs are for reading. Edits by hand are not taken over, and a row that is simply removed comes back only if a device sends it again.
- A reset in the app deletes the data in the sheet and on all devices. It is listed in the tab **Resets**.
- Settings are not shared.
- After a change to `Code.gs`: paste it again, then **Deploy > Manage deployments > Edit > New version**, so that the address stays the same.
