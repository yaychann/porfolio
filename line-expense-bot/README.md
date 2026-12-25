# Private LINE expense bot

Send spending to your own LINE bot and it saves each entry to a Google Sheet.
It runs on Google Apps Script, so there is no server to rent. Do the setup on a computer.

## 1. Create the LINE bot

1. Create a LINE Official Account at <https://entry.line.biz/>. Any name works.
2. In the [LINE Official Account Manager](https://manager.line.biz/), open the account, go to **Settings > Messaging API** and enable it.
3. In the [LINE Developers Console](https://developers.line.biz/console/), open the new channel, then the **Messaging API** tab. Issue a **channel access token (long-lived)** and keep the page open.

## 2. Create the Google script

Use a personal Google account, not a work one.

1. Go to <https://script.google.com/> and create a new project.
2. Delete what is in `Code.gs` and paste in all of this folder's `Code.gs`.
3. Next to **Services**, click **+**, choose **Drive API** (v3) and click **Add**.
4. Open **Project Settings > Script properties**. Add a property named `LINE_TOKEN` with the channel access token as its value.
5. Back in the editor, choose `setup` in the function menu and click **Run**. Google will warn that the app isn't verified, because it is your own script. Check that it is your project, then allow it.
6. The log now shows your sheet link, a `?key=...` ending and a pairing code.

## 3. Connect the two

1. In Apps Script, click **Deploy > New deployment > Web app**. Set **Execute as: Me** and **Who has access: Anyone**, then deploy.
2. Copy the web app URL (it ends in `/exec`) and add the `?key=...` ending from the log.
3. In the LINE Developers Console, paste that as the **Webhook URL** and turn on **Use webhook**.
4. In the Official Account Manager, turn off **auto-response** and **greeting** messages.
5. Scan the bot's QR code (Messaging API tab) with your phone, add it, and send it the pairing code.

The bot replies "Paired". From then on it ignores everyone else.

## Using it

| Send | Result |
| --- | --- |
| `lunch 80, taxi 120` | Saves two entries |
| `+5000 salary` | Saves money in |
| `yesterday dinner 200` | Saves to yesterday |
| A screenshot of one bank alert or slip | Reads the amount and date |
| `note coffee` | Renames the last entry |
| `today`, `week`, `month` | Shows totals |
| `undo` | Removes the last message's entries |

Entries read from bank messages are marked `check` in the sheet until you name them with `note`.

## Privacy

- The channel token, webhook key and pairing code stay in your script's properties. Never commit or share them, or the full webhook URL.
- Google Drive reads the text in screenshots. The temporary copy is deleted right after.
- Messages you send also stay in the LINE chat.

## If something is wrong

- **No reply:** check that the webhook URL includes `?key=...`, that **Use webhook** is on, and that `LINE_TOKEN` is set. Then look at **Executions** in Apps Script.
- **Screenshots fail:** check that the Drive API service was added in step 2.3.
- **You changed the code:** use **Deploy > Manage deployments > Edit > New version**, which keeps the same URL.

Tests: `node test.js`
