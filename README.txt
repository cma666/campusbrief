CampusBrief Selection Brief | Student installation guide
Outlook on the web | macOS or Windows

FIRST INSTALL
1. Extract the entire ZIP to a private local folder. Keep the files together.
2. Install Node.js 20 or newer from https://nodejs.org/ and reopen Terminal. Windows also needs Git for Windows from https://git-scm.com/downloads/win. No npm install is required.
3. Have your own funded DeepSeek API key ready. Manage keys at https://platform.deepseek.com/api_keys.
4. On Mac, open Start_CampusBrief.command. Alternatively, type bash and a space in Terminal, drag the launcher into the window, and press Return. On Windows, open Git Bash in the extracted folder and run bash Start_CampusBrief.command.
5. At first launch, review the prompt and type yes to trust this computer's localhost certificate. macOS may ask you to confirm in a system dialog. Enter your DeepSeek key at the hidden prompt. If DEEPSEEK_API_KEY is already set, the launcher uses it instead. Keep the service window open.
6. In the same browser and on the same computer, visit https://localhost:3444/help.html. You should see “CampusBrief is ready” with no certificate warning.
7. Sign in to your own school Outlook at https://aka.ms/olksideload. Choose My add-ins > Custom Addins > Add from File. Select CampusBrief-Selection-Brief-EN.xml inside the extracted folder. Review the ReadWriteMailbox permission required by Outlook to load selected message bodies. Your organization must allow this installation.

READ A BRIEF
In your inbox, sort by date, newest first. Switch to individual messages if conversations are grouped. Select the first 10 messages, then choose CampusBrief Selection Brief. For a smaller batch, select 1–9 messages.
On first use, choose Allow and generate AI brief. Scroll below the calendar for Notifications, Activities, Assignments and Personal.
A dashed day marks an unconfirmed activity in the current selection. Register opens the original invitation. After signing up, choose Confirm registration & add on the card. For activities without signup, choose Confirm attendance & add. The activity now has a solid magenta marker in your CampusBrief planner.
Choose Add to planner on an assignment or exam for a blue marker. A split marker shows a confirmed activity and a saved assignment on the same day. If the source does not provide a verified date, choose a planner date when adding it.
Saved items remain in this mailbox's planner on this browser and device when selections change or the add-in reopens. Select a day to view its agenda. Remove from planner is available from the agenda even when the source is outside the current selection. Removing an item changes only CampusBrief. Registering with the organizer is separate.
After changing the selection, choose Refresh. On a touch screen pull down from the top. Turn off automatic AI in the brief section. Restart the launcher after closing the service or rebooting.

DATA AND COST
Each run sends the selected messages' subjects, timestamps and up to 3,000 characters of body text per message to DeepSeek through the service on your computer. Charges apply to the account associated with your key. No attachments are read. The launcher does not save the key. The current brief is reused in memory until the pane closes. Planner dates, titles, original-message IDs and AI consent stay on this device, separated by mailbox. Only share the original ZIP, never your configured folder.

TROUBLESHOOTING
If Outlook cannot start the add-in, check that the service window is still open, verify the local help page above, then close and reopen the pane. For HTTP 401 or 402, verify the key or balance and restart the launcher. If trust did not apply, run bash Start_CampusBrief.command --trust in the extracted folder and follow the system prompt. Avoid bypassing a browser certificate warning.
Certificates expire after 90 days. Stop the service, remove the matching old certificate from the login keychain or Windows Current User trusted roots (compare the SHA-256 fingerprint with certs/ca.crt), move the certs folder outside the installation, and rerun the launcher.
To uninstall, remove CampusBrief Selection Brief from My add-ins, stop the service, remove its certificate as above, and delete the extracted folder.

UPGRADE FROM 5.2 OR 5.3
Stop the previous service before starting 5.4.1. To reuse your local certificate, copy the contents of the new kit into your existing installation folder and keep its certs folder. Use Start_CampusBrief.command and reopen the task pane. The footer should read CampusBrief 5.4.1. The add-in ID and localhost address are the same. If installing on a new computer, follow FIRST INSTALL.
