# CampusBrief installation

This repository contains the English Outlook add-in, its local service, tests, evaluation scripts and presentation files. Private evaluation emails are not included. The 30 November 2026 update includes the Outlook selection and missing-timestamp repair described in README.md.

## Task for an installation assistant

Help the owner install this package on their own computer and Outlook account. Read this file, `README.txt`, and `Start_CampusBrief.command` before taking action. Work from this extracted directory; do not use paths, keys, certificates or mailbox permissions from another person's computer.

Keep the application and documentation in English. Use the owner's preferred language for conversation. Installation does not require modifying application source or deploying a website.

## 1. Check prerequisites

- Identify the operating system. The launcher supports macOS and Windows through Git Bash. The prior end-to-end evidence is from Mac and Chrome; a Windows installation still needs verification on the owner's machine. Do not treat Linux, mobile or every Outlook client as supported by this package.
- Confirm this folder contains `server.mjs`, `web/`, `tools/`, `Start_CampusBrief.command`, and `CampusBrief-Selection-Brief-EN.xml`.
- Check `node --version` and that OpenSSL is available. The launcher requires Node.js 20 or newer. For a new runtime installation, use a currently supported LTS release from https://nodejs.org/. Windows also needs Git Bash from https://git-scm.com/downloads/win. No `npm install` is necessary.
- Use a private local folder, not the inside of an unopened ZIP. Preserve any existing installation and its local data rather than overwriting it without checking.
- Check whether port 3444 already serves this owner's CampusBrief installation. Reuse a verified running instance when appropriate. Do not stop unidentified processes or change the port without also updating the manifest and origin configuration.

## 2. Start the local service

On macOS, use a visible Terminal window. Type `bash` followed by a space, drag `Start_CampusBrief.command` into the window, and press Return. Alternatively, run this command from the extracted directory:

```sh
bash Start_CampusBrief.command
```

On Windows, open Git Bash in this directory and run the same command.

At first startup, the launcher generates a local HTTPS certificate and asks whether to trust it in the current user account. Explain the proposed certificate trust change and let the owner approve it and complete any system dialog. Do not disable browser certificate checks, change unrelated security settings or copy another person's certificate files.

The owner needs their own usable, funded DeepSeek API key. The launcher accepts an existing `DEEPSEEK_API_KEY` or `CAMPUSBRIEF_DEEPSEEK_API_KEY` environment variable, or asks for the key in a hidden prompt. If checking environment configuration, report only whether a variable exists, never its value.

Let the owner type the key in the local hidden prompt. Do not ask them to paste it into chat, put it in command arguments, print it, save it in project files, or capture it in screenshots. If your tools cannot support private interactive entry, leave a visible terminal for the owner and continue after entry. The supplied launcher does not persist the key.

Keep the service window running. Verify the startup message points to `https://localhost:3444`. When installing via an agent-managed process, ensure it remains available after the assistant finishes; otherwise use the owner's visible terminal.

## 3. Verify local HTTPS

In the same computer and browser that will run Outlook, open:

https://localhost:3444/help.html

The expected heading is **CampusBrief is ready**, without a certificate warning. This proves only that the page can load. It does not prove the API key has credit, Outlook can read a selection, or an AI brief has been generated.

If loading fails, inspect the local service and certificate errors. Follow the existing README troubleshooting steps. Do not bypass a warning and call setup successful.

## 4. Install the Outlook add-in

1. Let the owner sign in to their own school Outlook account. They handle passwords, multi-factor authentication and account selection.
2. In that browser, open https://aka.ms/olksideload.
3. Choose **My add-ins > Custom Addins > Add a custom add-in > Add from File**. Menu placement may vary.
4. Select `CampusBrief-Selection-Brief-EN.xml` from this directory. Upload the XML, not the ZIP or launcher.
5. Explain and let the owner approve the requested **ReadWriteMailbox** permission. This permission is broader than the current application's selected-message reading behavior. The manifest requires Mailbox API 1.15.
6. If custom installation is unavailable or blocked by organizational policy, preserve the exact error and report the limitation. Do not bypass tenant controls or claim that a local key removes the restriction.

Reference: https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing

## 5. Verify one actual brief

The owner chooses 1-10 individual messages suitable for this test. Switch from grouped conversations if necessary. They do not need to download email files.

Open **CampusBrief Selection Brief** from Outlook's selected-message actions or Apps menu. Confirm that the pane connects to Outlook and shows the selected messages. The existing footer version remains 5.4.1; the repair is identified by the 30 November 2026 update in README.md.

Before enabling AI, explain that selected subjects, available message timestamps and up to 3,000 body characters per message will be sent to DeepSeek, charged to the owner's key. No attachments are read. Obtain the owner's agreement for this transfer; then use **Allow and generate AI brief**.

Confirm an actual brief appears, including an overview and one card per selected source across Notifications, Activities, Assignments and Personal. Check that an original-message link points to the matching email. The helper page, a cached display or a UI preview alone does not establish successful fresh generation.

Do not register for activities, send/delete emails, or add planner items merely to complete installation. Any optional functional action must reflect the owner's intention.

## 6. Explain daily use and report the outcome

- Start the local service before opening CampusBrief, and keep its terminal open.
- Select 1-10 emails in Outlook and open the add-in. This release does not automatically select the newest ten inbox messages.
- After changing the selection, choose **Refresh**. The same selection may reuse an in-memory brief. **Turn off automatic AI** disables automatic generation.
- Registration buttons open the original invitation; they do not submit a signup. Calendar additions go to CampusBrief's embedded planner, not Outlook Calendar. Saved planner entries stay in the current browser/device for this mailbox.
- Close the service with Ctrl+C when finished. Run the launcher again after restarting the computer. Reinstalling the Outlook XML every day is unnecessary.

Conclude with a short checklist distinguishing: runtime ready; local HTTPS verified; Outlook add-in installed; API configured; actual AI brief verified. For anything unverified, say what remains and the exact observed error. Include the installation folder and how to restart. Do not claim success based only on a running server.

Redistribute a clean download of the repository. Do not share a configured folder containing certificates or personal information.
