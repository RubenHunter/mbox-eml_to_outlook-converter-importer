# Testing the Outlook import

The import step is a beta until it has been checked with a real Outlook. The automatic tests
use the real Windows mail parser, but a fake Outlook. You can help by doing this test.

**You need:** Windows, classic Outlook (not the new Outlook app), and some Thunderbird mail or
`.eml` files. The test only adds a separate data file. It does not change your own mailbox.

## 1. Prepare

1. Download `ThunderbirdToOutlook-Windows.exe` from the
   [releases page](https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer/releases).
2. Open classic Outlook and wait until it has finished loading.
3. Start the downloaded app. If Windows warns you, choose **More info**, then **Run anyway**.
   Do not use "Run as administrator": Outlook and the app must run in the same way.

## 2. Import 25 mails

1. Choose your mail folder, choose **Look for mail**, pick one or two folders and **Convert**.
   Already have `.eml` files? Choose **I already have .eml files** instead.
2. Continue to Outlook, leave **Test with 25 mails** on, and choose **Import**.
3. Note any message under "need attention".

## 3. Check in Outlook

A new mailbox called **Thunderbird Archive** should appear in the sidebar. Open a few mails,
including one with an attachment, one with several recipients, and one with images or special
characters. Compare them with Thunderbird.

| # | Check | OK? |
|---|---|---|
| 1 | The new mailbox appears, with the right folder names | |
| 2 | Mails open as normal mails, not as posts or drafts | |
| 3 | The sender's name and address are right | |
| 4 | **To and Cc are right** (new, most likely to fail) | |
| 5 | **Date and time are the same as in Thunderbird** (new) | |
| 6 | Text, layout and characters such as é and € are right | |
| 7 | Attachments are there and open | |
| 8 | Mails are marked as read | |
| 9 | Reply on a mail fills in the right address (do not send it) | |
| 10 | Sorting by date in the mail list gives the right order | |

## 4. Check stopping and continuing

1. Run the test import again. It should import the **next** 25 mails, without duplicates.
2. Choose **Import everything**, press **Stop** after a while, then start it again. It should
   continue where it stopped.

## 5. Report the result

Open a [bug report](https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer/issues/new/choose)
with the numbers that failed, your Outlook version (**File → Office Account → About Outlook**)
and the text under **Details**. **Issues are public:** remove names, addresses and folder names.

## Clean up

In Outlook, right-click **Thunderbird Archive** and choose **Close**. Then delete
`Documents\Outlook Files\Thunderbird Archive.pst` and the folder with converted mail.
