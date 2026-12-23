# Changelog

## 2.0.0b1

Beta: the import step has not been tested with a real Outlook yet. Start with the built-in
test of 25 mails, and keep your Thunderbird mail.

### New

- An app with a browser UI. No more editing paths inside scripts.
- Downloads for Windows, macOS and Linux that do not need Python.
- Finds your Thunderbird mail by itself, and lets you choose which folders to move.
- Creates the Outlook data file for you.
- Can be stopped and started again: mail that was already imported is skipped.
- To, Cc and Bcc are imported, and the original sent date is used with its time zone.
- The computer stays awake during the import, so `Keep-Awake.ps1` is gone.

### Fixed

- Mail that you deleted in Thunderbird came back.
- One damaged mail stopped the conversion of the rest of its folder.
- A line starting with "From " could cut a mail in two.
- Settings files became empty folders in Outlook.
- The sender's name and address were both set to the full `Name <address>` text.
- Problems with dates, senders and attachments were hidden. They are now listed.
- Temporary copies of mail were written to a folder that every user of the computer can read.

### Changed

- `convert_mbox_to_eml.py` is now `mbox-to-eml`, and `Import-ThunderbirdToOutlook.ps1` is now
  `eml-to-outlook`. Python 3.10 or newer is required for the command line.

## 1.0.0

- First version.
