# Thunderbird to Outlook

[![CI](https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer/actions/workflows/ci.yml)
[![Latest release](https://img.shields.io/github/v/release/RubenHunter/mbox-eml_to_outlook-converter-importer?include_prereleases)](https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

Move your Thunderbird mail, or any folder of `.eml` files, into classic Outlook. Free, and your
mail never leaves your computer.

![Choosing which folders to move](docs/screenshot.png)

> **Version 2 is a beta.** Converting is well tested. Importing into Outlook still needs to be
> checked with a real Outlook. [You can help with a short test.](docs/outlook-test.md) Always
> keep your Thunderbird mail until you have checked the result.

## Download

Get the file for your computer from the
[releases page](https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer/releases):

| | |
|---|---|
| Windows | `ThunderbirdToOutlook-Windows.exe` |
| macOS (Apple silicon) | `ThunderbirdToOutlook-macOS.zip` (converting only) |
| Linux | `ThunderbirdToOutlook-Linux.tar.gz` (converting only) |

Open it, and the app appears in your browser.

The apps are not signed, because certificates cost money. Your computer will warn you the
first time. On Windows, choose **More info**, then **Run anyway**. On macOS, open
**System Settings → Privacy & Security** and choose **Open Anyway**. You can check a
download against `SHA256SUMS.txt` in the release.

## Use it

1. Close Thunderbird and start the app. It looks for your mail by itself.
2. Choose the folders to move, and convert them. Your Thunderbird mail is only read.
3. On Windows, continue to Outlook. Start with the test of 25 mails and check the result.
4. Import the rest. Mail that is already imported is skipped, so you can stop at any time.

The mail arrives in a new Outlook data file, separate from your own mailbox.

**Is Thunderbird on another computer?** Convert there, copy the folder with converted mail to
the Windows computer, and choose **I already have .eml files**.

**You need classic Outlook for Windows.** The new Outlook app, Outlook for Mac and
Outlook on the web cannot be controlled by other programs. If Windows has a "New Outlook"
switch at the top right of Outlook, turn it off.

## Good to know

- Imported mail is marked as read. Stars, tags and the replied mark are not copied.
- Images inside the text of a mail may show up as missing.
- Thunderbird's "maildir" storage is not supported. Almost everybody uses the standard, mbox.
- Very large mailboxes take hours. The app keeps the computer awake. If Outlook becomes slow,
  press **Stop**, restart Outlook and continue.

| Problem | Solution |
|---|---|
| Classic Outlook did not start | Open Outlook yourself first. Do not start the app or Outlook as administrator. |
| "A program is trying to access e-mail" | Outlook shows this when your virus scanner is out of date. Update it, or allow access. |
| No Thunderbird mail found | In Thunderbird, open **Help → Troubleshooting Information → Profile Folder**, then look in `Mail` or `ImapMail`. |

## Command line

With Python 3.10 or newer:

```bash
pip install git+https://github.com/RubenHunter/mbox-eml_to_outlook-converter-importer.git@main

thunderbird-to-outlook                                  # the app
mbox-to-eml "path/to/Local Folders" converted
eml-to-outlook converted --limit 25                     # Windows only
```

## How it works

Outlook cannot create received mail directly. The import script creates a `PostItem`, which
works in every folder, and changes its `MessageClass` to `IPM.Note`, which turns it into a
normal mail. Windows' own mail parser (CDO) reads the `.eml` file. See
[`import_eml.ps1`](src/thunderbird_to_outlook/import_eml.ps1), which also works on its own.

## Contributing

Ideas, bug reports and pull requests are welcome: see [CONTRIBUTING.md](CONTRIBUTING.md).

This project is not affiliated with Mozilla or Microsoft.
