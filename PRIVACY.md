# Privacy

This project runs locally on Windows. The project maintainers do not operate a
backend, collect analytics, or receive your WhatsApp messages, workbook data,
participant names, or saved images.

## Data read by the bot

The bot attaches to the locally installed WhatsApp Desktop app and reads only the
chat configured in `CHAT_NAME`. It may process message timestamps, visible text,
author metadata, captions, and rendered images needed for the tracking workflow.

Participant display names are learned locally and removed from exported remarks
where possible. Name filtering reduces accidental disclosure in the workbook but
is not a substitute for reviewing data before sharing it.

## Data stored locally

- The tracking workbook is written to the path configured in `EXCEL_FILE`.
- Rolling workbook backups are stored under
  `%LOCALAPPDATA%\whatsapp_bot\backups\`.
- Image-only messages may be saved under
  `%USERPROFILE%\Downloads\whatsapp_images\`.
- Images with captions are not downloaded; only the cleaned caption is recorded.

No workbook, backup, image, or `.env` file is included in this repository. These
paths are excluded by `.gitignore`.

## Network activity

The bot communicates with WhatsApp through the authenticated desktop application.
It exposes WhatsApp's WebView2 DevTools endpoint only on the local machine using
dedicated port `9333`. The launch flag is removed immediately after WhatsApp
starts so other WebView2 applications do not inherit it.

## Before sharing

Tracking workbooks and saved media can contain private or operational data. Do not
commit them to a public repository. Review generated remarks and remove any data
you are not authorized to disclose.
