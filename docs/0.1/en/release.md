# Mokrew 0.1

Mokrew 0.1 brings agent conversations, document editing and coding tools into one workspace on macOS, Windows and Linux.

## Choosing an installer

- On macOS, open **About This Mac**. Choose the ARM64 disk image for an Apple chip or the x64 disk image for an Intel processor. Open the DMG and drag Mokrew to Applications.
- On Windows, run the x64 installer and open Mokrew from the Start menu.
- On Debian or Ubuntu, run `dpkg --print-architecture`. Choose the x64 package for `amd64` or the ARM64 package for `arm64`. Open the DEB file in your software installer.

## First launch

Choose your language, theme and default workspace. Start with a folder for practice files. Each new conversation belongs to the workspace where you start it.

To use an agent, connect a model provider and test the connection in Settings. Signing in to Mokrew alone does not connect a model.

## Before editing documents

Compatibility testing for DOCX, XLSX, PPTX and PDF is ongoing. Work on a copy and keep the original and any linked files. Before replacing the original, reopen the saved copy in the application that created it and check the layout, formulas and charts.

## Verifying the download

Compare the SHA-256 digest of the installer with the value shown for your platform below. The GitHub release also includes `SHA256SUMS`. If the values differ, discard the file and download it again.

## Release history

### 0.1.1 · 2026-12-26

- Fixed Windows installation and removal issues caused by locked files. Terminal output no longer includes shell prompts.
- Share a workspace with an authorized Mokrew Go device to continue conversations and approve agent actions from your phone.
- Sign in with your email and password on the Mokrew website and open password settings from the app.

### 0.1.0 · 2026-12-25

- Initial release of the desktop app, command line and terminal workspace.
- Edit DOCX, XLSX, PPTX and PDF files with an agent.
