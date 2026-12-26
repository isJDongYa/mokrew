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

### 0.1.0 · 2026-12-26

- Chat with an agent, edit documents and write code in one workspace.
- Share a workspace with an authorized phone to continue conversations and approve agent actions.
- Improved Windows installation, removal and terminal output.
