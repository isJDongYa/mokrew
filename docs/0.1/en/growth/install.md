# Install and manage extensions

Growth extensions add agent tools, workbench panels or model protocols. If you have an idea, [create one in a chat](create.md). If you already have an extension, check whether it is a project folder or a packaged file.

## Ask an agent to inspect and install a workspace extension

Put the extension folder containing `growth.json` in the active workspace. Type `/growth` to select the built-in skill and `@@` to select the folder. Use a model with tool support and set permissions to **Approval**.

```text
Inspect the referenced extension folder in read-only mode. Explain its purpose, source, permissions and whether it would replace an existing version. Do not run any of its programs during inspection.
Wait for my confirmation, then request installation and activation. Check the version that loads and test it with non-personal sample input.
```

Confirm the source and permissions before approving. An agent can inspect declarations and code. You still need to establish whether you trust the publisher. For a `.growth` package or a download URL, use the manual options below.

## Check the source and access

- **Host and folder.** Check the connected host at the lower left. Over SSH, installation takes place on the remote runtime. Select only the extension folder to keep unrelated files out.
- **Name, version and digest.** The digest identifies the exact contents. For a third-party extension, get the publisher’s SHA-256 digest through a trusted channel and compare every character. Authors supply the publisher name inside a package themselves.
- **Permissions.** Check directories, network destinations and programs against the purpose. In-process extensions can access host files, network and account data. Grant that access only to trusted code. See [Isolation and permissions](permissions.md).

## Choose an installation source manually

Open **Management center → Growth manager**. Inspecting or scanning lists candidates for your review.

| Source | How to select it |
| --- | --- |
| A `.growth` package | Choose **Package**, select the file and inspect it. |
| An unpacked project | Choose **Install folder** and select the folder containing `growth.json`. |
| A download link | Choose **Install URL** and paste a direct HTTPS URL without credentials, a query or a fragment. Redirects are unsupported. |
| Several extensions in one directory | Choose **Scan folder**, select their parent and check each candidate. |
| A project you want to debug in place | Choose **Development**. Read about [testing in place](publish.md) first. |

After checking the details, choose **Install and enable** or **Install only** to keep the version for later. If the button asks for approval, inspect the permissions even for installation alone.

## Tell whether the change is active

| Status | What it means |
| --- | --- |
| Enabled or running | Ask the agent to call the tool. If the extension provides a panel, open its view from the entry. |
| Pending enable or Pending disable | The selection is saved. The runtime will switch on restart. During an update, the current version still runs. |
| Disabled | Choose **Enable** to use it or uninstall it if no longer needed. |

When the desktop app started the local runtime, a restart prompt offers **Restart now** and **Later**. Return here and choose **Restart to apply extensions** when ready. For any other runtime, restart it from the original launcher. Reloading a web page or reconnecting over SSH leaves the remote service running.

An installation started by an agent resumes verification after restart. For a manual installation, try the extension or ask “Check which version actually loaded and list the available tools and startup errors.”

## Update, switch back or uninstall

Mokrew watches workspace extensions installed by an agent and enabled development folders for changes. When notified, open **Growth manager → Review development update** and inspect the changes before approving. For regular packages, use **Check update** to inspect the source.

Watch for a replacement notice. Only one version of an ID can be selected at a time. If startup fails, check the error and the version actually running. If the previous working version is still listed, select it and choose **Enable**. Switching versions leaves earlier file edits in place, so back up data first.

To remove an extension, disable it and wait for **Disabled** before uninstalling. Resolve dependencies from other extensions first. Uninstalling a development folder keeps its source files.
