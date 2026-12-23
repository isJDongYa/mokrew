# Install and manage extensions

Growth is Mokrew’s extension system. Install third-party tools, views or adapters from **Management Center → Growth**. Check the active host first. With SSH, installation and any required restart happen on the remote computer.

## Review a candidate

Choose a `.growth` file, a directory or a direct HTTPS download URL. The URL must not contain credentials, query parameters or a fragment. Redirects are not followed. A directory scan checks packages and immediate subdirectories containing `growth.json`.

Inspect the ID, version, dependencies, permissions and SHA-256 evidence. Check the source and digest independently. The package declares the author name. Inspecting a candidate does not run its entry point.

## Install and activate

Choose install only to stage a version without activating it. Enable it after reviewing access. Only one version of an ID can be selected at a time. Installed older versions can be selected again.

Dynamic changes take effect when dependencies permit. If a change is pending, quit the runtime completely and restart it. Reopening a window while the service is still running is insufficient.

## Update or remove

Rescan the registered development directories when source changes. A changed digest requires fresh review. Disable a version before uninstalling it. Resolve required dependents first. Uninstalling a development mount keeps the source directory. See [testing and distribution](publish.md) for replacement and recovery.
