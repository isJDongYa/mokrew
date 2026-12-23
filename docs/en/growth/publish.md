# Test and distribute

Test the exact artifact that users will install. Keep the source directory, release archive and verified digest together while developing.

## Iterate locally

After [creating your Growth](create.md), inspect the source directory with `mk growth inspect ./calendar --dev`. For a new mount, replace the digest with the reviewed value.

```sh
mk growth install ./calendar --dev --digest '<SHA-256>'
mk growth scan ./calendar
mk growth list
```

Rescan after changes. Compare the new digest and approve it again. For a staged install add `--inactive`. To change the selected version, supply `--replace '<current-digest>'` to the install or enable command. Check the active version before removing an older one.

## Prepare a release

1. Update the package and declaration versions. Include the entry point, runtime dependencies, resources, license and required notices. Exclude credentials, local data and private records. Symbolic links and special files are not supported.
2. Run `npm run growth -- verify ./calendar`, then `npm run growth -- pack ./calendar ./calendar-1.0.0.growth` using the actual version.
3. Verify the archive and test its actions in a clean workspace. Share the file, compatible Mokrew version, permissions and independent evidence for verifying its origin.

Review the license for any materials you redistribute. See `LICENSE` and `LICENSES` in the repository for the terms covering Mokrew.

## Diagnose an update

The runtime stores installed versions and selection state under `~/.mokrew/data/growths/` by default. `growth-lock.json` tracks permissions and pending changes. A failed activation can fall back to the previous working selection. Check the reason in Growth management. Restore any external data from your own backups.
