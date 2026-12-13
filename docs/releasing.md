# Releasing

Cutting a release is building the binary for each target, packing it with the
README and the licence, and attaching the archives to a GitHub Release. The
ordinary path is `.github/workflows/release.yml`, started by hand once the tag
is pushed. The builds can also be done on the machines themselves, below, for
when the runners are not to hand.

This is adapted from xlsplice's `docs/releasing.md` at 6441d14, as the
workflow is from its `release.yml`. It is written down so that a release cut
six months from now is the same shape as the first.

## What an archive holds

One directory named for the version and target, holding the binary,
`README.md` and `LICENSE`. vbasplice has no skill file; the README is its
manual.

| Target                     | Archive                                            |
|----------------------------|----------------------------------------------------|
| `aarch64-apple-darwin`     | `vbasplice-vX.Y.Z-aarch64-apple-darwin.tar.gz`     |
| `x86_64-pc-windows-msvc`   | `vbasplice-vX.Y.Z-x86_64-pc-windows-msvc.zip`      |
| `x86_64-unknown-linux-gnu` | `vbasplice-vX.Y.Z-x86_64-unknown-linux-gnu.tar.gz` |

## The steps

1. **The version in `Cargo.toml` is the version being released.** The tag is
   that version with a `v` in front: `version = "0.1.0"` is tagged `v0.1.0`.
   To change it, open a pull request that changes it, runs `cargo check` so
   that `Cargo.lock` follows, and commits both together: every build uses
   `--locked`, which fails if the two disagree. The first release, v0.1.0,
   needs no such pull request, because `Cargo.toml` already says `0.1.0` and
   nothing has been released before it.

2. **The suite is green on `master`.** CI runs `cargo test` on every push. A
   release is also the moment the survey (`tests/survey.rs`, in the README's
   Testing) is worth running fresh on each Excel, by hand, on the owner's
   machines.

3. **Tag the merge commit on `master`, annotated, and push the tag.**

   ```
   git fetch origin && git checkout origin/master
   git tag -a v0.1.0 -m "vbasplice v0.1.0"
   git push origin v0.1.0
   ```

   **Pushing the tag is the one step that cannot be taken back, and it is the
   owner's.** A tag once fetched by anyone stays theirs, so it is never moved
   or reused: a bad release is followed by the next version, not by a tag
   pushed again. An agent prepares everything up to here and stops. No
   workflow runs when the tag is pushed.

4. **Start the workflow.** From the Actions tab, or:

   ```
   gh workflow run release.yml -f tag=v0.1.0 -f platforms=all
   ```

   `platforms` is `all`, the three targets above, or `linux`. The workflow
   checks out the tag, so every binary is a build of the one commit the tag
   names, and refuses to build if the tag and `Cargo.toml` disagree. It
   creates the release as a draft if there is none, and uploads to the release
   if there is one, replacing an archive of the same name. So it builds the
   whole release, or one platform again.

5. **Read the release notes, then publish.** The draft's notes are generated
   from the pull requests merged since the last release. Before publishing,
   read them, and edit out anything that names an employer, a client, a
   colleague or a template, or anything a VBA project carries: a project or
   module name, a sheet name, a reference's path, a user or machine name, an
   e-mail address, or a string from a module's source (`CLAUDE.md`). Counts,
   never names. Then:

   ```
   gh release edit v0.1.0 --draft=false
   ```

   A published release, and its notes, are public at once.

## Afterwards

- Download one archive from the releases page, unpack it, and run
  `vbasplice version`: it says the version being released. A release nobody
  has installed is a release nobody has tested.
- On macOS, a binary fetched through a browser is quarantined and one fetched
  with `gh` or `curl` is not. If Gatekeeper objects, clear it with
  `xattr -d com.apple.quarantine ./vbasplice`.

## By hand, when the runners are not to hand

After step 3, each machine checks out the tag and builds the same archive. On
the Mac:

```
git fetch --tags && git checkout v0.1.0
cargo build --release --locked

name=vbasplice-v0.1.0-aarch64-apple-darwin
mkdir -p "staging/$name"
cp target/release/vbasplice README.md LICENSE "staging/$name/"
tar -C staging -czf "$name.tar.gz" "$name"

./staging/$name/vbasplice version    # says the version being released
```

On Windows, in PowerShell from the root of a checkout, with a Rust toolchain
(`winget install --id Rustlang.Rustup`, then a fresh terminal):

```powershell
git fetch --tags
git checkout v0.1.0
cargo build --release --locked

$name = "vbasplice-v0.1.0-x86_64-pc-windows-msvc"
New-Item -ItemType Directory -Force -Path "staging\$name" | Out-Null
Copy-Item target\release\vbasplice.exe, README.md, LICENSE "staging\$name\"
Compress-Archive -Path "staging\$name" -DestinationPath "$name.zip" -Force

& "staging\$name\vbasplice.exe" version
```

Then, with the archives on one machine, create the draft, and go on from
step 5:

```
gh release create v0.1.0 --draft --verify-tag --title "v0.1.0" --generate-notes vbasplice-v0.1.0-*
```

An archive for a release that already exists is added with
`gh release upload v0.1.0 <archive>`.
