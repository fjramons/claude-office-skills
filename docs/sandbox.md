# Flatpak sandbox

On Linux the ArtCraft apps, OnlyOffice and LibreOffice are usually Flatpaks. A Flatpak app only
sees the folders it was granted, and that applies to its CLI and MCP server too.

## What to grant

Grant each ArtCraft app the folders where your documents live (once):

```bash
for a in wordcraft gridcraft deckcraft pdfcraft; do flatpak override --user --filesystem=home ai.storyteller.$a; done
```

Add `--filesystem=/path/to/folder` for folders outside your home. The same can be done in
**Flatseal**: app → *Filesystem* → *Other files*.

`env_detect` lists what each app can see (`filesystems`), and `mcp-launch` warns when a folder is
not visible.

## Traps

- **`/tmp` is private** inside every Flatpak: a file written to `/tmp` by Claude is invisible to
  the app, and the other way round. The scripts never use `/tmp` for files an app must open.
- **Symlinks that leave a granted folder dangle.** If `~/Sync` is a link to `/mnt/disk/Sync`,
  granting `home` is not enough: grant `/mnt/disk/Sync` too.
- **MCP roots must exist** before the server starts; `mcp-launch` creates `OFFICE_WORK_DIR`.
- **OnlyOffice's converter (x2t) inside the Flatpak** must be given a font folder; without one
  it picks sandbox fonts with a wrong glyph mapping (broken accents). The right one is OnlyOffice's
  own font index folder (`~/.var/app/org.onlyoffice.desktopeditors/data/onlyoffice/desktopeditors/data/fonts`),
  which covers system, `/usr/local` and user fonts; `/run/host/fonts` covers only `/usr/share/fonts`.
  `env_detect` picks it and `oo_render` uses it. A newly installed font appears there once
  OnlyOffice has been opened.
- **LibreOffice Flatpak** has no `soffice` in the host `PATH`. `scripts/soffice` runs whichever
  LibreOffice exists. If other tools (for example the built-in docx/xlsx/pptx skills) need
  `soffice`, **copy** it (a link would break when the plugin updates):
  `install -m 755 <plugin>/scripts/soffice ~/.local/bin/soffice`.
