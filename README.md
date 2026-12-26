# Unlock Athelas, Iowan Old Style, Seravek and Superclarendon on a Mac

Dec 13, 2026 · mezameyo

## What this guide does

In about 15 minutes you can make Athelas, Iowan Old Style, Seravek and Superclarendon show up in Microsoft Word's font menu on a Mac. They'll show up in Pages and other apps too. Every Mac already has these four typefaces, but macOS hides them, and Word adds a second block of its own.

You'll run a short script that makes unlocked copies of the fonts in your personal Fonts folder. Then you'll clear Word's font cache. Apple's original files are never touched, and you can undo everything by deleting four files.

## Why the fonts are hidden

Two separate things keep these fonts out of Word. You have to fix both.

| Block | Where it lives | What it does | The fix |
| --- | --- | --- | --- |
| Apple's hidden flag | A small `meta` table inside each font file in /System/Library/Fonts/Supplemental | Tells macOS to keep the font out of every app's font menu. Existing documents that use the font still display correctly. | Make a copy with the `meta` table removed |
| Word's known-system-fonts list | `KnownSystemFonts.plist` inside the Word app | Word appears to ignore any copy outside the system folder of a font on this list and use only Apple's original, which is still hidden | Give each copy a new internal PostScript name, for example `Athelas-Regular` becomes `AthelasW-Regular` |

The family names you see in menus stay the same, so documents made on other computers with "Athelas" or "Seravek" still match. Fixing only the first block is enough for Pages, Keynote and most other apps, but not for Word.

Common advice online says to run Font Book's Validate and Resolve Duplicates, or to copy the fonts into /Library/Fonts. Neither removes these blocks. Resolve Duplicates can even switch off your unlocked copies, so skip it.

## Before you start

- **Time:** about 15 minutes, most of it a one-time download if your Mac doesn't have Python yet.
- **Admin rights:** not needed. Everything happens in your own user folders.
- **Terminal:** you'll paste a few commands into Terminal (Applications > Utilities > Terminal). Paste each block exactly as shown and press Return.
- **Tested on:** a Mac running macOS 27 with Microsoft Word 16.115, in December 2026. Other versions may store Word's cache somewhere else.
- **Licensing:** Apple licenses these fonts for use on your Mac. Make your own copies on each Mac with this guide rather than sharing the modified files with other people.

## Step 1: Set up Python and fontTools

The script uses fontTools, a free, widely used font library for Python. You'll install it in its own folder so it doesn't affect anything else on your Mac.

1. Open Terminal and check for Python:

   ```bash
   python3 --version
   ```

   If you see a version number such as `Python 3.9.6`, go on to the next step. If a window offers to install the command line developer tools, click **Install** and wait for it to finish. Then run the command again.
2. Create a private Python environment in a folder called `font-unlock` in your home folder, and install fontTools into it:

   ```bash
   python3 -m venv ~/font-unlock
   ~/font-unlock/bin/pip install fonttools
   ```

   The last line should say `Successfully installed fonttools-…`. A notice about a newer version of pip is normal and safe to ignore.

## Step 2: Make the unlocked copies

This step saves a short script and runs it. For each of the four fonts, the script reads Apple's original, removes the hidden flag, and adds a "W" to each internal PostScript name. It then saves the copy to your personal Fonts folder, \~/Library/Fonts. Paste this whole block into Terminal as one piece:

```bash
cat > ~/font-unlock/unlock_fonts.py <<'EOF'
import os, sys
from fontTools.ttLib import TTCollection

SOURCE = "/System/Library/Fonts/Supplemental"
FONTS = ["Athelas.ttc", "Iowan Old Style.ttc", "Seravek.ttc", "SuperClarendon.ttc"]
out_dir = os.path.expanduser(sys.argv[1] if len(sys.argv) > 1 else "~/Library/Fonts")
os.makedirs(out_dir, exist_ok=True)

for filename in FONTS:
    src = os.path.join(SOURCE, filename)
    dst = os.path.join(out_dir, filename)
    if not os.path.exists(src):
        print(f"SKIPPED  {filename}: not found in {SOURCE}")
        continue
    if os.path.exists(dst):
        print(f"SKIPPED  {filename}: already exists in {out_dir} (remove it first to redo)")
        continue
    collection = TTCollection(src)
    for font in collection.fonts:
        if "meta" in font:
            del font["meta"]              # remove Apple's hidden flag
        for record in font["name"].names:
            if record.nameID == 6:        # PostScript name
                head, sep, tail = record.toUnicode().partition("-")
                if not head.endswith("W"):
                    record.string = head + "W" + sep + tail
    collection.save(dst)
    print(f"CREATED  {dst}")
print("Done.")
EOF
~/font-unlock/bin/python ~/font-unlock/unlock_fonts.py
```

You should see four `CREATED` lines, one for each font, followed by `Done.` A `SKIPPED … already exists` line means that font's file is already in \~/Library/Fonts. If an older unlocked copy is there, delete it and run the last line again.

macOS picks up the new files right away. Pages and most other apps will list the fonts the next time you open them.

## Step 3: Clear Word's font cache

Word keeps its own list of installed fonts, and restarting the Mac doesn't refresh it. If Word looked for these fonts before you unlocked them, it saved "not found" and keeps believing it. Moving three cache files aside makes Word rebuild the list the next time it opens.

1. Save your work and quit Word completely with **Command-Q**. Closing its windows isn't enough.
2. Paste this block into Terminal. It moves the cache files into a backup folder on your Desktop and then reopens Word:

   ```bash
   W=~/Library/Containers/com.microsoft.Word/Data/Library
   mkdir -p ~/Desktop/Word-font-cache-backup
   mv "$W/Caches/Microsoft/fontLookupCacheFamily.plist" \
      "$W/Caches/Microsoft/fontLookupCacheGDI.plist" \
      "$W/Application Support/Microsoft/FontCache/systemfontmetadata.json" \
      ~/Desktop/Word-font-cache-backup/
   open -a "Microsoft Word"
   ```

   A `No such file or directory` message for one of the files is fine: that cache simply didn't exist yet.

Word takes a few extra seconds to open while it rebuilds the list. These caches live inside Word's app container, not in \~/Library/Caches. Deleting a `com.microsoft.Word` folder there, as some guides suggest, doesn't clear them.

## Step 4: Check that it worked

1. In Word, click the font name box on the Home tab and type `Athelas`. It should appear in the list along with its Bold and Italic styles. Try Seravek, Iowan Old Style and Superclarendon the same way.
2. Open a document that was made with one of these fonts on another computer. The text should now display in that font instead of a substitute.

If the menu still doesn't show them, this Terminal command confirms whether Word found the new copies. It prints a count, and any number above 0 means Word loaded them:

```bash
grep -c "AthelasW" ~/Library/Containers/com.microsoft.Word/Data/Library/Application\ Support/Microsoft/FontCache/systemfontmetadata.json
```

Once everything works, you can delete the `font-unlock` folder in your home folder and the `Word-font-cache-backup` folder on your Desktop. The fonts don't need either one.

## Troubleshooting and undoing it

| Situation | What to do |
| --- | --- |
| The fonts are in Pages but not in Word | Word was probably still running during Step 3. Quit it with Command-Q and run the Step 3 block again. |
| Font Book shows a duplicate warning for these fonts | That's expected: Apple's hidden originals and your copies both exist. Don't use Resolve Duplicates, because it may switch off your copies. |
| `python3` or `pip` gives an error in Step 1 | Install the command line developer tools by running `xcode-select --install`, then start Step 1 again. |
| After a macOS update | Your copies keep working. If the fonts disappear, delete the four files from \~/Library/Fonts and run Steps 2 and 3 again. If you've deleted the `font-unlock` folder, start from Step 1. |
| After a Word update | If the fonts disappear from Word only, run Step 3 again. |

**To undo everything:** in Finder, choose Go > Go to Folder, enter `~/Library/Fonts`, and move Athelas.ttc, Iowan Old Style.ttc, Seravek.ttc and SuperClarendon.ttc to the Trash. Then run Step 3 so Word forgets them. Apple's originals were never changed, so the fonts go back to being hidden.
