# Verify a download or build MoodleMeld

## Check a download

Windows may show “Unknown publisher” because the executable is unsigned. The Mac builds have no Apple Developer ID signature or notarisation. A checksum lets you confirm that your file is an exact copy of the one the project published on GitHub.

1. Open the release you downloaded. Under **Assets**, find the SHA-256 checksum beside the exact filename. The two Mac ZIPs have different checksums. [MoodleMeld releases](https://github.com/lairdgrouplancaster/MoodleMeld/releases)
2. Calculate the checksum of your download.

   - On **Windows**, open PowerShell in the folder containing the downloaded ZIP and run `(Get-FileHash -Algorithm SHA256 -LiteralPath .\MoodleMeld-Windows.zip).Hash`.
   - On a **Mac**, open Terminal, type `shasum -a 256` followed by a space, drag the downloaded ZIP into the window and press Return.

3. Compare all 64 characters with the value after `sha256:` on GitHub. Uppercase and lowercase letters are equivalent. If they differ, download the file again from that release and recheck it before opening it.

If macOS still asks for approval after you have verified the ZIP, follow [Apple’s guide to opening downloaded apps](https://support.apple.com/en-us/102445).

## Build from source

To build a published version, download **Source code (zip)** from its release page and follow the build instructions in that copy. If the release includes a `MoodleMeld-source-…zip` for your platform, it also contains the dependency sources, the package versions used for that download, and a `REBUILD.txt` guide. [MoodleMeld releases](https://github.com/lairdgrouplancaster/MoodleMeld/releases)

For this version, use 64-bit Python 3.11 with Tk. For the Mac release build, use the Python 3.11.9 universal2 installer and build on a Mac with the target chip. A local build can have a different checksum from the published download. [Python installers](https://www.python.org/downloads/release/python-3119/)

### Windows

Open PowerShell in the project folder containing `requirements.txt` and run these commands.

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r packaging/release-requirements.txt pytest
.\.venv\Scripts\python.exe -m pytest tests
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm packaging/windows.spec
```

Open `dist\MoodleMeld\MoodleMeld.exe` to use your build. The same build also creates `dist\MoodleMeld-Windows.zip` for distribution. To run the Python source directly, use `.\.venv\Scripts\python.exe -m moodlemeld` after the install step.

### Mac

Open Terminal in the project folder containing `requirements.txt` and run these commands.

```sh
python3.11 -m venv .venv
.venv/bin/python -m pip install -r packaging/release-requirements.txt pytest
.venv/bin/python -m pytest tests
.venv/bin/python -m PyInstaller --noconfirm packaging/macos.spec
```

Open `dist/MoodleMeld.app` to use your build. To run the Python source directly, use `.venv/bin/python -m moodlemeld` after the install step.

On Linux with Python 3.11 and Tk, use the same environment setup and install commands, then start the app with `.venv/bin/python -m moodlemeld`.

## Regenerate the README screenshots

On a Windows desktop, open PowerShell in the project folder. For a fresh checkout, create the virtual environment and install the pinned dependencies first:

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r packaging/release-requirements.txt
```

After changing the interface or marking sheets, run:

```powershell
.\.venv\Scripts\python.exe scripts/regenerate_screenshots.py
```

The script marks Bell’s work from the sample ZIP, exports his feedback and briefly opens MoodleMeld to capture the matching Windows dialog. Review `docs/images/marking-example.jpg` and `docs/images/moodlemeld-windows.png`, then commit the updated images. To change the example itself, edit the question names, marks or annotations in the [screenshot script](../scripts/regenerate_screenshots.py) and update the README walkthrough to match.

## Package a release

For a Windows release, create the matching source ZIP in the same environment immediately after building the app. Keep the collected `dist\MoodleMeld` folder in place for verification.

```powershell
.\.venv\Scripts\python.exe packaging/release_source.py --binary dist/MoodleMeld-Windows.zip --output dist/MoodleMeld-source-Windows.zip
```

For a Mac release, run the **Build Mac apps** workflow at the release tag. It builds and tests each Mac app and creates the matching source ZIP. Attach each desktop download and its source ZIP to the same GitHub release. [Mac build workflow](../.github/workflows/macos-build.yml)
