# MoodleMeld

Mark a whole Moodle assignment in one PDF and return the annotated files to their original student folders. Choose annotation-only marking to give feedback directly on the pages. For scored assignments, MoodleMeld also adds a marking sheet after each student's work and collects the scores in a spreadsheet.

**Download MoodleMeld** · [Windows (64-bit)](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest/download/MoodleMeld.exe) · [Mac (Apple silicon)](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest/download/MoodleMeld-macOS-Apple-Silicon.zip) · [Mac (Intel)](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest/download/MoodleMeld-macOS-Intel.zip) · [Release notes](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest)

The desktop downloads include Python and process your files locally. On Windows, [verify the download](#verify-the-windows-download), then double-click `MoodleMeld.exe`.

On a Mac, choose the ZIP for the chip listed under **Apple menu → About This Mac**. Unzip it, drag **MoodleMeld** to Applications and open it. These builds are distributed without Apple Developer ID signing or notarization. To verify the ZIP, run `shasum -a 256` in Terminal followed by a space and the path to the ZIP. Compare the result with the checksum for that exact asset on the release page. If macOS asks for approval, see [Apple’s guide to opening downloaded apps](https://support.apple.com/en-us/102445). You can also [run from source](#run-from-source).

![MoodleMeld on Windows after saving feedback for two submissions. The left pane shows Q1 worth 10 and Q2 worth 5. The status line offers View details and Open output folder.](docs/images/moodlemeld-windows.png)

## Mark with annotations only

Drop the Moodle submissions ZIP or folder on the left, tick **Annotation-only marking** and click **Meld…**. The PDF contains a clickable cover and the submissions. Write, highlight or comment directly on the pages in your PDF editor and save the marked copy.

Drop that copy on the right and click **Unmeld…**. MoodleMeld reads the mode from the PDF and returns each annotated file in its student's folder. Leave **Zip unmelded folder** ticked for a Moodle upload ZIP. If you select **Show marker initials**, your initials appear on the first page of each returned file. This mode skips marking sheets, score review and the marks spreadsheet.

## Mark an assignment with scores

1. **Get the submissions.** In Moodle, download all submissions with one folder per student. Keep the ZIP as downloaded, or use its extracted folder. To try the workflow with sample PDFs, [download the sample ZIP](https://raw.githubusercontent.com/lairdgrouplancaster/MoodleMeld/main/Sample%20data.zip).
2. **Meld.** Drop the ZIP onto the left side of MoodleMeld, or click there to browse. For this example, set **Q1** to **10** and **Q2** to **5**. You can rename questions or use **+** to add another. Leave **Show student numbers** ticked to include the Moodle number on each marking sheet, or untick it to hide the number. Click **Meld…** and save the PDF as `Assignment 1 marking.pdf`.
3. **Mark the PDF.** Open it in Adobe Acrobat Reader on Windows or Preview on iPad. Select a submission on the cover to jump to its first page. You can also open the PDF's bookmarks and choose a submission there. Each submission has one bookmark, even if it contains several files. Annotate the work as usual. On the first student's marking sheet, enter **7** for Q1 and **4** for Q2, then type “Show the units in your final answer” in **Feedback**. Complete each student's sheet and save an editable copy as `Assignment 1 marked.pdf`. On iPad, use Form Fill for the boxes and Markup for handwritten annotations.
4. **Unmeld.** Drop the saved PDF onto the right side. Leave **Zip unmelded folder** ticked for Moodle. To sign the returned marking sheets, tick **Show marker initials** and enter your initials. Click **Unmeld…**, confirm any scores the app flags, and choose where to create the feedback folder.

Open the first student's returned PDF. Its final marking sheet shows **7/10**, **4/5**, **11/15** in total, and your written feedback. If a student submitted several PDFs, each gets a copy of that student's sheet.

## Return the feedback

| Output | What to do with it |
| --- | --- |
| `Feedback.zip` | Upload this ZIP to the **same Moodle assignment** using **Upload multiple feedback files in a zip**. Check the student and file matches in Moodle's preview, then confirm. |
| `Feedback/` | Open a student's folder here to inspect the individual PDFs before returning them. |
| `Marks.xlsx` (scored assignments) | Keep this as your marks record. Each row contains **First name**, **Last name**, **ID number**, the question scores, the total and the original Moodle submission folder. The ID comes from the Moodle folder name. |

The ZIP contains just the student folders and feedback PDFs. Record the grades in Moodle separately. For the bulk-upload steps, see [Moodle's assignment grading guide](https://docs.moodle.org/501/en/Assignment_grading_%28tutorial%29).

## Progress and warnings

Before melding, MoodleMeld checks the folders in your download. If any are empty or contain only non-PDF files, it lists the folders that would be skipped. It also lists non-PDF files beside an eligible PDF. Check the details, then choose whether to meld the listed submissions or cancel and correct the download. These counts describe the download itself. MoodleMeld has no course roster to compare it with.

During marking-file creation and feedback export, the status line shows the current operation and the progress bar tracks submissions or pages. When the operation finishes, **Open output folder** takes you to the result. **View details** reopens any warnings, including folders whose names could not be parsed for the student details. Those PDFs still return to their original folders.

If unmelding finds a missing, duplicated or unreadable page code, it stops before saving feedback. The error identifies the affected page or submission where possible. Missing or invalid scores open the marking-sheet review as usual.

## Marking options

- **Replace an earlier meld.** Click **Meld…**, choose the existing marking PDF and confirm replacement in the Save dialog. This creates a fresh packet from the submissions. Save a separate copy first if you want to keep annotations or scores from the earlier PDF.
- **Student details.** The marking PDF shows student numbers alongside submission references such as `S001` by default. Untick **Show student numbers** to hide the numbers. **Show student names** and **Show student numbers** independently add the chosen details to the cover, page headers and marking sheets. Students' own work may also contain their details.
- **Page codes.** Keep the cover, marking sheets and small printed codes intact. They let MoodleMeld match the pages to the original folders using the marked PDF alone, even after pages are reordered. The codes contain packet data and have no web address. The cover codes include original folder and file names, so keep the combined PDF with the marker.
- **Score checks.** Each field shows its maximum. If a score is missing, out of range, or unreadable after an editor flattens the form, MoodleMeld displays the sheet for review before exporting. Saving the editable PDF also preserves feedback that extends beyond the visible text box.
- **Input limits.** Use one folder per student with up to nine submitted PDFs per folder and up to twelve questions. Submission pages are scaled to A4 width and keep their original proportions.

## Verify the Windows download

MoodleMeld's Windows releases are unsigned. Windows may display “Unknown publisher”. You can check that your downloaded file matches the exact copy published by this GitHub repository.

1. Find the release you downloaded and note its tag (for example, `v1.1.0`). If you're unsure which release you have, download `MoodleMeld.exe` from the release you want to check. [MoodleMeld releases](https://github.com/lairdgrouplancaster/MoodleMeld/releases)
2. Open PowerShell in the folder containing `MoodleMeld.exe`. Paste the following block and enter the tag when prompted. It compares the file's SHA-256 checksum with GitHub's checksum for that release.

```powershell
& {
    $tag = Read-Host 'Enter the MoodleMeld release tag'
    $url = "https://api.github.com/repos/lairdgrouplancaster/MoodleMeld/releases/tags/$tag"
    $release = Invoke-RestMethod -Uri $url -ErrorAction Stop
    $asset = $release.assets | Where-Object name -eq 'MoodleMeld.exe'
    $hash = (Get-FileHash -LiteralPath .\MoodleMeld.exe -Algorithm SHA256 -ErrorAction Stop).Hash
    if ($asset.digest -ne "sha256:$hash") { throw "Could not verify MoodleMeld.exe for $tag." }
    "Verified: MoodleMeld.exe matches the official $tag download."
}
```

A match confirms that you have the bytes published in that release. This check relies on your trust in the GitHub repository. If verification fails, check the tag and download a fresh copy before running the file.

## Run from source

1. Choose your version and download **Source code (zip)** under **Assets** on its [GitHub release page](https://github.com/lairdgrouplancaster/MoodleMeld/releases).
2. Extract the ZIP. Open PowerShell in the extracted folder containing `MarkingPrototype.py`.
3. With 64-bit Python 3.11 and Tk installed on Windows, run these commands to create a virtual environment, install the project's dependencies, and start MoodleMeld.

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r prototype/requirements.txt
.\.venv\Scripts\python.exe MarkingPrototype.py
```

On macOS or Linux with Python 3.11 and Tk installed, create the environment with `python3.11 -m venv .venv` and use `.venv/bin/python` for the remaining Python commands.

### Rebuild the Windows executable

After setting up the environment above, close MoodleMeld. From the same PowerShell window, run the tests and build the app.

```powershell
.\.venv\Scripts\python.exe -m pip install pytest pyinstaller
.\.venv\Scripts\python.exe -m pytest tests
.\.venv\Scripts\python.exe -m PyInstaller --noconfirm --onefile --windowed --name MoodleMeld --icon MoodleMeld.ico --version-file packaging/windows-version.txt --collect-all tkinterdnd2 MarkingPrototype.py
```

Open `dist\MoodleMeld.exe` to run your build. Python, PyInstaller and dependency versions can affect the generated executable, so your build's checksum may differ from the published download.

### Rebuild the Mac app

On the Mac you want to build for, use the virtual environment from the source instructions above. In Terminal, run the following commands from the repository root.

```sh
.venv/bin/python -m pip install pytest 'pyinstaller>=6.16,<7'
.venv/bin/python -m pytest tests
.venv/bin/python -m PyInstaller --noconfirm packaging/macos.spec
open dist/MoodleMeld.app
```
