# MoodleMeld

Mark a whole Moodle assignment in one PDF. MoodleMeld puts a marking sheet after each student's work, then returns the annotated PDFs to their original student folders and collects the scores in a spreadsheet.

**[Download MoodleMeld for Windows (64-bit)](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest/download/MoodleMeld.exe)** · [Release notes](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest)

Double-click `MoodleMeld.exe` to start. It includes Python and processes the files on your computer.

![MoodleMeld on Windows. The left side shows Assignment 1.zip with student numbers enabled, Q1 worth 10 and Q2 worth 5. The right side shows the marked PDF ready to unmeld, with ZIP export selected.](docs/images/moodlemeld-windows.png)

## Mark your first assignment

1. **Get the submissions.** In Moodle, download all submissions with one folder per student. Keep the ZIP as downloaded, or use its extracted folder. To try the workflow with sample PDFs, [download the sample ZIP](https://raw.githubusercontent.com/lairdgrouplancaster/MoodleMeld/main/Sample%20data.zip).
2. **Meld.** Drop the ZIP onto the left side of MoodleMeld, or click there to browse. For this example, set **Q1** to **10** and **Q2** to **5**. You can rename questions or use **+** to add another. Leave **Show student numbers** ticked to include the Moodle number on each marking sheet, or untick it to hide the number. Click **Meld…** and save the PDF as `Assignment 1 marking.pdf`.
3. **Mark the PDF.** Open it in Adobe Acrobat Reader on Windows or Preview on iPad. Annotate the work as usual. On the first student's marking sheet, enter **7** for Q1 and **4** for Q2, then type “Show the units in your final answer” in **Feedback**. Complete each student's sheet and save an editable copy as `Assignment 1 marked.pdf`. On iPad, use Form Fill for the boxes and Markup for handwritten annotations.
4. **Unmeld.** Drop the saved PDF onto the right side. Leave **Zip unmelded folder** ticked for Moodle. To sign the returned marking sheets, tick **Show marker initials** and enter your initials. Click **Unmeld…**, confirm any scores the app flags, and choose where to create the feedback folder.

Open the first student's returned PDF. Its final marking sheet shows **7/10**, **4/5**, **11/15** in total, and your written feedback. If a student submitted several PDFs, each gets a copy of that student's sheet.

## Return the feedback

| Output | What to do with it |
| --- | --- |
| `Feedback.zip` | Upload this ZIP to the **same Moodle assignment** using **Upload multiple feedback files in a zip**. Check the student and file matches in Moodle's preview, then confirm. |
| `Feedback/` | Open a student's folder here to inspect the individual PDFs before returning them. |
| `Marks.xlsx` | Keep this as your marks record. Each row contains **First name**, **Last name**, **ID number**, the question scores, the total and the original Moodle submission folder. The ID comes from the Moodle folder name. |

The ZIP contains just the student folders and feedback PDFs. Record the grades in Moodle separately. For the bulk-upload steps, see [Moodle's assignment grading guide](https://docs.moodle.org/501/en/Assignment_grading_%28tutorial%29).

## Marking options

- **Student details.** The marking PDF shows student numbers alongside submission references such as `S001` by default. Untick **Show student numbers** to hide the numbers. **Show student names** and **Show student numbers** independently add the chosen details to the cover, page headers and marking sheets. Students' own work may also contain their details.
- **Page codes.** Keep the cover, marking sheets and small printed codes intact. They let MoodleMeld match the pages to the original folders using the marked PDF alone, even after pages are reordered. The codes contain packet data and have no web address. The cover codes include original folder and file names, so keep the combined PDF with the marker.
- **Score checks.** Each field shows its maximum. If a score is missing, out of range, or unreadable after an editor flattens the form, MoodleMeld displays the sheet for review before exporting. Saving the editable PDF also preserves feedback that extends beyond the visible text box.
- **Input limits.** Use one folder per student with up to eight submitted PDFs per folder and up to twelve questions. Submission pages are scaled to A4 width and keep their original proportions.

## Run from source

From the repository root, with Python 3.11 or later and Tk installed, run the following commands.

```shell
python -m pip install -r prototype/requirements.txt
python MarkingPrototype.py
```

To run the tests, install `pytest` and run `python -m pytest tests`. To build the standalone executable on Windows, run the following in the same environment. The result is `dist/MoodleMeld.exe`.

```powershell
python -m pip install pyinstaller
python -m PyInstaller --noconfirm --onefile --windowed --name MoodleMeld --icon MoodleMeld.ico --version-file packaging/windows-version.txt --collect-all tkinterdnd2 MarkingPrototype.py
```
