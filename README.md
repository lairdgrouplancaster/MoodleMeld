# MoodleMeld

MoodleMeld combines the PDFs submitted to a Moodle assignment into one file for marking. When you finish, it returns each student’s annotated work with their marking sheet and collects the scores in a spreadsheet. You can also give feedback without scores. The app processes the files on your computer.

## Installation

This guide covers MoodleMeld 1.5. The desktop app includes Python. Find your version on the releases page and expand **Assets**. [Download MoodleMeld](https://github.com/lairdgrouplancaster/MoodleMeld/releases)

- **Windows (64-bit)** — Download `MoodleMeld.exe` and double-click it to open the app.
- **Mac** — Choose the ZIP for your chip (**Apple menu → About This Mac**). Download **Apple Silicon** for an M-series chip or **Intel** for an Intel processor. Unzip it, drag **MoodleMeld** into Applications and open it.

[Verify a download or build MoodleMeld from source](docs/verify-and-build.md) · [Licence and third-party notices](docs/licence.md)

## Mark an assignment

1. **Download the submissions.** In the Moodle assignment’s submissions list, tick **Download submissions in folders**, then choose **Download all submissions**. Keep the ZIP as it is.
2. **Set up the questions.** Drop the ZIP into **Meld submitted work**. Under **Questions**, name each question and enter the marks available in the **Marks** column. Use **+** to add a row (up to 12 questions). To mark with annotations only, click **Remove** on every row.
3. **Meld.** Click **Meld** and review any warnings about skipped files. When the combined PDF appears in the result box, double-click it to open it.
4. **Mark and save.** Click a student’s entry on the cover to jump to their work. Annotate the pages in your PDF editor. If you set up questions, fill in the scores and any written feedback on the sheet after each student’s work. Save the editable PDF with its cover and page codes intact.
5. **Unmeld.** Drop the saved, marked PDF into **Unmeld marked work** and click **Unmeld**. If MoodleMeld flags a score, check it against the displayed marking sheet and enter the correct value.
6. **Check the results.** Double-click the feedback folder in the result box. Open a student’s PDF in `Feedback` to see what they will receive. For scored work, the last page shows their scores, total and written feedback. The spreadsheet `Marks.xlsx` gives you the whole class’s scores and totals.
7. **Return the feedback.** In the same Moodle assignment, choose **Upload multiple feedback files in a zip** and upload `Feedback.zip`. Check the student and file matches in Moodle’s preview, then confirm. For scored work, record the grades in Moodle separately using `Marks.xlsx`. [Moodle’s assignment grading guide](https://docs.moodle.org/502/en/Using_Assignment)

![MoodleMeld with the submissions ZIP and combined marking PDF on the left, and the marked PDF and feedback folder on the right.](docs/images/moodlemeld-windows.png)

## Options

| Control | What it does |
| --- | --- |
| **Show names on submissions** | Adds student names from the Moodle folders to the cover, page headers and marking sheets. Off by default. |
| **Show ID numbers on submissions** | Shows the Moodle participant number from each submission folder. On by default. |
| **Add marker initials to marksheets** | Prints your initials beside the total on each returned sheet. For annotation-only marking, they appear on the first page of each returned PDF. |
| **Zip unmelded folder** | Creates `Feedback.zip` for Moodle alongside the individual feedback files. On by default. |
| **Preferences…** | Set **Maximum PDFs per student folder** (default 9) for future melds. You can also change when MoodleMeld warns that a PDF may be slow to mark (over 10 MiB per file or more than five annotations on its first page by default). |
