# MoodleMeld

Fed up of tracking dozens of PDFs? MoodleMeld lets you mark a whole Moodle assignment in one PDF, then return each student’s annotated work.
- Mark all submissions as a single PDF.
- Enter scores and feedback as you go.
- Finish with a spreadsheet of scores and a ZIP folder ready for upload.
- Open-source code; no processing in the cloud.

## Installation

Open the [latest MoodleMeld release](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest) and expand **Assets** to see the downloads.

- **Windows (64-bit)** — Download `MoodleMeld.exe` and double-click it to start MoodleMeld.
- **Mac** — Open **Apple menu → About This Mac** to check your chip model. Download `MoodleMeld-macOS-Apple-Silicon.zip` for an Apple M-series chip or `MoodleMeld-macOS-Intel.zip` for an Intel processor. Unzip it, drag **MoodleMeld** into **Applications**, then open it.

More information: [How to verify a download or build from source](docs/verify-and-build.md) · [Licence and third-party notices](docs/licence.md)

## Marking an assignment

1. **Download the submissions.** In the Moodle assignment’s submissions list, tick **Download submissions in folders**, then choose **Download all submissions**. Drop the ZIP into **Meld submitted work**.
2. **Set up the mark scheme.** In **Mark scheme**, enter each **Question name** and the **Marks** available for it.
3. **Meld the submissions.** Click **Meld** to merge the submissions into a single PDF.
4. **Mark the PDF.** Open the PDF in your favorite tablet or marking program. Enter scores on the last page of each submission. Optionally, you can annotate, comment, and fill in the feedback box. Drop the saved, marked, PDF into **Unmeld marked work**.
5. **Unmeld.** Click **Unmeld** to separate the submissions back into their folder structure and collect the scores into a spreadsheet.
6. **Return the feedback.** Once you are satisfied the marked submissions are properly organised, you can upload them to Moodle. In the same assignment, choose **Upload multiple feedback files in a zip** and upload `Feedback.zip`.

![Screenshot of MoodleMeld.](docs/images/moodlemeld-windows.png)

### Options

| Control | What it does |
| --- | --- |
| **Show names on submissions** | Adds student names from the Moodle folders to the cover, page headers and marking sheets. Off by default. |
| **Show ID numbers on submissions** | Shows the Moodle participant number from each submission folder. On by default. |
| **Add marker initials to marksheets** | Prints your initials beside the total on each returned sheet. For annotation-only marking, they appear on the first page of each returned PDF. |
| **Zip unmelded folder** | Creates `Feedback.zip` for Moodle alongside the individual feedback files. On by default. |
| **Preferences…** | Set the maximum number of PDFs accepted per student folder. Set warning thresholds for submitted file size and number of annotations, lest the output strain your iPad. |
