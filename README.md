# MoodleMeld

Fed up of tracking dozens of files? MoodleMeld lets you mark a whole Moodle assignment in one PDF, then return each student’s annotated work.
- Mark all submissions as a single PDF.
- Enter scores and feedback as you go.
- Finish with a spreadsheet of scores and a ZIP folder ready for upload.
- Open-source code; no processing in the cloud.

![Example marking workflow: the cover lists three submissions. Bell’s telephone diagram has a red pen tick and a typed question about the liquid transmitter. His returned marksheet shows 9 out of 10 and written feedback.](docs/images/marking-example.jpg)

## Installation

Open the [latest MoodleMeld release](https://github.com/lairdgrouplancaster/MoodleMeld/releases/latest) and expand **Assets** to see the downloads.

- **Windows (64-bit)** — Download `MoodleMeld-Windows.zip` and **Extract All**. Open `MoodleMeld.exe` in the extracted folder. Keep it together with the `_internal` folder.
- **Mac** — Open **Apple menu → About This Mac** to check your chip model. Download `MoodleMeld-macOS-Apple-Silicon.zip` for an Apple M-series chip or `MoodleMeld-macOS-Intel.zip` for an Intel processor. Unzip it, drag **MoodleMeld** into **Applications**, then open it.

More information: [How to verify a download or build from source](docs/verify-and-build.md) · [Licence and third-party notices](docs/licence.md)

## Marking an assignment

1. **Download the submissions.** In the Moodle assignment’s submissions list, tick **Download submissions in folders**, then choose **Download all submissions**. Drop the ZIP into **Meld submitted work**.
2. **Set up the mark scheme.** In **Mark scheme**, enter each **Question name** and the **Marks** available for it.
3. **Meld the submissions.** Click **Meld** to merge the submissions into a single PDF.
4. **Mark the PDF.** Open the PDF in your favorite tablet or marking program. Enter scores on the last page of each submission. Optionally, you can annotate, comment, and fill in the feedback box. Drop the saved, marked, PDF into **Unmeld marked work**.
5. **Unmeld.** Click **Unmeld** to separate the submissions back into their folder structure and collect the scores into a spreadsheet.
6. **Return the feedback.** Once you are satisfied the marked submissions are properly organised, you can upload them to Moodle. In the same assignment, choose **Upload multiple feedback files in a zip** and upload `Feedback.zip`.

![MoodleMeld with the sample mark scheme: Q1. Apparatus diagram (4 marks), Q2. Experimental method (4 marks), and Q3. Observations (2 marks).](docs/images/moodlemeld-windows.png)

### Options

| Control | What it does |
| --- | --- |
| **Show names on submissions** | Adds student names from the Moodle folders to the cover, page headers and marking sheets. Off by default. |
| **Show ID numbers on submissions** | Shows the Moodle participant number from each submission folder. On by default. |
| **Add marker initials to marksheets** | Prints your initials beside the total on each returned sheet. For annotation-only marking, they appear on the first page of each returned PDF. |
| **Zip unmelded folder** | Creates `Feedback.zip` for Moodle alongside the individual feedback files. On by default. |
| **Preferences…** (bottom left) | Set the maximum PDFs per student folder and warning thresholds for file size and first-page annotations. Choose **Licences…** for licence notices and the source code. |

## Try the sample assignment

You can reproduce the screenshots using notebook pages from Alexander Graham Bell, Marie Curie and Charles Darwin. You don’t need a Moodle account.

1. **Load the samples.** Download [Sample data.zip](https://raw.githubusercontent.com/lairdgrouplancaster/MoodleMeld/main/samples/Sample%20data.zip) and drop the ZIP directly into **Meld submitted work**.
2. **Set up the example.** Tick **Show names on submissions** and leave **Show ID numbers on submissions** ticked. Rename the two questions **Q1. Apparatus diagram** and **Q2. Experimental method**, with **4** marks each. Click **+** to add **Q3. Observations**, worth **2** marks. Click **Meld**.
3. **Mark Bell’s work.** Double-click the resulting PDF and select Bell’s name on the cover. Add a red tick and a typed comment to his telephone diagram. After his two notebook pages, enter **4**, **3** and **2** on his marking sheet and write a sentence of feedback. Give Curie and Darwin practice scores too, then save a copy as `Sample data marked.pdf`.
4. **Check the result.** Drop the saved copy into **Unmeld marked work** and click **Unmeld**. Click **Open output folder** and check that Bell’s total in `Marks.xlsx` is **9**. In the `Feedback` folder, open Bell’s returned PDF to see your annotations and his completed marking sheet showing **9/10** on the final page.
