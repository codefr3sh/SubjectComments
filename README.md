# SubjectComments

Writes English report comments for a class from a CSV of marks. For each class it creates an Excel file with one comment per student, emails the files to you, and archives everything.

## Setup

You need Python 3 and a Gmail account to send from.

1. Install the packages:

   ```
   pip install -r requirements.txt
   ```

2. Copy `Templates/creds.py` into the main folder, next to `SubjectComments.py`, and fill in your details. Gmail normally needs an [app password](https://support.google.com/accounts/answer/185833) here, not your usual password.

   Git ignores this copy. Don't put real details in the one in `Templates`.

## Use

1. Put one CSV per class in `DATA/CSV_FILES`. Create the folder if it isn't there.
2. Run the script from the main folder:

   ```
   python SubjectComments.py
   ```

3. Search the Excel files for `!!!` to find anything that needs checking, and read the comments before using them.

To try it out, copy `Templates/ENG_FAL_sample.csv` into `DATA/CSV_FILES`. The students in it are made up. Running the script sends a real email to the address in `creds.py`.

## CSV files

The filename must contain `ENG` and either `FAL` (First Additional Language) or `HL` (Home Language), for example `ENG_FAL_8A.csv`. Other files are skipped with a warning.

| Column | Contents |
| --- | --- |
| `Surname`, `Nickname` | The student's name. Comments use `Nickname`. |
| `Sex` | `M` or `F` |
| `Number` | A number that is unique in the class |
| Task columns | One per task. The heading is used in the comment, for example "failed his Essay". |
| `FINAL` | Final mark |
| `Pleasure`, `Attention`, `Disruption`, `Read` | `x` to add that comment, otherwise blank |

- Task columns must be between `Number` and `FINAL`, with no other columns there.
- Marks are fractions from 0 to 1, so 45% is `0.45`. Use `A` for absent.

## How comments are chosen

The final mark decides the main comment:

| Comment | FAL | HL |
| --- | --- | --- |
| Fail | below 40% | below 50% |
| Careful | 40% to below 50% | 50% to below 55% |
| Satisfactory | 50% to below 60% | 55% to below 60% |
| Good | 60% to below 80% | 60% to below 80% |
| Excellent | 80% and above | 80% and above |

A comment is also added for each task below 40%, in both FAL and HL.

The wording is picked at random from the files in `DATA/COMMENT_SOURCE`, one comment per line, so each run gives different text. You can edit these files. Available placeholders are `{sname}`, `{he_she}`, `{He_She}`, `{him_her}`, `{his_her}`, `{His_Her}` and `{boy_girl}`, plus `{ass_name}` (the task name) in `6_assessmentfail.txt`.

## After a run

- **Email sent:** the Excel files move to `DATA/ARCHIVE` and the CSVs to `DATA/CSV_FILES/ARCHIVE`, with the date and time added to the names.
- **Email failed:** the error is shown and nothing is archived. The Excel files are in `DATA/OUTPUT`. Fix the problem and run the script again.

## Tests

```
python -m unittest discover tests
```

The tests don't send email or change your `DATA` folders.
