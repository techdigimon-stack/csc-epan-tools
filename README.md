# csc-epan-tools

A small Python tool for the daily CSC / PAN work: it renames e-PAN PDFs from a
list, tells you which PDFs are password protected, and packs them into ZIP
parts. / CSC ke roz ke kaam ke liye chhota tool: list se PDF ka naam badalna,
password wali PDF pehchanna, aur sab ka ZIP banana.

## Ye kya karta hai / What it does

1. Ek CSV ya Excel list padhta hai - ack/coupon number, naam, pita ka naam, DOB.
   Reads a CSV or Excel list of applicants.
2. Jis PDF ke file name me ack/coupon number hai, usko nayi folder me
   `NAAM_PITA_DDMMYYYY_ack.pdf` naam se copy karta hai. Original file waisi hi
   rehti hai. / Copies each matching PDF to a new folder under a readable name
   and leaves the original untouched.
3. Batata hai kaunsi PDF password protected hai. Sirf check karta hai, password
   todta ya guess nahi karta. / Flags the password protected PDFs. It only
   checks, it never cracks or guesses a password.
4. Sab PDF ka ek ZIP banata hai. Total 20 MB se bada ho to
   `epan_batch_part1.zip`, `epan_batch_part2.zip` ... me tod deta hai.
   / Builds a ZIP, split into parts when the total goes over 20 MB.
5. `report.csv` likhta hai: kaunsi PDF mili, kaunsi nahi mili, kaunsi password
   wali hai. / Writes a CSV report of what matched, what was missing and what
   is protected.

## Kya chahiye / Requirements

- Python 3.8 ya usse naya / Python 3.8 or newer.
- CSV list ke liye kuch install nahi karna. / Nothing to install for CSV lists.
- Excel (`.xlsx`) list ke liye `openpyxl`: `pip install openpyxl`.
  / Only for `.xlsx` lists.

## Kaise chalate hain / How to run

```bash
python3 csc_epan_tools.py --list sample_list.csv --pdf-dir sample_pdfs --out-dir renamed
```

| Option | Matlab / Meaning | Default |
| --- | --- | --- |
| `--list` | CSV ya XLSX list ka path / path of the list | required |
| `--pdf-dir` | Downloaded e-PAN PDFs ki folder / folder with the PDFs | `.` |
| `--out-dir` | Renamed copies kahan banengi / where the renamed copies go | `renamed` |
| `--max-size-mb` | ZIP part ka size limit / ZIP part size limit | `20` |
| `--zip-name` | ZIP ka base naam / ZIP base name | `epan_batch` |
| `--no-zip` | ZIP mat banao / skip the ZIP step | off |
| `--move` | Copy ki jagah original ko move karo / move instead of copy | off |
| `--report` | Report ka path / report path | `<out-dir>/report.csv` |

Sample run (the dummy data in this repo):

```text
Renamed / नाम बदले: 3
Password protected / पासवर्ड वाली: 1
   - PASSWORD_TEST_DEMO_FATHER_02031992_999900005555666.pdf
Not found in the PDF folder / PDF नहीं मिली: 1
   - 999900007777888  MISSING KUMAR
PDFs not in the list / लिस्ट में नाम नहीं: 1
   - not_in_list_555666777.pdf
Report / रिपोर्ट: renamed/report.csv
ZIP:
   - renamed/epan_batch.zip (0.0 MB)
```

## List ka format / List format

Ek header row aur uske neeche ek row per applicant. Column ke naam thode alag
bhi chal jaate hain (jaise `Acknowledgement No`, `Applicant Name`,
`Father's Name`, `Date of Birth`). / One header row, one row per applicant.
Common header spellings are recognised, for example:

| Kaam / Purpose | Chalne wale naam / Accepted headers |
| --- | --- |
| ack / coupon number | `ack`, `acknowledgement no`, `coupon`, `application no`, `arn` |
| naam / name | `name`, `applicant name`, `full name` |
| pita / father's name | `father`, `father's name`, `pita`, `guardian` |
| DOB | `dob`, `date of birth`, `birth date` |

DOB in formats me chalega: `01/01/1990`, `01-01-1990`, `1990-01-01`,
`01011990`, ya Excel ka date/serial cell. / DOB accepts those text formats or a
real Excel date cell.

## Dhyan rakhein / Notes and limits

- Original PDFs ko chhua nahi jaata; nayi folder me copy banti hai. `--move` de
  ne par hi original hat-ta hai. / Originals are copied, not changed; only
  `--move` removes them.
- Password check PDF ke `/Encrypt` marker se hota hai. Password khud nahi khulta,
  isliye "protected" ka matlab sirf "password maangegi" hai. / The check looks
  for the PDF's `/Encrypt` marker; it does not open or decrypt anything.
- Agar ek hi PDF `--max-size-mb` se bada ho, to us part ka size limit se zyada
  ho jayega (ek file ko tod nahi sakte). / A single PDF bigger than the limit
  makes that part bigger, since one file cannot be split.
- Kuch PDF list me nahi mili to tool exit code `1` deta hai, taki script me pata
  chal jaye. / Exit code is `1` when some PDFs were not found.
- Is repo me kisi asli vyakti ka data nahi hai. `sample_list.csv` aur
  `sample_pdfs/` me sirf dummy (TEST KUMAR type) data hai. / No real person's
  data is in this repo; the samples are dummy.

## License

MIT - see [LICENSE](LICENSE).
