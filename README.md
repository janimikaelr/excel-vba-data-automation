# Excel VBA Sales Data Automation

A VBA macro that collects weekly sales from five regional Excel files into one table and refreshes the report. One click replaces opening, copying and closing each file by hand.

## What it does

1. Checks that the source folder exists. If it does not, the macro shows a message and stops.
2. Opens the five regional files one at a time and reads 52 weeks of sales for three products into an array.
3. Writes everything into one table: 780 rows with week, region, product and sales.
4. Refreshes the pivot tables on the report sheet.

The table matches the source files row by row. This is the first pivot table in the sample report:

| Region | Kippi | Nosturi | Vaihtolava | Total, € |
|---|---:|---:|---:|---:|
| Helsinki | 4,777,789 | 81,851,338 | 3,608,586 | 90,237,713 |
| Kuopio | 1,982,045 | 2,525,876 | 1,036,423 | 5,544,344 |
| Oulu | 2,128,396 | 4,789,150 | 1,841,522 | 8,759,068 |
| Tampere | 3,300,272 | 4,599,694 | 3,222,755 | 11,122,721 |
| Turku | 4,122,529 | 4,532,947 | 2,018,014 | 10,673,490 |

The products are equipment for trucks: tippers (*kippi*), cranes (*nosturi*) and swap bodies (*vaihtolava*).

## How to run it

1. Unzip `regional-sales-data.zip`.
2. Open `sales-data-automation.xlsm` in Excel and allow macros.
3. On the `kooste` sheet, change the folder path in cell J7 to the folder with the unzipped files. Keep the backslash at the end.
4. On the same sheet, press the button *Piirimyynti-raportti*.

## Names in the code

The code uses Finnish names:

| Name | Meaning |
|---|---|
| `keraa_kaikki` | the main macro, "collect everything" |
| `tiedot_ok`, `lue`, `kirjoita`, `raporttiin` | check the folder, read, write, refresh the report |
| `kooste`, `rapo` | summary table sheet, report sheet |
| `kansio`, `piirit`, `laitteet` | source folder, regions, products |

## Limits

- The macro checks the folder but not each file. If a regional file is missing, it stops with an error.
- It does not check the values. In the sample data, Helsinki's crane sales are about 17 times those of the next region. With real data, I would check that file first.
- The numbers of weeks, regions and products are fixed at the top of the code.

## Files

- `sales-data-automation.xlsm`: workbook with the macro and the report
- `data_automation.bas`: the same macro as a text file
- `regional-sales-data.zip`: the five sample files

## Background

Coursework at Turku School of Economics. The sample data and the base workbook come from the course, and the MIT licence does not cover them.
