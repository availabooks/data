# Datasets

A list of datasets to practise with. Click one to read what's in it, then import it. Each table goes on a sheet of its own as an Excel Table.

## First steps

1. Open a workbook. A new, empty one is a good place to start. On Excel's **Home** tab, click **Run** to open JET.
2. Paste `code@joltautomations/datasets` into **Enter a code** and click the play button. The first time, check what it may do and click **Approve & run**.
3. The list of datasets loads by itself. Each one shows how many tables and rows it has, when the list says.
4. Click a dataset's name to read its description. Click it again to close it.
5. Click **Import**.

## What Import does

- It downloads the dataset and adds one new sheet for each table in it, named after the table. If a sheet with that name already exists, the new one gets a number, such as "Orders 2".
- Each table is an Excel Table, with the column names in the first row, filter buttons, columns sized to fit and the top row frozen.
- Columns get a type: numbers are numbers, true/false values are TRUE and FALSE, dates show as `yyyy-mm-dd`, date-and-times as `yyyy-mm-dd hh:mm:ss` and times as `hh:mm:ss`. Text columns are formatted as Text, so values like `01234` keep their leading zero. Time zones are dropped, because Excel doesn't have them.
- While it works, the bottom of the panel shows what it's writing and how many rows are done, and which table it's on.
- When it's finished, it takes you to the first new sheet and says how many tables and rows it loaded. If part of a dataset couldn't be loaded, a second message says what was left out.

## Delete all other sheets

When a dataset is open, you can tick **Delete all other sheets in this workbook** before you click **Import**. Then:

- Datasets asks first. Click **Delete and import** to go ahead, or **Cancel**.
- Every sheet in the workbook is deleted, hidden sheets too, so the workbook holds just the dataset.
- The dataset is downloaded and read before any sheet is deleted, so a failed download leaves your workbook as it was.
- The box stays ticked for the next dataset you import, until you untick it.

## Undo

Datasets has no Undo button. To remove an imported dataset, delete its sheets. Sheets deleted with **Delete all other sheets in this workbook** can't be brought back, so save a copy of your workbook first if you might need them.

## If the list doesn't load

You'll see a message and a **Refresh** button. Check your internet connection, then click **Refresh**.

## Privacy

Datasets downloads the list of datasets and the dataset files from `cdn.jsdelivr.net`, which serves them from the public availabooks/data project on GitHub (https://github.com/availabooks/data). That is the only site it connects to. Nothing from your workbook is sent anywhere.

## Help

Questions, problems, or a dataset you'd like to see: https://github.com/availabooks/data/issues

## Adding a dataset

To add a dataset, or to see how the app is built, read [DEVELOPING.md](https://github.com/availabooks/data/blob/main/DEVELOPING.md).
