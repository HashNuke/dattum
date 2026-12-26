# Synthetic XLSX inputs

- `stock.xlsx` was hand-authored as OOXML and packaged with Python zipfile. Stock contains 茶 pot, numeric 0, Boolean false, a gap, literal =text and 007 in A1:F1. A3 is empty text and B3 an error. Orders has 5 in B2, B2*2 with a cached 10 in C2 and B2+1 without a cache in D2. Empty has no values.
- `calc.xlsx` was converted from the CSV line `id,cell` using LibreOffice Calc 26.2.7.3 on Linux. Its ZIP uses data descriptors.

Both files are independent of the Dattam writer. Expect typed values in tests and keep reference inputs unchanged across round trips.
