# GST-8A-2A-2B-Reporter
A Streamlit app that splits a GST inward supplies Excel file into separate reports by supply type and tax rate.

Features
Marks each invoice as Interstate or Intrastate
Calculates the effective tax rate of each invoice
Creates one Excel file per supply type and rate, each with a Detailed Report and a Summary sheet
Keeps the design of the source format (title banner and headers)
Downloads all reports as a single ZIP file
Offers a blank sample format for download

Input format

The app reads the first sheet, with column headers on row 5 and data from row 6. Use Download Sample Format in the app to get the layout.

Required columns:
GSTIN of supplier
Trade/Legal name
Taxable Value (₹)
Integrated tax(₹)
Central tax(₹)
State/UT tax(₹)

Capital letters and spaces in these names are ignored when matching.

Rules
Item	Rule
Interstate	Integrated tax(₹) is greater than 0
Intrastate	All other invoices
Rate	(Integrated + Central + State/UT tax) ÷ Taxable Value × 100
Standard rates	5%, 12%, 18%, 28%, 40% (within 0.1 of the rate)
Mixed	Any other rate, including 0%

Cess is not included in the rate calculation.

Output

GST_Reports.zip contains only the reports that have data, for example:

Intrastate 5%.xlsx
Intrastate 18%.xlsx
Interstate 18%.xlsx
Interstate Mixed.xlsx
Notes
Rows with a blank GSTIN are skipped.
Amounts that are not numbers are counted as 0, with a warning.
Exempt and nil-rated invoices appear under Intrastate Mixed.
Verify the reports before using them for return filing or input tax credit claims.
Do not commit real GST data to the repository.
