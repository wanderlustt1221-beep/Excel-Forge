// Excel desktop coverage starts at 2016. Function availability cross-check:
// https://support.microsoft.com/en-us/excel/excel-functions-alphabetical
// Each example uses its own worksheet. The result cell is outside the input range.
const basic = "Basic Mathematics";
const logic = "Logical Functions";
const lookup = "Lookup and Reference";
const words = "Text Functions";
const dates = "Date and Time";
const stats = "Statistical Functions";
const cond = "Conditional Aggregation";
const arrays = "Dynamic Array Functions";
const finance = "Financial Functions";
const info = "Information Functions";
const advanced = "Advanced Excel Functions";

export const formulas: string[][] = [];
function add(
  category: string,
  signature: string,
  description: string,
  args: string,
  example: string,
  dataset: string,
  expected: string,
  use: string,
  error: string,
  year = 2016,
) {
  const name = signature.split("(")[0];
  formulas.push([
    category,
    name,
    "=" + signature,
    description,
    args,
    "=" + example,
    dataset,
    expected,
    use,
    error,
    "Excel " + year + "+ and Microsoft 365",
  ]);
}
const sales = "B2:B5 amounts, top to bottom = 10, 20, 20, 50.";
const orders =
  "A2:C5 rows (region, amount, status) = East, 10, Paid / West, 20, Open / East, 20, Paid / North, 50, Open.";
const prices = "A2:B4 rows (SKU, price) = P1, 12 / P2, 18 / P3, 25.";
const pair = "B2 = 24.678 and C2 = 2.";
const rangeArgs =
  "Supply numbers or ranges. Additional inputs are optional. Text in referenced cells is ignored.";
const more = "(number1, [number2], …)";
const roundArgs =
  "number is the input. num_digits sets decimal places, with zero for whole numbers and negatives for positions left of the decimal point.";
const clean = "A2 contains INV-0246.";
const plan =
  "A2 = 6 Jan 2025 (Monday) and B2 = 10 Jan 2025 (Friday). Enter both as Excel dates.";
const spill =
  "Place the formula outside an Excel table and clear the output area if #SPILL! appears.";

add(
  basic,
  "SUM" + more,
  "Add numbers across one or more ranges.",
  rangeArgs,
  "SUM(B2:B5)",
  sales,
  "100",
  "Total a day’s sales before returns.",
  "Convert imported text amounts to numbers first. An error in a referenced cell propagates.",
);
add(
  basic,
  "PRODUCT" + more,
  "Multiply all numeric inputs.",
  rangeArgs,
  "PRODUCT(B2:C2)",
  "B2 = 12 units and C2 = 25 per unit.",
  "300",
  "Calculate gross line value.",
  "A blank in a range can be ignored, leaving the other input as the result. Validate both fields.",
);
add(
  basic,
  "ABS(number)",
  "Return a number’s distance from zero.",
  "number is the signed value.",
  "ABS(B2-C2)",
  "B2 = 85 actual and C2 = 100 budget.",
  "15",
  "Flag variances above a tolerance regardless of direction.",
  "Keep the original sign separately if overspending must be distinguished from savings.",
);
add(
  basic,
  "INT(number)",
  "Round down to the next integer or keep an existing integer.",
  "number is the decimal to floor.",
  "INT(B2)",
  "B2 = -2.4.",
  "-3",
  "Bucket negative adjustments into integer intervals.",
  "For negatives, rounding down moves away from zero. Use TRUNC to drop decimals.",
);
add(
  basic,
  "TRUNC(number, [num_digits])",
  "Discard digits without rounding.",
  "number is the input and num_digits defaults to zero decimal places.",
  "TRUNC(B2,2)",
  pair,
  "24.67",
  "Display a contract rate truncated to hundredths.",
  "Changing the display format alone leaves the original number in calculations.",
);
add(
  basic,
  "MOD(number, divisor)",
  "Return the remainder with the sign of the divisor.",
  "Divide number by divisor to obtain the remainder.",
  "MOD(B2,12)",
  "B2 = 53 pieces.",
  "5",
  "Count loose pieces after filling cartons of twelve.",
  "A zero divisor returns #DIV/0!.",
);
add(
  basic,
  "QUOTIENT(numerator, denominator)",
  "Return the integer portion of a division.",
  "numerator is the quantity and denominator is the size of one group.",
  "QUOTIENT(B2,12)",
  "B2 = 53 pieces.",
  "4",
  "Count full cartons available for dispatch.",
  "A zero carton size returns #DIV/0!.",
);
add(
  basic,
  "POWER(number, power)",
  "Raise a base to an exponent.",
  "number is the base and power is the exponent.",
  "POWER(B2,C2)",
  "B2 = 2 and C2 = 5.",
  "32",
  "Model a quantity that doubles over five cycles from one unit.",
  "A negative base with a fractional power can cause #NUM!.",
);
add(
  basic,
  "SQRT(number)",
  "Return the nonnegative square root.",
  "number is a value greater than or equal to zero.",
  "SQRT(B2)",
  "B2 = 144 square metres.",
  "12",
  "Estimate the side length of a square storage area.",
  "Negative inputs return #NUM!.",
);
add(
  basic,
  "ROUND(number, num_digits)",
  "Round to the nearest specified place. Halfway values round away from zero.",
  roundArgs,
  "ROUND(B2,C2)",
  pair,
  "24.68",
  "Round each invoice line to two decimals.",
  "Rounding every line and rounding only the total can produce different totals.",
);
add(
  basic,
  "ROUNDUP(number, num_digits)",
  "Round away from zero when a remainder exists.",
  roundArgs,
  "ROUNDUP(B2,1)",
  pair,
  "24.7",
  "Bill consumed time in tenths of an hour.",
  "Negative inputs become more negative when rounded.",
);
add(
  basic,
  "ROUNDDOWN(number, num_digits)",
  "Round toward zero at a chosen precision.",
  roundArgs,
  "ROUNDDOWN(B2,C2)",
  pair,
  "24.67",
  "Cap a positive quantity at the available precision.",
  "For negative values this differs from rounding toward negative infinity.",
);
add(
  basic,
  "MROUND(number, multiple)",
  "Round to the nearest multiple.",
  "number is the input and multiple is the increment.",
  "MROUND(B2,5)",
  "B2 = 43 minutes.",
  "45",
  "Round work logs to the nearest five minutes.",
  "Opposite signs can return #NUM!. Decimal midpoint results may reflect floating-point precision.",
);
add(
  basic,
  "CEILING.MATH(number, [significance], [mode])",
  "Round a number up to a multiple.",
  "significance sets the increment. Nonzero mode rounds negative inputs away from zero.",
  "CEILING.MATH(B2,12)",
  "B2 = 53 units required.",
  "60",
  "Buy enough stock when packs contain twelve pieces.",
  "Using ROUND here can leave the order short. Check the pack size.",
);
add(
  basic,
  "FLOOR.MATH(number, [significance], [mode])",
  "Round a number down to a multiple.",
  "significance sets the increment. Nonzero mode rounds negative inputs toward zero.",
  "FLOOR.MATH(B2,12)",
  "B2 = 53 units in stock.",
  "48",
  "Calculate how many pieces can ship in whole packs.",
  "The result counts pieces, not packs. Divide by the pack size for a carton count.",
);

add(
  logic,
  "IF(logical_test, value_if_true, [value_if_false])",
  "Choose between two outcomes using a condition.",
  "Test a condition first, then give the true and false results.",
  'IF(B2>=20,"Review","Pass")',
  sales,
  "Pass",
  "Route purchases above a threshold for review.",
  "Quote text results. Leaving out the false branch can return FALSE.",
);
add(
  logic,
  "IFS(test1, result1, [test2, result2], …)",
  "Return the result of the first true test.",
  "Enter condition and result pairs in priority order. A final TRUE pair supplies a fallback.",
  'IFS(B5>=50,"High",B5>=20,"Medium",TRUE,"Low")',
  sales,
  "High",
  "Classify orders by value.",
  "If all tests fail without a fallback, the result is #N/A.",
  2019,
);
add(
  logic,
  "AND(logical1, [logical2], …)",
  "Check whether all conditions hold.",
  "Each argument is a test that returns TRUE or FALSE.",
  'AND(A2="East",C2="Paid")',
  orders,
  "TRUE",
  "Release an order only when region and payment criteria both pass.",
  "A single false condition blocks the entire rule.",
);
add(
  logic,
  "OR(logical1, [logical2], …)",
  "Check whether at least one condition holds.",
  "List alternative tests. Only one needs to be true.",
  'OR(B3>=50,C3="Open")',
  orders,
  "TRUE",
  "Review large orders and open invoices.",
  "OR reduces a range to one result. For row-by-row array filters, combine tests with addition.",
);
add(
  logic,
  "NOT(logical)",
  "Reverse the result of a test.",
  "logical is the Boolean expression to invert.",
  'NOT(C2="Paid")',
  orders,
  "FALSE",
  "Find invoices outside the paid group.",
  "Blank statuses also differ from Paid. Test blanks separately if needed.",
);
add(
  logic,
  "XOR(logical1, [logical2], …)",
  "Check for an odd number of true tests.",
  "Pass logical comparisons. With two inputs, exactly one must be true.",
  "XOR(B2>0,C2>0)",
  "B2 = 100 debit and C2 = 0 credit.",
  "TRUE",
  "Validate that exactly one positive side of a journal line is filled.",
  "With three true arguments XOR also returns TRUE. Use a count for more fields.",
);
add(
  logic,
  "IFERROR(value, value_if_error)",
  "Return a fallback when an expression raises an Excel error.",
  "value is evaluated first. The second input is shown only for errors.",
  'IFERROR(B2/C2,"Check units")',
  "B2 = 120 revenue and C2 = 0 units.",
  "Check units",
  "Keep incomplete average-price lines readable.",
  "This can also hide broken references. Inspect the underlying expression first.",
);
add(
  logic,
  "IFNA(value, value_if_na)",
  "Catch only the #N/A error.",
  "value is the original calculation and value_if_na replaces a missing result.",
  'IFNA(MATCH("P9",A2:A4,0),"Unlisted")',
  prices,
  "Unlisted",
  "Identify unknown SKUs while preserving other error signals.",
  "A #REF! or #VALUE! still needs correction.",
);
add(
  logic,
  "SWITCH(expression, value1, result1, [value2, result2], …, [default])",
  "Map a value to the result of its first equal match.",
  "Evaluate expression once, then list key and label pairs followed by an optional default.",
  'SWITCH(A2,"E","East","W","West","Unknown")',
  "A2 contains W.",
  "West",
  "Expand branch codes in a report.",
  "Omitting the default returns #N/A for unknown codes.",
  2019,
);

add(
  lookup,
  "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
  "Find a key in the first column and return a value to its right.",
  "Supply the key, table, and one-based return column. FALSE selects exact matching.",
  'VLOOKUP("P2",A2:B4,2,FALSE)',
  prices,
  "18",
  "Price an order from the item master.",
  "Omitting FALSE uses approximate matching and can return the wrong row on unsorted data.",
);
add(
  lookup,
  "HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])",
  "Search the top row and return a value below it.",
  "Give the key, table, one-based row number and FALSE for exact matching.",
  'HLOOKUP("Feb",A1:C2,2,FALSE)',
  "A1:C1 = Jan, Feb, Mar. A2:C2 = 80, 90, 120.",
  "90",
  "Retrieve a monthly target from a horizontal budget.",
  "A row index beyond the table returns #REF!.",
);
add(
  lookup,
  "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])",
  "Return a corresponding value from another range, with exact matching by default.",
  "Provide the key, search range and result range. Optionally set a missing label, match rule and search direction.",
  'XLOOKUP("P2",A2:A4,B2:B4,"Missing")',
  prices,
  "18",
  "Look up a SKU price even when columns move.",
  "Align the two ranges. By default duplicate keys return the first match.",
  2021,
);
add(
  lookup,
  "INDEX(array, row_num, [column_num])",
  "Read a value by position inside a range.",
  "Supply a range, one-based row and optional column position.",
  "INDEX(A2:B4,3,2)",
  prices,
  "25",
  "Fetch the third price in an ordered list.",
  "Use relative positions inside the range. An out-of-range index returns #REF!.",
);
add(
  lookup,
  "MATCH(lookup_value, lookup_array, [match_type])",
  "Find a value’s relative position along one row or column.",
  "Give a key and a vector. Use 0 for exact matching, 1 for ascending approximate or -1 for descending approximate.",
  'MATCH("P2",A2:A4,0)',
  prices,
  "2",
  "Find a row position to supply to INDEX.",
  "The default match type is 1. Specify 0 for unsorted identifiers.",
);
add(
  lookup,
  "XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])",
  "Find a relative position with exact matching by default.",
  "Supply key and vector. Mode 0 is exact and search direction -1 starts from the end.",
  'XMATCH("East",A2:A5,0,-1)',
  orders,
  "3",
  "Locate the last East entry in an append-only register.",
  "The returned position is relative to A2. It is not the worksheet row number.",
  2021,
);
add(
  lookup,
  "OFFSET(reference, rows, cols, [height], [width])",
  "Return a reference displaced from a starting cell or block.",
  "Set the anchor, signed row and column shifts, then optional dimensions.",
  "SUM(OFFSET(B2,1,0,2,1))",
  sales,
  "40",
  "Sum a moving two-row window.",
  "Shifting beyond the sheet gives #REF!. Frequent volatile recalculation can slow large files.",
);
add(
  lookup,
  "INDIRECT(ref_text, [a1])",
  "Interpret text as a worksheet reference.",
  "ref_text contains an address. Supply FALSE for R1C1 notation instead of A1.",
  "INDIRECT(A2)",
  "A2 contains the text B4. B4 = 125.",
  "125",
  "Read a metric from a user-selected address.",
  "Invalid addresses and closed external source workbooks return #REF!.",
);
add(
  lookup,
  "CHOOSE(index_num, value1, [value2], …)",
  "Pick an option by its one-based position.",
  "index_num selects from the remaining arguments in order.",
  'CHOOSE(A2,"Low","Base","High")',
  "A2 = 2.",
  "Base",
  "Label a selected forecast scenario.",
  "An index outside the list returns #VALUE!.",
);
add(
  lookup,
  "ROW([reference])",
  "Return the worksheet row number.",
  "reference identifies a cell. Omit it for the formula’s own row.",
  "ROW(B4)-ROW(B$2)+1",
  sales,
  "3",
  "Generate relative line numbers from a fixed first row.",
  "These numbers can change after sorting. Keep permanent IDs separately.",
);
add(
  lookup,
  "ROWS(array)",
  "Count rows in a block.",
  "array is the range or array to measure.",
  "ROWS(A2:C5)",
  orders,
  "4",
  "Confirm the height of an input block.",
  "Empty rows inside the range count too.",
);
add(
  lookup,
  "COLUMN([reference])",
  "Return a worksheet column number.",
  "reference is a cell or the current formula location if omitted.",
  "COLUMN(C2)",
  orders,
  "3",
  "Calculate the offset of a report month.",
  "The result starts at column A, even if the table begins later.",
);
add(
  lookup,
  "COLUMNS(array)",
  "Measure the width of a range.",
  "array is the block to count across.",
  "COLUMNS(A2:C5)",
  orders,
  "3",
  "Check the number of fields in a staging area.",
  "Blank columns still count. Validate header content separately.",
);
add(
  lookup,
  "TRANSPOSE(array)",
  "Swap the rows and columns of a range.",
  "array is the rectangle to rotate.",
  "TRANSPOSE(B2:B5)",
  sales,
  "10, 20, 20, 50 across one row",
  "Reorient vertical totals for a horizontal report.",
  "For Excel 2016 or 2019 first select the full output area and confirm with Ctrl+Shift+Enter on Windows. Newer versions spill.",
);

add(
  words,
  "TEXTJOIN(delimiter, ignore_empty, text1, [text2], …)",
  "Join values with a separator and optional blank skipping.",
  "Supply the separator, TRUE to skip empty cells, and the text or ranges to join.",
  'TEXTJOIN(", ",TRUE,A2:C2)',
  "A2 = Pune, B2 is blank, C2 = India.",
  "Pune, India",
  "Build mailing labels with optional address fields.",
  "A result exceeding 32,767 characters returns #VALUE!.",
  2019,
);
add(
  words,
  "CONCAT(text1, [text2], …)",
  "Combine text and ranges in sequence.",
  "Inputs can be text, references or ranges. Add separators explicitly.",
  'CONCAT(A2,"-",B2)',
  "A2 = INV and B2 = 246.",
  "INV-246",
  "Assemble an invoice reference.",
  "Number formats do not carry into text. Use TEXT to retain leading zeros.",
  2019,
);
add(
  words,
  "LEFT(text, [num_chars])",
  "Read a prefix from the start of a string.",
  "text supplies the string. num_chars defaults to one character.",
  "LEFT(A2,3)",
  clean,
  "INV",
  "Identify a transaction type from its prefix.",
  "A negative length gives #VALUE!. Leading spaces count as characters.",
);
add(
  words,
  "RIGHT(text, [num_chars])",
  "Read a suffix from the end of a string.",
  "text is the source. num_chars defaults to one character.",
  "RIGHT(A2,4)",
  clean,
  "0246 (text)",
  "Keep the padded suffix of a document ID.",
  "Converting the result to a number drops the leading zero.",
);
add(
  words,
  "MID(text, start_num, num_chars)",
  "Extract a specified segment of a text value.",
  "Start at one-based start_num and read num_chars characters.",
  "MID(A2,5,2)",
  clean,
  "02 (text)",
  "Read the branch segment of a fixed-format code.",
  "Position zero or a negative length returns #VALUE!.",
);
add(
  words,
  "LEN(text)",
  "Count characters, including spaces.",
  "text is the string or reference to inspect.",
  "LEN(A2)",
  clean,
  "8",
  "Validate the length of an invoice ID.",
  "Hidden spaces add to the count. Inspect unusually long IDs.",
);
add(
  words,
  "TRIM(text)",
  "Remove outer ordinary spaces and collapse repeated ordinary spaces inside text.",
  "text is the value to tidy.",
  "TRIM(A2)",
  'A2 contains "  North   Hub  " including the extra spaces.',
  "North Hub",
  "Standardize branch names before grouping.",
  "Nonbreaking spaces survive TRIM. Replace them with ordinary spaces first.",
);
add(
  words,
  "CLEAN(text)",
  "Remove ASCII control characters numbered 0 through 31.",
  "text is an imported string.",
  "CLEAN(A2)",
  'A2 contains the formula ="North"&CHAR(10)&"Hub".',
  "NorthHub",
  "Clear embedded line feeds from imported labels.",
  "Removing line breaks can join words. Replace breaks with spaces first if needed.",
);
add(
  words,
  "SUBSTITUTE(text, old_text, new_text, [instance_num])",
  "Replace literal text, optionally at one occurrence.",
  "Provide source, old fragment, replacement and optionally the one-based occurrence.",
  'SUBSTITUTE(A2,"-","/",2)',
  "A2 = PO-2025-42.",
  "PO-2025/42",
  "Change one separator in a purchase reference.",
  "Matching is case-sensitive. Without an occurrence number all matches change.",
);
add(
  words,
  "REPLACE(old_text, start_num, num_chars, new_text)",
  "Replace a segment by position.",
  "Start at start_num in old_text, remove num_chars characters and insert new_text.",
  'REPLACE(A2,1,3,"CRN")',
  clean,
  "CRN-0246",
  "Change a fixed document prefix.",
  "A position below one gives #VALUE!. Variable-length prefixes need a delimiter search.",
);
add(
  words,
  "FIND(find_text, within_text, [start_num])",
  "Find the first case-sensitive occurrence of a substring.",
  "Give the fragment, source text and optional one-based starting position.",
  'FIND("-",A2)',
  clean,
  "4",
  "Locate a divider before splitting an identifier.",
  "An absent fragment returns #VALUE!. Use SEARCH for case-insensitive matching.",
);
add(
  words,
  "SEARCH(find_text, within_text, [start_num])",
  "Locate text without regard to case and allow wildcards.",
  "Supply a pattern, source text and optional starting position.",
  'SEARCH("v-",A2)',
  clean,
  "3",
  "Detect mixed-case codes in order descriptions.",
  "Escape literal ? or * with ~. No match returns #VALUE!.",
);
add(
  words,
  "TEXT(value, format_text)",
  "Format a numeric value as text.",
  "value is a number or date. format_text is a quoted formatting code.",
  'TEXT(B2,"00000")',
  "B2 = 246.",
  "00246 (text)",
  "Pad export identifiers to five characters.",
  "The result is text. Use the original numeric field in calculations.",
);
add(
  words,
  "VALUE(text)",
  "Convert a recognized numeric string to a number.",
  "text must follow number, date or time conventions Excel recognizes.",
  "VALUE(RIGHT(A2,4))",
  clean,
  "246",
  "Extract a numeric counter for sorting.",
  "An incompatible regional decimal separator can cause #VALUE!.",
);
add(
  words,
  "UPPER(text)",
  "Convert letters to uppercase.",
  "text is a string or cell reference.",
  "UPPER(A2)",
  "A2 contains in-Bom.",
  "IN-BOM",
  "Standardize location codes for export.",
  "Uppercasing alone will not clear extra spaces.",
);
add(
  words,
  "LOWER(text)",
  "Convert letters to lowercase.",
  "text supplies the value to transform.",
  "LOWER(A2)",
  "A2 contains Sales.Example.",
  "sales.example",
  "Normalize case-insensitive account aliases.",
  "Keep the source when capitalization carries meaning.",
);
add(
  words,
  "PROPER(text)",
  "Capitalize word initials and lowercase subsequent letters.",
  "text is a name or label to recase.",
  "PROPER(A2)",
  "A2 contains NORTH DEPOT.",
  "North Depot",
  "Tidy labels in a customer address report.",
  "Acronyms can change, for example GST becomes Gst.",
);
add(
  words,
  "EXACT(text1, text2)",
  "Test two strings for case-sensitive equality.",
  "Compare text1 with text2, including spaces and letter case.",
  "EXACT(A2,B2)",
  "A2 = Po9 and B2 = PO9.",
  "FALSE",
  "Check case-sensitive product codes before merging lists.",
  "Formatting is ignored. An extra trailing space still causes a mismatch.",
);
add(
  words,
  "TEXTBEFORE(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])",
  "Extract the portion preceding a delimiter.",
  "Choose the source, delimiter, occurrence, case rule, end matching and optional fallback. Negative occurrences count from the right.",
  'TEXTBEFORE(A2,"-")',
  clean,
  "INV",
  "Split document prefixes of varying lengths.",
  "Missing delimiters return #N/A unless a fallback is supplied.",
  2024,
);
add(
  words,
  "TEXTAFTER(text, delimiter, [instance_num], [match_mode], [match_end], [if_not_found])",
  "Extract the portion following a delimiter.",
  "Supply source and separator. Optionally set occurrence, case rule, end matching and missing result.",
  'TEXTAFTER(A2,"-",-1)',
  clean,
  "0246 (text)",
  "Get the last segment of a multi-part reference.",
  "An unavailable occurrence can return #N/A. Use a fallback to flag malformed IDs.",
  2024,
);

add(
  dates,
  "TODAY()",
  "Return the current date on recalculation.",
  "No arguments. Format the result as a date.",
  "TODAY()",
  "No input cells required. If calculated on 6 Jan 2025…",
  "6 Jan 2025 in this example, otherwise the current date",
  "Calculate overdue days relative to the report date.",
  "The date changes on recalculation. Paste values for a permanent snapshot.",
);
add(
  dates,
  "NOW()",
  "Return the current date and time on recalculation.",
  "No arguments. Use a date-time number format.",
  "NOW()",
  "No input cells required. Example calculation at 09:30 on 6 Jan 2025.",
  "6 Jan 2025 09:30 in this example",
  "Show the last calculation time of a status report.",
  "This is not a continuously ticking clock or a fixed audit timestamp.",
);
add(
  dates,
  "DATE(year, month, day)",
  "Build an Excel date from numeric components.",
  "Use a four-digit year and numeric month and day.",
  "DATE(A2,B2,C2)",
  "A2 = 2025, B2 = 1 and C2 = 6.",
  "6 Jan 2025 with date formatting",
  "Combine split date columns after import.",
  "Out-of-range days and months can roll into another period. Validate input components.",
);
add(
  dates,
  "YEAR(serial_number)",
  "Extract the calendar year.",
  "serial_number is a valid Excel date value.",
  "YEAR(A2)",
  plan,
  "2025",
  "Group transactions by calendar year.",
  "Fiscal years can cross January. Shift the date before extracting the year if needed.",
);
add(
  dates,
  "MONTH(serial_number)",
  "Extract a month number from 1 to 12.",
  "serial_number is the date to inspect.",
  "MONTH(A2)",
  plan,
  "1",
  "Build monthly sales groupings.",
  "Combine with YEAR to keep January records from different years separate.",
);
add(
  dates,
  "DAY(serial_number)",
  "Extract the day of the month.",
  "serial_number is a date value.",
  "DAY(B2)",
  plan,
  "10",
  "Find invoices generated on the tenth of each month.",
  "This gives the calendar day, not the day of the week.",
);
add(
  dates,
  "EOMONTH(start_date, months)",
  "Return the last date of a relative month.",
  "months is the signed offset from start_date. Zero uses its own month.",
  "EOMONTH(A2,1)",
  plan,
  "28 Feb 2025 with date formatting",
  "Set a following-month settlement deadline.",
  "A General cell may show a serial number. Apply a date format.",
);
add(
  dates,
  "EDATE(start_date, months)",
  "Move a date by whole months, using month end when the day does not exist.",
  "start_date anchors the calculation. Positive months move forward and negative months move back.",
  "EDATE(A2,3)",
  plan,
  "6 Apr 2025 with date formatting",
  "Calculate a quarterly renewal date.",
  "Repeated moves from a short month can shift the day. Anchor each cycle to the original date.",
);
add(
  dates,
  "NETWORKDAYS(start_date, end_date, [holidays])",
  "Count Monday-to-Friday workdays including both qualifying endpoints.",
  "Supply start and end dates plus an optional range of holiday dates.",
  "NETWORKDAYS(A2,B2,C2)",
  plan + " C2 = 8 Jan 2025 (holiday).",
  "4",
  "Count billable weekdays in a reporting period.",
  "Use NETWORKDAYS.INTL for different weekends. Exclude holidays as real dates.",
);
add(
  dates,
  "WORKDAY(start_date, days, [holidays])",
  "Shift by a number of working days, skipping Saturday and Sunday.",
  "days is a signed offset from start_date. Optionally exclude listed holidays.",
  "WORKDAY(A2,5)",
  plan,
  "13 Jan 2025 with date formatting",
  "Calculate a five-business-day delivery target.",
  "A positive offset begins counting after the starting day. Holidays must be supplied explicitly.",
);
add(
  dates,
  "WEEKDAY(serial_number, [return_type])",
  "Return a day-of-week code.",
  "Use an Excel date. return_type 2 makes Monday 1 and Sunday 7.",
  "WEEKDAY(A2,2)",
  plan,
  "1",
  "Flag weekend visits with a code greater than five.",
  "The default starts at Sunday. Specify the convention explicitly.",
);
add(
  dates,
  "DAYS(end_date, start_date)",
  "Calculate the signed difference in days between dates.",
  "Pass the end date first and start date second.",
  "DAYS(B2,A2)",
  plan,
  "4",
  "Measure elapsed processing time in calendar days.",
  "Reversed dates give a negative result. Inclusive calendar counts may require adding one.",
);
add(
  dates,
  "TIME(hour, minute, second)",
  "Build a time of day as a fraction of one day.",
  "Provide numeric hours, minutes and seconds.",
  "TIME(A2,B2,0)",
  "A2 = 9 hours and B2 = 30 minutes.",
  "09:30 with hh:mm formatting",
  "Assemble shift start times.",
  "Hours wrap at 24. For durations over one day divide total hours by 24 and format as [h]:mm.",
);

add(
  stats,
  "AVERAGE" + more,
  "Find the arithmetic mean of numeric inputs.",
  rangeArgs,
  "AVERAGE(B2:B5)",
  sales,
  "25",
  "Estimate average order value.",
  "Zeros count but empty cells do not. A range without numbers returns #DIV/0!.",
);
add(
  stats,
  "COUNT(value1, [value2], …)",
  "Count numeric values, including Excel dates, in referenced ranges.",
  "Supply one or more values or ranges to inspect.",
  "COUNT(B2:B5)",
  sales,
  "4",
  "Verify the count of numeric transactions.",
  "Text-formatted numerals in cells are ignored.",
);
add(
  stats,
  "COUNTA(value1, [value2], …)",
  "Count nonempty cells including text, errors and logical values.",
  "Supply the cells or ranges to inspect.",
  "COUNTA(A2:A5)",
  'A2 = North, A3 is empty, A4 = 0 and A5 contains ="".',
  "3",
  "Check how many records have some content.",
  "A formula returning an empty string still counts.",
);
add(
  stats,
  "COUNTBLANK(range)",
  "Count empty cells and formulas returning an empty string.",
  "range is the block to check for blanks.",
  "COUNTBLANK(A2:A5)",
  'A2 = North, A3 is empty, A4 = 0 and A5 contains ="".',
  "2",
  "Identify missing-looking fields in an upload.",
  "Space characters are content. COUNTBLANK is not always the complement of COUNTA.",
);
add(
  stats,
  "MAX" + more,
  "Find the largest numeric value.",
  rangeArgs,
  "MAX(B2:B5)",
  sales,
  "50",
  "Report the largest sale of the day.",
  "A range without any numbers returns zero. Verify the numeric count.",
);
add(
  stats,
  "MIN" + more,
  "Find the smallest numeric value.",
  rangeArgs,
  "MIN(B2:B5)",
  sales,
  "10",
  "Find the lowest transaction amount.",
  "Zero values count. Use MINIFS to exclude them if required.",
);
add(
  stats,
  "MEDIAN" + more,
  "Return the middle value after sorting or the average of the two middle values.",
  rangeArgs,
  "MEDIAN(B2:B5)",
  sales,
  "20",
  "Estimate a typical ticket size when large sales skew the mean.",
  "Include all relevant zeros. Excluding zero-value orders changes the middle position.",
);
add(
  stats,
  "MODE.SNGL" + more,
  "Find a most frequently repeated number.",
  rangeArgs,
  "MODE.SNGL(B2:B5)",
  sales,
  "20",
  "Identify a common order size.",
  "If no value repeats the result is #N/A. Use MODE.MULT for multiple modes.",
);
add(
  stats,
  "RANK(number, ref, [order])",
  "Return a competitive rank with ties sharing a position.",
  "number is the score and ref contains the scores. Use 0 for highest first and 1 for lowest first.",
  "RANK(B3,$B$2:$B$5,0)",
  sales,
  "2",
  "Rank sales amounts in a legacy report.",
  "Ties leave gaps in subsequent ranks. Prefer RANK.EQ for new workbooks.",
);
add(
  stats,
  "RANK.EQ(number, ref, [order])",
  "Rank equal values at the best position they share.",
  "Give the target, comparison range and optional order. A nonzero order ranks low values first.",
  "RANK.EQ(B2,$B$2:$B$5,0)",
  sales,
  "4",
  "Publish a performance leaderboard.",
  "This is not a dense rank. Both 20s occupy second place and 10 is fourth.",
);
add(
  stats,
  "LARGE(array, k)",
  "Return the kth largest number.",
  "array supplies numbers and k specifies a position starting at one.",
  "LARGE(B2:B5,2)",
  sales,
  "20",
  "Set the cutoff for the top two sales.",
  "Repeated values occupy separate positions. Invalid k returns #NUM!.",
);
add(
  stats,
  "SMALL(array, k)",
  "Return the kth smallest number.",
  "array supplies numbers and k gives a one-based position.",
  "SMALL(B2:B5,2)",
  sales,
  "20",
  "Find the second-lowest bid in a tender.",
  "A k below one or above the numeric count returns #NUM!.",
);
add(
  stats,
  "STDEV.S" + more,
  "Estimate the sample standard deviation using an n−1 denominator.",
  rangeArgs,
  "STDEV.S(B2:B4)",
  "B2:B4 = 10, 20, 30.",
  "10",
  "Estimate variability in a sample of delivery times.",
  "Fewer than two numeric observations gives #DIV/0!. Use STDEV.P for a whole population.",
);
add(
  stats,
  "STDEV.P" + more,
  "Measure dispersion for an entire population.",
  rangeArgs,
  "STDEV.P(B2:B3)",
  "B2:B3 = 10, 20.",
  "5",
  "Measure variation across all outlets when both are included.",
  "For a sample drawn from a larger population, use STDEV.S instead.",
);
add(
  stats,
  "PERCENTILE.INC(array, k)",
  "Find a percentile using inclusive endpoints and linear interpolation.",
  "array supplies observations. k ranges from 0 to 1 inclusive.",
  "PERCENTILE.INC(B2:B5,0.75)",
  sales,
  "27.5",
  "Estimate a 75th-percentile sales threshold.",
  "Enter 0.75 or 75%, not 75. Values outside the interval return #NUM!.",
);

const criteria = "criteria_range1, criteria1, [criteria_range2, criteria2], …)";
const pairs =
  "Follow with one or more equal-sized range and condition pairs. All tests must pass on the same row.";
add(
  cond,
  "SUMIF(range, criteria, [sum_range])",
  "Total numbers meeting one condition.",
  "Test range against criteria. Sum the corresponding cells of sum_range or use range itself if omitted.",
  'SUMIF(A2:A5,"East",B2:B5)',
  orders,
  "30",
  "Total revenue for a selected branch.",
  "Align the start and size of both ranges to avoid summing the wrong rows.",
);
add(
  cond,
  "SUMIFS(sum_range, " + criteria,
  "Sum values that meet every supplied condition.",
  "Start with the amounts. " + pairs,
  'SUMIFS(B2:B5,A2:A5,"East",C2:C5,"Paid")',
  orders,
  "30",
  "Calculate collected revenue by region.",
  "The amount range comes first here, unlike SUMIF. Unequal range sizes can cause #VALUE!.",
);
add(
  cond,
  "COUNTIF(range, criteria)",
  "Count cells that match one rule.",
  "Select the range, then a value, pattern or comparison expression.",
  'COUNTIF(B2:B5,">=20")',
  orders,
  "3",
  "Count orders at or above the review limit.",
  'Quote operators. For a threshold in D2 use ">="&D2.',
);
add(
  cond,
  "COUNTIFS(" + criteria,
  "Count records passing all given tests.",
  pairs.replace("Follow with", "Supply"),
  'COUNTIFS(C2:C5,"Open",B2:B5,">20")',
  orders,
  "1",
  "Count large unpaid orders.",
  "Criteria are combined with AND. Use separate counts for mutually exclusive alternatives.",
);
add(
  cond,
  "AVERAGEIF(range, criteria, [average_range])",
  "Average numeric entries meeting a single rule.",
  "Test range against criteria. Optionally average a separate aligned range.",
  'AVERAGEIF(C2:C5,"Open",B2:B5)',
  orders,
  "35",
  "Estimate the typical size of outstanding invoices.",
  "No qualifying numeric values gives #DIV/0!.",
);
add(
  cond,
  "AVERAGEIFS(average_range, " + criteria,
  "Calculate a mean for records that pass several tests.",
  "Start with the numeric field. " + pairs,
  'AVERAGEIFS(B2:B5,C2:C5,"Paid",A2:A5,"East")',
  orders,
  "15",
  "Estimate average paid order size by territory.",
  "Check for empty groups before interpreting #DIV/0! as a zero average.",
);
add(
  cond,
  "MAXIFS(max_range, " + criteria,
  "Find the largest number meeting the criteria.",
  "Start with the values to compare. " + pairs,
  'MAXIFS(B2:B5,C2:C5,"Paid")',
  orders,
  "20",
  "Identify the largest settled invoice.",
  "An empty match set gives zero. Check COUNTIFS to distinguish missing rows.",
  2019,
);
add(
  cond,
  "MINIFS(min_range, " + criteria,
  "Find the smallest number meeting the criteria.",
  "Start with the values to compare. " + pairs,
  'MINIFS(B2:B5,C2:C5,"Open")',
  orders,
  "20",
  "Identify the smallest unsettled invoice.",
  "An empty match set gives zero. Use an extra condition if actual zero amounts should also be excluded.",
  2019,
);

add(
  arrays,
  "FILTER(array, include, [if_empty])",
  "Return rows or columns selected by a Boolean test.",
  "array is the source and include is a matching Boolean vector. The optional third input handles zero matches.",
  'FILTER(A2:B5,C2:C5="Open","None")',
  orders,
  "Two rows of two columns – West, 20 / North, 50",
  "Produce a live queue of open orders.",
  "Without if_empty, no matches can give #CALC!. " + spill,
  2021,
);
add(
  arrays,
  "SORT(array, [sort_index], [sort_order], [by_col])",
  "Return a sorted copy of a range.",
  "Choose the range, one-based key position, order (1 ascending or -1 descending) and optionally TRUE to sort columns.",
  "SORT(A2:B4,2,-1)",
  prices,
  "Three rows – P3, 25 / P2, 18 / P1, 12",
  "Arrange a product list from highest to lowest price.",
  "The sort index must be within the selected block. " + spill,
  2021,
);
add(
  arrays,
  "SORTBY(array, by_array1, [sort_order1], [by_array2, sort_order2], …)",
  "Sort records using one or more aligned keys.",
  "Supply the output range followed by key ranges and their directions (1 ascending or -1 descending).",
  "SORTBY(A2:A4,B2:B4,-1)",
  prices,
  "P3, P2, P1 down one column",
  "Rank product IDs by a separate price column.",
  "Mismatched key lengths cause #VALUE!. " + spill,
  2021,
);
add(
  arrays,
  "UNIQUE(array, [by_col], [exactly_once])",
  "List distinct entries or only those appearing once.",
  "Select the source. Set by_col to TRUE to compare columns and exactly_once to TRUE to drop all repeated entries.",
  "UNIQUE(A2:A5)",
  orders,
  "East, West, North down one column",
  "Create a region picker from transaction rows.",
  "Extra spaces create distinct labels. " + spill,
  2021,
);
add(
  arrays,
  "SEQUENCE(rows, [columns], [start], [step])",
  "Generate a rectangular series of numbers.",
  "Set height and optional width, starting value and increment. Omitted optional values default to 1.",
  "SEQUENCE(B2,1,101,1)",
  "B2 = 4 desired labels.",
  "101, 102, 103, 104 down one column",
  "Build sequential labels for a packing list.",
  "The sequence regenerates if inputs change. Freeze permanent identifiers as values. " +
    spill,
  2021,
);
add(
  arrays,
  "TAKE(array, rows, [columns])",
  "Return a slice from the beginning or end of a range.",
  "Pass the source and signed row count. An optional column count crops width. Negative counts start from the end.",
  "TAKE(A2:B4,-2)",
  prices,
  "Two rows – P2, 18 / P3, 25",
  "Show the last two products entered.",
  "A zero row count produces #CALC!. " + spill,
  2024,
);
add(
  arrays,
  "DROP(array, rows, [columns])",
  "Exclude leading or trailing rows or columns.",
  "Give the source and counts to discard. Negative counts remove entries from the end.",
  "DROP(A2:B4,1)",
  prices,
  "Two rows – P2, 18 / P3, 25",
  "Skip a previously processed record in a staging preview.",
  "Dropping all records produces #CALC!. " + spill,
  2024,
);
add(
  arrays,
  "VSTACK(array1, [array2], …)",
  "Append blocks vertically in the given order.",
  "Supply ranges whose columns represent the same fields.",
  "VSTACK(A2:B3,A4:B4)",
  prices,
  "Three rows – P1, 12 / P2, 18 / P3, 25",
  "Consolidate branch tables with identical columns.",
  "Narrower blocks get #N/A padding. Align headers before stacking. " + spill,
  2024,
);
add(
  arrays,
  "HSTACK(array1, [array2], …)",
  "Place ranges side by side without matching keys.",
  "Provide arrays in the desired left-to-right order.",
  "HSTACK(A2:A5,C2:C5)",
  orders,
  "Four rows – East, Paid / West, Open / East, Paid / North, Open",
  "Return nonadjacent fields as a compact status list.",
  "Shorter arrays receive #N/A padding. Ensure row order matches. " + spill,
  2024,
);
add(
  arrays,
  "TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])",
  "Split delimited text into a grid.",
  "Choose source, column and optional row separators. Further options skip empty fields, ignore case or pad short rows.",
  'TEXTSPLIT(A2,",")',
  'A2 contains the single string "P2,18,Open".',
  "P2, 18, Open in three columns",
  "Separate simple comma-delimited order fields.",
  "Quoted commas in real CSV require a CSV parser. " + spill,
  2024,
);

const streams =
  "B2:B4 cash flows = -1000 today, 550 in year one, 605 in year two.";
const periods = "Use a rate per period and a count of periods. ";
add(
  finance,
  "PMT(rate, nper, pv, [fv], [type])",
  "Calculate a fixed payment at a constant interest rate.",
  periods +
    "pv is principal, fv is the desired ending balance and type is 0 for end or 1 for beginning.",
  "PMT(B2,B3,B4)",
  "B2 = 10% yearly rate, B3 = 2 yearly payments and B4 = 1000 borrowed.",
  "−576.19 rounded to two decimals",
  "Estimate a level annual payment before fees.",
  "Cash paid out has the opposite sign to the loan received. Align the rate with payment frequency.",
);
add(
  finance,
  "PV(rate, nper, pmt, [fv], [type])",
  "Discount regular payments or a future balance to the present.",
  periods +
    "pmt is recurring cash flow, fv is terminal cash flow and type selects end (0) or start (1).",
  "PV(10%,2,0,-B2)",
  "B2 = 1210 required in two years.",
  "1000",
  "Estimate the deposit needed for a future obligation.",
  "Treat deposits and withdrawals as opposite signs. A positive future receipt yields a negative present outlay.",
);
add(
  finance,
  "FV(rate, nper, pmt, [pv], [type])",
  "Calculate an ending value under constant growth and regular payments.",
  periods +
    "pmt is periodic cash flow, pv is the initial amount and type selects end (0) or start (1).",
  "FV(10%,2,0,-B2)",
  "B2 = 1000 invested today.",
  "1210",
  "Project a reserve with no further contributions.",
  "A positive deposit can produce a negative final value. Follow the cash-flow sign convention.",
);
add(
  finance,
  "NPV(rate, value1, [value2], …)",
  "Discount equally spaced future cash flows to the present.",
  "rate is the discount per period. Values begin at the end of period one and follow chronological order.",
  "B2+NPV(10%,B3:B4)",
  streams,
  "0 after rounding to cents",
  "Compare the discounted value of receipts with the initial outlay.",
  "Add time-zero cash flow separately. Enter zero for an empty period to preserve timing.",
);
add(
  finance,
  "IRR(values, [guess])",
  "Estimate the periodic discount rate that makes net present value zero.",
  "values are regular-interval cash flows including the initial amount. guess gives the solver a starting rate.",
  "IRR(B2:B4)",
  streams,
  "10% per year",
  "Compare modeled project returns for equally spaced annual cash flows.",
  "Include a positive and a negative amount. Failure to converge gives #NUM!. Multiple sign changes can yield multiple solutions.",
);
add(
  finance,
  "NPER(rate, pmt, pv, [fv], [type])",
  "Estimate how many periods are needed at a constant rate and payment.",
  "Specify periodic rate, payment, initial balance, optional final balance and timing (0 end, 1 start).",
  "NPER(0,-B2,B3)",
  "B2 = 100 monthly repayment and B3 = 1200 interest-free balance.",
  "12 months",
  "Schedule an interest-free staff advance.",
  "Insufficient payments can prevent repayment. Check signs and interest coverage if #NUM! appears.",
);

const check =
  "A2 contains the text 0246 entered with a leading apostrophe. B2 = 246 as a number.";
add(
  info,
  "ISBLANK(value)",
  "Check whether a referenced cell is genuinely empty.",
  "value is the cell to inspect.",
  "ISBLANK(A2)",
  'A2 contains the formula ="".',
  "FALSE",
  "Separate untouched input cells from calculated empty-looking fields.",
  "A space or a formula returning an empty string is content.",
);
add(
  info,
  "ISNUMBER(value)",
  "Check the numeric type without coercing text.",
  "value is the candidate cell or expression.",
  "ISNUMBER(A2)",
  check,
  "FALSE",
  "Flag imported quantities stored as strings.",
  "Excel dates are numeric too. Validate allowed ranges separately.",
);
add(
  info,
  "ISTEXT(value)",
  "Check whether a value is stored as text.",
  "value is the input to classify.",
  "ISTEXT(A2)",
  check,
  "TRUE",
  "Confirm that padded item identifiers remain textual.",
  "A number displayed with a custom format is still numeric.",
);
add(
  info,
  "ISERROR(value)",
  "Check whether an expression returns an Excel error.",
  "value is the result or formula to inspect.",
  "ISERROR(B2/C2)",
  "B2 = 12 and C2 = 0.",
  "TRUE",
  "Flag division failures for an exception report.",
  "All error types trigger TRUE. Use ISNA to isolate missing matches.",
);
add(
  info,
  "ISNA(value)",
  "Identify just the #N/A error.",
  "value is the input or lookup result.",
  'ISNA(MATCH("P7",A2:A4,0))',
  prices,
  "TRUE",
  "Mark missing catalog entries for follow-up.",
  'Literal text "#N/A" differs from an actual Excel error.',
);
add(
  info,
  "ISFORMULA(reference)",
  "Check whether a cell contains a formula.",
  "reference is the source cell address.",
  "ISFORMULA(B2)",
  "B2 contains =10+5.",
  "TRUE",
  "Detect formulas replaced by hard-coded values.",
  "TRUE does not guarantee a correct formula. Inspect the expression as well.",
);
add(
  info,
  "ISLOGICAL(value)",
  "Check whether a result is a Boolean.",
  "value may be a reference or comparison.",
  "ISLOGICAL(A2)",
  "A2 contains the text TRUE entered with a leading apostrophe.",
  "FALSE",
  "Validate imported yes/no flags before applying logical tests.",
  "Text labels TRUE and FALSE are not Boolean values.",
);
add(
  info,
  "ISEVEN(number)",
  "Test whether the integer portion of a number is even.",
  "number is the numeric value to check.",
  "ISEVEN(ROW(A2))",
  orders,
  "TRUE",
  "Build a conditional formatting rule for alternating rows.",
  "Decimals are truncated. This does not test whether the original number was an integer.",
);

add(
  advanced,
  "LET(name1, name_value1, [name2, name_value2], …, calculation)",
  "Name intermediate results inside a formula.",
  "Define local name and value pairs. End with an expression that returns the result.",
  "LET(total,SUM(B2:B5),total*0.9)",
  sales,
  "90",
  "Make a discount calculation easier to audit.",
  "Avoid names that resemble cell addresses. The final argument must evaluate to a result.",
  2021,
);
add(
  advanced,
  "LAMBDA([parameter1, parameter2, …], calculation)",
  "Define a reusable function with named inputs.",
  "List the input names followed by the result expression. Invoke directly with parentheses or save it as a defined name.",
  "LAMBDA(amount,rate,amount*(1-rate))(B5,10%)",
  sales,
  "45",
  "Standardize a discount rule across several reports.",
  "An uncalled LAMBDA in a cell returns #CALC!. Passing the wrong number of values returns #VALUE!.",
  2024,
);
add(
  advanced,
  "SUBTOTAL(function_num, ref1, [ref2], …)",
  "Aggregate filtered data while ignoring nested SUBTOTAL results.",
  "Select an operation, then its ranges. 9 sums including manually hidden rows and 109 also excludes manually hidden rows. Both ignore filtered-out rows.",
  "SUBTOTAL(109,B2:B5)",
  sales + " Hide row 3 manually.",
  "80",
  "Show a visible-only sales total after hiding an exception.",
  "This visibility behavior applies to rows. Hidden columns are not excluded in the same way.",
);
add(
  advanced,
  "AGGREGATE(function_num, options, array, [k])",
  "Apply an operation with control over omitted values.",
  "In array form, provide the operation, ignore options, source and any required position k. Here 14 means LARGE and 6 skips errors.",
  "AGGREGATE(14,6,B2:B5,2)",
  "B2:B5 = 10, =NA(), 20, 50.",
  "20",
  "Find the second-largest valid amount while pending entries contain errors.",
  "Option 6 still includes hidden rows. Use a suitable option and a direct range for hidden-row logic.",
);
add(
  advanced,
  "SUMPRODUCT(array1, [array2], …)",
  "Multiply corresponding entries and total the products.",
  "Pass equal-sized numeric arrays. Each position contributes one product.",
  "SUMPRODUCT(B2:B4,C2:C4)",
  "B2:B4 quantities = 2, 3, 1. C2:C4 prices = 10, 20, 30.",
  "110",
  "Calculate the extended order total without helper columns.",
  "Different array dimensions return #VALUE!. Bound the ranges for faster recalculation.",
);
add(
  advanced,
  "BYROW(array, lambda)",
  "Evaluate one calculation per row and spill the results vertically.",
  "array contains the data. lambda accepts one row and must return a single result.",
  "BYROW(B2:C3,LAMBDA(line,SUM(line)))",
  "B2:C3 rows = 10, 20 / 5, 15.",
  "30 and 20 down one column",
  "Total two departments for each branch.",
  "Returning multiple values per row gives #CALC!. " + spill,
  2024,
);
add(
  advanced,
  "FORMULATEXT(reference)",
  "Display a referenced formula as text.",
  "reference points to a cell containing a formula.",
  "FORMULATEXT(C2)",
  sales + " C2 contains =SUM(B2:B5).",
  "=SUM(B2:B5) as text",
  "Document a key calculation beside its output.",
  "A constant or a protected hidden formula can return #N/A.",
);
