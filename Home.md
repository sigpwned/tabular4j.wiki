Welcome to the tabular4j wiki!

# Next Generation Design

Right now, there is an "impedance mismatch" between how CSV and Excel are handled. In CSV, everything is a String, and mappers are responsible for mapping from String to the desired type. In Excel, everything is an Apache POI cell, and mappers are responsible for mapping from Cell to the desired type. This makes it impossible to create "universal mappers."

After looking into the Excel file format, it looks like something closer to this could get some mileage:

* Values have type: String, Double, or Boolean. If the cell is populated, then exactly one would be present. Otherwise, exactly 0 would be present, and the cell is effectively null-valued. This is a direct match to the Excel format, and it's easy to see how CSV would be mapped to it (everything is a String). Excel's official format is every cell is one of: (string, boolean, numeric, error, formula). For formula, there is a cached value.
* Formats are used as type hints. In Excel, a format can be classified as date, elapsed, general, number, text. (See org.apache.poi.ss.format. CellFormatType. From a cell, use `CellFormatType type = CellFormat.getInstance(cell.getCellStyle().getDataFormatString()).getType();`, per ChatGPT). These could easily be given as type hints, with similar values.
* A "new" universal value mapper can be defined that takes these values (String, Double, Boolean) and a type hint (DATE, ELAPSED, GENERAL, NUMBER, TEXT), and returns a T. This can work for CSV (value always String or null, and format hint always null). This can work for Excel (it's designed around it.) 

# Other Applications

It sounds like other apps could work in this framework, but do not share the actual design.

## ODF

For ODF, use ODF Toolkit https://tdf.github.io/odftoolkit/.

It looks like values have a "standard" format, and then a "formatted" format. This will help with type inferences, but may confuse formatting. For example:

```xml
<table:table-cell office:value-type="date"
                  office:date-value="2025-09-03"
                  table:style-name="ce1">
  <text:p>09/03/2025</text:p>
</table:table-cell>

<table:table-cell office:value-type="time"
                  office:time-value="PT11H34M"
                  table:style-name="ce2">
  <text:p>11:34 AM</text:p>
</table:table-cell>
```

From ChatGPT:

How ODF stores values (vs Excel)
* ODF cells carry an explicit value type on the cell itself via office:value-type: "string", "boolean", "float", "date", "time", "percentage", "currency"
* The value is stored in a typed attribute, e.g.: office:string-value, office:boolean-value, office:value (for floats/percent/currency), office:date-value (ISO-8601), office:time-value (ISO-8601)
* Formatting is separate: a cell may reference a data style (style:data-style-name) whose definition lives in styles, e.g. number:number-style, number:date-style, number:time-style, number:currency-style, number:percentage-style, number:text-style.
* Formulas (table:formula) typically come with a cached value + value-type, so you can treat them like Excel formulas-with-cached-result.

So, unlike Excel (where dates/times are numbers and you infer “temporal” from the format), ODF tells you directly that a value is a date or a time.

You can use either the Simple API (org.odftoolkit.simple) or drop to ODFDOM (org.odftoolkit.odfdom.dom.*). The Simple API is, well, simpler.

```java
enum FormatFamily { GENERAL, NUMERIC, TEMPORAL, TEXTUAL }

public final class OdsCellReader {

  static final class Extracted {
    public final String stringValue;
    public final Boolean booleanValue;
    public final Double numberValue;
    public final FormatFamily hint;
    Extracted(String s, Boolean b, Double n, FormatFamily h) {
      this.stringValue = s; this.booleanValue = b; this.numberValue = n; this.hint = h;
    }
  }

  public static Extracted extract(Cell cell) {
    // Cell.ValueType is an enum in the Simple API
    Cell.ValueType vt = cell.getValueType(); // STRING, BOOLEAN, FLOAT, DATE, TIME, PERCENTAGE, CURRENCY, EMPTY

    switch (vt) {
      case STRING:
        return new Extracted(cell.getStringValue(), null, null, FormatFamily.TEXTUAL);

      case BOOLEAN:
        return new Extracted(null, cell.getBooleanValue(), null, FormatFamily.NUMERIC /* or TEXTUAL if you prefer */);

      case FLOAT:
        return new Extracted(null, null, cell.getDoubleValue(), FormatFamily.NUMERIC);

      case PERCENTAGE:
      case CURRENCY:
        // These are still numbers (different data styles). Keep numeric.
        return new Extracted(null, null, cell.getDoubleValue(), FormatFamily.NUMERIC);

      case DATE:
        // Simple API exposes a java.util.Date; convert if you like
        java.util.Date d = cell.getDateValue();
        double serial = cell.getDoubleValue(); // numeric form also available
        return new Extracted(null, null, serial, FormatFamily.TEMPORAL);

      case TIME:
        // Often ISO-8601 local time; toolkit typically gives double as fraction-of-day too
        double t = cell.getDoubleValue();
        return new Extracted(null, null, t, FormatFamily.TEMPORAL);

      case EMPTY:
      default:
        return new Extracted(null, null, null, FormatFamily.GENERAL);
    }
  }
}
```
---

📋 The official value types (ODF 1.2 / 1.3)
	•	string
For text values.
Stored in <text:p> content, no office:* value attribute.
	•	boolean
For true/false values.
Uses office:boolean-value="true|false".
	•	float
For general numbers.
Uses office:value="…" with an XML decimal (e.g. "123.45").
	•	currency
For currency amounts.
Uses office:value="…", plus office:currency="USD" (ISO 4217 code).
	•	percentage
For percentages.
Stored as a normalized fraction in office:value (e.g. "0.15" for 15%).
	•	date
For dates or datetimes.
Uses office:date-value="YYYY-MM-DD" or full ISO-8601 datetime (2025-09-03T14:23:00Z).
	•	time
For times or durations.
Uses office:time-value="PT11H34M00S" (ISO-8601 duration).

⸻

🧩 Extras / edge cases
	•	void is defined in the schema for “no value” (rare; usually spreadsheets just leave the attribute off).
	•	Formula cells still use one of the above types for the cached result. The formula itself is in table:formula="…".

# Do not support

I don't see a clear path to supporting Apple iWork .numbers files.