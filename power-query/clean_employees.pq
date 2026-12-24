let
    Source = Csv.Document(File.Contents("C:\Users\Muñoz\Documents\HRIS Portfolio\hr_employees_raw.csv"),[Delimiter=",", Columns=11, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    // 1. Remove duplicate Employee_ID rows
    RemovedDuplicates = Table.Distinct(PromotedHeaders, {"Employee_ID"}),
    // 2. Trim trailing whitespace in Location ("Lisbon " -> "Lisbon")
    TrimmedLocation = Table.TransformColumns(RemovedDuplicates, {{"Location", Text.Trim, type text}}),
    // 3. Standardize inconsistent date separators ("/" -> "-") before typing as Date
    NormalizedDates = Table.ReplaceValue(TrimmedLocation, "/", "-", Replacer.ReplaceText, {"Hire_Date", "Termination_Date"}),
    TypedColumns = Table.TransformColumnTypes(NormalizedDates, {
        {"Employee_ID", type text},
        {"Department", type text},
        {"Location", type text},
        {"Contract_Type", type text},
        {"Gender", type text},
        {"Hire_Date", type date},
        {"Termination_Date", type date},
        {"Employment_Status", type text},
        {"Separation_Reason", type text},
        {"Annual_Gross_Salary_EUR", Int64.Type},
        {"Engagement_Score_5pt", type number}
    })
in
    TypedColumns
