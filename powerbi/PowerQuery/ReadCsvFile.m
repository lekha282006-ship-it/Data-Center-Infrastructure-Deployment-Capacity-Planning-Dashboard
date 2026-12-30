// Shared UTF-8 CSV loader; the DataFolder query is configured locally.
(FileName as text, ColumnTypes as list) as table =>
let
    Source = Binary.Buffer(
        File.Contents(DataFolder & "\" & FileName)
    ),
    Csv = Csv.Document(
        Source,
        [Delimiter = ",", Encoding = 65001, QuoteStyle = QuoteStyle.Csv]
    ),
    Promoted = Table.PromoteHeaders(Csv, [PromoteAllScalars = true]),
    CleanHeaders = Table.TransformColumnNames(
        Promoted,
        each Text.Trim(Text.Clean(Text.Replace(_, Character.FromNumber(65279), "")))
    ),
    Typed = Table.TransformColumnTypes(CleanHeaders, ColumnTypes, "en-US")
in
    Typed
