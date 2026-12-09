// Consulta: Pedidos_Raw  (solo conexion)
// Lee el CSV y deja todas las columnas como texto. La macro VBA reemplaza RUTA_CSV
// por la ruta del archivo que elijas.
let
  Origen = Csv.Document(File.Contents("RUTA_CSV"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
  Encabezados = Table.PromoteHeaders(Origen, [PromoteAllScalars=true]),
  SinBOM = Table.TransformColumnNames(Encabezados, each Text.Trim(Text.Replace(_, "#(feff)", ""))),
  Vacios = Table.ReplaceValue(SinBOM, "", null, Replacer.ReplaceValue, Table.ColumnNames(SinBOM)),
  Texto = Table.TransformColumnTypes(Vacios, List.Transform(Table.ColumnNames(Vacios), each {_, type text}))
in
  Texto
