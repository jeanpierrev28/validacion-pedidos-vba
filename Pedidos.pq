// Consulta: Pedidos  (se carga en la hoja "Datos" como tabla tblPedidos)
// Agrega columnas estandarizadas SIN borrar las originales: la macro VBA compara
// original vs estandarizada para detectar errores de formato. Luego asigna tipos.
let
  Origen = Pedidos_Raw,
  DepStd = Table.AddColumn(Origen, "departamento_std", each Text.Upper(Text.Trim([departamento])), type text),
  EstStd = Table.AddColumn(DepStd, "estado_std", each Text.Upper(Text.Trim([estado])), type text),
  Tipos = Table.TransformColumnTypes(EstStd, {{"fecha_pedido", type date}, {"fecha_entrega", type date}, {"cantidad", Int64.Type}, {"monto", type number}}, "en-US")
in
  Tipos
