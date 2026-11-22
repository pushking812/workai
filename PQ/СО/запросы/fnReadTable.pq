// Строки одной таблицы документа из листа `ДанныеДокументов` (замена `fnReadCsv`).
// Контракт прежний: канонические колонки, `Таблица` первым столбцом, `ИмяФайла` последним.
(имяФайла as text, номерТаблицы as number) =>
let
    // Строки своей таблицы: строки других документов книги отбрасываются
    Отобрано = Table.SelectRows(ДанныеДокументов, each [ИмяФайла] = имяФайла and [Таблица] = номерТаблицы),

    // Служебные столбцы листа в данные не идут: `КлючФайла` уже разобран в `СписокФайлов`,
    // `ИмяФайла` и `Таблица` добавляются ниже, шифр/изм./дата приходят из списка файлов
    БезСлужебных = Table.RemoveColumns(Отобрано,
        {"КлючФайла", "ИмяФайла", "Таблица", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм"}, MissingField.Ignore),

    // Пустые строки (все ячейки null или пробелы) удаляем, как `БезПустых` при чтении CSV
    БезПустых = Table.SelectRows(БезСлужебных,
        each List.AnyTrue(List.Transform(Record.FieldValues(_), each _ <> null and Text.Trim(Text.From(_)) <> ""))),

    // Столбцы других документов книги в этой таблице пусты: убираем, чтобы набор был как у CSV
    ТолькоСвои = Table.SelectColumns(БезПустых,
        List.Select(Table.ColumnNames(БезПустых), each List.NonNullCount(Table.Column(БезПустых, _)) > 0)),

    // Первая строка данных вида 1;3;4;5... (нумерация граф) - не данные
    ЭтоНумерация = (r as record) as logical =>
        let
            значения = List.Select(Record.FieldValues(r), each _ <> null and Text.Trim(Text.From(_)) <> "")
        in
            not List.IsEmpty(значения) and List.AllTrue(
                List.Transform(значения, each (try Number.From(Text.Trim(Text.From(_))) otherwise null) <> null)
            ),
    БезНумерации = if Table.RowCount(ТолькоСвои) > 0 and ЭтоНумерация(ТолькоСвои{0})
        then Table.Skip(ТолькоСвои, 1)
        else ТолькоСвои,

    ДобавленаТаблица = Table.AddColumn(БезНумерации, "Таблица", each номерТаблицы, Int64.Type),
    ТаблицаПервой = Table.ReorderColumns(ДобавленаТаблица,
        {"Таблица"} & List.RemoveItems(Table.ColumnNames(БезНумерации), {"Таблица"})),
    Нормализованные = fnRenameToCanonical(ТаблицаПервой, СправочникКолонок, {"Таблица"}),
    ДобавленоИмяФайла = Table.AddColumn(Нормализованные, "ИмяФайла", each имяФайла, type text),
    Буфер = Table.Buffer(ДобавленоИмяФайла)
in
    Буфер
