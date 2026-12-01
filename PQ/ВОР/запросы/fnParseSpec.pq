(inputText as any) =>
let
    val = if inputText = null then "" else Text.From(inputText),
    lines = List.Select(Text.Split(val, "#(lf)"), each Text.Trim(_) <> ""),
    
    ProcessLine = (line as text) as record =>
        let
            upperLine = Text.Upper(line),
            // Маркер спецификации: полная запись «.СО» или короткая «.С» (шифр
            // спецификации заканчивается на «.С»: «ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14.»).
            // Короткая запись принимается, только если сразу за «.С» нет буквы.
            posLong = Text.PositionOf(upperLine, ".СО"),
            posShortList = List.RemoveNulls(
                List.Transform(
                    {".С ", ".С.", ".С,", ".С;", ".С(", ".С)"},
                    each let p = Text.PositionOf(upperLine, _) in if p = -1 then null else p
                )
            ),
            posLastShort = Text.PositionOf(upperLine, ".С", Occurrence.Last),
            posShort = if List.IsEmpty(posShortList) then
                           (if posLastShort = Text.Length(upperLine) - 2 then posLastShort else -1)
                       else List.Min(posShortList),
            posSpec = if posLong >= 0 then posLong else posShort,
            markerLen = if posLong >= 0 then 3 else 2,
            
            shifr = if posSpec > -1 then Text.Trim(Text.Range(line, 0, posSpec)) else Text.Trim(line),
            listyRaw = if posSpec > -1 then Text.Range(line, posSpec + markerLen, Text.Length(line) - posSpec - markerLen) else "",
            
            firstDigit = 
                let
                    positions = List.RemoveNulls(
                        List.Transform(
                            {"0".."9"},
                            each 
                                let p = Text.PositionOf(listyRaw, _, Occurrence.First) 
                                in if p = -1 then null else p
                        )
                    )
                in
                    if List.IsEmpty(positions) then -1 else List.Min(positions),
            
            listyCut = if firstDigit > -1 then Text.Range(listyRaw, firstDigit, Text.Length(listyRaw) - firstDigit) else Text.Trim(listyRaw),
            // скобки и ";" - разделители; длинные тире ("–", "—", "−") - диапазон, как "-"
            step1_fixed = List.Accumulate(
                {{"(", ","}, {")", ","}, {";", ","}, {"–", "-"}, {"—", "-"}, {"−", "-"}},
                listyCut, (s, p) => Text.Replace(s, p{0}, p{1})),
            step2 = Text.Combine(
                List.Select(
                    Text.ToList(step1_fixed),
                    each Text.PositionOf("0123456789,-.", _) >= 0
                ),
                ""
            ),
            step2_clean = Text.Replace(Text.Replace(step2, ",-", "-"), "-,", "-"),
            step2_dots = Text.Replace(Text.Replace(step2_clean, "-.", "-"), ".-", "-"),
            step3 = List.Select(List.Transform(Text.Split(step2_dots, ","), each Text.Trim(_, ".")), each _ <> ""),
            cleaned = Text.Combine(step3, ","),
            
            Expanded = List.Combine(
                List.Transform(Text.Split(cleaned, ","), (item) =>
                    let
                        parts = Text.Split(item, "-"),
                        count = List.Count(parts)
                    in
                        if count = 2 then
                            let
                                startParts = Text.Split(parts{0}, "."),
                                endParts = Text.Split(parts{1}, "."),
                                prefixStart = List.RemoveLastN(startParts, 1),
                                prefixEnd = List.RemoveLastN(endParts, 1),
                                isSameLevel = (prefixStart = prefixEnd)
                            in
                                if isSameLevel then
                                    let
                                        s = try Number.FromText(List.Last(startParts)) otherwise null,
                                        e = try Number.FromText(List.Last(endParts)) otherwise null
                                    in
                                        if s <> null and e <> null and e >= s then
                                            let
                                                prefixStr = if List.IsEmpty(prefixStart) then "" else Text.Combine(prefixStart, ".") & ".",
                                                nums = List.Numbers(s, e - s + 1)
                                            in
                                                List.Transform(nums, each prefixStr & Text.From(_))
                                        else
                                            {item}
                                else
                                    {"ОШИБКА_УРОВНЕЙ(" & item & ")"}
                        else
                            {item}
                )
            ),
            finalListyText = Text.Combine(Expanded, ",")
        in
            [Шифр = shifr, Листы = finalListyText],
    
    parsed = List.Transform(lines, ProcessLine),
    uniqueShifrs = List.Distinct(
        List.Select(List.Transform(parsed, each _[Шифр]), each _ <> "")
    ),
    allSheets = List.Distinct(
        List.Select(
            List.Combine(List.Transform(parsed, each Text.Split(_[Листы], ","))),
            each _ <> ""
        )
    ),
    
    finalShifr = Text.Combine(uniqueShifrs, "#(lf)"),
    finalListy = Text.Combine(allSheets, ",")
in
    [ШифрРДСО = finalShifr, NППРДСО = finalListy]
