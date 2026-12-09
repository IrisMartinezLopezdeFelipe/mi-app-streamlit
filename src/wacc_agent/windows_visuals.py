from pathlib import Path
from tempfile import TemporaryDirectory
from time import sleep

def available() -> bool:
    try:
        import pythoncom  # noqa: F401
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


def resolve_real_sheet_name(spec: dict, sheet_roles: dict, resolved_sheets: dict) -> str:
    logical_sheet = spec["source_sheet"]
    role = sheet_roles[logical_sheet]
    return resolved_sheets[role]


def selected_rows_from_spec(spec: dict) -> list[int]:
    return sorted(
        set(
            spec.get("header_rows", [])
            + spec.get("data_rows", [])
            + spec.get("spacer_rows", [])
        )
    )


def blank_output_cells(
    values: tuple[tuple[object, ...], ...],
    cells: list[list[int]],
) -> tuple[tuple[object, ...], ...]:
    blanked_values = [list(row) for row in values]
    for row_index, column_index in cells:
        if not (
            1 <= row_index <= len(blanked_values)
            and 1 <= column_index <= len(blanked_values[row_index - 1])
        ):
            raise ValueError("blank_cells debe apuntar a celdas dentro del rango exportado")
        blanked_values[row_index - 1][column_index - 1] = None
    return tuple(tuple(row) for row in blanked_values)


def apply_word_table_style(target_range, spec: dict) -> None:
    style = spec.get("word_style")
    if not style:
        return

    def excel_color(hex_color: str) -> int:
        color = hex_color.lstrip("#")
        red, green, blue = (int(color[index : index + 2], 16) for index in (0, 2, 4))
        return red + (green << 8) + (blue << 16)

    target_range.Interior.Color = excel_color(style.get("background_color", "#FFFFFF"))
    target_range.Font.Name = style.get("font_name", "Arial")
    if "font_size" in style:
        target_range.Font.Size = style["font_size"]
    target_range.Font.Color = excel_color(style.get("font_color", "#000000"))
    target_range.Font.Bold = False
    target_range.Borders.LineStyle = -4142

    column_width_ratios = style.get("column_width_ratios")
    if column_width_ratios:
        if len(column_width_ratios) != target_range.Columns.Count:
            raise ValueError("column_width_ratios debe tener un valor por cada columna")
        total_width = target_range.Width
        for column_index, ratio in enumerate(column_width_ratios, start=1):
            column = target_range.Columns(column_index)
            column.ColumnWidth = column.ColumnWidth * (total_width * ratio / column.Width)

    header_color = excel_color(style.get("header_color", "#9D1F24"))
    for row_index in style.get("header_rows", []):
        header = target_range.Rows(row_index)
        header.Font.Bold = True
        header.Font.Color = header_color

    if style.get("bold_first_column"):
        target_range.Columns(1).Font.Bold = True

    for row_index, column_index in style.get("bold_cells", []):
        target_range.Cells(row_index, column_index).Font.Bold = True

    for row_index in style.get("bold_rows", []):
        target_range.Rows(row_index).Font.Bold = True

    header_rule_after = style.get("header_rule_after")
    if header_rule_after is not None:
        border = target_range.Rows(header_rule_after).Borders(9)
        border.LineStyle = 1
        border.Color = header_color
        border.Weight = 2

    rule_color = excel_color(style.get("rule_color", "#000000"))
    for row_index in style.get("top_rule_rows", []):
        border = target_range.Rows(row_index).Borders(8)
        border.LineStyle = 1
        border.Color = rule_color
        border.Weight = 2

    for row_index in style.get("bottom_rule_rows", []):
        border = target_range.Rows(row_index).Borders(9)
        border.LineStyle = 1
        border.Color = rule_color
        border.Weight = 4 if row_index in style.get("thick_bottom_rule_rows", []) else 2

    for row_index, column_index in style.get("top_rule_cells", []):
        border = target_range.Cells(row_index, column_index).Borders(8)
        border.LineStyle = 1
        border.Color = rule_color
        border.Weight = 2

    for row_index, column_index in style.get("bottom_rule_cells", []):
        border = target_range.Cells(row_index, column_index).Borders(9)
        border.LineStyle = 1
        border.Color = rule_color
        border.Weight = 2


def apply_highlight_box(image_path: Path, spec: dict) -> None:
    box = spec.get("highlight_box")
    if not box:
        return

    left, top, right, bottom = (box[key] for key in ("left", "top", "right", "bottom"))
    if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
        raise ValueError("highlight_box debe definir límites relativos válidos entre 0 y 1")

    from PIL import Image, ImageDraw

    with Image.open(image_path) as source:
        image = source.convert("RGBA" if "A" in source.getbands() else "RGB")

    width, height = image.size
    bounds = (
        round(left * width),
        round(top * height),
        round(right * width),
        round(bottom * height),
    )
    line_width = max(2, round(min(width, height) * box.get("stroke_ratio", 0.003)))
    ImageDraw.Draw(image).rectangle(bounds, outline=box.get("color", "#FF0000"), width=line_width)
    image.save(image_path, format="PNG")


def export_range(
    workbook,
    spec: dict,
    sheet_roles: dict,
    resolved_sheets: dict,
    document,
) -> None:
    sheet_name = resolve_real_sheet_name(spec, sheet_roles, resolved_sheets)
    worksheet = workbook.Worksheets(sheet_name)
    temporary_sheet = None

    try:
        if "range" in spec and not spec.get("word_style"):
            source_range = worksheet.Range(spec["range"])
        else:
            temporary_sheet = workbook.Worksheets.Add()
            temporary_sheet.Name = "__WACC_TMP__"
            if "range" in spec:
                source_block = worksheet.Range(spec["range"])
                first_row = source_block.Row
                first_column = source_block.Column
                selected_rows = list(range(first_row, first_row + source_block.Rows.Count))
                ordered_columns = list(range(first_column, first_column + source_block.Columns.Count))
            else:
                selected_rows = selected_rows_from_spec(spec)

                if "header_row" in spec:
                    last_row = spec["dynamic_from_row"]
                    while (
                        last_row <= spec.get("max_row", 200)
                        and worksheet.Range(f"B{last_row}").Value not in (None, "")
                        and worksheet.Range(f"C{last_row}").Value not in (None, "")
                    ):
                        last_row += 1
                    selected_rows = list(range(spec["header_row"], last_row))

                source_columns = [worksheet.Range(f"{column}1").Column for column in spec["columns"]]
                ordered_columns = sorted(source_columns)
                first_row, last_row = min(selected_rows), max(selected_rows)
                first_column, last_column = min(ordered_columns), max(ordered_columns)
                source_block = worksheet.Range(
                    worksheet.Cells(first_row, first_column),
                    worksheet.Cells(last_row, last_column),
                )
            last_row = max(selected_rows)
            last_column = max(ordered_columns)
            target_block = temporary_sheet.Range(
                temporary_sheet.Cells(1, 1),
                temporary_sheet.Cells(source_block.Rows.Count, source_block.Columns.Count),
            )
            source_block.Copy(target_block)
            source_values = source_block.Value
            if source_block.Rows.Count == 1 and source_block.Columns.Count == 1:
                source_values = ((source_values,),)
            elif source_block.Rows.Count == 1:
                source_values = (source_values,)
            elif source_block.Columns.Count == 1:
                source_values = tuple((value,) for value in source_values)
            selected_values = tuple(
                tuple(source_values[row - first_row][column - first_column] for column in ordered_columns)
                for row in selected_rows
            )
            selected_values = blank_output_cells(selected_values, spec.get("blank_cells", []))
            target_block.UnMerge()

            selected_column_set = set(ordered_columns)
            for source_column in range(last_column, first_column - 1, -1):
                if source_column not in selected_column_set:
                    temporary_sheet.Columns(source_column - first_column + 1).Delete()

            selected_row_set = set(selected_rows)
            for source_row in range(last_row, first_row - 1, -1):
                if source_row not in selected_row_set:
                    temporary_sheet.Rows(source_row - first_row + 1).Delete()

            target_range = temporary_sheet.Range(
                temporary_sheet.Cells(1, 1),
                temporary_sheet.Cells(len(selected_rows), len(ordered_columns)),
            )
            target_range.Value = selected_values

            copied_merges = set()
            column_map = {source_column: index for index, source_column in enumerate(ordered_columns, start=1)}
            row_map = {source_row: index for index, source_row in enumerate(selected_rows, start=1)}
            for source_row in selected_rows:
                for source_column in ordered_columns:
                    source_cell = worksheet.Cells(source_row, source_column)
                    if not source_cell.MergeCells:
                        continue
                    merge_area = source_cell.MergeArea
                    merge_key = merge_area.Address
                    if merge_key in copied_merges:
                        continue
                    merge_rows = range(merge_area.Row, merge_area.Row + merge_area.Rows.Count)
                    merge_columns = range(merge_area.Column, merge_area.Column + merge_area.Columns.Count)
                    if all(row in row_map for row in merge_rows) and all(
                        column in column_map for column in merge_columns
                    ):
                        target_rows = [row_map[row] for row in merge_rows]
                        target_columns = [column_map[column] for column in merge_columns]
                        if target_rows == list(range(min(target_rows), max(target_rows) + 1)) and target_columns == list(
                            range(min(target_columns), max(target_columns) + 1)
                        ):
                            merge_target = temporary_sheet.Range(
                                temporary_sheet.Cells(min(target_rows), min(target_columns)),
                                temporary_sheet.Cells(max(target_rows), max(target_columns)),
                            )
                            merge_target.Merge()
                            copied_merges.add(merge_key)

            for target_column, source_column in enumerate(ordered_columns, start=1):
                temporary_sheet.Columns(target_column).ColumnWidth = worksheet.Columns(source_column).ColumnWidth
            for target_row, source_row in enumerate(selected_rows, start=1):
                temporary_sheet.Rows(target_row).RowHeight = worksheet.Rows(source_row).RowHeight
            apply_word_table_style(target_range, spec)
            source_range = target_range

        import pythoncom

        copy_sheet = temporary_sheet if temporary_sheet is not None else worksheet

        def copy_picture() -> None:
            copy_sheet.Activate()
            source_range.Select()
            source_range.CopyPicture(Appearance=1, Format=-4147)
            pythoncom.PumpWaitingMessages()
            sleep(0.2)

        replace_after_caption(document, spec["caption"], None, copy_picture=copy_picture)
    finally:
        if temporary_sheet is not None:
            temporary_sheet.Delete()


def export_shape(workbook, spec: dict, sheet_roles: dict, resolved_sheets: dict, output_path: Path) -> None:
    sheet_name = resolve_real_sheet_name(spec, sheet_roles, resolved_sheets)
    worksheet = workbook.Worksheets(sheet_name)
    anchor = spec["source_shape_anchor"]
    anchor_cell = worksheet.Range(anchor)
    anchor_row = anchor_cell.Row
    anchor_column = anchor_cell.Column

    for shape in worksheet.Shapes:
        top_left_cell = shape.TopLeftCell
        if top_left_cell.Row == anchor_row and top_left_cell.Column == anchor_column:
            chart_object = worksheet.ChartObjects().Add(
                0,
                0,
                shape.Width * spec.get("export_scale", 1),
                shape.Height * spec.get("export_scale", 1),
            )
            try:
                import pythoncom

                worksheet.Activate()
                shape.Select()
                shape.CopyPicture(Appearance=1, Format=2)
                pythoncom.PumpWaitingMessages()
                sleep(0.2)
                chart_object.Activate()
                chart_object.Chart.Paste()
                if chart_object.Chart.Shapes.Count == 0:
                    raise RuntimeError(f"Excel no pudo pegar {shape.Name} en el área de exportación")
                pasted_picture = chart_object.Chart.Shapes(1)
                chart_area = chart_object.Chart.ChartArea
                pasted_picture.LockAspectRatio = False
                pasted_picture.Width = chart_area.Width
                pasted_picture.Height = chart_area.Height
                pasted_picture.Left = 0
                pasted_picture.Top = 0
                if not chart_object.Chart.Export(str(output_path), "PNG"):
                    raise RuntimeError(f"Excel no pudo exportar {output_path.name}")
                apply_highlight_box(output_path, spec)
            finally:
                chart_object.Delete()
            return

    raise RuntimeError(f"No se encontró una imagen anclada en {sheet_name}!{anchor}")


def paste_shape(
    workbook,
    spec: dict,
    sheet_roles: dict,
    resolved_sheets: dict,
    document,
) -> None:
    sheet_name = resolve_real_sheet_name(spec, sheet_roles, resolved_sheets)
    worksheet = workbook.Worksheets(sheet_name)
    anchor_cell = worksheet.Range(spec["source_shape_anchor"])
    anchor_row = anchor_cell.Row
    anchor_column = anchor_cell.Column

    for shape in worksheet.Shapes:
        top_left_cell = shape.TopLeftCell
        if top_left_cell.Row == anchor_row and top_left_cell.Column == anchor_column:

            def copy_picture() -> None:
                import pythoncom

                worksheet.Activate()
                shape.Select()
                shape.CopyPicture(Appearance=1, Format=-4147)
                pythoncom.PumpWaitingMessages()
                sleep(0.2)

            replace_after_caption(document, spec["caption"], None, copy_picture=copy_picture)
            return

    raise RuntimeError(f"No se encontró una imagen anclada en {sheet_name}!{spec['source_shape_anchor']}")


def replace_after_caption(
    document,
    caption: str,
    image_path: Path | None,
    copy_picture=None,
) -> None:
    if image_path is None and copy_picture is None:
        raise ValueError("Debe proporcionarse una imagen o una función para copiarla")

    caption_range = document.Content.Duplicate
    find = caption_range.Find
    find.ClearFormatting()
    find.Text = caption
    find.Forward = True
    find.Wrap = 0
    if not find.Execute():
        raise RuntimeError(f"No se encontró el título {caption} en Word")

    candidates = [shape for shape in document.InlineShapes if shape.Range.Start >= caption_range.End]
    if not candidates:
        raise RuntimeError(f"No se encontró una imagen posterior a {caption}")

    old_shape = min(candidates, key=lambda shape: shape.Range.Start)
    insertion_range = old_shape.Range.Duplicate
    original_width = old_shape.Width
    original_height = old_shape.Height
    paragraph_alignment = old_shape.Range.ParagraphFormat.Alignment
    old_shape.Delete()
    if copy_picture is None:
        new_shape = document.InlineShapes.AddPicture(
            str(image_path.resolve()),
            False,
            True,
            insertion_range,
        )
    else:
        insertion_range.Select()
        copy_picture()
        shape_count = document.Shapes.Count
        document.Application.Selection.PasteSpecial(
            Link=False,
            DataType=9,
            Placement=0,
            DisplayAsIcon=False,
        )
        if document.Shapes.Count != shape_count + 1:
            raise RuntimeError(f"Word no insertó la imagen vectorial de {caption}")
        new_shape = document.Shapes(document.Shapes.Count).ConvertToInlineShape()

    new_shape.LockAspectRatio = False
    new_shape.Width = original_width
    new_shape.Height = original_height
    new_shape.Range.ParagraphFormat.Alignment = paragraph_alignment


def update_visuals(
    excel_path: Path,
    docx_path: Path,
    visuals: dict,
    sheet_roles: dict,
    resolved_sheets: dict,
) -> list[str]:
    import pythoncom
    import win32com.client

    updated: list[str] = []
    excel_application = None
    word_application = None
    workbook = None
    document = None

    pythoncom.CoInitialize()
    try:
        excel_application = win32com.client.DispatchEx("Excel.Application")
        excel_application.Visible = False
        excel_application.DisplayAlerts = False
        excel_application.ScreenUpdating = True
        excel_application.ErrorCheckingOptions.NumberAsText = False

        word_application = win32com.client.DispatchEx("Word.Application")
        word_application.Visible = False
        word_application.DisplayAlerts = 0
        word_application.ScreenUpdating = False

        with TemporaryDirectory() as temporary_directory:
            workbook = excel_application.Workbooks.Open(
                str(Path(excel_path).resolve()),
                UpdateLinks=0,
                ReadOnly=True,
            )
            document = word_application.Documents.Open(
                str(Path(docx_path).resolve()),
                ReadOnly=False,
                AddToRecentFiles=False,
            )

            for visual_name, spec in visuals.items():
                try:
                    if spec.get("preserve_template"):
                        updated.append(visual_name)
                        continue

                    if "source_shape_anchor" in spec:
                        if "highlight_box" in spec:
                            image_path = Path(temporary_directory) / f"{visual_name}.png"
                            export_shape(workbook, spec, sheet_roles, resolved_sheets, image_path)
                            if not image_path.exists():
                                raise RuntimeError(f"No se generó la imagen {visual_name}")
                            replace_after_caption(document, spec["caption"], image_path)
                        else:
                            paste_shape(workbook, spec, sheet_roles, resolved_sheets, document)
                    else:
                        export_range(workbook, spec, sheet_roles, resolved_sheets, document)

                    updated.append(visual_name)
                except Exception as exc:
                    raise RuntimeError(
                        f"No se pudo actualizar {visual_name}: {type(exc).__name__}: {exc}"
                    ) from exc

            document.Fields.Update()
            document.Save()

        return updated
    finally:
        if document is not None:
            try:
                document.Close(SaveChanges=False)
            except Exception:
                pass
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if word_application is not None:
            try:
                word_application.Quit()
            except Exception:
                pass
        if excel_application is not None:
            try:
                excel_application.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
