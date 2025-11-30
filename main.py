#!/usr/bin/env python3
import argparse, asyncio, json, os, sys, time, traceback
from typing import Any, Dict, List, Optional, Tuple

MCP_BIND = os.getenv("MCP_BIND", "0.0.0.0")
MCP_PORT = int(os.getenv("MCP_PORT", "8765"))
UNO_HOST = os.getenv("UNO_HOST", "127.0.0.1")
UNO_PORT = int(os.getenv("UNO_PORT", "2002"))

ACTIONS = [
    "create_document",
    "open_text_document",
    "get_document_properties",
    "list_documents",
    "copy_document",
    "add_text",
    "add_heading",
    "add_paragraph",
    "add_table",
    "insert_image",
    "insert_page_break",
    "format_text",
    "search_replace_text",
    "delete_text",
    "format_table",
    "create_custom_style",
    "delete_paragraph",
    "apply_document_style",
    "ping",
]


def ensure_directory_exists(file_path: str) -> None:
    directory = os.path.dirname(file_path)
    if directory and not os.path.exists(directory):
        os.makedirs(directory, exist_ok=True)


def normalize_path(file_path: str) -> str:
    if not file_path:
        raise ValueError("Empty file path provided")
    if file_path.startswith("~"):
        file_path = os.path.expanduser(file_path)
    if not os.path.isabs(file_path):
        file_path = os.path.abspath(file_path)
    return file_path


def import_uno() -> Dict[str, Any]:
    try:
        import uno
        from com.sun.star.awt import Size
        from com.sun.star.beans import PropertyValue
        from com.sun.star.connection import NoConnectException
        from com.sun.star.lang import Locale
        from com.sun.star.style.ParagraphAdjust import BLOCK, CENTER, LEFT, RIGHT
        from com.sun.star.table import BorderLine2, TableBorder2
        from com.sun.star.table.BorderLineStyle import SOLID
        from com.sun.star.text import ControlCharacter
        from com.sun.star.text.TextContentAnchorType import AS_CHARACTER

        return {
            "uno": uno,
            "PropertyValue": PropertyValue,
            "ControlCharacter": ControlCharacter,
            "AS_CHARACTER": AS_CHARACTER,
            "Size": Size,
            "Locale": Locale,
            "CENTER": CENTER,
            "LEFT": LEFT,
            "RIGHT": RIGHT,
            "BLOCK": BLOCK,
            "BorderLine2": BorderLine2,
            "TableBorder2": TableBorder2,
            "SOLID": SOLID,
            "NoConnectException": NoConnectException,
        }
    except ImportError as exc:
        print(f"UNO Import Error: {exc}")
        print("Run using LibreOffice's bundled Python.")
        sys.exit(1)


def required_path(command: Dict[str, Any], key: str) -> Tuple[Optional[str], Optional[str]]:
    value = command.get(key, "")
    if not value:
        return None, f"Missing required path: {key}"
    try:
        return normalize_path(value), None
    except ValueError as exc:
        return None, str(exc)


def wait_for_file(file_path: str, timeout: float = 2.0, interval: float = 0.1) -> bool:
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        if os.path.exists(file_path):
            return True
        time.sleep(interval)
    return os.path.exists(file_path)


class LibreOfficeBridge:
    def __init__(self, uno_host: str, uno_port: int):
        uno_parts = import_uno()
        self.uno = uno_parts["uno"]
        self.PropertyValue = uno_parts["PropertyValue"]
        self.ControlCharacter = uno_parts["ControlCharacter"]
        self.AS_CHARACTER = uno_parts["AS_CHARACTER"]
        self.Size = uno_parts["Size"]
        self.Locale = uno_parts["Locale"]
        self.CENTER = uno_parts["CENTER"]
        self.LEFT = uno_parts["LEFT"]
        self.RIGHT = uno_parts["RIGHT"]
        self.BLOCK = uno_parts["BLOCK"]
        self.BorderLine2 = uno_parts["BorderLine2"]
        self.TableBorder2 = uno_parts["TableBorder2"]
        self.SOLID = uno_parts["SOLID"]
        self.NoConnectException = uno_parts["NoConnectException"]
        self.uno_host = uno_host
        self.uno_port = uno_port
        self._desktop = None
        print(f"[bridge:init] UNO target {self.uno_host}:{self.uno_port}")

    def _desktop_handle(self):
        if self._desktop:
            return self._desktop
        local_context = self.uno.getComponentContext()
        resolver = local_context.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local_context
        )
        url = (
            f"uno:socket,host={self.uno_host},port={self.uno_port};urp;"
            "StarOffice.ComponentContext"
        )
        print(f"[bridge:connect] resolving UNO {url}")
        try:
            context = resolver.resolve(url)
        except self.NoConnectException:
            alt_url = (
                f"uno:socket,host={self.uno_host or '127.0.0.1'},"
                f"port={self.uno_port};urp;StarOffice.ComponentContext"
            )
            print(f"[bridge:connect] primary failed, trying {alt_url}")
            context = resolver.resolve(alt_url)
        self._desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        print("[bridge:connect] desktop acquired")
        return self._desktop

    def _prop(self, name: str, value: Any):
        prop = self.PropertyValue()
        prop.Name = name
        prop.Value = value
        return prop

    def _with_document(self, file_path: str, read_only: bool, fn):
        print(f"[bridge:doc] open {file_path} read_only={read_only}")
        file_url = self.uno.systemPathToFileUrl(file_path)
        props = (self._prop("Hidden", True), self._prop("ReadOnly", read_only))
        doc = None
        try:
            doc = self._desktop_handle().loadComponentFromURL(file_url, "_blank", 0, props)
            if not doc:
                print(f"[bridge:doc] failed to load {file_path}")
                return None, f"Failed to load document: {file_path}"
            result = fn(doc)
            return result, None
        except Exception as exc:  # pragma: no cover - UNO runtime
            print(f"[bridge:doc:error] {exc}")
            return None, str(exc)
        finally:
            if doc:
                try:
                    doc.close(True)
                except Exception:
                    pass

    def create_document(self, doc_type: str, file_path: str, metadata: Optional[Dict[str, Any]]):
        type_map = {
            "text": "private:factory/swriter",
            "calc": "private:factory/scalc",
            "impress": "private:factory/simpress",
        }
        if doc_type not in type_map:
            return f"Invalid document type: {doc_type}"
        ensure_directory_exists(file_path)
        file_url = self.uno.systemPathToFileUrl(file_path)
        try:
            doc = self._desktop_handle().loadComponentFromURL(type_map[doc_type], "_blank", 0, ())
            if metadata and hasattr(doc, "DocumentProperties"):
                for key, value in metadata.items():
                    if hasattr(doc.DocumentProperties, key):
                        setattr(doc.DocumentProperties, key, value)
            props = (self._prop("Overwrite", True),)
            doc.storeToURL(file_url, props)
            doc.close(True)
            saved = wait_for_file(file_path)
            return f"Created {doc_type} document at {file_path}" if saved else "Document save failed"
        except Exception as exc:  # pragma: no cover - UNO runtime
            try:
                doc.close(True)
            except Exception:
                pass
            return f"Failed to create document: {exc}"

    def extract_text(self, file_path: str):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support text extraction"
            return doc.getText().getString()

        result, error = self._with_document(file_path, True, work)
        return result if error is None else f"Failed to extract text: {error}"

    def get_document_properties(self, file_path: str):
        def work(doc):
            props: Dict[str, Any] = {}
            if hasattr(doc, "DocumentProperties"):
                doc_props = doc.DocumentProperties
                for prop in ["Title", "Subject", "Author", "Description", "Keywords", "ModifiedBy"]:
                    if hasattr(doc_props, prop):
                        props[prop] = getattr(doc_props, prop)
                for date_prop in ["CreationDate", "ModificationDate"]:
                    if hasattr(doc_props, date_prop):
                        date_val = getattr(doc_props, date_prop)
                        if date_val:
                            props[date_prop] = (
                                date_val.isoformat() if hasattr(date_val, "isoformat") else str(date_val)
                            )
            if hasattr(doc, "WordCount") and hasattr(doc.WordCount, "getWordCount"):
                props["WordCount"] = doc.WordCount.getWordCount()
            if hasattr(doc, "getText"):
                text_obj = doc.getText()
                props["CharacterCount"] = len(text_obj.getString())
                paragraph_count = 0
                enum = text_obj.createEnumeration()
                while enum.hasMoreElements():
                    paragraph_count += 1
                    enum.nextElement()
                props["ParagraphCount"] = paragraph_count
            return json.dumps(props, indent=2)

        result, error = self._with_document(file_path, True, work)
        return result if error is None else f"Failed to get document properties: {error}"

    def list_documents(self, directory: str):
        dir_path = normalize_path(directory)
        if not os.path.exists(dir_path) or not os.path.isdir(dir_path):
            return f"Directory not found: {dir_path}"
        extensions = {
            ".odt": "text",
            ".doc": "text",
            ".docx": "text",
            ".rtf": "text",
            ".txt": "text",
            ".ods": "spreadsheet",
            ".xls": "spreadsheet",
            ".xlsx": "spreadsheet",
            ".csv": "spreadsheet",
            ".odp": "presentation",
            ".ppt": "presentation",
            ".pptx": "presentation",
            ".odg": "drawing",
            ".pdf": "pdf",
        }
        docs: List[Dict[str, Any]] = []
        for file in os.listdir(dir_path):
            file_path = os.path.join(dir_path, file)
            if os.path.isfile(file_path):
                ext = os.path.splitext(file)[1].lower()
                if ext in extensions:
                    stats = os.stat(file_path)
                    mod_time = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(stats.st_mtime))
                    docs.append(
                        {
                            "name": file,
                            "path": file_path,
                            "size": stats.st_size,
                            "modified": mod_time,
                            "type": extensions[ext],
                            "extension": ext[1:],
                        }
                    )
        if not docs:
            return "No documents found in the directory."
        docs = sorted(docs, key=lambda x: x["name"])
        result = [f"Found {len(docs)} documents in {dir_path}:\n"]
        for doc in docs:
            size_kb = doc["size"] / 1024
            size_display = f"{size_kb:.1f} KB" if size_kb < 1024 else f"{size_kb/1024:.1f} MB"
            result.append(
                "\n".join(
                    [
                        f"Name: {doc['name']}",
                        f"Type: {doc['type']} ({doc['extension']})",
                        f"Size: {size_display}",
                        f"Modified: {doc['modified']}",
                        f"Path: {doc['path']}",
                        "---",
                    ]
                )
            )
        return "\n".join(result)

    def copy_document(self, source_path: str, target_path: str):
        ensure_directory_exists(target_path)

        def work(doc):
            target_url = self.uno.systemPathToFileUrl(target_path)
            props = (self._prop("Overwrite", True),)
            doc.storeToURL(target_url, props)
            return "ok"

        result, error = self._with_document(source_path, True, work)
        if error:
            try:
                import shutil

                shutil.copy2(source_path, target_path)
                return f"Copied document to {target_path} (fallback)"
            except Exception as exc:  # pragma: no cover - filesystem issues
                return f"Failed to copy document: {exc}"
        return f"Copied document to {target_path}"

    def add_text(self, file_path: str, text: str, position: str = "end"):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support text insertion"
            text_obj = doc.getText()
            if position == "start":
                text_obj.insertString(text_obj.getStart(), text, False)
            elif position == "cursor":
                cursor = text_obj.createTextCursor()
                text_obj.insertString(cursor, text, False)
            else:
                text_obj.insertString(text_obj.getEnd(), text, False)
            doc.store()
            return f"Text added to {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to add text: {error}"

    def add_heading(self, file_path: str, text: str, level: int = 1):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support headings"
            text_obj = doc.getText()
            cursor = text_obj.createTextCursor()
            text_obj.insertString(text_obj.getEnd(), text, False)
            cursor.gotoEnd(False)
            cursor.goLeft(len(text), True)
            heading_style = f"Heading {level}"
            cursor.ParaStyleName = heading_style
            text_obj.insertControlCharacter(text_obj.getEnd(), self.ControlCharacter.PARAGRAPH_BREAK, False)
            doc.store()
            return f"Heading added to {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to add heading: {error}"

    def add_paragraph(self, file_path: str, text: str, style: Optional[str], alignment: Optional[str]):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support paragraphs"
            text_obj = doc.getText()
            cursor = text_obj.createTextCursor()
            cursor.gotoEnd(False)
            text_obj.insertString(cursor, text, False)
            cursor.gotoEnd(False)
            cursor.goLeft(len(text), True)
            if style:
                cursor.ParaStyleName = style
            alignment_map = {
                "left": self.LEFT,
                "center": self.CENTER,
                "right": self.RIGHT,
                "justify": self.BLOCK,
            }
            if alignment and alignment.lower() in alignment_map:
                cursor.ParaAdjust = alignment_map[alignment.lower()]
            text_obj.insertControlCharacter(text_obj.getEnd(), self.ControlCharacter.PARAGRAPH_BREAK, False)
            doc.store()
            return f"Paragraph added to {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to add paragraph: {error}"

    def format_text(
        self,
        file_path: str,
        text_to_find: str,
        bold: bool,
        italic: bool,
        underline: bool,
        color: Optional[str],
        font: Optional[str],
        size: Optional[float],
    ):
        if not text_to_find:
            return "Text to find must not be empty"

        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support text formatting"
            text_obj = doc.getText()
            document_text = text_obj.getString()
            if text_to_find not in document_text:
                return f"Text '{text_to_find}' not found in document"
            cursor = text_obj.createTextCursor()
            cursor.gotoStart(False)
            found_count = 0
            search_pos = document_text.find(text_to_find)
            while search_pos >= 0:
                found_count += 1
                cursor.gotoStart(False)
                cursor.goRight(search_pos, False)
                cursor.goRight(len(text_to_find), True)
                if bold:
                    cursor.CharWeight = 150
                if italic:
                    cursor.CharPosture = 2
                if underline:
                    cursor.CharUnderline = 1
                if color:
                    value = int(color[1:], 16) if isinstance(color, str) and color.startswith("#") else color
                    cursor.CharColor = value
                if font:
                    cursor.CharFontName = font
                if size:
                    cursor.CharHeight = float(size)
                search_pos = document_text.find(text_to_find, search_pos + len(text_to_find))
            doc.store()
            return f"Formatted {found_count} occurrences of '{text_to_find}' in {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to format text: {error}"

    def search_replace_text(self, file_path: str, search_text: str, replace_text: str):
        if not search_text:
            return "Search text must not be empty"

        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support search and replace"
            text_obj = doc.getText()
            if search_text not in text_obj.getString():
                return f"Text '{search_text}' not found in document"
            replace_desc = text_obj.createReplaceDescriptor()
            replace_desc.SearchString = search_text
            replace_desc.ReplaceString = replace_text
            replace_desc.SearchCaseSensitive = False
            replace_desc.SearchWords = False
            count = text_obj.replaceAll(replace_desc)
            doc.store()
            return f"Replaced {count} occurrences of '{search_text}' with '{replace_text}' in {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to search and replace text: {error}"

    def add_table(self, file_path: str, rows: int, columns: int, data: Optional[List[List[str]]], header_row: bool):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support tables"
            text_obj = doc.getText()
            cursor = text_obj.createTextCursor()
            cursor.gotoEnd(False)
            table = doc.createInstance("com.sun.star.text.TextTable")
            table.initialize(rows, columns)
            text_obj.insertTextContent(cursor, table, False)
            if data:
                for row_idx, row_data in enumerate(data):
                    if row_idx >= rows:
                        break
                    for col_idx, cell_value in enumerate(row_data):
                        if col_idx >= columns:
                            break
                        cell_name = chr(65 + col_idx) + str(row_idx + 1)
                        cell = table.getCellByName(cell_name)
                        cell.getText().setString(str(cell_value))
            if header_row and rows > 0:
                for col_idx in range(columns):
                    cell = table.getCellByName(chr(65 + col_idx) + "1")
                    cur = cell.getText().createTextCursor()
                    cur.gotoStart(False)
                    cur.gotoEnd(True)
                    cur.CharWeight = 150
            doc.store()
            return f"Table added to {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to add table: {error}"

    def format_table(self, file_path: str, table_index: int, format_options: Dict[str, Any]):
        def work(doc):
            if not hasattr(doc, "getTextTables"):
                return "Document does not support table formatting"
            tables = doc.getTextTables()
            if tables.getCount() <= table_index:
                return f"Table index {table_index} is out of range (document has {tables.getCount()} tables)"
            table = tables.getByIndex(table_index)
            if "border_width" in format_options:
                border = self.BorderLine2()
                border.LineWidth = int(format_options["border_width"])
                border.LineStyle = self.SOLID
                table_border = self.TableBorder2()
                table_border.TopLine = border
                table_border.BottomLine = border
                table_border.LeftLine = border
                table_border.RightLine = border
                table_border.HorizontalLine = border
                table_border.VerticalLine = border
                table.TableBorder2 = table_border
            if "background_color" in format_options:
                color = format_options["background_color"]
                color = int(color[1:], 16) if isinstance(color, str) and color.startswith("#") else color
                table.BackColor = color
            if format_options.get("header_row"):
                row = table.getRows().getByIndex(0)
                row.BackColor = 13421772
                for col_idx in range(table.getColumns().getCount()):
                    cell = table.getCellByPosition(col_idx, 0)
                    cursor = cell.getText().createTextCursor()
                    cursor.gotoStart(False)
                    cursor.gotoEnd(True)
                    cursor.CharWeight = 150
            doc.store()
            return f"Table formatted in {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to format table: {error}"

    def insert_image(self, file_path: str, image_path: str, width: Optional[int], height: Optional[int]):
        def work(doc):
            image_path_abs = normalize_path(image_path)
            if not os.path.exists(image_path_abs):
                return f"Image not found: {image_path_abs}"
            ctx = self.uno.getComponentContext()
            smgr = ctx.ServiceManager
            dispatcher = smgr.createInstanceWithContext("com.sun.star.frame.DispatchHelper", ctx)
            frame = doc.getCurrentController().getFrame()
            props = []
            filename_prop = self.PropertyValue()
            filename_prop.Name = "FileName"
            filename_prop.Value = self.uno.systemPathToFileUrl(image_path_abs)
            props.append(filename_prop)
            aslink_prop = self.PropertyValue()
            aslink_prop.Name = "AsLink"
            aslink_prop.Value = False
            props.append(aslink_prop)
            dispatcher.executeDispatch(frame, ".uno:InsertGraphic", "", 0, tuple(props))
            if width is not None or height is not None:
                selection = doc.getCurrentController().getSelection()
                if selection and selection.getCount() > 0:
                    shape = selection.getByIndex(0)
                    if width is not None and height is not None:
                        shape.setSize(self.Size(width, height))
                    elif width is not None:
                        ratio = shape.Size.Height / shape.Size.Width
                        shape.setSize(self.Size(width, int(width * ratio)))
                    elif height is not None:
                        ratio = shape.Size.Width / shape.Size.Height
                        shape.setSize(self.Size(int(height * ratio), height))
            doc.store()
            return f"Image inserted into {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to insert image: {error}"

    def insert_page_break(self, file_path: str):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support page breaks"
            text_obj = doc.getText()
            text_obj.insertControlCharacter(
                text_obj.getEnd(), self.ControlCharacter.PARAGRAPH_BREAK, False
            )
            cursor = text_obj.createTextCursor()
            cursor.gotoEnd(False)
            cursor.BreakType = self.uno.getConstantByName("com.sun.star.style.BreakType.PAGE_BEFORE")
            doc.store()
            return f"Page break inserted in {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to insert page break: {error}"

    def create_custom_style(self, file_path: str, style_name: str, style_properties: Dict[str, Any]):
        def work(doc):
            if not hasattr(doc, "StyleFamilies"):
                return "Document does not support custom styles"
            para_styles = doc.StyleFamilies.getByName("ParagraphStyles")
            if para_styles.hasByName(style_name):
                style = para_styles.getByName(style_name)
            else:
                style = doc.createInstance("com.sun.star.style.ParagraphStyle")
                para_styles.insertByName(style_name, style)
            for prop, value in style_properties.items():
                if prop == "font_name":
                    style.CharFontName = value
                elif prop == "font_size":
                    style.CharHeight = float(value)
                elif prop == "bold":
                    style.CharWeight = 150 if value else 100
                elif prop == "italic":
                    style.CharPosture = (
                        self.uno.getConstantByName("com.sun.star.awt.FontSlant.ITALIC")
                        if value
                        else self.uno.getConstantByName("com.sun.star.awt.FontSlant.NONE")
                    )
                elif prop == "underline":
                    style.CharUnderline = 1 if value else 0
                elif prop == "color":
                    style.CharColor = int(value[1:], 16) if isinstance(value, str) and value.startswith("#") else value
                elif prop == "alignment":
                    alignment_map = {
                        "left": self.LEFT,
                        "center": self.CENTER,
                        "right": self.RIGHT,
                        "justify": self.BLOCK,
                    }
                    if value.lower() in alignment_map:
                        style.ParaAdjust = alignment_map[value.lower()]
            doc.store()
            return f"Custom style '{style_name}' created/updated in {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to create custom style: {error}"

    def delete_paragraph(self, file_path: str, paragraph_index: int):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support paragraph deletion"
            text_obj = doc.getText()
            paragraphs = []
            enum = text_obj.createEnumeration()
            while enum.hasMoreElements():
                paragraphs.append(enum.nextElement())
            if paragraph_index < 0 or paragraph_index >= len(paragraphs):
                return f"Paragraph index {paragraph_index} is out of range (document has {len(paragraphs)} paragraphs)"
            paragraph = paragraphs[paragraph_index]
            text_obj.removeTextContent(paragraph)
            doc.store()
            return f"Paragraph at index {paragraph_index} deleted from {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to delete paragraph: {error}"

    def apply_document_style(self, file_path: str, default_style: Dict[str, Any]):
        def work(doc):
            if not hasattr(doc, "getText"):
                return "Document does not support style application"
            if "font_name" in default_style:
                doc.CharFontName = default_style["font_name"]
            if "font_size" in default_style:
                doc.CharHeight = float(default_style["font_size"])
            text_obj = doc.getText()
            cursor = text_obj.createTextCursor()
            cursor.gotoStart(False)
            cursor.gotoEnd(True)
            if "font_name" in default_style:
                cursor.CharFontName = default_style["font_name"]
            if "font_size" in default_style:
                cursor.CharHeight = float(default_style["font_size"])
            if "color" in default_style:
                color = default_style["color"]
                color = int(color[1:], 16) if isinstance(color, str) and color.startswith("#") else color
                cursor.CharColor = color
            if "alignment" in default_style:
                alignment_map = {
                    "left": self.LEFT,
                    "center": self.CENTER,
                    "right": self.RIGHT,
                    "justify": self.BLOCK,
                }
                if default_style["alignment"].lower() in alignment_map:
                    cursor.ParaAdjust = alignment_map[default_style["alignment"].lower()]
            doc.store()
            return f"Default style applied to document {file_path}"

        result, error = self._with_document(file_path, False, work)
        return result if error is None else f"Failed to apply document style: {error}"

    def handle_command(self, command: Dict[str, Any]):
        action = command.get("action", "")
        print(f"[bridge:command] {action} {command}")
        try:
            if action == "create_document":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.create_document(
                    command.get("doc_type", "text"),
                    file_path,
                    command.get("metadata", None),
                )
            if action == "open_text_document":
                file_path, error = required_path(command, "file_path")
                return self.extract_text(file_path) if not error else error
            if action == "get_document_properties":
                file_path, error = required_path(command, "file_path")
                return self.get_document_properties(file_path) if not error else error
            if action == "list_documents":
                directory, error = required_path(command, "directory")
                return self.list_documents(directory) if not error else error
            if action == "copy_document":
                source_path, error = required_path(command, "source_path")
                if error:
                    return error
                target_path, error = required_path(command, "target_path")
                if error:
                    return error
                return self.copy_document(
                    source_path,
                    target_path,
                )
            if action == "add_text":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.add_text(
                    file_path,
                    command.get("text", ""),
                    command.get("position", "end"),
                )
            if action == "add_heading":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.add_heading(
                    file_path,
                    command.get("text", ""),
                    command.get("level", 1),
                )
            if action == "add_paragraph":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.add_paragraph(
                    file_path,
                    command.get("text", ""),
                    command.get("style", None),
                    command.get("alignment", None),
                )
            if action == "add_table":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.add_table(
                    file_path,
                    command.get("rows", 2),
                    command.get("columns", 2),
                    command.get("data", None),
                    command.get("header_row", False),
                )
            if action == "insert_image":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.insert_image(
                    file_path,
                    command.get("image_path", ""),
                    command.get("width", None),
                    command.get("height", None),
                )
            if action == "insert_page_break":
                file_path, error = required_path(command, "file_path")
                return self.insert_page_break(file_path) if not error else error
            if action == "format_text":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.format_text(
                    file_path,
                    command.get("text_to_find", ""),
                    command.get("bold", False),
                    command.get("italic", False),
                    command.get("underline", False),
                    command.get("color", None),
                    command.get("font", None),
                    command.get("size", None),
                )
            if action == "search_replace_text":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.search_replace_text(
                    file_path,
                    command.get("search_text", ""),
                    command.get("replace_text", ""),
                )
            if action == "delete_text":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.search_replace_text(
                    file_path,
                    command.get("text_to_delete", ""),
                    "",
                )
            if action == "format_table":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.format_table(
                    file_path,
                    command.get("table_index", 0),
                    command.get("format_options", {}),
                )
            if action == "create_custom_style":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.create_custom_style(
                    file_path,
                    command.get("style_name", "CustomStyle"),
                    command.get("style_properties", {}),
                )
            if action == "delete_paragraph":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.delete_paragraph(
                    file_path,
                    command.get("paragraph_index", 0),
                )
            if action == "apply_document_style":
                file_path, error = required_path(command, "file_path")
                if error:
                    return error
                return self.apply_document_style(
                    file_path,
                    command.get("default_style", {}),
                )
            if action == "ping":
                return "LibreOffice server is running"
            return f"Unknown action: {action}"
        except Exception as exc:  # pragma: no cover - UNO runtime
            traceback.print_exc()
            return f"Error processing command: {exc}"


try:
    from aiohttp import web
except ImportError as exc:  # pragma: no cover - dependency missing
    web = None
    print(f"Dependency Import Error: {exc}")
    print("Install the HTTP server dependency with `pip install -r requirements.txt`.")


def run_server(bridge: LibreOfficeBridge, bind_host: str, port: int):
    if not web:
        print("HTTP server dependency missing; install with `pip install -r requirements.txt`.")
        sys.exit(1)

    async def health(_: web.Request) -> web.Response:
        return web.json_response({"status": "ok", "uno": f"{bridge.uno_host}:{bridge.uno_port}"})

    async def list_actions(_: web.Request) -> web.Response:
        print("[http:list_actions] returning action list")
        return web.json_response({"actions": ACTIONS})

    def build_jsonrpc_response(request_id, result=None, error=None):
        resp: Dict[str, Any] = {"jsonrpc": "2.0", "id": request_id}
        if error:
            resp["error"] = error
        else:
            resp["result"] = result
        return resp

    async def handle_jsonrpc(payload: Dict[str, Any]) -> web.Response:
        req_id = payload.get("id")
        method = payload.get("method")
        params = payload.get("params", {}) or {}
        print(f"[rpc] method={method} id={req_id} params_keys={list(params.keys())}")

        # initialize handshake
        if method == "initialize":
            server_info = {"name": "libreoffice-mcp", "version": "0.0.0"}
            capabilities: Dict[str, Any] = {
                "tools": {},
                "resources": {},
                "prompts": {},
                "experimental": {},
            }
            result = {
                "protocolVersion": params.get("protocolVersion", "2025-06-18"),
                "serverInfo": server_info,
                "capabilities": capabilities,
            }
            print(f"[rpc] initialize response={result}")
            resp = build_jsonrpc_response(req_id, result)
            return web.json_response(resp)

        if method in ("list_tools", "tools/list"):
            tools = []
            for action in ACTIONS:
                tools.append(
                    {
                        "name": action,
                        "description": f"LibreOffice action '{action}'",
                        "inputSchema": {
                            "type": "object",
                            "properties": {},
                            "additionalProperties": True,  # accept arbitrary params
                        },
                    }
                )
            resp = build_jsonrpc_response(req_id, {"tools": tools})
            return web.json_response(resp)

        if method in ("resources/list", "list_resources"):
            resp = build_jsonrpc_response(req_id, {"resources": []})
            return web.json_response(resp)

        if method in ("list_resource_templates", "resourceTemplates/list", "resources/templates/list"):
            resp = build_jsonrpc_response(req_id, {"resourceTemplates": []})
            return web.json_response(resp)

        if method in ("prompts/list",):
            resp = build_jsonrpc_response(req_id, {"prompts": []})
            return web.json_response(resp)

        if method in ("prompts/get",):
            resp = build_jsonrpc_response(
                req_id, error={"code": -32601, "message": "prompts/get not implemented for this server"}
            )
            return web.json_response(resp, status=501)

        if method in ("resources/read",):
            resp = build_jsonrpc_response(
                req_id, error={"code": -32601, "message": "resources/read not implemented for this server"}
            )
            return web.json_response(resp, status=501)

        if method and method.startswith("notifications/"):
            print(f"[rpc] notification received for {method}")
            # JSON-RPC notifications should not return a body.
            return web.Response(status=204)

        if method in ("call_tool", "tools/call"):
            name = params.get("name")
            arguments = params.get("arguments", {}) or {}
            print(f"[rpc] call_tool name={name} args_keys={list(arguments.keys())}")
            if not name:
                return web.json_response(
                    build_jsonrpc_response(req_id, error={"code": -32602, "message": "Missing tool name"}), status=400
                )
            if name not in ACTIONS:
                return web.json_response(
                    build_jsonrpc_response(req_id, error={"code": -32601, "message": f"Unknown tool {name}"}),
                    status=404,
                )

            payload = dict(arguments)
            payload["action"] = name
            try:
                loop = asyncio.get_running_loop()
                result = await asyncio.wait_for(loop.run_in_executor(None, bridge.handle_command, payload), timeout=60.0)
                content = [{"type": "text", "text": str(result)}]
                resp = build_jsonrpc_response(req_id, {"content": content, "isError": False})
                return web.json_response(resp)
            except asyncio.TimeoutError:
                print(f"[rpc] call_tool {name} timed out")
                return web.json_response(
                    build_jsonrpc_response(req_id, error={"code": -32000, "message": "Timeout"}), status=504
                )
            except Exception as exc:
                traceback.print_exc()
                print(f"[rpc] call_tool {name} failed: {exc}")
                return web.json_response(
                    build_jsonrpc_response(req_id, error={"code": -32000, "message": str(exc)}), status=500
                )

        print(f"[rpc] unknown method {method}")
        return web.json_response(
            build_jsonrpc_response(req_id, error={"code": -32601, "message": "Method not found"})
        )

    async def execute(request: web.Request) -> web.Response:
        body_text = ""
        try:
            body_text = await request.text()
        except Exception as exc:
            print(f"[http:execute] failed to read body: {exc}")
        print(
            f"[http:execute] remote={request.remote} method={request.method} path={request.path} "
            f"len={len(body_text)} body_preview={body_text[:500]!r}"
        )
        try:
            payload = json.loads(body_text) if body_text else {}
        except Exception as exc:
            print(f"[http:execute] json decode failed: {exc}")
            return web.json_response({"error": "Invalid JSON payload"}, status=400)
        if not isinstance(payload, dict):
            print(f"[http:execute] payload not object: {type(payload)}")
            return web.json_response({"error": "Request body must be an object"}, status=400)

        if "method" in payload:
            # JSON-RPC style
            return await handle_jsonrpc(payload)

        action = payload.get("action")
        if not action:
            print("[http:execute] missing action field")
            return web.json_response({"error": "Missing 'action' field"}, status=400)

        print(f"[http:execute] dispatch action={action}")
        try:
            loop = asyncio.get_running_loop()
            result = await asyncio.wait_for(loop.run_in_executor(None, bridge.handle_command, payload), timeout=60.0)
            print(f"[http:execute] action={action} result={result}")
            return web.json_response({"result": result})
        except asyncio.TimeoutError:
            print(f"[http:execute] action={action} timed out")
            return web.json_response({"error": "Request timed out"}, status=504)
        except Exception as exc:
            traceback.print_exc()
            print(f"[http:execute] action={action} failed: {exc}")
            return web.json_response({"error": f"Server error: {exc}"}, status=500)

    app = web.Application()
    app.add_routes(
        [
            web.get("/health", health),
            web.get("/actions", list_actions),
            web.post("/", execute),
            web.post("/execute", execute),
        ]
    )

    print(f"[server:init] HTTP server on {bind_host}:{port}, UNO at {bridge.uno_host}:{bridge.uno_port}")
    print("[server:init] endpoints: GET /health, GET /actions, POST / or /execute with JSON body")
    web.run_app(app, host=bind_host, port=port)


def parse_args():
    parser = argparse.ArgumentParser(description="LibreOffice MCP server")
    parser.add_argument("--bind", default=MCP_BIND, help="Host to bind the MCP HTTP server")
    parser.add_argument("--port", type=int, default=MCP_PORT, help="Port for the MCP HTTP server")
    parser.add_argument("--uno-host", default=UNO_HOST, help="Host where LibreOffice is listening")
    parser.add_argument("--uno-port", type=int, default=UNO_PORT, help="Port where LibreOffice is listening")
    return parser.parse_args()


def main():
    args = parse_args()
    bridge = LibreOfficeBridge(args.uno_host, args.uno_port)
    run_server(bridge, args.bind, args.port)


if __name__ == "__main__":
    main()
