"""
solidworks_bridge.py — тонкий COM-мост SolidWorks для solidworks-mcp.

Назначение
----------
Это ОСНОВНОЙ слой solidworks-mcp: мост интеропа к установленному SolidWorks
через COM (pywin32). Он НЕ моделирует геометрию с нуля (для генерации геометрии
кодом есть дополнительный движок build123d), а решает задачи, для которых нужен
именно SolidWorks: открыть/сохранить нативный .sldprt/.sldasm/.slddrw,
экспортировать STEP/STL/PDF/DXF, пересобрать модель (rebuild), прочитать/записать
именованный размер (driving dimension / equation), перечислить и переключить
конфигурации, запустить готовый VBA-макрос.

Каждая публичная функция здесь — КАНДИДАТ в @mcp.tool. Регистрация в FastMCP
делается в основном проекте (см. INTEGRATION.md), чтобы этот файл оставался
импортируемым и тестируемым без запущенного MCP-сервера и без SolidWorks.

Дизайн-принципы (почему так)
----------------------------
1. FAIL LOUD. Никаких тихих `except: pass` и каскадов «пробуем 4 метода молча»,
   как в референсных репозиториях (alisamsam, vespo92). Если COM-вызов
   провалился — поднимаем исключение с контекстом. MCP-слой превратит его
   в нормальную ошибку инструмента. Скрытые фолбэки прячут реальную причину
   (версия SW, не тот тип документа, незакрытый эскиз) и ломают отладку.
2. LAZY IMPORT pywin32. `import win32com` происходит только при первом
   обращении к SolidWorks. Это позволяет ставить solidworks-mcp без pywin32
   (extra `[solidworks]`) и не падать на не-Windows при сборе/тестах сервера.
3. ЕДИНИЦЫ. SolidWorks COM API оперирует МЕТРАМИ И РАДИАНАМИ. На границе моста
   принимаем/отдаём миллиметры (привычные пользователю) и конвертируем явно.
4. ОДНО подключение на процесс (модульный синглтон `_app`). SolidWorks —
   тяжёлое десктоп-приложение, плодить экземпляры нельзя.

Требования среды (ВАЖНО)
------------------------
- ТОЛЬКО Windows + установленный лицензированный SolidWorks (2021–2025+).
- pywin32 (`pip install pywin32`).
- Этот код синтаксически корректен и проходит py_compile БЕЗ SolidWorks,
  но реально РАБОТАЕТ только там, где SolidWorks установлен и запущен.
  На машине без SolidWorks любой вызов, доходящий до COM, осознанно
  поднимет SolidWorksNotAvailable / RuntimeError — это правильное поведение,
  а не выдуманный «запуск».

Источники COM-сигнатур
----------------------
Сверено с официальной help.solidworks.com (IModelDoc2 / IModelDocExtension,
версии 2021–2024; API стабилен в 2025/2026) и с практикой из референсных
репозиториев. Ключевые методы: GetObject/Dispatch('SldWorks.Application'),
OpenDoc6, Save3, Extension.SaveAs3, ClearSelection2 (обязателен перед
экспортом STEP/STL/IGES!), EditRebuild3 / ForceRebuild3,
Parameter(name)+SystemValue, GetConfigurationNames / ShowConfiguration2,
RunMacro2.

Точность COM-сигнатур (рекомендация)
------------------------------------
Этот мост использует ПОЗДНЕЕ связывание (`win32com.client.Dispatch` /
`GetActiveObject`) — его достаточно для перечисленных методов. Если понадобятся
ТОЧНЫЕ early-bound сигнатуры (сложные ByRef-структуры, перегрузки) — сгенерируйте
типизированную обёртку из официальной SolidWorks Type Library штатным pywin32
makepy, а не реверс-инжинирингом:
    python -m win32com.client.makepy "SOLIDWORKS <ver> Type Library"
    # либо во время выполнения:
    # win32com.client.gencache.EnsureModule(<TLB GUID>, 0, <major>, <minor>)
Легальные и достаточные источники — сама TLB (поставляется с SolidWorks) и
официальная help.solidworks.com (API Help). Реверс-инжиниринг бинарей SolidWorks
(Ghidra и т. п.) НЕ применяется: EULA Dassault Systèmes это запрещает, а
TLB + API Help полностью покрывают потребность в сигнатурах.
"""

from __future__ import annotations

import os
from typing import Any, Optional

# --- Единицы: SolidWorks COM работает в МЕТРАХ ---------------------------------
_MM_PER_M = 1000.0


# --- Исключения моста ---------------------------------------------------------
class SolidWorksNotAvailable(RuntimeError):
    """pywin32 не установлен или SolidWorks недоступен на этой машине."""


class SolidWorksError(RuntimeError):
    """COM-вызов SolidWorks завершился ошибкой (поднимается с контекстом)."""


# --- Lazy import COM ----------------------------------------------------------
# Держим ссылки на модули pywin32 в module-global, чтобы импортировать их
# ровно один раз и только когда мост действительно используется.
_win32com: Any = None
_pythoncom: Any = None


def _load_com() -> None:
    """Импортировать pywin32 по требованию. Fail loud, если его нет."""
    global _win32com, _pythoncom
    if _win32com is not None:
        return
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise SolidWorksNotAvailable(
            "pywin32 не установлен. SolidWorks-мост требует Windows + pywin32: "
            "pip install 'solidworks-mcp[solidworks]'  (или: pip install pywin32)"
        ) from exc
    _win32com = win32com.client
    _pythoncom = pythoncom


def _variant_byref_int() -> Any:
    """
    VARIANT (VT_BYREF | VT_I4) для ByRef-параметров SolidWorks
    (errors/warnings в OpenDoc6, SaveAs3). pywin32 заполнит .value по возврату.

    ПОЧЕМУ: многие методы SW отдают коды ошибок через ByRef-out-параметры.
    Без правильного VARIANT pywin32 не сможет их передать, и вызов упадёт
    с COM type mismatch. Этот паттерн взят из рабочего кода alisamsam.
    """
    _load_com()
    return _win32com.VARIANT(_pythoncom.VT_BYREF | _pythoncom.VT_I4, 0)


# --- Подключение --------------------------------------------------------------
# Один экземпляр SldWorks.Application на процесс.
_app: Any = None


def connect(launch_if_needed: bool = False) -> str:
    """
    Подключиться к SolidWorks по COM. Возвращает строку версии (RevisionNumber).

    Сначала пробуем присоединиться к УЖЕ запущенному экземпляру
    (GetActiveObject). Если его нет и launch_if_needed=True — создаём новый
    через Dispatch (SolidWorks стартует, это может занять до минуты).

    ПОЧЕМУ launch_if_needed по умолчанию False: тихий автозапуск тяжёлого
    GUI-приложения в фоне MCP-сервера — сюрприз для пользователя. Пусть
    инструмент явно решит, запускать ли SW.

    КАНДИДАТ В TOOL.
    """
    global _app
    _load_com()

    if _app is not None:
        return _revision_number(_app)

    try:
        _app = _win32com.GetActiveObject("SldWorks.Application")
    except Exception:
        if not launch_if_needed:
            raise SolidWorksNotAvailable(
                "SolidWorks не запущен. Откройте SolidWorks или вызовите "
                "connect(launch_if_needed=True)."
            )
        try:
            _app = _win32com.Dispatch("SldWorks.Application")
        except Exception as exc:
            raise SolidWorksNotAvailable(
                f"Не удалось запустить SolidWorks через COM: {exc}. "
                "Убедитесь, что SolidWorks установлен и лицензирован."
            ) from exc

    _app.Visible = True
    return _revision_number(_app)


def _require_app() -> Any:
    """Вернуть активное подключение или fail loud."""
    if _app is None:
        raise SolidWorksError("Нет подключения к SolidWorks. Сначала вызовите connect().")
    return _app


def _revision_number(app: Any) -> str:
    """RevisionNumber в одних версиях SW — свойство, в других — метод."""
    rev = app.RevisionNumber
    return rev() if callable(rev) else str(rev)


def _active_doc() -> Any:
    """Активный документ или fail loud (build123d-ядро пусто не открывает)."""
    app = _require_app()
    doc = app.ActiveDoc
    if doc is None:
        raise SolidWorksError(
            "Нет активного документа SolidWorks. Откройте файл через open_document()."
        )
    return doc


def _doc_type_from_ext(path: str) -> int:
    """Тип документа SW по расширению (swDocPART=1, ASSEMBLY=2, DRAWING=3)."""
    ext = os.path.splitext(path)[1].lower()
    mapping = {".sldprt": 1, ".sldasm": 2, ".slddrw": 3}
    if ext not in mapping:
        raise SolidWorksError(
            f"Неподдерживаемое расширение SolidWorks: '{ext}'. "
            "Ожидается .sldprt / .sldasm / .slddrw."
        )
    return mapping[ext]


# --- Документы ----------------------------------------------------------------
def open_document(filepath: str) -> str:
    """
    Открыть существующий .sldprt/.sldasm/.slddrw. Возвращает заголовок документа.

    Использует OpenDoc6 с ByRef errors/warnings (swOpenDocOptions_Silent=1).
    Fail loud при ненайденном файле и при ненулевом коде ошибки SW.

    КАНДИДАТ В TOOL.
    """
    app = _require_app()
    filepath = os.path.abspath(filepath)
    if not os.path.exists(filepath):
        raise SolidWorksError(f"Файл не найден: {filepath}")

    doc_type = _doc_type_from_ext(filepath)
    errors = _variant_byref_int()
    warnings = _variant_byref_int()

    # OpenDoc6(FileName, Type, Options, Configuration, Errors, Warnings)
    # Options=1 -> swOpenDocOptions_Silent (без диалогов).
    doc = app.OpenDoc6(filepath, doc_type, 1, "", errors, warnings)

    if doc is None or int(errors.value) != 0:
        raise SolidWorksError(
            f"Не удалось открыть {filepath} (код ошибки SW={errors.value})."
        )
    return _doc_title(doc)


def save(filepath: Optional[str] = None) -> str:
    """
    Сохранить активный документ.

    - filepath=None: сохранить на месте (Save3). Документ должен быть уже сохранён.
    - filepath задан: Save As через Extension.SaveAs3 с ByRef errors/warnings.

    Возвращает фактический путь. Fail loud по ненулевым errors.

    ПОЧЕМУ SaveAs3, а не doc.SaveAs(path): SaveAs3 — современный метод
    IModelDocExtension с явными кодами ошибок (ByRef), их и проверяем.
    Референс alisamsam перебирал 3 метода молча — мы так не делаем.

    КАНДИДАТ В TOOL.
    """
    doc = _active_doc()

    if filepath is None:
        # Save3(Options, Errors, Warnings): 0 -> возврат с кодом, != 0 == ошибка.
        result = doc.Save3(1, 0, 0)  # 1 -> swSaveAsOptions_Silent
        if result != 0:
            raise SolidWorksError(f"Save3 завершился с кодом {result}.")
        return _doc_path(doc)

    filepath = os.path.abspath(filepath)
    os.makedirs(os.path.dirname(filepath), exist_ok=True)

    errors = _variant_byref_int()
    warnings = _variant_byref_int()
    # Extension.SaveAs3(Name, Version, Options, ExportData, AdvancedSaveAsOptions,
    #                   Errors, Warnings). Version=0 -> текущая; Options=1 -> Silent.
    ok = doc.Extension.SaveAs3(filepath, 0, 1, None, None, errors, warnings)
    if not ok or int(errors.value) != 0:
        raise SolidWorksError(
            f"SaveAs3 не удался: {filepath} (errors={errors.value}, warnings={warnings.value})."
        )
    return filepath


def close_document(save_first: bool = False) -> str:
    """
    Закрыть активный документ. Возвращает заголовок закрытого документа.
    Если save_first=True — сначала Save3 на месте.

    КАНДИДАТ В TOOL.
    """
    app = _require_app()
    doc = _active_doc()
    title = _doc_title(doc)
    if save_first:
        result = doc.Save3(1, 0, 0)
        if result != 0:
            raise SolidWorksError(f"Не удалось сохранить перед закрытием (код {result}).")
    app.CloseDoc(title)
    return title


def _doc_title(doc: Any) -> str:
    """GetTitle бывает свойством или методом — обрабатываем оба."""
    title = doc.GetTitle
    return title() if callable(title) else str(title)


def _doc_path(doc: Any) -> str:
    """GetPathName бывает свойством или методом."""
    path = doc.GetPathName
    return path() if callable(path) else str(path)


# --- Экспорт ------------------------------------------------------------------
# Форматы, которые SolidWorks умеет писать прямым SaveAs3 по расширению.
_EXPORT_EXTS = {".step", ".stp", ".stl", ".iges", ".igs", ".pdf", ".dxf", ".dwg", ".x_t", ".3mf"}


def export(output_path: str) -> str:
    """
    Экспортировать активный документ в формат по расширению output_path
    (STEP/STL/IGES/PDF/DXF/DWG/Parasolid/3MF). Возвращает путь.

    КРИТИЧНО: перед SaveAs3 вызываем ClearSelection2(True). По документации
    SolidWorks SaveAs экспортирует ТОЛЬКО выделенные грани/тела, если что-то
    выделено; чистая выборка гарантирует экспорт всей модели. Референсные
    репозитории этот шаг часто пропускали — отсюда «пустые» STEP-файлы.

    PDF требует документ-чертёж (.slddrw) — проверяем тип и fail loud.

    КАНДИДАТ В TOOL.
    """
    doc = _active_doc()
    output_path = os.path.abspath(output_path)
    ext = os.path.splitext(output_path)[1].lower()
    if ext not in _EXPORT_EXTS:
        raise SolidWorksError(
            f"Неподдерживаемый формат экспорта '{ext}'. "
            f"Доступно: {sorted(_EXPORT_EXTS)}."
        )
    if ext == ".pdf" and doc.GetType() != 3:  # 3 == swDocDRAWING
        raise SolidWorksError("Экспорт в PDF доступен только для чертежей (.slddrw).")

    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    # Гарантируем экспорт всей модели, а не случайно выделенной грани.
    doc.ClearSelection2(True)

    errors = _variant_byref_int()
    warnings = _variant_byref_int()
    # SaveAs3(Name, Version, Options, Errors, Warnings) на IModelDocExtension.
    ok = doc.Extension.SaveAs3(output_path, 0, 1, None, None, errors, warnings)
    if not ok or int(errors.value) != 0:
        raise SolidWorksError(
            f"Экспорт в {ext.upper()} не удался: {output_path} "
            f"(errors={errors.value}, warnings={warnings.value})."
        )
    if not os.path.exists(output_path):
        raise SolidWorksError(
            f"SaveAs3 вернул успех, но файл не создан: {output_path}."
        )
    return output_path


def export_step(output_path: str) -> str:
    """
    Явный экспорт в STEP (удобный алиас export() для частого кейса интеропа
    build123d <-> SolidWorks). Принудительно добавляет .step, если расширение
    не STEP. КАНДИДАТ В TOOL.
    """
    ext = os.path.splitext(output_path)[1].lower()
    if ext not in (".step", ".stp"):
        output_path += ".step"
    return export(output_path)


# --- Rebuild ------------------------------------------------------------------
def rebuild(force: bool = False) -> bool:
    """
    Пересобрать активную модель после изменения размеров/уравнений.

    - force=False: EditRebuild3 (пересобрать что изменилось; так быстрее).
    - force=True:  ForceRebuild3(False) (пересобрать ВСЁ дерево, top-level).

    Оба метода возвращают bool успеха — fail loud при False.

    КАНДИДАТ В TOOL.
    """
    doc = _active_doc()
    if force:
        ok = doc.ForceRebuild3(False)  # False -> только верхний уровень
        method = "ForceRebuild3"
    else:
        ok = doc.EditRebuild3()
        method = "EditRebuild3"
    if not ok:
        raise SolidWorksError(f"{method} сообщил об ошибке пересборки модели.")
    return True


# --- Размеры (driving dimensions / equations) ---------------------------------
def get_dimension(name: str) -> float:
    """
    Прочитать значение именованного размера в МИЛЛИМЕТРАХ.

    `name` — полное имя размера SolidWorks, например "D1@Sketch1" или
    "Length@Boss-Extrude1". Внутри SW хранит метры — конвертируем в мм.

    ПОЧЕМУ Parameter(name).SystemValue: это прямой и надёжный доступ к
    управляющему размеру по имени (IDimension.SystemValue в метрах).
    Fail loud, если размер с таким именем не найден.

    КАНДИДАТ В TOOL.
    """
    doc = _active_doc()
    dim = doc.Parameter(name)
    if dim is None:
        raise SolidWorksError(
            f"Размер '{name}' не найден. Формат имени: 'D1@Sketch1' или "
            "'Length@Boss-Extrude1'."
        )
    return float(dim.SystemValue) * _MM_PER_M


def set_dimension(name: str, value_mm: float, do_rebuild: bool = True) -> float:
    """
    Задать значение именованного размера (вход в МИЛЛИМЕТРАХ). Возвращает
    фактическое значение в мм после записи.

    `value_mm` конвертируется в метры и пишется в IDimension.SystemValue.
    По умолчанию вызывает rebuild(), чтобы геометрия обновилась.

    КАНДИДАТ В TOOL.
    """
    doc = _active_doc()
    dim = doc.Parameter(name)
    if dim is None:
        raise SolidWorksError(
            f"Размер '{name}' не найден. Формат имени: 'D1@Sketch1' или "
            "'Length@Boss-Extrude1'."
        )
    dim.SystemValue = float(value_mm) / _MM_PER_M
    if do_rebuild:
        rebuild(force=False)
    return float(dim.SystemValue) * _MM_PER_M


# --- Конфигурации -------------------------------------------------------------
def list_configurations() -> list[str]:
    """
    Список имён конфигураций активного документа (IModelDoc2.GetConfigurationNames).

    КАНДИДАТ В TOOL.
    """
    doc = _active_doc()
    names = doc.GetConfigurationNames()
    # COM может вернуть None / кортеж / tuple-of-tuple — нормализуем в list[str].
    if not names:
        return []
    return [str(n) for n in names]


def activate_configuration(name: str) -> str:
    """
    Активировать конфигурацию по имени (IModelDoc2.ShowConfiguration2).
    Fail loud, если SW вернул False (нет такой конфигурации). КАНДИДАТ В TOOL.
    """
    doc = _active_doc()
    if not doc.ShowConfiguration2(name):
        raise SolidWorksError(
            f"Не удалось активировать конфигурацию '{name}'. "
            f"Доступны: {list_configurations()}."
        )
    return name


# --- Запуск VBA-макро ---------------------------------------------------------
def run_macro(
    macro_path: str,
    module_name: str = "Module1",
    procedure_name: str = "main",
) -> int:
    """
    Запустить готовый VBA-макрос SolidWorks (.swp/.swb/.dll) через RunMacro2.

    ПОЧЕМУ это в мосте: часть операций SolidWorks (или фирменные пайплайны
    заказчика) проще вызвать существующим макросом, чем воспроизводить
    20-параметрические COM-вызовы. Это «escape hatch» для интеропа.
    Сам мост макросы НЕ генерирует (в отличие от vespo92) — только запускает
    переданный пользователем файл. Fail loud при ненайденном файле и при
    ненулевом коде ошибки RunMacro2.

    КАНДИДАТ В TOOL.
    """
    app = _require_app()
    macro_path = os.path.abspath(macro_path)
    if not os.path.exists(macro_path):
        raise SolidWorksError(f"Файл макроса не найден: {macro_path}")

    error = _variant_byref_int()
    # RunMacro2(PathName, ModuleName, ProcedureName, Options, Error)
    # Options=1 -> swRunMacroOption_e.swRunMacroUnloadAfterRun.
    ok = app.RunMacro2(macro_path, module_name, procedure_name, 1, error)
    if not ok or int(error.value) != 0:
        raise SolidWorksError(
            f"RunMacro2 не выполнил {procedure_name}@{module_name} из {macro_path} "
            f"(код ошибки={error.value})."
        )
    return int(error.value)


# --- Информация ---------------------------------------------------------------
def get_info() -> dict[str, Any]:
    """
    Версия SW и сведения об активном документе. Полезно как health-check
    моста перед остальными вызовами. КАНДИДАТ В TOOL.
    """
    app = _require_app()
    info: dict[str, Any] = {"revision": _revision_number(app), "active_document": None}
    doc = app.ActiveDoc
    if doc is not None:
        info["active_document"] = {
            "title": _doc_title(doc),
            "path": _doc_path(doc),
            "type": {1: "Part", 2: "Assembly", 3: "Drawing"}.get(doc.GetType(), "Unknown"),
        }
    return info


# Список функций — кандидатов в @mcp.tool (для регистрации из основного проекта).
TOOL_CANDIDATES = (
    connect,
    open_document,
    save,
    close_document,
    export,
    export_step,
    rebuild,
    get_dimension,
    set_dimension,
    list_configurations,
    activate_configuration,
    run_macro,
    get_info,
)
