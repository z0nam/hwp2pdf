"""Format, extension and Hancom automation constants.

Importable without tkinter or pywin32 so the conversion server and the remote
client can share them.
"""

from pathlib import Path

from hwp2pdf import paths

from hwp2pdf.version import __version__

APP_NAME = "HWP/HWPX -> PDF/DOCX Converter"


DEFAULT_OPEN_OPTION = "forceopen:true;versionwarning:false;"


BASE_EXTENSIONS = (".hwp", ".hwpx")


OUTPUT_FORMATS = {
    "PDF": ".pdf",
    "DOCX": ".docx",
    "HWPX": ".hwpx",
}


SAVE_FORMAT_ALIASES = {
    "PDF": ("PDF",),
    "DOCX": ("OOXML", "DOCX", "MSWORD"),
    "HWPX": ("HWPX", "HWPML2X"),
}


HWP_SECURITY_MODULE = ("FilePathCheckDLL", "FilePathCheckerModule")


HWP_SECURITY_REG_KEY = r"Software\HNC\HwpAutomation\Modules"


HWP_SECURITY_REG_VALUE = "FilePathCheckerModule"


HWP_SECURITY_DLL_NAME = "FilePathCheckerModule.dll"


MESSAGE_BOX_AUTO_CONFIRM = 0x10


HANCOM_BLOCKING_DIALOG_MESSAGES = (
    "복합 파일을 현재 구현하기에 너무 큽니다.",
    "알 수 없는 형식의 파일입니다.",
)


HANCOM_DIALOG_CONFIRM_BUTTONS = ("확인", "OK", "예", "Yes", "계속", "Continue", "닫기", "Close")


HWP_FILEHEADER_STREAM = "FileHeader"


HWP_FILE_SIGNATURE = b"HWP Document File"


HWP_FLAG_COMPRESSED = 1 << 0


HWP_FLAG_PASSWORD_PROTECTED = 1 << 1


HWP_FLAG_DISTRIBUTION_DOCUMENT = 1 << 2


def enabled_extensions():
    return BASE_EXTENSIONS


def output_extension(output_format: str):
    return OUTPUT_FORMATS[output_format]


#: ``--resave-hwpx`` writes an HWPX source re-saved by Hangul next to it under
#: this suffix, so the original is never the output.
RESAVED_HWPX_SUFFIX = ".resaved.hwpx"


def is_resaved_hwpx(path):
    """True for a file this tool itself wrote with ``--resave-hwpx``."""
    return Path(path).name.lower().endswith(RESAVED_HWPX_SUFFIX)


def applicable_output_formats(source, output_formats, resave_hwpx=False):
    """Return outputs that cannot overwrite ``source`` itself.

    HWPX is an export target for legacy HWP input. Exporting an HWPX source as
    HWPX would resolve to the source path and destroy the original document,
    so it is only planned with ``resave_hwpx``, which writes
    ``<stem>.resaved.hwpx`` instead (:func:`output_path_for`). A file that is
    already such a re-save is never re-saved again, so repeated folder runs do
    not pile up ``.resaved.resaved.hwpx``.
    """
    source_suffix = Path(source).suffix.lower()
    return tuple(
        output_format
        for output_format in output_formats
        if not (
            output_format == "HWPX"
            and source_suffix == ".hwpx"
            and (not resave_hwpx or is_resaved_hwpx(source))
        )
    )


def output_path_for(source, output_format):
    """Where ``source`` converted to ``output_format`` is written (beside it).

    ``<stem><ext>``, except an HWPX source saved as HWPX (``--resave-hwpx``),
    which goes to ``<stem>.resaved.hwpx`` so it cannot replace the source.
    """
    source = Path(source)
    if output_format == "HWPX" and source.suffix.lower() == ".hwpx":
        return source.with_name(source.stem + RESAVED_HWPX_SUFFIX)
    return source.with_suffix(output_extension(output_format))


APP_TITLE = f"{APP_NAME} v{__version__}"

# Both were ``%LOCALAPPDATA%``/``C:\temp`` literals before the macOS port; on
# Windows ``paths`` resolves to exactly the same locations.
TEMP_WORKDIR = paths.temp_workdir()
HWP_SECURITY_INSTALL_DIR = paths.security_install_dir()
