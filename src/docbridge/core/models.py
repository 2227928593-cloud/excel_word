"""DocBridge 核心数据模型与定位器定义。"""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
from enum import Enum
from typing import Any


class FlowDirection(str, Enum):
    EXCEL_TO_WORD = "excel_to_word"
    EXCEL_TO_EXCEL = "excel_to_excel"
    WORD_TO_EXCEL = "word_to_excel"
    WORD_TO_WORD = "word_to_word"

    @property
    def label(self) -> str:
        return {
            FlowDirection.EXCEL_TO_WORD: "Excel → Word",
            FlowDirection.EXCEL_TO_EXCEL: "Excel → Excel",
            FlowDirection.WORD_TO_EXCEL: "Word → Excel",
            FlowDirection.WORD_TO_WORD: "Word → Word",
        }[self]


class LocatorKind(str, Enum):
    # Excel
    EXCEL_COLUMN = "excel_column"          # 表头列名
    EXCEL_CELL = "excel_cell"              # 固定单元格坐标，如 C4
    # Word
    WORD_PLACEHOLDER = "word_placeholder"  # {{字段}} 或 {字段}
    WORD_TABLE_ADJACENT = "word_table_adjacent"  # 标签格的右侧/下方单元格
    WORD_TABLE_CELL = "word_table_cell"    # 可视化点选的指定表格坐标 (table, row, col)
    WORD_TABLE_COLUMN = "word_table_column"  # 清单表头列名
    WORD_BOOKMARK = "word_bookmark"        # Word 书签
    WORD_PARAGRAPH = "word_paragraph"      # 正文段落 (按索引+可选前缀)


@dataclass
class FieldLocator:
    """统一声明式字段定位器，支持规则表与任意非固定结构文档。"""

    kind: str
    label: str  # 展示用名称（如“姓名”、“表1(R2,C4)”）
    sheet: str = ""
    header: str = ""
    coord: str = ""
    key: str = ""
    table_index: int = 0
    row: int = 0
    col: int = 0
    direction: str = "right"  # right | down
    bookmark: str = ""
    paragraph_index: int = 0
    prefix: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "FieldLocator":
        valid = {f.name for f in cls.__dataclass_fields__.values()}
        filtered = {k: v for k, v in data.items() if k in valid}
        return cls(**filtered)

    def unique_id(self) -> str:
        """用于唯一标识该定位器的键。"""
        if self.kind == LocatorKind.EXCEL_COLUMN.value:
            return f"xl_col:{self.sheet}:{self.header}"
        if self.kind == LocatorKind.EXCEL_CELL.value:
            return f"xl_cell:{self.sheet}:{self.coord}"
        if self.kind == LocatorKind.WORD_PLACEHOLDER.value:
            return f"wd_ph:{self.key}"
        if self.kind == LocatorKind.WORD_TABLE_ADJACENT.value:
            return f"wd_adj:{self.table_index}:{self.key}:{self.direction}"
        if self.kind == LocatorKind.WORD_TABLE_CELL.value:
            return f"wd_cell:{self.table_index}:{self.row}:{self.col}"
        if self.kind == LocatorKind.WORD_TABLE_COLUMN.value:
            return f"wd_tcol:{self.table_index}:{self.header}"
        if self.kind == LocatorKind.WORD_BOOKMARK.value:
            return f"wd_bm:{self.bookmark}"
        if self.kind == LocatorKind.WORD_PARAGRAPH.value:
            return f"wd_para:{self.paragraph_index}:{self.prefix}"
        return f"other:{self.kind}:{self.label}"


@dataclass
class TransformStep:
    """单个数据清洗/格式转换步骤。"""

    type: str  # strip | date_format | concat | split_pick | regex_extract | value_map | default_if_empty
    params: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {"type": self.type, "params": dict(self.params)}

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "TransformStep":
        return cls(type=data["type"], params=dict(data.get("params", {})))


@dataclass
class MappingRule:
    """单条源到目标的字段映射规则（支持多源字段拼接）。"""

    source_locators: list[FieldLocator]
    target_locator: FieldLocator
    transforms: list[TransformStep] = field(default_factory=list)
    default_value: str = ""
    required: bool = False
    concat_separator: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "source_locators": [loc.to_dict() for loc in self.source_locators],
            "target_locator": self.target_locator.to_dict(),
            "transforms": [t.to_dict() for t in self.transforms],
            "default_value": self.default_value,
            "required": self.required,
            "concat_separator": self.concat_separator,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "MappingRule":
        return cls(
            source_locators=[FieldLocator.from_dict(x) for x in data.get("source_locators", [])],
            target_locator=FieldLocator.from_dict(data["target_locator"]),
            transforms=[TransformStep.from_dict(x) for x in data.get("transforms", [])],
            default_value=data.get("default_value", ""),
            required=bool(data.get("required", False)),
            concat_separator=data.get("concat_separator", ""),
        )


@dataclass
class SourceConfig:
    """源文档读取配置。"""

    doc_type: str  # excel | word
    mode: str = "table"  # excel: table | form; word: form | table | mixed
    sheet_name: str = ""
    header_rows: list[int] = field(default_factory=lambda: [1])  # 1-based
    data_start_row: int = 2  # 1-based
    skip_empty_rows: bool = True
    fill_merged_down: bool = True
    word_table_index: int = 0

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "SourceConfig":
        valid = {f.name for f in cls.__dataclass_fields__.values()}
        return cls(**{k: v for k, v in data.items() if k in valid})


@dataclass
class TargetConfig:
    """目标文档写入配置。"""

    doc_type: str  # excel | word
    mode: str = "one_per_record"  # one_per_record | append_table
    sheet_name: str = ""
    header_row: int = 1  # 1-based
    data_start_row: int = 2  # 1-based
    word_table_index: int = 0
    filename_pattern: str = "{序号}_{主字段}"
    output_extension: str = ""  # 留空默认跟随模板；可指定 .docx/.doc/.xlsx/.xls
    conflict_policy: str = "auto_suffix"  # auto_suffix | skip | overwrite

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "TargetConfig":
        valid = {f.name for f in cls.__dataclass_fields__.values()}
        return cls(**{k: v for k, v in data.items() if k in valid})


@dataclass
class MappingProfile:
    """可持久化复用的映射方案（不含任何真实业务数据）。"""

    profile_name: str
    direction: str
    source_config: SourceConfig
    target_config: TargetConfig
    mappings: list[MappingRule] = field(default_factory=list)
    schema_version: str = "1.0"

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "profile_name": self.profile_name,
            "direction": self.direction,
            "source_config": self.source_config.to_dict(),
            "target_config": self.target_config.to_dict(),
            "mappings": [m.to_dict() for m in self.mappings],
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "MappingProfile":
        return cls(
            schema_version=data.get("schema_version", "1.0"),
            profile_name=data.get("profile_name", "未命名方案"),
            direction=data["direction"],
            source_config=SourceConfig.from_dict(data["source_config"]),
            target_config=TargetConfig.from_dict(data["target_config"]),
            mappings=[MappingRule.from_dict(m) for m in data.get("mappings", [])],
        )


@dataclass
class Record:
    """统一中间数据记录。"""

    index: int  # 1-based 记录序号
    source_file: str
    values: dict[str, Any] = field(default_factory=dict)  # key = locator.unique_id() 或 label
    raw_by_label: dict[str, Any] = field(default_factory=dict)


@dataclass
class RecordSet:
    """统一中间记录集合。"""

    records: list[Record] = field(default_factory=list)
    detected_locators: list[FieldLocator] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class TableGridPreview:
    """用于可视化点选的表格网格数据结构（Excel Sheet 或 Word Table 通用）。"""

    name: str
    index: int
    rows: int
    cols: int
    cells: list[list[str]]  # rows x cols 文本矩阵
    merged_ranges: list[tuple[int, int, int, int]] = field(default_factory=list)  # (r1, c1, r2, c2) 0-based


@dataclass
class DocumentStructure:
    """文档通用结构探测结果。"""

    file_path: str
    doc_type: str  # excel | word
    grids: list[TableGridPreview] = field(default_factory=list)
    suggested_locators: list[FieldLocator] = field(default_factory=list)
    paragraphs: list[tuple[int, str]] = field(default_factory=list)
    placeholders: list[str] = field(default_factory=list)
    bookmarks: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


@dataclass
class IssueItem:
    """脱敏后的错误或警告条目（不记录具体敏感业务值）。"""

    level: str  # warning | error
    record_index: int
    source_file: str
    field_name: str
    message: str


@dataclass
class ExecutionReport:
    """批量任务执行报告。"""

    total_records: int = 0
    succeeded: int = 0
    skipped: int = 0
    failed: int = 0
    output_files: list[str] = field(default_factory=list)
    issues: list[IssueItem] = field(default_factory=list)
    cancelled: bool = False
