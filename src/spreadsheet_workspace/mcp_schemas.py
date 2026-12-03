"""Pydantic v2 validation schemas and error payloads for the MCP server."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class FilterSpec(BaseModel):
    """Single column filter condition for ``query_table``."""

    column: str = Field(..., min_length=1, description="Column name to filter on.")
    operator: Literal["eq", "ne", "gt", "ge", "lt", "le", "contains"] = Field(
        ..., description="Comparison operator supported by select_rows."
    )
    value: Any = Field(..., description="Comparison value.")


class CellChangeSpec(BaseModel):
    """Targeted cell edit specification for ``edit_workbook``."""

    sheet: str = Field(..., min_length=1, description="Target worksheet title.")
    cell: str = Field(
        ...,
        pattern=r"^[A-Za-z]{1,3}[1-9][0-9]*$",
        description="A1-style cell coordinate (for example 'B2').",
    )
    value: Any = Field(default=None, description="Optional new cell value.")
    number_format: str | None = Field(default=None, description="Optional Excel number format.")
    bold: bool | None = Field(default=None, description="Optional bold font toggle.")
    fill: str | None = Field(
        default=None,
        pattern=r"^#?[0-9A-Fa-f]{6}$",
        description="Optional 6-digit hex fill color (for example 'D9E1F2').",
    )

    def to_edit_dict(self) -> dict[str, Any]:
        """Convert to the dictionary contract expected by ``edit_workbook``."""
        payload: dict[str, Any] = {"sheet": self.sheet, "cell": self.cell.upper()}
        if "value" in self.model_fields_set:
            payload["value"] = self.value
        if self.number_format is not None:
            payload["number_format"] = self.number_format
        if self.bold is not None:
            payload["bold"] = self.bold
        if self.fill is not None:
            payload["fill"] = self.fill.lstrip("#").upper()
        return payload


class ErrorPayload(BaseModel):
    """Structured error response returned inside MCP tool errors."""

    ok: Literal[False] = False
    error_code: str
    message: str
