"""Shared error types."""


class ToolError(Exception):
    """Expected user-facing tool failure; reported as an MCP tool result with isError=true."""
