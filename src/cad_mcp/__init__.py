"""cad_mcp - MCP server for LLM-driven CAD automation on build123d.

MVP per CAD_MCP brainstorm: code-CAD core (build123d / OCCT B-rep) exposed over
FastMCP, with mandatory visual feedback (PNG preview back to the LLM), metrics,
a minimal DFM check, batch generation, and STEP/STL export.
"""

__version__ = "0.1.0"
