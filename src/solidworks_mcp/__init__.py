"""solidworks_mcp - MCP server for SolidWorks automation.

The primary surface is SolidWorks interop over COM (the ``sw_*`` tools): open and
save native .sldprt/.sldasm/.slddrw, read/write driving dimensions, list/activate
configurations, export STEP, rebuild, and run VBA macros. These register
automatically on any machine with pywin32.

A secondary, cross-platform build123d code-CAD engine is also exposed: generate
geometry from Python code (OCCT B-rep) with PNG visual feedback, metrics, a
minimal DFM check, batch generation, and STEP/STL export -- handy for producing
parts in code and handing them to SolidWorks as STEP.
"""

__version__ = "0.1.0"
