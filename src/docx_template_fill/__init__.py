"""Public package interface for spec-driven DOCX template filling."""

from .framework import (
    RenderError,
    SpecValidationError,
    TemplateFrameworkError,
    analyze_template,
    fill_template,
    load_json,
    load_template_spec,
    save_json,
    verify_rendered_output,
    verify_spec,
)

__all__ = [
    "TemplateFrameworkError",
    "SpecValidationError",
    "RenderError",
    "analyze_template",
    "fill_template",
    "load_json",
    "load_template_spec",
    "save_json",
    "verify_rendered_output",
    "verify_spec",
]

__version__ = "0.1.0"
