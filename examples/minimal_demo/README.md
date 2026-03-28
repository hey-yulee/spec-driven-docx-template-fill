# Minimal Demo

This example shows the smallest useful workflow:

1. Analyze the template
2. Fill the template from JSON input
3. Verify the rendered output

```bash
docx-template-analyze --spec examples/minimal_demo/template_spec.json --output examples/minimal_demo/analysis.json
docx-template-fill examples/minimal_demo/template_spec.json examples/minimal_demo/fill_input.json --output examples/minimal_demo/output.docx --report examples/minimal_demo/render-report.json
docx-template-verify examples/minimal_demo/template_spec.json --output-docx examples/minimal_demo/output.docx --render-report examples/minimal_demo/render-report.json
```
