# Template Spec

`template_spec.json` is the public interface that describes how a template should be filled.

## Top-level fields

- `template_source`: base DOCX used as the output skeleton
- `reference_source`: DOCX used for style and long-section structure cloning
- `output_naming`: filename pattern, for example `report-{student_name}.docx`
- `read_only_fields`: fields that exist in the form but should not be filled by default
- `fields`: field definitions

## Field definition

Each item in `fields[]` supports:

- `key`: stable internal field name
- `label`: human-readable label
- `locator_type`: how the field is located
- `locator`: locator payload
- `required`: whether missing input should fail
- `style_strategy`: where paragraph style comes from
- `multiline_mode`: how text is split into output paragraphs
- `generator`: optional `module:function` hook for computed values

## Locator model

The framework currently supports:

- `paraId`
- `text_anchor`
- `bookmark`
- `content_control`
- `xpath`

`locator` may also include `fallbacks`, which are tried in order if the primary locator fails.

## Style strategy

- `clone_target_paragraph`: reuse style from the target template paragraph(s)
- `clone_reference_paragraphs`: reuse style from the reference document paragraph group

Use `clone_reference_paragraphs` for long-form sections where the blank template does not fully describe paragraph count or spacing.

## Multiline mode

- `single_paragraph`: one output paragraph
- `line_breaks`: one paragraph with line breaks
- `paragraphs`: split into multiple paragraphs

## Example

```json
{
  "template_source": "assets/template.docx",
  "reference_source": "assets/reference.docx",
  "output_naming": "report-{student_name}.docx",
  "read_only_fields": ["teacher_comment"],
  "fields": [
    {
      "key": "student_name",
      "label": "Student Name",
      "locator_type": "paraId",
      "locator": {
        "template_para_ids": ["1A000041"],
        "reference_para_ids": ["1A000041"]
      },
      "required": true,
      "style_strategy": "clone_target_paragraph",
      "multiline_mode": "single_paragraph"
    }
  ]
}
```
