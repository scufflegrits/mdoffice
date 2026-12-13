# Template supplements

A template supplement is a group's own styles, kept beside a template. It can override the official template's styles and add new ones, so the group's documents look the same as each other without changing the official template. The converter uses a supplement whenever it finds one beside the template's JSON.

Engineers writing documents do not need one. The person who sets up a template for a group makes it.

## What is in this folder

| File | Purpose |
| --- | --- |
| `supplement.json` | The sample's settings: which styles to copy, and which Markdown feature each style is for |
| `supplement.docx` | A small Word file holding the sample's styles |
| `New-SupplementDocx.ps1` | Makes `supplement.docx` without Word. The tests use it too. |

The sample does two things:

- It **adds** a **Group Divider** style, a thin grey line, and uses it for horizontal lines (`---` on a line of its own, after a blank line). Without a supplement, horizontal lines stop the conversion.
- It **overrides** the template's **Note** style with a blue bar and light-blue shading.

To try it, copy `supplement.json` and `supplement.docx` into a template's folder, beside its `template.json`, such as `../../md-portal/templates/operations-report/`. Remove them again to go back to the official look.

## Making one for a group

1. **Make the Word file.** In Word, start a new document and create the group's styles with **Styles > Create a Style**, or change an existing style.
   - To **override** a template style, give yours exactly the same name as the template's, such as `Note`.
   - To **add** a style, give it a new name, such as `Group Divider`.
   - Base new styles on the template's own styles, such as **Body Text**, so they keep its font.
   - Use paragraph and character styles only. List styles, with numbering, and table styles cannot be copied yet.

   Save it as `supplement.docx`.
2. **Find the style IDs.** Word shows style names, but the converter uses IDs, which are usually the name without spaces. To list both, run this in PowerShell 7:

   ~~~powershell
   $zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path supplement.docx))
   $styles = [xml] [IO.StreamReader]::new($zip.GetEntry('word/styles.xml').Open()).ReadToEnd(); $zip.Dispose()
   $styles.styles.style | Select-Object styleId, @{ n = 'name'; e = { $_.name.val } }, type
   ~~~

3. **Write `supplement.json`:**

   ~~~json
   {
     "styleFile": "supplement.docx",
     "copyStyles": ["GroupDivider", "Note"],
     "styles": {
       "horizontalLine": "GroupDivider"
     }
   }
   ~~~

   | Setting | Meaning |
   | --- | --- |
   | `styleFile` | The Word file with the styles. `supplement.docx` if left out. |
   | `copyStyles` | The IDs of the styles to copy into each converted document. A style with the same ID as the template's replaces it; any other is added. A style they are based on or linked to is copied too, if the template lacks it. |
   | `styles` | Which feature each style is for, with the same names as in the template's JSON, such as `note`, `code` or `body`. An entry here replaces the template's. `horizontalLine` is the one feature only a supplement can add. |

4. **Put both files beside the template's JSON**, and convert a test document. A conversion says what the supplement changed, and so does the portal, after a check.

## Leaving it out

To convert with the official template's look, add `-NoSupplement` to the converter's command. In the portal, restart it after adding a supplement, then clear **Use supplement** under the template's cover. The box starts ticked each time the page opens.

## What stops the conversion

A supplement that cannot be used stops every conversion with that template, with a message saying why, until it is fixed or removed:

- `supplement.json` is not valid JSON, or has an unknown setting
- the Word file is missing, or lacks a style in `copyStyles`
- a copied style is a list or table style
- a copied style has a template style's name under another ID
- a copied style is based on a style that neither file has
- `styles` names an unknown feature, or a style that neither the template nor `copyStyles` has

See "Template supplements" in [`../CLAUDE.md`](../CLAUDE.md) for the decisions behind this.
