# Excel OLE frame template

ExcelOleFrame.xml preserves the Office-authored graphic frame from the v1.3.0 QA sample. It retains the markup-compatibility choices and both native OLE branches. The nonvisual IDs, names, placement, image dimensions and resource relationships are placeholders supplied again for each insertion.

The sample documents, workbooks and image bytes are excluded. The bridge generates a separate local workbook and preview for each inserted shape.

The worksheet preview is generated per object from one layout. It is written as an SVG and a formatted EMF fallback.
