import sys
import base64
import os
import io
import re
import html
import tempfile

from typing import BinaryIO, Any
from operator import attrgetter

from ._html_converter import HtmlConverter
from ._xlsx_converter import XlsxConverter, XlsConverter
from ._docx_converter import DocxConverter
from ._llm_caption import llm_caption
from .._base_converter import DocumentConverter, DocumentConverterResult
from .._stream_info import StreamInfo
from .._exceptions import MissingDependencyException, MISSING_DEPENDENCY_MESSAGE

# Try loading optional (but in this case, required) dependencies
# Save reporting of any exceptions for later
_dependency_exc_info = None
try:
    import pptx
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.oxml.ns import qn
    import olefile
except ImportError:
    # Preserve the error and stack trace for later
    _dependency_exc_info = sys.exc_info()


ACCEPTED_MIME_TYPE_PREFIXES = [
    "application/vnd.openxmlformats-officedocument.presentationml",
]

ACCEPTED_FILE_EXTENSIONS = [".pptx"]


class PptxConverter(DocumentConverter):
    """
    Converts PPTX files to Markdown. Supports heading, tables and images with alt text.
    """

    def __init__(self):
        super().__init__()
        self._html_converter = HtmlConverter()
        self._xlsx_converter = XlsxConverter()
        self._xls_converter = XlsConverter()
        self._docx_converter = DocxConverter()

    def accepts(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,  # Options to pass to the converter
    ) -> bool:
        mimetype = (stream_info.mimetype or "").lower()
        extension = (stream_info.extension or "").lower()

        if extension in ACCEPTED_FILE_EXTENSIONS:
            return True

        for prefix in ACCEPTED_MIME_TYPE_PREFIXES:
            if mimetype.startswith(prefix):
                return True

        return False

    def convert(
        self,
        file_stream: BinaryIO,
        stream_info: StreamInfo,
        **kwargs: Any,  # Options to pass to the converter
    ) -> DocumentConverterResult:
        # Check the dependencies
        if _dependency_exc_info is not None:
            raise MissingDependencyException(
                MISSING_DEPENDENCY_MESSAGE.format(
                    converter=type(self).__name__,
                    extension=".pptx",
                    feature="pptx",
                )
            ) from _dependency_exc_info[
                1
            ].with_traceback(  # type: ignore[union-attr]
                _dependency_exc_info[2]
            )

        # Perform the conversion
        presentation = pptx.Presentation(file_stream)
        md_content = ""
        slide_num = 0
        for slide in presentation.slides:
            slide_num += 1

            md_content += f"\n\n<!-- Slide number: {slide_num} -->\n"

            title = slide.shapes.title

            def get_shape_content(shape, **kwargs):
                nonlocal md_content
                
                # Check for OLE Objects first
                if shape.shape_type in (MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT, MSO_SHAPE_TYPE.LINKED_OLE_OBJECT):
                     ole_md = self._convert_ole_object(shape, slide.part, **kwargs)
                     if ole_md:
                         md_content += ole_md
                     return
                # Pictures
                if self._is_picture(shape):
                    # https://github.com/scanny/python-pptx/pull/512#issuecomment-1713100069

                    llm_description = ""
                    alt_text = ""

                    # Potentially generate a description using an LLM
                    llm_client = kwargs.get("llm_client")
                    llm_model = kwargs.get("llm_model")
                    if llm_client is not None and llm_model is not None:
                        # Prepare a file_stream and stream_info for the image data
                        image_filename = shape.image.filename
                        image_extension = None
                        if image_filename:
                            image_extension = os.path.splitext(image_filename)[1]
                        image_stream_info = StreamInfo(
                            mimetype=shape.image.content_type,
                            extension=image_extension,
                            filename=image_filename,
                        )

                        # Ensure safe image format (e.g. convert EMF/TIFF -> PNG)
                        image_stream, image_stream_info, updated_blob, updated_ct, updated_ext = self._prepare_image_for_llm(
                            shape.image, image_filename, image_extension, llm_client
                        )

                        # Only caption if we have a safe/supported image format
                        # (If conversion failed, we might still have x-emf/wmf, which we should skip sending to VLM)
                        supported_mimetypes = {"image/png", "image/jpeg", "image/jpg", "image/webp"}
                        current_mimetype = (image_stream_info.mimetype or "").lower()
                        
                        # Caption the image
                        if current_mimetype in supported_mimetypes:
                            try:
                                llm_description = llm_caption(
                                    image_stream,
                                    image_stream_info,
                                    client=llm_client,
                                    model=llm_model,
                                    prompt=kwargs.get("llm_prompt"),
                                )
                            except Exception:
                                # Unable to generate a description
                                pass

                    # Also grab any description embedded in the deck
                    try:
                        alt_text = shape._element._nvXxPr.cNvPr.attrib.get("descr", "")
                    except Exception:
                        # Unable to get alt text
                        pass

                    # Prepare the alt, escaping any special characters
                    alt_text = "\n".join([llm_description, alt_text]) or shape.name
                    alt_text = re.sub(r"[\r\n\[\]]", " ", alt_text)
                    alt_text = re.sub(r"\s+", " ", alt_text).strip()

                    # If keep_data_uris is True, use base64 encoding for images
                    if kwargs.get("keep_data_uris", False):
                        # Use converted blob if available, else original
                        final_blob = shape.image.blob
                        final_ct = shape.image.content_type or "image/png"
                        if 'updated_blob' in locals() and updated_blob:
                             final_blob = updated_blob
                             final_ct = updated_ct

                        b64_string = base64.b64encode(final_blob).decode("utf-8")
                        md_content += f"\n![{alt_text}](data:{final_ct};base64,{b64_string})\n"
                    else:
                        # A placeholder name
                        final_ext = os.path.splitext(shape.image.filename)[1] if shape.image.filename else ".jpg"
                        if 'updated_ext' in locals() and updated_ext:
                             final_ext = updated_ext
                        
                        filename = re.sub(r"\W", "", shape.name) + final_ext
                        md_content += "\n![" + alt_text + "](" + filename + ")\n"

                # Tables
                if self._is_table(shape):
                    md_content += self._convert_table_to_markdown(shape.table, **kwargs)

                # Charts
                if shape.has_chart:
                    md_content += "CHART FOUND CHART FOUND!!!"
                    md_content += self._convert_chart_to_markdown(shape.chart)

                # Text areas
                elif shape.has_text_frame:
                    if shape == title:
                        md_content += "# " + shape.text.lstrip() + "\n"
                    else:
                        md_content += shape.text + "\n"

                # SmartArt (IGX_GRAPHIC)
                if shape.shape_type == pptx.enum.shapes.MSO_SHAPE_TYPE.IGX_GRAPHIC:
                    md_content += self._convert_smart_art(shape, slide.part, **kwargs)

                # Media (Video/Audio) / Web Video
                if shape.shape_type in (pptx.enum.shapes.MSO_SHAPE_TYPE.MEDIA, pptx.enum.shapes.MSO_SHAPE_TYPE.WEB_VIDEO):
                    md_content += self._convert_media(shape)

                # Group Shapes / Diagrams / Canvas (Recursive)
                if shape.shape_type in (
                    pptx.enum.shapes.MSO_SHAPE_TYPE.GROUP, 
                    pptx.enum.shapes.MSO_SHAPE_TYPE.DIAGRAM,
                    pptx.enum.shapes.MSO_SHAPE_TYPE.CANVAS
                ):
                    # Some types might not support .shapes iteration in python-pptx, check first
                    if hasattr(shape, "shapes"):
                        sorted_shapes = sorted(
                            shape.shapes,
                            key=lambda x: (
                                float("-inf") if not x.top else x.top,
                                float("-inf") if not x.left else x.left,
                            ),
                        )
                        for subshape in sorted_shapes:
                            get_shape_content(subshape, **kwargs)

            sorted_shapes = sorted(
                slide.shapes,
                key=lambda x: (
                    float("-inf") if not x.top else x.top,
                    float("-inf") if not x.left else x.left,
                ),
            )
            for shape in sorted_shapes:
                get_shape_content(shape, **kwargs)

            # Extract Background/Master Content
            bg_info = self._get_background_content(slide, **kwargs)
            if bg_info:
                md_content += f"\n\n{bg_info}"

            md_content = md_content.strip()

            if slide.has_notes_slide:
                md_content += "\n\n### Notes:\n"
                notes_frame = slide.notes_slide.notes_text_frame
                if notes_frame is not None:
                    md_content += notes_frame.text
                md_content = md_content.strip()

        return DocumentConverterResult(markdown=md_content.strip())

    def _is_picture(self, shape):
        if shape.shape_type == pptx.enum.shapes.MSO_SHAPE_TYPE.PICTURE:
            return True
        if shape.shape_type == pptx.enum.shapes.MSO_SHAPE_TYPE.LINKED_PICTURE:
            return True
        if shape.shape_type == pptx.enum.shapes.MSO_SHAPE_TYPE.PLACEHOLDER:
            if hasattr(shape, "image"):
                return True
        return False

    def _is_table(self, shape):
        if shape.shape_type == pptx.enum.shapes.MSO_SHAPE_TYPE.TABLE:
            return True
        return False

    def _convert_table_to_markdown(self, table, **kwargs):
        # Write the table as HTML, then convert it to Markdown
        html_table = "<html><body><table>"
        first_row = True
        for row in table.rows:
            html_table += "<tr>"
            for cell in row.cells:
                if first_row:
                    html_table += "<th>" + html.escape(cell.text) + "</th>"
                else:
                    html_table += "<td>" + html.escape(cell.text) + "</td>"
            html_table += "</tr>"
            first_row = False
        html_table += "</table></body></html>"

        return (
            self._html_converter.convert_string(html_table, **kwargs).markdown.strip()
            + "\n"
        )

    def _convert_chart_to_markdown(self, chart):
        try:
            md = "\n\n### Chart"
            if chart.has_title:
                md += f": {chart.chart_title.text_frame.text}"
            md += "\n\n"
            data = []
            category_names = [c.label for c in chart.plots[0].categories]
            series_names = [s.name for s in chart.series]
            data.append(["Category"] + series_names)

            for idx, category in enumerate(category_names):
                row = [category]
                for series in chart.series:
                    row.append(series.values[idx])
                data.append(row)

            markdown_table = []
            for row in data:
                markdown_table.append("| " + " | ".join(map(str, row)) + " |")
            header = markdown_table[0]
            separator = "|" + "|".join(["---"] * len(data[0])) + "|"
            return md + "\n".join([header, separator] + markdown_table[1:])
        except ValueError as e:
            # Handle the specific error for unsupported chart types
            if "unsupported plot type" in str(e):
                return "\n\n[unsupported chart]\n\n"
        except Exception:
            # Catch any other exceptions that might occur
            return "\n\n[unsupported chart]\n\n"

    def _get_ole_info(self, shape, slide_part):
        # ... (Same as before)
        ole_objs = shape.element.xpath(".//p:oleObj")
        if not ole_objs:
            return None
        ole = ole_objs[0]
        prog_id = ole.get("progId")
        rId = ole.get(qn("r:id"))

        is_linked = ole.find(qn("p:link")) is not None

        if is_linked:
            rel = getattr(slide_part, "rels", {}).get(rId) if hasattr(slide_part, "rels") else None
            target = getattr(rel, "target_ref", None) or getattr(rel, "target", None)
            return {"kind": "linked", "prog_id": prog_id, "rId": rId, "target": str(target) if target else None}

        try:
            part = slide_part.related_part(rId)
        except KeyError:
            return None
            
        partname = getattr(part, "partname", None)
        content_type = getattr(part, "content_type", None)
        blob = getattr(part, "blob", None)
        filename = os.path.basename(str(partname)) if partname else None

        return {
            "kind": "embedded",
            "prog_id": prog_id,
            "rId": rId,
            "filename": filename,
            "content_type": content_type,
            "blob": blob,
        }

    def _convert_ole_object(self, shape, slide_part, **kwargs):
        """
        Refactored OLE object handler.
        """
        ole_info = self._get_ole_info(shape, slide_part)
        if not ole_info:
            return ""

        prog_id = ole_info.get("prog_id") or ""
        md_content = f"\n\n[OLE Object: {shape.name} | ProgID: {prog_id}]"
        
        blob = ole_info.get("blob")
        filename = ole_info.get("filename") or "embedded_file.bin"
        content_extracted = False

        # Attempt to parse embedded content based on ProgID
        if blob:
            try:
                converted_markdown = None
                
                # Excel (xlsx) - usually works with stream
                if "Excel.Sheet.12" in prog_id:
                    stream = io.BytesIO(blob)
                    converted_markdown = self._xlsx_converter.convert(stream, StreamInfo(extension=".xlsx"), **kwargs).markdown
                
                # Excel (xls) or MSGraph
                elif "Excel.Sheet.8" in prog_id or "MSGraph.Chart" in prog_id:
                    stream = io.BytesIO(blob)
                    converted_markdown = self._xls_converter.convert(stream, StreamInfo(extension=".xls"), **kwargs).markdown

                # Word (docx)
                elif "Word.Document.12" in prog_id:
                    stream = io.BytesIO(blob)
                    converted_markdown = self._docx_converter.convert(stream, StreamInfo(extension=".docx"), **kwargs).markdown

                if converted_markdown:
                    md_content += "\n" + converted_markdown + "\n"
                    content_extracted = True
            except Exception as e:
                # Fallback if parsing fails
                # print(f"DEBUG: OLE Parsing failed: {e}") 
                pass

        if not content_extracted:
            if ole_info.get("kind") == "linked":
                md_content += f"(Linked to: {ole_info.get('target')})\n"
            else:
                md_content += self._get_ole_preview_markdown(shape, slide_part, filename, blob, **kwargs)
        
        return md_content

    def _get_ole_preview_markdown(self, shape, slide_part, filename, blob, **kwargs):
        """
        Extracts OLE preview image, applies smart background if needed, and returns markdown.
        """
        md_content = ""
        preview_extracted = False
        try:
             # Use qn/namespaces to find the preview picture
             # Check for picture (usually inside p:oleObj -> p:pic)
             preview_rids = shape.element.xpath(".//p:pic//a:blip/@r:embed")
             if preview_rids:
                 rid = preview_rids[0]
                 img_part = slide_part.related_part(rid)
                 img_blob = img_part.blob
                 img_ct = img_part.content_type
                 if "x-emf" in img_ct:
                     img_ext = ".emf"
                 elif "x-wmf" in img_ct:
                     img_ext = ".wmf"
                 else:
                     img_ext = ".png"
                 
                 if img_ext in (".emf", ".wmf") and kwargs.get("llm_client"):
                     # Smart Background/Safe Image Logic
                     try:
                         updated_blob, updated_ext, updated_ct, converted = self._convert_to_safe_image(img_blob, img_ext, llm_client=kwargs.get("llm_client"))
                         if converted:
                             img_blob = updated_blob
                             img_ext = updated_ext
                             img_ct = updated_ct
                     except Exception:
                         pass

                 if kwargs.get("keep_data_uris", False):
                      b64_string = base64.b64encode(img_blob).decode("utf-8")
                      md_content += f"\n![OLE Preview](data:{img_ct};base64,{b64_string})\n"
                 else:
                      md_content += f"\n![OLE Preview]({filename}{img_ext})\n"
                 
                 # Attempt LLM captioning for the preview image
                 llm_client = kwargs.get("llm_client")
                 llm_model = kwargs.get("llm_model")
                 
                 supported_mimetypes = {"image/png", "image/jpeg", "image/jpg", "image/webp"}
                 current_mimetype = (img_ct or "").lower()

                 if llm_client and llm_model and current_mimetype in supported_mimetypes:
                     try:
                         # llm_caption handles base64 encoding
                         caption = llm_caption(
                             io.BytesIO(img_blob), 
                             StreamInfo(mimetype=img_ct, extension=img_ext),
                             client=llm_client, 
                             model=llm_model, 
                             prompt=kwargs.get("llm_prompt")
                         )
                         if caption:
                             md_content += f"\n> {caption.strip()}\n"
                     except Exception:
                         pass

                 preview_extracted = True
        except Exception:
             pass

        if not preview_extracted:
            # Embedded fallback
            if blob:
                if kwargs.get("keep_data_uris", False):
                    ct = "application/octet-stream" # Default
                    b64_string = base64.b64encode(blob).decode("utf-8")
                    md_content += f"\n![{filename}](data:{ct};base64,{b64_string})\n"
                else:
                    md_content += f"\n[Embedded File: {filename} ({len(blob)} bytes)]\n"
        return md_content

    def _convert_to_safe_image(self, img_blob, img_ext, llm_client=None):
        """
        Ensures the image is in a safe format (PNG/JPEG) for VLMs.
        If unsafe (EMF, WMF, BMP, etc.), converts to PNG.
        Applies Smart Background logic (Inkscape/Pillow) to ensure visibility.
        Returns (new_blob, new_ext, new_ct, was_converted).
        """
        SAFE_EXTENSIONS = {".png", ".jpg", ".jpeg"}
        
        # If already safe and we don't strictly need smart bg (unless transparent?), return.
        # But user asked to apply "same logic [smart bg]" if converting.
        # If it IS safe, we might still want to check transparency?
        # For optimization, we only process if unsafe OR if we suspect transparency issues?
        # User said: "if ... not a safe image format ... converted ... with the same logic".
        # So primarily for unsafe formats.
        
        if not img_ext:
            img_ext = ""

        if img_ext.lower() in SAFE_EXTENSIONS:
            return img_blob, img_ext, None, False

        import shutil
        import tempfile
        import subprocess
        from PIL import Image

        new_blob = None
        new_ext = ".png"
        new_ct = "image/png"
        converted = False

        # Try Inkscape for Vectors (EMF/WMF/SVG)
        if img_ext.lower() in {".emf", ".wmf", ".svg"}:
            inkscape_path = shutil.which("inkscape")
            if inkscape_path:
                try:
                    with tempfile.NamedTemporaryFile(suffix=img_ext, delete=False) as tmp_in:
                        tmp_in.write(img_blob)
                        tmp_in_path = tmp_in.name
                    
                    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp_out:
                        tmp_out_path = tmp_out.name

                    try:
                        # Convert to PNG (Transparent)
                        subprocess.check_call([
                            inkscape_path, "--export-type=png", f"--export-filename={tmp_out_path}", 
                            "--export-background-opacity=0", tmp_in_path
                        ], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                        
                        if os.path.exists(tmp_out_path):
                            # Analyze and Apple Smart BG
                            new_blob = self._apply_smart_bg_to_png_file(tmp_out_path)
                            converted = True
                    finally:
                        if os.path.exists(tmp_in_path): os.remove(tmp_in_path)
                        if os.path.exists(tmp_out_path): os.remove(tmp_out_path)
                except Exception:
                    pass

        # Try Pillow for Rasters (BMP, TIFF, etc.) or if Inkscape failed/unused
        if not converted:
            try:
                with io.BytesIO(img_blob) as bio:
                    img = Image.open(bio)
                    # Convert to RGBA for consistency
                    img = img.convert("RGBA")
                    
                    # We can use a temp file or just in-memory if Pillow supports it.
                    # Re-use the smart bg logic which takes a FILE path currently.
                    # Let's adapt _apply_smart_bg_to_png_file to take an Image object or handle memory?
                    # Or just write to temp png to reuse logic (easier for contrast check).
                    
                    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp_png:
                        img.save(tmp_png, format="PNG")
                        tmp_png_path = tmp_png.name
                    
                    try:
                        new_blob = self._apply_smart_bg_to_png_file(tmp_png_path)
                        converted = True
                    finally:
                        if os.path.exists(tmp_png_path): os.remove(tmp_png_path)
                        
            except Exception:
                pass
        
        if converted and new_blob:
            return new_blob, new_ext, new_ct, True
            
        return img_blob, img_ext, None, False

    def _apply_smart_bg_to_png_file(self, png_path):
        """
        Helper to analyze PNG file contrast and apply BG if needed.
        Returns bytes of new PNG.
        """
        from PIL import Image
        try:
            img = Image.open(png_path).convert("RGBA")
            data = img.getdata()
            r_tot, g_tot, b_tot, count = 0, 0, 0, 0
            
            # Subsample for performance if needed?
            # For now full scan.
            for r, g, b, a in data:
                if a > 0:
                    r_tot += r; g_tot += g; b_tot += b; count += 1
            
            avg_lum = 0
            if count > 0:
                avg_lum = 0.299*(r_tot/count) + 0.587*(g_tot/count) + 0.114*(b_tot/count)
            
            # Choose BG
            bg_color = (0, 0, 0, 255) if avg_lum > 127 else (255, 255, 255, 255)
            
            # Composite
            new_img = Image.new("RGBA", img.size, bg_color)
            new_img.alpha_composite(img)
            
            with io.BytesIO() as bio:
                new_img.save(bio, format="PNG")
                return bio.getvalue()
        except Exception:
            return None

    def _prepare_image_for_llm(self, image_shape, filename, extension, llm_client):
        """
        Helper to prepare safe image stream for LLM.
        """
        image_stream = io.BytesIO(image_shape.blob)
        image_stream_info = StreamInfo(
            mimetype=image_shape.content_type,
            extension=extension,
            filename=filename,
        )
        updated_blob, updated_ct, updated_ext = None, None, None

        try:
             updated_blob, updated_ext, updated_ct, converted = self._convert_to_safe_image(
                 image_shape.blob, extension, llm_client=llm_client
             )
             if converted:
                 image_stream = io.BytesIO(updated_blob)
                 image_stream_info = StreamInfo(
                     mimetype=updated_ct,
                     extension=updated_ext,
                     filename=os.path.splitext(filename)[0] + updated_ext if filename else "image" + updated_ext
                 )
        except Exception:
             pass
        return image_stream, image_stream_info, updated_blob, updated_ct, updated_ext

    def _convert_smart_art(self, shape, slide_part, **kwargs):
        """
        Extracts text from SmartArt.
        """
        md_content = f"\n\n[SmartArt: {shape.name}]\n"
        
        # SmartArt Text Extraction (XML Traversal)
        try:
             # Find all text runs in the graphic
             # Namespaces needed: a:t (main text)
             text_runs = shape.element.xpath(".//a:t")
             if text_runs:
                 md_content += "\n".join([t.text for t in text_runs if t.text]) + "\n"
        except Exception:
             pass
        
        # Fallback to Preview Image if no text or as supplement?
        # Usually SmartArt has complex structure, text is good.
        # Let's try to get a preview image too if possible, similar to OLE.
        # But for now, text is the primary gap filling.
        
        return md_content

    def _convert_media(self, shape):
        """
        Extracts metadata for Media (Audio/Video).
        """
        md_content = ""
        try:
             # Try to get media type logic
             media_type = "Media"
             if hasattr(shape, "media_type"):
                 if shape.media_type == pptx.enum.shapes.PP_MEDIA_TYPE.MOVIE:
                     media_type = "Video"
                 elif shape.media_type == pptx.enum.shapes.PP_MEDIA_TYPE.SOUND:
                     media_type = "Audio"
             
             name = shape.name
             # Attempt to extract filename if accessible (often not directly exposing the file path easily in basic API)
             # But we can note its presence.
             md_content += f"\n\n[{media_type}: {name}]"
             
             # For Web Video, check for URL relationships?
             # Implementation specific:
             # If shape type is WEB_VIDEO (26)
             if getattr(shape, "shape_type", None) == 26: # MSO_SHAPE_TYPE.WEB_VIDEO
                 md_content += " (Web Video)\n"
             else:
                 md_content += "\n"
                 
        except Exception:
             pass
        return md_content

    def _get_background_content(self, slide, **kwargs):
        """
        Extracts content from the Slide Layout and Slide Master.
        Useful for finding watermarks, logos, or template-level diagrams.
        """
        bg_md = ""
        
        # We look at two levels: the Layout and the Master
        # Use a list of tuples to keep order
        sources = [
            ("Layout", slide.slide_layout), 
            ("Master", slide.slide_layout.slide_master)
        ]

        for source_name, source_obj in sources:
            if not source_obj:
                continue
                
            # Iterate through shapes on the background layer
            # sort them by position just like the main slide
            if hasattr(source_obj, "shapes"):
                sorted_shapes = sorted(
                    source_obj.shapes,
                    key=lambda x: (float("-inf") if not x.top else x.top, float("-inf") if not x.left else x.left),
                )

                layer_content = ""
                for shape in sorted_shapes:
                    # CRITICAL: Skip Placeholders.
                    # Placeholders on a master are just empty boxes defining where text *will* go.
                    # We only want static shapes (images, text boxes) the user added to the bg.
                    if shape.is_placeholder:
                        continue
                    
                    text = ""
                    if shape.has_text_frame and shape.text.strip():
                        text = shape.text.strip()
                    
                    # Check for images (Logos, background diagrams)
                    if self._is_picture(shape):
                        alt_text = shape.name
                        # We capture them as background images
                        text = f"[Background Image: {alt_text}]"

                    if text:
                        layer_content += f"{text}\n"

                if layer_content:
                    bg_md += f"\n> **{source_name} Layer:**\n> {layer_content.replace('\n', '\n> ')}\n"

        return bg_md


