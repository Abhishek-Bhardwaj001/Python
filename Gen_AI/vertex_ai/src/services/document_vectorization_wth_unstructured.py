
import os
import io
import base64
import zipfile
from pathlib import Path
from typing import Union, Optional

from unstructured.partition.auto import partition


class TextExtractor:

    def __init__(self):
        pass

    # =====================================================
    # Main Function
    # =====================================================

    def convert_to_markdown(
        self,
        data: Union[str, bytes, bytearray],
        page_metadata: bool = False,
        verbose: bool = False,
        strategy: str = "auto",
        languages: Optional[list] = None,
        extract_images: bool = False
    ):
        """
        Extracts content from multiple document formats
        and converts it into Markdown or structured output.

        Args:
            data:
                File path or binary document content.

            page_metadata:
                If True, returns a list of dictionaries
                containing content and metadata.

            verbose:
                Enables extraction logs.

            strategy:
                auto, fast, hi_res, or ocr_only.
                Mainly relevant to PDFs and images.

            languages:
                OCR languages, e.g. ["eng"].

            extract_images:
                Extract image blocks as base64 payloads
                where supported.

        Returns:
            str: Markdown content.
            list: Structured content with metadata.
        """

        if verbose:
            print("------ Starting Document Extraction ------")

        file_path = None
        file_name = None
        file_stream = None

        try:

            # Step 1: Resolve input
            if isinstance(data, str):

                file_path = data
                file_name = os.path.basename(data)

                if not os.path.exists(data):
                    raise FileNotFoundError(data)

                if verbose:
                    print(f"Input file: {file_name}")

            elif isinstance(data, (bytes, bytearray)):

                file_name = self._detect_file_type(data)

                file_stream = io.BytesIO(data)

                if verbose:
                    print(f"Binary input detected: {file_name}")

            else:
                raise TypeError(
                    "Input must be a file path, bytes or bytearray."
                )

            # Step 2: Configure extraction
            partition_kwargs = {
                "strategy": strategy,
            }

            if languages:
                partition_kwargs["languages"] = languages

            # Image payload extraction requires hi_res
            # for PDF/image processing.
            if extract_images:
                partition_kwargs.update({
                    "strategy": "hi_res",
                    "extract_image_block_types": ["Image", "Table"],
                    "extract_image_block_to_payload": True
                })

            # Step 3: Partition document
            if file_path:

                elements = partition(
                    filename=file_path,
                    **partition_kwargs
                )

            else:

                elements = partition(
                    file=file_stream,
                    metadata_filename=file_name,
                    **partition_kwargs
                )

            if verbose:
                print(f"Total elements extracted: {len(elements)}")

            # Step 4: Normalize extracted elements
            extracted_content = []

            for index, element in enumerate(elements):

                metadata = element.metadata.to_dict()

                element_type = element.category

                content = element.text or ""

                # Extract image payload if available
                image_base64 = metadata.get("image_base64")

                if image_base64:
                    content = image_base64
                    element_type = "Image"

                # Preserve table HTML when available
                table_html = metadata.get("text_as_html")

                if element_type == "Table" and table_html:
                    content = table_html

                # Build metadata
                element_metadata = {
                    "source": metadata.get("filename", file_name),
                    "Data_type": element_type,
                    "page_Number": metadata.get("page_number"),
                    "element_id": metadata.get("element_id"),
                    "block_index": index,
                    "coordinates": metadata.get("coordinates"),
                    "parent_id": metadata.get("parent_id")
                }

                # Remove unavailable metadata
                element_metadata = {
                    key: value
                    for key, value in element_metadata.items()
                    if value is not None
                }

                # Add image information
                # if image_base64:
                #     element_metadata["image_mime_type"] = metadata.get(
                #         "image_mime_type"
                #     )

                if page_metadata:

                    extracted_content.append({
                        "content": content,
                        "metadata": {"file_name":element_metadata.get("source"),
                        "data_type":element_metadata.get("Data_type"),
                        "page_number":element_metadata.get("page_Number",None)}
                    })
                    if image_base64:
                        extracted_content["image_mime_type"] = metadata.get(
                            "image_mime_type"
                        )
                else:

                    if element_type == "PageBreak":
                        extracted_content.append("\n---\n")

                    elif content:
                        extracted_content.append(content)

            # Step 5: Return output
            if page_metadata:

                if not extracted_content:
                    raise ValueError("No content found in document.")

                return extracted_content

            markdown_content = "\n\n".join(extracted_content)

            if not markdown_content.strip():
                raise ValueError("No content found in document.")

            if verbose:
                print("------ Extraction Completed ------")

            return markdown_content

        except Exception as e:

            if verbose:
                print(f"[ERROR] Extraction failed: {e}")

            raise

        finally:

            if file_stream:
                file_stream.close()

    # =====================================================
    # Private Methods
    # =====================================================

    def _detect_file_type(self, data):

        """
        Detects basic document type from binary signatures.
        """

        if data.startswith(b"%PDF-"):
            return "document.pdf"

        elif data.startswith(b"PK\x03\x04"):

            with zipfile.ZipFile(io.BytesIO(data)) as archive:

                files = archive.namelist()

                if any(x.startswith("word/") for x in files):
                    return "document.docx"

                elif any(x.startswith("ppt/") for x in files):
                    return "document.pptx"

                elif any(x.startswith("xl/") for x in files):
                    return "document.xlsx"

            raise ValueError("Unsupported ZIP-based document.")

        elif data.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):

            return "document.doc"

        else:

            try:
                data.decode("utf-8")
                return "document.txt"

            except UnicodeDecodeError:
                raise ValueError(
                    "Unable to identify binary document format. "
                    "Pass a file path for better format detection."
                )
