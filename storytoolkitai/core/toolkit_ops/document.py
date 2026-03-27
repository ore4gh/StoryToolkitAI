import os
import tempfile

from storytoolkitai.core.logger import logger


class DocumentGenerator:
    """
    Generates DOCX documents that combine text content and images/screenshots.
    Works with transcription data, story data, or arbitrary text and image inputs.
    """

    def __init__(self, toolkit_ops_obj=None):
        self.toolkit_ops_obj = toolkit_ops_obj

        if toolkit_ops_obj is not None:
            self.stAI = toolkit_ops_obj.stAI
        else:
            self.stAI = None

    @staticmethod
    def _get_docx_module():
        """Lazily import python-docx to avoid import errors if not installed."""
        try:
            import docx
            return docx
        except ImportError:
            logger.error(
                'python-docx is not installed. '
                'Install it with: pip install python-docx'
            )
            return None

    def create_document(self, title=None):
        """
        Create a new DOCX document with an optional title.
        Returns a Document object or None if python-docx is not available.
        """

        docx = self._get_docx_module()
        if docx is None:
            return None

        doc = docx.Document()

        if title:
            doc.add_heading(title, level=0)

        return doc

    def add_text(self, doc, text, style=None):
        """
        Add a text paragraph to the document.

        :param doc: Document object
        :param text: Text content to add
        :param style: Optional paragraph style (e.g. 'Heading 1', 'Heading 2', 'Quote')
        """

        if doc is None or not text:
            return

        if style:
            doc.add_paragraph(text, style=style)
        else:
            doc.add_paragraph(text)

    def add_heading(self, doc, text, level=1):
        """
        Add a heading to the document.

        :param doc: Document object
        :param text: Heading text
        :param level: Heading level (0-4)
        """

        if doc is None or not text:
            return

        doc.add_heading(text, level=level)

    def add_image(self, doc, image_path, width_inches=None, caption=None):
        """
        Add an image to the document.

        :param doc: Document object
        :param image_path: Path to the image file
        :param width_inches: Optional image width in inches
        :param caption: Optional caption text below the image
        """

        if doc is None:
            return False

        if not image_path or not os.path.exists(image_path):
            logger.warning('Image not found: {}'.format(image_path))
            return False

        docx = self._get_docx_module()
        if docx is None:
            return False

        from docx.shared import Inches

        try:
            if width_inches:
                doc.add_picture(image_path, width=Inches(width_inches))
            else:
                doc.add_picture(image_path)

            if caption:
                p = doc.add_paragraph(caption)
                p.style = doc.styles['Caption'] if 'Caption' in doc.styles else None

            return True

        except Exception as e:
            logger.error('Failed to add image to document: {}'.format(e))
            return False

    def add_transcript_segments(self, doc, transcription, include_timecodes=True,
                                include_speaker_names=True, segment_indices=None):
        """
        Add transcript segments to the document as formatted text.

        :param doc: Document object
        :param transcription: Transcription object
        :param include_timecodes: Whether to include timecodes before each segment
        :param include_speaker_names: Whether to include speaker names
        :param segment_indices: Optional list of segment indices to include (None = all)
        """

        if doc is None or transcription is None:
            return

        if not transcription.has_segments:
            logger.warning('Transcription has no segments.')
            return

        from .timecode import sec_to_tc

        segments = transcription.segments

        # filter to specific indices if requested
        if segment_indices is not None:
            segments = [s for i, s in enumerate(segments) if i in segment_indices]

        for segment in segments:
            parts = []

            if include_timecodes:
                start_tc = sec_to_tc(
                    segment.start,
                    fps=transcription.timeline_fps or 24
                )
                end_tc = sec_to_tc(
                    segment.end,
                    fps=transcription.timeline_fps or 24
                )
                parts.append('[{} - {}]'.format(start_tc, end_tc))

            if include_speaker_names:
                speaker = segment.segment_speaker_name
                if speaker:
                    parts.append(speaker + ':')

            text = segment.text.strip() if segment.text else ''
            parts.append(text)

            doc.add_paragraph(' '.join(parts))

    def add_transcript_groups(self, doc, transcription, group_ids=None):
        """
        Add transcript groups as sections in the document.

        :param doc: Document object
        :param transcription: Transcription object
        :param group_ids: Optional list of group IDs to include (None = all)
        """

        if doc is None or transcription is None:
            return

        groups = transcription.transcript_groups

        if not groups:
            return

        for group_id, group_data in groups.items():

            if group_ids is not None and group_id not in group_ids:
                continue

            group_name = group_data.get('name', 'Group')
            group_notes = group_data.get('notes', '')

            doc.add_heading(group_name, level=2)

            if group_notes:
                doc.add_paragraph(group_notes)

            # add the segments in the group's time intervals
            time_intervals = group_data.get('time_intervals', [])
            if time_intervals and transcription.has_segments:
                from .timecode import sec_to_tc
                for interval in time_intervals:
                    start = interval.get('start', 0)
                    end = interval.get('end', 0)

                    # find segments within this interval
                    for segment in transcription.segments:
                        if segment.start >= start and segment.end <= end:
                            start_tc = sec_to_tc(
                                segment.start,
                                fps=transcription.timeline_fps or 24
                            )
                            text = segment.text.strip() if segment.text else ''
                            doc.add_paragraph('[{}] {}'.format(start_tc, text))

    def extract_frame_as_image(self, video_path, time_sec, output_path=None):
        """
        Extract a single frame from a video file at a given time and save it as an image.

        :param video_path: Path to the video file
        :param time_sec: Time in seconds to extract the frame
        :param output_path: Optional output path. If None, a temp file is created.
        :returns: Path to the saved image or None on failure
        """

        if not video_path or not os.path.exists(video_path):
            logger.warning('Video file not found: {}'.format(video_path))
            return None

        try:
            import cv2

            cap = cv2.VideoCapture(video_path)
            if not cap.isOpened():
                logger.error('Could not open video: {}'.format(video_path))
                return None

            # seek to the requested time
            cap.set(cv2.CAP_PROP_POS_MSEC, time_sec * 1000)

            ret, frame = cap.read()
            cap.release()

            if not ret:
                logger.error('Could not read frame at {}s from {}'.format(time_sec, video_path))
                return None

            if output_path is None:
                output_path = tempfile.mktemp(suffix='.png')

            cv2.imwrite(output_path, frame)
            return output_path

        except ImportError:
            logger.error('OpenCV is required for frame extraction.')
            return None
        except Exception as e:
            logger.error('Failed to extract frame: {}'.format(e))
            return None

    def add_video_frame(self, doc, video_path, time_sec, width_inches=5.0, caption=None):
        """
        Extract a frame from a video at a given time and add it to the document.

        :param doc: Document object
        :param video_path: Path to the video file
        :param time_sec: Time in seconds
        :param width_inches: Image width in the document
        :param caption: Optional caption
        :returns: True if successful
        """

        frame_path = self.extract_frame_as_image(video_path, time_sec)
        if frame_path is None:
            return False

        result = self.add_image(doc, frame_path, width_inches=width_inches, caption=caption)

        # clean up the temp file
        try:
            os.remove(frame_path)
        except OSError:
            pass

        return result

    def generate_transcript_document(self, transcription, output_path,
                                     title=None, include_timecodes=True,
                                     include_speaker_names=True,
                                     include_groups=True,
                                     video_path=None,
                                     screenshot_times=None,
                                     screenshot_width_inches=5.0,
                                     extra_sections=None):
        """
        Generate a complete DOCX document from a transcription.

        :param transcription: Transcription object
        :param output_path: Path for the output .docx file
        :param title: Document title (defaults to transcription name)
        :param include_timecodes: Include timecodes with segments
        :param include_speaker_names: Include speaker names
        :param include_groups: Include transcript groups as sections
        :param video_path: Optional video path for extracting screenshots
        :param screenshot_times: List of dicts with 'time' (seconds) and optional 'caption'
        :param screenshot_width_inches: Width of screenshots in the document
        :param extra_sections: List of dicts with 'heading', 'text', and optional 'image_path'
        :returns: output_path on success, None on failure
        """

        if transcription is None:
            logger.error('No transcription provided for document generation.')
            return None

        # use transcription name as default title
        if title is None:
            title = transcription.name or 'Transcription'

        doc = self.create_document(title=title)
        if doc is None:
            return None

        # add metadata section
        metadata_parts = []
        if transcription.language:
            metadata_parts.append('Language: {}'.format(transcription.language))
        if transcription.timeline_fps:
            metadata_parts.append('FPS: {}'.format(transcription.timeline_fps))
        if transcription.project_name:
            metadata_parts.append('Project: {}'.format(transcription.project_name))
        if transcription.timeline_name:
            metadata_parts.append('Timeline: {}'.format(transcription.timeline_name))

        if metadata_parts:
            doc.add_paragraph(' | '.join(metadata_parts))
            doc.add_paragraph('')  # spacer

        # add screenshots section if requested
        if screenshot_times and video_path:
            doc.add_heading('Screenshots', level=1)
            for shot in screenshot_times:
                time_sec = shot.get('time', 0)
                caption = shot.get('caption', None)
                self.add_video_frame(
                    doc, video_path, time_sec,
                    width_inches=screenshot_width_inches,
                    caption=caption
                )

        # add transcript groups if available and requested
        if include_groups and transcription.transcript_groups:
            doc.add_heading('Transcript Groups', level=1)
            self.add_transcript_groups(doc, transcription)

        # add full transcript
        doc.add_heading('Transcript', level=1)
        self.add_transcript_segments(
            doc, transcription,
            include_timecodes=include_timecodes,
            include_speaker_names=include_speaker_names
        )

        # add extra sections
        if extra_sections:
            for section in extra_sections:
                heading = section.get('heading', '')
                text = section.get('text', '')
                image_path = section.get('image_path', None)

                if heading:
                    doc.add_heading(heading, level=1)
                if text:
                    doc.add_paragraph(text)
                if image_path:
                    self.add_image(doc, image_path, width_inches=screenshot_width_inches)

        # save the document
        try:
            doc.save(output_path)
            logger.info('Document saved to: {}'.format(output_path))
            return output_path
        except Exception as e:
            logger.error('Failed to save document: {}'.format(e))
            return None

    def generate_document_from_items(self, items, output_path, title=None):
        """
        Generate a DOCX document from a list of content items.
        This is a flexible method that accepts an ordered list of mixed content.

        Each item is a dict with a 'type' key:
        - {'type': 'heading', 'text': '...', 'level': 1}
        - {'type': 'text', 'text': '...'}
        - {'type': 'image', 'path': '...', 'width_inches': 5.0, 'caption': '...'}
        - {'type': 'video_frame', 'video_path': '...', 'time': 0.0, 'width_inches': 5.0, 'caption': '...'}
        - {'type': 'transcript', 'transcription': obj, 'include_timecodes': True, 'include_speaker_names': True}
        - {'type': 'page_break'}

        :param items: List of content item dicts
        :param output_path: Path for the output .docx file
        :param title: Optional document title
        :returns: output_path on success, None on failure
        """

        doc = self.create_document(title=title)
        if doc is None:
            return None

        docx = self._get_docx_module()

        for item in items:
            item_type = item.get('type', '')

            if item_type == 'heading':
                self.add_heading(doc, item.get('text', ''), level=item.get('level', 1))

            elif item_type == 'text':
                self.add_text(doc, item.get('text', ''), style=item.get('style', None))

            elif item_type == 'image':
                self.add_image(
                    doc,
                    item.get('path', ''),
                    width_inches=item.get('width_inches', None),
                    caption=item.get('caption', None)
                )

            elif item_type == 'video_frame':
                self.add_video_frame(
                    doc,
                    item.get('video_path', ''),
                    item.get('time', 0),
                    width_inches=item.get('width_inches', 5.0),
                    caption=item.get('caption', None)
                )

            elif item_type == 'transcript':
                transcription = item.get('transcription', None)
                if transcription:
                    self.add_transcript_segments(
                        doc, transcription,
                        include_timecodes=item.get('include_timecodes', True),
                        include_speaker_names=item.get('include_speaker_names', True),
                        segment_indices=item.get('segment_indices', None)
                    )

            elif item_type == 'page_break':
                doc.add_page_break()

        # save the document
        try:
            doc.save(output_path)
            logger.info('Document saved to: {}'.format(output_path))
            return output_path
        except Exception as e:
            logger.error('Failed to save document: {}'.format(e))
            return None
