import tempfile
import queue
import unittest
from pathlib import Path
from unittest.mock import Mock, patch

from PIL import Image

import app


class ConversionTests(unittest.TestCase):
    def test_crop_rejects_non_png_content(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "export.png"
            Image.new("RGB", (2, 2)).save(path, format="BMP")
            with self.assertRaises(Image.UnidentifiedImageError):
                app.crop_transparent_area(path, 2, 2)

    def test_transparent_crop_maps_pixels_to_points(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "crop.png"
            image = Image.new("RGBA", (200, 100))
            image.paste((0, 0, 0, 255), (20, 10, 80, 50))
            image.save(path)
            self.assertEqual(app.crop_transparent_area(path, 100, 50), (10, 5, 30, 20))
            with Image.open(path) as cropped:
                self.assertEqual(cropped.size, (60, 40))

    def test_empty_image_is_not_a_conversion(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "empty.png"
            Image.new("RGBA", (100, 100)).save(path)
            self.assertIsNone(app.crop_transparent_area(path, 100, 100))

    def make_shapes(self):
        original = Mock(Name="original", Left=20, Top=30, Width=100, Height=40,
                        Rotation=0, ZOrderPosition=1)
        duplicate = Mock(Name="copy")
        anchor = Mock(Name="anchor")
        group = Mock(Left=0, Top=0, Width=720, Height=540)
        picture = Mock(ZOrderPosition=1)
        original.Duplicate.return_value.Item.return_value = duplicate
        slide = Mock()
        slide.Shapes.AddShape.return_value = anchor
        slide.Shapes.Range.return_value.Group.return_value = group
        slide.Shapes.AddPicture.return_value = picture
        return original, slide, duplicate, anchor, group, picture

    @patch("conversion.crop_transparent_area", return_value=(20, 30, 100, 40))
    def test_export_canvas_includes_text_overhang_and_margin(self, crop):
        original, slide, *_ = self.make_shapes()
        original.Shadow.Visible = original.ThreeD.Visible = False
        original.Glow.Radius = original.Reflection.Type = original.SoftEdge.Radius = 0
        original.TextFrame.TextRange = Mock(BoundLeft=15, BoundTop=28,
                                            BoundWidth=120, BoundHeight=48)
        app.shape_to_cropped_picture(slide, original, 720, 540, "unused.png")
        slide.Shapes.AddShape.assert_called_once_with(1, -21, -8, 192, 120)

    @patch("conversion.crop_transparent_area", return_value=(20, 30, 100, 40))
    def test_export_failure_preserves_original(self, crop):
        original, slide, duplicate, anchor, group, picture = self.make_shapes()
        group.Export.side_effect = RuntimeError("export failed")
        with self.assertRaisesRegex(RuntimeError, "export failed"):
            app.shape_to_cropped_picture(slide, original, 720, 540, "unused.png")
        original.Delete.assert_not_called()
        group.Delete.assert_called_once()
        slide.Shapes.AddPicture.assert_not_called()

    @patch("conversion.crop_transparent_area", return_value=(20, 30, 100, 40))
    def test_original_delete_failure_removes_replacement(self, crop):
        original, slide, duplicate, anchor, group, picture = self.make_shapes()
        original.Delete.side_effect = RuntimeError("delete failed")
        with self.assertRaisesRegex(RuntimeError, "delete failed"):
            app.shape_to_cropped_picture(slide, original, 720, 540, "unused.png")
        picture.Delete.assert_called_once()
        self.assertEqual(group.Delete.call_count, 1)

    @patch("conversion.crop_transparent_area", return_value=(20, 30, 100, 40))
    def test_cleanup_failure_stops_document_save(self, crop):
        original, slide, duplicate, anchor, group, picture = self.make_shapes()
        group.Export.side_effect = RuntimeError("export failed")
        group.Delete.side_effect = RuntimeError("cleanup failed")
        with self.assertRaises(app.ConversionRecoveryError):
            app.shape_to_cropped_picture(slide, original, 720, 540, "unused.png")
        original.Delete.assert_not_called()

    def test_text_inspection_error_is_not_hidden(self):
        shape = Mock()
        type(shape).HasTextFrame = property(lambda self: (_ for _ in ()).throw(RuntimeError("COM")))
        with self.assertRaises(RuntimeError):
            app.has_visible_text(shape)

    @patch("conversion.crop_transparent_area", return_value=(20, 30, 100, 40))
    def test_stuck_stacking_order_rolls_back_instead_of_looping(self, crop):
        original, slide, duplicate, anchor, group, picture = self.make_shapes()
        picture.ZOrderPosition = 3
        with self.assertRaisesRegex(RuntimeError, "stacking order"):
            app.shape_to_cropped_picture(slide, original, 720, 540, "unused.png")
        picture.ZOrder.assert_called_once()
        picture.Delete.assert_called_once()
        original.Delete.assert_not_called()

    @patch("app.messagebox.showwarning")
    def test_close_during_conversion_keeps_window_open(self, warning):
        ui = app.App.__new__(app.App)
        ui.root = Mock()
        ui.lang_code = "ko"
        ui.is_converting = True
        ui.on_close()
        ui.root.destroy.assert_not_called()
        warning.assert_called_once()

    @patch("app.messagebox.showinfo")
    @patch("app.messagebox.showwarning")
    def test_partial_conversion_offers_optional_issue_details(self, warning, info):
        ui = app.App.__new__(app.App)
        ui.lang_code = "ko"
        ui.is_converting = False
        ui.progress_bar = {"maximum": 5}
        ui.lbl_percent = Mock()
        ui.ui_event_queue = queue.Queue()
        result = app.ConversionResult("out.pptx", 4, [{"slide": 2}], state="partial")
        ui.ui_event_queue.put({"type": "done", "result": result})
        ui.set_status = Mock()
        ui.set_busy = Mock()
        ui.lbl_warning_body = Mock()
        ui.btn_convert = Mock()
        ui.btn_output = Mock()
        ui.btn_report = Mock()
        ui.process_ui_events()
        self.assertEqual(ui.status_key, "status_partial")
        ui.btn_report.pack.assert_called_once_with(side="left", padx=8, pady=(10, 0))
        ui.save_report = Mock()
        ui.open_path = Mock()
        ui.btn_report.config.call_args.kwargs["command"]()
        ui.save_report.assert_called_once_with(ui.result)
        self.assertIn("오류 1건", ui.set_status.call_args.args[0])
        self.assertNotIn("out.pptx", ui.set_status.call_args.args[0])
        ui.show_result(app.ConversionResult("out.pptx"))
        self.assertEqual(ui.btn_report.method_calls[-1][0], "pack_forget")
        warning.assert_not_called()
        info.assert_not_called()

    @patch("app.messagebox.showwarning")
    def test_worker_displays_recovery_path(self, warning):
        ui = app.App.__new__(app.App)
        ui.lang_code = "ko"
        ui.is_converting = False
        ui.progress_bar = {"maximum": 5}
        ui.lbl_percent = Mock()
        ui.ui_event_queue = queue.Queue()
        ui.set_status = Mock()
        ui.set_busy = Mock()
        ui.lbl_warning_body = Mock()
        ui.btn_convert = Mock()
        ui.btn_output = Mock()
        ui.btn_report = Mock()
        ui.cancel_event = None
        result = app.ConversionResult("folder/pending.pptx", state="recovery_required")
        with patch("app.text_to_image_ppt", return_value=result):
            ui.run_conversion_worker("source.pptx", {})
        ui.process_ui_events()
        self.assertIs(ui.result, result)
        self.assertEqual(ui.status_key, "status_recovery_required")
        self.assertNotIn(result.output_path, ui.set_status.call_args.args[0])
        ui.open_path = Mock()
        ui.btn_output.config.call_args.kwargs["command"]()
        ui.open_path.assert_called_once_with("folder")

    @patch("app.filedialog.askopenfilename", return_value="C:/slides/talk.pptx")
    @patch("app.messagebox.askokcancel")
    def test_file_selection_waits_for_explicit_conversion(self, confirm, dialog):
        ui = app.App.__new__(app.App)
        ui.lang_code = "ko"
        ui.is_converting = False
        ui.clear_result = Mock()
        ui.update_selected_file_label = Mock()
        ui.update_progress = Mock()
        ui.select_file()
        self.assertEqual(ui.selected_file, "C:/slides/talk.pptx")
        confirm.assert_not_called()

    @patch("app.messagebox.askokcancel", return_value=False)
    def test_cancel_conversion_does_not_start_worker(self, confirm):
        ui = app.App.__new__(app.App)
        ui.lang_code = "ko"
        ui.is_converting = False
        ui.selected_file = "C:/slides/talk.pptx"
        ui.set_status = Mock()
        with patch("app.threading.Thread") as worker:
            ui.start_conversion()
        worker.assert_not_called()


if __name__ == "__main__":
    unittest.main()
