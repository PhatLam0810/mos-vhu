"""Windows-only bridge. Opens real Office and docks it ABOVE the task bar.
Nothing here simulates Word, edits student answers, or runs macros.
"""
import os
from pathlib import Path

PROGIDS = {'Word': 'Word.Application', 'Excel': 'Excel.Application', 'PowerPoint': 'PowerPoint.Application'}


class OfficeBridge:
    def __init__(self):
        self.app = None
        self.doc = None
        self.subject = None
        self.owned = False
        self.filepath = None

    def open(self, subject, filepath, upper_height_px=None, screen_width_px=None):
        if os.name != 'nt':
            raise RuntimeError('Chạy phần mềm này trên Windows có cài Microsoft Office desktop.')
        import win32com.client
        path = str(Path(filepath).resolve())
        self.close_doc()
        if self.app is not None and self.subject != subject:
            self.close()
        if self.app is None:
            # DispatchEx starts a dedicated Office instance; do not attach to unrelated user documents.
            self.app = win32com.client.DispatchEx(PROGIDS[subject])
            self.subject = subject
            self.owned = True
            try:
                self.app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
            except Exception:
                pass
        self.app.Visible = True
        if subject == 'Word':
            self.doc = self.app.Documents.Open(path, ReadOnly=False, AddToRecentFiles=False)
        elif subject == 'Excel':
            self.doc = self.app.Workbooks.Open(path, ReadOnly=False, UpdateLinks=0)
        elif subject == 'PowerPoint':
            self.doc = self.app.Presentations.Open(path, ReadOnly=False, Untitled=False, WithWindow=True)
        self.filepath = path
        self.position(upper_height_px, screen_width_px)
        return self.doc

    def position(self, upper_height_px, screen_width_px):
        if self.app is None or not upper_height_px or not screen_width_px:
            return
        try:
            import win32gui
            import win32con
            hwnd = self.app.Hwnd
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
            win32gui.MoveWindow(hwnd, 0, 0, int(screen_width_px), int(upper_height_px), True)
            return
        except Exception:
            pass
        # Office geometry uses points, unlike Tk pixels. This fallback is approximate.
        try:
            self.app.WindowState = 0
            self.app.Left = 0
            self.app.Top = 0
            self.app.Width = round(screen_width_px * .75)
            self.app.Height = round(upper_height_px * .75)
        except Exception:
            pass

    def save(self):
        if self.doc is None:
            raise RuntimeError('Chưa mở tệp bài làm trong Office.')
        self.doc.Save()

    def configure_view(self, state):
        """Configure only initial UI state for a fresh project or resume saved view state."""
        if self.subject == 'Word' and self.doc is not None and 'horizontal_scrollbar' in state:
            self.doc.ActiveWindow.DisplayHorizontalScrollBar = bool(state['horizontal_scrollbar'])

    def get_view(self):
        if self.subject == 'Word' and self.doc is not None:
            try:
                return {'horizontal_scrollbar': bool(self.doc.ActiveWindow.DisplayHorizontalScrollBar)}
            except Exception:
                pass
        return {}

    def grade_live(self, rule):
        """Grade application state which cannot be determined from a saved DOCX."""
        if self.doc is None:
            return None, 'Microsoft Word chưa mở'
        t = rule['type']
        try:
            if t == 'word_show_all' and self.subject == 'Word':
                return bool(self.doc.ActiveWindow.View.ShowAll), 'Trạng thái ShowAll của Word (formatting marks)'
            if t == 'ppt_print_four_handout' and self.subject == 'PowerPoint':
                po = self.doc.PrintOptions
                observed = {'output': int(po.OutputType), 'copies': int(po.NumberOfCopies),
                            'collate': bool(po.Collate)}
                return (observed['output'] == 8 and observed['copies'] == 6 and not observed['collate']), observed
            if t == 'word_hscroll':
                return bool(self.doc.ActiveWindow.DisplayHorizontalScrollBar), 'Kiểm tra thanh cuộn ngang của cửa sổ Word'
            return None, 'Chưa hỗ trợ chấm thuộc tính trực tiếp này'
        except Exception as exc:
            return None, 'Không đọc được tùy chọn Word: '+str(exc)

    def close_doc(self):
        if self.doc is not None:
            try:
                # PowerPoint's Presentation.Close() takes NO SaveChanges parameter.
                # Word Document.Close(0) and Excel Workbook.Close(0) discard unsaved changes.
                if self.subject == 'PowerPoint':
                    self.doc.Close()
                else:
                    self.doc.Close(0)
            except Exception:
                # Closing must be reported as an error, otherwise the student copy
                # could remain locked and restoration could overwrite an open file.
                raise
            finally:
                self.doc = None
                self.filepath = None

    def close(self):
        self.close_doc()
        if self.app is not None and self.owned:
            try:
                self.app.Quit()
            except Exception:
                pass
        self.app = None
        self.subject = None
        self.owned = False
