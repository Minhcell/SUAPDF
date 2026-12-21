# -*- coding: utf-8 -*-
"""
SỬA PDF OFFLINE – mở PDF, sửa / đánh thêm chữ như Word, chọn font + cỡ chữ,
lưu ra PDF / Word / ảnh / TXT mà không làm xô lệch bảng, khung, chữ ký.
"""
import os
import sys
import traceback

from PyQt5.QtCore import Qt, QRectF, QPointF, QTimer, QThread, pyqtSignal, QSize
from PyQt5.QtGui import (QImage, QPixmap, QPen, QColor, QBrush, QFont, QFontMetricsF,
                         QKeySequence, QIcon, QPainter)
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QGraphicsView, QGraphicsScene, QGraphicsPixmapItem,
    QGraphicsRectItem, QPlainTextEdit, QGraphicsProxyWidget, QFileDialog, QMessageBox,
    QToolBar, QAction, QActionGroup, QComboBox, QLabel, QSpinBox, QToolButton,
    QColorDialog, QListWidget, QListWidgetItem, QDockWidget, QDialog, QVBoxLayout,
    QHBoxLayout, QRadioButton, QButtonGroup, QDialogButtonBox, QCheckBox, QProgressDialog,
    QInputDialog, QMenu, QFrame, QWidget, QCompleter, QStyle, QScrollArea, QGridLayout, QGraphicsItem, QGraphicsLineItem, QShortcut)

# bản exe không có cửa sổ console: tránh lỗi khi thư viện ghi log ra stdout
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

import core
from core import fitz

APP_TITLE = "Sửa PDF Offline"
MAIN_TITLE = "Sửa PDF offline (CopyRight@Minh-Đ1-06)"  # dòng hiện ở góc trên bên trái cửa sổ
VERSION = "1.0"


def pix_to_qimage(pm):
    img = QImage(pm.samples, pm.width, pm.height, pm.stride, QImage.Format_RGB888)
    return img.copy()


# =============================================================================
#  Ô SOẠN CHỮ NỔI TRÊN TRANG
# =============================================================================
SUPER = 4.0  # widget vẽ to gấp 4 rồi thu nhỏ -> cỡ chữ chính xác đến 0.25pt


class InlineEditor(QPlainTextEdit):
    commit = pyqtSignal()
    cancel = pyqtSignal()

    def __init__(self):
        super().__init__()
        self.setFrameShape(QFrame.NoFrame)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setLineWrapMode(QPlainTextEdit.NoWrap)
        self.document().setDocumentMargin(0)
        self.setStyleSheet("QPlainTextEdit{background:rgba(255,255,230,245);"
                           "border:%dpx dashed #1e6fd9;}" % int(SUPER))
        self.textChanged.connect(self.fit)
        self.min_w = 40
        self.fixed_w = None   # bề rộng cố định (px) -> tự xuống dòng như Word

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Escape:
            self.cancel.emit()
            return
        if e.key() in (Qt.Key_Return, Qt.Key_Enter) and e.modifiers() & Qt.ControlModifier:
            self.commit.emit()
            return
        super().keyPressEvent(e)

    def set_style(self, family, size_pt, bold, italic, color):
        f = QFont(family)
        f.setPixelSize(max(1, int(round(size_pt * SUPER))))
        f.setBold(bold)
        f.setItalic(italic)
        self.setFont(f)
        c = QColor.fromRgbF(*color)
        pal = self.palette()
        pal.setColor(pal.Text, c)
        self.setPalette(pal)
        self.fit()

    def set_wrap_width(self, w_px):
        """Bật tự xuống dòng trong bề rộng w_px (đúng bề rộng đoạn / ô bảng trên trang)."""
        self.fixed_w = w_px
        self.setLineWrapMode(QPlainTextEdit.WidgetWidth)
        self.fit()

    def _wrapped_count(self, fm, avail):
        n = 0
        for hard in self.toPlainText().split("\n"):
            line, cnt = "", 1
            for w in hard.split(" "):
                trial = (line + " " + w) if line else w
                if fm.horizontalAdvance(trial) <= avail or not line:
                    line = trial
                else:
                    cnt += 1
                    line = w
            n += cnt
        return max(1, n)

    def fit(self):
        fm = QFontMetricsF(self.font())
        if self.fixed_w:
            w = self.fixed_w + 2 * SUPER + fm.averageCharWidth()
            n = self._wrapped_count(fm, self.fixed_w)
            h = fm.lineSpacing() * n + 4 * SUPER
            self.resize(int(w), int(h))
            return
        lines = self.toPlainText().split("\n") or [""]
        w = max([fm.horizontalAdvance(t) for t in lines] + [self.min_w]) + fm.averageCharWidth() * 2 + 4 * SUPER
        h = fm.lineSpacing() * max(1, len(lines)) + 4 * SUPER
        self.resize(int(w), int(h))


# =============================================================================
#  KHUNG XEM TRANG
# =============================================================================
MODE_EDIT, MODE_ADD, MODE_ERASE = range(3)


class PageView(QGraphicsView):
    def __init__(self, win):
        super().__init__()
        self.win = win
        self.setScene(QGraphicsScene(self))
        self.setRenderHints(QPainter.Antialiasing | QPainter.SmoothPixmapTransform | QPainter.TextAntialiasing)
        self.setBackgroundBrush(QColor("#5f6b7a"))
        self.setMouseTracking(True)
        self.setAlignment(Qt.AlignHCenter | Qt.AlignTop)
        self.page_item = None
        self.hover = None
        self.band = None
        self.band_start = None
        self.proxy = None
        self.editor = None
        self.edit_ctx = None  # ('line', Line) | ('add', x, top)
        self.opened_style = None
        self.cover = None
        self.limit_line = None
        # hiển thị LIÊN TỤC mọi trang (cuộn đọc cả văn bản)
        self.conts = []        # khung (container) của từng trang; toạ độ con = toạ độ trang
        self.pix = {}          # số trang -> (QGraphicsPixmapItem, độ nét đã vẽ)
        self.layout_key = None
        self.band_page = None
        self._vis_timer = QTimer(self, singleShot=True, interval=40, timeout=self.render_visible)
        self.verticalScrollBar().valueChanged.connect(self._scrolled)

    # ---- hiển thị liên tục nhiều trang
    GAP = 14

    def build_layout(self, pdf):
        """Xếp mọi trang thành 1 cột dọc để cuộn đọc liên tục."""
        self.close_editor(commit=False)
        sc = self.scene()
        sc.clear()
        self.hover = self.band = None
        self.conts, self.pix = [], {}
        y, wmax = 0.0, 0.0
        for i in range(pdf.page_count()):
            r = pdf.doc[i].rect
            c = QGraphicsRectItem(0, 0, r.width, r.height)
            c.setPen(QPen(Qt.NoPen))
            c.setBrush(QBrush(QColor("white")))
            c.setPos(0, y)
            sh = QGraphicsRectItem(2, 2, r.width, r.height, c)       # bóng mờ
            sh.setPen(QPen(Qt.NoPen))
            sh.setBrush(QBrush(QColor(0, 0, 0, 70)))
            sh.setFlag(QGraphicsItem.ItemStacksBehindParent, True)
            sc.addItem(c)
            self.conts.append(c)
            y += r.height + self.GAP
            wmax = max(wmax, r.width)
        sc.setSceneRect(QRectF(-20, -20, wmax + 40, max(y, 1) + 40))
        self.page_item = self.conts[0] if self.conts else None
        self.layout_key = (id(pdf), tuple((round(pdf.doc[i].rect.width, 1), round(pdf.doc[i].rect.height, 1))
                                          for i in range(pdf.page_count())))

    def ensure_layout(self, pdf):
        key = (id(pdf), tuple((round(pdf.doc[i].rect.width, 1), round(pdf.doc[i].rect.height, 1))
                              for i in range(pdf.page_count())))
        if key != self.layout_key:
            self.build_layout(pdf)
            return True
        return False

    def page_offset(self, i):
        return self.conts[i].pos() if 0 <= i < len(self.conts) else QPointF(0, 0)

    def page_at(self, sp):
        """Điểm trong cảnh -> (số trang, điểm theo toạ độ trang) hoặc (None, None)."""
        for i, c in enumerate(self.conts):
            r = c.rect()
            o = c.pos()
            if o.y() - self.GAP / 2 <= sp.y() <= o.y() + r.height() + self.GAP / 2:
                return i, QPointF(sp.x() - o.x(), sp.y() - o.y())
        return None, None

    def cont(self, i=None):
        i = self.win.cur if i is None else i
        return self.conts[i] if 0 <= i < len(self.conts) else None

    def invalidate(self, pages=None):
        for i in (list(self.pix) if pages is None else pages):
            it = self.pix.pop(i, None)
            if it is not None:
                try:
                    self.scene().removeItem(it[0])
                except Exception:
                    pass
        self._vis_timer.start()

    def visible_pages(self, margin=0.6):
        vr = self.mapToScene(self.viewport().rect()).boundingRect()
        h = vr.height()
        vr = vr.adjusted(0, -h * margin, 0, h * margin)
        out = []
        for i, c in enumerate(self.conts):
            o, r = c.pos(), c.rect()
            if o.y() + r.height() >= vr.top() and o.y() <= vr.bottom():
                out.append(i)
        return out

    def render_visible(self):
        w = self.win
        if not w.pdf or not self.conts:
            return
        dpr = w.devicePixelRatioF() if hasattr(w, "devicePixelRatioF") else 1.0
        scale_px = max(0.5, min(w.zoom * dpr, 6))
        vis = self.visible_pages()
        for i in vis:
            have = self.pix.get(i)
            if have is not None and abs(have[1] - scale_px) < 1e-3:
                continue
            pm = w.pdf.render(i, scale_px)
            item = QGraphicsPixmapItem(QPixmap.fromImage(pix_to_qimage(pm)), self.conts[i])
            item.setTransformationMode(Qt.SmoothTransformation)
            item.setScale(1.0 / scale_px)
            item.setZValue(0)
            if have is not None:
                try:
                    self.scene().removeItem(have[0])
                except Exception:
                    pass
            self.pix[i] = (item, scale_px)
        # giải phóng ảnh các trang ở xa (đỡ tốn bộ nhớ với file nhiều trang)
        keep = set(range(min(vis or [0]) - 3, max(vis or [0]) + 4))
        for i in [k for k in self.pix if k not in keep]:
            it = self.pix.pop(i)
            try:
                self.scene().removeItem(it[0])
            except Exception:
                pass

    def _scrolled(self, *_):
        self._vis_timer.start()
        w = self.win
        if not w.pdf or not self.conts or self.editor is not None or self.band is not None:
            return
        # trang đang đọc = trang chiếm giữa màn hình
        c = self.mapToScene(self.viewport().rect().center())
        i, _p = self.page_at(c)
        if i is None:
            i = len(self.conts) - 1 if c.y() > 0 else 0
        if i != w.cur:
            w.set_cur_silent(i)

    def scroll_to_page(self, i):
        if not (0 <= i < len(self.conts)):
            return
        o = self.conts[i].pos()
        sb = self.verticalScrollBar()
        sb.blockSignals(True)
        sb.setValue(sb.value() + self.mapFromScene(QPointF(0, o.y())).y() - 8)
        sb.blockSignals(False)
        self._vis_timer.start()

    # ---- hiển thị
    def show_page(self, pixmap, page_rect, scale_px):
        self.close_editor(commit=False)
        sc = self.scene()
        sc.clear()
        self.hover = self.band = None
        border = sc.addRect(QRectF(2, 2, page_rect.width, page_rect.height), QPen(Qt.NoPen), QBrush(QColor(0, 0, 0, 70)))
        border.setZValue(-1)
        self.page_item = QGraphicsPixmapItem(pixmap)
        self.page_item.setTransformationMode(Qt.SmoothTransformation)
        self.page_item.setScale(1.0 / scale_px)
        sc.addItem(self.page_item)
        sc.setSceneRect(QRectF(-20, -20, page_rect.width + 40, page_rect.height + 40))

    def set_zoom(self, z):
        self.resetTransform()
        self.scale(z, z)

    # ---- chuột
    def wheelEvent(self, e):
        if e.modifiers() & Qt.ControlModifier:
            self.win.zoom_step(1 if e.angleDelta().y() > 0 else -1)
            return
        super().wheelEvent(e)      # cuộn liên tục qua mọi trang

    def _line_at(self, x, y):
        pdf, pno = self.win.pdf, self.win.cur
        if pno in pdf._lines:
            return pdf.line_at(pno, x, y)
        # lần đầu đọc chữ của trang (trang scan / lớp chữ hỏng phải nhận dạng lại, mất vài giây)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        self.win.status("Đang đọc chữ của trang...")
        QApplication.processEvents()
        try:
            return pdf.line_at(pno, x, y)
        finally:
            QApplication.restoreOverrideCursor()
            self.win.status("")

    def mouseMoveEvent(self, e):
        sp = self.mapToScene(e.pos())
        if self.band_start is not None and self.band is not None:
            p = sp - self.page_offset(self.band_page)
            self.band.setRect(QRectF(self.band_start, p).normalized())
            return
        pi, p = self.page_at(sp)
        if pi is not None and self.editor is None and pi != self.win.cur and self.win.pdf:
            self.win.set_cur_silent(pi)
        if p is None:
            p = sp
        if self.win.mode == MODE_EDIT and self.win.pdf and self.editor is None and pi is not None:
            ln = self._line_at(p.x(), p.y())
            if ln:
                r = QRectF(ln.bbox.x0 - 1, ln.bbox.y0 - 1, ln.bbox.width + 2, ln.bbox.height + 2)
                if self.hover is None or self.hover.parentItem() is not self.cont():
                    if self.hover is not None:
                        try:
                            self.scene().removeItem(self.hover)
                        except Exception:
                            pass
                    self.hover = QGraphicsRectItem(r, self.cont())
                    self.hover.setPen(QPen(QColor("#1e6fd9"), 0))
                    self.hover.setBrush(QBrush(QColor(30, 111, 217, 35)))
                    self.hover.setZValue(5)
                else:
                    self.hover.setRect(r)
                    self.hover.show()
                self.viewport().setCursor(Qt.IBeamCursor)
            else:
                if self.hover:
                    self.hover.hide()
                self.viewport().setCursor(Qt.ArrowCursor)
        elif self.win.mode == MODE_ADD:
            self.viewport().setCursor(Qt.IBeamCursor)
        elif self.win.mode == MODE_ERASE:
            self.viewport().setCursor(Qt.CrossCursor)
        super().mouseMoveEvent(e)

    def mousePressEvent(self, e):
        if self.editor is not None:
            item = self.itemAt(e.pos())
            if item is self.proxy:
                super().mousePressEvent(e)
                return
            self.close_editor(commit=True)
            return
        if not self.win.pdf or e.button() != Qt.LeftButton:
            return super().mousePressEvent(e)
        pi, p = self.page_at(self.mapToScene(e.pos()))
        if pi is None:
            return
        if pi != self.win.cur:
            self.win.set_cur_silent(pi)
        pr = self.win.page_rect()
        if not (0 <= p.x() <= pr.width and 0 <= p.y() <= pr.height):
            return
        if self.win.mode == MODE_EDIT:
            ln = self._line_at(p.x(), p.y())
            if ln:
                if not ln.horizontal:
                    self.win.status("Dòng chữ này bị xoay dọc – chưa hỗ trợ sửa trực tiếp. Hãy dùng Tẩy + Thêm chữ.")
                    return
                self.open_editor_line(ln)
            else:
                self.win.status("Không có chữ ở đây. Bấm nút 'Thêm chữ' (F3) để gõ chữ mới vào chỗ trống.")
        elif self.win.mode == MODE_ADD:
            self.open_editor_add(p.x(), p.y() - self.win.cur_size() * 0.5)
        elif self.win.mode == MODE_ERASE:
            self.band_start = p
            self.band_page = pi
            self.band = QGraphicsRectItem(QRectF(p, p), self.cont(pi))
            self.band.setPen(QPen(QColor("#d93025"), 0, Qt.DashLine))
            self.band.setBrush(QBrush(QColor(217, 48, 37, 40)))
            self.band.setZValue(6)

    def mouseReleaseEvent(self, e):
        if self.band_start is not None and self.band is not None:
            r = self.band.rect()
            self.scene().removeItem(self.band)
            self.band = None
            self.band_start = None
            if r.width() > 2 and r.height() > 2:
                self.win.erase_area(r, self.mapToGlobal(e.pos()))
            return
        super().mouseReleaseEvent(e)

    # ---- ô soạn
    def _make_editor(self, x, top, text, family, size, bold, italic, color, min_w, wrap_w=None):
        ed = InlineEditor()
        ed.min_w = min_w * SUPER
        if wrap_w:
            ed.set_wrap_width(wrap_w * SUPER)
        ed.set_style(family, size, bold, italic, color)
        ed.setPlainText(text)
        ed.commit.connect(lambda: self.close_editor(True))
        ed.cancel.connect(lambda: self.close_editor(False))
        self.proxy = self.scene().addWidget(ed)
        if self.cont() is not None:
            self.proxy.setParentItem(self.cont())     # toạ độ theo trang đang sửa
        self.proxy.setScale(1.0 / SUPER)
        self.proxy.setZValue(10)
        pad = 2 * SUPER / SUPER
        self.proxy.setPos(x - pad, top - pad)
        self.editor = ed
        ed.fit()
        ed.setFocus()
        cur = ed.textCursor()
        cur.movePosition(cur.End)
        ed.setTextCursor(cur)
        if self.hover:
            self.hover.hide()
        self.win.editing_changed(True)

    def open_editor_line(self, ln):
        w = self.win
        # font mặc định Times New Roman, giữ cỡ chữ / đậm / nghiêng / màu của chữ gốc
        w.load_style_from_line(ln)
        self.opened_style = w.cur_style()
        fam = w.cur_family()
        # sửa NGUYÊN ĐOẠN (hoặc nguyên ô bảng): tự xuống dòng trong đúng bề rộng như Word
        try:
            # dòng chữ tự nhận dạng lại trên bản scan: sửa từng dòng (khung dòng của máy scan không chuẩn)
            para = None if (getattr(ln, "ocr", False) and ln.invisible) else w.pdf.para_for_line(w.cur, ln)
        except Exception:
            para = None
        if para is None:
            self.edit_ctx = ("line", ln)
            top = ln.origin.y - ln.ascender * ln.size
            self._make_editor(ln.origin.x, top, ln.text, fam, w.cur_size(), w.cur_bold(), w.cur_italic(),
                              w.cur_color, ln.bbox.width)
            r = QRectF(ln.bbox.x0, ln.bbox.y0, ln.bbox.width, ln.bbox.height)
        else:
            # chữ đã sửa mã sai của font (vd 'Trdng' -> 'Trảng')
            texts = w.pdf.fixed_texts(w.cur, para["lines"], w.fm)
            text = " ".join(t.strip() for t in texts if t.strip())
            self.edit_ctx = ("para", para, text)
            top = para["baseline"] - ln.ascender * ln.size
            self._make_editor(para["x0"], top, text, fam, w.cur_size(), w.cur_bold(), w.cur_italic(),
                              w.cur_color, ln.bbox.width, wrap_w=para["x1"] - para["x0"])
            r = QRectF()
            for l in para["lines"]:
                r = r.united(QRectF(l.bbox.x0, l.bbox.y0, l.bbox.width, l.bbox.height))
            # vạch giới hạn dưới: chữ vượt quá sẽ tự thu nhỏ để không đè dòng / đường kẻ bên dưới
            lim = para["limit"]
            self.limit_line = QGraphicsLineItem(para["x0"], lim, para["x1"], lim, self.cont())
            self.limit_line.setPen(QPen(QColor(217, 48, 37, 160), 0, Qt.DashLine))
            self.limit_line.setZValue(9)
        # che chữ cũ trong lúc sửa
        self.cover = QGraphicsRectItem(r, self.cont())
        self.cover.setPen(QPen(Qt.NoPen))
        self.cover.setBrush(QBrush(QColor(255, 255, 255)))
        self.cover.setZValue(4)
        n = len(para["lines"]) if para else 1
        w.status(("[Bản scan: vùng chữ cũ sẽ được phủ trắng] " if ln.invisible else "") +
                 ("Đang sửa đoạn %d dòng – " % n if n > 1 else "Đang sửa – ") +
                 "gõ như Word, chữ tự xuống dòng (vạch đỏ = giới hạn dưới) | Ctrl+Enter hoặc bấm ra ngoài: xong | Esc: huỷ")

    def open_editor_add(self, x, top):
        w = self.win
        wrap = max(60.0, w.page_rect().width - 36 - x)
        self.edit_ctx = ("add", x, top, wrap)
        self.cover = None
        self._make_editor(x, top, "", w.cur_family(), w.cur_size(), w.cur_bold(), w.cur_italic(), w.cur_color, 60,
                          wrap_w=wrap)
        w.status("Gõ chữ mới – Enter: xuống dòng | Ctrl+Enter hoặc bấm ra ngoài: xong | Esc: huỷ")

    def restyle_editor(self):
        if self.editor:
            w = self.win
            self.editor.set_style(w.cur_family(), w.cur_size(), w.cur_bold(), w.cur_italic(), w.cur_color)

    def close_editor(self, commit=True):
        if self.editor is None:
            return
        ed, ctx = self.editor, self.edit_ctx
        text = ed.toPlainText()
        self.editor = None
        self.edit_ctx = None
        try:
            self.scene().removeItem(self.proxy)
        except Exception:
            pass
        self.proxy = None
        if getattr(self, "cover", None) is not None:
            try:
                self.scene().removeItem(self.cover)
            except Exception:
                pass
            self.cover = None
        if getattr(self, "limit_line", None) is not None:
            try:
                self.scene().removeItem(self.limit_line)
            except Exception:
                pass
            self.limit_line = None
        try:
            ed.deleteLater()
        except RuntimeError:
            pass
        self.win.editing_changed(False)
        if commit:
            self.win.apply_edit(ctx, text)


# =============================================================================
#  HỘP THOẠI LƯU
# =============================================================================
SAVE_OPTIONS = [
    ("pdf", "PDF (.pdf) – giữ nguyên 100% như bản gốc (khuyên dùng)",
     "Bảng, khung, đường kẻ, hình ảnh, chữ ký giữ nguyên vị trí. Chỉ những dòng bạn sửa được thay chữ.", ".pdf"),
    ("docx_layout", "Word (.docx) – giữ nguyên bố cục, sửa được chữ",
     "Văn bản Word BÌNH THƯỜNG (không khung/text box): đoạn văn đặt đúng vị trí cũ, bảng thành bảng Word thật "
     "(gộp ô, màu nền, viền), chữ ký và con dấu là ảnh đặt đúng chỗ, nằm dưới chữ. Gõ thêm chữ chảy như Word.", ".docx"),
    ("docx_flow", "Word (.docx) – văn bản liền mạch (chuyển đổi tự động)",
     "Chữ chảy tự do như Word gõ tay, bảng thành bảng Word. Dễ sửa nhiều nhưng CÓ THỂ lệch nhẹ "
     "so với PDF gốc (nhất là khung chữ ký, con dấu).", ".docx"),
    ("docx_image", "Word (.docx) – ảnh trang (giống hệt, không sửa chữ)",
     "Mỗi trang là một ảnh nét cao đặt vào Word. Giống bản gốc tuyệt đối nhưng không sửa được chữ.", ".docx"),
    ("xlsx", "Excel (.xlsx) – giữ nguyên bố cục",
     "Mỗi trang PDF là 1 trang tính. Bảng thành ô Excel (gộp ô, viền, màu nền), chữ đặt đúng vị trí, "
     "chữ ký / con dấu tròn là ảnh đặt đúng chỗ. In ra vừa 1 trang như bản gốc.", ".xlsx"),
    ("png", "Ảnh PNG (mỗi trang 1 ảnh)", "Ảnh nét, phù hợp đính kèm/gửi Zalo.", ".png"),
    ("jpg", "Ảnh JPG (mỗi trang 1 ảnh)", "Ảnh nhẹ hơn PNG.", ".jpg"),
    ("txt", "Văn bản thuần (.txt)", "Chỉ lấy chữ, không giữ định dạng.", ".txt"),
]


class SaveDialog(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Lưu file – chọn định dạng")
        self.setMinimumWidth(560)
        lay = QVBoxLayout(self)
        t = QLabel("<b>Chọn định dạng muốn lưu:</b>")
        lay.addWidget(t)
        self.group = QButtonGroup(self)
        self.desc = QLabel()
        self.desc.setWordWrap(True)
        self.desc.setMinimumHeight(64)
        self.desc.setStyleSheet("QLabel{background:#eef4ff;border:1px solid #c5d6f5;padding:8px;border-radius:4px;}")
        for i, (key, label, desc, ext) in enumerate(SAVE_OPTIONS):
            rb = QRadioButton(label)
            rb.setProperty("key", key)
            if i == 0:
                rb.setChecked(True)
                f = rb.font(); f.setBold(True); rb.setFont(f)
            self.group.addButton(rb, i)
            lay.addWidget(rb)
        lay.addSpacing(6)
        lay.addWidget(self.desc)
        row = QHBoxLayout()
        row.addWidget(QLabel("Độ nét ảnh (DPI):"))
        self.dpi = QComboBox()
        self.dpi.addItems(["150", "200", "300"])
        self.dpi.setCurrentText("200")
        row.addWidget(self.dpi)
        row.addStretch(1)
        lay.addLayout(row)
        self.open_after = QCheckBox("Mở file sau khi lưu")
        self.open_after.setChecked(True)
        lay.addWidget(self.open_after)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Lưu...")
        bb.button(QDialogButtonBox.Cancel).setText("Huỷ")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.group.buttonClicked.connect(self.update_desc)
        self.update_desc()

    def update_desc(self, *_):
        i = self.group.checkedId()
        key, label, desc, ext = SAVE_OPTIONS[i]
        self.desc.setText(desc)
        self.dpi.setEnabled(key in ("docx_layout", "docx_image", "xlsx", "png", "jpg"))

    def choice(self):
        return SAVE_OPTIONS[self.group.checkedId()], int(self.dpi.currentText()), self.open_after.isChecked()


class Worker(QThread):
    done = pyqtSignal(object, str)
    prog = pyqtSignal(int, int)

    def __init__(self, fn):
        super().__init__()
        self.fn = fn

    def run(self):
        try:
            r = self.fn(lambda a, b: self.prog.emit(a, b))
            self.done.emit(r, "")
        except Exception:
            self.done.emit(None, traceback.format_exc())



# =============================================================================
#  HỘP THOẠI CHUYỂN ĐỔI  PDF <-> WORD / EXCEL
# =============================================================================
class ConvertWorker(QThread):
    line = pyqtSignal(str)
    prog = pyqtSignal(int, int)
    result = pyqtSignal(list)

    def __init__(self, mode, items, out_dir, word_style, dpi, remove_blank=True):
        super().__init__()
        self.mode, self.items, self.out_dir = mode, items, out_dir
        self.word_style, self.dpi = word_style, dpi
        self.remove_blank = remove_blank
        self.n_fail = 0
        self.n_blank = 0

    def run(self):
        import convert
        outs = []
        n = len(self.items)
        for i, (src, doc) in enumerate(self.items):
            self.prog.emit(i, n)
            self.line.emit("⏳ %s ..." % os.path.basename(src))
            try:
                st = {}
                out, engine = convert.convert_file(self.mode, src, self.out_dir, self.word_style,
                                                   self.dpi, doc=doc, remove_blank=self.remove_blank,
                                                   stats=st)
                outs.append(out)
                nb = st.get("blank", 0)
                self.n_blank += nb
                self.line.emit("✔ [%d/%d] Xong: %s   (dùng %s%s)" % (
                    i + 1, n, out, engine, (", đã xoá %d trang trống" % nb) if nb else ""))
            except Exception as ex:
                self.n_fail += 1
                msg = str(ex).strip() or type(ex).__name__
                self.line.emit("✖ [%d/%d] LỖI %s:\n   %s" % (i + 1, n, os.path.basename(src), msg.replace("\n", "\n   ")))
        self.prog.emit(n, n)
        self.result.emit(outs)


class ConvertDialog(QDialog):
    def __init__(self, win):
        super().__init__(win)
        import convert
        self.convert = convert
        self.win = win
        self.outs = []
        self.setWindowTitle("Chuyển đổi file – PDF ↔ Word / Excel")
        self.setAcceptDrops(True)
        # Khung gọn: phần nội dung cuộn được, hàng nút chức năng luôn nằm cố định ở đáy
        outer = QVBoxLayout(self)
        outer.setContentsMargins(8, 8, 8, 8)
        outer.setSpacing(6)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        inner = QWidget()
        lay = QVBoxLayout(inner)
        lay.setContentsMargins(0, 0, 4, 0)
        lay.setSpacing(4)
        scroll.setWidget(inner)
        outer.addWidget(scroll, 1)
        self.scroll = scroll

        lay.addWidget(QLabel("<b>1. Chọn kiểu chuyển đổi:</b>"))
        row = QGridLayout()
        row.setHorizontalSpacing(16)
        row.setVerticalSpacing(2)
        self.mode_group = QButtonGroup(self)
        for i, (key, label, exts, out_ext) in enumerate(convert.MODES):
            rb = QRadioButton(label)
            rb.setProperty("key", key)
            self.mode_group.addButton(rb, i)
            row.addWidget(rb, i // 2, i % 2)
        row.setColumnStretch(2, 1)
        lay.addLayout(row)
        self.word_row = QHBoxLayout()
        self.word_row.addWidget(QLabel("   Kiểu Word:"))
        self.word_style = QComboBox()
        self.word_style.addItem("Giữ nguyên bố cục – văn bản Word bình thường (khuyên dùng)", "layout")
        self.word_style.addItem("Liền mạch – chuyển đổi tự động (có thể lệch nhẹ)", "flow")
        self.word_row.addWidget(self.word_style, 1)
        lay.addLayout(self.word_row)
        self.engine_lbl = QLabel()
        self.engine_lbl.setWordWrap(True)
        lay.addWidget(self.engine_lbl)

        lay.addWidget(QLabel("<b>2. Chọn file</b> (có thể chọn nhiều file, hoặc kéo thả file vào đây):"))
        self.files = QListWidget()
        self.files.setSelectionMode(QListWidget.ExtendedSelection)
        self.files.setMinimumHeight(52)
        self.files.setMaximumHeight(90)
        lay.addWidget(self.files)
        fr = QHBoxLayout()
        b_add = QToolButton(); b_add.setText(" Thêm file... "); b_add.clicked.connect(self.add_files)
        b_rm = QToolButton(); b_rm.setText(" Bỏ file đã chọn "); b_rm.clicked.connect(self.remove_sel)
        b_clr = QToolButton(); b_clr.setText(" Xoá danh sách "); b_clr.clicked.connect(self.files.clear)
        for b in (b_add, b_rm, b_clr):
            fr.addWidget(b)
        fr.addStretch(1)
        lay.addLayout(fr)

        lay.addWidget(QLabel("<b>3. Nơi lưu file kết quả:</b>"))
        orow = QHBoxLayout()
        self.same_dir = QCheckBox("Cùng thư mục với file gốc")
        self.same_dir.setChecked(True)
        self.out_lbl = QLabel("")
        b_dir = QToolButton(); b_dir.setText(" Chọn thư mục khác... "); b_dir.clicked.connect(self.pick_dir)
        self.same_dir.toggled.connect(lambda on: self.out_lbl.setText("" if on else self.out_dir))
        orow.addWidget(self.same_dir)
        orow.addWidget(b_dir)
        orow.addWidget(self.out_lbl, 1)
        lay.addLayout(orow)
        self.out_dir = win.last_dir
        self.remove_blank = QCheckBox("Tự xoá trang trống trong file kết quả")
        self.remove_blank.setChecked(True)
        self.remove_blank.setToolTip("Word/Excel → PDF: xoá trang trắng trong PDF tạo ra.\n"
                                     "PDF → Word/Excel: bỏ qua trang trắng của PDF (file gốc không đổi).")
        lay.addWidget(self.remove_blank)
        note = QLabel("🔒 File gốc chỉ được đọc, KHÔNG bị sửa. Kết quả luôn là file mới "
                      "(trùng tên thì tự thêm (1), (2)...).")
        note.setStyleSheet("QLabel{background:#eef8ee;border:1px solid #b9dfb9;padding:6px;border-radius:4px;}")
        note.setWordWrap(True)
        lay.addWidget(note)

        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(50)
        self.log.setMaximumHeight(90)
        lay.addWidget(self.log)
        lay.addStretch(1)
        bb = QHBoxLayout()
        self.b_go = QToolButton(); self.b_go.setText("  ▶ Chuyển đổi  ")
        f = self.b_go.font(); f.setBold(True); self.b_go.setFont(f)
        self.b_go.clicked.connect(self.start)
        self.b_folder = QToolButton(); self.b_folder.setText(" Mở thư mục kết quả ")
        self.b_folder.clicked.connect(self.open_folder)
        self.b_edit = QToolButton(); self.b_edit.setText(" Mở PDF vừa tạo để sửa ")
        self.b_edit.clicked.connect(self.edit_result)
        b_close = QToolButton(); b_close.setText(" Đóng "); b_close.clicked.connect(self.reject)
        for b in (self.b_go, self.b_folder, self.b_edit):
            bb.addWidget(b)
        bb.addStretch(1)
        bb.addWidget(b_close)
        outer.addLayout(bb)  # hàng nút ngoài vùng cuộn -> luôn nhìn thấy
        self.b_folder.setEnabled(False)
        self.b_edit.setEnabled(False)

        self.mode_group.buttonClicked.connect(lambda *_: self.mode_changed())
        self.mode_group.button(0).setChecked(True)
        self.mode_changed()
        self._fit_screen()

    def _fit_screen(self):
        """Kích thước gọn và luôn nằm trọn trong màn hình (kể cả màn hình nhỏ / phóng to 125-150%)."""
        w, h = 620, 500
        try:
            scr = (self.parent().screen() if self.parent() is not None and hasattr(self.parent(), "screen")
                   else QApplication.primaryScreen())
            ag = scr.availableGeometry()
            w = min(w, ag.width() - 40)
            h = min(h, ag.height() - 80)
            self.resize(max(420, w), max(300, h))
            g = self.frameGeometry()
            g.moveCenter(ag.center())
            self.move(max(ag.left(), g.left()), max(ag.top(), g.top()))
        except Exception:
            self.resize(w, h)

    def mode(self):
        return self.convert.MODES[self.mode_group.checkedId()]

    def mode_changed(self):
        key, label, exts, out_ext = self.mode()
        is_word = key == "pdf2word"
        for i in range(self.word_row.count()):
            w = self.word_row.itemAt(i).widget()
            if w:
                w.setVisible(is_word)
        if key in ("word2pdf", "excel2pdf"):
            kind = "word" if key == "word2pdf" else "excel"
            eng = self.convert.detect_engines(kind)
            if eng:
                self.engine_lbl.setText("Sẽ dùng: <b>%s</b> trên máy để chuyển → giữ đúng 100%% bố cục "
                                        "như khi in từ %s." % (eng[0], "Word" if kind == "word" else "Excel"))
                self.engine_lbl.setStyleSheet("color:#1a6b1a")
            else:
                self.engine_lbl.setText("⚠ Máy chưa thấy Microsoft Office / WPS / LibreOffice. Cần cài một trong các "
                                        "chương trình này để chuyển %s sang PDF đúng bố cục."
                                        % ("Word" if kind == "word" else "Excel"))
                self.engine_lbl.setStyleSheet("color:#b3261e")
        elif key == "pdf2excel":
            self.engine_lbl.setText("Bảng → ô Excel (gộp ô, viền, màu nền); chữ đặt đúng vị trí; "
                                    "chữ ký, con dấu tròn → ảnh đặt đúng chỗ. Mỗi trang PDF = 1 trang tính.")
            self.engine_lbl.setStyleSheet("color:#333")
        else:
            self.engine_lbl.setText("Văn bản Word bình thường: đoạn văn đúng vị trí, bảng Word thật, "
                                    "chữ ký / con dấu là ảnh đặt đúng chỗ (nằm dưới chữ)."
                                    "<br>PDF scan (ảnh): tự nhận dạng chữ tiếng Việt (OCR, offline) – khoảng 5 giây/trang.")
            self.engine_lbl.setStyleSheet("color:#333")
        # giữ lại các file hợp lệ với kiểu mới
        keep = []
        for i in range(self.files.count()):
            it = self.files.item(i)
            if os.path.splitext(it.data(Qt.UserRole))[1].lower() in exts:
                keep.append((it.text(), it.data(Qt.UserRole), it.data(Qt.UserRole + 1)))
        self.files.clear()
        for t, p, cur in keep:
            self._add_item(p, cur)
        if not keep and key in ("pdf2word", "pdf2excel") and self.win.pdf:
            self._add_item(self.win.pdf.path, True)

    def _add_item(self, path, current=False):
        for i in range(self.files.count()):
            if self.files.item(i).data(Qt.UserRole) == path:
                return
        it = QListWidgetItem(path + ("   (đang mở – gồm cả phần đã sửa)" if current else ""))
        it.setData(Qt.UserRole, path)
        it.setData(Qt.UserRole + 1, bool(current))
        self.files.addItem(it)

    def add_files(self):
        key, label, exts, out_ext = self.mode()
        pat = " ".join("*" + e for e in exts)
        name = {"pdf2word": "PDF", "pdf2excel": "PDF", "word2pdf": "Word", "excel2pdf": "Excel"}[key]
        paths, _ = QFileDialog.getOpenFileNames(self, "Chọn file %s" % name, self.win.last_dir,
                                                "%s (%s)" % (name, pat))
        for p in paths:
            self._add_item(os.path.normpath(p))
        if paths:
            self.win.last_dir = os.path.dirname(paths[0])

    def remove_sel(self):
        for it in self.files.selectedItems():
            self.files.takeItem(self.files.row(it))

    def pick_dir(self):
        d = QFileDialog.getExistingDirectory(self, "Chọn thư mục lưu kết quả", self.out_dir)
        if d:
            self.out_dir = d
            self.same_dir.setChecked(False)
            self.out_lbl.setText(d)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        key, label, exts, out_ext = self.mode()
        bad = 0
        for u in e.mimeData().urls():
            p = os.path.normpath(u.toLocalFile())
            if os.path.splitext(p)[1].lower() in exts:
                self._add_item(p)
            else:
                bad += 1
        if bad:
            self.log.appendPlainText("Bỏ qua %d file không đúng loại cho kiểu '%s'." % (bad, label))

    def start(self):
        if self.files.count() == 0:
            QMessageBox.information(self, APP_TITLE, "Hãy thêm ít nhất 1 file.")
            return
        key = self.mode()[0]
        items = []
        for i in range(self.files.count()):
            it = self.files.item(i)
            p = it.data(Qt.UserRole)
            doc = None
            if it.data(Qt.UserRole + 1) and self.win.pdf:
                self.win.view.close_editor(True)
                doc = core.fitz.open(stream=self.win.pdf.doc.tobytes(), filetype="pdf")
            items.append((p, doc))
        out_dir = None if self.same_dir.isChecked() else self.out_dir
        self.b_go.setEnabled(False)
        self.log.appendPlainText("— Bắt đầu chuyển %d file —" % len(items))
        self.scroll.ensureWidgetVisible(self.log)
        self.prog = QProgressDialog("Đang chuyển đổi...", None, 0, len(items), self)
        self.prog.setWindowTitle(APP_TITLE)
        self.prog.setWindowModality(Qt.WindowModal)
        self.prog.setMinimumDuration(0)
        self.worker = ConvertWorker(key, items, out_dir, self.word_style.currentData(), 200,
                                    self.remove_blank.isChecked())
        self.worker.line.connect(self.log.appendPlainText)
        self.worker.prog.connect(lambda a, b: (self.prog.setMaximum(b), self.prog.setValue(a)))
        self.worker.result.connect(self._convert_done)
        self.worker.start()

    def _convert_done(self, outs):
        # (không đặt tên 'done' – trùng hàm đóng cửa sổ của QDialog, làm tắt cả ứng dụng)
        self.prog.close()
        self.b_go.setEnabled(True)
        self.outs = outs
        total = len(self.worker.items)
        nfail = total - len(outs)
        nblank = self.worker.n_blank
        self.log.appendPlainText("— Hoàn tất: %d/%d file —" % (len(outs), total))
        self.b_folder.setEnabled(bool(outs))
        self.b_edit.setEnabled(any(o.lower().endswith(".pdf") for o in outs))
        # báo kết quả tổng
        msg = "Đã chuyển thành công <b>%d/%d</b> file." % (len(outs), total)
        msg += "<br>Mỗi file gốc → 1 file kết quả riêng, cùng tên."
        if nblank:
            msg += "<br>Đã tự xoá <b>%d</b> trang trống." % nblank
        if nfail:
            msg += "<br><span style='color:#b3261e'>Lỗi: <b>%d</b> file – xem chi tiết trong ô nhật ký.</span>" % nfail
        box = QMessageBox(QMessageBox.Information if not nfail else QMessageBox.Warning,
                          "Kết quả chuyển đổi", msg, QMessageBox.Ok, self)
        box.setTextFormat(Qt.RichText)
        box.exec_()

    def open_folder(self):
        if not self.outs:
            return
        p = self.outs[-1]
        try:
            if sys.platform.startswith("win"):
                import subprocess
                subprocess.Popen(["explorer", "/select,", os.path.normpath(p)])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", os.path.dirname(p)])
        except Exception:
            pass

    def edit_result(self):
        pdfs = [o for o in self.outs if o.lower().endswith(".pdf")]
        if pdfs and self.win.confirm_discard():
            self.accept()
            self.win.open_file(pdfs[-1])

# =============================================================================
#  TÁCH FILE PDF GỘP THÀNH TỪNG VĂN BẢN
# =============================================================================
class AnalyzeWorker(QThread):
    prog = pyqtSignal(int, int)
    result = pyqtSignal(object, str)

    def __init__(self, data):
        super().__init__()
        self.data = data
        self._stop = False

    def stop(self):
        self._stop = True

    def run(self):
        try:
            import splitter
            doc = fitz.open(stream=self.data, filetype="pdf")
            infos = splitter.analyze(doc, lambda a, b: self.prog.emit(a, b), lambda: self._stop)
            self.result.emit(infos, "")
        except Exception:
            self.result.emit(None, traceback.format_exc())


class SplitDialog(QDialog):
    C_START = QColor("#d7f2d7")
    C_BLANK = QColor("#e4e4e4")
    C_DEL = QColor("#f6d3d0")

    def __init__(self, win):
        super().__init__(win)
        import splitter
        self.sp = splitter
        self.win = win
        self.data = None
        self.src_path = None
        self.doc = None
        self.infos = None
        self.starts, self.blanks = set(), set()
        self.deleted = set()      # trang người dùng chọn XOÁ (không đưa vào file tách)
        self.files = []
        self.setWindowTitle("Tách file PDF gộp thành từng văn bản")
        self.setAcceptDrops(True)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(8, 8, 8, 8)
        outer.setSpacing(5)

        r1 = QHBoxLayout()
        r1.addWidget(QLabel("<b>File PDF gộp:</b>"))
        self.src_lbl = QLabel("(chưa chọn)")
        self.src_lbl.setMinimumWidth(100)
        r1.addWidget(self.src_lbl, 1)
        b = QToolButton(); b.setText(" Chọn file... "); b.clicked.connect(self.pick_file)
        r1.addWidget(b)
        outer.addLayout(r1)

        r2 = QHBoxLayout()
        r2.addWidget(QLabel("Nhận biết văn bản:"))
        self.mode = QComboBox()
        self.mode.addItem("Tự động – trang có Quốc hiệu là trang đầu văn bản", "auto")
        self.mode.addItem("Theo trang trống – trang trắng ngăn cách các văn bản", "blank")
        self.mode.addItem("Cố định – mỗi văn bản N trang", "every")
        r2.addWidget(self.mode, 1)
        self.every = QSpinBox(); self.every.setRange(1, 500); self.every.setValue(2)
        self.every.setPrefix("N = ")
        r2.addWidget(self.every)
        self.drop_blank = QCheckBox("Bỏ trang trống")
        self.drop_blank.setChecked(True)
        r2.addWidget(self.drop_blank)
        outer.addLayout(r2)

        hint = QLabel("Bấm vào 1 trang để <b>đặt / bỏ</b> chỗ bắt đầu văn bản mới (ô xanh). "
                      "Chuột phải: đánh dấu trang trống / giữ trang. "
                      "<b>Xoá trang</b>: chọn trang (Ctrl/Shift + bấm để chọn nhiều) → chuột phải → Xoá trang đã chọn.")
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#555")
        outer.addWidget(hint)

        self.pages = QListWidget()
        self.pages.setViewMode(QListWidget.IconMode)
        self.pages.setResizeMode(QListWidget.Adjust)
        self.pages.setMovement(QListWidget.Static)
        self.pages.setIconSize(QSize(84, 118))
        self.pages.setGridSize(QSize(104, 168))
        self.pages.setWordWrap(True)
        self.pages.setSpacing(4)
        self.pages.setMinimumHeight(180)
        self.pages.setSelectionMode(QListWidget.ExtendedSelection)   # Ctrl / Shift + bấm: chọn nhiều trang
        self.pages.itemClicked.connect(self.toggle_start)
        QShortcut(QKeySequence(Qt.Key_Delete), self.pages, activated=self.delete_selected)
        self.pages.setContextMenuPolicy(Qt.CustomContextMenu)
        self.pages.customContextMenuRequested.connect(self.page_menu)
        outer.addWidget(self.pages, 1)

        self.summary = QLabel("")
        self.summary.setWordWrap(True)
        self.summary.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.summary.setStyleSheet("QLabel{background:#eef4ff;border:1px solid #c5d6f5;padding:5px;border-radius:4px;}")
        sc = QScrollArea(); sc.setWidgetResizable(True); sc.setFrameShape(QFrame.NoFrame)
        sc.setWidget(self.summary); sc.setMaximumHeight(70)
        outer.addWidget(sc)

        r3 = QHBoxLayout()
        self.same_dir = QCheckBox("Lưu cùng thư mục file gốc")
        self.same_dir.setChecked(True)
        self.out_dir = win.last_dir
        self.out_lbl = QLabel("")
        b = QToolButton(); b.setText(" Chọn thư mục khác... "); b.clicked.connect(self.pick_dir)
        r3.addWidget(self.same_dir); r3.addWidget(b); r3.addWidget(self.out_lbl, 1)
        outer.addLayout(r3)

        bb = QHBoxLayout()
        self.b_go = QToolButton(); self.b_go.setText("  ✂ Tách && lưu  ")
        f = self.b_go.font(); f.setBold(True); self.b_go.setFont(f)
        self.b_go.clicked.connect(self.do_split)
        self.b_folder = QToolButton(); self.b_folder.setText(" Mở thư mục kết quả ")
        self.b_folder.clicked.connect(self.open_folder)
        self.b_folder.setEnabled(False)
        b_close = QToolButton(); b_close.setText(" Đóng "); b_close.clicked.connect(self.reject)
        bb.addWidget(self.b_go); bb.addWidget(self.b_folder); bb.addStretch(1); bb.addWidget(b_close)
        outer.addLayout(bb)

        self.mode.currentIndexChanged.connect(self.recompute_auto)
        self.every.valueChanged.connect(self.recompute_auto)
        self.drop_blank.toggled.connect(self.refresh)
        self.every.setVisible(False)
        self._thumb_q = []
        self._thumb_t = QTimer(self, interval=0, timeout=self._thumb_tick)
        self._fit_screen()
        if win.pdf:
            win.view.close_editor(True)
            self.load(win.pdf.path, win.pdf.doc.tobytes())
        else:
            self.refresh()

    def _fit_screen(self):
        w, h = 760, 560
        try:
            scr = (self.parent().screen() if self.parent() is not None and hasattr(self.parent(), "screen")
                   else QApplication.primaryScreen())
            ag = scr.availableGeometry()
            self.resize(max(460, min(w, ag.width() - 40)), max(360, min(h, ag.height() - 80)))
            g = self.frameGeometry(); g.moveCenter(ag.center())
            self.move(max(ag.left(), g.left()), max(ag.top(), g.top()))
        except Exception:
            self.resize(w, h)

    # ---- nạp file
    def pick_file(self):
        p, _ = QFileDialog.getOpenFileName(self, "Chọn file PDF gộp", self.win.last_dir, "PDF (*.pdf)")
        if p:
            with open(p, "rb") as f:
                self.load(os.path.normpath(p), f.read())

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            p = os.path.normpath(u.toLocalFile())
            if p.lower().endswith(".pdf"):
                with open(p, "rb") as f:
                    self.load(p, f.read())
                break

    def load(self, path, data):
        self.src_path, self.data = path, data
        self.deleted = set()
        self.doc = fitz.open(stream=data, filetype="pdf")
        if self.doc.needs_pass:
            QMessageBox.warning(self, APP_TITLE, "File có mật khẩu – hãy mở bằng phần mềm trước.")
            self.doc = None
            return
        self.src_lbl.setText("%s  (%d trang)" % (path, self.doc.page_count))
        self.pages.clear()
        for i in range(self.doc.page_count):
            it = QListWidgetItem("Trang %d" % (i + 1))
            it.setTextAlignment(Qt.AlignHCenter | Qt.AlignTop)
            it.setSizeHint(QSize(100, 164))
            self.pages.addItem(it)
        self._thumb_q = list(range(self.doc.page_count))
        self._thumb_t.start()
        self.infos = None
        self.files = []
        self.b_folder.setEnabled(False)
        self.summary.setText("Đang phân tích các trang...")
        self.b_go.setEnabled(False)
        self.prog = QProgressDialog("Đang phân tích từng trang (nhận biết trang đầu văn bản, trang trống)...",
                                    "Dừng", 0, self.doc.page_count, self)
        self.prog.setWindowTitle(APP_TITLE)
        self.prog.setWindowModality(Qt.WindowModal)
        self.prog.setMinimumDuration(400)
        self.worker = AnalyzeWorker(data)
        self.worker.prog.connect(lambda a, b: self.prog.setValue(a))
        self.prog.canceled.connect(self.worker.stop)
        self.worker.result.connect(self.analyzed)
        self.worker.start()

    def analyzed(self, infos, err):
        self.prog.close()
        if err or infos is None:
            QMessageBox.critical(self, APP_TITLE, "Không phân tích được file:\n" + (err or "")[-1200:])
            return
        n = self.doc.page_count
        while len(infos) < n:  # người dùng bấm Dừng
            infos.append(self.sp.PageInfo(False, False, "", 0.0))
        self.infos = infos
        self.blanks = set(i for i, x in enumerate(infos) if x.blank)
        self.recompute_auto()
        self.b_go.setEnabled(True)

    def _thumb_tick(self):
        if not self._thumb_q or self.doc is None:
            self._thumb_t.stop()
            return
        i = self._thumb_q.pop(0)
        if i >= self.pages.count():
            return
        page = self.doc[i]
        s = 84 / max(page.rect.width, 1)
        pm = page.get_pixmap(matrix=fitz.Matrix(s, s), alpha=False)
        self.pages.item(i).setIcon(QIcon(QPixmap.fromImage(pix_to_qimage(pm))))

    # ---- đánh dấu
    def recompute_auto(self, *_):
        key = self.mode.currentData()
        self.every.setVisible(key == "every")
        if self.infos is None:
            return
        self.starts = self.sp.auto_starts(self.infos, key, self.every.value(), self.blanks)
        self.refresh()

    def toggle_start(self, it):
        if self.infos is None:
            return
        if QApplication.keyboardModifiers() & (Qt.ControlModifier | Qt.ShiftModifier):
            return      # đang chọn nhiều trang (để xoá) -> không đổi chỗ bắt đầu
        i = self.pages.row(it)
        if i in self.deleted:
            return
        if i in self.blanks:
            self.blanks.discard(i)  # bấm vào trang trống -> giữ lại trang đó
        elif i in self.starts:
            first = min([p for p in range(len(self.infos)) if p not in self.blanks], default=0)
            if i != first:
                self.starts.discard(i)
        else:
            self.starts.add(i)
        self.refresh()

    def page_menu(self, pos):
        it = self.pages.itemAt(pos)
        if it is None or self.infos is None:
            return
        i = self.pages.row(it)
        if not it.isSelected():
            self.pages.clearSelection()
            it.setSelected(True)
        sel = sorted(self.pages.row(x) for x in self.pages.selectedItems())
        m = QMenu(self)
        a_del = m.addAction("🗑 Xoá %d trang đã chọn (không đưa vào file tách)" % len(sel))
        a_undel = m.addAction("↺ Khôi phục trang đã xoá")
        a_undel.setEnabled(any(p in self.deleted for p in sel))
        m.addSeparator()
        a1 = m.addAction("▶ Bắt đầu văn bản mới từ trang này")
        a2 = m.addAction("Bỏ đánh dấu bắt đầu")
        m.addSeparator()
        a3 = m.addAction("Đánh dấu TRANG TRỐNG (bỏ đi)")
        a4 = m.addAction("Giữ trang này (không phải trang trống)")
        a = m.exec_(self.pages.viewport().mapToGlobal(pos))
        if a is a_del:
            return self.delete_selected()
        if a is a_undel:
            self.deleted.difference_update(sel)
            return self.refresh()
        if a is a1:
            self.starts.add(i); self.blanks.discard(i)
        elif a is a2:
            self.starts.discard(i)
        elif a is a3:
            self.blanks.add(i); self.starts.discard(i)
        elif a is a4:
            self.blanks.discard(i)
        self.refresh()

    def delete_selected(self):
        if self.infos is None:
            return
        sel = [self.pages.row(x) for x in self.pages.selectedItems()]
        if not sel:
            return
        self.deleted.update(sel)
        self.refresh()

    def groups(self):
        if self.infos is None:
            return []
        dl = getattr(self, "deleted", set())
        starts = set(self.starts)
        # trang bắt đầu văn bản bị xoá -> văn bản đó bắt đầu từ trang kế tiếp còn lại
        for p in sorted(starts & dl):
            starts.discard(p)
            q = p + 1
            while q < len(self.infos) and (q in dl or q in self.blanks):
                q += 1
            if q < len(self.infos) and not any(s for s in starts if p < s <= q):
                starts.add(q)
        docs = self.sp.plan(self.infos, self.mode.currentData(), self.every.value(),
                            self.drop_blank.isChecked(), starts=starts, blanks=self.blanks | dl)
        docs = [[p for p in g if p not in dl] for g in docs]
        return [g for g in docs if g]

    def refresh(self, *_):
        docs = self.groups()
        vb_of = {}
        for k, g in enumerate(docs):
            for p in g:
                vb_of[p] = k
        for i in range(self.pages.count()):
            it = self.pages.item(i)
            txt = "Trang %d" % (i + 1)
            if self.infos is None:
                it.setText(txt)
                continue
            if i in self.deleted:
                txt += "\n🗑 ĐÃ XOÁ"
                it.setBackground(QBrush(self.C_DEL))
            elif i in self.blanks:
                txt += "\n(trống – bỏ)" if self.drop_blank.isChecked() else "\n(trống)"
                it.setBackground(QBrush(self.C_BLANK))
            elif i in vb_of and docs[vb_of[i]][0] == i:
                txt += "\n▶ VĂN BẢN %d" % (vb_of[i] + 1)
                it.setBackground(QBrush(self.C_START))
            else:
                if i in vb_of:
                    txt += "\nvb %d" % (vb_of[i] + 1)
                it.setBackground(QBrush(Qt.transparent))
            it.setText(txt)
            info = self.infos[i] if i < len(self.infos) else None
            if info is not None:
                why = info.why or ("trang trống" if info.blank else "trang tiếp theo của văn bản")
                it.setToolTip("Trang %d: %s" % (i + 1, why))
        if self.infos is None:
            return
        nb = len([i for i in self.blanks]) if self.drop_blank.isChecked() else 0
        parts = []
        for k, g in enumerate(docs):
            parts.append("<b>VB%d</b>: %s (%d trang)" % (k + 1, self._ranges(g), len(g)))
        nd = len(self.deleted)
        self.summary.setText("Sẽ tách thành <b>%d văn bản</b>%s%s:&nbsp; %s" % (
            len(docs), (", bỏ %d trang trống" % nb) if nb else "", (", xoá %d trang" % nd) if nd else "",
            " · ".join(parts)))

    @staticmethod
    def _ranges(pages):
        out, s, prev = [], None, None
        for p in pages:
            if s is None:
                s = prev = p
            elif p == prev + 1:
                prev = p
            else:
                out.append((s, prev)); s = prev = p
        if s is not None:
            out.append((s, prev))
        return ", ".join(("tr %d" % (a + 1)) if a == b else ("tr %d–%d" % (a + 1, b + 1)) for a, b in out)

    def pick_dir(self):
        d = QFileDialog.getExistingDirectory(self, "Chọn thư mục lưu các văn bản", self.out_dir)
        if d:
            self.out_dir = d
            self.same_dir.setChecked(False)
            self.out_lbl.setText(d)

    # ---- tách
    def do_split(self):
        docs = self.groups()
        if not docs:
            QMessageBox.information(self, APP_TITLE, "Không có trang nào để tách.")
            return
        base = os.path.splitext(os.path.basename(self.src_path or "van_ban"))[0]
        out_dir = os.path.dirname(self.src_path) if (self.same_dir.isChecked() and self.src_path) else self.out_dir
        out_dir = os.path.join(out_dir, base + "_tach")
        # đặt tên file theo tiêu đề / trích yếu + ngày văn bản (bản scan phải nhận dạng chữ -> có thanh tiến trình)
        prog = QProgressDialog("Đang tách và đặt tên file theo trích yếu văn bản...", None, 0, len(docs), self)
        prog.setWindowTitle(APP_TITLE)
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)
        prog.setValue(0)
        QApplication.processEvents()

        def _pg(i, n):
            prog.setValue(i)
            QApplication.processEvents()
        try:
            files = self.sp.save_docs(self.doc, docs, out_dir, base, progress=_pg)
        except Exception as ex:
            prog.close()
            QMessageBox.critical(self, APP_TITLE, "Tách thất bại:\n%s" % ex)
            return
        prog.close()
        self.files = files
        self.b_folder.setEnabled(True)
        npages = sum(len(g) for _, g in files)
        nb = len(self.blanks) if self.drop_blank.isChecked() else 0
        lst = "<br>".join("• %s – %d trang" % (os.path.basename(p), len(g)) for p, g in files[:15])
        if len(files) > 15:
            lst += "<br>• ... và %d file nữa" % (len(files) - 15)
        nd = len(self.deleted)
        msg = ("Đã tách thành công <b>%d văn bản</b> (tổng %d trang)%s%s.<br>Lưu tại: %s<br><br>%s"
               % (len(files), npages, (", đã bỏ <b>%d</b> trang trống" % nb) if nb else "",
                  (", đã xoá <b>%d</b> trang theo yêu cầu" % nd) if nd else "", out_dir, lst))
        box = QMessageBox(QMessageBox.Information, "Kết quả tách văn bản", msg, QMessageBox.Ok, self)
        box.setTextFormat(Qt.RichText)
        box.exec_()
        self.win.last_dir = out_dir

    def open_folder(self):
        if not self.files:
            return
        p = self.files[0][0]
        try:
            import subprocess
            if sys.platform.startswith("win"):
                subprocess.Popen(["explorer", "/select,", os.path.normpath(p)])
            else:
                subprocess.Popen(["xdg-open", os.path.dirname(p)])
        except Exception:
            pass


def pick_files_ordered(parent, title, folder, filt):
    """Chọn 1 hay NHIỀU file (Ctrl + bấm). Trả về danh sách THEO ĐÚNG THỨ TỰ ĐÃ BẤM CHỌN
    (file chọn trước đứng trước) – hộp thoại của Windows không giữ thứ tự này nên dùng hộp thoại riêng."""
    dlg = QFileDialog(parent, title, folder, filt)
    dlg.setOption(QFileDialog.DontUseNativeDialog, True)
    dlg.setFileMode(QFileDialog.ExistingFiles)
    dlg.setLabelText(QFileDialog.Accept, "Mở")
    dlg.setLabelText(QFileDialog.Reject, "Huỷ")
    dlg.setLabelText(QFileDialog.FileName, "Tên file:")
    dlg.setLabelText(QFileDialog.FileType, "Loại file:")
    dlg.setLabelText(QFileDialog.LookIn, "Thư mục:")
    dlg.resize(820, 520)
    if dlg.exec_() != QDialog.Accepted:
        return []
    return [os.path.normpath(p) for p in dlg.selectedFiles()]


class MergeDialog(QDialog):
    """Gộp nhiều file PDF thành 1 file. File gốc chỉ được đọc, không bị sửa."""

    def __init__(self, win):
        super().__init__(win)
        import merger
        self.mg = merger
        self.win = win
        self.out_path = None
        self.setWindowTitle("Gộp nhiều file PDF thành 1 file")
        self.setAcceptDrops(True)
        outer = QVBoxLayout(self)
        outer.setContentsMargins(8, 8, 8, 8)
        outer.setSpacing(5)
        outer.addWidget(QLabel("<b>Danh sách file PDF</b> (gộp theo thứ tự từ trên xuống; "
                               "kéo thả file vào đây, kéo lên/xuống để đổi thứ tự):"))
        self.files = QListWidget()
        self.files.setSelectionMode(QListWidget.ExtendedSelection)
        self.files.setDragDropMode(QListWidget.InternalMove)
        self.files.setMinimumHeight(160)
        outer.addWidget(self.files, 1)
        r = QHBoxLayout()
        for text, slot in ((" Thêm file... ", self.add_files), (" Bỏ file đã chọn ", self.remove_sel),
                           (" ▲ Lên ", lambda: self.move(-1)), (" ▼ Xuống ", lambda: self.move(1)),
                           (" Sắp xếp theo tên ", self.sort_name), (" Xoá danh sách ", self.clear)):
            b = QToolButton(); b.setText(text); b.clicked.connect(slot)
            r.addWidget(b)
        r.addStretch(1)
        outer.addLayout(r)
        self.total_lbl = QLabel("")
        outer.addWidget(self.total_lbl)
        self.bm = QCheckBox("Tạo mục lục (bookmark) theo tên từng file")
        self.bm.setChecked(True)
        outer.addWidget(self.bm)
        note = QLabel("🔒 Các file gốc chỉ được đọc, KHÔNG bị sửa. Kết quả là 1 file PDF mới "
                      "(trùng tên thì tự thêm (1), (2)...).")
        note.setStyleSheet("QLabel{background:#eef8ee;border:1px solid #b9dfb9;padding:6px;border-radius:4px;}")
        note.setWordWrap(True)
        outer.addWidget(note)
        bb = QHBoxLayout()
        self.b_go = QToolButton(); self.b_go.setText("  ⧉ Gộp && lưu...  ")
        f = self.b_go.font(); f.setBold(True); self.b_go.setFont(f)
        self.b_go.clicked.connect(self.do_merge)
        self.b_folder = QToolButton(); self.b_folder.setText(" Mở thư mục kết quả ")
        self.b_folder.clicked.connect(self.open_folder)
        self.b_folder.setEnabled(False)
        self.b_edit = QToolButton(); self.b_edit.setText(" Mở file vừa gộp ")
        self.b_edit.clicked.connect(self.open_result)
        self.b_edit.setEnabled(False)
        b_close = QToolButton(); b_close.setText(" Đóng "); b_close.clicked.connect(self.reject)
        for b in (self.b_go, self.b_folder, self.b_edit):
            bb.addWidget(b)
        bb.addStretch(1)
        bb.addWidget(b_close)
        outer.addLayout(bb)
        self.files.model().rowsMoved.connect(lambda *_: self.update_total())
        self.resize(640, 440)
        if win.pdf and os.path.isfile(win.pdf.path) and win.pdf.path.lower().endswith(".pdf"):
            self._add(win.pdf.path)
        self.update_total()

    def _add(self, p):
        p = os.path.normpath(p)
        for i in range(self.files.count()):
            if self.files.item(i).data(Qt.UserRole) == p:
                return
        n = self.mg.page_count(p)
        it = QListWidgetItem("%s   (%s)" % (p, ("%d trang" % n) if n is not None else "không mở được / có mật khẩu"))
        it.setData(Qt.UserRole, p)
        it.setData(Qt.UserRole + 1, n or 0)
        if n is None:
            it.setForeground(QColor("#b3261e"))
        self.files.addItem(it)

    def add_files(self):
        # chọn nhiều file cùng lúc (Ctrl + bấm): file chọn trước đứng trước
        ps = pick_files_ordered(self, "Chọn các file PDF cần gộp (Ctrl + bấm để chọn nhiều, chọn trước đứng trước)",
                                self.win.last_dir, "PDF (*.pdf)")
        for p in ps:
            self._add(p)
        if ps:
            self.win.last_dir = os.path.dirname(ps[0])
        self.update_total()

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            p = u.toLocalFile()
            if p.lower().endswith(".pdf"):
                self._add(p)
        self.update_total()

    def remove_sel(self):
        for it in self.files.selectedItems():
            self.files.takeItem(self.files.row(it))
        self.update_total()

    def clear(self):
        self.files.clear()
        self.update_total()

    def move(self, d):
        rows = sorted((self.files.row(it) for it in self.files.selectedItems()), reverse=d > 0)
        for r in rows:
            nr = r + d
            if 0 <= nr < self.files.count():
                it = self.files.takeItem(r)
                self.files.insertItem(nr, it)
                it.setSelected(True)

    def sort_name(self):
        items = [self.files.takeItem(0) for _ in range(self.files.count())]
        items.sort(key=lambda it: os.path.basename(it.data(Qt.UserRole)).lower())
        for it in items:
            self.files.addItem(it)

    def paths(self):
        return [self.files.item(i).data(Qt.UserRole) for i in range(self.files.count())]

    def update_total(self):
        n = self.files.count()
        pages = sum(self.files.item(i).data(Qt.UserRole + 1) or 0 for i in range(n))
        self.total_lbl.setText("Tổng: <b>%d file</b>, <b>%d trang</b>" % (n, pages))

    def do_merge(self):
        ps = self.paths()
        if len(ps) < 2:
            QMessageBox.information(self, APP_TITLE, "Hãy thêm ít nhất 2 file PDF để gộp.")
            return
        d0 = os.path.dirname(ps[0])
        sug = self.mg.unique_path(os.path.join(d0, os.path.splitext(os.path.basename(ps[0]))[0] + "_gop.pdf"))
        out, _ = QFileDialog.getSaveFileName(self, "Lưu file PDF đã gộp", sug, "PDF (*.pdf)")
        if not out:
            return
        if not out.lower().endswith(".pdf"):
            out += ".pdf"
        out = os.path.normpath(out)
        if os.path.normcase(out) in [os.path.normcase(os.path.abspath(p)) for p in ps]:
            QMessageBox.warning(self, APP_TITLE, "Không được lưu đè lên file gốc – hãy chọn tên khác.")
            return
        prog = QProgressDialog("Đang gộp file PDF...", None, 0, len(ps), self)
        prog.setWindowTitle(APP_TITLE)
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)

        def _pg(i, n):
            prog.setValue(i)
            QApplication.processEvents()
        try:
            ok, total, errors = self.mg.merge(ps, out, self.bm.isChecked(), _pg)
        except Exception as ex:
            prog.close()
            QMessageBox.critical(self, APP_TITLE, "Gộp thất bại:\n%s" % ex)
            return
        prog.close()
        self.out_path = out
        self.b_folder.setEnabled(True)
        self.b_edit.setEnabled(True)
        self.win.last_dir = os.path.dirname(out)
        msg = ("Đã gộp thành công <b>%d/%d file</b> thành 1 file PDF (tổng <b>%d trang</b>).<br>Lưu tại: %s"
               % (ok, len(ps), total, out))
        if errors:
            msg += "<br><br><span style='color:#b3261e'>Bỏ qua %d file:<br>%s</span>" % (
                len(errors), "<br>".join("• %s – %s" % (os.path.basename(p), why) for p, why in errors[:10]))
        msg += "<br>Các file gốc giữ nguyên, không bị thay đổi."
        box = QMessageBox(QMessageBox.Information if not errors else QMessageBox.Warning,
                          "Kết quả gộp file", msg, QMessageBox.Ok, self)
        box.setTextFormat(Qt.RichText)
        box.exec_()

    def open_folder(self):
        if not self.out_path:
            return
        try:
            import subprocess
            if sys.platform.startswith("win"):
                subprocess.Popen(["explorer", "/select,", os.path.normpath(self.out_path)])
            else:
                subprocess.Popen(["xdg-open", os.path.dirname(self.out_path)])
        except Exception:
            pass

    def open_result(self):
        if self.out_path and self.win.confirm_discard():
            self.win.open_file(self.out_path)
            self.accept()


# =============================================================================
#  CỬA SỔ CHÍNH
# =============================================================================
class MainWindow(QMainWindow):
    def __init__(self, fonts):
        super().__init__()
        self.fm = core.FontManager(fonts)
        self.pdf = None
        self.cur = 0
        self.zoom = 1.0
        self.mode = MODE_EDIT
        self.cur_color = (0, 0, 0)
        self.last_dir = os.path.expanduser("~")
        self.setWindowTitle(MAIN_TITLE)
        self.resize(1280, 860)

        self.view = PageView(self)
        self.setCentralWidget(self.view)
        self._build_toolbars()
        self._build_thumbs()
        self.statusBar().showMessage("Mở file PDF (Ctrl+O) hoặc kéo thả file vào cửa sổ.")
        self.page_lbl = QLabel()
        self.statusBar().addPermanentWidget(self.page_lbl)
        self.setAcceptDrops(True)
        self._rerender = QTimer(self, singleShot=True, interval=120, timeout=self.render_page)
        self.update_actions()

    # ------------------------------------------------------------------ UI
    def _act(self, text, slot, shortcut=None, tip=None, icon=None, checkable=False):
        a = QAction(text, self)
        if icon is not None:
            a.setIcon(self.style().standardIcon(icon))
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        a.setToolTip((tip or text) + (" (%s)" % shortcut if shortcut else ""))
        a.setCheckable(checkable)
        if slot:
            a.triggered.connect(slot)
        return a

    def _build_toolbars(self):
        tb = QToolBar("Tệp")
        tb.setIconSize(QSize(20, 20))
        tb.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        tb.setMovable(False)
        self.addToolBar(tb)
        self.a_open = self._act("Mở PDF", self.open_dialog, "Ctrl+O", icon=QStyle.SP_DialogOpenButton)
        self.a_save = self._act("Lưu", self.save_dialog, "Ctrl+S", "Lưu – chọn định dạng PDF, Word, ảnh...",
                                icon=QStyle.SP_DialogSaveButton)
        self.a_undo = self._act("Hoàn tác", self.undo, "Ctrl+Z", icon=QStyle.SP_ArrowBack)
        self.a_redo = self._act("Làm lại", self.redo, "Ctrl+Y", icon=QStyle.SP_ArrowForward)
        self.a_convert = self._act("Chuyển đổi", self.convert_dialog, "Ctrl+T",
                                   "Chuyển PDF ↔ Word / Excel, giữ nguyên bảng, chữ ký, con dấu",
                                   icon=QStyle.SP_BrowserReload)
        self.a_split = self._act("Tách văn bản", self.split_dialog, "Ctrl+L",
                                 "Tách file PDF scan gộp nhiều văn bản thành từng file, bỏ trang trống",
                                 icon=QStyle.SP_FileDialogDetailedView)
        self.a_merge = self._act("Gộp PDF", self.merge_dialog, "Ctrl+G",
                                 "Gộp nhiều file PDF thành 1 file (các file gốc không bị thay đổi)",
                                 icon=QStyle.SP_FileDialogListView)
        for a in (self.a_open, self.a_save, self.a_convert, self.a_split, self.a_merge):
            tb.addAction(a)
        tb.addSeparator()
        tb.addAction(self.a_undo)
        tb.addAction(self.a_redo)
        tb.addSeparator()

        grp = QActionGroup(self)
        self.a_mode_edit = self._act("Sửa chữ", lambda: self.set_mode(MODE_EDIT), "F2",
                                     "Bấm vào dòng chữ có sẵn để sửa", checkable=True)
        self.a_mode_add = self._act("Thêm chữ", lambda: self.set_mode(MODE_ADD), "F3",
                                    "Bấm vào chỗ trống để gõ thêm chữ mới", checkable=True)
        self.a_mode_erase = self._act("Tẩy", lambda: self.set_mode(MODE_ERASE), "F4",
                                      "Kéo chuột khoanh vùng để xoá chữ / phủ trắng", checkable=True)
        for a in (self.a_mode_edit, self.a_mode_add, self.a_mode_erase):
            grp.addAction(a)
            tb.addAction(a)
        self.a_mode_edit.setChecked(True)
        tb.addSeparator()

        tb.addWidget(QLabel(" Trang "))
        self.page_spin = QSpinBox()
        self.page_spin.setMinimum(1)
        self.page_spin.valueChanged.connect(lambda v: self.go_page(v - 1))
        tb.addWidget(self.page_spin)
        self.page_total = QLabel(" / 0 ")
        tb.addWidget(self.page_total)
        tb.addSeparator()
        tb.addWidget(QLabel(" Thu phóng "))
        self.zoom_box = QComboBox()
        self.zoom_box.setEditable(True)
        self.zoom_box.addItems(["50%", "75%", "100%", "125%", "150%", "200%", "300%", "Vừa khung"])
        self.zoom_box.setCurrentText("100%")
        self.zoom_box.activated.connect(lambda _: self.zoom_from_box())
        self.zoom_box.lineEdit().returnPressed.connect(self.zoom_from_box)
        tb.addWidget(self.zoom_box)

        # ---- thanh định dạng
        self.addToolBarBreak()
        fb = QToolBar("Định dạng")
        fb.setMovable(False)
        self.addToolBar(fb)
        fb.addWidget(QLabel(" Font: "))
        self.font_box = QComboBox()
        self.font_box.setEditable(True)
        self.font_box.setInsertPolicy(QComboBox.NoInsert)
        self.font_box.setMinimumWidth(230)
        self.font_box.setMaxVisibleItems(25)
        fb.addWidget(self.font_box)
        self.vn_only = QCheckBox("Chỉ font có tiếng Việt")
        self.vn_only.setChecked(True)
        self.vn_only.toggled.connect(self.fill_fonts)
        fb.addWidget(self.vn_only)
        fb.addSeparator()
        fb.addWidget(QLabel(" Cỡ chữ: "))
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.addItems([str(s) for s in (8, 9, 10, 10.5, 11, 12, 13, 14, 15, 16, 18, 20, 22, 24, 26, 28, 32, 36, 40, 48, 60, 72)])
        self.size_box.setCurrentText("13")
        self.size_box.setMinimumWidth(70)
        fb.addWidget(self.size_box)
        fb.addSeparator()
        self.b_bold = QToolButton(); self.b_bold.setText("B"); self.b_bold.setCheckable(True)
        f = self.b_bold.font(); f.setBold(True); self.b_bold.setFont(f)
        self.b_bold.setShortcut(QKeySequence("Ctrl+B")); self.b_bold.setToolTip("Đậm (Ctrl+B)")
        self.b_ital = QToolButton(); self.b_ital.setText("I"); self.b_ital.setCheckable(True)
        f = self.b_ital.font(); f.setItalic(True); self.b_ital.setFont(f)
        self.b_ital.setShortcut(QKeySequence("Ctrl+I")); self.b_ital.setToolTip("Nghiêng (Ctrl+I)")
        self.b_color = QToolButton(); self.b_color.setText(" Màu chữ "); self.b_color.clicked.connect(self.pick_color)
        for b in (self.b_bold, self.b_ital, self.b_color):
            fb.addWidget(b)
        self.keep_orig = QCheckBox("Giữ font gốc của dòng khi sửa")
        self.keep_orig.setToolTip("Bỏ chọn: dòng được sửa sẽ dùng font đang chọn (mặc định Times New Roman)")
        self.keep_orig.setChecked(False)
        fb.addSeparator()
        fb.addWidget(self.keep_orig)
        fb.addSeparator()
        self.a_apply = self._act("✔ Xong", lambda: self.view.close_editor(True), None, "Ghi chữ vào trang (Ctrl+Enter)")
        self.a_cancel = self._act("✖ Huỷ", lambda: self.view.close_editor(False), None, "Huỷ sửa (Esc)")
        fb.addAction(self.a_apply)
        fb.addAction(self.a_cancel)

        self.fill_fonts()
        self.font_box.currentTextChanged.connect(lambda _: self.view.restyle_editor())
        self.size_box.currentTextChanged.connect(lambda _: self.view.restyle_editor())
        self.b_bold.toggled.connect(lambda _: self.view.restyle_editor())
        self.b_ital.toggled.connect(lambda _: self.view.restyle_editor())

        # menu chuột phải
        m = self.menuBar()
        fm_ = m.addMenu("&Tệp")
        fm_.addAction(self.a_open)
        fm_.addAction(self.a_save)
        fm_.addAction(self.a_convert)
        fm_.addAction(self.a_split)
        fm_.addAction(self.a_merge)
        fm_.addSeparator()
        fm_.addAction(self._act("Thoát", self.close, "Ctrl+Q"))
        em = m.addMenu("&Sửa")
        for a in (self.a_undo, self.a_redo, None, self.a_mode_edit, self.a_mode_add, self.a_mode_erase):
            em.addSeparator() if a is None else em.addAction(a)
        vm = m.addMenu("&Xem")
        vm.addAction(self._act("Phóng to", lambda: self.zoom_step(1), "Ctrl++"))
        vm.addAction(self._act("Thu nhỏ", lambda: self.zoom_step(-1), "Ctrl+-"))
        vm.addAction(self._act("Trang trước", lambda: self.go_page(self.cur - 1), "PgUp"))
        vm.addAction(self._act("Trang sau", lambda: self.go_page(self.cur + 1), "PgDown"))
        hm = m.addMenu("&Trợ giúp")
        hm.addAction(self._act("Hướng dẫn", self.show_help, "F1"))

    def _build_thumbs(self):
        self.thumbs = QListWidget()
        self.thumbs.setViewMode(QListWidget.IconMode)
        self.thumbs.setFlow(QListWidget.TopToBottom)
        self.thumbs.setWrapping(False)
        self.thumbs.setIconSize(QSize(120, 170))
        self.thumbs.setSpacing(6)
        self.thumbs.setMovement(QListWidget.Static)
        self.thumbs.setFixedWidth(165)
        self.thumbs.currentRowChanged.connect(lambda r: r >= 0 and self.go_page(r))
        dock = QDockWidget("Các trang", self)
        dock.setWidget(self.thumbs)
        dock.setFeatures(QDockWidget.DockWidgetMovable | QDockWidget.DockWidgetClosable)
        self.addDockWidget(Qt.LeftDockWidgetArea, dock)
        self._thumb_queue = []
        self._thumb_timer = QTimer(self, interval=0, timeout=self._thumb_tick)

    def fill_fonts(self, *_):
        cur = self.font_box.currentText() or self.fm.default_family()
        fams = sorted(f for f, e in self.fm.families.items() if e.get("vn") or not self.vn_only.isChecked())
        self.font_box.blockSignals(True)
        self.font_box.clear()
        self.font_box.addItems(fams)
        comp = QCompleter(fams, self.font_box)
        comp.setCaseSensitivity(Qt.CaseInsensitive)
        comp.setFilterMode(Qt.MatchContains)
        self.font_box.setCompleter(comp)
        i = self.font_box.findText(cur)
        if i < 0:
            i = self.font_box.findText(self.fm.default_family() or "")
        self.font_box.setCurrentIndex(max(i, 0))
        self.font_box.blockSignals(False)

    # ------------------------------------------------------------------ style
    def cur_family(self):
        t = self.font_box.currentText().strip()
        return t if t in self.fm.families else self.fm.default_family()

    def cur_size(self):
        try:
            v = float(self.size_box.currentText().replace(",", ".").strip())
            return min(max(v, 2), 400)
        except ValueError:
            return 13.0

    def cur_bold(self):
        return self.b_bold.isChecked()

    def cur_italic(self):
        return self.b_ital.isChecked()

    def set_color_btn(self):
        c = QColor.fromRgbF(*self.cur_color)
        self.b_color.setStyleSheet("QToolButton{border-bottom:4px solid %s;}" % c.name())

    def pick_color(self):
        c = QColorDialog.getColor(QColor.fromRgbF(*self.cur_color), self, "Chọn màu chữ")
        if c.isValid():
            self.cur_color = (c.redF(), c.greenF(), c.blueF())
            self.set_color_btn()
            self.view.restyle_editor()

    def load_style_from_line(self, ln):
        widgets = (self.font_box, self.size_box, self.b_bold, self.b_ital)
        for w in widgets:
            w.blockSignals(True)
        if self.keep_orig.isChecked():
            fam = core.clean_font_name(ln.font)
            if fam in self.fm.families:
                self.font_box.setCurrentText(fam)
        else:
            # mặc định Times New Roman
            d = core.DEFAULT_FAMILY if core.DEFAULT_FAMILY in self.fm.families else self.fm.default_family()
            if self.font_box.findText(d) >= 0:
                self.font_box.setCurrentText(d)
        s = ln.size
        self.size_box.setCurrentText(str(int(s)) if s == int(s) else str(s))
        self.b_bold.setChecked(ln.bold)
        self.b_ital.setChecked(ln.italic)
        self.cur_color = ln.color
        self.set_color_btn()
        for w in widgets:
            w.blockSignals(False)

    # ------------------------------------------------------------------ file
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        ps = [u.toLocalFile() for u in e.mimeData().urls()]
        ps = [p for p in ps if p.lower().endswith((".pdf",) + core.IMAGE_EXT + core.OFFICE_EXT)]
        if ps and self.confirm_discard():
            self.open_file(ps if len(ps) > 1 else ps[0])

    def open_dialog(self):
        if not self.confirm_discard():
            return
        # mở 1 hay NHIỀU file cùng lúc (Ctrl + bấm); nhiều file -> ghép thành 1 theo thứ tự đã chọn
        ps = pick_files_ordered(
            self, "Mở file để sửa (Ctrl + bấm để mở nhiều file cùng lúc – chọn trước đứng trước)", self.last_dir,
            "File hỗ trợ (*.pdf *.jpg *.jpeg *.png *.tif *.tiff *.bmp *.gif *.webp *.jfif "
            "*.doc *.docx *.rtf *.odt *.xls *.xlsx *.ods);;PDF (*.pdf);;"
            "Ảnh scan (*.jpg *.jpeg *.png *.tif *.tiff *.bmp *.gif *.webp *.jfif);;"
            "Word / Excel (*.doc *.docx *.rtf *.odt *.xls *.xlsx *.ods);;Tất cả (*.*)")
        if ps:
            self.open_file(ps if len(ps) > 1 else ps[0])

    def open_file(self, path):
        try:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                pdf = core.PdfDocument(path)
            finally:
                QApplication.restoreOverrideCursor()
            if pdf.needs_pass():
                pw, ok = QInputDialog.getText(self, "Mật khẩu", "File PDF có mật khẩu. Nhập mật khẩu:", echo=2)
                if not ok or not pdf.authenticate(pw):
                    QMessageBox.warning(self, APP_TITLE, "Sai mật khẩu hoặc đã huỷ.")
                    return
        except Exception as ex:
            QMessageBox.critical(self, APP_TITLE, "Không mở được file:\n%s" % ex)
            return
        self.view.close_editor(False)
        self.pdf = pdf
        if isinstance(path, (list, tuple)):
            path = pdf.path
        self.last_dir = os.path.dirname(path)
        self.cur = 0
        self.page_spin.blockSignals(True)
        self.page_spin.setMaximum(pdf.page_count())
        self.page_spin.setValue(1)
        self.page_spin.blockSignals(False)
        self.page_total.setText(" / %d " % pdf.page_count())
        self.fit_width(render=False)
        self.render_page()
        self.build_thumbs()
        self.update_title()
        self.update_actions()
        no_text = all(not pdf.doc[i].get_text("words") for i in range(min(3, pdf.page_count())))
        msg = "Đã mở: %s – bấm vào dòng chữ để sửa." % os.path.basename(path)
        srcs = getattr(pdf, "sources", [])
        if len(srcs) > 1:
            msg = ("Đã mở %d file, ghép liền theo thứ tự đã chọn (%s) – cuộn để đọc, bấm vào chữ để sửa; "
                   "Lưu để ra 1 file gộp." % (len(srcs), ", ".join(os.path.basename(x) for x in srcs[:4])
                                               + (", ..." if len(srcs) > 4 else "")))
        if no_text:
            # bản SCAN (ảnh): vẫn sửa trực tiếp – bấm vào dòng chữ, phần mềm tự nhận dạng chữ trên ảnh
            msg = ("Bản SCAN (ảnh): bấm vào dòng chữ để sửa trực tiếp – phần mềm tự nhận dạng chữ tiếng Việt "
                   "(lần đầu mỗi trang chờ vài giây).")
        if pdf.has_digital_signature():
            QMessageBox.information(self, APP_TITLE,
                                    "File có CHỮ KÝ SỐ. Hình chữ ký / con dấu vẫn giữ nguyên vị trí, "
                                    "nhưng sau khi sửa nội dung thì chữ ký số sẽ không còn hiệu lực xác thực.")
        self.status(msg)

    def confirm_discard(self):
        if self.view.editor is not None:
            self.view.close_editor(True)
        if self.pdf and self.pdf.modified:
            r = QMessageBox.question(self, APP_TITLE, "File đã được sửa nhưng chưa lưu. Lưu lại không?",
                                     QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
            if r == QMessageBox.Cancel:
                return False
            if r == QMessageBox.Save:
                return self.save_dialog()
        return True

    def closeEvent(self, e):
        if self.confirm_discard():
            e.accept()
        else:
            e.ignore()

    def save_dialog(self):
        if not self.pdf:
            return False
        self.view.close_editor(True)
        dlg = SaveDialog(self)
        if dlg.exec_() != QDialog.Accepted:
            return False
        (key, label, desc, ext), dpi, open_after = dlg.choice()
        base = os.path.splitext(os.path.basename(self.pdf.path))[0]
        sugg = os.path.join(self.last_dir, base + "_da_sua" + ext)
        filt = {".pdf": "PDF (*.pdf)", ".docx": "Word (*.docx)", ".xlsx": "Excel (*.xlsx)", ".png": "Ảnh PNG (*.png)",
                ".jpg": "Ảnh JPG (*.jpg)", ".txt": "Văn bản (*.txt)"}[ext]
        out, _ = QFileDialog.getSaveFileName(self, "Lưu thành", sugg, filt)
        if not out:
            return False
        if not out.lower().endswith(ext):
            out += ext
        pdf = self.pdf

        def job(progress):
            if key == "pdf":
                pdf.save_pdf(out)
                return [out]
            if key == "docx_layout":
                return [pdf.save_docx_layout(out, dpi, progress)]
            if key == "docx_image":
                return [pdf.save_docx_image(out, dpi, progress)]
            if key == "xlsx":
                return [pdf.save_xlsx(out, dpi, progress)]
            if key == "docx_flow":
                pdf.save_docx_flow(out, progress)
                return [out]
            if key in ("png", "jpg"):
                return pdf.save_images(out, dpi, key, progress)
            if key == "txt":
                pdf.save_txt(out)
                return [out]

        prog = QProgressDialog("Đang lưu: %s ..." % label, None, 0, 0, self)
        prog.setWindowTitle(APP_TITLE)
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(300)
        result = {}

        def on_prog(a, b):
            prog.setMaximum(b)
            prog.setValue(a)

        def on_done(r, err):
            result["r"], result["err"] = r, err
            prog.close()

        w = Worker(job)
        w.prog.connect(on_prog)
        w.done.connect(on_done)
        w.start()
        while w.isRunning():
            QApplication.processEvents()
            w.wait(30)
        QApplication.processEvents()
        if result.get("err"):
            QMessageBox.critical(self, APP_TITLE, "Lưu thất bại:\n" + result["err"][-1500:])
            return False
        files = result.get("r") or [out]
        if key == "pdf":
            pdf.modified = False
            self.update_title()
        self.last_dir = os.path.dirname(out)
        self.status("Đã lưu: %s%s" % (files[0], (" (+%d file)" % (len(files) - 1)) if len(files) > 1 else ""))
        if open_after:
            try:
                if sys.platform.startswith("win"):
                    os.startfile(files[0])
                else:
                    import subprocess
                    subprocess.Popen(["xdg-open", files[0]])
            except Exception:
                pass
        if key != "pdf":
            pdf.modified = False
            self.update_title()
        return True

    def convert_dialog(self):
        ConvertDialog(self).exec_()

    def split_dialog(self):
        SplitDialog(self).exec_()

    def merge_dialog(self):
        MergeDialog(self).exec_()

    # ------------------------------------------------------------------ trang
    def page_rect(self):
        return self.pdf.doc[self.cur].rect

    def render_page(self):
        """Vẽ lại: mọi trang xếp liên tục (cuộn đọc cả văn bản); chỉ trang đang thấy mới được vẽ."""
        if not self.pdf:
            return
        v = self.view
        v.close_editor(commit=False) if v.editor is not None else None
        sb = v.verticalScrollBar()
        keep = sb.value()
        new = v.ensure_layout(self.pdf)
        v.set_zoom(self.zoom)
        if new:
            v.scroll_to_page(self.cur)
        else:
            sb.setValue(keep)
        v.invalidate()
        v.render_visible()
        self.page_lbl.setText("Trang %d/%d  |  %d%%" % (self.cur + 1, self.pdf.page_count(), round(self.zoom / (96 / 72) * 100)))

    def go_page(self, i):
        if not self.pdf or not (0 <= i < self.pdf.page_count()):
            return False
        self.view.close_editor(True)
        self.set_cur_silent(i)
        if not self.view.conts:
            self.render_page()
        self.view.scroll_to_page(i)       # cuộn tới trang đó (các trang vẫn liền nhau)
        return True

    def set_cur_silent(self, i):
        """Đổi trang hiện hành (đang đọc / đang sửa) mà không vẽ lại."""
        if not self.pdf or not (0 <= i < self.pdf.page_count()):
            return
        self.cur = i
        self.page_spin.blockSignals(True)
        self.page_spin.setValue(i + 1)
        self.page_spin.blockSignals(False)
        self.thumbs.blockSignals(True)
        self.thumbs.setCurrentRow(i)
        self.thumbs.blockSignals(False)
        if self.view.hover is not None:
            self.view.hover.hide()
        self.page_lbl.setText("Trang %d/%d  |  %d%%" % (i + 1, self.pdf.page_count(), round(self.zoom / (96 / 72) * 100)))

    def fit_width(self, render=True):
        if not self.pdf:
            return
        vw = max(200, self.view.viewport().width() - 40)
        self.zoom = min(vw / self.page_rect().width, 96 / 72 * 1.5)
        self.zoom_box.setCurrentText("%d%%" % round(self.zoom / (96 / 72) * 100))
        if render:
            self.render_page()

    def zoom_from_box(self):
        t = self.zoom_box.currentText().strip()
        if t.startswith("Vừa"):
            return self.fit_width()
        try:
            v = float(t.replace("%", "").replace(",", "."))
        except ValueError:
            return
        self.set_zoom_pct(v)

    def set_zoom_pct(self, v):
        v = min(max(v, 20), 500)
        self.zoom = v / 100 * 96 / 72
        self.zoom_box.setCurrentText("%d%%" % round(v))
        self.view.set_zoom(self.zoom)
        self._rerender.start()

    def zoom_step(self, d):
        pct = self.zoom / (96 / 72) * 100
        self.set_zoom_pct(pct * (1.15 if d > 0 else 1 / 1.15))

    def build_thumbs(self):
        self.thumbs.blockSignals(True)
        self.thumbs.clear()
        for i in range(self.pdf.page_count()):
            it = QListWidgetItem("Trang %d" % (i + 1))
            it.setTextAlignment(Qt.AlignHCenter)
            self.thumbs.addItem(it)
        self.thumbs.setCurrentRow(0)
        self.thumbs.blockSignals(False)
        self._thumb_queue = list(range(self.pdf.page_count()))
        self._thumb_timer.start()

    def _thumb_tick(self):
        if not self._thumb_queue or not self.pdf:
            self._thumb_timer.stop()
            return
        i = self._thumb_queue.pop(0)
        self.update_thumb(i)

    def update_thumb(self, i):
        if not self.pdf or i >= self.thumbs.count():
            return
        page = self.pdf.doc[i]
        s = 120 / max(page.rect.width, 1)
        pm = page.get_pixmap(matrix=fitz.Matrix(s, s), alpha=False)
        self.thumbs.item(i).setIcon(QIcon(QPixmap.fromImage(pix_to_qimage(pm))))

    # ------------------------------------------------------------------ sửa
    def set_mode(self, m):
        self.view.close_editor(True)
        self.mode = m
        tips = {MODE_EDIT: "SỬA CHỮ: rê chuột lên dòng chữ (hiện khung xanh) rồi bấm để sửa.",
                MODE_ADD: "THÊM CHỮ: bấm vào chỗ trống trên trang để gõ chữ mới (font/cỡ chữ theo thanh định dạng).",
                MODE_ERASE: "TẨY: kéo chuột khoanh vùng → chọn 'Xoá hẳn' (chữ, con dấu trên bản scan), 'Phủ trắng' hoặc 'Xoá vùng đã chọn' (xoá sạch mọi thứ trong vùng)."}
        self.status(tips[m])

    def editing_changed(self, on):
        self.a_apply.setEnabled(on)
        self.a_cancel.setEnabled(on)

    def apply_edit(self, ctx, text):
        if not ctx or not self.pdf:
            return
        try:
            text = text.replace("\r", "").rstrip("\n")
            # chữ gõ bằng Unikey bảng mã TCVN3 / "Unicode tổ hợp" -> Unicode dựng sẵn (hiện đúng tiếng Việt)
            try:
                import legacy
                if legacy.looks_tcvn3(text, 1):
                    text = legacy.tcvn3(text)
                text = legacy.nfc(text)
            except Exception:
                pass
            args = (self.fm, self.cur_family(), self.cur_size(), self.cur_color, self.cur_bold(), self.cur_italic())
            msg = ""
            if ctx[0] == "para":
                _, para, orig = ctx
                # bấm vào rồi bấm ra mà không đổi gì -> không ghi lại (giữ nguyên chữ gốc)
                if text == orig and self.cur_style() == self.view.opened_style:
                    return
                info = self.pdf.replace_para(self.cur, para, text, *args)
                if info["rows"] > len(para["lines"]):
                    msg = "Đã tự xuống dòng thành %d dòng" % info["rows"]
                if info["size"] < self.cur_size() - 0.01:
                    msg += ("; " if msg else "") + ("đã thu chữ còn %.1f pt để không đè lên dòng / đường kẻ bên dưới"
                                                    % info["size"])
            elif ctx[0] == "line":
                ln = ctx[1]
                if text == ln.text and self.cur_style() == self.view.opened_style:
                    return
                self.pdf.replace_line(self.cur, ln, text, *args)
            else:
                x, top = ctx[1], ctx[2]
                if not text.strip():
                    return
                self.pdf.add_text(self.cur, x, top, text, *args, width=ctx[3] if len(ctx) > 3 else None)
        except Exception as ex:
            QMessageBox.critical(self, APP_TITLE, "Không ghi được chữ:\n%s" % ex)
            return
        self.after_change()
        if msg:
            self.status(msg + ".")

    def cur_style(self):
        return (self.cur_family(), self.cur_size(), self.cur_bold(), self.cur_italic(), tuple(self.cur_color))

    def erase_area(self, r, gpos):
        m = QMenu(self)
        a1 = m.addAction("Xoá HẲN nội dung trong vùng (chữ, con dấu, chữ ký trên bản scan – giữ khung bảng, đường kẻ)")
        a2 = m.addAction("Phủ trắng toàn bộ vùng (chỉ che lên trên, nội dung cũ vẫn còn trong file)")
        a3 = m.addAction("XOÁ VÙNG ĐÃ CHỌN (xoá sạch mọi thứ: chữ, hình, con dấu, đường kẻ, khung bảng)")
        m.addSeparator()
        m.addAction("Huỷ")
        a = m.exec_(gpos)
        rect = (r.left(), r.top(), r.right(), r.bottom())
        if a is a1:
            self.pdf.erase_text_in_rect(self.cur, rect)
        elif a is a2:
            self.pdf.whiteout_rect(self.cur, rect)
        elif a is a3:
            self.pdf.erase_all_in_rect(self.cur, rect)
        else:
            return
        self.after_change()

    def after_change(self):
        self.render_page()
        self.update_thumb(self.cur)
        self.update_title()
        self.update_actions()

    def undo(self):
        self.view.close_editor(False)
        if self.pdf and self.pdf.undo():
            self.after_change()
            self.status("Đã hoàn tác.")

    def redo(self):
        self.view.close_editor(False)
        if self.pdf and self.pdf.redo():
            self.after_change()
            self.status("Đã làm lại.")

    # ------------------------------------------------------------------ khác
    def update_actions(self):
        has = self.pdf is not None
        self.a_save.setEnabled(has)
        self.a_undo.setEnabled(has and bool(self.pdf.undo_stack))
        self.a_redo.setEnabled(has and bool(self.pdf.redo_stack))
        self.editing_changed(self.view.editor is not None)

    def update_title(self):
        if self.pdf:
            self.setWindowTitle("%s – %s%s" % (MAIN_TITLE, "* " if self.pdf.modified else "",
                                               os.path.basename(self.pdf.path)))
        else:
            self.setWindowTitle(MAIN_TITLE)

    def status(self, msg):
        self.statusBar().showMessage(msg)

    def show_help(self):
        QMessageBox.information(self, "Hướng dẫn", (
            "<b>%s %s</b> – chạy hoàn toàn offline.<br><br>"
            "<b>1. Sửa chữ có sẵn (F2):</b> rê chuột lên dòng chữ (khung xanh) → bấm → gõ như Word. "
            "Enter để xuống dòng, <b>Ctrl+Enter</b> hoặc bấm ra ngoài để ghi, Esc để huỷ. "
            "Xoá hết chữ trong ô rồi bấm ra ngoài = xoá dòng.<br>"
            "<b>2. Thêm chữ (F3):</b> bấm vào chỗ trống để gõ chữ mới.<br>"
            "<b>3. Tẩy (F4):</b> kéo chuột khoanh vùng rồi chọn: <i>Xoá hẳn</i> (mất hẳn khỏi file: chữ, và cả con dấu, "
            "chữ ký, vết bẩn trên bản scan – vẫn giữ khung bảng, đường kẻ); <i>Phủ trắng</i> (chỉ che lên trên); "
            "<i>Xoá vùng đã chọn</i> (xoá sạch mọi thứ trong vùng, kể cả đường kẻ và khung bảng).<br>"
            "<b>4. Font / cỡ chữ:</b> chọn trên thanh định dạng – mặc định Times New Roman. "
            "Đổi font/cỡ khi ô soạn đang mở sẽ áp dụng ngay cho dòng đó.<br>"
            "<b>5. Lưu (Ctrl+S):</b> chọn định dạng PDF, Word, ảnh hoặc TXT.<br><br>"
            "Phần mềm chỉ thay đúng dòng chữ được sửa nên bảng, khung, chữ ký, con dấu "
            "giữ nguyên vị trí như file gốc." % (APP_TITLE, VERSION)))


def main():
    if len(sys.argv) > 2 and sys.argv[1] == "--selftest":
        try:
            import selftest
            return selftest.run(sys.argv[2])
        except BaseException:
            msg = "SELFTEST FAIL\n" + traceback.format_exc()
            try:
                print(msg)
            except Exception:
                pass
            os.makedirs(sys.argv[2], exist_ok=True)
            with open(os.path.join(sys.argv[2], "selftest.log"), "a", encoding="utf-8") as f:
                f.write("\n" + msg)
            return 1
    if hasattr(Qt, "AA_EnableHighDpiScaling"):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    if hasattr(Qt, "AA_UseHighDpiPixmaps"):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    import minhcell_unlock; minhcell_unlock.require("SuaPDF")  # khóa mã kích hoạt
    app.setApplicationName(APP_TITLE)

    def _excepthook(et, ev, tb):
        # PyQt5 mặc định TẮT cả ứng dụng khi có lỗi chưa bắt -> chỉ báo lỗi, ứng dụng vẫn chạy
        msg = "".join(traceback.format_exception(et, ev, tb))
        try:
            with open(os.path.join(core.app_data_dir(), "loi.log"), "a", encoding="utf-8") as f:
                f.write(msg + "\n")
        except Exception:
            pass
        try:
            QMessageBox.warning(None, APP_TITLE, "Có lỗi xảy ra (ứng dụng vẫn chạy tiếp):\n%s: %s" % (et.__name__, ev))
        except Exception:
            pass
    sys.excepthook = _excepthook
    app.setStyle("Fusion")
    f = app.font()
    f.setPointSize(10)
    app.setFont(f)
    splash = QProgressDialog("Đang nạp danh sách font (chỉ lâu ở lần chạy đầu)...", None, 0, 0)
    splash.setWindowTitle(APP_TITLE)
    splash.setMinimumDuration(0)
    splash.show()
    app.processEvents()

    def prog(i, n):
        splash.setMaximum(n)
        splash.setValue(i)
        app.processEvents()

    try:
        fonts = core.scan_fonts(prog)
    except Exception:
        fonts = {}
    splash.close()
    if not fonts:
        QMessageBox.critical(None, APP_TITLE, "Không tìm thấy font nào trên máy (thư mục Windows\\Fonts).")
        return 1
    w = MainWindow(fonts)
    w.show()
    if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]):
        w.open_file(sys.argv[1])
    return app.exec_()


if __name__ == "__main__":
    import multiprocessing
    multiprocessing.freeze_support()     # bắt buộc cho file .exe khi nhận dạng chữ song song nhiều nhân
    sys.exit(main())
