from PySide6.QtCore import QRectF, Qt, QTimer
from PySide6.QtGui import QColor, QIcon, QPainter, QPen, QPixmap
from PySide6.QtWidgets import QPushButton


class OfferButton(QPushButton):
    """Show activity on the button while its page's offer is being written."""

    def __init__(self, text: str):
        super().__init__(text)
        self._angle = 0
        self._timer = QTimer(self)
        self._timer.setInterval(60)
        self._timer.timeout.connect(self._draw_spinner)

    def _draw_spinner(self):
        size = self.iconSize().height()
        ratio = self.devicePixelRatioF()
        frame = QPixmap(round(size * ratio), round(size * ratio))
        frame.setDevicePixelRatio(ratio)
        frame.fill(Qt.transparent)
        painter = QPainter(frame)
        painter.setRenderHint(QPainter.Antialiasing)
        color = QColor("white") if self.objectName() == "PrimaryButton" else self.palette().buttonText().color()
        painter.setPen(QPen(color, 2, Qt.SolidLine, Qt.RoundCap))
        painter.drawArc(QRectF(2, 2, size - 4, size - 4), -self._angle * 16, 270 * 16)
        painter.end()
        icon = QIcon(frame)
        icon.addPixmap(frame, QIcon.Disabled)
        self.setIcon(icon)
        self._angle = (self._angle + 24) % 360

    def run(self, page, work, on_success, on_error):
        if not self.isEnabled() or self._timer.isActive():
            return
        page.setEnabled(False)
        self._draw_spinner()
        self._timer.start()

        def finish(callback, result):
            self._timer.stop()
            self.setIcon(QIcon())
            page.setEnabled(True)
            callback(result)

        try:
            page.owner.run_background(
                work, lambda result: finish(on_success, result), lambda exc: finish(on_error, exc)
            )
        except Exception as exc:
            finish(on_error, exc)
