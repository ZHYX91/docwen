"""Native settings checkboxes with readable labels at narrow widths."""

import math

from PySide6.QtCore import QEvent, QSize
from PySide6.QtGui import QFontMetricsF, QTextLayout, QTextOption
from PySide6.QtWidgets import QCheckBox, QSizePolicy, QStyle, QStyleOptionButton, QWidget

from docwen_gui.styles.ui_scale import dp

from ...styles.design_tokens import Sizing
from ..check_box import CheckBox


class SettingsCheckBox(CheckBox):
    """Preserve native interaction while wrapping the painted label as needed."""

    def __init__(self, text: str, parent: QWidget | None = None) -> None:
        self._source_text = ""
        super().__init__(parent=parent)
        policy = QSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        policy.setHeightForWidth(True)
        self.setSizePolicy(policy)
        self.setText(text)

    def text(self) -> str:
        return self._source_text

    def setText(self, text: str) -> None:
        self._source_text = text
        self.setAccessibleName(text)
        self._reflow_text()

    def _lines(self, width: int) -> list[str]:
        style = self.style()
        inset = style.pixelMetric(QStyle.PixelMetric.PM_IndicatorWidth, None, self)
        inset += style.pixelMetric(QStyle.PixelMetric.PM_CheckBoxLabelSpacing, None, self) + dp(6)
        lines: list[str] = []
        for paragraph in self._source_text.split("\n"):
            layout = QTextLayout(paragraph, self.font())
            option = QTextOption()
            option.setWrapMode(QTextOption.WrapMode.WrapAtWordBoundaryOrAnywhere)
            layout.setTextOption(option)
            encoded = paragraph.encode("utf-16-le")
            layout.beginLayout()
            while (line := layout.createLine()).isValid():
                line.setLineWidth(max(1, width - inset))
                start, end = line.textStart(), line.textStart() + line.textLength()
                lines.append(encoded[start * 2 : end * 2].decode("utf-16-le").rstrip())
            layout.endLayout()
            if not paragraph:
                lines.append("")
        return lines

    def heightForWidth(self, width: int) -> int:
        metrics = self.fontMetrics()
        height = metrics.height() + (max(1, len(self._lines(width))) - 1) * metrics.lineSpacing()
        option = QStyleOptionButton()
        self.initStyleOption(option)
        size = self.style().sizeFromContents(QStyle.ContentsType.CT_CheckBox, option, QSize(0, height), self)
        return max(dp(Sizing.CONTROL_HEIGHT), size.height())

    def minimumSizeHint(self) -> QSize:
        return QSize(0, dp(Sizing.CONTROL_HEIGHT))

    def sizeHint(self) -> QSize:
        # Geometry must depend on the original label, never the last narrow paint.
        option = QStyleOptionButton()
        self.initStyleOption(option)
        option.text = self._source_text
        metrics = self.fontMetrics()
        float_metrics = QFontMetricsF(self.font())
        paragraphs = self._source_text.split("\n")
        size = QSize(
            math.ceil(max((float_metrics.horizontalAdvance(line) for line in paragraphs), default=0.0)),
            metrics.height() + (len(paragraphs) - 1) * metrics.lineSpacing(),
        )
        size = self.style().sizeFromContents(QStyle.ContentsType.CT_CheckBox, option, size, self)
        # Match the additional text inset used by _lines(), so a natural-width
        # checkbox does not wrap its last word despite having enough row space.
        return QSize(size.width() + dp(6), max(dp(Sizing.CONTROL_HEIGHT), size.height()))

    def _reflow_text(self) -> None:
        rendered = "\n".join(self._lines(self.width()))
        if QCheckBox.text(self) != rendered:
            super().setText(rendered)
            self.updateGeometry()
        # Nested form/card layouts may keep a spanning row at its natural
        # one-line height even when heightForWidth reports wrapped content.
        # Keep the minimum in sync, including shrinking again after widening.
        minimum_height = self.heightForWidth(self.width())
        if self.minimumHeight() != minimum_height:
            self.setMinimumHeight(minimum_height)
            self.updateGeometry()

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        self._reflow_text()

    def changeEvent(self, event) -> None:
        super().changeEvent(event)
        if event.type() in {QEvent.Type.FontChange, QEvent.Type.StyleChange}:
            self._reflow_text()
