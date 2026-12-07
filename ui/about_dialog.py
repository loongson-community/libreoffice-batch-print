# This Source Code Form is subject to the terms of the Mozilla Public
# License, v. 2.0. If a copy of the MPL was not distributed with this
# file, You can obtain one at https://mozilla.org/MPL/2.0/.

import os
import datetime
from PySide6.QtWidgets import (
    QDialog, QVBoxLayout, QHBoxLayout, QLabel, QPushButton,
    QFrame, QWidget, QSizePolicy, QGridLayout
)
from PySide6.QtCore import Qt, QSize
from PySide6.QtGui import QIcon, QFont, QPixmap

from config.version import (
    APP_NAME, APP_VERSION,
    APP_WEBSITE, APP_COPYRIGHT_YEAR,APP_COPYRIGHT_HOLDER
)
from utils.i18n import _

LIBREOFFICE_URL = "https://www.libreoffice.org/"

# ---------------------------------------------------------------------------
# AboutDialog
# ---------------------------------------------------------------------------

class AboutDialog(QDialog):
    """关于对话框"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(_("AboutDialog", "window_title"))
        self.setObjectName("aboutDialog")
        self.setFixedSize(480, 360)
        self.setModal(True)
        self.init_ui()

    def init_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # -------- Header --------
        root.addWidget(self._build_header())

        # -------- 分隔线 --------
        root.addWidget(self._build_divider())

        # -------- Body --------
        body = QWidget()
        body_layout = QVBoxLayout(body)
        body_layout.setContentsMargins(32, 22, 32, 18)
        body_layout.setSpacing(15)

        body_layout.addWidget(self._build_description())
        body_layout.addWidget(self._build_links())
        # ---- 版权信息 ----
        copyright_year = self._get_copyright_year_str()
        copyright_label = QLabel(_("AboutDialog","copyright_format").format(year=copyright_year))
        copyright_label.setObjectName("copyrightLabel")
        body_layout.addWidget(copyright_label)
        body_layout.addStretch()

        root.addWidget(body, 1)

        # -------- 分隔线 --------
        root.addWidget(self._build_divider())

        # -------- Footer --------
        root.addWidget(self._build_footer())

    def _build_header(self) -> QWidget:
        header = QWidget()
        header.setObjectName("aboutHeader")
        header.setFixedHeight(96)

        layout = QHBoxLayout(header)
        layout.setContentsMargins(28, 18, 28, 18)
        layout.setSpacing(18)

        # ---- Logo ----
        logo = QLabel()
        logo.setFixedSize(60, 60)
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        pixmap = QPixmap(":/images/resources/logo.png")
        if not pixmap.isNull():
            logo.setPixmap(pixmap.scaled(
                60, 60,
                Qt.AspectRatioMode.KeepAspectRatio,
                Qt.TransformationMode.SmoothTransformation
            ))
        layout.addWidget(logo)

        # ---- 应用名 + 版本号 ----
        text_col = QVBoxLayout()
        text_col.setContentsMargins(0, 0, 0, 0)
        text_col.setSpacing(4)

        name_label = QLabel(_("MainWindow", "window_title"))

        version_text = _("AboutDialog", "version_format").format(version=APP_VERSION)
        version_label = QLabel(version_text)
        version_label.setObjectName("versionLabel")

        text_col.addWidget(name_label)
        text_col.addWidget(version_label)
        text_col.addStretch()

        layout.addLayout(text_col)
        layout.addStretch()

        return header

    def _build_description(self) -> QWidget:
        """简介段落。"""
        desc = QLabel(_("AboutDialog", "app_description"))
        desc.setWordWrap(True)
        return desc

    def _build_links(self) -> QWidget:
        """创建相关链接"""
        wrap = QWidget()
        layout = QVBoxLayout(wrap)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        parts = []
        if APP_WEBSITE:
            parts.append(
                f'<a href="{APP_WEBSITE}" style="color:#0078D4; '
                f'text-decoration:underline;">{_("AboutDialog", "website")}</a>'
            )
        parts.append(
            f'<a href="{LIBREOFFICE_URL}" style="color:#0078D4; '
            f'text-decoration:underline;">{_("AboutDialog", "libreoffice")}</a>'
        )

        links = QLabel(" &nbsp; &nbsp; ".join(parts))
        links.setOpenExternalLinks(True)
        layout.addWidget(links)
        return wrap

    def _build_footer(self) -> QWidget:
        footer = QWidget()
        footer.setObjectName("aboutFooter")
        footer.setFixedHeight(64)

        layout = QHBoxLayout(footer)
        layout.setContentsMargins(28, 0, 28, 0)
        layout.addStretch()

        # ---- 关闭按钮 ----
        self.btn_close = QPushButton(_("Common", "close"))
        self.btn_close.setMinimumSize(80, 30)
        self.btn_close.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_close.clicked.connect(self.accept)
        layout.addWidget(self.btn_close)
        return footer

    def _build_divider(self) -> QFrame:
        line = QFrame()
        line.setObjectName("dividerLine")
        line.setFixedHeight(1)
        return line

    def _get_copyright_year_str(self) -> str:
        """返回版权年份字符串"""
        start_year_str = APP_COPYRIGHT_YEAR   
        try:
            start_year = int(start_year_str)
        except ValueError:
            return start_year_str                     

        current_year = datetime.datetime.now().year
        if current_year <= start_year:
            return str(start_year)
        return f"{start_year}-{current_year}"