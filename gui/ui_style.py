from __future__ import annotations


def ui_scale(width: int, height: int) -> float:
    # Qt already maps logical pixels to the monitor's DPI.
    return 0.95 if width < 1000 or height < 640 else 1.0


def fit_window(window, width: int, height: int) -> None:
    from PySide6.QtGui import QCursor, QGuiApplication

    parent = window.parentWidget()
    screen = parent.screen() if parent else QGuiApplication.screenAt(QCursor.pos())
    available = (screen or window.screen()).availableGeometry()
    window.resize(min(width, max(1, available.width() - 32)),
                  min(height, max(1, available.height() - 64)))
    center = parent.frameGeometry().center() if parent else available.center()
    x = center.x() - window.width() // 2
    y = center.y() - window.height() // 2
    window.move(max(available.left(), min(x, available.right() - window.width() - 12)),
                max(available.top(), min(y, available.bottom() - window.height() - 40)))


def stylesheet(scale: float) -> str:
    def px(value: int) -> int:
        return max(1, int(value * scale))

    return f"""
        QMainWindow {{ background: #F4F6F8; }}
        #ContentScroll {{ background: #F4F6F8; border: none; }}
        #SidebarScroll {{ background: #15171B; border: none; }}
        #Sidebar {{ background: #15171B; color: #FFFFFF; }}
        #Content {{ background: #F4F6F8; }}
        #Brand {{ color: #FFFFFF; font-size: {px(22)}px; font-weight: 800; letter-spacing: 1px; }}
        #SideTitle {{ color: #FFFFFF; font-size: {px(16)}px; font-weight: 600; }}
        #SideSubtitle {{ color: #B8C0CC; font-size: {px(11)}px; line-height: 1.25; }}
        #SidebarSectionTitle {{ color: #FFFFFF; font-size: {px(13)}px; font-weight: 800; margin-top: {px(2)}px; }}
        #SidebarFormLabel {{ color: #B8C0CC; font-size: {px(10)}px; font-weight: 700; }}
        #SidebarHint {{ color: #8A94A6; font-size: {px(9)}px; }}
        #SidebarFooter {{ color: #667085; font-size: {px(9)}px; }}
        #SidebarInput {{
            background-color: #20242B;
            color: #FFFFFF;
            border: 1px solid #343A46;
            border-radius: {px(8)}px;
            padding: 0 {px(8)}px;
            min-height: {px(26)}px;
            max-height: {px(28)}px;
            font-size: {px(10)}px;
        }}
        #SidebarInput:focus {{ border: 1px solid #D71920; }}
        #SidebarButton {{ background: #D71920; color: white; border: 1px solid #D71920; border-radius: {px(9)}px; min-height: {px(28)}px; max-height: {px(30)}px; font-size: {px(10)}px; }}
        #SidebarButton:hover {{ background: #B9151B; }}
        #Badge {{ background: #2A3039; color: white; border: 1px solid #414852; border-radius: {px(5)}px; padding: {px(5)}px {px(10)}px; font-weight: 600; font-size: {px(12)}px; }}
        #Badge:hover {{ background: #383F4A; }}

        QRadioButton#SidebarRadio {{
            color: #E5E7EB;
            font-size: {px(11)}px;
            spacing: {px(5)}px;
            padding: {px(1)}px 0;
        }}
        QRadioButton#SidebarRadio:disabled {{
            color: #98A2B3;
        }}
        QRadioButton#SidebarRadio::indicator {{
            width: {px(13)}px;
            height: {px(13)}px;
        }}
        QRadioButton#SidebarRadio::indicator:unchecked {{
            border: 1px solid #4B5563;
            border-radius: {px(7)}px;
            background: #15171B;
        }}
        QRadioButton#SidebarRadio::indicator:checked {{
            border: 1px solid #2E90FA;
            border-radius: {px(7)}px;
            background: #2E90FA;
        }}
        QScrollBar:vertical {{
            background: transparent;
            width: {px(7)}px;
            margin: 0;
        }}
        QScrollBar::handle:vertical {{
            background: #3B4250;
            border-radius: {px(3)}px;
            min-height: {px(24)}px;
        }}
        QScrollBar::add-line:vertical,
        QScrollBar::sub-line:vertical {{
            height: 0;
            background: transparent;
        }}
        QScrollBar::add-page:vertical,
        QScrollBar::sub-page:vertical {{
            background: transparent;
        }}
        #PageTitle {{ color: #171A1F; font-size: {px(28)}px; font-weight: 800; }}
        #PageSubtitle {{ color: #667085; font-size: {px(13)}px; }}
        #Card {{ background: #FFFFFF; border: 1px solid #DDE2E9; border-radius: {px(10)}px; }}
        #CardTitle {{ color: #171A1F; font-size: {px(15)}px; font-weight: 800; }}
        #FormLabel {{ color: #344054; font-weight: 700; font-size: {px(12)}px; }}
        QLineEdit, QComboBox, QDoubleSpinBox, QTextEdit {{
            background-color: #FFFFFF;
            color: #101828;
            border: 1px solid #BFC8D3;
            border-radius: {px(5)}px;
            padding: 0 {px(8)}px;
            min-height: {px(29)}px;
            font-size: {px(13)}px;
            selection-background-color: #D71920;
        }}
        QLineEdit:focus, QComboBox:focus, QDoubleSpinBox:focus, QTextEdit:focus {{ border: 1px solid #D71920; }}
        QTextEdit {{ min-height: {px(150)}px; padding: {px(12)}px {px(14)}px; }}
        QPushButton {{ background: #FFFFFF; color: #26364A; border: 1px solid #CBD2DA; border-radius: {px(5)}px; padding: {px(6)}px {px(11)}px; font-weight: 600; font-size: {px(12)}px; }}
        QPushButton:hover {{ background: #F1F4F7; }}
        QPushButton:checked {{ background: #FCEAEC; color: #9F1020; border-color: #CA5362; }}
        QPushButton:focus {{ border-color: #A02C3B; }}
        QPushButton:disabled, #PrimaryButton:disabled {{ background: #EEF1F4; color: #697586; border: 1px solid #D4DAE1; }}
        #OfferScroll, #OfferBody {{ background: #F4F6F8; border: none; }}
        #PanelActions {{ background: transparent; border-top: 1px solid #E0E5EB; }}
        #ReviewSource {{ background: #F3F6FA; color: #394A60; border-radius: 5px; padding: 8px; }}
        QTableWidget {{ alternate-background-color: #F5F7FA; }}
        QTableWidget#ReviewTable {{ border: 1px solid #D4DAE1; gridline-color: #E4E8EE; }}
        QTableWidget#ReviewTable QHeaderView::section {{ background: #F0F3F7; color: #344054; padding: 3px 5px; border: 0; border-right: 1px solid #DDE2E9; }}
        #PrimaryButton {{ background: #D71920; color: white; border: 1px solid #D71920; }}
        #PrimaryButton:hover {{ background: #B9151B; }}
        #GhostButton {{ background: #FFFFFF; color: #1D2939; border: 1px solid #D0D5DD; }}
        #GhostButton:hover {{ border: 1px solid #D71920; color: #D71920; }}
        QLabel {{ color: #475467; font-size: {px(12)}px; }}
    """
