"""Only contact fixed GitHub endpoints and validate release tags before display."""

import json
import re

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtNetwork import QNetworkAccessManager, QNetworkRequest
from PySide6.QtWidgets import QApplication, QMessageBox

from . import __version__

LATEST = "https://github.com/intmian/quick_skill/releases/latest"
API = "https://api.github.com/repos/intmian/quick_skill/releases/latest"


def version(tag):
    if not isinstance(tag, str) or not re.fullmatch(r"v?\d{1,5}\.\d{1,5}(?:\.\d{1,5})?", tag):
        raise ValueError("版本号格式错误")
    parts = list(map(int, tag.lstrip("v").split(".")))
    return tuple((parts + [0])[:3])


class Updates:
    def __init__(self, parent):
        self.parent = parent
        self.network = QNetworkAccessManager(parent)
        self.reply = None

    def check(self, manual=True):
        if self.reply is not None:
            self.manual |= manual
            return
        self.manual = manual
        self.request(False)

    def request(self, use_page):
        self.use_page = use_page
        request = QNetworkRequest(QUrl(LATEST if use_page else API))
        request.setAttribute(
            QNetworkRequest.RedirectPolicyAttribute, QNetworkRequest.ManualRedirectPolicy
        )
        request.setRawHeader(b"User-Agent", b"quick-skill")
        request.setTransferTimeout(8000)
        self.reply = self.network.head(request) if use_page else self.network.get(request)
        self.reply.finished.connect(self.done)

    def done(self):
        reply, self.reply = self.reply, None
        reply.deleteLater()
        parent = QApplication.activeModalWidget() or self.parent
        try:
            if self.use_page:
                # Read GitHub's Location header without following an arbitrary URL.
                target = reply.attribute(QNetworkRequest.RedirectionTargetAttribute)
                if not isinstance(target, QUrl):
                    raise ValueError("未找到发布标签")
                url = QUrl(LATEST).resolved(target).toString()
                prefix = LATEST.removesuffix("latest") + "tag/"
                if not url.startswith(prefix):
                    raise ValueError("发布地址不匹配")
                tag = url[len(prefix) :]
            else:
                status = reply.attribute(QNetworkRequest.HttpStatusCodeAttribute)
                if status in (403, 429):
                    self.request(True)
                    return
                tag = json.loads(bytes(reply.readAll()))["tag_name"]
            available = version(tag) > version(__version__)
        except (ValueError, KeyError, TypeError):
            if self.manual:
                if (
                    QMessageBox.question(
                        parent, "检查更新", "无法读取版本信息，是否在浏览器打开发布页？"
                    )
                    == QMessageBox.Yes
                ):
                    QDesktopServices.openUrl(QUrl(LATEST))
            return
        if available:
            if (
                QMessageBox.question(
                    parent, "发现新版本", f"Quick Skill {tag} 已发布。打开 GitHub 下载页？"
                )
                == QMessageBox.Yes
            ):
                QDesktopServices.openUrl(QUrl(LATEST))
        elif self.manual:
            QMessageBox.information(parent, "检查更新", f"当前版本 {__version__}，没有更新的正式版。")
