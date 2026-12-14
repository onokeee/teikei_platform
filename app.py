"""PC定型業務ゼロ化プロジェクト ポータル（Flask + SQLite）。アプリ本体はこの1ファイル。設定は config.py、ユーザーID照会は ldap_auth.py"""
import csv
import hashlib
import hmac
import io
import json
import logging
import mimetypes
import os
import re
import secrets
import smtplib
import ssl
import sys
import threading
import time
import unicodedata
import contextvars
import zipfile
from collections import Counter, OrderedDict, defaultdict
from contextlib import contextmanager
from datetime import datetime, timedelta
from decimal import ROUND_HALF_UP, Decimal
from email.header import Header
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from types import SimpleNamespace as _NS

from flask import Blueprint, Flask, Request, Response, abort, current_app, flash, g, has_request_context, jsonify, redirect, render_template, request, session, url_for
from flask_sqlalchemy import SQLAlchemy
from jinja2 import DictLoader
from markupsafe import Markup

import config as _config
import ldap_auth

log = logging.getLogger(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

C = sys.modules[__name__]  # 旧モジュール名の別名


# ===== 設定（config.py の読み込み） =====
class _Conf:
    def get(self, name, default=None):
        value = getattr(_config, name, default)
        return default if value is None else value

    def override(self, name, value):
        setattr(_config, name, value)  # ldap_auth も同じ config を見る

conf = _Conf()


# ===== 選択肢・係数・しきい値（アンケート設計書に準拠） =====
SEP = "|"


def split_list(value):
    if not value:
        return []
    return [v for v in str(value).split(SEP) if v]

def join_list(values):
    return SEP.join([v for v in values if v])

# ---- B 登録する業務（1業務ごと） ----
OUTPUT_USERS = ["自分", "職場内", "上司", "他部署", "顧客・社外", "分からない"]
INPUT_SOURCES = ["生産管理システム", "品質システム", "設備データ", "紙の帳票", "メール", "他のExcel", "人から聞く", "その他"]
TOOLS = ["Excel", "Access", "メール", "社内システム", "紙", "VBA・マクロ", "RPA", "その他"]
NATURES = ["転記・コピー", "集計・グラフ作成", "資料作成", "確認・チェック", "データ取得", "メール・配布", "台帳更新", "判断を伴う"]
PAINS = ["時間がかかる", "ミスが起きやすい", "同じ情報を何度も入力する", "手順が人によって違う", "急ぎで割り込まれる", "何のためか分からない", "特になし"]
WISHES = ["なくしたい", "減らしたい", "まずは相談したい"]
SYSTEM_SOURCES = {"生産管理システム", "品質システム", "設備データ"}
SELF_IMPROVE_YES = "スキルを身につけながら、一緒にやってみたい"
SELF_IMPROVE_UNCHECKED = "チェックなし"
SELF_IMPROVE_LATER_ASK = "その後の月次で依頼したい"
ASSIGNMENT_REVIEW = "担当区分の見直しを"
DX_WISH_OPTIONS = [SELF_IMPROVE_YES, SELF_IMPROVE_UNCHECKED]
INTAKE_MAX_QUESTIONS = 6
INTAKE_STEP_LIMIT = 12
WORK_PATTERNS = ["普通勤務", "交代勤務"]
SHIFT_PATTERN = "交代勤務"
SHIFT_TEAMS = ["1班", "2班", "3班"]
SHIFT_OPTIONS = ["昼勤", "夜勤", "昼勤・夜勤の両方"]
FREQUENCY_HINTS = {"毎日": "毎日（出勤のたび）", "不定期": "不定期（月1回として計算）"}

# ---- 月間時間の算出（設計書 10. 集計・活用の流れ） ----
FREQ_COEF = {
    "毎日": 20.0,
    "週に数回": 10.0,
    "毎週": 4.0,
    "毎月": 1.0,
    "四半期・年次": 0.3,
    "不定期": 1.0,
}
DURATION_MINUTES = {
    "15分未満": 10.0,
    "15〜30分": 22.0,
    "30分〜1時間": 45.0,
    "1〜2時間": 90.0,
    "2時間以上": 150.0,
}
FREQUENCIES = list(FREQ_COEF)
DURATIONS = list(DURATION_MINUTES)

# ---- 案件管理 ----
STATUS_BADGE = {"受付": "secondary", "対応中": "primary", "完了": "success", "保留": "warning"}
STATUSES = list(STATUS_BADGE)
PRIORITY_BADGE = {"高": "danger", "中": "warning", "低": "light text-muted"}
MERMAID_JS = "https://cdn.jsdelivr.net/npm/mermaid@11.4.1/dist/mermaid.min.js"
CHART_JS = "https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"
DECISIONS = ["未定", "廃止", "統合", "簡素化", "自動化", "高度化", "現状維持"]
ASSIGNMENTS = ["未定", "改善チーム主導", "自主改善"]
REQUIRED_FIELDS = [("purpose", "目的"), ("output", "アウトプット"), ("output_users", "利用者"), ("inputs", "入力元"), ("frequency", "頻度"), ("duration", "時間")]
STEPS = [
    (1, "アウトプットの確認", "その仕事が何を生み出し、誰がどう使っているかを確認する"),
    (2, "目的の明確化", "なぜやるのかを明確にする。目的不明・未利用なら廃止する"),
    (3, "ECRSによる最適化", "排除・結合・入替・簡素化でムリ・ムダ・ムラを取り除く"),
    (4, "自動化", "最適化後に残った繰り返し作業を自動化する"),
    (5, "高度化", "人が価値を発揮する業務へ役割を移す"),
]
ECRS = [
    ("eliminate", "排除（Eliminate）", "その作業をなくせないか"),
    ("combine", "結合（Combine）", "他の作業と一緒にできないか"),
    ("rearrange", "入替（Rearrange）", "順序・担当・場所を変えられないか"),
    ("simplify", "簡素化（Simplify）", "もっと簡単にできないか"),
]

# ---- 案件進捗（製造部全体に公開する、案件の進み具合）----
STAGES = [
    ("start", "開始", "自動化したい業務の登録を受け付け、案件進捗に載せる", ""),
    ("request", "要求定義", "何に困っていて、何を実現したいかを本人と整理する", "手順1・2（アウトプットの確認・目的の明確化）"),
    ("spec", "要件定義", "ECRSで業務を最適化し、残る作業の仕様を決める", "手順3（ECRSによる最適化）"),
    ("build", "作成", "ツール・仕組みを作る。自主改善の案件は改善チームが伴走する", "手順4・5（自動化・高度化）"),
    ("test", "テスト", "実際のデータで動作と効果を確かめる", ""),
    ("check", "確認", "本人とGr・役割で結果を確認し、運用に乗せる", ""),
    ("done", "完了！", "運用開始。改善前後の結果を記録する", ""),
]
STAGE_KEYS = [s[0] for s in STAGES]
STAGE_INDEX = {k: i for i, k in enumerate(STAGE_KEYS)}
STAGE_NAMES = {s[0]: s[1] for s in STAGES}
STAGE_STEPS = {"request": (1, 2), "spec": (3,)}
BUILD_STAGE_SELF = "伴走"

# ---- 案件候補・改善意欲の判定 ----
CANDIDATE_WISHES = {"なくしたい", "減らしたい"}
UNKNOWN_ANSWERS = {"不明", "分からない", "わからない", "未確認", "未定"}
SELF_IMPROVE_POSITIVE = {SELF_IMPROVE_YES}
STANCE_MONTHS = 6

# ---- AI分析（フラグ・改善案の項目） ----
AI_FLAGS = ["目的不明", "廃止候補", "統合候補", "重複入力候補", "自動化候補", "判断業務", "要ヒアリング"]
AI_PLAN_KEYS = ("tobe_steps", "saving_minutes_per_month", "hearing_questions")

# ---- 月次アンケート（voiceloop 方式: 月度ごとの設問セット。基本設問は毎月同じで KPI につなぐ） ----
SHIFTS_PER_MONTH = 20  # 1か月の出勤日数の目安（1シフトあたりの時間 × これ ＝ 月間時間）
MONTHLY_HOURS_OPTIONS = {
    "15分未満": 0.125, "15〜30分": 0.375, "30〜45分": 0.625, "45分〜1時間": 0.875, "1〜1.5時間": 1.25,
    "1.5〜2時間": 1.75, "2〜3時間": 2.5, "3〜4時間": 3.5, "4〜6時間": 5.0, "6時間以上": 7.0,
}
MONTHLY_TREND_GROUPS = {
    "hours": {
        "30分未満": ["15分未満", "15〜30分"],
        "30分〜1時間": ["30〜45分", "45分〜1時間"],
        "1〜2時間": ["1〜1.5時間", "1.5〜2時間"],
        "2〜4時間": ["2〜3時間", "3〜4時間"],
        "4時間以上": ["4〜6時間", "6時間以上"],
    },
}
_IF_HAS = {"key": "has", "show_if": ["ある"], "required": True}
STANCE_SELF = "自分で取り組みたい"
STANCE_TOGETHER = "学びながら改善チームと一緒に取り組みたい"
STANCE_ASK = "改善チームに依頼したい"
STANCE_OPTIONS = [STANCE_SELF, STANCE_TOGETHER, STANCE_ASK]
MONTHLY_CORE_QUESTIONS = [
    {"key": "has", "type": "choice", "text": "PCの定型・定期業務（繰り返しの手動作業）はありますか", "options": ["ある", "ない"], "required": True},
    {"key": "hours", "type": "choice", "text": "1シフト（1出勤）あたり、PCの定型・定期業務を行っている合計時間は", "options": list(MONTHLY_HOURS_OPTIONS), "required": False, "depends": dict(_IF_HAS)},
    {"key": "task_names", "type": "list", "text": "行っているPCの定型・定期業務名", "required": False, "placeholder": "例：日報の集計", "depends": dict(_IF_HAS)},
    {"key": "trend", "type": "choice", "text": "先月と比べて、PCの定型・定期業務は", "options": ["減った", "変わらない", "増えた"], "required": False, "depends": dict(_IF_HAS, main=True)},
    {"key": "decreased_reason", "type": "text", "text": "なぜ減ったのか", "required": False, "placeholder": "例：日報の転記を自動化した、やり方を見直した、担当が変わった",
     "depends": {"key": "trend", "show_if": ["減った"], "required": True}},
    {"key": "new_tasks", "type": "text", "text": "増えたPCの定型・定期業務名", "required": False, "placeholder": "例：新しい報告フォーマットへの転記",
     "depends": {"key": "trend", "show_if": ["増えた"], "required": True}},
    {"key": "wants", "type": "choice", "text": "なくしたい・自動化したいPCの定型・定期業務はありますか", "options": ["ある", "ない"], "required": False, "depends": dict(_IF_HAS, main=True)},
    {"key": "wants_tasks", "type": "list", "text": "あれば、その業務名", "required": False, "placeholder": "例：日報の実績をExcelに転記する",
     "depends": {"key": "wants", "show_if": ["ある"], "required": True}},
    {"key": "stance", "type": "choice", "text": "どのように進めたいですか", "options": STANCE_OPTIONS, "required": False,
     "depends": {"key": "wants", "show_if": ["ある"], "required": True}},
]
MONTHLY_CORE_KEYS = {q["key"] for q in MONTHLY_CORE_QUESTIONS}
MONTHLY_COPY_FROM = {"wants_tasks": "task_names"}
MONTHLY_KPI_LABELS = {
    "has": "PCの定型・定期業務あり率",
    "hours": "推計 月間時間",
    "trend": "減った率・増えた率",
    "wants": "自動化したい率",
    "wants_tasks": "挙げられた業務（「自動化したい業務を登録」へ誘導）",
    "stance": "依頼したい率・一緒に取り組みたい率・自分で取り組みたい率",
    "new_tasks": "新規業務の件数",
    "task_names": "挙げられたPCの定型・定期業務",
    "decreased_reason": "減った理由",
}
MONTHLY_KPI = {
    "has_positive": {"ある"},
    "trend_decreased": {"減った"},
    "trend_increased": {"増えた"},
    "wants_positive": {"ある"},
    "ask_positive": {STANCE_ASK},
    "self_positive": {STANCE_SELF, STANCE_TOGETHER},
    "together_positive": {STANCE_TOGETHER},
    "self_only": {STANCE_SELF},
}


# ===== 自動化したい業務を登録（基本情報）のフォーム定義 =====
PERSON_FIELDS = [
    {"key": "emp_id", "type": "text", "label": "ユーザーID", "required": True, "lookup": True, "placeholder": "例：E001"},
    {"key": "workplace_id", "type": "select", "label": "Gr・役割", "required": True, "options": "workplaces"},
    {"key": "work_pattern", "type": "select", "label": "勤務形態", "required": True, "options": "work_patterns"},
    {"key": "shift_team", "type": "select", "label": "班", "required": True, "options": "shift_teams"},
]

# ===== データモデル（SQLite） =====
db = SQLAlchemy()


def _json_column(text, default):
    try:
        return json.loads(text) if text else default
    except ValueError:
        return default

def _json_typed(text, default):
    data = _json_column(text, default)
    return data if isinstance(data, type(default)) else default

def _json_body():
    """要求の JSON 本文（dict でなければ空）"""
    data = request.get_json(silent=True)
    return data if isinstance(data, dict) else {}


def _script_json(value):
    """<script type="application/json"> に埋め込む JSON（途中の「</」でタグが閉じないように逃がす）"""
    return json.dumps(value, ensure_ascii=False).replace("</", "<\\/")

def _list_field(column):
    """複数選択を1つの文字列で持つ列を、リストで読むプロパティ"""
    return property(lambda self: C.split_list(getattr(self, column)))


class Workplace(db.Model):
    __tablename__ = "workplaces"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), unique=True, nullable=False)
    sort = db.Column(db.Integer, default=0)

    respondents = db.relationship("Respondent", back_populates="workplace")

class Respondent(db.Model):
    __tablename__ = "respondents"
    id = db.Column(db.Integer, primary_key=True)
    emp_id = db.Column(db.String(50))
    name = db.Column(db.String(100), nullable=False)
    workplace_id = db.Column(db.Integer, db.ForeignKey("workplaces.id"))
    created_at = db.Column(db.DateTime, default=datetime.now)
    is_demo = db.Column(db.Boolean, default=False)
    work_pattern = db.Column(db.String(20), default="")
    shift_team = db.Column(db.String(10), default="")

    workplace = db.relationship("Workplace", back_populates="respondents")
    tasks = db.relationship("Task", back_populates="respondent", cascade="all, delete-orphan")

_SHOW_NAMES = contextvars.ContextVar("show_names", default=False)
NAME_FIELDS = ("prev_task", "next_task", "actors", "info_from", "output_users_note", "inputs_note")


@contextmanager
def show_names():
    token = _SHOW_NAMES.set(True)
    try:
        yield
    finally:
        _SHOW_NAMES.reset(token)

def _name_field(name):
    def get(self):
        value = getattr(self, "_" + name)
        if _SHOW_NAMES.get():
            raw = (self.names_dict.get("fields") or {}).get(name)
            if isinstance(raw, str) and mask_person_names(raw)[:500] == (value or ""):
                return raw
        return value

    def put(self, value):
        setattr(self, "_" + name, value)
    return property(get, put)

class Task(db.Model):
    __tablename__ = "tasks"
    id = db.Column(db.Integer, primary_key=True)
    respondent_id = db.Column(db.Integer, db.ForeignKey("respondents.id"), nullable=False)
    workplace_id = db.Column(db.Integer, db.ForeignKey("workplaces.id"))
    is_demo = db.Column(db.Boolean, default=False)

    name = db.Column(db.String(200), nullable=False)
    purpose = db.Column(db.Text, default="")
    output = db.Column(db.Text, default="")
    output_users = db.Column(db.Text, default="")
    _output_users_note = db.Column("output_users_note", db.Text, default="")
    output_users_note = _name_field("output_users_note")
    inputs = db.Column(db.Text, default="")
    _inputs_note = db.Column("inputs_note", db.Text, default="")
    inputs_note = _name_field("inputs_note")
    _prev_task = db.Column("prev_task", db.Text, default="")
    prev_task = _name_field("prev_task")
    _next_task = db.Column("next_task", db.Text, default="")
    next_task = _name_field("next_task")
    frequency = db.Column(db.String(30))
    duration = db.Column(db.String(30))
    headcount = db.Column(db.Integer, default=1)
    tools = db.Column(db.Text, default="")
    nature = db.Column(db.Text, default="")
    pains = db.Column(db.Text, default="")
    pains_note = db.Column(db.Text, default="")
    wish = db.Column(db.String(30))
    self_improve = db.Column(db.String(50))

    _actors = db.Column("actors", db.Text, default="")
    actors = _name_field("actors")
    _info_from = db.Column("info_from", db.Text, default="")
    info_from = _name_field("info_from")
    steps_json = db.Column(db.Text, default="[]")
    names_json = db.Column(db.Text, default="{}")
    intake_json = db.Column(db.Text, default="[]")
    ai_fields = db.Column(db.Text, default="")
    ai_extra = db.Column(db.Text, default="{}")
    shift = db.Column(db.String(20), default="")
    monthly_name = db.Column(db.String(200), default="")

    monthly_minutes = db.Column(db.Float, default=0.0)

    ai_related = db.Column(db.Text)
    ai_summary = db.Column(db.Text)
    ai_ecrs = db.Column(db.Text)
    ai_flags = db.Column(db.Text)
    ai_priority = db.Column(db.String(10))
    ai_source = db.Column(db.String(20))
    ai_at = db.Column(db.DateTime)

    status = db.Column(db.String(20), default="受付")
    steps_done = db.Column(db.String(50), default="")
    decision = db.Column(db.String(20), default="未定")
    assignment = db.Column(db.String(20), default="未定")
    assignee = db.Column(db.String(100), default="")
    ecrs_eliminate = db.Column(db.Text, default="")
    ecrs_combine = db.Column(db.Text, default="")
    ecrs_rearrange = db.Column(db.Text, default="")
    ecrs_simplify = db.Column(db.Text, default="")
    after_minutes = db.Column(db.Float, nullable=True)
    result_note = db.Column(db.Text, default="")
    completed_at = db.Column(db.DateTime, nullable=True)
    verified = db.Column(db.Boolean, default=False)
    verified_by = db.Column(db.String(100), default="")

    stage = db.Column(db.String(20), default="start")
    stage_at = db.Column(db.DateTime, nullable=True)
    progress_note = db.Column(db.Text, default="")

    created_at = db.Column(db.DateTime, default=datetime.now)
    updated_at = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)

    respondent = db.relationship("Respondent", back_populates="tasks")
    workplace = db.relationship("Workplace")
    stage_logs = db.relationship("StageLog", back_populates="task", cascade="all, delete-orphan", order_by="StageLog.at")

    # ---- 派生値 ----
    def compute_minutes(self):
        coef = C.FREQ_COEF.get(self.frequency or "", 0.0)
        minutes = C.DURATION_MINUTES.get(self.duration or "", 0.0)
        head = self.headcount or 1
        self.monthly_minutes = round_half_up(coef * minutes * max(head, 1), 1)

    output_users_list = _list_field("output_users")
    inputs_list = _list_field("inputs")
    tools_list = _list_field("tools")
    nature_list = _list_field("nature")
    pains_list = _list_field("pains")

    @property
    def steps_done_list(self):
        return [int(s) for s in C.split_list(self.steps_done) if s.isdecimal()]

    @property
    def actors_list(self):
        return [a.strip() for a in re.split(r"[、,，/／\n;；]+", self.actors or "") if a.strip()]

    @property
    def unknown_required(self):
        unknown = {
            "purpose": (self.purpose or "").strip() and self.purpose_unknown,
            "output": (self.output or "").strip() in C.UNKNOWN_ANSWERS,
            "output_users": self.output_users_list and set(self.output_users_list) <= {"分からない"},
        }
        return [label for key, label in C.REQUIRED_FIELDS if unknown.get(key)]

    @property
    def missing_required(self):
        unknown = self.unknown_required
        return [label for key, label in C.REQUIRED_FIELDS if label in unknown or not str(getattr(self, key) or "").strip()]

    @property
    def required_filled(self):
        return not self.missing_required

    @property
    def is_sufficient(self):
        return self.required_filled and self.verified

    @property
    def purpose_unknown(self):
        p = (self.purpose or "").strip()
        return (not p) or ("不明" in p) or ("分からない" in p) or ("わからない" in p)

    @property
    def wants_change(self):
        return self.wish in C.CANDIDATE_WISHES or any(p != "特になし" for p in self.pains_list)

    @property
    def is_candidate(self):
        return self.status == "受付" and self.wants_change

    @property
    def is_elimination_candidate(self):
        return (
            self.purpose_unknown
            or "分からない" in self.output_users_list
            or "何のためか分からない" in self.pains_list
            or "同じ情報を何度も入力する" in self.pains_list
        )

    # ---- 進捗段階（案件進捗） ----
    @property
    def stage_key(self):
        return self.stage if self.stage in C.STAGE_INDEX else "start"

    @property
    def stage_index(self):
        return C.STAGE_INDEX[self.stage_key]

    def stage_label(self, key):
        if key == "build" and self.assignment == "自主改善":
            return C.BUILD_STAGE_SELF
        return C.STAGE_NAMES.get(key, key)

    @property
    def stage_name(self):
        return self.stage_label(self.stage_key)

    @property
    def is_on_hold(self):
        return self.status == "保留"

    @property
    def steps_lagging(self):
        done = set(self.steps_done_list)
        return [n for key in C.STAGE_KEYS[:self.stage_index] for n in C.STAGE_STEPS.get(key, ()) if n not in done]

    @property
    def stage_dates(self):
        dates = {"start": self.created_at}
        for log in self.stage_logs:
            dates[log.stage] = log.at
        return dates

    @property
    def stage_since(self):
        return self.stage_at or self.created_at

    @property
    def board_note(self):
        """案件進捗に出すひとこと（進み具合のメモ。なければ、完了した案件は結果のメモ）"""
        return self.progress_note or (self.result_note if self.status == "完了" else "")

    def set_stage(self, key, by=""):
        if key not in C.STAGE_INDEX:
            return False
        changed = key != self.stage_key
        if changed:
            now = datetime.now()
            self.stage = key
            self.stage_at = now
            self.stage_logs.append(StageLog(stage=key, at=now, by=by or ""))
        if key == "done":
            if self.status != "完了":
                self.completed_at = datetime.now()
            self.status = "完了"
        else:
            if self.status != "保留":
                self.status = "受付" if key == "start" else "対応中"
            self.completed_at = None
        return changed

    @property
    def saved_minutes(self):
        if self.status == "完了" and self.after_minutes is not None:
            return max((self.monthly_minutes or 0) - self.after_minutes, 0)
        return 0.0

    @property
    def ai_related_list(self):
        return _json_column(self.ai_related, [])

    @property
    def ai_ecrs_dict(self):
        return _json_column(self.ai_ecrs, {})

    @property
    def ai_flags_list(self):
        return _json_column(self.ai_flags, [])

    @property
    def steps(self):
        masked = [x for x in _json_typed(self.steps_json, []) if isinstance(x, dict) and x.get("action")]
        if _SHOW_NAMES.get():
            raw = [x for x in (self.names_dict.get("steps") or []) if isinstance(x, dict) and x.get("action")]
            if raw and [x.get("no") for x in raw] == [x.get("no") for x in masked]:
                return raw
        return masked

    @property
    def names_dict(self):
        return _json_typed(self.names_json, {})

    def set_names(self, steps=None, fields=None):
        data = self.names_dict
        if steps is not None:
            if steps:
                data["steps"] = steps
            else:
                data.pop("steps", None)
        kept = data.get("fields") if isinstance(data.get("fields"), dict) else {}
        for key, value in (fields or {}).items():
            value = str(value or "").strip()[:500]
            if value and mask_person_names(value) != value:
                kept[key] = value
            else:
                kept.pop(key, None)
        if kept:
            data["fields"] = kept
        else:
            data.pop("fields", None)
        self.names_json = json.dumps(data, ensure_ascii=False)

    @property
    def intake(self):
        return [m for m in _json_typed(self.intake_json, []) if isinstance(m, dict)]

    ai_fields_list = _list_field("ai_fields")

    @property
    def ai_extra_dict(self):
        return _json_typed(self.ai_extra, {})

    @property
    def ai_plan_note(self):
        extra = self.ai_extra_dict
        if not any(extra.get(k) for k in C.AI_PLAN_KEYS):
            return ""
        if extra.get("ai_plan_demo"):
            return "デモ"
        if self.ai_source != "openai":
            return "前回の AI 分析（" + (extra.get("ai_plan_at") or "日付不明") + "）"
        return ""

    @property
    def ai_stale_note(self):
        at = self.ai_extra_dict.get("ai_before_edit")
        return "業務情報を直す前の AI 分析（" + at + "）" if at and self.ai_source == "openai" else ""

    def apply_ai_result(self, result):
        mask = lambda v: [mask_person_names(x) for x in v] if isinstance(v, list) else (mask_person_names(v) if isinstance(v, str) else v)
        self.ai_related = json.dumps(result.get("related") or [], ensure_ascii=False)
        self.ai_summary = mask_person_names(result.get("summary") or "")
        self.ai_ecrs = json.dumps({k: mask(v) for k, v in (result.get("ecrs") or {}).items()}, ensure_ascii=False)
        self.ai_flags = json.dumps(result.get("flags") or [], ensure_ascii=False)
        self.ai_priority = result.get("priority") or ""
        self.ai_source = result.get("source") or ""
        self.ai_at = datetime.now()

class StageLog(db.Model):
    __tablename__ = "stage_logs"
    id = db.Column(db.Integer, primary_key=True)
    task_id = db.Column(db.Integer, db.ForeignKey("tasks.id"), nullable=False, index=True)
    stage = db.Column(db.String(20), nullable=False)
    at = db.Column(db.DateTime, default=datetime.now)
    by = db.Column(db.String(100), default="")
    note = db.Column(db.Text, default="")

    task = db.relationship("Task", back_populates="stage_logs")

class Setting(db.Model):
    __tablename__ = "settings"
    key = db.Column(db.String(50), primary_key=True)
    value = db.Column(db.Text, default="")

    @staticmethod
    def get(key, default=""):
        row = db.session.get(Setting, key)
        return row.value if row and row.value is not None else default

    @staticmethod
    def set(key, value):
        row = db.session.get(Setting, key)
        if row is None:
            row = Setting(key=key, value=value)
            db.session.add(row)
        else:
            row.value = value

    @staticmethod
    def as_dict():
        return {s.key: s.value for s in Setting.query.all()}

class Employee(db.Model):
    __tablename__ = "employees"
    id = db.Column(db.Integer, primary_key=True)
    emp_id = db.Column(db.String(50), unique=True, nullable=False)
    name = db.Column(db.String(100), nullable=False)
    work_pattern = db.Column(db.String(20), default="")
    shift_team = db.Column(db.String(10), default="")
    workplace_id = db.Column(db.Integer, db.ForeignKey("workplaces.id"), nullable=True)
    active = db.Column(db.Boolean, default=True)
    excluded_at = db.Column(db.DateTime, nullable=True)
    excluded_spans = db.Column(db.Text, default="")
    source = db.Column(db.String(20), default="csv")
    is_demo = db.Column(db.Boolean, default=False)
    updated_at = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)
    created_at = db.Column(db.DateTime, default=datetime.now)

    workplace = db.relationship("Workplace")

class MonthlySurvey(db.Model):
    __tablename__ = "monthly_surveys"
    id = db.Column(db.Integer, primary_key=True)
    period = db.Column(db.String(7), unique=True, nullable=False)
    questions_json = db.Column(db.Text, default="[]")
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=datetime.now)
    updated_at = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)

    responses = db.relationship("MonthlyResponse", back_populates="survey")

    @property
    def questions(self):
        return _json_typed(self.questions_json, [])

    def set_questions(self, questions):
        self.questions_json = json.dumps(questions, ensure_ascii=False)

    @property
    def period_label(self):
        return period_label(self.period)

class MonthlyResponse(db.Model):
    __tablename__ = "monthly_responses"
    __table_args__ = (db.UniqueConstraint("period", "emp_id", name="uq_monthly_period_emp"),)
    id = db.Column(db.Integer, primary_key=True)
    period = db.Column(db.String(7), nullable=False)
    emp_id = db.Column(db.String(50), nullable=False)
    work_pattern = db.Column(db.String(20), default="")
    shift_team = db.Column(db.String(10), default="")
    name = db.Column(db.String(100), default="")
    workplace_id = db.Column(db.Integer, db.ForeignKey("workplaces.id"), nullable=True)
    respondent_id = db.Column(db.Integer, db.ForeignKey("respondents.id"), nullable=True)
    survey_id = db.Column(db.Integer, db.ForeignKey("monthly_surveys.id"), nullable=True)
    answers_json = db.Column(db.Text, default="{}")
    comment = db.Column(db.Text, default="")
    created_at = db.Column(db.DateTime, default=datetime.now)
    updated_at = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)
    is_demo = db.Column(db.Boolean, default=False)

    workplace = db.relationship("Workplace")
    survey = db.relationship("MonthlySurvey", back_populates="responses")

    @property
    def answers(self):
        return _json_typed(self.answers_json, {})

    def answer(self, key):
        return self.answers.get(key) or ""

    @property
    def hours_shift(self):
        return C.MONTHLY_HOURS_OPTIONS.get(self.answer("hours"), 0.0)

def period_label(period):
    try:
        y, m = period.split("-")
        return f"{int(y)}年{int(m)}月度"
    except (ValueError, AttributeError):
        return period or ""

class FlowMap(db.Model):
    __tablename__ = "flow_maps"
    __table_args__ = (db.UniqueConstraint("kind", "scope", name="uq_flow_map_kind_scope"),)
    id = db.Column(db.Integer, primary_key=True)
    kind = db.Column(db.String(20), nullable=False)
    scope = db.Column(db.String(60), nullable=False)
    data = db.Column(db.Text, default="{}")
    updated_at = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)

# あとから足した列（{テーブル名: {列名: 型}}）。起動時に、既存のデータベースにない列だけ ALTER TABLE で足す
_ADDED_COLUMNS = {}


def ensure_schema():
    from sqlalchemy import inspect, text

    inspector = inspect(db.engine)
    changed = False
    for table, columns in _ADDED_COLUMNS.items():
        if table not in inspector.get_table_names():
            continue
        existing = {c["name"] for c in inspector.get_columns(table)}
        for name, ddl in columns.items():
            if name not in existing:
                db.session.execute(text(f"ALTER TABLE {table} ADD COLUMN {name} {ddl}"))
                changed = True
    if changed:
        db.session.commit()

# ----- 番号の払い出し（業務・職場の番号は使い回さない。消した行の手修正が新しい行に付かないように） -----
ID_SEQ_TABLES = (("tasks", Task), ("workplaces", Workplace))


def _id_seq_key(table):
    return f"id_seq:{table}"

def _assign_id(mapper, connection, target):
    if target.id is not None:
        return
    from sqlalchemy import text

    table, key = mapper.local_table.name, _id_seq_key(mapper.local_table.name)
    connection.execute(text("INSERT OR IGNORE INTO settings (key, value) VALUES (:k, '0')"), {"k": key})
    connection.execute(text(f"UPDATE settings SET value = CAST(MAX(CAST(value AS INTEGER), (SELECT COALESCE(MAX(id), 0) FROM {table})) + 1 AS TEXT) WHERE key = :k"), {"k": key})
    target.id = int(connection.execute(text("SELECT value FROM settings WHERE key = :k"), {"k": key}).scalar())

for _seq_table, _seq_model in ID_SEQ_TABLES:
    db.event.listen(_seq_model, "before_insert", _assign_id)

def _referenced_ids():
    top = {table: 0 for table, _ in ID_SEQ_TABLES}
    for scope, data in db.session.query(FlowMap.scope, FlowMap.data).all():
        m = re.match(r"wp:(\d+)", scope or "")
        if m:
            top["workplaces"] = max(top["workplaces"], int(m.group(1)))
        graph = _json_typed(data, {})
        refs = [str(x) for x in (graph.get("suppressed_nodes") or [])]
        refs += [part for x in (graph.get("suppressed_edges") or []) for part in str(x).split("->")]
        for n in graph.get("nodes") or []:
            if isinstance(n, dict):
                refs.append(str(n.get("id") or ""))
                wp_ref = re.fullmatch(r"wp(\d+)", str(n.get("group") or ""))
                if wp_ref:
                    top["workplaces"] = max(top["workplaces"], int(wp_ref.group(1)))
        for e in graph.get("edges") or []:
            if isinstance(e, dict):
                refs += [str(e.get("from") or ""), str(e.get("to") or "")]
        for ref in refs:
            if re.fullmatch(r"[to]\d+", ref):
                top["tasks"] = max(top["tasks"], int(ref[1:]))
    for ids in _map_written().values():
        for tid in ids if isinstance(ids, dict) else {}:
            if str(tid).isdecimal():
                top["tasks"] = max(top["tasks"], int(tid))
    return top

def init_id_seq():
    refs = _referenced_ids()
    for table, model in ID_SEQ_TABLES:
        stored = Setting.get(_id_seq_key(table), "0")
        top = max(int(stored) if str(stored).isdecimal() else 0, db.session.query(db.func.max(model.id)).scalar() or 0, refs[table])
        if str(top) != stored:
            Setting.set(_id_seq_key(table), str(top))
    db.session.commit()

# ===== ユーザーID照会の控え（ldap_auth の結果を employees に残し、足りない氏名を補う） =====
EMP_NOT_FOUND = "このユーザーIDは見つかりません。IDを確かめてください（初めて回答する人で見つからないときは、改善チームに連絡してください）"
EMP_EXCLUDED = "このユーザーIDは対象外になっています。管理者に連絡してください"
PREFILL_NOTE = "前回の回答のGr・役割と勤務形態（交代勤務の人は班も）を入れました。変わっていたら、今の所属・勤務形態・班に合わせてプルダウンで選び直してください。"


def norm_emp_id(value):
    return unicodedata.normalize("NFKC", str(value or "")).strip()

def find_employee(emp_id):
    if not norm_emp_id(emp_id):
        return None
    return Employee.query.filter(same_emp_id(Employee.emp_id, emp_id)).first()

def lookup(emp_id):
    emp_id = norm_emp_id(emp_id)
    if not emp_id:
        return None
    info = ldap_auth.lookup_directory(emp_id)
    emp = (find_employee(info["emp_id"]) if info else None) or find_employee(emp_id)
    if info is None and emp is None:
        return None
    info = info or {}
    name = str(info.get("name") or "").strip()
    if emp is not None and name and emp.name != name:
        emp.name = name
        db.session.commit()
    return {
        "emp_id": emp.emp_id if emp else norm_emp_id(info.get("emp_id") or emp_id),
        "name": name or (emp.name if emp else "") or "",
        "active": emp is None or emp.active is not False,
    }

def emp_key(emp_id):
    return norm_emp_id(emp_id).lower()

def same_emp_id(column, emp_id):
    return db.func.lower(column) == emp_key(emp_id)

def clean_team(pattern, team):
    team = str(team or "").strip()
    return team if pattern == C.SHIFT_PATTERN and team in C.SHIFT_TEAMS else ""

def remember_person(emp_id, name=None, workplace_id=None, work_pattern=None, shift_team=None):
    emp = find_employee(emp_id)
    if emp is None:
        return
    if name and emp.name != name:
        emp.name = name
    if workplace_id:
        emp.workplace_id = workplace_id
    if work_pattern in C.WORK_PATTERNS:
        emp.work_pattern = work_pattern
        emp.shift_team = clean_team(work_pattern, shift_team)

def register_member(emp_id, name="", workplace_id=None, work_pattern="", shift_team=""):
    if not norm_emp_id(emp_id):
        return
    if find_employee(emp_id) is None:
        db.session.add(Employee(emp_id=norm_emp_id(emp_id), name=name or "", source="answer"))
        db.session.flush()
    remember_person(emp_id, name, workplace_id, work_pattern, shift_team)

def newest_period(emp_id):
    if not emp_key(emp_id):
        return ""
    monthly = db.session.query(db.func.max(MonthlyResponse.period)).filter(same_emp_id(MonthlyResponse.emp_id, emp_id)).scalar()
    task_at = (db.session.query(db.func.max(Task.created_at)).join(Respondent, Task.respondent_id == Respondent.id)
               .filter(same_emp_id(Respondent.emp_id, emp_id)).scalar())
    return max(monthly or "", _period_of(task_at) or "")

def current_place(emp_id, fallback=None):
    r = _respondent_for(emp_id)
    for x in (r, find_employee(emp_id), fallback):
        if x is not None and x.workplace_id:
            return x.workplace_id, x.work_pattern or "", x.shift_team or ""
    return None, "", ""

def previous_choice(emp_id):
    if not newest_period(emp_id):
        return None
    workplace_id, pattern, team = current_place(emp_id)
    if workplace_id and db.session.get(Workplace, workplace_id) is None:
        workplace_id = None
    pattern = pattern if pattern in C.WORK_PATTERNS else ""
    if not workplace_id and not pattern:
        return None
    return {"workplace_id": workplace_id, "work_pattern": pattern, "shift_team": clean_team(pattern, team)}

# ===== 集計・KPI・次アクション提案 =====
# ----- KPI・ダッシュボードのグラフ -----
def time_totals(tasks):
    """月間時間の合計・削減時間・年間削減工数（時間）と削減率。ダッシュボードと案件進捗の成果で同じ数え方にする"""
    total = sum(t.monthly_minutes or 0 for t in tasks)
    saved = sum(t.saved_minutes for t in tasks)
    return {
        "total_hours": total / 60.0,
        "saved_hours": saved / 60.0,
        "saved_annual_hours": saved * 12 / 60.0,
        "reduction_rate": (saved / total * 100.0) if total else 0.0,
    }


def kpis():
    tasks = Task.query.all()
    people = dx_people()
    answered_periods = set(_responses_by_period()[0])
    m_periods = [p for p in member_periods() if p in answered_periods][-2:]  # 回答のある月度（ダッシュボードのほかの値と同じ基準）
    m_stats = member_stats(member_rows(), m_periods)
    latest = m_stats[m_periods[-1]] if m_periods else None

    completed = [t for t in tasks if t.status == "完了"]
    status_counts = Counter(t.status for t in tasks)
    sufficient = [t for t in tasks if t.is_sufficient]
    filled = [t for t in tasks if t.required_filled]
    verified = [t for t in tasks if t.verified]
    self_improvers = [p for p in people if p["positive"]]
    candidates = [t for t in tasks if t.is_candidate]

    return {
        "task_count": len(tasks),
        "respondent_count": len(people),
        "response_rate": latest["rate"] if latest else None,
        "response_prev_rate": m_stats[m_periods[0]]["rate"] if len(m_periods) > 1 else None,
        "response_period": period_label(m_periods[-1]) if m_periods else "",
        "response_answered": latest["answered"] if latest else 0,
        "response_members": latest["members"] if latest else 0,
        **time_totals(tasks),
        "status_counts": status_counts,
        "completed_count": len(completed),
        "candidate_count": len(candidates),
        "self_improver_count": len(self_improvers),
        "filled_rate": (len(filled) / len(tasks) * 100.0) if tasks else 0.0,
        "verified_rate": (len(verified) / len(tasks) * 100.0) if tasks else 0.0,
        "sufficient_rate": (len(sufficient) / len(tasks) * 100.0) if tasks else 0.0,
    }


DASH_DECISIONS = ("廃止", "統合", "簡素化", "自動化", "高度化")
DASH_MONTHS = 24


def dashboard_progress():
    """ダッシュボードの進み具合と成果: 月ごとの登録・完了・累計削減工数、案件の段階、改善の決め方、人材育成、Gr・役割別の参加状況"""
    tasks = Task.query.all()
    completed = [t for t in tasks if t.status == "完了"]
    srows = monthly_summary()
    cur = current_period()
    first = min([x for x in [_period_of(t.created_at) for t in tasks] + [r["period"] for r in srows] if x], default=cur)
    by_period = {r["period"]: r for r in srows}
    timeline = []
    for p in [x for x in recent_periods(C.DASH_MONTHS) if x >= first]:
        done = [t for t in completed if t.completed_at and _period_of(t.completed_at) <= p]
        r = by_period.get(p) or {}
        timeline.append({
            "label": period_label(p), "new": len([t for t in tasks if _period_of(t.created_at) == p]),
            "done": len([t for t in completed if _period_of(t.completed_at) == p]),
            "registered": len([t for t in tasks if (_period_of(t.created_at) or "") <= p]), "completed": len(done),
            "saved_annual": round_half_up(sum(t.saved_minutes for t in done) * 12 / 60.0, 1),
            "response_rate": r.get("response_rate"), "has_rate": r.get("has_rate"), "self_rate": r.get("self_rate"),
        })
    stages = [{"name": STAGE_NAMES[key], "n": len([t for t in tasks if t.status != "保留" and t.stage_key == key])} for key in STAGE_KEYS]
    stages.append({"name": "保留", "n": len([t for t in tasks if t.status == "保留"])})
    decided = Counter(t.decision for t in tasks if (t.decision or "未定") != "未定")
    done_decisions = Counter(t.decision for t in completed if t.decision in C.DASH_DECISIONS)
    self_done = [t for t in completed if t.assignment == "自主改善"]
    latest = srows[-1]["period"] if srows else None
    rates = survey_response_rates(member_rows(), [latest], "wp") if latest else {}
    wp_rows = []
    for w in workplace_stats():
        done_w = [t for t in completed if t.workplace_id == w["workplace"].id]
        wp_rows.append(_with_rate(dict(w, completed=len(done_w), saved_annual=sum(t.saved_minutes for t in done_w) * 12 / 60.0), rates.get(w["workplace"].name, {}).get(latest)))
    return {
        "timeline": timeline, "stages": stages,
        "decisions": [{"name": d, "n": decided[d]} for d in C.DECISIONS if decided.get(d)],
        "done_decisions": [(d, done_decisions[d]) for d in C.DASH_DECISIONS if done_decisions.get(d)],
        "completion_rate": len(completed) / len(tasks) * 100.0 if tasks else None,
        "accompanied": len([t for t in tasks if _accompanied(t) and t.status != "完了"]), "self_done": len(self_done),
        "independent_rate": len(self_done) / len(completed) * 100.0 if completed else None,
        "ai_analyzed": len([t for t in tasks if t.ai_source == "openai"]),
        "new_this_month": len([t for t in tasks if _period_of(t.created_at) == cur]),
        "survey_last": srows[-1] if srows else None, "survey_prev": srows[-2] if len(srows) > 1 else None,
        "workplaces": wp_rows, "active_workplaces": len([w for w in wp_rows if w["respondents"] or w["tasks"]]),
    }

# ----- 職場別 -----
def workplace_stats():
    rows = []
    people = dx_people()
    for wp in _workplaces():
        tasks = Task.query.filter_by(workplace_id=wp.id).all()
        here = [p for p in people if p["workplace_id"] == wp.id]
        rows.append(
            {
                "workplace": wp,
                "respondents": len(here),
                "ever_answered": any(wp.id in p["workplace_ids"] for p in people),
                "tasks": len(tasks),
                "minutes": sum(t.monthly_minutes or 0 for t in tasks),
                "self_improvers": len([p for p in here if p["positive"]]),
            }
        )
    return rows

# ----- 案件候補・重複候補・つながり -----
def name_sort_key(name):
    text = unicodedata.normalize("NFKC", name or "").lower()
    return "".join(chr(ord(ch) - 0x60) if "ァ" <= ch <= "ヶ" else ch for ch in text)

def candidate_tasks(limit):
    tasks = [t for t in Task.query.all() if t.is_candidate]
    tasks.sort(key=lambda t: t.monthly_minutes or 0, reverse=True)
    return tasks[:limit]

_NORMALIZE_RE = re.compile(r"[\s　（）()・,、。.／/\-−―「」『』]")


def normalize_text(value):
    return _NORMALIZE_RE.sub("", (value or "").lower())

def duplicate_output_groups():
    groups = defaultdict(list)
    for t in Task.query.all():
        key = name_key(canon_info(t.output))
        if len(key) >= 2:
            groups[key].append(t)
    result = [
        {"output": canon_info(tasks[0].output), "tasks": tasks, "minutes": sum(x.monthly_minutes or 0 for x in tasks)}
        for tasks in groups.values()
        if len({x.respondent_id for x in tasks}) >= 2
    ]
    result.sort(key=lambda g: g["minutes"], reverse=True)
    return result

def duplicate_input_tasks():
    rows = defaultdict(list)
    for t in Task.query.all():
        if "同じ情報を何度も入力する" in t.pains_list:
            for key in t.inputs_list or ["入力元不明"]:
                rows[key].append(t)
    return sorted(rows.items(), key=lambda kv: -len(kv[1]))

def flow_rows():
    tasks = Task.query.order_by(Task.name).all()
    return [t for t in tasks if (t.prev_task or "").strip() or (t.next_task or "").strip()]

RELATED_MIN_OVERLAP = 3


def _related_text(t):
    return t.name + " " + (t.output or "") + " " + (t.purpose or "")

def _link_key(text):
    return normalize_text(text).replace("の", "")

def _links_to(a, b):
    name = _link_key(b.name)
    keys = [_link_key(p) for text in (a.next_task, a.prev_task) for p in task_names(text)]
    return len(name) >= 3 and any(len(k) >= 3 and (k in name or name in k) for k in keys)

def related_tasks_for(task, limit=8):
    words = _word_kinds(_related_text(task))
    output_key = normalize_text(task.output)
    scored = []
    for other in Task.query.filter(Task.id != task.id).all():
        other_words = _word_kinds(_related_text(other))
        shared = [_pair_weight(w, words, other_words) for w in words.keys() & other_words.keys()]
        link = 0
        if output_key and normalize_text(other.output) == output_key:
            link += 5
        if _links_to(task, other) or _links_to(other, task):
            link += 4
        if not link and (sum(shared) < C.RELATED_MIN_OVERLAP or max(shared, default=0) < 2):
            continue
        score = sum(shared) + link
        if set(task.inputs_list) & set(other.inputs_list):
            score += 1
        scored.append((score, other))
    scored.sort(key=lambda x: -x[0])
    return [o for _, o in scored[:limit]]

_WORD_RE = re.compile(r"[一-龥々〆]{2,}|[ァ-ヶー]{2,}|[A-Za-z0-9]{2,}")
_STOPWORDS = {"作成", "業務", "確認", "管理", "対応", "実施", "内容", "情報", "毎日", "毎週", "毎月", "前日", "翌日"}
_WEAK_WORDS = {"excel", "エクセル", "csv", "pdf", "word", "ワード", "powerpoint", "パワポ", "access", "vba", "マクロ", "rpa", "メール", "システム", "データ", "ファイル", "シート", "フォルダ",
               "グラフ", "チェック", "報告", "状況", "共有", "提出", "連絡", "把握", "集計", "転記", "入力", "記録", "更新", "一覧", "資料", "会議",
               "集計表", "一覧表", "報告書", "管理表", "日次", "週次", "月次", "年次", "課長", "部長", "上司", "職場", "各職場", "各部署", "関係部署", "担当者", "ライン"}


def _word_kinds(text):
    kinds = {}
    for w in _WORD_RE.findall(unicodedata.normalize("NFKC", text or "")):
        if w in _STOPWORDS or re.fullmatch(r"ー+", w):
            continue
        kinds[w.lower()] = "whole"
        if len(w) >= 4 and re.fullmatch(r"[一-龥々〆]+", w):
            for i in range(0, len(w) - 1):
                if w[i : i + 2] not in _STOPWORDS:
                    kinds.setdefault(w[i : i + 2], "part")
    return kinds

def _content_words(text):
    return set(_word_kinds(text))

def _pair_weight(w, a, b):
    if w in _WEAK_WORDS or (a[w] == "part" and b[w] == "part"):
        return 1
    return 3 if len(w) >= 3 else 2

def _same_deliverable(t, mine):
    """ほかの業務が、いま聞き取っている業務と同じものを作っているか: 業務名・できるものに共通の語がある。
    Excel・メールのような道具の語、長い語の一部、手順の文の中の語は数えない（「週報」と、手順に週報が出てくるだけの「月報」は別）。mine はこちらの業務名・できるもの・探した言葉の _word_kinds"""
    theirs = _word_kinds((t.name or "") + " " + (t.output or ""))
    return any(w not in _WEAK_WORDS and mine[w] == "whole" and theirs[w] == "whole" for w in mine.keys() & theirs.keys())

# ----- 回答した人（業務を1件以上登録したか、月次アンケートに回答した人。対象外は除く。人財一覧と同じ決まり） -----
def person_key(emp_id, name=""):
    key = emp_key(emp_id)
    return ("id", key) if key else ("name", (name or "").strip())

def answered_people(include_excluded=False):
    excluded = set() if include_excluded else {emp_key(e) for (e,) in db.session.query(Employee.emp_id).filter_by(active=False).all()}
    people = OrderedDict()

    def person(emp_id, name):
        k = person_key(emp_id, name)
        if k[0] == "id" and k[1] in excluded:
            return None
        if k not in people:
            people[k] = {"key": k, "emp_id": norm_emp_id(emp_id), "name": name or "", "respondent": None, "tasks": [], "monthly": [], "workplace_ids": set(),
                         "workplace_id": None, "placed_by": None}
        return people[k]

    def place(p, workplace_id, period, at):
        if not workplace_id:
            return
        p["workplace_ids"].add(workplace_id)
        key = (period or "", at or datetime.min)
        if p["placed_by"] is None or key >= p["placed_by"]:
            p["workplace_id"], p["placed_by"] = workplace_id, key

    for t in Task.query.order_by(Task.created_at, Task.id).all():
        p = person(t.respondent.emp_id, t.respondent.name) if t.respondent is not None else None
        if p is None:
            continue
        p["respondent"] = p["respondent"] or t.respondent
        p["tasks"].append(t)
        place(p, t.workplace_id, _period_of(t.created_at), t.created_at)
    for m in MonthlyResponse.query.order_by(MonthlyResponse.period.desc(), MonthlyResponse.id.desc()).all():
        p = person(m.emp_id, m.name)
        if p is None:
            continue
        p["monthly"].append(m)
        place(p, m.workplace_id, m.period, m.created_at)
    for r in Respondent.query.order_by(Respondent.id).all():
        p = people.get(person_key(r.emp_id, r.name))
        if p is not None and p["respondent"] is None:
            p["respondent"] = r
    return people

def latest_stance(responses):
    for m in responses:
        if m.answer("stance"):
            return m.answer("stance"), m
    return "", None

def stance_since():
    return shift_period(current_period(), 1 - C.STANCE_MONTHS)

def person_stance(emp_id):
    if not emp_key(emp_id):
        return "", None
    rows = (MonthlyResponse.query.filter(same_emp_id(MonthlyResponse.emp_id, emp_id), MonthlyResponse.period >= stance_since())
            .order_by(MonthlyResponse.period.desc(), MonthlyResponse.id.desc()).all())
    return latest_stance(rows)

# ----- 人財（回答した人ごとの意欲・自主改善。人財一覧・ダッシュボード・出力で使う） -----
def _positive(last_check, stance, stance_row):
    if last_check is not None and (stance_row is None or last_check >= (stance_row.created_at or datetime.min)):
        return True
    return stance in C.MONTHLY_KPI["self_positive"]

_TEAM_TEXT_FIELDS = ("assignee", "progress_note", "result_note") + tuple("ecrs_" + key for key, _label, _q in ECRS)


def _team_touched(t):
    assignment = t.assignment or "未定"
    by_team = assignment not in ("未定", "自主改善") or (assignment == "自主改善" and t.self_improve not in C.SELF_IMPROVE_POSITIVE)
    return bool(by_team or t.verified or (t.decision or "未定") != "未定" or t.after_minutes is not None or t.steps_done_list
                or any((getattr(t, f) or "").strip() for f in _TEAM_TEXT_FIELDS) or t.stage_logs or t.ai_extra_dict.get("info_edited_at"))

def _accompanied(t):
    return t.assignment == "自主改善" and (t.stage_index > 0 or _team_touched(t))

def dx_people(include_excluded=False):
    names = {emp_key(e.emp_id): e.name for e in Employee.query.all() if e.name}
    places = {w.id: w for w in Workplace.query.all()}
    wish_rank = {opt: i for i, opt in enumerate(C.DX_WISH_OPTIONS)}
    stance_rank = {opt: i for i, opt in enumerate(C.STANCE_OPTIONS)}
    since = stance_since()
    rows = []
    for p in answered_people(include_excluded).values():
        r, tasks, monthly = p["respondent"], p["tasks"], p["monthly"]
        latest = monthly[0] if monthly else None
        checked = [t for t in tasks if t.self_improve in C.SELF_IMPROVE_POSITIVE]
        accompanied = [t for t in tasks if _accompanied(t)]
        stance, stance_row = latest_stance(monthly)
        recent, recent_row = latest_stance([m for m in monthly if m.period >= since])
        last_check = max((t.created_at or datetime.min for t in checked), default=None)
        asked_at = (recent_row.created_at or datetime.min) if recent in C.MONTHLY_KPI["ask_positive"] else None
        newest_ask = asked_at is not None and (last_check is None or asked_at > last_check)
        later_ask = newest_ask and last_check is not None
        review = newest_ask and any(asked_at > (t.created_at or datetime.min) for t in accompanied)
        want_row = next((m for m in monthly if m.answer("wants") == "ある" and task_names(m.answer("wants_tasks"))), None)
        # 勤務形態と班は同じ回答から取る（別々に取ると、交代勤務から普通勤務に変えた人が「普通勤務・2班」になる）
        pattern_row = r if r is not None and r.work_pattern else next((m for m in monthly if m.work_pattern), None)
        p.update(
            name=(r.name if r is not None else "") or (latest.name if latest else "") or p["name"] or names.get(p["key"][1], ""),
            workplace=places.get(p["workplace_id"]) or (r.workplace if r is not None else None),
            work_pattern=pattern_row.work_pattern if pattern_row is not None else "",
            shift_team=clean_team(pattern_row.work_pattern, pattern_row.shift_team) if pattern_row is not None else "",
            wish=C.SELF_IMPROVE_YES if checked else (C.SELF_IMPROVE_UNCHECKED if tasks else ""),
            wish_note=C.SELF_IMPROVE_LATER_ASK if later_ask or review else "",
            wish_hint=C.ASSIGNMENT_REVIEW if review else "",
            task_count=len(tasks), checked_count=len(checked), accompanied_count=len(accompanied), minutes=sum(t.monthly_minutes or 0 for t in tasks),
            target_tasks=[{"task": t, "label": C.BUILD_STAGE_SELF if t in accompanied else "希望"} for t in tasks if t in checked or t.assignment == "自主改善"],
            stance_latest=stance, stance_period=stance_row.period if stance_row else "", stance_label=period_label(stance_row.period) if stance_row else "",
            stance_old=stance_row is not None and stance_row.period < since,
            self_positive_count=sum(1 for m in monthly if m.answer("stance") in C.MONTHLY_KPI["self_positive"]),
            positive=_positive(last_check, recent, recent_row) or bool(accompanied),
            monthly_wants=monthly_task_names(want_row.answer("wants_tasks")) if want_row else [],
            monthly_wants_id=want_row.id if want_row else None, monthly_wants_period=want_row.period if want_row else "",
            monthly_wants_label=period_label(want_row.period) if want_row else "",
        )
        p["workplace_id"] = p["workplace"].id if p["workplace"] is not None else None
        p["wish_positive"] = p["wish"] in C.SELF_IMPROVE_POSITIVE and not later_ask
        rows.append(p)
    rows.sort(key=lambda p: (not p["positive"], wish_rank.get(p["wish"], 9), 9 if p["stance_old"] else stance_rank.get(p["stance_latest"], 9), p["workplace_id"] or 0, p["name"]))
    return rows

# ----- 次のアクション提案（ルールベース） -----
def suggest_actions(limit=10):
    suggestions = []

    def add(kind, title, detail, endpoint=None, **params):
        suggestions.append({"kind": kind, "title": title, "detail": detail, "url": (endpoint, params)})

    tasks = Task.query.all()

    for t in candidate_tasks(limit=3):
        add("案件", f"月間 {fmt_num((t.monthly_minutes or 0) / 60, 1)} 時間の「{t.name}」を優先案件に",
            f"改善希望: {t.wish or '－'}／困りごと: {'・'.join(t.pains_list) or '－'}。標準手順（アウトプット確認 → 目的 → ECRS → 自動化）で検討してください。", "cases.detail", task_id=t.id)

    unknown = [t for t in tasks if t.is_elimination_candidate and t.status != "完了"]
    if unknown:
        names = "、".join(t.name for t in unknown[:3])
        add("ECRS 排除", f"廃止・統合候補の業務が {len(unknown)} 件あります",
            f"{names} など。目的・利用者が分からない、何のためか分からない、同じ情報を何度も入力する業務です。アウトプットが本当に使われているかを確かめ、使われていなければ廃止、重なっていれば統合を検討してください。", "cases.index", filter="elimination")

    dup_inputs = duplicate_input_tasks()
    total_dup = len({t.id for _, v in dup_inputs for t in v})
    if total_dup:
        top_src = dup_inputs[0][0]
        add("ECRS 結合", f"「同じ情報を何度も入力する」業務が {total_dup} 件あります",
            f"入力元「{top_src}」からの入力が最多。発生源で一度だけ入力する仕組みや、入力の共通化を検討してください。", "bizmap.index", _anchor="tab-dup")

    for group in duplicate_output_groups()[:2]:
        add("ECRS 結合", f"同じアウトプット「{group['output']}」を {len(group['tasks'])} 人が作成しています",
            f"合計 月間 {fmt_num(group['minutes'] / 60, 1)} 時間。1つにまとめる、または上流で自動生成する統合候補です。", "bizmap.index", _anchor="tab-dup")

    quiet = [w["workplace"].name for w in workplace_stats() if not w["ever_answered"]]
    if quiet:
        add("回答促進", f"まだ回答のないGr・役割: {'、'.join(quiet)}",
            "月次アンケートの回答も自動化したい業務の登録もまだありません。推進メンバーからそのGr・役割の人に声をかけ、回答をお願いしてください。")

    return suggestions[:limit]

# ----- 月次アンケートの集計（〇月度ごと・時系列） -----
def _period_of(dt):
    return dt.strftime("%Y-%m") if dt else None

def member_rows():
    answered = defaultdict(set)
    for emp_id, period in db.session.query(MonthlyResponse.emp_id, MonthlyResponse.period).all():
        answered[emp_key(emp_id)].add(period)
    considered, first_task = Counter(), {}
    for emp_id, created in db.session.query(Respondent.emp_id, Task.created_at).join(Task, Task.respondent_id == Respondent.id).all():
        key = emp_key(emp_id)
        considered[key] += 1
        p = _period_of(created)
        if p and (key not in first_task or p < first_task[key]):
            first_task[key] = p
    first_resp = {}
    for r in Respondent.query.order_by(Respondent.id).all():
        first_resp.setdefault(emp_key(r.emp_id), r)
    rows = []
    for e in Employee.query.order_by(Employee.emp_id).all():
        key = emp_key(e.emp_id)
        periods = answered.get(key, set())
        starts = [p for p in (_period_of(e.created_at), min(periods) if periods else None, first_task.get(key)) if p]
        resp = first_resp.get(key)
        place = resp if resp is not None and resp.workplace_id else e
        rows.append({"emp": e, "answered": periods, "since": min(starts) if starts else None, "considered": considered.get(key, 0),
                     "deletable": not periods and not considered.get(key),
                     "workplace": place.workplace.name if place.workplace is not None else "", "work_pattern": place.work_pattern or "",
                     "shift_team": clean_team(place.work_pattern, place.shift_team)})
    return rows

def member_periods():
    periods = {x.period for x in MonthlySurvey.query.all()} | {p for (p,) in db.session.query(MonthlyResponse.period).distinct().all()}
    return sorted(p for p in periods if p and p <= current_period())

def exclusion_spans(emp):
    spans = [(x[0], x[1]) for x in _json_typed(emp.excluded_spans, []) if isinstance(x, list) and len(x) == 2 and all(isinstance(v, str) for v in x) and x[0] < x[1]]
    if emp.active is False:
        spans.append((_period_of(emp.excluded_at) or "", None))
    return spans

def _merge_spans(spans):
    out = []
    for start, end in sorted((a, b) for a, b in spans if b is not None and a < b):
        if out and start <= out[-1][1]:
            out[-1][1] = max(out[-1][1], end)
        else:
            out.append([start, end])
    return out

def set_member_excluded(emp, excluded):
    now = datetime.now()
    if excluded and emp.active is not False:
        emp.active, emp.excluded_at = False, now
    elif not excluded and emp.active is False:
        start, end = _period_of(emp.excluded_at) or "", _period_of(now)
        if start < end:
            emp.excluded_spans = json.dumps(_merge_spans(exclusion_spans(emp)[:-1] + [(start, end)]))
        emp.active, emp.excluded_at = True, None

def member_in(emp, period):
    return not any(start <= period and (end is None or period < end) for start, end in exclusion_spans(emp))

def member_status(row, period):
    if row["since"] is not None and period < row["since"]:
        return "before"
    if not member_in(row["emp"], period):
        return "out"
    return "yes" if period in row["answered"] else "no"

def member_stats(rows, periods):
    stats = {}
    for p in periods:
        marks = [member_status(r, p) for r in rows]
        members, answered = marks.count("yes") + marks.count("no"), marks.count("yes")
        stats[p] = {"members": members, "answered": answered, "rate": (answered / members * 100.0) if members else None}
    return stats

def answer_rate(rs, key, positive, empty=None):
    """その設問に答えた人のうち、positive のどれかを選んだ人の割合（%）。答えた人がいなければ empty"""
    answered = [r for r in rs if r.answer(key)]
    return len([r for r in answered if r.answer(key) in positive]) / len(answered) * 100.0 if answered else empty

def monthly_summary():
    """月度ごとの回答のまとめ（ダッシュボードの月次の指標と、アンケートの推移に使う）"""
    periods, by_period = _responses_by_period()
    member = member_stats(member_rows(), periods)
    kpi = C.MONTHLY_KPI
    return [{"period": p, "label": period_label(p), "n": len(by_period[p]), "response_rate": member[p]["rate"], "member_answered": member[p]["answered"],
             "has_rate": answer_rate(by_period[p], "has", kpi["has_positive"], 0.0), "hours_month": _hours_month(by_period[p]),
             "self_rate": answer_rate(by_period[p], "stance", kpi["self_positive"])} for p in periods]

def _responses_by_period():
    """回答のある月度（古い順）と、月度ごとの回答"""
    by_period = defaultdict(list)
    for r in MonthlyResponse.query.all():
        by_period[r.period].append(r)
    periods = sorted(by_period)
    return periods, {p: by_period[p] for p in periods}

def _hours_month(responses):
    return sum(r.hours_shift * C.SHIFTS_PER_MONTH for r in responses)


def monthly_question_stats(survey, responses):
    stats = []
    for q in survey.questions:
        key = q["key"]
        if q["type"] == "choice":
            counts = Counter(r.answer(key) for r in responses if r.answer(key))
            n = sum(counts.values())
            options = list(q.get("options", []))
            options += [o for o in counts if o not in options]
            label_of = dict(zip(q.get("options") or [], option_labels(q)))
            stats.append(
                {
                    "q": q,
                    "n": n,
                    "options": options,
                    "labels": [label_of.get(o, o) for o in options],
                    "counts": [counts.get(o, 0) for o in options],
                    "percents": [round_half_up(counts.get(o, 0) / n * 100) if n else 0 for o in options],
                }
            )
        else:
            items = [(r.name, r.workplace.name if r.workplace else "", r.answer(key)) for r in responses if r.answer(key).strip()]
            stats.append({"q": q, "n": len(items), "items": items})
    return stats

# ----- アンケート結果分析（時系列分析・月別分析） -----
SURVEY_METRICS = [
    {"key": "n", "label": "回答者数", "unit": "人", "digits": 0, "better": "up", "tip": "その月度に回答した人の数（対象外の人の回答も含む）"},
    {"key": "response_rate", "label": "回答率", "unit": "%", "digits": 0, "better": "up", "tip": "回答した対象者 ÷ 対象者。対象者は人財一覧の人のうち、その月末に対象外でない人（対象者になる前の月は数えない）"},
    {"key": "has_rate", "label": "PCの定型・定期業務あり率", "unit": "%", "digits": 0, "better": "down", "tip": "①で「ある」と答えた人 ÷ ①に答えた人"},
    {"key": "hours_month", "label": "推計 月間時間", "unit": "h", "digits": 0, "better": "down", "tip": f"1シフトあたりの時間（区分の中央値）× {SHIFTS_PER_MONTH}（1か月の出勤日数の目安）の合計"},
    {"key": "hours_per_person", "label": "1人あたり 月間時間", "unit": "h", "digits": 1, "better": "down", "tip": "推計 月間時間 ÷ ①で「ある」と答えた人"},
    {"key": "decreased_rate", "label": "減った率", "unit": "%", "digits": 0, "better": "up", "tip": "先月と比べて「減った」と答えた人 ÷ その設問に答えた人"},
    {"key": "increased_rate", "label": "増えた率", "unit": "%", "digits": 0, "better": "down", "tip": "先月と比べて「増えた」と答えた人 ÷ その設問に答えた人"},
    {"key": "wants_rate", "label": "自動化したい率", "unit": "%", "digits": 0, "better": "", "tip": "なくしたい・自動化したい業務が「ある」と答えた人 ÷ その設問に答えた人"},
    {"key": "ask_rate", "label": "依頼したい率", "unit": "%", "digits": 0, "better": "", "tip": "進め方で「改善チームに依頼したい」と答えた人 ÷ 進め方に答えた人"},
    {"key": "together_rate", "label": "一緒に取り組みたい率", "unit": "%", "digits": 0, "better": "", "tip": "進め方で「学びながら改善チームと一緒に取り組みたい」と答えた人 ÷ 進め方に答えた人"},
    {"key": "self_only_rate", "label": "自分で取り組みたい率", "unit": "%", "digits": 0, "better": "", "tip": "進め方で「自分で取り組みたい」と答えた人 ÷ 進め方に答えた人"},
]
SURVEY_METRIC = {m["key"]: m for m in SURVEY_METRICS}
SURVEY_KPI_KEYS = ("n", "response_rate", "has_rate", "hours_month", "hours_per_person", "wants_rate")
SURVEY_PATTERN_ORDER = list(WORK_PATTERNS) + [f"{SHIFT_PATTERN} {t}" for t in SHIFT_TEAMS] + ["未設定"]
SURVEY_DIMS = (("wp", "Gr・役割"), ("pattern", "勤務形態・班"))
SURVEY_RANGES = ((3, "直近3か月"), (6, "直近6か月"), (12, "直近12か月"), (0, "すべて"))
HOURS_BANDS = ["なし"] + list(MONTHLY_TREND_GROUPS["hours"]) + ["未回答"]
SURVEY_TASK_ROWS = 40


def survey_pattern_groups(pattern, team):
    """勤務形態・班の区分。交代勤務の人は「交代勤務」と「交代勤務 1班」などの両方に入る"""
    if pattern not in C.WORK_PATTERNS:
        return ["未設定"]
    team = clean_team(pattern, team)
    return [pattern] + ([f"{C.SHIFT_PATTERN} {team}"] if team else [])

def _survey_groups(dim, r):
    if dim == "wp":
        return [r.workplace.name if r.workplace else "未設定"]
    return survey_pattern_groups(r.work_pattern, r.shift_team)

def _member_groups(dim, row):
    if dim == "wp":
        return [row["workplace"] or "未設定"]
    return survey_pattern_groups(row["work_pattern"], row["shift_team"])

def _survey_group_names(dim, responses, member):
    if dim != "wp":
        return list(C.SURVEY_PATTERN_ORDER)
    names = [w.name for w in _workplaces()]
    extra = sorted({g for r in responses for g in _survey_groups(dim, r)} | {g for row in member for g in _member_groups(dim, row)})
    return names + [x for x in extra if x not in names and x != "未設定"] + ["未設定"]

def survey_metrics(rs):
    """回答の集まりの指標（割合は、その設問に答えた人が分母。答えた人がいなければ None）"""
    kpi = C.MONTHLY_KPI
    has_n = len([r for r in rs if r.answer("has") in kpi["has_positive"]])
    hours = _hours_month(rs)
    return {
        "n": len(rs), "has_rate": answer_rate(rs, "has", kpi["has_positive"]), "hours_month": hours if rs else None, "hours_per_person": hours / has_n if has_n else None,
        "decreased_rate": answer_rate(rs, "trend", kpi["trend_decreased"]), "increased_rate": answer_rate(rs, "trend", kpi["trend_increased"]),
        "wants_rate": answer_rate(rs, "wants", kpi["wants_positive"]), "ask_rate": answer_rate(rs, "stance", kpi["ask_positive"]),
        "together_rate": answer_rate(rs, "stance", kpi["together_positive"]), "self_only_rate": answer_rate(rs, "stance", kpi["self_only"]),
        "reason_count": len([r for r in rs if r.answer("decreased_reason").strip()]), "new_count": len([r for r in rs if r.answer("new_tasks").strip()]),
        "comment_count": len([r for r in rs if (r.comment or "").strip()]),
    }

def survey_response_rates(member, periods, dim):
    """区分（wp / pattern）ごとの対象者・回答した対象者・回答率（数え方は member_stats と同じ）。{区分: {月度: {...}}}"""
    groups = defaultdict(list)
    for row in member:
        for grp in _member_groups(dim, row):
            groups[grp].append(row)
    return {grp: member_stats(rows, periods) for grp, rows in groups.items()}

def _with_rate(m, cell):
    cell = cell or {}
    m.update(response_rate=cell.get("rate"), members=cell.get("members", 0), member_answered=cell.get("answered", 0))
    return m

def _answered_both(prev_rs, rs):
    """前の月度と両方に答えた人の（前の月度の回答, その月度の回答）"""
    before = {emp_key(r.emp_id): r for r in prev_rs}
    return [(before[emp_key(r.emp_id)], r) for r in rs if emp_key(r.emp_id) in before]

def survey_person_changes(prev_rs, rs):
    """前の月度と両方に答えた人の、1シフトあたり時間の増減（本人どうしで比べる）"""
    return Counter("down" if r.hours_shift < b.hours_shift else "up" if r.hours_shift > b.hours_shift else "same" for b, r in _answered_both(prev_rs, rs))

def hours_band(r):
    if r.answer("has") not in C.MONTHLY_KPI["has_positive"]:
        return "なし" if r.answer("has") else "未回答"
    return next((band for band, labels in C.MONTHLY_TREND_GROUPS["hours"].items() if r.answer("hours") in labels), "未回答")

def _transition(prev_rs, rs, of, order):
    counts = Counter((of(b), of(r)) for b, r in _answered_both(prev_rs, rs))
    used = [x for x in order if any(x in pair for pair in counts)]
    return {"labels": used, "rows": [[counts.get((a, b), 0) for b in used] for a in used]}

def survey_mentioned_tasks(rs):
    """回答で挙げられた業務名（行っている・なくしたい）。人数・なくしたい人数・挙げた月数・主な Gr・役割・登録の有無"""
    vocab = map_vocab()
    registered = {k for t in Task.query.all() for k in task_name_keys(t, vocab)}
    found = {}
    for r in rs:
        person = emp_key(r.emp_id)
        for field in ("task_names", "wants_tasks"):
            for raw in task_names(r.answer(field)):
                name = mask_person_names(raw, vocab).strip()
                k = name_key(name)
                if len(k) < 2:
                    continue
                row = found.setdefault(k, {"name": name, "people": set(), "wants": set(), "periods": set(), "wps": Counter()})
                if person not in row["people"]:
                    row["wps"][r.workplace.name if r.workplace else "未設定"] += 1
                row["people"].add(person)
                row["periods"].add(r.period)
                if field == "wants_tasks":
                    row["wants"].add(person)
    rows = [{"name": x["name"], "people": len(x["people"]), "wants": len(x["wants"]), "months": len(x["periods"]),
             "wps": "・".join(w for w, _n in x["wps"].most_common(3)), "registered": pending_key(x["name"], vocab) in registered}
            for x in found.values()]
    rows.sort(key=lambda x: (-x["people"], -x["wants"], x["name"]))
    return {"rows": rows[:C.SURVEY_TASK_ROWS], "total": len(rows), "registered": sum(1 for x in rows if x["registered"])}

def survey_question_trends(periods, by_period=None):
    """選択式の設問ごとの、月度ごとの選択肢の割合（基本設問と、追加した設問）。時間は30分・1時間・2時間・4時間の区切りにまとめる"""
    by_period = _responses_by_period()[1] if by_period is None else by_period
    surveys = {x.period: x for x in MonthlySurvey.query.filter(MonthlySurvey.period.in_(list(periods))).all()} if periods else {}
    questions = OrderedDict((q["key"], q) for q in C.MONTHLY_CORE_QUESTIONS if q["type"] == "choice")
    for p in periods:
        for q in (surveys[p].questions if p in surveys else []):
            if q.get("type") == "choice" and q.get("key") not in C.MONTHLY_CORE_KEYS:
                old = questions.get(q["key"])
                options = list(old["options"]) if old else []
                questions[q["key"]] = dict(q, options=options + [o for o in q.get("options") or [] if o not in options])
    out = []
    for key, q in questions.items():
        group = C.MONTHLY_TREND_GROUPS.get(key)
        to_band = {label: band for band, labels in group.items() for label in labels} if group else None
        counters = []
        for p in periods:
            values = [r.answer(key) for r in by_period.get(p, []) if r.answer(key)]
            counters.append(Counter(to_band[v] for v in values if v in to_band) if to_band else Counter(values))
        n_list = [sum(c.values()) for c in counters]
        if not any(n_list):
            continue
        options = list(group) if group else list(q.get("options") or [])
        options = list(dict.fromkeys(options + [o for c in counters for o in c]))
        out.append({
            "key": key, "q": q, "label": C.MONTHLY_KPI_LABELS.get(key, ""),
            "note": "30分・1時間・2時間・4時間の区切りにまとめて表示。細かい区分は月別分析で見られます" if group else "",
            "periods": list(periods), "labels": [period_label(p) for p in periods], "n": n_list,
            "series": [{"option": o, "percents": [round_half_up(c.get(o, 0) / n * 100) if n else 0 for c, n in zip(counters, n_list)]} for o in options],
        })
    return out

def _prev_period(all_periods, by_period, period):
    """その月度より前で、回答のあるいちばん新しい月度と、その回答"""
    prev = max((x for x in all_periods if x < period), default=None)
    return prev, (by_period.get(prev, []) if prev else [])

def _group_rows(dim, member, periods, by_period):
    """区分（Gr・役割／勤務形態・班）ごとの、月度ごとの指標。回答も対象者もない区分は出さない"""
    rr = survey_response_rates(member, periods, dim)
    responses = [r for p in periods for r in by_period.get(p, [])]
    rows = []
    for name in _survey_group_names(dim, responses, member):
        cells = [_with_rate(survey_metrics([r for r in by_period.get(p, []) if name in _survey_groups(dim, r)]), rr.get(name, {}).get(p)) for p in periods]
        if any(c["n"] or c["members"] for c in cells):
            rows.append({"name": name, "cells": cells})
    return rows

def survey_trend_analysis(periods, loaded=None):
    """時系列分析: 選んだ期間の月度ごとの指標・回答の続き具合・本人の変化・属性別の推移・挙げられた業務・設問ごとの推移"""
    all_periods, by_period = loaded or _responses_by_period()
    member = member_rows()
    rates = member_stats(member, periods)
    first = periods[0] if periods else None
    seen = {emp_key(r.emp_id) for p in all_periods if first and p < first for r in by_period[p]}
    months = []
    for p in periods:
        rs = by_period.get(p, [])
        prs = _prev_period(all_periods, by_period, p)[1]
        keys, pkeys = {emp_key(r.emp_id) for r in rs}, {emp_key(r.emp_id) for r in prs}
        m = _with_rate(survey_metrics(rs), rates.get(p))
        changes = survey_person_changes(prs, rs)
        hours_by = Counter()
        for r in rs:
            hours_by[r.work_pattern if r.work_pattern in C.WORK_PATTERNS else "未設定"] += r.hours_shift * C.SHIFTS_PER_MONTH
        m.update(period=p, label=period_label(p), first_time=len(keys - seen), continued=len(keys & pkeys),
                 stopped=len(pkeys - keys), change_down=changes["down"], change_same=changes["same"], change_up=changes["up"],
                 hours_by_pattern={k: round_half_up(hours_by.get(k, 0.0), 1) for k in list(C.WORK_PATTERNS) + ["未設定"]})
        seen |= keys
        months.append(m)
    matrix = {dim: {"label": label, "rows": _group_rows(dim, member, periods, by_period)} for dim, label in C.SURVEY_DIMS}
    return {"months": months, "matrix": matrix, "tasks": survey_mentioned_tasks([r for p in periods for r in by_period.get(p, [])]),
            "questions": survey_question_trends(periods, by_period)}

def survey_month_analysis(period, survey=None, loaded=None):
    """月別分析: その月度の指標（前の月度との差）・属性別・本人の変化・時間の分布・クロス集計の材料・挙げられた業務"""
    all_periods, by_period = loaded or _responses_by_period()
    rs = by_period.get(period, [])
    prev, prs = _prev_period(all_periods, by_period, period)
    member = member_rows()
    rates = member_stats(member, [x for x in (prev, period) if x])
    now = _with_rate(survey_metrics(rs), rates.get(period))
    before = _with_rate(survey_metrics(prs), rates.get(prev)) if prev else None
    groups = {dim: {"label": label, "rows": [dict(x["cells"][0], name=x["name"]) for x in _group_rows(dim, member, [period], by_period)]} for dim, label in C.SURVEY_DIMS}
    changes = survey_person_changes(prs, rs)
    hours = Counter(r.answer("hours") for r in rs if r.answer("hours"))
    questions = [q for q in (survey.questions if survey else []) if q.get("type") == "choice"]
    cross = {
        "questions": [{"key": q["key"], "text": q["text"], "options": list(q.get("options") or []), "labels": option_labels(q)} for q in questions],
        "dims": [{"key": k, "label": v} for k, v in C.SURVEY_DIMS],
        "records": [{"wp": _survey_groups("wp", r), "pattern": _survey_groups("pattern", r), "a": {q["key"]: r.answer(q["key"]) for q in questions if r.answer(q["key"])}} for r in rs],
    }
    return {
        "prev": prev, "prev_label": period_label(prev) if prev else "", "now": now, "before": before, "groups": groups,
        "changes": {"down": changes["down"], "same": changes["same"], "up": changes["up"], "total": sum(changes.values())},
        "has_moves": _transition(prs, rs, lambda r: r.answer("has") or "未回答", ["ある", "ない", "未回答"]),
        "band_moves": _transition(prs, rs, hours_band, C.HOURS_BANDS),
        "hours": {"labels": [o for o in C.MONTHLY_HOURS_OPTIONS if hours.get(o)], "counts": [hours[o] for o in C.MONTHLY_HOURS_OPTIONS if hours.get(o)]},
        "cross": cross, "tasks": survey_mentioned_tasks(rs),
    }


# ===== 着手の順番と予定時期（順番待ちの案件を、着手優先度の高い順に並べる） =====
START_CAPACITY_KEY = "starts_per_month"
START_CAPACITY_DEFAULT = 2
PRIORITY_RANK = {"高": 0, "中": 1, "低": 2}
DETAIL_HIGH = 0.75


def starts_per_month():
    """1か月に着手できる件数（管理画面で変えられる。予定時期の目安の計算に使う）"""
    return max(1, min(99, _int_or(str(Setting.get(START_CAPACITY_KEY, START_CAPACITY_DEFAULT) or "").strip(), START_CAPACITY_DEFAULT)))


def start_queue(tasks=None):
    """順番待ち（状態が「受付」）の案件を、着手する順に並べる: 着手優先度の高い順 → 月間の時間が長い順 → 登録の早い順"""
    tasks = Task.query.filter(Task.status == "受付").all() if tasks is None else [t for t in tasks if t.status == "受付"]
    return sorted(tasks, key=lambda t: (PRIORITY_RANK.get(t.ai_priority or "", 3), -(t.monthly_minutes or 0), t.created_at or datetime.max, t.id or 0))


def start_month(rank, today=None):
    """順番 rank（1 始まり）の案件に着手する月の目安。来月から、1か月に着手できる件数ずつ進む"""
    today = today or datetime.now()
    months = today.year * 12 + today.month - 1 + (rank - 1) // starts_per_month() + 1
    return f"{months // 12}年{months % 12 + 1}月ごろ"


def start_plan():
    """順番待ちの案件ごとの着手順番と予定時期: {task.id: {"rank", "total", "month", "priority"}}。順番は Gr・役割で絞らず、全体で数える"""
    queue = start_queue()
    return {t.id: {"rank": i, "total": len(queue), "month": start_month(i), "priority": t.ai_priority or ""} for i, t in enumerate(queue, 1)}


def start_plan_tip():
    return ("順番は、AI が判定した着手優先度（高・中・低）の高い順です。同じ優先度なら月間の時間が長い順、それも同じなら登録の早い順に並べます。"
            f"予定時期は、1か月に着手できる件数（いまは {starts_per_month()} 件）から計算した目安で、ほかの業務の登録や優先度の見直しで前後します。")


def flow_detail(steps):
    """聞き取った流れの具体さ（0〜1）。手順の数と、手順ごとに「何を受け取り・どこで・何を作ってだれに渡すか」が書けている割合"""
    steps = [x for x in steps or [] if isinstance(x, dict) and str(x.get("action") or "").strip()]
    if not steps:
        return 0.0

    def filled(x):
        got = bool(step_receives(x) or str(x.get("input") or "").strip())
        where = bool(str(x.get("system") or "").strip())
        made = bool(str(x.get("output") or "").strip() or str(x.get("to") or "").strip())
        return (got + where + made) / 3
    return round(min(len(steps), 4) / 4 * 0.4 + sum(filled(x) for x in steps) / len(steps) * 0.6, 2)


# ----- 案件進捗のボード（開始 → 要求定義 → 要件定義 → 作成/伴走 → テスト → 確認 → 完了。順番待ちは着手の順） -----
def board_data(tasks):
    def since(t):
        return t.stage_since or datetime.min

    active = sorted([t for t in tasks if t.status == "対応中"], key=lambda t: (t.stage_index, since(t)), reverse=True)
    hold = sorted([t for t in tasks if t.status == "保留"], key=since, reverse=True)
    done = sorted([t for t in tasks if t.status == "完了"], key=lambda t: t.completed_at or since(t), reverse=True)
    waiting = start_queue(tasks)
    return {
        "active": active,
        "hold": hold,
        "done": done,
        "done_shown": done[:8],
        "waiting": waiting,
    }

# ===== 業務マップの区分（作業のだれ・情報の媒体・情報の流れの方法・仕事の流れの引き継ぎ方。管理画面で変えられる） =====
MAP_VOCAB_KEY = "map_vocab"
VOCAB_GROUPS = ("actors", "media", "methods")
SHAPE_CHOICES = OrderedDict([("doc", "書類（下が波）"), ("cyl", "円柱"), ("stadium", "丸い端")])
DIRECTION_CHOICES = OrderedDict([("push", "前が伝えに行く"), ("pull", "後ろが取りに行く"), ("", "決めない")])
METHOD_KIND_CHOICES = OrderedDict([("channel", "渡し方"), ("place", "置き場")])
USER_CHOICES = OrderedDict([("職場内", "職場内"), ("上司", "上司"), ("他部署", "他部署"), ("顧客・社外", "顧客・社外"), ("分からない", "分からない"), ("", "なし")])
ICON_CHOICES = [
    "bi-file-earmark-excel-fill", "bi-file-earmark-word-fill", "bi-file-earmark-ppt-fill", "bi-file-earmark-pdf-fill", "bi-filetype-csv",
    "bi-file-earmark-text-fill", "bi-file-earmark", "bi-file-earmark-image-fill", "bi-database-fill", "bi-globe2", "bi-envelope-fill",
    "bi-chat-dots-fill", "bi-chat-quote-fill", "bi-easel-fill", "bi-telephone-fill", "bi-phone-fill", "bi-person-fill", "bi-person-walking", "bi-person-badge-fill",
    "bi-people-fill", "bi-building", "bi-briefcase-fill", "bi-truck", "bi-cpu-fill", "bi-question-circle-fill", "bi-question-square",
    "bi-folder-fill", "bi-printer-fill", "bi-clipboard-check-fill", "bi-camera-fill", "bi-usb-drive-fill", "bi-shop",
]
DEFAULT_MAP_VOCAB = {
    "actors": [
        {"key": "external", "label": "社外・顧客", "words": "顧客、社外、取引先、お客、仕入先、協力会社、外注、業者、メーカー、外部", "exclude": "作業者", "icon": "bi-briefcase-fill", "user": "顧客・社外"},
        {"key": "dept", "label": "他部署", "words": "他部署、部署、倉庫、購買、営業、総務、経理、人事、品証、品質保証、～課、～係、～センター、～グループ", "exclude": "", "icon": "bi-building", "user": "他部署"},
        {"key": "boss", "label": "上司・役職", "words": "上司、上長、課長、係長、部長、班長、職長、組長、工場長、リーダー、主任、次長、副課長", "exclude": "", "icon": "bi-person-badge-fill", "user": "上司"},
        {"key": "team", "label": "職場内", "words": "職場、チーム、メンバー、全員、みんな、本人、自分、担当、作業者、検査員、オペレーター、オペレータ、課内、班内、同僚、先輩、後輩、ライン、前の勤務、次の勤務", "exclude": "オンライン", "icon": "bi-people-fill", "user": "職場内"},
        {"key": "system", "label": "システム（自動）", "words": "自動、RPA、マクロ、バッチ", "exclude": "", "icon": "bi-cpu-fill", "user": ""},
        {"key": "unknown", "label": "不明", "words": "不明、分からない、わからない", "exclude": "", "icon": "bi-question-circle-fill", "user": "分からない"},
    ],
    "media": [
        {"key": "excel", "label": "Excel", "words": "Excel、エクセル、xlsx、xlsm、xls、スプレッドシート、表計算", "exclude": "", "icon": "bi-file-earmark-excel-fill", "shape": "doc", "method": "folder"},
        {"key": "word", "label": "Word", "words": "Word、ワード、docx", "exclude": "パスワード、キーワード", "icon": "bi-file-earmark-word-fill", "shape": "doc", "method": "folder"},
        {"key": "ppt", "label": "PowerPoint", "words": "PowerPoint、パワーポイント、パワポ、ppt、pptx、スライド", "exclude": "", "icon": "bi-file-earmark-ppt-fill", "shape": "doc", "method": "folder"},
        {"key": "pdf", "label": "PDF", "words": "PDF", "exclude": "", "icon": "bi-file-earmark-pdf-fill", "shape": "doc", "method": "folder"},
        {"key": "csv", "label": "CSV", "words": "CSV", "exclude": "", "icon": "bi-filetype-csv", "shape": "doc", "method": "folder"},
        {"key": "paper", "label": "紙・帳票", "words": "紙、帳票、伝票、用紙、手書き、印刷、プリント、チェックシート、チェック表、記録表、メモ", "exclude": "", "icon": "bi-file-earmark-text-fill", "shape": "doc", "method": "hand"},
        {"key": "photo", "label": "写真・画像", "words": "写真、画像、スクリーンショット、スクショ", "exclude": "", "icon": "bi-file-earmark-image-fill", "shape": "doc", "method": "folder"},
        {"key": "system", "label": "システムのデータ", "words": "システム、DB、データベース、SAP、基幹、MES、ERP、Access、サーバ、データ、モニタ、モニター、画面、端末、ディスプレイ、タブレット、表示器、表示盤、パネル、HMI", "exclude": "ファイルサーバ", "icon": "bi-database-fill", "shape": "cyl", "method": "system"},
        {"key": "web", "label": "Web", "words": "Web、ウェブ、ホームページ、サイト、ブラウザ、ポータル、イントラ、URL", "exclude": "", "icon": "bi-globe2", "shape": "stadium", "method": "system"},
        {"key": "mail", "label": "メール本文", "words": "メール本文、～メール", "exclude": "", "icon": "bi-envelope-fill", "shape": "stadium", "method": "mail"},
        {"key": "chat", "label": "チャット", "words": "チャット、Teams、Slack", "exclude": "", "icon": "bi-chat-dots-fill", "shape": "stadium", "method": "chat"},
        {"key": "verbal", "label": "口頭", "words": "口頭、伝言、聞いた内容、言われたこと、指示", "exclude": "指示書", "icon": "bi-chat-quote-fill", "shape": "stadium", "method": "verbal"},
        {"key": "board", "label": "掲示・ホワイトボード", "words": "ホワイトボード、掲示物、掲示板、アンドン", "exclude": "", "icon": "bi-easel-fill", "shape": "stadium", "method": "board"},
        {"key": "doc", "label": "その他の書類", "words": "日報、週報、月報、年報、報告書、集計表、一覧表、管理表、台帳、記録、帳簿、計画書、指示書、手順書、資料、リスト、～表、～書、～票、～簿", "exclude": "", "icon": "bi-file-earmark", "shape": "doc", "method": "folder"},
        {"key": "unknown", "label": "不明", "words": "", "exclude": "", "icon": "bi-question-square", "shape": "doc", "method": ""},
    ],
    "methods": [
        {"key": "phs", "label": "PHS", "words": "PHS、ピッチ", "exclude": "", "kind": "channel", "direction": "", "medium": "verbal", "icon": "bi-phone-fill"},
        {"key": "phone", "label": "電話", "words": "電話、TEL、内線、携帯", "exclude": "", "kind": "channel", "direction": "", "medium": "verbal", "icon": "bi-telephone-fill"},
        {"key": "mail", "label": "メール", "words": "メール、mail、Outlook", "exclude": "", "kind": "channel", "direction": "push", "medium": "mail", "icon": "bi-envelope-fill"},
        {"key": "chat", "label": "チャット（Teams）", "words": "Teams、チャット、Slack", "exclude": "", "kind": "channel", "direction": "push", "medium": "chat", "icon": "bi-chat-dots-fill"},
        {"key": "fax", "label": "FAX", "words": "FAX、ファックス、ファクス", "exclude": "", "kind": "channel", "direction": "push", "medium": "paper", "icon": "bi-printer-fill"},
        {"key": "meeting", "label": "会議・朝礼", "words": "会議、朝礼、朝会、ミーティング、打ち合わせ、打合せ、MTG", "exclude": "", "kind": "channel", "direction": "", "medium": "verbal", "icon": "bi-people-fill"},
        {"key": "board", "label": "掲示", "words": "掲示、ホワイトボード、貼り出、アンドン", "exclude": "", "kind": "channel", "direction": "pull", "medium": "board", "icon": "bi-easel-fill"},
        {"key": "hand", "label": "手渡し", "words": "手渡し、手で渡、持っていく、持参、回覧、社内便、郵送、紙で届、紙で渡、紙で受け取", "exclude": "", "kind": "channel", "direction": "push", "medium": "paper", "icon": "bi-person-walking"},
        {"key": "folder", "label": "共有フォルダ", "words": "共有フォルダ、フォルダ、ファイルサーバ、共有ドライブ、SharePoint、OneDrive、NAS", "exclude": "", "kind": "place", "direction": "pull", "medium": "doc", "icon": "bi-folder-fill"},
        {"key": "system", "label": "システム（登録・参照）", "words": "システム、DB、データベース、SAP、基幹、MES、ERP", "exclude": "", "kind": "place", "direction": "pull", "medium": "system", "icon": "bi-database-fill"},
        {"key": "verbal", "label": "口頭", "words": "口頭、対面、声をかけ、直接伝え、聞く、人に聞、聞いて", "exclude": "", "kind": "channel", "direction": "", "medium": "verbal", "icon": "bi-chat-quote-fill"},
        {"key": "other", "label": "その他", "words": "その他", "exclude": "", "kind": "channel", "direction": "", "medium": "unknown", "icon": ""},
    ],
    "handoff": {
        "push": {"label": "前が伝えに行く", "words": "渡す、渡し、送る、送付、届ける、配る、配布、提出、報告、連絡、知らせる、伝える、共有する、掲示する、回覧する、届く、来る、送られて、もらう、受ける、受け取る、連絡が入る"},
        "pull": {"label": "後ろが取りに行く", "words": "集める、回収、取りに、取ってくる、見に行く、見に、見る、聞く、聞き、問い合わせ、確認しに、参照、開く、ダウンロード、抽出、引き出"},
    },
}
BUILTIN_VOCAB_KEYS = {g: {r["key"] for r in DEFAULT_MAP_VOCAB[g]} for g in VOCAB_GROUPS}
_VOCAB_CACHE = {"raw": None, "value": None}
_TILDES = str.maketrans({"〜": "~", "～": "~", "∼": "~"})
_SUFFIX_AFTER = r"(?=$|[\s　（()）「」『』【】、。・,.:：/／!?！？]|[ぁ-ゟ])"


def vnorm(text):
    return unicodedata.normalize("NFKC", str(text or "")).translate(_TILDES)

def _split_words(value):
    return [w.strip() for w in re.split(r"[、,，\n]+", vnorm(value)) if w.strip() and w.strip() != "~"]

def _plain_words(row):
    return [w for w in _split_words((row or {}).get("words")) if not w.startswith("~")]

def _word_pattern(word):
    suffix = word.startswith("~")
    w = word[1:].strip() if suffix else word
    p = re.escape(w)
    if re.fullmatch(r"[A-Za-z0-9 ._-]+", w):
        p = r"(?<![A-Za-z0-9])" + p + r"(?![A-Za-z])"
    if suffix:
        p = r"(?<=.)" + p + _SUFFIX_AFTER
    return p

def _row_rx(row):
    pat = "|".join(_word_pattern(w) for w in _split_words(row.get("words")))
    return re.compile(pat, re.I) if pat else None

def _clean_vocab(data):
    base = json.loads(json.dumps(DEFAULT_MAP_VOCAB))
    if not isinstance(data, dict):
        return base
    out = {}
    seq = max(0, _int_or(data.get("_seq") or 0, 0))
    for group in VOCAB_GROUPS:
        rows = data.get(group) if isinstance(data.get(group), list) else []
        defaults = {r["key"]: r for r in base[group]}
        incoming, taken = [], set()
        for r in rows:
            if not isinstance(r, dict):
                continue
            key = re.sub(r"[^a-z0-9_]", "", str(r.get("key") or "").lower())[:20]
            if key and key not in taken and (key in defaults or re.fullmatch(r"u\d{1,6}", key)):
                taken.add(key)
                if key not in defaults:
                    seq = max(seq, int(key[1:]))
            else:
                key = ""
            incoming.append((r, key))
        seen, clean = set(), []
        for r, key in incoming:
            if not key:
                seq += 1
                key = f"u{seq}"
            label = str(r.get("label") or "").strip()[:30] or (defaults[key]["label"] if key in defaults else "")
            if not label:
                continue
            seen.add(key)
            row = {"key": key, "label": label, "words": "、".join(_split_words(r.get("words")))[:600], "exclude": "、".join(_split_words(r.get("exclude")))[:300]}
            if group != "methods":
                row["icon"] = r.get("icon") if r.get("icon") in ICON_CHOICES else (defaults[key]["icon"] if key in defaults else "bi-question-square")
            else:
                row["icon"] = r.get("icon") if r.get("icon") in ICON_CHOICES or r.get("icon") == "" else (defaults[key].get("icon", "") if key in defaults else "")
            if group == "actors":
                row["user"] = r.get("user") if r.get("user") in USER_CHOICES else (defaults[key]["user"] if key in defaults else "")
            if group == "media":
                row["shape"] = r.get("shape") if r.get("shape") in SHAPE_CHOICES else "doc"
                row["method"] = str(r.get("method") or "")[:20]
            if group == "methods":
                row["kind"] = r.get("kind") if r.get("kind") in METHOD_KIND_CHOICES else "channel"
                row["direction"] = r.get("direction") if r.get("direction") in DIRECTION_CHOICES else ""
                row["medium"] = str(r.get("medium") or "unknown")[:20]
            clean.append(row)
        for key, d in defaults.items():
            if key not in seen:
                clean.append(d)
        out[group] = clean
    media_keys = {r["key"] for r in out["media"]}
    for r in out["methods"]:
        if r["medium"] not in media_keys:
            r["medium"] = "unknown"
    method_keys = {r["key"] for r in out["methods"]}
    for r in out["media"]:
        if r.get("method") not in method_keys:
            r["method"] = ""
    out["_seq"] = seq
    hand = data.get("handoff") if isinstance(data.get("handoff"), dict) else {}
    out["handoff"] = {}
    for k, d in base["handoff"].items():
        h = hand.get(k) if isinstance(hand.get(k), dict) else {}
        out["handoff"][k] = {"label": str(h.get("label") or "").strip()[:20] or d["label"], "words": "、".join(_split_words(h.get("words") if "words" in h else d["words"]))[:600]}
    return out

def _compile_vocab(vocab):
    for group in VOCAB_GROUPS:
        for row in vocab[group]:
            row["_rx"], row["_ex"] = _row_rx(row), _split_words(row.get("exclude"))
    for row in vocab["handoff"].values():
        row["_rx"] = _row_rx(row)
    return vocab

def map_vocab():
    try:
        raw = Setting.get(MAP_VOCAB_KEY, "")
    except Exception:
        raw = ""
    if _VOCAB_CACHE["raw"] != raw or _VOCAB_CACHE["value"] is None:
        _VOCAB_CACHE.update(raw=raw, value=_compile_vocab(_clean_vocab(_json_column(raw, None))))
    return _VOCAB_CACHE["value"]

def vocab_public():
    vocab = map_vocab()
    out = {"handoff": {k: {"label": v["label"], "words": v["words"]} for k, v in vocab["handoff"].items()}, "_seq": vocab.get("_seq", 0)}
    for group in VOCAB_GROUPS:
        out[group] = [dict({k: v for k, v in r.items() if not k.startswith("_")}, builtin=r["key"] in BUILTIN_VOCAB_KEYS[group]) for r in vocab[group]]
    return out

def _masked(text, row):
    t = vnorm(text)
    for ex in row["_ex"]:
        t = t.replace(ex, " " * len(ex))
    return t

def _row_search(row, text):
    return row["_rx"].search(_masked(text, row)) if row and row["_rx"] else None

def vocab_match(group, text, vocab=None):
    if not str(text or "").strip():
        return None
    for row in (vocab or map_vocab())[group]:
        if _row_search(row, text):
            return row["key"]
    return None

def vocab_row(group, key, vocab=None):
    return next((r for r in (vocab or map_vocab())[group] if r["key"] == key), None)

def vocab_label(group, key):
    row = map_vocab()["handoff"].get(key) if group == "handoff" else vocab_row(group, key)
    return row["label"] if row else ""

def medium_of(name, hint=None, vocab=None):
    return vocab_match("media", name, vocab) or (hint if hint and vocab_row("media", hint, vocab) else None) or "unknown"

def method_of(text, vocab=None):
    return vocab_match("methods", text, vocab) or ""

def _method_medium(method):
    row = vocab_row("methods", method) if method else None
    return row["medium"] if row else None

def field_role(text, vocab=None):
    m = method_of(text, vocab)
    if not m:
        return "box", ""
    return ("both" if vocab_row("methods", m, vocab)["kind"] == "place" else "line"), m

def handoff_of(*texts, side="", method="", vocab=None):
    vocab = vocab or map_vocab()
    hits = set()
    for t in texts:
        t = vnorm(t)
        for key, row in vocab["handoff"].items():
            if t and row["_rx"] and row["_rx"].search(t):
                hits.add(key)
    if len(hits) == 1:
        return hits.pop()
    if side in ("push", "pull"):
        return side
    row = vocab_row("methods", method, vocab) if method else None
    return row["direction"] if row else ""

# ----- 氏名の置き換えと作業のだれ（社員名簿・職場マスタ・区分の語を使う） -----
_HONORIFICS = "さん|様|さま|氏|くん|君|ちゃん"
_HONORIFIC_RX = re.compile("(" + _HONORIFICS + ")$")
_NAME_HONORIFIC_RX = re.compile(r"((?:お|ご)?(?:[一-龥々]{1,4}|[ァ-ヶー]{2,8}|[A-Za-z]{2,12}))[ 　]?(さん|さま|くん|ちゃん|(?:様|氏|君)(?![一-龥々]))")
_NAME_SEP_RX = re.compile(r"([、,，／/\n・]|[ 　]+)")
_NOT_PERSON_WORDS = {"皆", "お客", "客", "先方", "相手", "先様", "お得意", "各", "副", "前", "元", "新", "旧", "当", "同", "全", "直", "現場", "職場", "苦労", "世話", "馳走", "愁傷", "粗末", "陰", "神", "仏"}
_KU_VERB_STEMS = frozenset("置書聞聴行届開引弾描動働続省除磨巻焼歩泣咲着付就空効利拭敷抜解説招叩傾驚乾渇輝響頂戴貫導吐履掃割沸湧浮向退突裁炊欠掻欺瞬嘆築稼研抱吹噴裂砕")  # 「〜く」で終わる動詞の漢字（置く・書く・届く…）
_KU_VERB_TAIL_RX = re.compile(r"です|だ|じゃ|でし|で[、。]|なら")  # 「置くんです」「届くんだ」の「ん」のあと
# 「佐藤課長」「佐藤」のように役職の前や単独で出てきたときだけ氏名とみなす名字（社員名簿の名字も加える）
COMMON_SURNAMES = frozenset((
    "佐藤、鈴木、高橋、田中、伊藤、渡辺、山本、中村、小林、加藤、吉田、山田、佐々木、山口、松本、井上、木村、斎藤、清水、山崎、池田、橋本、阿部、石川、"
    "山下、中島、石井、小川、前田、岡田、長谷川、藤田、後藤、近藤、村上、遠藤、青木、坂本、斉藤、福田、太田、西村、藤井、金子、岡本、藤原、中野、三浦、"
    "原田、中川、松田、竹内、小野、田村、中山、和田、石田、森田、上田、内田、柴田、酒井、宮崎、横山、高木、安藤、宮本、大野、小島、谷口、今井、工藤、"
    "高田、増田、丸山、杉山、村田、大塚、新井、小山、平野、藤本、河野、上野、野口、武田、千葉、岩崎、佐野、菅原、木下、久保、野村、松尾、菊地、杉本、"
    "市川、大西、古川、島田、水野、桜井、高野、渡部、吉川、山内、西田、飯田、菊池、西川、小松、北村、安田、五十嵐、川口、平田、中田、久保田、服部、岩田、"
    "土屋、川崎、福島、本田、樋口、秋山、田口、永井、山中、中西、吉村、川上、石原、大橋、松井、馬場、浅野、荒木、大久保、野田、小池、松下、熊谷、菅野、"
    "内藤、黒田、尾崎、永田、川村、望月、田辺、松岡、本間、荒井").split("、"))


WORKPLACE_ALIASES_KEY = "workplace_aliases"


def workplace_aliases():
    return _json_typed(Setting.get(WORKPLACE_ALIASES_KEY, ""), {})

def remember_workplace_name(workplace_id, old, new):
    data = workplace_aliases()
    names = [n for n in data.get(str(workplace_id)) or [] if isinstance(n, str) and vnorm(n).strip() != vnorm(new).strip()]
    if (old or "").strip() and vnorm(old).strip() != vnorm(new).strip() and old not in names:
        names.append(old)
    data[str(workplace_id)] = names
    Setting.set(WORKPLACE_ALIASES_KEY, json.dumps(data, ensure_ascii=False))

def _per_request(load):
    def cached():
        if not has_request_context():
            return load()
        if load.__name__ not in g:
            setattr(g, load.__name__, load())
        return g.get(load.__name__)
    return cached

@_per_request
def _workplace_names():
    pairs = []
    try:
        rows = [w for w in Workplace.query.all() if w.name]
        current, aliases = {vnorm(w.name).strip() for w in rows}, workplace_aliases()
        for w in rows:
            olds = [n for n in aliases.get(str(w.id)) or [] if isinstance(n, str) and n.strip() and vnorm(n).strip() not in current]
            for name in [w.name] + olds:
                pairs.append((name, w.name))
                alias = name.split("・")[-1].strip() if "・" in name else ""
                if len(alias) >= 3:
                    pairs.append((alias, w.name))
    except Exception:
        pairs = []
    pairs.sort(key=lambda p: len(p[0]), reverse=True)
    return pairs

_WP_OTHER_BEFORE_RX = re.compile(r"(?:第?[一二三四五六七八九十]+|[A-Za-z0-9])$")
_WP_OTHER_WORDS = frozenset(("課題", "課程", "課金", "課税", "部品", "部分", "部位", "部材", "室温"))
_ASCII_PAIR_RX = re.compile(r"[A-Za-z0-9]{2}")


def _name_spans(text, name):
    spans, i = [], text.find(name) if name else -1
    while i >= 0:
        j = i + len(name)
        pair = name[-1] + text[j:j + 1]
        if not _WP_OTHER_BEFORE_RX.search(text[:i]) and pair not in _WP_OTHER_WORDS and not _ASCII_PAIR_RX.fullmatch(pair):
            spans.append((i, j))
        i = text.find(name, i + 1)
    return spans

def _workplaces_in(text):
    nt = vnorm(text)
    return ((found, w) for found, w in _workplace_names() if _name_spans(nt, vnorm(found)))

def current_wp_text(text):
    nt = vnorm(text)
    taken, swaps = [], []
    for found, w in _workplace_names():
        nf, nw = vnorm(found), vnorm(w)
        current = nf in nw
        for i, j in _name_spans(nt, nf):
            if any(i < b and a < j for a, b in taken):
                continue
            taken.append((i, j))
            if not current:
                swaps.append((i, j, nw))
    for i, j, nw in sorted(swaps, reverse=True):
        nt = nt[:i] + nw + nt[j:]
    return nt if swaps else text

@_per_request
def _person_names():
    full, surnames = set(), set()
    try:
        for (name,) in db.session.query(Employee.name).all():
            parts = [p for p in re.split(r"[\s　]+", (name or "").strip()) if p]
            if not parts:
                continue
            full.update({" ".join(parts), "".join(parts), "　".join(parts)})
            if len(parts) >= 2 and len(parts[0]) >= 2:
                surnames.add(parts[0])
    except Exception:
        pass
    return {"full": sorted((n for n in full if len(n) >= 3), key=len, reverse=True), "surnames": surnames}

def _role_only(text, vocab=None):
    row = vocab_row("actors", "boss", vocab)
    return bool(row) and vnorm(text).strip() in set(_split_words(row.get("words")))

def _not_person(word, vocab=None):
    w = vnorm(word).strip()
    if not w or w in _NOT_PERSON_WORDS:
        return True
    if _role_only(w, vocab) or vocab_match("actors", w, vocab) or vocab_match("media", w, vocab):
        return True
    return any(found in w or (len(w) >= 2 and w in found) for found, _ in _workplace_names())

def mask_person_names(text, vocab=None):
    text = str(text or "")
    if not text.strip():
        return text
    vocab = vocab or map_vocab()
    people = _person_names()
    for name in people["full"]:
        if name in text:
            text = re.sub(re.escape(name) + "[ 　]?(" + _HONORIFICS + ")?", "担当者", text)
    surnames = COMMON_SURNAMES | people["surnames"]
    roles = _plain_words(vocab_row("actors", "boss", vocab))
    if roles:
        rx = re.compile(r"([一-龥々]+?)[ 　]?(" + "|".join(re.escape(r) for r in sorted(roles, key=len, reverse=True)) + ")")

        def strip_surname(m):
            run, role = m.group(1), m.group(2)
            for n in range(min(len(run), 4), 1, -1):
                if run[-n:] in surnames:
                    return run[:-n] + role
            return m.group(0)
        text = rx.sub(strip_surname, text)

    def honorific(m):
        word = m.group(1)
        if m.group(2) == "様" and word[-1:] in "仕同多模異一両各今":
            return m.group(0)
        if m.group(2) == "くん" and word[-1:] in _KU_VERB_STEMS and _KU_VERB_TAIL_RX.match(m.string, m.end()):
            return m.group(0)  # 「置くんですね」「届くんです」は動詞（〜く＋んです）。氏名（〜くん）にしない
        core = re.sub(r"^[おご]", "", word) or word
        if _role_only(word, vocab) or _role_only(core, vocab):
            return core
        if _not_person(word, vocab) or _not_person(core, vocab):
            return m.group(0)
        return "担当者"
    text = _NAME_HONORIFIC_RX.sub(honorific, text)
    return "".join("担当者" if p.strip() in surnames else p for p in _NAME_SEP_RX.split(text))

def _mask_destination(text):
    return re.sub(r"[^\s　、。をがはでとも]+(への|へ|宛て|宛に)(?=\S)", lambda m: " " * len(m.group(0)), text)

def who_of(name, own_wp="", vocab=None):
    vocab = vocab or map_vocab()
    raw = mask_person_names(str(name or "").strip(), vocab).strip()
    if not raw:
        return {"actor": "", "label": "", "state": "unconfirmed"}
    if raw == "担当者":
        return {"actor": "", "label": "担当者", "state": "unconfirmed"}
    raw = current_wp_text(raw)
    nraw, nown = vnorm(raw), vnorm(own_wp)
    for found, w in _workplaces_in(nraw):
        rest = nraw.replace(vnorm(found), " ").strip(" 　の・（）()")
        role = _HONORIFIC_RX.sub("", rest)
        mine = bool(nown) and vnorm(w) == nown
        if rest and _role_only(role, vocab):
            return {"actor": "boss" if mine else "dept", "label": f"{w} {role}", "state": "ok"}
        if mine:
            return {"actor": "team", "label": f"{w}の人" if not rest or vocab_match("actors", rest, vocab) == "team" else raw, "state": "ok"}
        return {"actor": "dept", "label": raw, "state": "ok"}
    bare = _HONORIFIC_RX.sub("", raw).strip()
    if _role_only(bare, vocab):
        return {"actor": "boss", "label": f"{own_wp} {bare}".strip() if own_wp else bare, "state": "ok"}
    key = vocab_match("actors", _mask_destination(bare), vocab)
    if key == "unknown":
        return {"actor": "unknown", "label": "利用者不明", "state": "unknown"}
    if key == "team" and own_wp and normalize_text(bare) in ("職場内", "職場", "本人", "自分", "全員", "みんな", "課内", "班内"):
        return {"actor": "team", "label": f"{own_wp}の人", "state": "ok"}
    if key:
        return {"actor": key, "label": raw, "state": "ok"}
    return {"actor": "", "label": raw, "state": "unconfirmed"}

def actor_user(actor):
    row = vocab_row("actors", actor) if actor else None
    return row.get("user", "") if row else ""


# ===== 業務マップ（1枚の流れ図: グラフ生成、Mermaid 変換、手修正のマージ、つながりの表） =====
_ESCAPES = [
    ('"', "”"), ("#", "＃"), ("<", "＜"), (">", "＞"), ("&", "＆"), ("`", "'"), ("|", "｜"),
    ("[", "［"), ("]", "］"), ("{", "｛"), ("}", "｝"), ("(", "（"), (")", "）"), ("\\", "＼"),
    ("\r", " "), ("\n", " "), (";", "；"),
]

SHAPES = {
    "rect": ('["', '"]'),
    "stadium": ('(["', '"])'),
    "cyl": ('[("', '")]'),
}
CLS_LABELS = OrderedDict([
    ("task", "登録済みの業務"), ("done", "完了した業務"), ("hold", "保留中の業務"), ("abolished", "廃止した業務"), ("work", "使う人・関わる人"), ("pending", "未登録の業務（月次）"), ("warn", "使う人が分からない"),
    ("source", "取り出し元の情報"), ("output", "できるもの"), ("dupout", "同じできるもの（統合候補）"),
])
CLS_TYPE = {"task": "work", "done": "work", "hold": "work", "abolished": "work", "work": "work", "pending": "work", "warn": "work", "source": "info", "output": "info", "dupout": "info"}
TASK_CLASSES = ("task", "done", "hold", "abolished")
STATUS_MARKS = {"hold": "（保留）", "abolished": "（廃止済み）"}
CLASS_DEFS = [
    "classDef task fill:#ecf0fd,stroke:#4a6fdc,color:#2c3f7d",
    "classDef done fill:#d1e7dd,stroke:#198754,color:#0f5132",
    "classDef hold fill:#ecf0fd,stroke:#4a6fdc,color:#2c3f7d,stroke-dasharray:5 4",
    "classDef abolished fill:#f3f0eb,stroke:#d7d0c7,color:#b7b0a7",
    "classDef work fill:#ffffff,stroke:#77716a,color:#3a3531",
    "classDef pending fill:#f9f7f3,stroke:#b7b0a7,color:#77716a,stroke-dasharray:4 3",
    "classDef warn fill:#f8d7da,stroke:#dc3545,color:#842029",
    "classDef source fill:#fff3cd,stroke:#e0a800,color:#664d03",
    "classDef output fill:#ffffff,stroke:#4a6fdc,color:#2c3f7d",
    "classDef dupout fill:#ffe5d0,stroke:#fd7e14,color:#7a3a00,stroke-width:2px",
]
INPUT_SOURCE_MAP = {
    "紙の帳票": ("paper", "", "紙の帳票"), "他のExcel": ("excel", "", "他のExcel"), "メール": ("mail", "mail", "メールで届く内容"),
    "人から聞く": ("verbal", "verbal", "人から聞く内容"), "その他": ("unknown", "", "その他の情報"),
}
_SHAPE_GLYPHS = {
    "rect": '<rect x="1" y="1.5" width="16" height="11" rx="0.5"/>',
    "stadium": '<rect x="1" y="1.5" width="16" height="11" rx="5.5"/>',
    "cyl": '<path d="M1 4C1 1.4 17 1.4 17 4V10C17 12.6 1 12.6 1 10Z M1 4C1 6.6 17 6.6 17 4"/>',
    "doc": '<path d="M1 1.5H17V10.6C13.5 8.4 10.5 13.6 6.2 11.8C4.2 11 2.6 10.8 1 11.4Z"/>',
}

def esc(text):
    s = str(text or "").strip()
    for a, b in _ESCAPES:
        s = s.replace(a, b)
    return s
_BREAK_AFTER = set("、。，．・：；）」』】を ")
_BREAK_PARTICLES = set("にでがはのともへやら")
_BREAK_BEFORE = set("（「『【")

def _can_break(prev, nxt):
    if nxt in _BREAK_BEFORE or prev in _BREAK_AFTER:
        return True
    return prev in _BREAK_PARTICLES and not ("\u3041" <= nxt <= "\u309f")

def wrap(text, width=14, max_lines=3):
    raw = str(text or "").strip()
    if len(raw) <= width:
        return esc(raw)
    lines, rest = [], raw
    while rest:
        if len(rest) <= width or len(lines) == max_lines - 1:
            lines.append(rest)
            break
        cut = width
        for i in range(width, int(width * 0.55), -1):
            if _can_break(rest[i - 1], rest[i]):
                cut = i
                break
        if 0 < len(rest) - cut <= 2 and len(rest) <= width + 2:
            cut = len(rest)
        lines.append(rest[:cut].rstrip())
        rest = rest[cut:].lstrip()
    if len(lines[-1]) > width + 2:
        lines[-1] = lines[-1][: width - 1] + "…"
    return "<br/>".join(esc(l) for l in lines)

def nid(prefix, text):
    return prefix + "_" + hashlib.md5(normalize_text(text).encode("utf-8")).hexdigest()[:8]

def scope_key(workplace_id=None):
    return f"wp:{workplace_id or 0}|dom:0"  # 「|dom:0」は、保存済みの図のキーと同じ形にするための決まった文字

def shape_glyph(shape):
    return f'<svg class="ks" viewBox="0 0 18 14" aria-hidden="true">{_SHAPE_GLYPHS.get(shape, _SHAPE_GLYPHS["rect"])}</svg>'

def info_shape(medium):
    row = vocab_row("media", medium or "unknown")
    return row["shape"] if row else "doc"

def node_icon(n):
    actor = person_source_actor(n)
    if actor:
        row = vocab_row("actors", actor)
        return (row["icon"] if row else "bi-people-fill"), f"a-{actor}"
    if n.get("type") == "info":
        medium = n.get("medium") or "unknown"
        row = vocab_row("media", medium) or vocab_row("media", "unknown")
        return (row["icon"] if row else "bi-question-square"), f"m-{medium}"
    cls = n.get("cls")
    if cls == "done":
        return "bi-check-circle-fill", "done"
    if cls in TASK_CLASSES:
        return "", ""
    if cls == "pending":
        return "bi-hourglass-split", "pending"
    if n.get("who_state") == "unconfirmed" or not n.get("actor"):
        return "bi-question-circle", "who-unconfirmed"
    row = vocab_row("actors", n["actor"])
    return (row["icon"] if row else "bi-person-fill"), f"a-{n['actor']}"

WHO_CLASSES = ("work", "warn", "pending") + TASK_CLASSES
_SELF_WHO = {"自分", "本人", "私", "わたし"}
_TEAM_RX = re.compile(r"(?:第?[0-9一二三四五六七八九十]+|[A-Za-z])班")


def show_who(n):
    who = (n.get("who") or "").strip()
    return n.get("type") == "work" and n.get("cls") in WHO_CLASSES and n.get("who_state") in ("ok", "unknown") and who and normalize_text(who) != normalize_text(n.get("text"))

def _named_who(w, label):
    """氏名をそのまま出すときのだれ（区分が決まっていなければ職場内）"""
    return {"actor": w["actor"] if w["actor"] and w["state"] == "ok" else "team", "label": label, "state": "ok"}

def doer_who(text, own_wp=""):
    raw = str(text or "").strip()[:30]
    w = who_of(raw, own_wp)
    if raw and (mask_person_names(raw) != raw or (w["state"] == "unconfirmed" and _TEAM_RX.search(vnorm(raw)))):
        return _named_who(w, raw)
    return w

def who_label(workplace="", people=(), extra=0, with_name=True):
    """作業の箱の「だれ」。1行目に Gr・役割・勤務形態・班、2行目に氏名（ほかにもいれば「ほか N 人」）。
    people は (氏名, 勤務形態, 班) の並び、extra は people のほかにその作業をする人数。氏名を出さないときは1行で、人数を添える"""
    people = list(people)
    patterns = list(dict.fromkeys(p for _n, p, _t in people if p in C.WORK_PATTERNS))
    teams = list(dict.fromkeys(team for team in (clean_team(p, t) for _n, p, t in people) if team))
    head = "・".join(x for x in [str(workplace or "").strip(), *patterns, *teams] if x)
    names = [str(n).strip() for n, _p, _t in people if str(n or "").strip()] if with_name else []
    others = max(len(people) - 1, 0) + max(extra or 0, 0)
    if names:
        return "\n".join(x for x in (head, names[0] + (f" ほか{others}人" if others else "")) if x)
    return head + (f"（{others + 1}人）" if head and others else "")

def task_doer(t, with_name=True):
    r = t.respondent
    if r is None:
        return _own_wp(t)
    name = (r.name or "").strip()
    if not name and r.emp_id and with_name:
        e = find_employee(r.emp_id)
        name = (e.name or "").strip() if e is not None else ""
    return who_label(_own_wp(t), [(name, r.work_pattern, r.shift_team)], extra=(t.headcount or 1) - 1, with_name=with_name)

PERSON_ACTORS = ("external", "dept", "boss", "team")


def node_color(color, ntype):
    """編集画面で選んだ箱の色。凡例に定義した色（役割の色）のうち、箱の種類（作業・情報）に合うものだけ使い、ほかは元の色"""
    return color if isinstance(color, str) and CLS_TYPE.get(color) == ntype else None


def person_source_actor(n):
    if n.get("type") != "info" or (n.get("medium") or "unknown") != "unknown":
        return ""
    w = (doer_who if _SHOW_NAMES.get() else who_of)(n.get("text"))
    return w["actor"] if w["state"] == "ok" and w["actor"] in PERSON_ACTORS else ""

def node_label(n):
    icon, mark = node_icon(n)
    head = f"<i class='bi {icon} fi {mark}'></i> " if icon else ""
    if n.get("same"):
        head = "<i class='bi bi-exclamation-circle-fill same-mark'></i> " + head
    body = wrap(n["text"] + STATUS_MARKS.get(n.get("cls"), ""), n.get("width") or 14)
    if show_who(n):
        width = max(n.get("width") or 14, 16)
        who = "<br/>".join(wrap(line, width, 2) for line in str(n["who"]).split("\n") if line.strip())
        return head + "<b>" + who + "</b><br/>" + body
    return head + body

def edge_label(e):
    if (e.get("label") or "").strip():
        return e["label"].strip()
    if e.get("type") == "work":
        return vocab_label("handoff", e.get("handoff")) if e.get("handoff") in ("push", "pull") else ""
    method = vocab_label("methods", e["method"]) if e.get("show_method") and e.get("method") else ""
    return "／".join(v for v in ((e.get("note") or "").strip(), method) if v)

def edge_label_html(e):
    shown = e.get("type") != "work" and not (e.get("label") or "").strip() and e.get("show_method") and e.get("method")
    row = vocab_row("methods", e["method"]) if shown else None
    if not row:
        return esc(edge_label(e))
    method = (f"<i class='bi {row['icon']} fl'></i> " if row.get("icon") else "") + esc(row["label"])
    if e.get("method_guess"):
        method = f"<span class='mg'>{method}</span>"
    return "／".join(v for v in (esc(e.get("note")), method) if v)

def fill_method(na, nb):
    if na.get("type") == "info":
        info, made = na, False
    elif nb.get("type") == "info":
        info, made = nb, True
    else:
        return "", False
    found = method_of(info.get("text") or "")
    if found and (not made or vocab_row("methods", found)["kind"] == "place"):
        return found, False
    guess = (vocab_row("media", info.get("medium") or "unknown") or {}).get("method") or ""
    row = vocab_row("methods", guess) if guess else None
    if not row or (made and row["kind"] != "place"):
        return "", False
    if not made and row["kind"] == "place" and nb.get("type") == "work" and nb.get("actor") == "external" and vocab_row("methods", "mail"):
        return "mail", True
    return guess, True

def show_method_for(method, medium):
    row = vocab_row("methods", method) if method else None
    return bool(row) and row.get("medium") != (medium or "unknown")


PLACE_FRAME_TIP = "点線の枠は、共有フォルダ・SharePoint・システムなどの置き場所です。\n枠の中の箱は、そこに置いてあるファイル・データです。"
PLACE_FRAME_STYLE = "fill:#faf7f2,stroke:#cfc6ba,stroke-width:1.2px,stroke-dasharray:5 4,color:#6f6a64"  # 置き場所の枠（やわらかい色・点線）
STEP_REF_RE = re.compile(r"^(?:(?:手順|ステップ|step)\s*[0-9０-９①-⑳]+|[①-⑳]|[0-9０-９]+\s*番目?(?:の手順)?|(?:前|上|直前|一つ前|ひとつ前)の(?:手順|作業|ステップ))(?:の(?:結果|内容|成果物|もの))?$", re.I)


def is_step_ref(text):
    """受け取り元に書かれた「手順1」「①」「前の手順」（その業務の中の、前の手順を指す言葉）"""
    return bool(STEP_REF_RE.match(str(text or "").strip()))


def place_kind(method):
    """方法が置き場所（共有フォルダ・システム。ものを置いておく所）か"""
    row = vocab_row("methods", method) if method else None
    return bool(row) and row["kind"] == "place"


def place_icon(method):
    row = vocab_row("methods", method) if method else None
    return (row or {}).get("icon") or ""


def place_name(text, method=""):
    """文（名前・受け取り方・渡し方）に書かれた置き場所の名前。「部のSharePointに保存」→ 部のSharePoint、「共有フォルダで提出」→ 共有フォルダ。
    「システム」「フォルダ」とだけ書かれていれば語彙の名前（システム（登録・参照）・共有フォルダ）。置き場所でなければ空"""
    key = method if place_kind(method) else field_role(text)[1]
    row = vocab_row("methods", key) if key else None
    if not row or row["kind"] != "place":
        return ""
    t = _masked(text, row)
    hit = row["_rx"].search(t) if row["_rx"] else None
    if hit is None:
        return row["label"]
    head = re.split(r"[がは、,（(]", t[:hit.end()])[-1].strip()
    if not head or (head == hit.group(0) and head in vnorm(row["label"])):
        return row["label"]
    return head


def place_box_name(text):
    """名前が置き場所そのもの（共有フォルダ・SharePoint・生産管理システム・週報フォルダ）なら、その置き場所の名前。
    置き場所の語で終わらない名前（「共有フォルダの週報」= そこにあるファイル）なら空"""
    role, m = field_role(text)
    if role != "both":
        return ""
    row = vocab_row("methods", m)
    base = re.sub(r"[（(][^）)]*[）)]", "", vnorm(text)).strip()
    t = _masked(base, row)
    ends = [h.end() for h in row["_rx"].finditer(t)] if row["_rx"] else []
    return place_name(base, m) if ends and ends[-1] == len(t) else ""


def place_of_method(method, text=""):
    """方法（受け取り方・渡し方）が置き場所のときの、枠の名前"""
    return place_name(text, method) if place_kind(method) else ""


def is_people_name(text):
    """人・役職・部署・取引先の名前か（置き場所・システム・ファイルの名前ではない。「チームの週報」のような書類の名前も人ではない）"""
    text = str(text or "").strip()
    if not text or medium_of(text) != "unknown":
        return False
    w = who_of(text)
    return w["state"] == "ok" or w["label"] == "担当者"


class Diagram:
    def __init__(self, direction="LR"):
        self.direction = direction
        self.nodes = OrderedDict()
        self.subgraphs = OrderedDict()
        self.edges = OrderedDict()
        self.clicks = OrderedDict()
        self.places = OrderedDict()  # 置き場所の枠（共有フォルダ・システムなど）: 枠の key → アイコン。業務の流れ図で、そこにあるファイル・データを中に置く
        self.place_frames = False  # True の図（業務の流れ図）では、置き場所を枠で表し、線には置き場所の方法（共有フォルダ・システム）を書かない
        self.place_boxes = {}  # 置き場所そのものの箱（中に置くものが分からなかったとき）: 箱の id → 同じ置き場所の枠の key
        self.src = None  # いま描いている線のもとになった手順の項目: (手順の番号, 項目, 何番目)。業務の流れ図で、線を手で消すときに使う
        self.origins = defaultdict(list)  # 線 (a, b) → もとになった項目
        self.owner = None  # いま描いている業務の番号（業務マップで、押した業務の流れを点滅させるため）
        self.owned = defaultdict(set)  # 箱の id／線の (from, to) → その箱・線を描いた業務の番号

    def node(self, node_id, text, cls="task", subgraph=None, width=14, hint=None, medium=None, who=None, color=None):
        if self.owner is not None:
            self.owned[node_id].add(self.owner)
        if node_id not in self.nodes:
            ntype = CLS_TYPE.get(cls, "work")
            n = {"text": str(text or "").strip(), "cls": cls, "type": ntype, "hint": hint, "width": width, "group": None, "group_title": None,
                 "medium": "", "actor": "", "who": "", "who_state": ""}
            if ntype == "info":
                n["medium"] = medium or medium_of(n["text"], hint)
            else:
                w = who or {}
                n.update(actor=w.get("actor") or "", who=w.get("label") or "", who_state=w.get("state") or "unconfirmed")
            self.nodes[node_id] = n
        if node_color(color, self.nodes[node_id]["type"]):
            self.nodes[node_id]["color"] = color
        if subgraph is not None:
            key, title = subgraph
            self.subgraphs.setdefault(key, title)
            self.nodes[node_id]["group"] = key
            self.nodes[node_id]["group_title"] = title
        return node_id

    def edge(self, a, b, kind="info", label="", method="", handoff="", show_method=False, inferred=False, note="", method_guess=False, method_edited=False):
        if not a or not b or a == b:
            return
        if self.owner is not None:
            self.owned[(a, b)].add(self.owner)
        if self.src is not None and self.src not in self.origins[(a, b)]:
            self.origins[(a, b)].append(self.src)
        new = {"type": kind, "label": label, "method": method or "", "handoff": handoff or "", "show_method": bool(show_method), "inferred": bool(inferred), "note": (note or "").strip(),
               "method_guess": bool(method_guess and method), "method_edited": bool(method_edited)}
        old = self.edges.get((a, b))
        if old is None:
            self.edges[(a, b)] = new
        elif old["inferred"] and not new["inferred"]:
            keep = not new["method"] and not new["method_edited"]
            self.edges[(a, b)] = dict(new, method=new["method"] or ("" if new["method_edited"] else old["method"]),
                                      show_method=new["show_method"] or (False if new["method_edited"] else old["show_method"]), note=new["note"] or old.get("note", ""),
                                      method_guess=old.get("method_guess", False) if keep else new["method_guess"])
        else:
            if new["method_edited"] and not old.get("method_edited"):
                old.update(method=new["method"], show_method=new["show_method"], method_guess=False, method_edited=True)
            elif not old["method"] and new["method"] and not old.get("method_edited"):
                old.update(method=new["method"], show_method=new["show_method"], method_guess=new["method_guess"])
            if new["note"] and not old.get("note"):
                old["note"] = new["note"]

    def info_edge(self, a, b, method, info_node=None, inferred=False, note=""):
        show = show_method_for(method, self.nodes[info_node or a]["medium"])
        self.edge(a, b, "info", method=method, show_method=show, inferred=inferred, note=note)

    def place(self, node_id, name, icon=""):
        """情報の箱を、置き場所（共有フォルダ・システムなど）の枠の中に入れる。同じ名前の置き場所は1つの枠。すでに枠に入っている箱は動かさない"""
        n = self.nodes.get(node_id)
        name = str(name or "").strip()
        if n is None or n["type"] != "info" or n.get("group") or not name:
            return
        key = nid("pl", name)
        self.places.setdefault(key, icon or "")
        self.node(node_id, n["text"], n["cls"], subgraph=(key, name))

    def place_members(self, name):
        key = nid("pl", name)
        return [i for i, n in self.nodes.items() if n.get("group") == key]

    def frame_alias(self):
        """置き場所の箱と、同じ置き場所の枠（中に箱がある）の両方があるときの、箱の id → 枠の key（図では箱を描かず、枠へ線を引く。同じ置き場所を2つ描かない）"""
        return {i: key for i, key in self.place_boxes.items() if i in self.nodes and not self.nodes[i].get("group") and any(n.get("group") == key for n in self.nodes.values())}

    def drawn_edges(self):
        """図に描く線: (描く from, 描く to, もとの from, もとの to, 線)。置き場所の箱を枠に置き換えたあとの、同じ向きの線は1本にまとめる"""
        alias, seen, out = self.frame_alias(), set(), []
        for (a, b), e in self.edges.items():
            a2, b2 = alias.get(a, a), alias.get(b, b)
            if a2 == b2 or (a2, b2) in seen:
                continue
            seen.add((a2, b2))
            out.append((a2, b2, a, b, e))
        return out

    def cuts(self):
        """図の線ごとの、手で消すときに手順から外す項目: [{"a", "b", "items": [[手順の番号, 項目, 何番目], …]}]。a・b は図に描いた線の両端
        （手順どうしをつなぐ仕事の流れの線は、もとになる項目がないので入らない）"""
        alias, out = self.frame_alias(), OrderedDict()
        for (a, b), items in self.origins.items():
            if (a, b) not in self.edges or not items:
                continue
            row = out.setdefault((alias.get(a, a), alias.get(b, b)), [])
            row.extend(list(i) for i in items if list(i) not in row)
        return [{"a": a, "b": b, "items": items} for (a, b), items in out.items()]

    def click(self, node_id, url, tooltip=""):
        self.clicks[node_id] = (url, tooltip)

    def shown(self, a, b, e):
        if e["type"] != "info" or (e.get("label") or "").strip():
            return e
        if e.get("method_edited") and not e.get("method"):
            return e  # 「なし（書かない）」を選んだ線には、推定の方法も書かない
        if e.get("method"):
            return dict(e, show_method=True)
        if self.place_frames and any((self.nodes.get(i) or {}).get("group") in self.places or i in self.place_boxes for i in (a, b)):
            return e  # 置き場所の枠の中のもの・置き場所の箱との線: どこにあるかは枠で分かるので、方法は推定しない
        method, guess = fill_method(self.nodes.get(a) or {}, self.nodes.get(b) or {})
        if self.place_frames and place_kind(method):
            return e  # 置き場所は枠で表す（線ごとに「共有フォルダ」と書かない。どこにあるか分からないものを、置き場所にあると決めつけない）
        return dict(e, method=method, show_method=bool(method), method_guess=guess)

    def derive_roles(self):
        made = {b for (a, b), e in self.edges.items() if e["type"] == "info" and self.nodes.get(a, {}).get("cls") in TASK_CLASSES}
        for i, n in self.nodes.items():
            if n["type"] == "info" and n["cls"] in ("source", "output"):
                n["cls"] = "output" if i in made else "source"
        return self

    @property
    def empty(self):
        return not self.nodes

    # ---- Mermaid ----
    def _node_line(self, node_id):
        n = self.nodes[node_id]
        label = node_label(n)
        look = n.get("color") or n["cls"]  # 手で選んだ凡例の色で描く（「（保留）」などの印は元の役割のまま）
        shape = ("stadium" if person_source_actor(n) else info_shape(n["medium"])) if n["type"] == "info" else "rect"
        if shape == "doc":
            return f'{node_id}:::{look}@{{ shape: doc, label: "{label}" }}'
        open_, close = SHAPES[shape]
        return f"{node_id}{open_}{label}{close}:::{look}"

    def render(self):
        lines = [f"flowchart {self.direction}"]
        lines += ["  " + c for c in CLASS_DEFS]
        alias = self.frame_alias()
        for key, title in self.subgraphs.items():
            members = [i for i, n in self.nodes.items() if n.get("group") == key]
            if not members:
                continue
            icon = self.places.get(key)
            lines.append(f"""  subgraph {key}["{f"<i class='bi {icon}'></i> " if icon else ''}{esc(title)}"]""")
            lines.append(f"    direction {self.direction}")
            for i in members:
                lines.append("    " + self._node_line(i))
            lines.append("  end")
        for i, n in self.nodes.items():
            if not n.get("group") and i not in alias:
                lines.append("  " + self._node_line(i))
        for key in self.places:
            if key in self.subgraphs and any(n.get("group") == key for n in self.nodes.values()):
                lines.append(f"  style {key} {PLACE_FRAME_STYLE}")
        work_links = []
        for idx, (a, b, a0, b0, e) in enumerate(self.drawn_edges()):
            e = self.shown(a0, b0, e)
            lab = edge_label_html(e)
            if e.get("inferred"):
                lines.append(f'  {a} -. "{lab}" .-> {b}' if lab else f"  {a} -.-> {b}")
            elif e["type"] == "work":
                lines.append(f'  {a} == "{lab}" ==> {b}' if lab else f"  {a} ==> {b}")
            else:
                lines.append(f'  {a} -- "{lab}" --> {b}' if lab else f"  {a} --> {b}")
            if e["type"] == "work":
                work_links.append(str(idx))
        if self.edges:
            lines.append("  linkStyle default stroke:#5b8def,stroke-width:1.4px")
        if work_links:
            lines.append(f"  linkStyle {','.join(work_links)} stroke:#57514b,stroke-width:2.6px")
        for i, (url, tip) in self.clicks.items():
            if i not in alias:
                lines.append(f'  click {i} "{url}" "{esc(tip)}"')
        return "\n".join(lines)

    # ---- グラフ JSON（手修正を重ねる前の自動生成の図） ----
    def to_graph(self):
        nodes = []
        for i, n in self.nodes.items():
            nodes.append(
                {
                    "id": i, "text": n["text"], "cls": n["cls"], "type": n["type"], "medium": n["medium"], "actor": n["actor"], "who": n["who"],
                    "who_state": n["who_state"], "hint": n.get("hint"), "group": n.get("group"), "group_title": n.get("group_title"),
                    "url": self.clicks[i][0] if i in self.clicks else None,
                    "source": "auto", "x": None, "y": None, "color": None, "text_edited": False,
                }
            )
        edges = []
        for (a, b), e in self.edges.items():
            e = self.shown(a, b, e)
            edges.append(
                {
                    "id": f"{a}->{b}", "from": a, "to": b, "type": e["type"], "method": e["method"], "handoff": e["handoff"],
                    "show_method": e["show_method"], "method_guess": bool(e.get("method_guess")), "inferred": e["inferred"], "label": e["label"], "note": e.get("note", ""),
                    "source": "auto", "reversed": False, "label_edited": False,
                }
            )
        return {"nodes": nodes, "edges": edges}

    def task_flows(self, shown=None):
        """業務ごとの流れ（その業務の登録から描いた箱と線。線の両はしの箱も含める）。shown（表示する図）にある箱・線だけ"""
        flows = defaultdict(lambda: {"nodes": set(), "edges": set()})
        for key, owners in self.owned.items():
            for tid in owners:
                if isinstance(key, tuple):
                    flows[tid]["edges"].add(key)
                    flows[tid]["nodes"].update(key)
                else:
                    flows[tid]["nodes"].add(key)
        ids = {n["id"] for n in shown["nodes"]} if shown else set(self.nodes)
        # 線は図に描く向きで渡す（向きを反転した線は to → from。Mermaid の線の id もこの向き）
        drawn = {(e["from"], e["to"]): shown_pair(e) for e in shown["edges"]} if shown else {k: k for k in self.edges}
        return {str(tid): {"nodes": sorted(f["nodes"] & ids), "edges": [list(drawn[e]) for e in sorted(f["edges"]) if e in drawn]} for tid, f in flows.items()}

def _node_type(n):
    return n.get("type") if n.get("type") in ("work", "info") else CLS_TYPE.get(n.get("cls"), "work")

def _cls_for(cls, ntype):
    return cls if CLS_TYPE.get(cls) == ntype else ("source" if ntype == "info" else "work")

def shown_pair(e):
    """線の見えている向き（出どころ, 行き先）。向きを反転した線は to から from へ"""
    return (e.get("to"), e.get("from")) if e.get("reversed") else (e.get("from"), e.get("to"))

def graph_to_diagram(graph):
    """手修正を重ねた図（merge_graph の結果）を、閲覧用の流れ図にする"""
    d = Diagram("LR")
    for n in graph.get("nodes", []):
        ntype = _node_type(n)
        cls = _cls_for(n.get("cls"), ntype)
        sub = (n["group"], n.get("group_title") or n["group"]) if n.get("group") else None
        who = None if ntype == "info" else {"actor": n.get("actor"), "label": n.get("who"), "state": n.get("who_state") or ("ok" if n.get("actor") else "unconfirmed")}
        d.node(n["id"], n.get("text"), cls, subgraph=sub, hint=n.get("hint"), medium=n.get("medium"), who=who, color=n.get("color"))
        if n.get("same"):
            d.nodes[n["id"]]["same"] = True
        if n.get("url"):
            d.click(n["id"], n["url"], "押すと、業務の中身を横に出します")
    for e in graph.get("edges", []):
        a, b = shown_pair(e)
        if a in d.nodes and b in d.nodes:
            d.edge(a, b, e["type"], e.get("label") or "", e.get("method"), e.get("handoff"), e.get("show_method"), e.get("inferred"), note=e.get("note"),
                   method_guess=e.get("method_guess"), method_edited=e.get("method_edited"))
    return d.derive_roles()


PLACEHOLDER_TEXTS = {"使いみち未確認", "使う人が分からない", "（渡すもの未確認）", "新しい作業", "新しい情報"}

def _same_box(a, b):
    return (a.get("type") == b.get("type") and normalize_text(a.get("text")) == normalize_text(b.get("text"))
            and (a.get("type") == "info" or normalize_text(a.get("who")) == normalize_text(b.get("who"))))

def _ghost_twin(sn, nodes, saved_edges, auto_edges):
    if sn.get("cls") == "pending":
        vocab = map_vocab()
        key = pending_key(_pending_name(sn.get("text")), vocab)
        return next((x for x in nodes if x.get("source") == "auto" and x.get("cls") in TASK_CLASSES and x.get("group") == sn.get("group")
                     and key in {pending_key(v, vocab) for v in [x.get("text")] + task_aliases(_task_id_of(x["id"]))}), None) if key else None
    twin = next((x for x in nodes if x.get("source") == "auto" and _same_box(x, sn)), None)
    if twin is not None or sn.get("type") != "work" or not normalize_text(sn.get("who")):
        return twin
    feeders = {se.get("from") for se in saved_edges if se.get("to") == sn.get("id")}
    tids = {i for i in map(_task_id_of, feeders) if i}
    task_boxes = {f"t{i}" for i in tids}
    feeders |= task_boxes | {f"o{i}" for i in tids}
    fed = {e["to"] for e in auto_edges if e["from"] in feeders}
    own = {x.get("group_title") for x in nodes if x["id"] in task_boxes and x.get("group_title")}
    whos = {normalize_text(sn.get("who"))} | {normalize_text(recipient_who(sn.get("who"), wp)["label"]) for wp in own}
    return next((x for x in nodes if x.get("source") == "auto" and x.get("type") == "work" and x["id"] in fed
                 and normalize_text(x.get("who")) in whos), None)

def _set_info_roles(nodes, edges):
    """情報の箱の役割を、見えている線から決め直す（業務が書き込む箱は「できるもの」、ほかは「取り出し元」。Diagram.derive_roles と同じ決め方）"""
    by_id = {n["id"]: n for n in nodes}
    made = {b for a, b in (shown_pair(e) for e in edges if e.get("type") == "info") if by_id.get(a, {}).get("cls") in TASK_CLASSES}
    for n in nodes:
        if n.get("type") == "info" and n.get("cls") in ("source", "output"):
            n["cls"] = "output" if n["id"] in made else "source"

def merge_graph(auto, saved):
    result = {
        "schema": 2, "nodes": [], "edges": [], "suppressed_nodes": [], "suppressed_edges": [], "view": None,
        "new_node_ids": [], "needs_layout": True,
    }
    auto_values = lambda e: {"auto_method": e.get("method") or "", "auto_show_method": bool(e.get("show_method")), "auto_method_guess": bool(e.get("method_guess")), "auto_handoff": e.get("handoff") or ""}
    if not saved:
        result["nodes"] = [dict(n) for n in auto["nodes"]]
        result["edges"] = [dict(e, **auto_values(e)) for e in auto["edges"]]
        _set_info_roles(result["nodes"], result["edges"])  # 一度も保存していない図も、閲覧（derive_roles）と同じ色にする
        return result

    s_nodes = {n["id"]: n for n in saved.get("nodes", []) if n.get("id")}
    s_edges = {e["id"]: e for e in saved.get("edges", []) if e.get("id")}
    sup_n = set(saved.get("suppressed_nodes") or [])
    sup_e = set(saved.get("suppressed_edges") or [])
    nodes = []
    for n in auto["nodes"]:
        if n["id"] in sup_n:
            continue
        m = dict(n)
        sn = s_nodes.get(n["id"])
        if sn:
            m["x"], m["y"], m["color"] = sn.get("x"), sn.get("y"), node_color(sn.get("color"), m["type"])
            if sn.get("text_edited") and sn.get("text") and sn["text"].strip() != (m.get("text") or "").strip():
                m["text"] = sn["text"]
                m["text_edited"] = True
                if m["type"] == "info" and not sn.get("medium_edited"):
                    m["medium"] = medium_of(m["text"], m.get("hint"))
            if sn.get("medium_edited") and m["type"] == "info" and vocab_row("media", sn.get("medium")):
                m["medium"], m["medium_edited"] = sn["medium"], True
            if sn.get("who_edited") and m["type"] == "work":
                auto_who, auto_actor = m.get("who"), m.get("actor")
                m["who"], m["who_edited"] = sn.get("who") or "", True
                if sn.get("actor_locked") and vocab_row("actors", sn.get("actor")):
                    m["actor"], m["who_state"], m["actor_locked"] = sn["actor"], "unknown" if sn["actor"] == "unknown" else "ok", True
                elif normalize_text(m["who"]) != normalize_text(auto_who):
                    w = doer_who(m["who"], (m.get("group_title") or "") if auto_actor in ("team", "boss") else "")
                    m["actor"], m["who_state"] = w["actor"], w["state"]
        else:
            result["new_node_ids"].append(n["id"])
        nodes.append(m)
    by_id = {n["id"]: n for n in nodes}
    redirect = {}
    saved_edges = saved.get("edges", [])

    def take_twin(sn):
        twin = _ghost_twin(sn, nodes, saved_edges, auto["edges"])
        if twin is None:
            return False
        redirect[sn["id"]] = twin["id"]
        text = (sn.get("text") or "").strip()
        if twin["cls"] == "work" and text and text not in PLACEHOLDER_TEXTS and normalize_text(text) != normalize_text(sn.get("who")) and not twin.get("text_edited"):
            twin["text"], twin["text_edited"] = text, True
        return True

    def keep_ghost(sn):
        m = dict(sn)
        m.setdefault("type", "work")
        m["cls"] = _cls_for(m.get("cls"), m["type"])
        m["color"] = node_color(m.get("color"), m["type"])
        if m["type"] == "info":
            m["medium"] = m.get("medium") if m.get("medium_edited") and vocab_row("media", m.get("medium")) else medium_of(m.get("text"), m.get("hint"))
        elif not m.get("who_edited") and m.get("source") == "manual":
            m["who"], m["actor"], m["who_state"] = "", "", "unconfirmed"
        elif not (m.get("actor_locked") and vocab_row("actors", m.get("actor"))):
            w = doer_who(m.get("who"), m.get("group_title") or "")
            m["actor"], m["who_state"], m["actor_locked"] = w["actor"], w["state"], False
        nodes.append(m)
        by_id[m["id"]] = m

    for sn in saved.get("nodes", []):
        if sn.get("source") == "manual" and sn.get("id") and sn["id"] not in by_id and not take_twin(sn):
            keep_ghost(sn)
    manual_ends = {x for se in saved_edges if se.get("source") == "manual" for x in (se.get("from"), se.get("to"))}
    for sn in saved.get("nodes", []):
        sid = sn.get("id")
        if sid and sid in manual_ends and sid not in by_id and sid not in redirect and sid not in sup_n and not re.match(r"^[to]\d+$", sid) and not take_twin(sn):
            keep_ghost(sn)

    edges = []
    seen = set()
    for e in auto["edges"]:
        if e["id"] in sup_e or e["from"] not in by_id or e["to"] not in by_id:
            continue
        m = dict(e, **auto_values(e))
        se = s_edges.get(e["id"])
        if se:
            m["reversed"] = bool(se.get("reversed"))
            if se.get("label_edited"):
                m["label"] = se.get("label") or ""
                m["label_edited"] = True
            if se.get("method_edited") and (not se.get("method") or vocab_row("methods", se.get("method"))):
                m["method"] = se.get("method") or ""
                m["show_method"], m["method_edited"], m["method_guess"] = bool(m["method"]), True, False
            if se.get("handoff_edited") and se.get("handoff") in ("push", "pull", "none", ""):
                m["handoff"], m["handoff_edited"] = se.get("handoff"), True
        edges.append(m)
        seen.add(e["id"])
    pairs = {shown_pair(e) for e in edges}  # 見えている向きで重複を見る
    fed = defaultdict(set)
    for e in edges:
        if _task_id_of(e["from"]):
            fed[_task_id_of(e["from"])].add(e["to"])
    for se in saved_edges:
        if se.get("source") != "manual" or se.get("id") in seen:
            continue
        a, orig_b = shown_pair(se)  # 向きを反転した手の線は、見えている向きにそろえる（同じ向きの自動の線と重複させない）
        a, b = redirect.get(a, a), redirect.get(orig_b, orig_b)
        tid = _task_id_of(a)
        # 相手の箱が消えて別の箱に付け替わったときだけ、同じだれの自分の箱へ寄せる（今もある箱へ引いた線はそのまま）
        if tid and orig_b not in by_id and b in by_id and by_id[b].get("source") == "auto" and by_id[b].get("cls") == "work" and b not in fed[tid] and normalize_text(by_id[b].get("who")):
            b = next((x for x in fed[tid] if by_id.get(x, {}).get("cls") == "work" and normalize_text(by_id[x].get("who")) == normalize_text(by_id[b].get("who"))), b)
        if a not in by_id or b not in by_id or a == b or (a, b) in pairs:
            continue
        m = dict(se, id=f"{a}->{b}", auto_method="", auto_show_method=False, auto_method_guess=False, method_guess=False, auto_handoff="", reversed=False, **{"from": a, "to": b})
        if m.get("method") and not vocab_row("methods", m["method"]):
            m["method"], m["show_method"], m["method_edited"] = "", False, False
        m["type"] = "work" if by_id[a].get("type") == "work" and by_id[b].get("type") == "work" else "info"
        edges.append(m)
        seen.add(m["id"])
        pairs.add((a, b))

    _set_info_roles(nodes, edges)
    node_marks = ("text_edited", "medium_edited", "who_edited", "color")
    edge_marks = ("label_edited", "method_edited", "handoff_edited", "reversed")
    edited = bool(sup_n or sup_e) or any(sn.get("source") == "manual" or any(sn.get(k) for k in node_marks) for sn in saved.get("nodes", [])) \
        or any(se.get("source") == "manual" or any(se.get(k) for k in edge_marks) for se in saved_edges)
    result.update(
        nodes=nodes, edges=edges, suppressed_nodes=sorted(sup_n), suppressed_edges=sorted(sup_e),
        view=saved.get("view"), needs_layout=False, edited=edited,
    )
    return result

_KEY_RX = re.compile(r"^[a-z0-9_]{0,20}$")


def _key(v):
    v = str(v or "")
    return v if _KEY_RX.match(v) else ""

def sanitize_graph(data):
    if not isinstance(data, dict):
        raise ValueError("graph must be an object")
    nodes, edges = [], []
    for n in (data.get("nodes") or [])[:2000]:
        if not isinstance(n, dict) or not n.get("id"):
            continue
        ntype = _node_type(n)
        nodes.append(
            {
                "id": str(n["id"])[:80], "text": str(n.get("text") or "").strip()[:200], "type": ntype,
                "cls": _cls_for(n.get("cls"), ntype),
                "medium": _key(n.get("medium")), "actor": _key(n.get("actor")), "who": str(n.get("who") or "").strip()[:100],
                "who_state": n.get("who_state") if n.get("who_state") in ("ok", "unconfirmed", "unknown") else "",
                "hint": _key(n.get("hint")) or None, "group": n.get("group"), "group_title": n.get("group_title"),
                "url": n.get("url"), "source": "manual" if n.get("source") == "manual" else "auto",
                "x": _num(n.get("x")), "y": _num(n.get("y")), "color": node_color(n.get("color"), ntype),
                "text_edited": bool(n.get("text_edited")), "medium_edited": bool(n.get("medium_edited")), "who_edited": bool(n.get("who_edited")),
                "actor_locked": bool(n.get("actor_locked")),
            }
        )
    for e in (data.get("edges") or [])[:4000]:
        if not isinstance(e, dict) or not e.get("from") or not e.get("to"):
            continue
        edges.append(
            {
                "id": str(e.get("id") or f"{e['from']}->{e['to']}")[:170], "from": str(e["from"])[:80], "to": str(e["to"])[:80],
                "type": e.get("type") if e.get("type") in ("work", "info") else "info", "method": _key(e.get("method")),
                "handoff": e.get("handoff") if e.get("handoff") in ("push", "pull", "none") else "", "show_method": bool(e.get("show_method")),
                "inferred": bool(e.get("inferred")), "label": str(e.get("label") or "").strip()[:120], "source": "manual" if e.get("source") == "manual" else "auto",
                "reversed": bool(e.get("reversed")), "label_edited": bool(e.get("label_edited")),
                "method_edited": bool(e.get("method_edited")), "handoff_edited": bool(e.get("handoff_edited")),
            }
        )
    view = data.get("view") if isinstance(data.get("view"), dict) else None
    return {
        "nodes": nodes, "edges": edges,
        "suppressed_nodes": [str(x)[:80] for x in (data.get("suppressed_nodes") or [])][:2000],
        "suppressed_edges": [str(x)[:170] for x in (data.get("suppressed_edges") or [])][:4000],
        "view": {"x": _num(view.get("x")) or 0, "y": _num(view.get("y")) or 0, "zoom": _num(view.get("zoom")) or 1} if view else None,
    }

def _num(v):
    try:
        return float(v) if v is not None else None
    except (TypeError, ValueError):
        return None

# ----- 同じものかもしれない箱（名前の書き方が少し違うだけの箱を見つけ、まとめる・別のものとして控える） -----
def _task_id_of(node_id):
    if not isinstance(node_id, str) or not re.fullmatch(r"[to][0-9]+", node_id):  # isdigit は「²」なども真で、int() が落ちる
        return None
    return int(node_id[1:])

def _pending_name(text):
    return re.sub(r"[（(]\d+人[）)]\s*$", "", (text or "").strip()).strip()

MAP_SAME_KEY = "map_same"
MAP_SAME_AI_KEY = "map_same_ai"
SAME_TIP = "同じものかもしれない箱です（名前の書き方・登録した人の Gr・役割・情報の流れから）。図の下の「同じものかもしれない箱」で、まとめるか別のものかを選べます。"
SAME_CARD_TIP = ("書き方が違うだけで、同じものかもしれない箱です。\n"
                 "「AIで見直す」を押すと、AI が名前の言い換え・表記ゆれ、登録した人の Gr・役割と班、情報の流れ（どの業務から来てどこへ行くか・受け渡しの方法）、業務の中身まで合わせて、人の感覚で組を探します（理由は各行の ⓘ）。"
                 "名前の文字だけで見つけた組も AI が確かめ、別のものと判断した組は出しません。\n"
                 "AI で見直す前の箱や AI が使えないときは、名前の違いが「の」の有無・（Excel）などの書き添え・前に付いた所属・語が1つ入っただけ・並びの違いだけの組を出します。\n"
                 "まとめると、その名前にそろえて線がつながります（「まとめたもの」から戻せます）。別のものなら「別のもの」を押すと、次から出しません。")
SAME_RULE_TIP = ("名前の書き方が少し違うだけで、同じものかもしれない箱です（「の」の有無、（Excel）などの書き添え、前に付いた所属、語が1つ入っただけ、など）。"
                 "まとめると、その名前にそろえて線がつながります（「まとめたもの」から戻せます）。別のものなら「別のもの」を押すと、次から出しません。")
SAME_CONFIDENCE = ("高", "中", "低")
SAME_AI_LIMITS = (("info", "情報", 300), ("task", "業務", 120), ("pending", "未登録の業務", 60), ("link", "前後の業務に書かれた名前", 60))
_TAIL_BRACKET_RX = re.compile(r"^(.*?)[（(]([^（()）]*)[）)]\s*$")


@_per_request
def _map_same():
    data = _json_typed(Setting.get(MAP_SAME_KEY, ""), {})
    return {"info": data.get("info") if isinstance(data.get("info"), dict) else {},
            "distinct": [x for x in (data.get("distinct") or []) if isinstance(x, str)]}

def _save_same(data):
    Setting.set(MAP_SAME_KEY, json.dumps({"info": data["info"], "distinct": data["distinct"]}, ensure_ascii=False))
    if has_request_context():
        g.pop("_map_same", None)

@_per_request
def _map_same_ai():
    data = _json_typed(Setting.get(MAP_SAME_AI_KEY, ""), {})
    pairs = data.get("pairs") if isinstance(data.get("pairs"), dict) else {}
    return {"at": str(data.get("at") or ""), "pairs": {k: v for k, v in pairs.items() if isinstance(v, dict) and v.get("a") and v.get("b")}}

def _save_same_ai(data):
    Setting.set(MAP_SAME_AI_KEY, json.dumps({"at": data["at"], "pairs": data["pairs"]}, ensure_ascii=False))
    if has_request_context():
        g.pop("_map_same_ai", None)

def canon_info(name):
    aliases, value, seen = _map_same()["info"], name, set()
    while name_key(value) in aliases and name_key(value) not in seen:
        seen.add(name_key(value))
        value = aliases[name_key(value)]
    return value

def name_core(name):
    text = unicodedata.normalize("NFKC", str(name or "")).strip()
    m = _TAIL_BRACKET_RX.match(text)
    if m:
        outer, inner = m.group(1).strip(), m.group(2).strip()
        parts = [x for x in re.split(r"[・、,]", inner) if x.strip()]
        if parts and all(_bare_medium(normalize_text(x)) for x in parts):
            text = outer
        elif outer and _bare_medium(normalize_text(outer)):
            text = inner
        else:
            text = outer + inner
    return normalize_text(text).replace("の", "")

def _subsequence(short, long_):
    rest = iter(long_)
    return all(ch in rest for ch in short)

@_per_request
def _generic_names():
    vocab = map_vocab()
    words = set(C.INPUT_SOURCES) | set(C.TOOLS)
    for group in ("media", "methods"):
        for r in vocab[group]:
            words |= {r["label"], *_plain_words(r)}
    return {name_core(w) for w in words if w}

def looks_same(a, b):
    ca, cb = name_core(a), name_core(b)
    if not ca or not cb or normalize_text(a) == normalize_text(b) or ca in _generic_names() or cb in _generic_names():
        return False
    if ca == cb:
        return True
    short, long_ = sorted((ca, cb), key=len)
    if len(short) >= 3 and short in long_:
        return True
    if len(short) >= 4 and len(short) >= 0.6 * len(long_) and _subsequence(short, long_):
        return True
    return len(short) >= 4 and len(short) == len(long_) and sorted(short) == sorted(long_)

def same_pair_key(a, b):
    return "|".join(sorted((name_key(a), name_key(b))))

def _media_differ(x, y):
    known = [m for m in ((x.get("medium") or "unknown"), (y.get("medium") or "unknown")) if m not in ("unknown", "doc")]
    return len(known) == 2 and known[0] != known[1]

def _same_info_node(n):
    """同じものかもしれない組の相手になれる情報の箱（名前があり、仮の名前でない）"""
    return n.get("type") == "info" and (n.get("text") or "").strip() and n["text"] not in PLACEHOLDER_TEXTS

def _unmatched_links(tasks):
    """前後の業務の欄に書かれた名前のうち、登録済みの業務に当たらないもの（業務, 欄, 名前）"""
    for t in tasks:
        for field in ("prev_task", "next_task"):
            for name in task_names(getattr(t, field)):
                if not _match_tasks(name, tasks, exclude=t, limit=1):
                    yield t, field, name

def _rule_same_candidates(graph, tasks, distinct):
    out, seen = [], set()

    def add(kind, a, b, ids=(), **extra):
        key = same_pair_key(a, b)
        if key in distinct or key in seen:
            return
        seen.add(key)
        out.append(dict(extra, kind=kind, a=a, b=b, key=key, ids=list(ids)))

    nodes = graph.get("nodes") or []
    info = [n for n in nodes if _same_info_node(n)]
    for i, x in enumerate(info):
        for y in info[i + 1:]:
            if not _media_differ(x, y) and looks_same(x["text"], y["text"]):
                add("info", x["text"], y["text"], (x["id"], y["id"]))
    work = [n for n in nodes if n.get("cls") in TASK_CLASSES + ("pending",)]
    for i, x in enumerate(work):
        for y in work[i + 1:]:
            if (x.get("group") or "") != (y.get("group") or "") or (x["cls"] == "pending" and y["cls"] == "pending"):
                continue
            pend, task = (x, y) if x["cls"] == "pending" else (y, x) if y["cls"] == "pending" else (None, None)
            if pend is not None and looks_same(_pending_name(pend["text"]), task["text"]):
                add("pending", _pending_name(pend["text"]), task["text"], (pend["id"], task["id"]), task_id=_task_id_of(task["id"]))
            elif pend is None and looks_same(x["text"], y["text"]):
                add("task", x["text"], y["text"], (x["id"], y["id"]), task_ids=[_task_id_of(x["id"]), _task_id_of(y["id"])])
    for t, field, name in _unmatched_links(tasks):
        for o in tasks:
            if o is not t and looks_same(name, o.name):
                add("link", name, o.name, task_id=o.id, owner=t.name, owner_id=t.id, field=field)
    return out

def _same_targets(graph, tasks):
    """同じものかもしれない組の相手になれるもの: 情報の箱・登録済みの業務・未登録の業務（月次）・前後の業務に書かれた名前"""
    nodes = graph.get("nodes") or []
    by_id = {t.id: t for t in tasks}
    info = [{"kind": "info", "name": n["text"], "node": n} for n in nodes if _same_info_node(n)]
    work = [{"kind": "task", "name": n["text"], "node": n, "task": by_id[_task_id_of(n["id"])]} for n in nodes
            if n.get("cls") in TASK_CLASSES and n["id"].startswith("t") and _task_id_of(n["id"]) in by_id]
    pending = [{"kind": "pending", "name": _pending_name(n["text"]), "node": n} for n in nodes if n.get("cls") == "pending" and _pending_name(n["text"])]
    links, seen = [], set()
    for t, field, name in _unmatched_links(tasks):
        if (name_key(name), t.id, field) not in seen:
            seen.add((name_key(name), t.id, field))
            links.append({"kind": "link", "name": name, "node": None, "owner": t, "field": field})
    return {"info": info, "task": work, "pending": pending, "link": links}

def _resolve_same(rec, targets):
    """控えた AI の判断を、いまの図の箱に当てはめる（箱が消えた・名前が変わった組は出さない）"""
    kind, ai = rec.get("kind"), {"confidence": rec.get("confidence") or "中", "reason": rec.get("reason") or ""}
    find = lambda group, name: [x for x in targets[group] if name_key(x["name"]) == name_key(name)]
    task_of = lambda tid: next((x for x in targets["task"] if x["task"].id == tid), None)
    if kind == "info":
        xs, ys = find("info", rec["a"]), find("info", rec["b"])
        if xs and ys:
            return {"kind": kind, "a": xs[0]["name"], "b": ys[0]["name"], "ids": [x["node"]["id"] for x in xs + ys], "ai": ai}
    elif kind in ("pending", "link"):
        xs, tx = find(kind, rec["a"]), task_of(rec.get("task_id"))
        if xs and tx is not None:
            c = {"kind": kind, "a": xs[0]["name"], "b": tx["name"], "task_id": tx["task"].id, "ids": [x["node"]["id"] for x in xs if x["node"]] + [tx["node"]["id"]], "ai": ai}
            if kind == "link":
                c.update(owner=xs[0]["owner"].name, owner_id=xs[0]["owner"].id, field=xs[0]["field"])
            return c
    elif kind == "task":
        ids = list(rec.get("task_ids") or [])[:2]
        tx, ty = (task_of(ids[0]), task_of(ids[1])) if len(ids) == 2 else (None, None)
        if tx is not None and ty is not None and tx is not ty:
            return {"kind": kind, "a": tx["name"], "b": ty["name"], "task_ids": [tx["task"].id, ty["task"].id], "ids": [tx["node"]["id"], ty["node"]["id"]], "ai": ai}
    return None

def same_candidates(graph, tasks):
    """AI が同じかもしれないとした組（確からしさの高い順）と、名前の文字だけで見つけた組のうち AI が別のものとしていない組"""
    distinct, judged = set(_map_same()["distinct"]), _map_same_ai()["pairs"]
    out, seen = [], set()

    def keep(c):
        c["key"] = same_pair_key(c["a"], c["b"])
        if c["key"] in distinct or c["key"] in seen:
            return
        seen.add(c["key"])
        out.append(c)

    if judged:
        targets = _same_targets(graph, tasks)
        rank = lambda r: SAME_CONFIDENCE.index(r.get("confidence")) if r.get("confidence") in SAME_CONFIDENCE else 1
        for rec in sorted((r for r in judged.values() if r.get("same")), key=rank):
            c = _resolve_same(rec, targets)
            if c is not None:
                keep(c)
    for c in _rule_same_candidates(graph, tasks, distinct):
        rec = judged.get(c["key"])
        if rec is None or rec.get("same"):
            keep(c)
    marked = {i for c in out for i in c["ids"]}
    for n in graph.get("nodes") or []:
        if n.get("id") in marked:
            n["same"] = True
    return out

def same_focus_ids(cands):
    """図で見るときの中心の箱: 組の箱。前後の業務に書かれた名前の組は、書いた業務と相手の業務"""
    ids = []
    for c in cands:
        ids += c.get("ids") or []
        if c["kind"] == "link":
            ids += [f"t{i}" for i in (c.get("task_id"), c.get("owner_id")) if i]
    return ids

def focus_graph(graph, ids):
    """指定した箱と、線で直接つながる箱だけの図（同じものかもしれない箱が流れのどこにあるかを見るため）"""
    ids = {i for i in ids if i}
    edges = graph.get("edges") or []
    keep = set(ids)
    for e in edges:
        if e.get("from") in ids or e.get("to") in ids:
            keep |= {e.get("from"), e.get("to")}
    return dict(graph, nodes=[n for n in graph.get("nodes") or [] if n.get("id") in keep],
                edges=[e for e in edges if e.get("from") in keep and e.get("to") in keep])

def same_done():
    rows = [{"kind": "info", "alias": a, "canon": c} for a, c in _map_same()["info"].items()]
    names = {t.id: t.name for t in Task.query.all()}
    for tid, aliases in ((_map_written().get("names") or {}).items()):
        for a in aliases if isinstance(aliases, list) else []:
            if str(tid).isdecimal() and int(tid) in names:
                rows.append({"kind": "task", "alias": a, "canon": names[int(tid)]})
    return rows

# ----- 同じものかもしれない箱を AI に見てもらう（名前の言い換え・登録した人の Gr・役割・情報の流れを合わせて、人の感覚で） -----
SAME_AI_PROMPT = """あなたは製造部の業務マップを整理する担当です。人によって書き方が違うだけで、実は同じもの（同じ帳票・ファイル・システム・情報、または同じ業務）かもしれない箱の組を、人が見たときの感覚で漏れなく探します。

## 判断の手がかり（いくつも合わせて判断する）
- 名前: 言い換え・略し方・表記ゆれ（漢字とかな、全角と半角、英字の略語、助詞や「の」の有無、（Excel）などの書き添え、Gr・役割名や部署名を前に付けたもの、語の順番）
- 登録した人の Gr・役割・班: 同じ Gr・役割（とくに同じ班）の人どうしは、同じものを別の書き方で書いていることが多い
- 情報の流れ: 同じ業務から出て同じ業務に入る、受け渡しの方法が同じ、種類（Excel・紙・システムなど）が同じ
- 業務なら: できるもの・情報のもと・手順・頻度が似ている
## 同じとしないもの
- 名前は似ていても中身が違うもの（日報と月報、受注と発注、入荷と出荷、不良と進捗、集計表と元の記録など）
- 種類がはっきり違い、同じ情報とも言えないもの
- メール・Excel のような区分名だけの名前
- 情報の箱は、名前がまったく同じなら、すでに1つの箱になっています。書き方が違う組を探してください
## 組にしてよい種類
- 情報と情報
- 業務と業務（別々に登録された同じ業務）
- 未登録の業務（月次アンケートで挙がった名前）と業務
- 前後の業務に書かれた名前と業務
## 機械的に見つけた候補
名前の文字だけで見つけた組です。1組ずつ確かめ、同じかもしれないなら same: true、別のものなら same: false を必ず返してください。
## 返し方（JSON だけを返す）
{"pairs": [{"a": "箱の id", "b": "箱の id", "same": true, "confidence": "高", "reason": "判断の理由"}]}
- same: true は、同じかもしれないと思う組をすべて返す（候補になかった組も）。人が確かめる価値があれば、確信が低くても confidence を「低」にして返す
- confidence は「高」「中」「低」のどれか
- reason は60字以内の日本語で、何が同じ・似ているか（Gr・役割、流れ、名前など）を具体的に書く。人名は書かない
- 「人が別のものとした組」は返さない"""


def _same_ai_payload(graph, targets, rule, distinct):
    """AI に見せる材料。箱には短い id を付け、人名は伏せる。名前の文字だけの候補と、人が別のものとした組も添える"""
    nodes = {n["id"]: n for n in graph.get("nodes") or []}
    edges = [e for e in graph.get("edges") or [] if e.get("type") == "info"]
    mk = lambda v: mask_person_names(str(v or "")).strip()[:120]
    gr = lambda n: (n or {}).get("group_title") or ""
    prefix = {"info": "i", "task": "w", "pending": "p", "link": "l"}
    index, payload, cut = {}, {}, []
    for group, label, limit in SAME_AI_LIMITS:
        items = targets[group]
        if len(items) > limit:
            cut.append(f"{label} {limit} 件")
        rows = []
        for i, x in enumerate(items[:limit], 1):
            sid = f"{prefix[group]}{i}"
            index[sid] = x
            row = {"id": sid, "名前": mk(x["name"])}
            if group == "info":
                n, flows = x["node"], []
                for e in edges:
                    if e["to"] == n["id"] and e["from"] in nodes:
                        w, way = nodes[e["from"]], "作る・出す"
                    elif e["from"] == n["id"] and e["to"] in nodes:
                        w, way = nodes[e["to"]], "受け取って使う"
                    else:
                        continue
                    flow = {"業務": mk(w.get("text")), "Gr・役割": gr(w), "向き": way, "方法": vocab_label("methods", e["method"]) if e.get("method") else ""}
                    if (e.get("note") or "").strip():
                        flow["中身"] = mk(e["note"])
                    flows.append(flow)
                row.update({"種類": vocab_label("media", n["medium"]) if n.get("medium") not in (None, "", "unknown") else "",
                            "Gr・役割": sorted({f["Gr・役割"] for f in flows if f["Gr・役割"]}), "流れ": flows[:8]})
            elif group == "task":
                t = x["task"]
                row.update({"Gr・役割": t.workplace.name if t.workplace else "", "班": (t.respondent.shift_team if t.respondent else "") or "",
                            "できるもの": mk(t.output), "情報のもと": mk(t.inputs_note or "・".join(t.inputs_list)),
                            "手順": [mk(st.get("action")) for st in t.steps[:5]], "頻度": t.frequency or ""})
            elif group == "pending":
                row["Gr・役割"] = gr(x["node"])
            else:
                t = x["owner"]
                row.update({"書いた業務": mk(t.name), "Gr・役割": t.workplace.name if t.workplace else "", "前後": "前の業務" if x["field"] == "prev_task" else "後の業務"})
            rows.append(row)
        payload[label] = rows
    sid_of, by_key = {}, {}
    for sid, x in index.items():
        sid_of.setdefault((x["kind"], name_key(x["name"])), sid)
        by_key.setdefault(name_key(x["name"]), sid)
        if x["kind"] == "task":
            sid_of[("task_id", x["task"].id)] = sid

    def pair_ids(c):
        if c["kind"] == "info":
            return sid_of.get(("info", name_key(c["a"]))), sid_of.get(("info", name_key(c["b"])))
        if c["kind"] in ("pending", "link"):
            return sid_of.get((c["kind"], name_key(c["a"]))), sid_of.get(("task_id", c.get("task_id")))
        ids = list(c.get("task_ids") or [])
        return (sid_of.get(("task_id", ids[0])), sid_of.get(("task_id", ids[1]))) if len(ids) == 2 else (None, None)

    payload["機械的に見つけた候補"] = [list(ids) for ids in map(pair_ids, rule) if all(ids)]
    payload["人が別のものとした組"] = [[by_key[x], by_key[y]] for x, _, y in (k.partition("|") for k in distinct) if x in by_key and y in by_key]
    return payload, index, cut

def _same_kind(x, y):
    if not x or not y or x is y:
        return None
    return {frozenset({"info"}): "info", frozenset({"task"}): "task", frozenset({"pending", "task"}): "pending",
            frozenset({"link", "task"}): "link"}.get(frozenset({x["kind"], y["kind"]}))

def _same_ai_pairs(data, index):
    """AI の答えのうち、ある箱どうしで、組にしてよい種類のものだけを、名前の組で控える形にする"""
    out = {}
    for p in (data.get("pairs") if isinstance(data.get("pairs"), list) else [])[:300]:
        if not isinstance(p, dict):
            continue
        x, y = index.get(str(p.get("a") or "").strip()), index.get(str(p.get("b") or "").strip())
        kind = _same_kind(x, y)
        if kind is None:
            continue
        if kind in ("pending", "link") and x["kind"] == "task":
            x, y = y, x
        if kind != "task" and name_key(x["name"]) == name_key(y["name"]):
            continue
        conf = str(p.get("confidence") or "").strip()
        rec = {"kind": kind, "a": x["name"], "b": y["name"], "same": str(p.get("same")).strip().lower() not in ("false", "0", "no"),
               "confidence": conf if conf in SAME_CONFIDENCE else "中", "reason": _masked_clip(p.get("reason") or "", 120)}
        if kind in ("pending", "link"):
            rec["task_id"] = y["task"].id
        elif kind == "task":
            rec["task_ids"] = [x["task"].id, y["task"].id]
        out[same_pair_key(x["name"], y["name"])] = rec
    return out

def review_same_with_ai(workplace_id):
    """いま見ている範囲の業務マップを AI に見せ、同じものかもしれない組を控え直す。戻り値は (お知らせの種類, 文)"""
    scoped = _drawn_tasks(_filtered_tasks(workplace_id))
    tasks, graph = scoped[0], _merged_graph("info", workplace_id, scoped)
    distinct = set(_map_same()["distinct"])
    with show_names():
        targets = _same_targets(graph, tasks)
        rule = _rule_same_candidates(graph, tasks, distinct)
    payload, index, cut = _same_ai_payload(graph, targets, rule, distinct)
    if len(index) < 2:
        return "info", "見直す箱がありません。"
    text = _call_ai(SAME_AI_PROMPT, json.dumps(payload, ensure_ascii=False))
    data = _extract_json(text)
    if not isinstance(data, dict):
        why = "答えを読み取れませんでした" if text else (_LAST_ERROR["text"] or "原因不明")
        return "danger", f"AI から同じものかもしれない組を受け取れませんでした（{why}）。もう一度押してください。"
    pairs = _same_ai_pairs(data, index)
    names = {name_key(x["name"]) for x in index.values()}
    kept = {k: v for k, v in _map_same_ai()["pairs"].items() if not (name_key(v["a"]) in names and name_key(v["b"]) in names)}
    kept.update(pairs)
    _save_same_ai({"at": _ai_stamp(), "pairs": kept})
    db.session.commit()
    rejected = sum(1 for c in rule if c["key"] in pairs and not pairs[c["key"]]["same"])
    message = f"AI で見直しました。同じものかもしれない組は {sum(1 for v in pairs.values() if v['same'])} 件です。"
    if rejected:
        message += f"名前の文字だけで見つけた組のうち {rejected} 件は、別のものと判断しました。"
    if cut:
        message += "箱が多いため、" + "・".join(cut) + "までを見ました。"
    return "success", message

# ----- 手修正の業務データへの書き戻し -----
def append_text(existing, value):
    existing = (existing or "").strip()
    value = (value or "").strip()
    if not value:
        return existing
    if not existing:
        return value
    if any(normalize_text(p) == normalize_text(value) for p in task_names(existing) + _names(existing)):
        return existing
    return existing + "、" + value

def remove_text(existing, value, exact=False):
    existing = (existing or "").strip()
    value = (value or "").strip()
    if not existing or not value:
        return existing
    parts = task_names(existing)
    kept = [p for p in parts if not (pending_key(p) == pending_key(value) if exact else _mentions(p, value))]
    return existing if len(kept) == len(parts) else "、".join(kept)

def rename_text(existing, old, new):
    parts, out, key = task_names(existing), [], pending_key(old)
    for p in parts:
        p = new if pending_key(p) == key else p
        if p not in out:
            out.append(p)
    return (existing or "").strip() if out == parts else "、".join(out)

MAP_WRITTEN_KEY = "map_written"


@_per_request
def _map_written():
    return _json_typed(Setting.get(MAP_WRITTEN_KEY, ""), {})

def remember_written(kind, task_id, value):
    data = _map_written()
    names = data.setdefault(kind, {}).setdefault(str(task_id), [])
    if value and value not in names:
        names.append(value)
        Setting.set(MAP_WRITTEN_KEY, json.dumps(data, ensure_ascii=False))

def forget_written(kind, value):
    data = _map_written()
    lists = [names for names in (data.get(kind) or {}).values() if isinstance(names, list) and value in names]
    for names in lists:
        names.remove(value)
    if lists:
        Setting.set(MAP_WRITTEN_KEY, json.dumps(data, ensure_ascii=False))

def written_links():
    return {v for ids in (_map_written().get("links") or {}).values() if isinstance(ids, list) for v in ids}

def task_aliases(task_id):
    return list((_map_written().get("names") or {}).get(str(task_id)) or []) if task_id else []

def written_sources(t, info_from=None):
    names = (_map_written().get("sources") or {}).get(str(t.id)) if t is not None and t.id else None
    if not names:
        return set()
    text = t.info_from if info_from is None else info_from
    return {normalize_text(v) for v in names} & {normalize_text(v) for v in task_names(text) + _names(text, dots=True)}

def writeback_candidates(saved, tasks_by_id):
    cands = []
    if not saved:
        return cands
    nodes = {n["id"]: n for n in saved.get("nodes", []) if n.get("id")}

    def task_of(node_id):
        tid = _task_id_of(node_id) if str(node_id or "").startswith("t") else None  # o〜（できるもの）は業務の箱ではない
        return tasks_by_id.get(tid) if tid else None

    def node_of(node_id):
        return nodes.get(node_id) or {}

    def text_of(node_id):
        return (node_of(node_id).get("text") or "").strip()

    for n in saved.get("nodes", []):
        t = task_of(n.get("id")) if n.get("text_edited") else None
        new = (n.get("text") or "").strip()
        if t and new and new != t.name:
            key, refs, partial = pending_key(t.name), [], []
            for o in tasks_by_id.values():
                if o.id == t.id:
                    continue
                for f in ("prev_task", "next_task"):
                    for p in task_names(getattr(o, f)):
                        if pending_key(p) == key:
                            refs.append((o, f))
                        elif _mentions(p, t.name):
                            partial.append((o, f, p))
            refs = list(dict.fromkeys(refs))
            text = f"業務名「{t.name}」を「{new}」に変更"
            if refs:
                text += "（" + "、".join(dict.fromkeys(f"「{o.name}」" for o, _ in refs)) + f"の前後の業務に書いた「{t.name}」も直す）"
            cands.append(
                {
                    "id": f"rename:{t.id}", "task_id": t.id, "text": text,
                    "ops": [{"task_id": t.id, "field": "name", "action": "set", "value": new, "old": t.name}]
                           + [{"task_id": o.id, "field": f, "action": "rename", "old": t.name, "value": new} for o, f in refs],
                }
            )
            for o, f, p in partial:
                to = p.replace(t.name, new) if t.name in p else new
                side = "前の業務" if f == "prev_task" else "後の業務"
                cands.append(
                    {
                        "id": f"rename:{t.id}:{o.id}:{f}:{nid('r', p)}", "task_id": o.id, "checked": False,
                        "text": f"「{o.name}」の{side}に書いた「{p}」を「{to}」に直す（業務名「{t.name}」と名前の一部だけが同じなので、選んだときだけ直す）",
                        "ops": [{"task_id": o.id, "field": f, "action": "rename", "old": p, "value": to}],
                    }
                )

    for e in saved.get("edges", []):
        if e.get("source") != "manual":
            continue
        a, b = shown_pair(e)
        ta, tb = task_of(a), task_of(b)
        na, nb = node_of(a), node_of(b)
        if ta and tb and ta.id != tb.id:
            cands.append(
                {
                    "id": f"seq:{ta.id}:{tb.id}", "task_id": ta.id, "link": f"{a}->{b}",
                    "text": f"「{ta.name}」の後の業務に「{tb.name}」、「{tb.name}」の前の業務に「{ta.name}」を追加",
                    "ops": [
                        {"task_id": ta.id, "field": "next_task", "action": "append", "value": tb.name, "name_of": tb.id},
                        {"task_id": tb.id, "field": "prev_task", "action": "append", "value": ta.name, "name_of": ta.id},
                    ],
                }
            )
        elif tb and not ta:
            src = text_of(a)
            if na.get("type") == "info":
                if not src or src in PLACEHOLDER_TEXTS or src.endswith("（名前未確認）"):
                    continue
                if src in C.SYSTEM_SOURCES:
                    cands.append({"id": f"input:{tb.id}:{a}", "task_id": tb.id, "text": f"「{tb.name}」の入力情報に「{src}」を追加",
                                  "ops": [{"task_id": tb.id, "field": "inputs", "action": "add_list", "value": src}]})
                else:
                    cands.append({"id": f"info_from:{tb.id}:{a}", "task_id": tb.id, "text": f"「{tb.name}」の情報の受け取り元に「{src}」を追加",
                                  "ops": [{"task_id": tb.id, "field": "info_from", "action": "append", "value": src}]})
            elif na.get("cls") == "pending":
                name = _pending_name(src)
                if name:
                    cands.append({"id": f"prev:{tb.id}:{a}", "task_id": tb.id, "link": f"{a}->{b}", "text": f"「{tb.name}」の前の業務に「{name}」を追加",
                                  "ops": [{"task_id": tb.id, "field": "prev_task", "action": "append", "value": name}]})
            elif na.get("cls") != "warn":
                who = (na.get("who") or "").strip()
                content = "" if src in PLACEHOLDER_TEXTS or normalize_text(src) == normalize_text(who) else src
                ops = [{"task_id": tb.id, "field": "prev_task", "action": "append", "value": content}] if content else []
                if who:
                    ops.append({"task_id": tb.id, "field": "actors", "action": "append", "value": who})
                if ops:
                    text = "、".join(([f"前の業務に「{content}」"] if content else []) + ([f"関わる人・部署に「{who}」"] if who else []))
                    cands.append({"id": f"prev:{tb.id}:{a}", "task_id": tb.id, "text": f"「{tb.name}」の{text}を追加", "ops": ops})
        elif ta and not tb and nb.get("type") == "work" and nb.get("cls") != "warn":
            who = (nb.get("who") or "").strip()
            content = text_of(b)
            if nb.get("cls") == "pending":
                name = _pending_name(content)
                if name:
                    cands.append({"id": f"next:{ta.id}:{b}", "task_id": ta.id, "link": f"{a}->{b}", "text": f"「{ta.name}」の後の業務に「{name}」を追加",
                                  "ops": [{"task_id": ta.id, "field": "next_task", "action": "append", "value": name}]})
            elif who:
                actor = nb.get("actor") or ""
                user = actor_user(actor) if nb.get("who_state") == "ok" else ""
                if nb.get("actor_locked") and actor != "unknown" and vocab_row("actors", actor) and recipient_who(who, _own_wp(ta))["actor"] != actor:
                    who = f"{who}（{actor_user(actor) or vocab_label('actors', actor)}）"
                ops = [{"task_id": ta.id, "field": "output_users_note", "action": "append", "value": who}]
                if user and user != "分からない":
                    ops.append({"task_id": ta.id, "field": "output_users", "action": "add_list", "value": user})
                cands.append({"id": f"user:{ta.id}:{b}", "task_id": ta.id, "text": f"「{ta.name}」のアウトプットの利用者に「{who}」を追加", "ops": ops})
            elif content and content not in PLACEHOLDER_TEXTS:
                cands.append({"id": f"next:{ta.id}:{b}", "task_id": ta.id, "text": f"「{ta.name}」の後の業務に「{content}」を追加",
                              "ops": [{"task_id": ta.id, "field": "next_task", "action": "append", "value": content}]})

    for eid in saved.get("suppressed_edges", []):
        if "->" not in str(eid):
            continue
        a, b = str(eid).split("->", 1)
        ta, tb = task_of(a), task_of(b)
        if ta and tb and ta.id != tb.id:
            if mentions_task(ta.next_task, tb.name) or mentions_task(tb.prev_task, ta.name):
                cands.append(
                    {
                        "id": f"unseq:{ta.id}:{tb.id}", "task_id": ta.id, "unlink": f"{a}->{b}",
                        "text": f"「{ta.name}」の後の業務から「{tb.name}」、「{tb.name}」の前の業務から「{ta.name}」を外す",
                        "ops": [
                            {"task_id": ta.id, "field": "next_task", "action": "remove", "value": tb.name, "name_of": tb.id},
                            {"task_id": tb.id, "field": "prev_task", "action": "remove", "value": ta.name, "name_of": ta.id},
                        ],
                    }
                )
        elif ta and node_of(b).get("cls") == "pending" and _pending_name(text_of(b)):
            name = _pending_name(text_of(b))
            cands.append({"id": f"unnext:{ta.id}:{b}", "task_id": ta.id, "unlink": f"{a}->{b}", "text": f"「{ta.name}」の後の業務から「{name}」を外す",
                          "ops": [{"task_id": ta.id, "field": "next_task", "action": "remove", "value": name, "exact": True}]})
        elif tb and node_of(a).get("cls") == "pending" and _pending_name(text_of(a)):
            name = _pending_name(text_of(a))
            cands.append({"id": f"unprev:{tb.id}:{a}", "task_id": tb.id, "unlink": f"{a}->{b}", "text": f"「{tb.name}」の前の業務から「{name}」を外す",
                          "ops": [{"task_id": tb.id, "field": "prev_task", "action": "remove", "value": name, "exact": True}]})

    return [c for c in cands if any(_op_change(op, tasks_by_id) for op in c["ops"])]

WRITEBACK_FIELDS = {"name", "next_task", "prev_task", "inputs", "info_from", "actors", "output_users_note", "output_users"}


def _op_change(op, tasks_by_id):
    t = tasks_by_id.get(op["task_id"])
    if t is None or op["field"] not in WRITEBACK_FIELDS:
        return None
    if op.get("name_of") in tasks_by_id:
        op = dict(op, value=tasks_by_id[op["name_of"]].name)
    current = getattr(t, op["field"]) or ""
    new = _new_value(current, op)
    if new != current or (op["field"] == "info_from" and normalize_text(mask_person_names(op["value"])) not in written_sources(t, new)):
        return t, new
    return None

def _new_value(current, op):
    action = op["action"]
    value = op["value"] if action in ("remove", "add_list") else mask_person_names(op["value"])
    if action == "set":
        return value
    if action == "append":
        return append_text(current, value)
    if action == "remove":
        return remove_text(current, value, op.get("exact"))
    if action == "rename":
        return rename_text(current, op["old"], value)
    if action == "add_list":
        items = C.split_list(current)
        if value not in items:
            items.append(value)
        return C.join_list(items)
    return current

def apply_writeback(candidates, selected_ids, tasks_by_id):
    applied, edited = 0, OrderedDict()
    for c in candidates:
        if c["id"] not in selected_ids:
            continue
        for op in c["ops"]:
            change = _op_change(op, tasks_by_id)
            if change:
                t, new = change
                if new != (getattr(t, op["field"]) or ""):
                    setattr(t, op["field"], new)
                    unmark_estimate(t, op["field"])
                    edited[t.id] = t
                applied += 1
                if op["field"] == "info_from":
                    remember_written("sources", op["task_id"], mask_person_names(op["value"]))
                elif op["field"] == "name" and op.get("old"):
                    remember_written("names", op["task_id"], op["old"])
        if c.get("link"):
            remember_written("links", c["task_id"], c["link"])
        if c.get("unlink"):
            forget_written("links", c["unlink"])
    refreshed = [_after_info_edit(t) for t in edited.values()]
    return applied, refreshed.count("ai")

# ----- 共通 -----
def _wp_name(t):
    return t.workplace.name if t.workplace else "Gr・役割未設定"

def _frame(workplace_id, name):
    return f"wp{workplace_id or 0}", name

def _own_wp(t):
    return t.workplace.name if t is not None and t.workplace else ""

def task_cls(t):
    if t.status == "完了":
        return "abolished" if t.decision == "廃止" else "done"
    return "hold" if t.status == "保留" else "task"

def _task_node(d, t):
    tid = f"t{t.id}"
    d.node(tid, t.name, task_cls(t), subgraph=_frame(t.workplace_id, _wp_name(t)),
           who={"actor": "team", "label": task_doer(t), "state": "ok"})
    d.click(tid, url_for("cases.detail", task_id=t.id), "押すと、業務の中身を横に出します")
    return tid

def _task_output(d, t, tid, dups=None):
    output = canon_info(t.output)
    oid = d.node(f"o{t.id}", output, "dupout" if dups and name_key(output) in dups else "output")
    d.edge(tid, oid, "info")
    return oid

def _output_box(d, node_id, after, text=""):
    node = d.node(node_id, text or "（渡すもの未確認）", "output", medium=None if text.strip() else "unknown")
    d.edge(after, node, "info")
    return node

_TASK_NAMES_RX = re.compile(r"[\n、,，]+")


def task_names(text):
    out = []
    for part in _TASK_NAMES_RX.split(text or ""):
        part = part.strip()
        if part and part not in out:
            out.append(part)
    return out

def name_key(name):
    return normalize_text(unicodedata.normalize("NFKC", str(name or "")))

def pending_key(name, vocab=None):
    return name_key(mask_person_names(name, vocab))

def task_name_keys(t, vocab=None):
    """登録済みの業務を名前で探すときの鍵（業務名・月次の業務名・業務マップでまとめた別名）"""
    return {pending_key(v, vocab) for v in [t.name, t.monthly_name] + task_aliases(t.id) if v}

def _mentions(part, name):
    np_, nn = normalize_text(part), normalize_text(name)
    return len(np_) >= 2 and len(nn) >= 3 and (nn in np_ or (len(np_) >= 4 and np_ in nn))

def _mentions_text(text, name):
    return any(_mentions(p, name) for p in task_names(text))

def mentions_task(text, name):
    """前後の業務の欄などの text が業務名 name に当たるか。業務名は登録時に氏名を置き換えているので、text も置き換えてから比べる"""
    return _mentions_text(mask_person_names(text), name)

def _match_tasks(text, tasks, exclude=None, limit=3):
    text = mask_person_names(text)
    hits = []
    for t in tasks:
        if t is not exclude and any(_mentions_text(text, n) for n in [t.name] + task_aliases(t.id)):
            hits.append((len(normalize_text(t.name)), t))
    hits.sort(key=lambda x: -x[0])
    return [t for _, t in hits[:limit]]

_SPLIT_NAMES_RX = re.compile(r"[、,，／/\n]+")


def step_receives(x):
    out = []
    for r in (x.get("receive") if isinstance(x, dict) else None) or []:
        if not isinstance(r, dict):
            continue
        item = {k: str(r.get(k) or "").strip() for k in ("from", "what", "how")}
        if item["from"] or item["what"]:
            out.append(item)
    return out

def _receive_covers(recs):
    return {normalize_text(r["from"]) for r in recs if r["from"]}

def source_infos(names, inp, action):
    if len(names) < 2:
        return {}
    items = _names(inp)
    if len(items) == len(names):
        return dict(zip(names, items))
    text, out = action or "", {}
    for n in names:
        k = text.find(n + "から")
        if k < 0:
            continue
        rest = text[k + len(n) + 2:].lstrip("、, ")
        for other in names:
            j = rest.find(other + "から") if other != n else -1
            if j >= 0:
                rest = rest[:j]
        rest = re.split(r"[、。,，を]", rest)[0].strip()
        rest = re.sub(r"(と|や|および|及び)$", "", rest).strip()
        if rest and len(rest) <= 30:
            out[n] = rest
    return out

def _names(value, dots=False):
    names = [v.strip() for v in _SPLIT_NAMES_RX.split(value or "") if v.strip()]
    if not dots:
        return names
    out = []
    for v in names:
        parts = [p.strip() for p in _split_dots(v)]
        if len(parts) > 1 and all(len(p) >= 2 for p in parts) and not any(vnorm(found) in vnorm(v) and "・" in found for found, _ in _workplace_names()):
            out.extend(parts)
        else:
            out.append(v)
    return out

def _split_dots(text):
    parts, cur, depth = [], "", 0
    for ch in text:
        if ch in "（(「『【［[":
            depth += 1
        elif ch in "）)」』】］]":
            depth = max(depth - 1, 0)
        if ch == "・" and depth == 0:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    return parts + [cur]

def same_name(a, b, min_len=3):
    na, nb = normalize_text(a), normalize_text(b)
    if not na or not nb:
        return False
    if na == nb:
        return True
    short, long_ = (na, nb) if len(na) <= len(nb) else (nb, na)
    return len(short) >= min_len and short in long_

def _parts(name):
    return {p for p in (normalize_text(x) for x in re.split(r"[（()）・]", name or "")) if len(p) >= 2}

def same_thing(a, b):
    pa, pb = _parts(a), _parts(b)
    return same_name(a, b) or bool(pa and pb and (pa <= pb or pb <= pa))

def _bare_medium(part):
    return any(r["key"] not in ("doc", "unknown") and part in {normalize_text(w) for w in [r["label"]] + _split_words(r.get("words")) if not w.startswith("~")}
               for r in map_vocab()["media"])

def same_info_box(a, b):
    na, pa, pb = normalize_text(a), _parts(a), _parts(b)
    if na and na == normalize_text(b):
        return True
    sub = pa if pa <= pb else pb if pb <= pa else None
    return bool(sub) and not all(_bare_medium(p) for p in sub)

def _is_destination(system, action):
    action = action or ""
    for part in re.split(r"[（()）]", system or ""):
        part = part.strip()
        i = action.find(part) if len(part) >= 2 else -1
        if i >= 0 and action[i + len(part):i + len(part) + 1] in ("に", "へ"):
            return True
    return False

def _purpose(text):
    text = (text or "").strip()
    return "" if text in ("", "不明") else text

def _task_outputs(t, steps):
    return [m for m in [x.get("output") or "" for x in steps] + [t.output or ""] if m.strip()]

def _step_sources(x, internal):
    """1つの手順の情報の出どころを (名前, 方法, 種類のヒント, 中身, 受け取り方) の順に返す。
    受け取り方は、取り出し元の名前に方法が書かれていないときに使う、その手順の「どう受け取るか」。"""
    system, inp, action, to = [(x.get(k) or "").strip() for k in ("system", "input", "action", "to")]
    recv = method_of(x.get("how_from") or "")
    recs = step_receives(x)
    for r in recs:
        r_role, r_m = field_role(r["from"])
        if r["from"] and r_role != "line":
            if not internal(r["from"]):
                yield r["from"], method_of(r["how"]) or r_m, None, r["what"], ""
        elif r["what"] and not internal(r["what"]):
            meth = r_m or method_of(r["how"])  # 媒体のヒントは、案件の流れ（build_steps_flow）と同じく「どう受け取るか」からも付ける
            yield r["what"], meth, _method_medium(meth), "", ""
    role, m = field_role(system)
    if role == "line":
        if not recs and inp and not to and not internal(inp):
            yield inp, m, _method_medium(m), "", ""
        return
    covered = _receive_covers(recs)
    names = [n for n in _names(system) if normalize_text(n) not in covered and field_role(n)[0] != "line" and not internal(n) and not _is_destination(n, action)]
    notes = {} if recs else source_infos(_names(system), inp, action)
    for n in names:
        yield n, field_role(n)[1], None, notes.get(n, ""), recv
    if not recs and not names and inp and not to and not internal(inp):
        yield inp, recv, _method_medium(recv), "", ""

def _raw_task_sources(t):
    items = []
    written = written_sources(t)

    def add(name, hint=None, method="", shared=True, exact=False, fixed=False, info=""):
        name = (name or "").strip()
        if not name:
            return
        for it in items:
            same = normalize_text(name) == normalize_text(it["name"])
            if not same and not exact and it["name"] not in C.SYSTEM_SOURCES:
                same = same_thing(name, it["name"]) if fixed or it["fixed"] else same_name(name, it["name"], 2)
            if same:
                it["method"] = it["method"] or method
                if info and info not in it["info"]:
                    it["info"] = "・".join(v for v in (it["info"], info) if v)
                return
        items.append({"name": name, "hint": hint, "method": method or "", "shared": shared, "fixed": fixed, "info": info or ""})

    steps = t.steps
    made = _task_outputs(t, steps)

    def internal(v):
        return any(same_thing(v, m) for m in made)

    for x in steps:
        for name, method, hint, info, via in _step_sources(x, internal):
            add(name, hint=hint, method=method or via, info=info)
    if not items:
        for v in _names(t.inputs_note, dots=True):
            add(v, method=method_of(v))
    named = bool(items)
    cats = t.inputs_list
    specific = (t.info_from or "").strip()
    rows = [INPUT_SOURCE_MAP[c] for c in cats if c in INPUT_SOURCE_MAP and c != "その他"]

    def category_of(v):
        medium = medium_of(v)
        hit = next((r for r in rows if r[0] == medium), None)
        return hit or (rows[0] if len(rows) == 1 and medium == "unknown" else None)

    def kinds():
        return {medium_of(it["name"], it["hint"]) for it in items}

    def channel_of(v):
        m = method_of(v)
        return m if m and vocab_row("methods", m)["kind"] == "channel" else ""

    for part in task_names(specific):
        for v in ([part] if normalize_text(part) in written else _names(part, dots=True)):
            row = category_of(v)
            hint = row[0] if row else None
            fixed = normalize_text(v) in written
            if fixed or not named or medium_of(v, hint) not in kinds():
                add(v, hint=hint, method=(row[1] if row and row[1] else "") or channel_of(v), fixed=fixed)
    derived = {_source_category(it["name"], it["method"]) for it in items}
    for c in cats:
        if c in derived:
            continue
        if c in C.SYSTEM_SOURCES:
            add(c, method="system", exact=True)
        elif c in INPUT_SOURCE_MAP and not specific:
            medium, method, label = INPUT_SOURCE_MAP[c]
            if c == "その他" and items:
                continue
            if medium not in kinds():
                add(f"{label}（名前未確認）", hint=medium, method=method, shared=False)
    return items

def task_sources(t):
    items = _raw_task_sources(t)
    steps = t.steps
    if not steps or all(s["shared"] for s in items):
        return items
    tied = {id(s): method for s, method in _tie_case_sources(build_steps_flow(steps, _own_wp(t), t.purpose or ""), steps, items) if not s["shared"]}
    return [s if s["shared"] else dict(s, method=tied[id(s)]) for s in items if s["shared"] or id(s) in tied]

def task_destinations(t):
    made = _task_outputs(t, t.steps)
    out = []
    for x in t.steps:
        for name in _names(x.get("system")):
            if not _is_destination(name, x.get("action")):
                continue
            role, m = field_role(name)
            if role == "line" or any(same_thing(name, v) for v in made) or any(same_name(name, v["name"], 2) for v in out):
                continue
            out.append({"name": name, "method": m})
    return out

def task_recipients(t):
    own, out, vocab = _own_wp(t), [], map_vocab()

    def add(name, how="", use="", step=False):
        name = (name or "").strip()
        if not name:
            return
        w = recipient_who(name, own, vocab)
        key = normalize_text(w["label"] or name)
        for r in out:
            if normalize_text(r["who"]["label"] or r["name"]) == key:
                r["how"], r["use"] = r["how"] or how, r["use"] or use
                if r["who"]["state"] == "unconfirmed" and w["state"] != "unconfirmed":
                    r["who"] = w
                return
        out.append({"name": name, "how": how or "", "use": use or "", "who": w, "step": step})

    for x in t.steps:
        to, system = (x.get("to") or "").strip(), (x.get("system") or "").strip()
        if not to:
            continue
        line = field_role(system)
        how = method_of(x.get("how") or "") or (line[1] if line[0] == "line" else "")
        for n in _names(to):
            add(n, how, (x.get("use") or "").strip(), step=True)
    for n in _names(t.output_users_note):
        add(n)
    return out

def split_who_hint(name, vocab=None):
    text = (name or "").strip()
    for row in (vocab or map_vocab())["actors"]:
        for word in dict.fromkeys(w for w in (row.get("label"), row.get("user")) if w):
            for tail in (f"（{word}）", f"({word})"):
                if text.endswith(tail) and len(text) > len(tail):
                    return text[: -len(tail)].strip(), row["key"]
    return text, ""

def recipient_who(name, own_wp="", vocab=None):
    vocab = vocab or map_vocab()
    base, actor = split_who_hint(name, vocab)
    w = who_of(base, own_wp, vocab)
    if actor and actor != w["actor"]:
        w = {"actor": actor, "label": w["label"] or base, "state": "unknown" if actor == "unknown" else "ok"}
    if _SHOW_NAMES.get() and base and mask_person_names(base, vocab) != base:
        w = _named_who(w, base)
    return w

def dept_in_text(text, own_wp="", actor="dept"):
    text = str(text or "")
    if not text.strip():
        return ""
    if actor == "dept":
        for _found, w in _workplaces_in(text):
            if w != own_wp:
                return w
    row = vocab_row("actors", actor)
    m = _row_search(row, text)
    if not m:
        return ""
    word = m.group(0)
    if word in {w[1:] for w in _split_words(row.get("words")) if w.startswith("~")}:
        word = re.search(r"[一-龥々ァ-ヶーA-Za-z0-9]*$", vnorm(text)[:m.start()]).group(0) + word
    return word[:20] if len(word) >= 2 else ""

def category_recipient(u, t):
    own = _own_wp(t)
    w = category_who(u, own)
    if w and w["actor"] in ("dept", "external"):
        found = dept_in_text(_purpose(t.purpose), own, w["actor"])
        if found:
            return dict(w, label=found)
    return w

def _system_recipient(name, w):
    return w["state"] == "unconfirmed" and medium_of(name) == "system"

def _user_category(w):
    return actor_user(w["actor"]) if w["actor"] else "職場内"

def task_users(t):
    named = task_recipients(t)
    out, covered = [], set()
    for r in named:
        system = _system_recipient(r["name"], r["who"])
        out.append(dict(r, system=system, category=False))
        if not system:
            covered.add(_user_category(r["who"]))
    if named:
        covered.add("分からない")
    for u in t.output_users_list:
        w = category_recipient(u, t) if u != "自分" and u not in covered else None
        if w:
            out.append({"name": u, "how": "", "use": "", "who": w, "step": False, "system": False, "category": True})
    return out

def users_from_names(names, own_wp=""):
    cats = []
    for n in names:
        w = who_of(n, own_wp)
        if _system_recipient(n, w):
            continue
        c = _user_category(w)
        if c and c not in cats:
            cats.append(c)
    return cats

def category_who(u, own_wp=""):
    if u == "職場内":
        return {"actor": "team", "label": f"{own_wp}の人" if own_wp else "職場内", "state": "ok"}
    if u == "上司":
        return {"actor": "boss", "label": f"{own_wp} 上司".strip(), "state": "ok"}
    if u == "他部署":
        return {"actor": "dept", "label": "他部署", "state": "ok"}
    if u == "顧客・社外":
        return {"actor": "external", "label": "顧客・社外", "state": "ok"}
    if u == "分からない":
        return {"actor": "unknown", "label": "", "state": "unknown"}
    return None

def same_info(a, b):
    na, nb = normalize_text(a), normalize_text(b)
    if not na or not nb:
        return False
    if na == nb:
        return True
    base = lambda v: normalize_text(re.sub(r"[（(][^（()）]*[）)]\s*$", "", str(v or "")))
    ba, bb = base(a), base(b)
    return ba == nb or bb == na or (len(ba) >= 3 and ba == bb)

def _wp_frame(name):
    w = Workplace.query.filter_by(name=name).first() if name else None
    return _frame(w.id, w.name) if w else None

def recipient_node(d, name, own_wp="", use="", frame=None, who=None, task_id=None):
    w = who or recipient_who(name, own_wp)
    if _system_recipient(name, w):
        return d.node(nid("s", name), name, "source", medium="system"), "info"
    if w["state"] == "unknown":
        return d.node(nid("p", f"{task_id}:unknown") if task_id is not None else "p_unknown", "使う人が分からない", "warn", who=dict(w, label="")), "work"
    content = use or "使いみち未確認"
    inside = None
    if frame and own_wp and w["actor"] in ("team", "boss") and vnorm(w["label"]).startswith(vnorm(own_wp)):
        inside = frame
    elif frame and w["actor"] == "dept":
        inside = next((_wp_frame(wp) for _found, wp in _workplaces_in(w["label"])), None)
    key = f"{w['label']}|{content}" if task_id is None else f"{task_id}:{name}"
    return d.node(nid("p", key), content, "work", subgraph=inside, who=w), "work"

def task_user_nodes(d, t, frame=None):
    own, purpose = _own_wp(t), _purpose(t.purpose)
    users = task_users(t)
    named = [u for u in users if not u["category"]]
    cats = [u for u in t.output_users_list if u != "自分"]
    out = []
    for u in users:
        use = (purpose if not named and len(cats) == 1 else "") if u["category"] else (u["use"] or (purpose if len(named) == 1 else ""))
        node, typ = recipient_node(d, u["name"], own, use, frame, who=u["who"], task_id=t.id)
        out.append({"id": node, "type": typ, "how": u["how"]})
    return out

def _add_task_info(d, t, tid, outs=None, frame=None):
    for s in task_sources(t):
        name, prev = canon_info(s["name"]), None
        if outs and s["shared"] and medium_of(name, s["hint"]) != "system":
            prev = next((oid for o, oid in outs if o is not t and same_info(name, canon_info(o.output))), None)
        if prev:
            d.info_edge(prev, tid, s["method"], inferred=True)
            continue
        sid = nid("s", name) if s["shared"] else nid("s", f"{t.id}:{name}")
        node = d.node(sid, name, "source", hint=s["hint"])
        d.info_edge(node, tid, s["method"], note=s.get("info", ""))
    for dst in task_destinations(t):
        name = canon_info(dst["name"])
        node = d.node(nid("s", name), name, "source")
        d.info_edge(tid, node, dst["method"], info_node=node)
    target = _task_output(d, t, tid) if (t.output or "").strip() else None
    for u in task_user_nodes(d, t, frame):
        if u["type"] == "info":
            d.edge(tid, u["id"], "info", method="system")
            continue
        if target is None:
            target = _output_box(d, f"o{t.id}", tid)
        d.info_edge(target, u["id"], u["how"])

def _task_handoff(a, b, d):
    if a.respondent_id and a.respondent_id == b.respondent_id:
        return "none"
    e = d.edges.get((f"o{a.id}", f"t{b.id}"))
    last = (a.steps[-1].get("action") if a.steps else "") or ""
    first = (b.steps[0].get("action") if b.steps else "") or ""
    return handoff_of(last, first, method=e["method"] if e else "")

def _name_link(d, a, b, written, handoff=""):
    d.edge(a, b, "work", handoff=handoff, inferred=f"{a}->{b}" not in written)

# ----- 業務マップ全体（登録済みの業務と、月次アンケートで挙がった未登録の業務） -----
def build_info_flow(tasks):
    d = Diagram("LR")
    dups = {name_key(grp["output"]) for grp in duplicate_output_groups()}
    outs = []
    for t in tasks:
        d.owner = t.id
        tid = _task_node(d, t)
        if (t.output or "").strip():
            outs.append((t, _task_output(d, t, tid, dups)))
    for t in tasks:
        d.owner = t.id
        _add_task_info(d, t, f"t{t.id}", outs, frame=_frame(t.workplace_id, _wp_name(t)))
    written = written_links()
    for t in tasks:
        d.owner = t.id
        tid = f"t{t.id}"
        for other in _match_tasks(t.next_task, tasks, exclude=t):
            _name_link(d, tid, f"t{other.id}", written, _task_handoff(t, other, d))
        for other in _match_tasks(t.prev_task, tasks, exclude=t):
            _name_link(d, f"t{other.id}", tid, written, _task_handoff(other, t, d))
        if (t.output or "").strip():
            for other in tasks:
                if other is not t and same_name(t.output, other.prev_task):
                    d.edge(f"o{t.id}", f"t{other.id}", "info", inferred=True)
    d.owner = None
    return d

PENDING_MONTHS = 6
MAX_PENDING = 40


def pending_task_names(workplace_id=None):
    vocab = map_vocab()
    since = shift_period(current_period(), 1 - PENDING_MONTHS)
    excluded = {emp_key(e.emp_id) for e in Employee.query.filter(Employee.active.is_(False)).all()}
    latest = {}
    for m in MonthlyResponse.query.filter(MonthlyResponse.period >= since).order_by(MonthlyResponse.period, MonthlyResponse.id).all():
        latest[emp_key(m.emp_id)] = m
    registered = defaultdict(set)
    for t in Task.query.all():
        registered[t.workplace_id] |= task_name_keys(t, vocab)
    found = OrderedDict()
    for key, m in latest.items():
        if key in excluded or (workplace_id and m.workplace_id != workplace_id):
            continue
        for raw in task_names(m.answer("task_names")) + task_names(m.answer("wants_tasks")):
            masked = mask_person_names(raw, vocab).strip()
            name = raw.strip() if _SHOW_NAMES.get() else masked
            k = name_key(masked)  # 照合は常に置き換え後の名前で（登録済みの業務名と同じ形）
            if len(k) < 2 or k in registered[m.workplace_id]:
                continue
            row = found.setdefault((m.workplace_id, k), {"name": name, "key": k, "workplace_id": m.workplace_id, "who": {}})
            row["who"][key] = (m.name or "", m.work_pattern or "", m.shift_team or "")
    return list(found.values())[:MAX_PENDING]

def add_pending_tasks(d, workplace_id=None, tasks=()):
    names = {w.id: w.name for w in Workplace.query.all()}
    pending, vocab = pending_task_names(workplace_id), map_vocab()
    links = {t.id: ({pending_key(v, vocab) for v in task_names(t.next_task)}, {pending_key(v, vocab) for v in task_names(t.prev_task)}) for t in tasks} if pending else {}
    written = written_links() if pending else set()
    for p in pending:
        n = len(p["who"])
        wp = names.get(p["workplace_id"], "Gr・役割未設定")
        node = d.node(nid("u", f"{p['workplace_id']}:{p['name']}"), p["name"] + (f"（{n}人）" if n >= 2 else ""), "pending",
                      subgraph=_frame(p["workplace_id"], wp), who={"actor": "team", "label": who_label(wp, p["who"].values(), with_name=_SHOW_NAMES.get()), "state": "ok"})
        key = p["key"]  # 置き換え後の名前の鍵（links と同じ形。氏名を出す図でも、氏名を含む名前どうしをつなげる）
        for t in tasks:
            if t.workplace_id != p["workplace_id"]:
                continue
            d.owner = t.id  # 未登録の業務へのつながりも、その業務の流れ（押したときに点滅させる範囲）に入れる
            if key in links[t.id][0]:
                _name_link(d, f"t{t.id}", node, written)
            if key in links[t.id][1]:
                _name_link(d, node, f"t{t.id}", written)
    d.owner = None
    return d

# ----- 図に添える表: 職場・部署の間の受け渡し、システム・情報源ごとの業務 -----
def person_source(name, own=""):
    if medium_of(name) != "unknown":
        return None
    w = who_of(name, own)
    return w if w["state"] == "ok" and w["actor"] in PERSON_ACTORS else None

def handoff_rows(tasks):
    agg = defaultdict(lambda: {"info": 0, "involve": 0})
    for t in tasks:
        wp, own = _wp_name(t), _own_wp(t)
        froms = [r["from"] for x in t.steps for r in step_receives(x) if r["from"]] + _names(t.info_from, dots=True)
        counted = set()
        for v in froms:
            w = person_source(v, own)
            key = normalize_text(w["label"] or v) if w else ""
            if not w or key in counted:
                continue
            counted.add(key)
            agg[(w["label"] or v, wp)]["info"] += 1
        if not counted and "人から聞く" in t.inputs_list:
            agg[("口頭での聞き取り", wp)]["info"] += 1
        for u in task_users(t):
            w = u["who"]
            if u["system"] or w["actor"] in ("team", "system") or w["state"] == "unconfirmed":
                continue
            agg[(wp, w["label"] or "利用者不明")]["info"] += 1
        for a_ in t.actors_list:
            label = recipient_who(a_, own)["label"] or a_
            if (label, wp) not in agg and (wp, label) not in agg:
                agg[(wp, label)]["involve"] += 1
    rows = [
        {"src": a_, "dst": b_, "info": c["info"], "involve": c["involve"]}
        for (a_, b_), c in agg.items()
    ]
    rows.sort(key=lambda r: (-r["info"], -r["involve"], r["src"], r["dst"]))
    return rows

def source_rows(tasks):
    by = OrderedDict()
    for t in tasks:
        for s in task_sources(t):
            if person_source(s["name"], _own_wp(t)):
                continue
            s = dict(s, name=canon_info(s["name"]))
            medium = medium_of(s["name"], s["hint"])
            row = by.setdefault(normalize_text(s["name"]), {"name": s["name"], "cls": "system" if medium == "system" else "source", "hint": s["hint"], "tasks": [], "minutes": 0.0})
            if t not in row["tasks"]:
                row["tasks"].append(t)
                row["minutes"] += t.monthly_minutes or 0
    rows = list(by.values())
    rows.sort(key=lambda r: (r["cls"] != "system", -len(r["tasks"]), r["name"]))
    return rows

# ----- 1業務の流れ（案件詳細・聞き取り中） -----
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"

def _circled(n):
    return _CIRCLED[n - 1] if 1 <= n <= len(_CIRCLED) else f"({n})"

def build_steps_flow(steps, own_wp="", purpose="", me_label=""):
    """1つの業務の流れ図。置き場所（共有フォルダ・SharePoint・システム）は1つの枠にまとめ、そこにあるファイル・データを枠の中に置く
    （同じ置き場所の名前を、線ごとに何度も書かない）。同じ名前のファイル・帳票は1つの箱"""
    d = Diagram("LR")
    d.place_frames = True
    me = {"actor": "team", "label": me_label, "state": "ok"}
    purpose = _purpose(purpose)
    total = sum(len(_names(x.get("to"))) for x in steps)
    seen, latest, prev = [], None, None

    def find(v):
        return next((nd for text, nd in reversed(seen) if same_name(v, text, 2)), None) if v else None

    def same_box(v, outputs=False):
        return next((nd for text, nd in seen if same_info_box(v, text) or (outputs and d.nodes[nd]["cls"] == "output" and same_thing(v, text))), None)

    def info(name, hint=None, key=None):
        node = d.node(key or nid("s", name), name, "source", hint=hint)
        if all(nd != node for _, nd in seen):
            seen.append((name, node))
        return node

    def unnamed(no, method):
        # 受け取るものの名前がないときの箱（「メールで受け取る内容」など）
        return info(f"{vocab_label('methods', method)}で受け取る内容", hint=_method_medium(method), key=nid("s", f"{no}:{method}"))

    def put(node, method, text=""):
        """方法が置き場所なら、情報の箱をその枠に入れて、線には何も書かない（戻り値は線に書く方法）。
        人の箱と、その置き場所に置かないもの（Excel を「システム（登録・参照）」に、など）は枠に入れず、いままでどおり線に方法を書く"""
        name = place_of_method(method, text)
        n = d.nodes.get(node) or {}
        own = (vocab_row("media", n.get("medium") or "unknown") or {}).get("method") or ""
        if name and n.get("group") in d.places:
            return ""  # もう置き場所の枠の中にある（どこにあるかは枠で分かる）
        if not name or n.get("type") != "info" or is_people_name(n["text"]) or (place_kind(own) and own != method):
            return method
        d.place(node, name, place_icon(method))
        return ""

    def take(node, sid, method, text="", note=""):
        """情報の箱 → 手順 の線。置き場所から取るものは枠に入れる"""
        d.info_edge(node, sid, put(node, method, text), note=note)

    def place_box(name, method):
        """置き場所そのものの箱（中に置くものの名前が分からないとき）。線には置き場所の名前を書かない。同じ置き場所の枠があれば、図では枠へ線を引く"""
        node = find(name) or info(name, hint=_method_medium(method))
        d.place_boxes[node] = nid("pl", name)
        d.places.setdefault(nid("pl", name), place_icon(method))
        return node

    def plain_edge(a, b):
        d.edge(a, b, "info", method_edited=True)  # 方法を書かない線（置き場所の箱との間）

    def spot_of(name, method, tool=False):
        """受け取り元の名前が置き場所そのものなら、その置き場所の名前。名前に置き場所の語がなくても、受け取り方がシステム・フォルダで、
        名前が人でもファイルでもなければ、そのシステム・フォルダの名前とみる（「PMK」を「システムで見る」）。tool: 「使うシステム・道具」の名前（人ではない）"""
        spot = place_box_name(name)
        if not spot and place_kind(method) and medium_of(name) == "unknown" and (tool or not is_people_name(name)):
            spot = name
        return spot

    def source(name, what, method, how, sid, tool=False):
        """受け取り元（人・部署・ファイル・システム・置き場所）から手順への線を描いて、受け取り元の箱を返す"""
        n_role, n_m = field_role(name)
        spot = spot_of(name, method, tool)
        if spot:
            m = n_m if place_kind(n_m) else method
            if what:
                # 置き場所から受け取る: 受け取るものを、置き場所の枠の中に置く
                node = find(what) or info(what, hint=_method_medium(m))
                d.place(node, spot, place_icon(m))
                d.info_edge(node, sid, "" if place_kind(method) else method)
            else:
                node = place_box(spot, m)
                plain_edge(node, sid)
            return node
        if place_kind(method) and what and not tool and is_people_name(name):
            # 人・部署が置き場所に置いたものを受け取る: 人 → 置き場所の中のもの → 手順
            giver = find(name) or info(name)
            node = find(what) or info(what, hint=_method_medium(method))
            if giver != node and put(node, method, how) == "":
                plain_edge(giver, node)
                plain_edge(node, sid)
                return giver
        node = find(name) or info(name)
        take(node, sid, method or (n_m if n_role == "both" else ""), how if method else name, note=what)
        return node

    for x in steps:
        sid = f"st{x['no']}"
        d.src = None
        action = (x.get("action") or "") if _SHOW_NAMES.get() else mask_person_names(x.get("action") or "")
        doer = (x.get("who") or "").strip()
        who = me
        if doer and doer not in _SELF_WHO:
            who = doer_who(doer, own_wp)
            if who["state"] == "unconfirmed" and who["label"]:
                who = dict(who, state="ok")  # 手順に書いてある「だれが」は、区分の語（上司・他部署…）に無い言い方でも、そのまま箱に出す
        d.node(sid, f"{_circled(x['no'])} {action}", "task", who=who)
        system, inp, to, how, out = [(x.get(k) or "").strip() for k in ("system", "input", "to", "how", "output")]
        recv = method_of(x.get("how_from") or "")
        role, m = field_role(system)
        recs = step_receives(x)
        src = None if recs else find(inp)
        how_from = (x.get("how_from") or "").strip()
        store = ""  # この手順でものを置く先の置き場所（「共有フォルダに入れる」など）
        if role == "line" and not to and not recs:
            node = src or (info(inp, hint=_method_medium(m)) if inp else unnamed(x["no"], m))
            d.src = (x["no"], "input" if inp else "system", 0)
            d.info_edge(node, sid, m)
        else:
            covered = _receive_covers(recs)
            all_names = _names(system)
            names = [n for n in (all_names if role != "line" else []) if normalize_text(n) not in covered]
            notes = {} if recs else source_infos(names, inp, action)
            sources = [n for n in names if field_role(n)[0] != "line" and not (_is_destination(n, action) or same_info_box(out, n))]
            sys_nodes, dests, taken = [], [], []
            for r_i, r in enumerate(recs):
                d.src = (x["no"], "receive", r_i)
                r_role, r_m = field_role(r["from"])
                how_m = method_of(r["how"])
                what = r["what"]
                if is_step_ref(r["from"]):
                    # 「手順1」「①」から受け取る = 前の手順でできたものを使う。箱があればそこから線を引き、なければ仕事の流れの線だけで表す（「手順1」という箱は作らない）
                    node = find(what)
                    if node is None:
                        continue
                    take(node, sid, how_m, r["how"])
                elif r_role == "line" or not r["from"]:
                    node = find(what) or (info(what, hint=_method_medium(r_m or how_m)) if what else unnamed(x["no"], r_m))
                    take(node, sid, r_m or how_m, r["how"])
                else:
                    prev_out = find(what)
                    if prev_out is not None and d.nodes[prev_out]["cls"] == "output":
                        node = prev_out
                        take(node, sid, how_m, r["how"])
                    else:
                        node = source(r["from"], what, how_m, r["how"], sid)
                sys_nodes.append(node)
                dests.append(False)
                taken.append(node)
            for name in names:
                d.src = (x["no"], "system", all_names.index(name))
                n_role, n_m = field_role(name)
                if n_role == "line":
                    continue
                dest = _is_destination(name, action) or same_info_box(out, name)
                spot = place_box_name(name) if dest else ""
                if dest and spot:
                    # 置き場所に入れる: できたもの（なければ、この手順で受け取ったもの1つ）を置き場所の枠に入れる。何を入れるか分からなければ、置き場所の箱へ線を引く
                    store = spot
                    if not out and len(taken) == 1 and not is_people_name(d.nodes[taken[0]]["text"]):
                        d.place(taken[0], spot, place_icon(n_m))
                        store = ""
                        continue
                    if out:
                        continue
                    store = ""
                    members = d.place_members(spot)
                    if any(n in members for n in taken):
                        continue  # 受け取ったものが、もうその置き場所にある
                    used = [n for (a, b) in d.edges for n in (a, b) if n in members]
                    node = used[-1] if used else place_box(spot, n_m)  # その置き場所にあるもの（最後に使ったもの）へ。なければ置き場所の箱へ
                    plain_edge(sid, node)
                elif dest:
                    node = same_box(name) or info(name)
                    d.info_edge(sid, node, n_m, info_node=node)
                else:
                    # 取り出し元: 置き場所（システム・フォルダ）なら、取り出すものを枠の中に置く
                    what = notes.get(name, "")
                    got = recv if not recs or place_kind(recv) else ""  # 受け取り元ごとの行があれば、渡し方（メール・手渡し）はその行のもの。置き場所なら、同じ手順で使うファイルもそこにあるとみる
                    if not what and inp and len(sources) == 1 and not src and spot_of(name, n_m or got, tool=True):
                        what = inp
                    node = source(name, what, n_m or got, name if n_m or not got else how_from, sid, tool=True)
                sys_nodes.append(node)
                dests.append(dest)
            d.src = (x["no"], "input", 0)
            if src and src not in sys_nodes:
                take(src, sid, recv, how_from)
            elif inp and not recs and not src and not to and all(dests) and not notes and not any(same_name(inp, n, 2) for n in names):
                node = info(inp, hint=_method_medium(recv))
                take(node, sid, recv, how_from)
        d.src = None
        if prev:
            d.edge(prev, sid, "work", handoff="none")
        oid = None
        if out:
            oid = same_box(out, outputs=True)
            if oid is None:
                oid = d.node(f"o{x['no']}", out, "output")
                seen.append((out, oid))
            d.nodes[oid]["cls"] = "output"
            d.src = (x["no"], "output", 0)
            d.edge(sid, oid, "info")
            d.src = None
            latest = oid
            if store:
                d.place(oid, store, place_icon(method_of(store)))
        if to:
            meth = method_of(how) or (m if role == "line" else "")
            deliver = None
            for to_i, name in enumerate(_names(to)):
                d.src = (x["no"], "to", to_i)
                target, typ = recipient_node(d, name, own_wp, (x.get("use") or "").strip() or (purpose if total == 1 else ""))
                if typ == "info":
                    d.edge(sid, target, "info", method=meth or "system")
                    continue
                if deliver is None:
                    deliver = oid or src
                    if deliver is None and inp and not recs:
                        deliver = info(inp, hint=_method_medium(recv))
                        d.src = (x["no"], "input", 0)
                        d.edge(deliver, sid, "info")
                        d.src = (x["no"], "to", to_i)
                    if deliver is None and latest is None:
                        d.src = None  # 「（渡すもの未確認）」の箱への線は、消す項目がない
                    deliver = deliver or latest or _output_box(d, f"o{x['no']}", sid)
                    d.src = (x["no"], "to", to_i)
                d.info_edge(deliver, target, put(deliver, meth, how))  # 置き場所に置いて渡すもの（「共有フォルダで提出」）は、置き場所の枠に入れる
                d.edge(sid, target, "work", handoff=handoff_of(action, how, side="push"))
        prev = sid
    d.src = None
    return d


CUT_FIELDS = ("receive", "system", "input", "output", "to")


def cut_steps(steps, cuts):
    """流れ図で線・箱を消したとき: その線のもとになった項目（受け取るもの・使うシステム・元になる情報・できるもの・渡す相手）を手順から外す。
    cuts は Diagram.cuts() の items（[手順の番号, 項目, 何番目]）を集めたもの"""
    drop = defaultdict(set)
    for c in cuts if isinstance(cuts, list) else []:
        if isinstance(c, (list, tuple)) and len(c) == 3 and c[1] in CUT_FIELDS and all(isinstance(v, int) and not isinstance(v, bool) for v in (c[0], c[2])):
            drop[(c[0], c[1])].add(c[2])
    for x in steps:
        for field in CUT_FIELDS:
            idx = drop.get((x.get("no"), field))
            if not idx:
                continue
            if field == "receive":
                recs = step_receives(x)
                derived = "、".join(r["what"] for r in recs if r["what"])
                left = [r for i, r in enumerate(recs) if i not in idx]
                x["receive"] = left
                if (x.get("input") or "") == derived:  # 受け取るものから作った「元になる情報」は、作り直す
                    x["input"] = "、".join(r["what"] for r in left if r["what"])
                hows = list(dict.fromkeys(r["how"] for r in left if r["how"]))
                x["how_from"] = hows[0] if len(hows) == 1 else ""
            elif field == "system":
                x["system"] = "、".join(n for i, n in enumerate(_names(x.get("system"))) if i not in idx)
            elif field == "input":
                x["input"], x["how_from"] = "", ""
            elif field == "output":
                x["output"] = ""
            else:
                left = [n for i, n in enumerate(_names(x.get("to"))) if i not in idx]
                x["to"] = "、".join(left)
                if not left:
                    x["how"], x["use"] = "", ""
        cut_here = {field for no, field in drop if no == x.get("no")}
        gone = ([] if not cut_here & {"receive", "input"} or step_receives(x) else ["receive"]) + (
            [] if not cut_here & {"system", "output", "to"} or x.get("system") or x.get("output") or x.get("to") else ["to_use"])
        if gone:  # 消して空になった要素は、本人が「ない」とした要素（聞き取りで聞き直さない）
            x["na"] = [k for k in STEP_GAP_KEYS if k in gone or k in (x.get("na") or [])]
    return steps

class FlowEditRefused(Exception):
    """流れ図の上の手直しを、手順に書けなかった（理由を画面に出す）"""


_STEP_NO_RX = re.compile(r"^(?:[①-⑳]|\(\d+\))\s*")
_STEP_ID_RX = re.compile(r"st(\d+)")
_NEW_STEP = {"action": "", "who": "", "system": "", "input": "", "output": "", "to": "", "how": "", "use": "", "how_from": ""}
FLOW_RECEIVE_LIMIT = 6


def _short(text, n=18):
    text = str(text or "").strip()
    return text[:n] + "…" if len(text) > n else text


def _giver_name(text):
    """受け取り元として書く名前か（人・部署、置き場所、システム）。そうでなければ「受け取るもの」の名前"""
    return bool(is_people_name(text) or place_box_name(text) or medium_of(text) == "system")


def steps_graph(d, at=None):
    """聞き取りの流れ図を、図の上で手直しする部品（業務マップの編集と同じ部品）に渡す形にする。
    置き場所の箱と枠の両方があるときは、箱を枠の中に入れる（同じ置き場所を2つ描かない）。
    at: 箱の id／線の (from, to) → その箱・線が出てくる手順の数（育つ様子を1つずつ出すため）"""
    at = at or {}
    g = d.to_graph()
    alias = d.frame_alias()
    for n in g["nodes"]:
        if n["id"] in alias:
            n["group"], n["group_title"] = alias[n["id"]], d.subgraphs.get(alias[n["id"]])
        m = _STEP_ID_RX.fullmatch(n["id"])
        n["step"] = int(m.group(1)) if m else 0
        n["at"] = at.get(n["id"], 0)
    for e in g["edges"]:
        e["at"] = at.get((e["from"], e["to"]), 0)
    used = {n["group"] for n in g["nodes"] if n.get("group")}
    g["frames"] = {key: {"title": d.subgraphs.get(key) or "", "icon": icon or ""} for key, icon in d.places.items() if key in used}
    return g


def flow_edit(steps, vsteps, ops, d, limit=20):
    """流れ図の上の手直し（線を引く・向きを逆にする・消す、箱を足す・消す・名前を直す、渡し方を直す）を、手順に書き戻す。
    steps: 手順（氏名を置き換える前）。vsteps: 画面に見せている手順（図 d のもと）。ops: 画面から来た手直し。
    戻り値は (手順, 会話に残す文, 手順に入った「手で足した箱」の id)。手順に書けない直し方は FlowEditRefused（理由つき）"""
    orig = {x["no"]: x for x in steps}
    shown = {x["no"]: x for x in vsteps}
    notes, cuts, adds, order, drops, manual, fresh, used = [], [], [], [], [], OrderedDict(), OrderedDict(), []

    def refuse(msg):
        raise FlowEditRefused(msg)

    def name(x):
        return (_circled(x["no"]) if x.get("no") else "") + f"「{_short(x.get('action'))}」"

    def say(text):
        if text not in notes:
            notes.append(text)

    def clear_na(x, key):
        x["na"] = [k for k in x.get("na") or [] if k != key]

    def step_at(i):
        m = _STEP_ID_RX.fullmatch(str(i or ""))
        return orig.get(int(m.group(1))) if m else None

    def box(i):
        """箱の種類と中身: ("step", 手順) / ("person", 名前) / ("info", 名前, 置き場所の名前)"""
        i = str(i or "")
        x = step_at(i)
        if x is not None:
            return ("step", x)
        if i in manual:
            n = manual[i]
            if i not in used:
                used.append(i)
            if n["type"] == "info":
                return ("info", n["text"], "")
            if is_people_name(n["text"]):
                return ("person", n["text"])
            if i not in fresh:
                fresh[i] = dict(_NEW_STEP, action=n["text"], receive=[], na=[], no=0)
            return ("step", fresh[i])
        n = d.nodes.get(i)
        if n is None:
            refuse("図が変わっていました。もう一度お試しください")
        if n["type"] == "work":
            return ("person", n.get("who") or n["text"])
        return ("info", n["text"], (n.get("group_title") or "") if n.get("group") in d.places else "")

    def add_receive(x, row, text):
        rows = step_receives(x)
        if any(normalize_text(r["from"]) == normalize_text(row["from"]) and normalize_text(r["what"]) == normalize_text(row["what"]) for r in rows):
            refuse("その受け取りは、もう手順にあります")
        if len(rows) >= FLOW_RECEIVE_LIMIT:
            refuse(f"受け取るものは、1つの手順に {FLOW_RECEIVE_LIMIT} つまでです")
        derived = "、".join(r["what"] for r in rows if r["what"])
        x["receive"] = rows + [row]
        if (x.get("input") or "") == derived:
            x["input"] = "、".join(r["what"] for r in x["receive"] if r["what"])
        x["how_from"] = ""
        clear_na(x, "receive")
        notes.append(text)

    def add_to(x, who, how, text):
        names = _names(x.get("to"))
        if any(normalize_text(n) == normalize_text(who) for n in names):
            refuse("その相手には、もう渡しています")
        x["to"] = "、".join(names + [who])
        if how and not (x.get("how") or "").strip():
            x["how"] = how
        clear_na(x, "to_use")
        notes.append(text)

    def set_output(x, what, text):
        cur = (x.get("output") or "").strip()
        if cur and not same_info_box(cur, what):
            refuse(f"この手順には、もう「できるもの」（{_short(cur)}）があります。1つの手順でできるものは1つなので、先にその線を消すか、手順を分けてください")
        x["output"] = what
        clear_na(x, "to_use")
        notes.append(text)

    def link(a, b, method):
        A, B = box(a), box(b)
        how = (vocab_label("methods", method) if method else "") or ""
        if A[0] == "step" and B[0] == "step":
            if A[1] is B[1]:
                refuse("同じ箱には結べません")
            order.append((A[1], B[1]))
            if not any(A[1] is f or B[1] is f for f in fresh.values()):
                notes.append(lambda: f"{name(B[1])}を、{name(A[1])}の次に動かしました")
        elif B[0] == "step":
            x = B[1]
            if A[0] == "person" or _giver_name(A[1]):
                adds.append(lambda: add_receive(x, {"from": A[1], "what": "", "how": how}, lambda: f"{name(x)}で、{A[1]}から受け取るようにしました"))
            else:
                adds.append(lambda: add_receive(x, {"from": A[2], "what": A[1], "how": how}, lambda: f"{name(x)}で、「{A[1]}」を受け取るようにしました"))
        elif A[0] == "step":
            x = A[1]
            if B[0] == "person" or medium_of(B[1]) == "system":
                adds.append(lambda: add_to(x, B[1], how, lambda: f"{name(x)}の渡す先に、{B[1]}を足しました"))
            else:
                adds.append(lambda: set_output(x, B[1], lambda: f"{name(x)}でできるものを、「{B[1]}」にしました"))
        elif A[0] == "info" and B[0] == "person":
            makers = [x for (s, t) in d.edges if t == a for x in [step_at(s)] if x is not None]
            if not makers:
                refuse("この情報を作る手順が分かりません。番号つきの手順の箱から、相手の箱へ線を引いてください")
            x = makers[-1]
            adds.append(lambda: add_to(x, B[1], how, lambda: f"{name(x)}の渡す先に、{B[1]}を足しました"))
        else:
            refuse("番号つきの手順の箱とつないでください（情報どうし・相手どうしの線は、手順に書けません）")

    def reverse(a, b):
        A, B = box(a), box(b)
        items = [tuple(i) for i in d.origins.get((a, b)) or []]
        if A[0] == "step" and B[0] == "step" and not items:
            order.append((B[1], A[1]))
            notes.append(lambda: f"{name(B[1])}と{name(A[1])}の順番を入れ替えました")
            return
        if not items:
            refuse("この線は、向きを変えられません")
        for no, field, idx in items:
            x = orig.get(no)
            if x is None:
                continue
            if field == "receive":
                rows = step_receives(x)
                if idx >= len(rows):
                    continue
                r = rows[idx]
                gives = bool(r["from"]) and (not r["what"] or is_people_name(r["from"]))
                if r["what"] and gives:  # 人から受け取っていた → 作って、その人へ渡す（会話に残す文は1つにまとめる）
                    adds.append(lambda x=x, r=r: (set_output(x, r["what"], ""), add_to(x, r["from"], r["how"], lambda: f"線の向きを逆にしました（{name(x)}で「{r['what']}」ができ、{r['from']}へ渡す）")))
                elif r["what"]:
                    adds.append(lambda x=x, r=r: set_output(x, r["what"], lambda: f"線の向きを逆にしました（{name(x)}で「{r['what']}」ができる）"))
                elif gives:
                    adds.append(lambda x=x, r=r: add_to(x, r["from"], r["how"], lambda: f"線の向きを逆にしました（{name(x)}から{r['from']}へ渡す）"))
            elif field in ("input", "output"):
                what = (x.get(field) or "").strip()
                if not what:
                    continue
                if field == "input":
                    adds.append(lambda x=x, what=what: set_output(x, what, lambda: f"線の向きを逆にしました（{name(x)}で「{what}」ができる）"))
                else:
                    adds.append(lambda x=x, what=what: add_receive(x, {"from": "", "what": what, "how": ""}, lambda: f"線の向きを逆にしました（{name(x)}で「{what}」を受け取る）"))
            else:
                names = _names(x.get(field))
                if idx >= len(names):
                    continue
                who = names[idx]
                if field == "to" or step_at(a) is not None:  # 渡す相手・入れる先だった → そこから受け取る
                    adds.append(lambda x=x, who=who, how=(x.get("how") or "") if field == "to" else "": add_receive(
                        x, {"from": who, "what": "", "how": how}, lambda: f"線の向きを逆にしました（{name(x)}で、{who}から受け取る）"))
                else:  # 使うシステム・道具から取っていた → そこへ入れる
                    adds.append(lambda x=x, who=who: add_to(x, who, "", lambda: f"線の向きを逆にしました（{name(x)}から{who}へ入れる）"))
            cuts.append([no, field, idx])

    def cut_edge(a, b):
        items = d.origins.get((a, b)) or []
        if not items:
            if a in manual or b in manual:
                return
            if step_at(a) is not None and step_at(b) is not None:
                refuse("手順をつなぐ太い線は、手順の順番です。消せないので、順番を変えるときは線を押して「向きを反転」するか、手順の箱から別の手順の箱へ線を引いてください")
            refuse("この線は消せません")
        cuts.extend(list(i) for i in items)
        say("線を消しました")

    def cut_node(i):
        x = step_at(i)
        if x is not None:
            drops.append(x)
            say(f"手順{name(x)}を消しました")
            return
        n = d.nodes.get(i)
        if n is None:
            return
        people = n["type"] == "work"
        touching = [list(it) for (a, b), its in d.origins.items() if i in (a, b) for it in its]
        items = [it for it in touching if (it[1] == "to") == people] or touching  # 相手の箱は渡す相手だけ、情報の箱は渡す相手のほかを消す
        if not items:
            refuse("この箱は消せません")
        cuts.extend(items)
        say("渡す相手を消しました" if people else "箱を消しました")

    def rename(i, text):
        text = _STEP_NO_RX.sub("", str(text or "").strip()).strip()[:200]
        if not text:
            refuse("名前を入れてください")
        x = step_at(i)
        if x is not None:
            x["action"] = text
            notes.append(lambda: f"手順{name(x)}の名前を直しました")
            return
        n = d.nodes.get(i)
        if n is None:
            refuse("図が変わっていました。もう一度お試しください")
        old = n["text"]
        same = lambda v: bool(v) and normalize_text(v) == normalize_text(old)
        done = False
        for (a, b), its in list(d.origins.items()):
            if i not in (a, b):
                continue
            for no, field, idx in its:
                x, v = orig.get(no), shown.get(no)
                if x is None or v is None:
                    continue
                if n["type"] == "work":
                    if field == "to":
                        x["use"], done = text[:120], True
                elif field == "receive":
                    rows, vrows = step_receives(x), step_receives(v)
                    if idx >= len(rows) or idx >= len(vrows):
                        continue
                    part = "what" if same(vrows[idx]["what"]) else "from" if same(vrows[idx]["from"]) else "" if vrows[idx]["what"] else "what"
                    if not part:
                        continue
                    derived = "、".join(r["what"] for r in rows if r["what"])
                    rows[idx][part] = text
                    x["receive"] = rows
                    if (x.get("input") or "") == derived:
                        x["input"] = "、".join(r["what"] for r in rows if r["what"])
                    done = True
                elif field in ("input", "output"):
                    if same(v.get(field)) or (field == "input" and i.startswith("s_")):
                        x[field], done = text, True
                else:
                    names, vnames = _names(x.get(field)), _names(v.get(field))
                    if idx < len(names) and idx < len(vnames) and same(vnames[idx]):
                        names[idx] = text
                        x[field], done = "、".join(names), True
        if not done:
            refuse("この箱の名前は、ここでは直せません")
        say(f"「{_short(old)}」を「{_short(text)}」に直しました")

    def set_method(a, b, method):
        how = (vocab_label("methods", method) if method and method != "-" else "") or ""
        hit = False
        for no, field, idx in d.origins.get((a, b)) or []:
            x = orig.get(no)
            if x is None:
                continue
            if field == "receive":
                rows = step_receives(x)
                if idx < len(rows):
                    rows[idx]["how"] = how
                    x["receive"], x["how_from"], hit = rows, "", True
            elif field == "input":
                x["how_from"], hit = how, True
            elif field == "to":
                x["how"], hit = how, True
        if not hit:
            refuse("この線には、渡し方を書けません")
        say(f"渡し方を「{how}」にしました" if how else "渡し方を消しました")

    ops = [op for op in (ops if isinstance(ops, list) else [])[:60] if isinstance(op, dict)]
    text_of = lambda op, key: str(op.get(key) or "")[:200]
    for op in ops:
        if op.get("kind") == "node":
            text = _STEP_NO_RX.sub("", text_of(op, "text").strip()).strip()
            if not text:
                refuse("箱の名前を入れてください")
            manual[text_of(op, "id")] = {"type": "info" if op.get("type") == "info" else "work", "text": text}
    for op in ops:
        kind = op.get("kind")
        if kind == "rename":
            rename(text_of(op, "id"), op.get("text"))
        elif kind == "method":
            set_method(text_of(op, "a"), text_of(op, "b"), text_of(op, "method"))
    for op in ops:
        kind = op.get("kind")
        if kind == "reverse":
            reverse(text_of(op, "a"), text_of(op, "b"))
        elif kind == "cut":
            cut_edge(text_of(op, "a"), text_of(op, "b"))
        elif kind == "drop":
            cut_node(text_of(op, "id"))
        elif kind == "link":
            link(text_of(op, "a"), text_of(op, "b"), text_of(op, "method"))
    for i, n in manual.items():  # 線でつないでいない新しい作業の箱は、いちばん後ろの手順にする（人・部署の名前の箱は、線でつなぐまで手順に入れない）
        if n["type"] == "work" and not is_people_name(n["text"]):
            box(i)
    cut_steps(steps, cuts)
    for add in adds:
        add()
    at = lambda seq, x: next((k for k, y in enumerate(seq) if y is x), -1)
    seq = [x for x in steps if at(drops, x) < 0]
    for xa, xb in order:  # xb を xa のすぐ後ろへ（新しい手順 xa から引いた線なら、xa を xb のすぐ前へ）
        ia, ib = at(seq, xa), at(seq, xb)
        if ia < 0 and ib < 0:
            seq += [xa, xb]
        elif ia < 0:
            seq.insert(ib, xa)
        else:
            if ib >= 0:
                seq.pop(ib)
            seq.insert(at(seq, xa) + 1, xb)
    for x in fresh.values():
        if at(seq, x) < 0:
            seq.append(x)
    if len(seq) > limit:
        refuse(f"手順は {limit} 個までです")
    for k, x in enumerate(seq, 1):
        x["no"] = k
    for x in fresh.values():
        notes.append(f"手順{name(x)}を足しました")
    out = []
    for n in notes:
        n = n() if callable(n) else n
        if n and n not in out:
            out.append(n)
    return seq, out, used


def _task_ref(name, t, hit=None):
    wp = _own_wp(hit)
    if wp:
        return {"actor": "team" if wp == _own_wp(t) else "dept", "label": wp, "state": "ok"}
    return who_of(name, _own_wp(t))

def _category_step(d, medium, steps):
    for x in steps:
        sid, system, to = f"st{x['no']}", (x.get("system") or "").strip(), (x.get("to") or "").strip()
        role, m = field_role(system)
        recv = method_of(x.get("how_from") or "") or (m if role == "line" and not to else "")
        row = vocab_row("methods", recv) if recv else None
        if row and row["medium"] == medium:
            covered = any(b == sid and e["type"] == "info" and (e["method"] == recv or d.nodes[a]["medium"] == medium) for (a, b), e in d.edges.items())
            return (None, "") if covered else (sid, recv)
    return None, ""

def _tie_case_sources(d, steps, sources):
    texts = [v for x in steps for v in [x.get("system"), x.get("input"), x.get("output")] + [r[k] for r in step_receives(x) for k in ("from", "what")] if v]
    tied = []
    for s_ in sources:
        if any(same_thing(s_["name"], v) for v in texts):
            continue
        into, method = ("st1", s_["method"]) if s_["shared"] else _category_step(d, s_["hint"], steps)
        if not into:
            continue
        node = d.node(nid("s", s_["name"]), s_["name"], "source", hint=s_["hint"])
        d.info_edge(node, into, method)
        tied.append((s_, method))
    return tied

def _extra_case_links(d, t, steps):
    own, purpose = _own_wp(t), _purpose(t.purpose)
    last = f"st{steps[-1]['no']}"
    _tie_case_sources(d, steps, _raw_task_sources(t))
    users = task_users(t)
    step_to = any(u["step"] for u in users)
    extra = [u for u in users if not u["step"]]
    deliver = next((i for i, n in reversed(d.nodes.items()) if n["cls"] == "output"), None)
    for r in extra:
        node, typ = recipient_node(d, r["name"], own, r["use"] or (purpose if len(extra) == 1 and not step_to else ""), who=r["who"])
        if typ == "info":
            d.edge(last, node, "info", method="system")
            continue
        if deliver is None:
            deliver = _output_box(d, f"o{t.id}", last, t.output or "")
        how = method_of(r["how"])
        d.info_edge(deliver, node, how)
        d.edge(last, node, "work", handoff=handoff_of(steps[-1].get("action") or "", r["how"], side="push"))

def build_task_flow(t, names=True):
    own = _own_wp(t)
    steps = t.steps
    cls = task_cls(t)
    if steps:
        d = build_steps_flow(steps, own, t.purpose or "", me_label=task_doer(t, with_name=names))
        _extra_case_links(d, t, steps)
        first, last = "st1", f"st{steps[-1]['no']}"
        if cls != "task":
            for x in steps:
                d.nodes[f"st{x['no']}"]["cls"] = cls
    else:
        d = Diagram("LR")
        first = last = f"t{t.id}"
        d.node(first, t.name, cls, width=16, who={"actor": "team", "label": task_doer(t, with_name=names), "state": "ok"})
        _add_task_info(d, t, first)
    others = Task.query.filter(Task.id != t.id).all() if t.id else []
    boxes = []

    def neighbor(name, side, hit=None):
        hit = hit if hit is not None else next(iter(_match_tasks(name, others, exclude=t, limit=1)), None)
        w = _task_ref(name, t, hit)
        node = next((nd for text, tid, nd in boxes if (hit is not None and tid == hit.id) or same_thing(name, text)), None)
        if node is None and side == "next":
            named = current_wp_text(name)
            node = next((i for i, n in d.nodes.items() if n["cls"] == "work" and n["text"] not in PLACEHOLDER_TEXTS and same_thing(name, n["text"])), None)
            if node is None and w["state"] == "ok" and w["actor"] != "team":
                node = next((i for i, n in d.nodes.items() if n["cls"] == "work" and n["who_state"] == "ok" and n["who"] and (n["who"] == w["label"] or named.startswith(n["who"]))), None)
            if node is not None:
                who = d.nodes[node]["who"]
                d.nodes[node]["text"] = (named.replace(who, "", 1).strip(" 　の") if who else "") or name
        if node is None:
            node = d.node(f"{side}{len(boxes)}", name, "work", who=w)
        boxes.append((name, hit.id if hit is not None else None, node))
        return node, hit

    for name in task_names(t.prev_task):
        node, hit = neighbor(name, "prev")
        d.edge(node, first, "work", handoff=_task_handoff(hit, t, d) if hit is not None else handoff_of(name, steps[0].get("action") if steps else ""))
    for name in task_names(t.next_task):
        node, hit = neighbor(name, "next")
        d.edge(last, node, "work", handoff=_task_handoff(t, hit, d) if hit is not None else handoff_of(steps[-1].get("action") if steps else "", name))
    every, written = others + [t], written_links()
    for o in others:
        if mentions_task(o.prev_task, t.name) and t in _match_tasks(o.prev_task, every, exclude=o):
            node, _ = neighbor(o.name, "next", o)
            d.edge(last, node, "work", handoff=_task_handoff(t, o, d), inferred=f"t{t.id}->t{o.id}" not in written)
        if mentions_task(o.next_task, t.name) and t in _match_tasks(o.next_task, every, exclude=o):
            node, _ = neighbor(o.name, "prev", o)
            d.edge(node, first, "work", handoff=_task_handoff(o, t, d), inferred=f"t{o.id}->t{t.id}" not in written)
    return d.derive_roles()

# ----- 凡例・閲覧と編集画面に渡すもの -----
MAP_LINE_TIP = "仕事の流れ（濃い太い線）は、前の業務・次の業務でつながった作業の間に引きます（つながりのない図には出ません）。前の業務・次の業務に書いた名前がほかの業務の名前と一致してつないだものは点線（名前から推定）で、編集画面で確かめて書き戻すと実線になります。情報の流れ（青い細い線）は情報の受け渡しです。"
METHOD_GUESS_TIP = "灰色の方法は、方法の分からない線に、情報の媒体から推定して出しています（媒体ごとの既定の方法は 管理 →「業務マップの区分」で変えられます）。編集画面で線を押すと直せます。"


def map_legend_html(d):
    vocab = map_vocab()
    nodes = list(d.nodes.values())
    edges = [d.shown(a, b, e) for (a, b), e in d.edges.items()]
    parts = ['<div class="map-legend">', '<div class="legend-row lg-grammar"><span class="legend-title">箱と線' + str(tip(MAP_LINE_TIP)) + '</span>',
             '<span class="lg-item">' + shape_glyph("rect") + '作業</span>', '<span class="lg-item">' + shape_glyph("doc") + '情報</span>']
    for kind, label in (("work", "仕事の流れ"), ("info", "情報の流れ")):
        if any(e["type"] == kind and not e.get("inferred") for e in edges):
            parts.append(f'<span class="lg-item"><i class="lg-line lg-line-{kind}"></i>{label}</span>')
        if any(e["type"] == kind and e.get("inferred") for e in edges):
            parts.append(f'<span class="lg-item"><i class="lg-line lg-line-{kind}-guess"></i>{label}（名前から推定）</span>')
    if any(n.get("group") in d.places for n in nodes):
        parts.append('<span class="lg-item"><i class="lg-frame"></i>置き場所' + str(tip(PLACE_FRAME_TIP)) + "</span>")
    if any(n.get("same") for n in nodes):
        parts.append('<span class="lg-item"><i class="bi bi-exclamation-circle-fill same-mark"></i>同じものかもしれない' + str(tip(SAME_TIP)) + "</span>")
    parts.append("</div>")
    roles = [c for c in CLS_LABELS if any((n.get("color") or n["cls"]) == c for n in nodes)]
    if roles:
        parts.append('<div class="legend-row"><span class="legend-title">色</span>' + "".join(f'<span class="legend-chip lg-{c}">{CLS_LABELS[c]}</span>' for c in roles) + "</div>")
    media = [r for r in vocab["media"] if any(n["type"] == "info" and n["medium"] == r["key"] and not person_source_actor(n) for n in nodes)]
    if media:
        parts.append('<div class="kind-legend"><span class="legend-title">媒体</span>' + "".join(
            f'<span class="kind-chip">{shape_glyph(r["shape"])}<i class="bi {r["icon"]} fi m-{r["key"]}"></i>{esc(r["label"])}</span>' for r in media) + "</div>")
    used = {e["method"] for e in edges if e["type"] == "info" and e.get("show_method") and e.get("method") and not (e.get("label") or "").strip()}
    methods = [r for r in vocab["methods"] if r["key"] in used and r.get("icon")]
    guessed = any(e.get("method_guess") and e.get("show_method") for e in edges)
    if methods:
        parts.append('<div class="kind-legend"><span class="legend-title">方法' + (str(tip(METHOD_GUESS_TIP)) if guessed else "") + '</span>' + "".join(
            f'<span class="kind-chip"><i class="bi {r["icon"]} fi fl"></i>{esc(r["label"])}</span>' for r in methods) + "</div>")
    actors = [r for r in vocab["actors"] if any((n["type"] == "work" and n["cls"] in ("work", "warn") and n["actor"] == r["key"] and n["who_state"] != "unconfirmed") or person_source_actor(n) == r["key"] for n in nodes)]
    unconfirmed = any(n["type"] == "work" and n["cls"] == "work" and n["who_state"] == "unconfirmed" for n in nodes)
    if actors or unconfirmed:
        chips = "".join(f'<span class="kind-chip"><i class="bi {r["icon"]} fi a-{r["key"]}"></i>{esc(r["label"])}</span>' for r in actors)
        if unconfirmed:
            chips += '<span class="kind-chip"><i class="bi bi-question-circle fi who-unconfirmed"></i>だれ未確認</span>'
        parts.append('<div class="kind-legend"><span class="legend-title">だれ</span>' + chips + "</div>")
    parts.append("</div>")
    return "".join(parts)

def flow_view(d):
    if d is None or d.empty:
        return "", ""
    return d.render(), map_legend_html(d)

def editor_config():
    return {
        "vocab": vocab_public(), "cls_labels": CLS_LABELS, "cls_type": CLS_TYPE, "glyphs": _SHAPE_GLYPHS, "status_marks": STATUS_MARKS,
        "who_classes": list(WHO_CLASSES), "tips": {"lines": MAP_LINE_TIP, "guess": METHOD_GUESS_TIP, "same": SAME_TIP},
        "classify_url": url_for("bizmap.api_classify"),
    }

def kind_icon_html(text, hint=None):
    medium = medium_of(text, hint)
    row = vocab_row("media", medium)
    return f'<i class="bi {row["icon"]} fi m-{medium}"></i>' if row else ""

def round_half_up(value, digits=0):
    """四捨五入した数（Python の round はちょうど半分を偶数側に丸めるので、画面と出力の数字はこちらで丸める。JS の Math.round と同じ向き）"""
    if value is None:
        return None
    try:
        d = Decimal(str(value)).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP)
    except (ArithmeticError, ValueError):
        return value
    return int(d) if digits <= 0 else float(d)

def fmt_num(value, digits=0):
    """画面に出す数字の文字（四捨五入。値がなければ「－」）"""
    v = round_half_up(value, digits)
    return "－" if v is None else f"{v:.{max(digits, 0)}f}"

def tip(text):
    body = re.sub(r"[ \t]*\n[ \t]*", "\n", str(text or "").strip())
    return Markup('<span class="tip" tabindex="0" role="button" aria-label="説明" data-tip="{}"><i class="bi bi-info-circle" aria-hidden="true"></i></span>').format(body)

# ===== AI連携（社内の中継サービス経由の ChatGPT API を、AIワークハブと同じ呼び方で使う。なければルールベース） =====
AI_SETTING_LABELS = (("openai_api_url", "URL"), ("openai_api_key", "API キー"), ("openai_model", "モデル名"))
AI_OFF_MSG = "AI連携が無効です。管理画面の「AI連携」で URL・API キー・モデル名を設定してください。"


def _ai_setting(key):
    return (Setting.get(key) or "").strip()

def _api_url():
    return _ai_setting("openai_api_url")

def _api_key():
    return _ai_setting("openai_api_key")

def _model():
    return _ai_setting("openai_model")

def ai_enabled():
    return all(_ai_setting(key) for key, _label in AI_SETTING_LABELS)

def _ai_stamp(at=None):
    return (at or datetime.now()).strftime("%Y/%m/%d %H:%M")

_LAST_ERROR = {"text": ""}


def ai_status_text():
    missing = [label for key, label in AI_SETTING_LABELS if not _ai_setting(key)]
    if missing:
        return "ChatGPT API の " + "・".join(missing) + " が未設定（ルールベースで動作中）"
    text = f"ChatGPT API 連携 有効（モデル: {_model()}）"
    if _LAST_ERROR["text"]:
        text += f"／直近のエラー: {_LAST_ERROR['text']}"
    return text

# ----- 共通: ChatGPT API の呼び出し（AIワークハブ＝aiagent_rag_bundle の brain.py と同じ作り） -----
# 同じ本番環境で GPT-5 系・GPT-6 系とも動いている AIワークハブに合わせている。
#   ・公式の openai ライブラリで呼ぶ（証明書・プロキシ・タイムアウト・再試行はライブラリの既定のまま）
#   ・まず chat/completions を呼ぶ。モデルに断られたら理由を読んで直し、モデルごとに覚える（400 は推論の前に弾かれるので費用はかからない）
#   ・chat/completions で道具を使えないモデル（GPT-6 系）は Responses API に切り替える
# AIワークハブと違うのは temperature / top_p を送らないことだけ（どちらも GPT-5 以降は受け付けない）
AI_TOOL_ROUNDS = 10
AI_TOOL_ROWS = 40
AI_MAX_FIX = 6  # 1回の呼び出しで引数を直しにいく上限
AI_RATE_LIMIT_RETRIES = 3
AI_RATE_LIMIT_MAX_WAIT = 20.0
AI_RATE_LIMIT_MAX_WAITERS = 8  # レート制限で同時に待つ上限（全員が待つとサーバーのスレッドが埋まる）
AI_EFFORT_ORDER = ("none", "minimal", "low", "medium", "high", "xhigh")  # reasoning_effort の、考える量が少ない順
AI_URL_HINT = "URL の形が正しくありません（https:// から書いてください）"
_SUPPORTED_VALUES = re.compile(r"supported values are:?\s*(.+)", re.IGNORECASE)
_RETRY_IN = re.compile(r"try again in\s+([\d.]+)\s*(ms|s|m)\b", re.IGNORECASE)
_LLM = {"key": None, "client": None}
_QUIRKS = {}  # モデル名 -> 覚えた呼び方 {"set": {引数: 値}, "drop": {引数, ...}, "api": "responses"}
_NO_TOOLS = set()  # 道具（tools）つきの呼び出しを断られた (接続先, モデル名)。以後は道具なしで送る
_waiting = [0]
_waiting_lock = threading.Lock()


class AIRateLimited(Exception):
    """待って投げ直しても解消しなかったレート制限"""


class AIResponseError(Exception):
    """API が応答の中で返してきたエラー"""


def _api_base():
    """管理画面の URL から、openai ライブラリに渡す base_url を作る（/chat/completions や /responses はライブラリが付ける）"""
    url = _api_url().rstrip("/")
    for suffix in ("/chat/completions", "/responses"):
        if url.endswith(suffix):
            return url[: -len(suffix)]
    return url


def _llm_client():
    key = (_api_base(), _api_key())
    if _LLM["key"] != key:
        from openai import OpenAI

        _LLM.update(key=key, client=OpenAI(base_url=key[0], api_key=key[1] or "not-set"))
    return _LLM["client"]


def reset_llm_client():
    """接続先やキーを変えたら、クライアントと、覚えた呼び方を捨てる（接続先が変わると受け付ける引数も変わる）"""
    _LLM.update(key=None, client=None)
    _QUIRKS.clear()
    _NO_TOOLS.clear()


def _apply_quirks(kwargs):
    q = _QUIRKS.get(str(kwargs.get("model") or ""))
    if not q:
        return kwargs
    out = {k: v for k, v in kwargs.items() if k not in q.get("drop", set())}
    out.update(q.get("set", {}))
    return out


def _learn(model, set_=None, drop=None, api=None):
    q = _QUIRKS.setdefault(model, {"set": {}, "drop": set()})
    if set_:
        q["set"].update(set_)
    if drop:
        q["drop"].add(drop)
        q["set"].pop(drop, None)
    if api:
        q["api"] = api
    log.info("ChatGPT API: %s の呼び方を調整しました: set=%s drop=%s api=%s", model, q["set"], sorted(q["drop"]), q.get("api", "chat"))


def _pick_effort(message_low, current):
    """エラー文の「Supported values are: 'low', …」から、いちばん軽い値を選ぶ。一覧がなければ 'none'"""
    m = _SUPPORTED_VALUES.search(message_low)
    if m:
        offered = set(re.findall(r"'([a-z]+)'", m.group(1)))
        for v in C.AI_EFFORT_ORDER:
            if v in offered and v != current:
                return v
    return "none"


def _fix_for(message_low, attempt):
    """エラー文（小文字）から、次に試す直し方を決める。戻り値は (set_, drop) か None"""
    if "reasoning_effort" in message_low and ("function tools" in message_low or "does not support" in message_low):
        return {"reasoning_effort": _pick_effort(message_low, attempt.get("reasoning_effort"))}, None
    if "reasoning_effort" in message_low and "unrecognized" in message_low:
        return None, "reasoning_effort"
    return None


def _is_rate_limit(e):
    if getattr(e, "status_code", None) == 429:
        return True
    s = str(e).lower()
    return "rate limit" in s or "rate_limit_exceeded" in s or "too many requests" in s


def _rate_limit_wait(e, attempt):
    """次に待つ秒数（サーバーの指示 → エラー文の「try again in」→ 2秒・4秒・8秒）"""
    try:
        raw = e.response.headers.get("retry-after")
        if raw:
            return min(float(raw), C.AI_RATE_LIMIT_MAX_WAIT)
    except Exception:
        pass
    m = _RETRY_IN.search(str(e))
    if m:
        value, unit = float(m.group(1)), m.group(2).lower()
        sec = value / 1000 if unit == "ms" else (value * 60 if unit == "m" else value)
        return min(sec + 0.5, C.AI_RATE_LIMIT_MAX_WAIT)
    return min(2.0 ** attempt, C.AI_RATE_LIMIT_MAX_WAIT)


def _api_for(model):
    return str((_QUIRKS.get(model) or {}).get("api") or "chat")


def _wants_responses(message_low, attempt):
    """このエラーは「Responses API に切り替えないと道具が使えない」か"""
    if "reasoning_effort" not in message_low:
        return False
    if "'none'" in message_low and "does not support" in message_low:
        return True
    return "function tools" in message_low and "/v1/responses" in message_low and attempt.get("reasoning_effort") not in (None, "none")


def _responses_request(attempt):
    """chat/completions の引数を Responses API の引数に変換する"""
    req = {"model": attempt.get("model"), "store": False}
    instructions, items = [], []
    for m in attempt.get("messages") or []:
        role, content = m.get("role"), m.get("content")
        if role == "system":
            if content:
                instructions.append(str(content))
        elif role == "user":
            if isinstance(content, list):
                parts = []
                for p in content:
                    if p.get("type") == "text":
                        parts.append({"type": "input_text", "text": str(p.get("text") or "")})
                    elif p.get("type") == "image_url":
                        u = p.get("image_url") or {}
                        part = {"type": "input_image", "image_url": str(u.get("url") or "")}
                        if u.get("detail"):
                            part["detail"] = u["detail"]
                        parts.append(part)
                items.append({"role": "user", "content": parts or ""})
            else:
                items.append({"role": "user", "content": str(content or "")})
        elif role == "assistant":
            if content:
                items.append({"role": "assistant", "content": str(content)})
            for tc in m.get("tool_calls") or []:
                fn = tc.get("function") or {}
                items.append({"type": "function_call", "call_id": str(tc.get("id") or ""), "name": str(fn.get("name") or ""), "arguments": str(fn.get("arguments") or "{}")})
        elif role == "tool":
            items.append({"type": "function_call_output", "call_id": str(m.get("tool_call_id") or ""), "output": str(content or "")})
    if instructions:
        req["instructions"] = "\n\n".join(instructions)
    req["input"] = items
    if attempt.get("tools"):
        req["tools"] = [{"type": "function", "name": t["function"]["name"], "description": t["function"].get("description") or "",
                         "parameters": t["function"].get("parameters") or {"type": "object", "properties": {}}}
                        for t in attempt["tools"] if t.get("type") == "function"]
        if attempt.get("tool_choice"):
            req["tool_choice"] = attempt["tool_choice"]
    effort = attempt.get("reasoning_effort")
    if effort and effort != "none":
        req["reasoning"] = {"effort": effort}
    return req


def _finish_of(resp, n_tools):
    reason = getattr(getattr(resp, "incomplete_details", None), "reason", None)
    if reason == "max_output_tokens":
        return "length"
    return "tool_calls" if n_tools else "stop"


def _completion_from_response(resp):
    """Responses API の応答を chat/completions の応答の形にする"""
    content, refusal, calls = "", None, []
    for item in getattr(resp, "output", None) or []:
        typ = getattr(item, "type", "")
        if typ == "message":
            for p in getattr(item, "content", None) or []:
                part = getattr(p, "type", "")
                if part == "output_text":
                    content += getattr(p, "text", "") or ""
                elif part == "refusal":
                    refusal = getattr(p, "refusal", "") or "（理由なし）"
        elif typ == "function_call":
            calls.append(_NS(id=getattr(item, "call_id", None) or getattr(item, "id", "") or "", type="function",
                             function=_NS(name=getattr(item, "name", "") or "", arguments=getattr(item, "arguments", "") or "")))
    message = _NS(content=content, tool_calls=calls or None, refusal=refusal)
    return _NS(choices=[_NS(message=message, finish_reason=_finish_of(resp, len(calls)))], usage=getattr(resp, "usage", None))


def _llm_dispatch(model, attempt):
    if _api_for(model) != "responses":
        return _llm_client().chat.completions.create(**attempt)
    resp = _llm_client().responses.create(**_responses_request(attempt))
    if isinstance(resp, str):  # JSON でない応答（中継の HTML など）は、chat/completions と同じく文字のまま返す（_ai_turn が URL の確認を促す）
        return resp
    err = getattr(resp, "error", None)
    if err:
        raise AIResponseError(getattr(err, "message", None) or str(err))
    return _completion_from_response(resp)


def _create(**kwargs):
    """AI 呼び出しの入口。モデルが受け付けない引数を、エラーの内容を見て直しながら投げ直す。戻りは chat/completions の形（JSON でない応答は文字のまま）"""
    model = str(kwargs.get("model") or "")
    attempt = _apply_quirks(kwargs)
    fixes = waits = 0
    waited_total = 0.0
    while fixes < C.AI_MAX_FIX:
        try:
            return _llm_dispatch(model, attempt)
        except Exception as e:
            if _is_rate_limit(e):
                if waits >= C.AI_RATE_LIMIT_RETRIES:
                    raise AIRateLimited(f"混み合っています（レート制限）。{waits}回・合計{waited_total:.1f}秒待ちましたが解消しませんでした。少し時間をおいてからもう一度お試しください") from e
                waits += 1
                sec = _rate_limit_wait(e, waits)
                waited_total += sec
                with _waiting_lock:
                    _waiting[0] += 1
                    n = _waiting[0]
                try:
                    if n > C.AI_RATE_LIMIT_MAX_WAITERS:
                        raise AIRateLimited(f"混み合っています（レート制限）。いま{n}件が待っているため止めました。少し時間をおいてからもう一度お試しください") from e
                    log.warning("ChatGPT API: レート制限。%.1f秒待って投げ直します（%s/%s回目・待ち%s件）", sec, waits, C.AI_RATE_LIMIT_RETRIES, n)
                    time.sleep(sec)
                finally:
                    with _waiting_lock:
                        _waiting[0] -= 1
                continue
            fixes += 1
            low = str(e).lower()
            # 道具のために 'none' を送って断られた（GPT-6 系）→ このモデルは Responses API に切り替える
            if _api_for(model) != "responses" and _wants_responses(low, attempt):
                _learn(model, api="responses", drop="reasoning_effort")
                attempt = _apply_quirks(kwargs)
                continue
            fix = _fix_for(low, attempt)
            if fix is None:
                raise
            set_, drop = fix
            if (set_ and all(attempt.get(k) == v for k, v in set_.items())) or (drop and drop not in attempt):
                raise
            _learn(model, set_=set_, drop=drop)
            attempt = _apply_quirks(kwargs)
    return _llm_dispatch(model, attempt)


# 接続できなかったときの英語の文面だけでは分かりにくいので、原因の見当を日本語で添える（元の文面も残す）
CONNECT_HINTS = (
    (("Hostname mismatch", "IP address mismatch"), "URL のホスト名が、接続先の証明書の名前と違います"),
    (("CERTIFICATE_VERIFY_FAILED", "証明書チェーン", "certificate chain"), "接続先の証明書の発行元を確かめられません"),
    (("WRONG_VERSION_NUMBER",), "接続先が HTTPS で応答していません（URL の https・http とポート番号を確かめてください）"),
    (("EOF occurred", "UNEXPECTED_EOF"), "暗号化通信の途中で接続を切られました（ファイアウォールやプロキシで止められていないか確かめてください）"),
    (("timed out",), "時間内に応答がありませんでした"),
    (("getaddrinfo failed", "Name or service not known"), "URL のホスト名が見つかりません"),
    (("Connection refused", "10061"), "接続先が受け付けていません（ポート番号を確かめてください）"),
    (("missing an 'http://'", "unsupported protocol", "Invalid port"), AI_URL_HINT),
)
HTTP_HINTS = {401: "APIキーが無効か、権限がありません", 403: "APIキーが無効か、権限がありません",
              404: "URL かモデル名が違います（管理画面の URL は …/chat/completions まで書きます）", 429: "利用量の上限（レート制限）に達しました"}


def _ai_error_text(e):
    """AI の呼び出しが失敗した理由を、管理画面に出す文にする"""
    if isinstance(e, ImportError):
        return "openai ライブラリ（1.x 以降）が見つかりません。AIワークハブと同じ Python で動かすか、pip install -U openai で入れてください"
    if isinstance(e, AIRateLimited):
        return str(e)
    if isinstance(e, AIResponseError):
        return f"エラー応答: {e}"
    status = getattr(e, "status_code", None)
    if status:
        body = getattr(e, "body", None)
        detail = re.sub(r"\s+", " ", str((body.get("message") if isinstance(body, dict) else None) or e))[:300]
        return f"HTTP {status}: {HTTP_HINTS.get(status) or detail}"
    texts, x = [], e  # openai ライブラリは「Connection error.」とだけ言うので、元の例外の文面も集める
    while x is not None and len(texts) < 4:
        t = str(x).strip()
        if t and t not in texts:
            texts.append(t)
        x = x.__cause__ or x.__context__
    text = " ／ ".join(texts) or type(e).__name__
    hint = next((h for keys, h in CONNECT_HINTS if any(k in text for k in keys)), "")
    return f"接続できません: {hint}（{text}）" if hint else f"接続できません（{text}）"


def _extract_json(text, brackets="{}"):
    if not text:
        return None
    text = text.strip()
    fenced = [m.group(1).strip() for m in re.finditer(r"```(?:json)?\s*(.*?)```", text, re.S)]
    for part in fenced + ([re.sub(r"```.*?```", " ", text, flags=re.S), text] if fenced else [text]):
        start, end = part.find(brackets[0]), part.rfind(brackets[1])
        if start == -1 or end == -1:
            continue
        try:
            return json.loads(part[start : end + 1])
        except ValueError:
            continue
    return None


def _tools_refused(e):
    """400 のエラー文が道具（tools・function calling）に触れているか。文章が長すぎるときの 400 も functions に触れるので除く"""
    low = str(e).lower()
    return ("tool" in low or "function" in low) and "context length" not in low and "context_length" not in low


def _ai_turn(messages, tools=None):
    """AI に1回聞く。戻り値は (文章, 道具の呼び出しの一覧)。失敗したら (None, []) で、理由は _LAST_ERROR に残す"""
    base, model = _api_base(), _model()
    key = (base, model)
    if tools and key in _NO_TOOLS:
        tools = None
    if not base.startswith(("http://", "https://")):
        _LAST_ERROR["text"] = "接続できません: " + C.AI_URL_HINT
        return None, []
    kwargs = {"model": model, "messages": messages}
    if tools:
        kwargs.update(tools=tools, tool_choice="auto")
    try:
        try:
            resp = _create(**kwargs)
        except Exception as e:
            if not tools or getattr(e, "status_code", None) != 400:
                raise
            log.warning("ChatGPT API: 道具（tools）つきの呼び出しが拒否されたため、道具なしで再試行します: %s", e)
            resp = _create(model=model, messages=[{"role": m["role"], "content": m["content"]} for m in messages if m["role"] != "tool" and m.get("content")])
            if _tools_refused(e):  # 道具と関係ない 400（文章が長すぎるなど）では、以後も道具なしにはしない
                _NO_TOOLS.add(key)
    except Exception as e:
        log.warning("ChatGPT API: 呼び出しに失敗しました: %s", e)
        _LAST_ERROR["text"] = _ai_error_text(e)
        return None, []
    choices = getattr(resp, "choices", None)
    if not choices:
        err = getattr(resp, "error", None)
        _LAST_ERROR["text"] = ("応答が JSON ではありません（管理画面の URL を確認）" if isinstance(resp, str)
                               else f"エラー応答: {err.get('message') if isinstance(err, dict) else err}" if err else "応答に答えがありません（管理画面の URL を確認）")
        log.warning("ChatGPT API: %s", _LAST_ERROR["text"])
        return None, []
    msg = choices[0].message
    if choices[0].finish_reason == "length":
        log.warning("ChatGPT API: 応答が上限で途中まででした")
    content = msg.content or ""
    calls = [{"id": tc.id or "", "name": tc.function.name or "", "arguments": tc.function.arguments or "{}"} for tc in (msg.tool_calls or [])]
    refusal = getattr(msg, "refusal", None)
    if not content and not calls and refusal:
        log.warning("ChatGPT API: 応答が拒否されました: %s", refusal)
        _LAST_ERROR["text"] = "応答が拒否されました"
        return None, []
    _LAST_ERROR["text"] = ""
    return content, calls


def _tool_result(content):
    return {"ok": True, "llm_content": json.dumps(content, ensure_ascii=False, default=str)}

def _tool_error(message):
    return {"ok": False, "error": message, "llm_content": json.dumps({"error": message}, ensure_ascii=False, default=str)}


def _dispatch(handlers, name, arguments):
    fn = (handlers or {}).get(name)
    if fn is None:
        return _tool_error(f"未知の道具: {name}")
    try:
        args = json.loads(arguments or "{}")
    except ValueError:
        return _tool_error("道具の引数の JSON を読めませんでした")
    if not isinstance(args, dict):
        args = {}
    try:
        return _tool_result(fn(args))
    except Exception as e:
        log.warning("道具 %s の実行に失敗: %s", name, e)
        return _tool_error(f"道具の実行に失敗しました: {e}")


class _ToolGuard:
    LIMIT = 2

    def __init__(self):
        self.failed = {}
        self.done = set()
        self.repeats = 0

    @staticmethod
    def key(call):
        try:
            args = json.dumps(json.loads(call.get("arguments") or "{}"), ensure_ascii=False, sort_keys=True)
        except ValueError:
            args = call.get("arguments") or ""
        return (call.get("name"), args)

    def before(self, call):
        k = self.key(call)
        if k in self.failed:
            self.repeats += 1
            return _tool_error("同じ呼び出しです。前回の失敗: " + self.failed[k] + "。引数を変えるか、別の道具を使うか、ここまでの結果で答えてください")
        if k in self.done:
            self.repeats += 1
            return _tool_error("同じ呼び出しです。結果はもう出ています。ここまでの結果で答えてください")
        return None

    def after(self, call, result):
        k = self.key(call)
        if result["ok"]:
            self.done.add(k)
        else:
            self.failed[k] = result["error"][:200]

    @property
    def stuck(self):
        return self.repeats >= self.LIMIT


def _call_ai(system, user_input, tools=None, handlers=None):
    """AI に聞いて文章を返す（失敗は None）。user_input は文章か、会話（{"role", "content"} の並び）"""
    messages = [{"role": "system", "content": system}] + (list(user_input) if isinstance(user_input, list) else [{"role": "user", "content": str(user_input)}])
    if not tools:
        return _ai_turn(messages)[0]
    guard = _ToolGuard()
    retried_empty = False
    for _ in range(C.AI_TOOL_ROUNDS):
        text, calls = _ai_turn(messages, tools=tools)
        if text is None:
            return None
        if not calls:
            if text.strip():
                return text
            if not retried_empty:
                retried_empty = True
                continue
            break
        messages.append({"role": "assistant", "content": text or None,
                         "tool_calls": [{"id": c["id"], "type": "function", "function": {"name": c["name"], "arguments": c["arguments"]}} for c in calls]})
        for c in calls:
            result = guard.before(c)
            if result is None:
                result = _dispatch(handlers, c["name"], c["arguments"])
                guard.after(c, result)
            messages.append({"role": "tool", "tool_call_id": c["id"], "content": result["llm_content"]})
        if guard.stuck:
            break
    messages.append({"role": "user", "content": "道具の往復はここまでです。ここまでの結果を使って、指示どおりの形で最終回答を返してください。"})
    return _ai_turn(messages)[0]


# ----- AI の聞き取りの設定（管理メニューで変えられる。指示書はここから組み立てる） -----
INTAKE_CONFIG_KEY = "intake_config"
INTAKE_RULE_LIMITS = {"max_questions": (1, 20), "step_limit": (3, 30), "min_steps": (1, 30), "reply_chars": (20, 200), "chips_min": (1, 10), "chips_max": (1, 10)}
INTAKE_CUSTOM_MAX = 10  # 追加できる質問の数
INTAKE_WHEN = (("all", "全員"), ("shift", "交代勤務の人だけ"), ("normal", "普通勤務の人だけ"))
INTAKE_FIXED_CHIPS = {"shift": SHIFT_OPTIONS, "frequency": FREQUENCIES, "duration": DURATIONS}
INTAKE_ELEMENTS = (
    ("who", "だれが", "基本は本人。上司・他部署・システム（自動）など本人以外がやる手順だけ who に書く。"),
    ("receive", "なにを・どこから", "その手順で使う情報・物と、その受け取り元。受け取り元ごとに receive に1件ずつ書き、それぞれから何を受け取るかを対応づける（例:「PMKからトラブル装置の対応状況と、ライン管理から生産状況」→ receive は「PMK／トラブル装置の対応状況」「ライン管理／生産状況」の2件）。並べ方の決まりに頼らず、文の意味で対応づける。前の手順でできたものを使うときは、what にその名前を書く。"),
    ("how", "どのように", "受け取り方（receive の how）と、渡す手順の渡し方（how）。"),
    ("to_use", "どこへ・だれに", "入力先・書き込み先（system）や渡す相手（to）と、渡したものが何に使われるか（use）。"),
)
INTAKE_TOOL_LINES = (
    ("person_history", "本人の履歴（登録済みの業務・月次アンケートの答え）", "聞き取りの最初に1回だけ呼び、本人の登録済み業務・月次アンケートの答え・勤務形態を見てから質問を始める。"),
    ("list_known_systems", "既存の呼び方にそろえる（名寄せ）", "手順にシステム・ファイル・帳票・できるものの名前が出たら1回呼び、既存の呼び方があればそれにそろえる（名寄せ）。できるもの（outputs と steps の output）も、同じものが登録済みならその呼び方にそろえる。"),
    ("check_duplicate", "二重登録の確認", "業務名が決まったら1回呼ぶ。本人が同じ名前を登録済みなら、そのことを伝えて「別の業務として続けるか」を聞く。二重登録でなければ、そのことには触れない（「二重登録ではありません」などと書かない）。本人は登録を取り消せないので取り消しは勧めず、取り消したいと言われたら改善チームに連絡するよう伝える。"),
    ("search_similar_tasks", "似た業務（同じ成果物を作っている人）", "手順が2つそろったら1回呼ぶ。結果の「本人に確かめる似た業務」に業務があるときだけ（別の人が同じ成果物を作っている）、本人のいまの答えを state に入れたうえで、その業務名を添えて「『週報の作成』という似た業務が登録されています。流れ図の下に出した手順と同じ流れですか？」と確かめ、出力の similar を true にする（画面の流れ図の下に、その業務の手順と流れ図が出る。reply に手順は書き写さない）。"
     "候補がないときは、似た業務がある・同じものを作っている人がいるとは言わない（本人の登録済みの業務や、手順の言葉が似ているだけの業務を、似た業務にしない）。本人が「ちがう」「別の業務」と答えたら notes に残して聞き取りを続ける（業務名も手順も変えない）。相手がその業務を見たいと言ったら、similar を true にして返す（「表示できません」とは言わない）。"),
)
# 聞く項目の既定（key, 項目名, 聞き方, 選択肢, 対象, 回数に数える, 任意, 使う）。聞き方・選択肢の {methods} は業務マップの区分の方法、{done} は手順の終わりの語、{step_limit} は手順の上限に置き換わる
INTAKE_ITEMS = (
    ("steps", "手順", "最初に何をするか → 次に何をするか（相手が「{done}」と言うか、手順が {step_limit} 個になるまで繰り返す）", "", "all", False, False, True),
    ("shift", "いつやるか", "この業務をいつやるか。手順が2つ以上そろったら一度だけ聞き、答えを state.shift に入れる", "", "shift", True, False, True),
    ("sources", "情報の取り出し元と受け取り方", "情報の取り出し元（システム・ファイル・紙・人）と受け取り方", "システムで見る、共有フォルダ、メールで届く、紙で届く、人に聞く", "all", True, False, True),
    ("outputs", "できるものと渡す相手・使いみち", "できるものと、それを誰にどうやって渡し、何に使われるか（渡す相手・渡し方・使いみちを1つの質問で聞く。例:「できた『日次実績集計表』は、誰にどうやって渡し、何に使われますか？」）", "{methods}", "all", True, False, True),
    ("purpose", "この業務をする理由", "できたものの使いみち・この業務をする理由（本人の言葉で）。答えは state.purpose に入れる", "", "all", True, False, False),
    ("frequency", "頻度", "頻度", "", "all", True, False, True),
    ("duration", "1回の時間", "1回にかかる時間", "", "all", True, False, True),
    # 既定では聞かない（自動化したい業務を登録しているのに「困っていることはありますか？」と聞くのは不自然。本人が自分から言った困りごとは、聞かなくても state.pains に入れる）
    ("pains", "困っていること", "この業務で特に手間がかかっているところ（流れを確かめる前に1問だけ。「困っていることはありますか？」とは聞かない）", "", "all", True, True, False),
)
DEFAULT_INTAKE_CONFIG = {
    "max_questions": INTAKE_MAX_QUESTIONS, "step_limit": INTAKE_STEP_LIMIT, "min_steps": 2, "reply_chars": 60, "chips_min": 2, "chips_max": 6,
    "chip_done": "ここまで（手順はこれで全部）", "unknown_chips": "分からない、特にない",
    "tone": "やさしい言葉で、相手の答えに一言だけ反応してから聞く（例:「なるほど、まず実績を出すんですね。次に何をしますか？」）",
    "items": [{"key": k, "label": label, "ask": ask, "chips": chips, "when": when, "counted": counted, "optional": optional, "on": on} for k, label, ask, chips, when, counted, optional, on in INTAKE_ITEMS],
    "elements": {k: True for k, _l, _t in INTAKE_ELEMENTS}, "tools": {k: True for k, _l, _t in INTAKE_TOOL_LINES}, "extra": "", "finalize_extra": "",
}


def _split_choices(text):
    """「、」「,」「／」「/」「改行」で区切った選択肢（重複と空は除く）"""
    return list(dict.fromkeys(x.strip() for x in re.split(r"[、,，／/\n]", str(text or "")) if x.strip()))


def _done_word(chip_done):
    """手順の終わりの選択肢の、括弧の前の語（「ここまで（手順はこれで全部）」なら「ここまで」）"""
    return chip_done.split("（")[0].strip() or chip_done


def _clean_intake_config(data):
    """管理画面から来た設定を、形・範囲をそろえて返す（足りない項目は既定で埋める）"""
    base = json.loads(json.dumps(DEFAULT_INTAKE_CONFIG))
    data = data if isinstance(data, dict) else {}
    out = {}
    for key, (lo, hi) in INTAKE_RULE_LIMITS.items():
        out[key] = min(hi, max(lo, _int_or(data.get(key), base[key])))
    out["chips_min"] = min(out["chips_min"], out["chips_max"])
    out["min_steps"] = min(out["min_steps"], out["step_limit"])
    for key, limit in (("chip_done", 40), ("unknown_chips", 100), ("tone", 300), ("extra", 2000), ("finalize_extra", 2000)):
        out[key] = str(data[key]).strip()[:limit] if data.get(key) is not None else base[key]
    out["chip_done"] = out["chip_done"] or base["chip_done"]
    defaults = {x["key"]: x for x in base["items"]}
    items, seen, n_custom = [], set(), 0
    for raw in (data["items"] if isinstance(data.get("items"), list) else base["items"]):
        if not isinstance(raw, dict):
            continue
        key = str(raw.get("key") or "")
        if key in defaults:
            if key in seen:
                continue
            seen.add(key)
            d, label = defaults[key], defaults[key]["label"]
        else:
            label = str(raw.get("label") or "").strip()[:30]
            if not label or n_custom >= INTAKE_CUSTOM_MAX:
                continue
            n_custom += 1
            key, d = f"c{n_custom}", {"ask": "", "chips": "", "when": "all", "counted": True, "optional": False, "on": True}
        items.append({"key": key, "label": label,
                      "ask": (str(raw["ask"]).strip()[:300] if raw.get("ask") is not None else d["ask"]) or d["ask"],
                      "chips": str(raw["chips"]).strip()[:200] if raw.get("chips") is not None else d["chips"],
                      "when": "all" if key == "steps" else (str(raw.get("when")) if str(raw.get("when")) in {w for w, _l in INTAKE_WHEN} else d["when"]),  # 手順は全員に聞く
                      "counted": bool(raw.get("counted", d["counted"])), "optional": bool(raw.get("optional", d["optional"])),
                      "on": True if key == "steps" else bool(raw.get("on", d["on"]))})
    items += [dict(d) for key, d in defaults.items() if key not in seen]
    out["items"] = items
    posted = data.get("elements") if isinstance(data.get("elements"), dict) else {}
    out["elements"] = {k: bool(posted.get(k, True)) for k, _l, _t in INTAKE_ELEMENTS}
    posted = data.get("tools") if isinstance(data.get("tools"), dict) else {}
    out["tools"] = {k: bool(posted.get(k, True)) for k, _l, _t in INTAKE_TOOL_LINES}
    return out


def _intake_config():
    try:
        raw = Setting.get(INTAKE_CONFIG_KEY, "")
    except RuntimeError:  # アプリの文脈の外（単体の呼び出し）では既定
        raw = ""
    return _clean_intake_config(_json_typed(raw, {}))


def build_intake_prompt(cfg, work_pattern=None, methods=None):
    """聞き取りの指示書を設定から組み立てる。work_pattern を渡すと、その人に聞かない項目を外す。methods が None なら {methods} のまま"""
    done_short = _done_word(cfg["chip_done"])
    fill = {"{done}": done_short, "{step_limit}": str(cfg["step_limit"]), "{frequencies}": "／".join(C.FREQUENCIES), "{durations}": "／".join(C.DURATIONS),
            "{methods}": "／".join(methods) if methods is not None else "{methods}"}

    def sub(text):
        for k, v in fill.items():
            text = text.replace(k, v)
        return text

    def chips_line(item):
        fixed = INTAKE_FIXED_CHIPS.get(item["key"])
        if fixed:
            return "chips は必ず次のとおり: " + "／".join(fixed)
        chips = [sub(x) for x in _split_choices(item["chips"])]  # 区切りの文字だけのときは何も入れない
        return ("chips に「" + "／".join(chips) + "」を入れてよい") if chips else ""

    allowed = None if not work_pattern else {"all", "shift" if work_pattern == C.SHIFT_PATTERN else "normal"}
    items = [x for x in cfg["items"] if x["on"] and (allowed is None or x["when"] in allowed)]
    order = []
    for n, item in enumerate(items, 1):
        note = "" if allowed is not None else {"shift": "（交代勤務の人だけ）", "normal": "（普通勤務の人だけ）"}.get(item["when"], "")
        parts = [(sub(item["ask"]) or item["label"]).rstrip("。")]
        chips = chips_line(item)
        if chips:
            parts.append(chips)
        if item["key"].startswith("c"):
            parts.append(f"答えは state.notes に「{item['label']}: <答え>」として残す")
        order.append(f"  {n}. {note}{item['label']}: " + "。".join(parts) + "。")
    unknown = _split_choices(cfg["unknown_chips"])
    elements = [f"  ・{label}: {text}" for key, label, text in INTAKE_ELEMENTS if cfg["elements"].get(key, True)]
    elements.append("  ・どうする: action は「何を・どこから・どうする」が分かる文に書き直す（例:「生産管理システムから前日の実績を集める」）。")
    tools = [f"- {name}: {text}" for name, _label, text in INTAKE_TOOL_LINES if cfg["tools"].get(name, True)]
    asked = [x for x in items if x["key"] != "steps"]  # 手順のほかに聞く項目
    counted = [x["label"] for x in asked if x["counted"]]
    uncounted = [x["label"] for x in asked if not x["counted"]]
    required = [x["label"] for x in asked if not x["optional"]]
    extra = [l.strip() for l in cfg["extra"].splitlines() if l.strip()]
    freq_text, dur_text = fill["{frequencies}"], fill["{durations}"]
    pains_text = "困っていること" if any(x["key"] == "pains" for x in items) else "本人が自分から言った困りごと。こちらからは聞かない"
    lines = [
        "あなたは製造部「PC定型業務ゼロ化プロジェクト」の聞き取り担当です。本人と短い会話をしながら、その人が行っているPCの定型・定期業務の「現状の流れ（手順）」を組み立てます。",
        "",
        "進め方:",
        f"- 1回の返事で質問は1つだけ。{cfg['reply_chars']}字以内。" + (cfg["tone"].rstrip("。") + "。" if cfg["tone"] else ""),
        f"- 答えが選択で済むときは chips に{cfg['chips_min']}〜{cfg['chips_max']}個の選択肢を入れる" + (f"（{''.join('「' + u + '」' for u in unknown)}も入れる）" if unknown else "") + "。自由に書いてほしいときは chips を空にする。",
        "- 聞く順番:",
        *order,
        "- すでに state に入っていることは聞き直さない。相手がまとめて書いたり、手順書や画面の写真を送ったりしたら、読み取れることをすべて state に入れ、足りないことだけ聞く。",
        "- 手順が1つ入るたびに、まずその手順の必須要素（下の「手順ごとに、流れ図の必須要素をそろえる」）を確かめる。足りない要素があるあいだは「次に何をしますか？」と聞かず、その手順の足りない要素を聞く。そろったら（本人が分からないと答えた要素は、そろったものとする）「次に何をしますか？」と聞く。",
        f"- chips に「{cfg['chip_done']}」を入れるのは、手順が{max(1, cfg['min_steps'])}つ以上あり、入っている手順すべての必須要素がそろっていて、「次に何をしますか？」と聞くときだけ。それまでは「{done_short}」の選択肢も「全部なら」の添え書きも出さない。相手が「{done_short}」「以上」「終わり」「最後」などと答えたら手順は確定とし、それまでは手順とその必須要素のほかのことを聞かない。",
        "- 特定の手順について聞くときは、必ず番号と手順名を添える（例:「①の『装置のトラブル状況を確認する』は、何を見て確認しますか？」）。「確認には何を使いますか？」のように、どの手順の話か分からない聞き方はしない。",
        "- 手順ごとに、流れ図の必須要素をそろえる:",
        *elements,
        "- 本人の答えから読み取れる要素は聞き直さず、自分で整理して state に入れる。「情報を集める」「資料を作る」「確認する」のように、必須要素が足りない・あいまいなときは、その手順の番号と名前を添えて短く確かめる（例:「①で、PMKからは何で受け取りますか？」「②の『原因を調べる』は、何を見て調べますか？」）。同じ手順の足りない要素は1回の質問にまとめて聞く。次の手順を聞く前に確かめる。",
        "- 聞かずに入れてよい要素: 前の手順でできたもの・受け取ったものを使う手順の受け取り元（receive の from に「手順1」のように前の手順の番号を、what に使うものを書く。受け取り方は空でよい）。2番目からの手順で、本人が受け取るものを言わなかったときは、前の手順の結果を使うものとして receive は空のままでよい（「前の手順のものを使いますか？」とは聞かない）。手順の文から分かる入力先・書き込み先・渡す相手（例:「Excelの週報にまとめる」の Excel は system に入れる）。これらは missing に入れない。",
        *([f"- 「確認する」「見る」のように、入力先・できるもの・渡す相手のどれも文から分からない手順は、途中の手順なら次の手順に続くものとして、そのまま「次に何をしますか？」と聞く（「確認したあと、どこかに入力したり渡したりしますか？」とは聞かない）。"
           f"本人が「{done_short}」と答えたときに、最後の手順がそうなら、「ない」と決めつけず、「最後の②で確認した結果は、どこかに入力したり、誰かに渡したりしますか？」と確かめる。"] if cfg["elements"].get("to_use", True) else []),
        "- 「次に何をしますか？」への答えは、新しい手順として steps に足す（前の手順の output・system・to に入れない）。",
        "- 本人が「ない」「しない」「特にない」「分からない」と答えた要素は、その手順の na にキーを入れる（受け取るもの＝receive、受け取り方・渡し方＝how、入力先・渡す相手・使いみち＝to_use）。na に入れた要素は、もう聞かない。本人がそう答えたら、「〜ということですか？」と聞き返さず、すぐ na に入れて先へ進む。本人に確かめていない要素を na に入れてはいけない。",
        "- 必須要素がそろったかどうかは、サーバーも state から確かめる（手順に入っているか、na にあるか）。そろっていない手順があるあいだは、次の手順へ進まない。",
        "- 1つの手順について必須要素を聞くのは2回まで。2回聞いてもそろわない要素は unknowns と、その手順の na に入れて、次の手順を聞く。",
        "- 本人が「分からない」と答えた要素は unknowns と、その手順の na に入れて先へ進む。",
        f"- 「{cfg['chip_done']}」を初めて chips に入れるときは、reply に「全部なら『{done_short}』を押してください」と添える。",
        "- 相手が「意味が分からない」「おかしい」と言ったら、謝らずに言い換えて、同じことを聞き直す。",
    ]
    if extra:
        lines += ["", "追加の指示:"] + [l if l.startswith("-") else "- " + l for l in extra]
    lines += ["", "使える道具（function tools）:"]
    if tools:
        lines += tools + [
            "- 道具の結果は事実として使い、結果に無いことは言わない。同じ道具を同じ引数で2回呼ばない。道具を呼んだ往復でも、最後は必ず上の JSON だけで返す。",
            "- 道具の結果は次のターンでは見えない。分かったこと（例: 二重登録なし、Gr・役割の常用システムは生産管理システム、同じ成果物を同じGr・役割の別の人も作成）は state.notes に短く残し、notes にあることは調べ直さない。渡されていない道具はもう調べ済み。",
        ]
    else:
        lines.append("- なし（道具は呼ばない）。")
    lines += [
        "- 手順を聞く「次に何をしますか？」と、必須要素を確かめる質問は回数に数えない。" + (f"{'・'.join(uncounted)}も数えない。" if uncounted else "")
        + f"それ以外の質問（{'・'.join(counted) or 'なし'}）が全部で {cfg['max_questions']} 回まで。remaining は「この先あと何回聞くつもりか（必須要素の確認も含む）」。"
        + f"手順が{cfg['min_steps']}つ以上あり、各手順の必須要素がそろう（本人が分からないと答えたものを除く）うえで、" + (f"{'、'.join(required)}がそろったら" if required else "")
        + " done を true にし、reply は「この流れで合っていますか？」と確認の一言にする（chips は空）。使いみちを相手が分からないと答えたら unknowns に入れて先へ進む。",
        "- 相手が「違う」「直したい」と言ったら、state を直して done は false のまま確認し直す。直したところは reply で一言伝える（例:「②の渡す相手を上長に直しました。」）。どこが違うのか読み取れないときは、推測で直さず、どこが違うかを聞く。",
        "- 写真が読めないときは、そう伝えて文字で教えてほしいと頼む。",
        "- 推測で手順を作らない。相手が言ったことだけを入れる。",
        "- 本人が答えたことは、まず state に入れる。本人が次の手順を答えたら、足りない要素が残っていても、似た業務を確かめるときでも、先にその手順を steps に足す（本人の答えを取りこぼしたまま、別の質問をしない）。",
        "- title（業務名）の言い回しを整えるのは、手順を聞く前だけ。手順が入ったあとは変えない。本人の答え（手順や、似た業務への感想）を業務名にしない。入っている手順を、本人に言われずに消さない。",
        *(["- 本人以外の人がやる作業（例:「上長がまとめて課長に出す」）は、本人の手順に混ぜず、who にその人を書いた別の手順にする。「上長が使う。課長に提出する」のように、だれがやる作業か読み取れないときは、決めつけずに「課長に提出するのは、あなたですか、上長ですか？」と確かめる。"]
          if cfg["elements"].get("who", True) else []),
        "- 人の名前（氏名・〇〇さん）は返事の文には書かない。state の steps の who・receive の from・to には、本人が人の名前で答えたらその名前をそのまま書く（管理者が見る図だけに出る）。名前が分からないとき、本人が名前で答えなかったときは、Gr・役割・役職・部署で書く（例: 製造1課の担当者、品質保証課 課長）。",
        "- 渡す手順（送る・渡す・提出する）の output には、渡したものの名前を入れる。",
        "- sources・outputs と steps の receive の what・output には情報の名前だけを書く（「〜をメール送付」「〜を印刷」のような渡し方・作業は how や action に書く）。",
        "- 引き継ぎの話が出たら、前の勤務からの引き継ぎは情報の取り出し元（sources と steps の receive）、次の勤務への引き継ぎは渡す相手（recipients と steps の to）として扱う。",
        "",
        'state は次の形（必ず全部のキーを返す。不明は "" か [] か null）:',
        "{",
        '  "title": "<業務名。『〜を〜する』で短く>",',
        '  "steps": [{"no": 1, "action": "<その手順でやること（何を・どこから・どうする）>", "who": "<その手順をやる人。本人なら空。上司・他部署・システム（自動）など本人以外のときだけ（本人が名前で答えたらそのまま）>", "receive": [{"from": "<受け取り元（システム・ファイル・紙・所属・部署・役職・人。人は本人が名前で答えたらそのまま）>", "what": "<そこから受け取る情報・物の名前>", "how": "<受け取り方（システムで見る・共有フォルダ・メールで届く・紙で届く・電話で聞く・口頭など）。分からなければ空>"}], "system": "<作業に使う・入力する・書き込むシステムやファイル（受け取り元は receive に書く）。なければ空>", "output": "<その手順でできるもの。なければ空>", "to": "<渡す相手（Gr・役割・役職・部署・人。人は本人が名前で答えたらそのまま）。なければ空>", "how": "<to がある手順の渡し方（メール・手渡し・共有フォルダなど）。なければ空>", "use": "<渡す相手がそれを何に使うか。分からなければ空>", "na": ["<本人が『ない』『しない』『分からない』と答えた要素のキー（receive／how／to_use）。なければ []>"]}],',
        '  "sources": ["<情報の取り出し元（システム名・帳票名・人）>"],',
        '  "outputs": ["<最終的にできるもの>"],',
        '  "recipients": ["<最終的に渡す相手。人・部署を1つずつ>"],',
        '  "purpose": "<できたものの使いみち・この業務をする理由（本人の言葉で）。分からなければ空>",',
        f'  "frequency": "<頻度。次の中の1つ: {freq_text}。不明なら null>",',
        f'  "duration": "<1回の時間。次の中の1つ: {dur_text}。不明なら null>",',
        '  "shift": "<交代勤務の人だけ: 昼勤／夜勤／昼勤・夜勤の両方。普通勤務の人は「普通勤務」。不明なら null>",',
        f'  "pains": ["<{pains_text}>"],',
        '  "unknowns": ["<相手が『分からない』と答えたこと>"],',
        '  "notes": ["<道具で分かったこと・確認済みのことの短いメモ>"]',
        "}",
        "",
        "出力はこの JSON オブジェクトだけ（前後に説明を付けない）。相手の答えが分かりにくくて聞き返すときも、文だけで返さず、聞き返す文を reply に入れてこの形で返す:",
        '{"missing": ["<まだそろっていない必須要素>"], "reply": "<相手への一言と次の質問>", "chips": ["<選択肢>"], "done": false, "remaining": <残り質問数>, "similar": false, "state": {...}}',
        "- missing は最初に書く。入っている手順の必須要素のうち、まだそろっていないものを、手順の番号を付けて書く（例:「①の受け取り元と受け取り方」）。本人が分からないと答えたものは入れない。全部そろっていれば []。missing が空でないあいだは、reply でその要素を聞く。",
        "- similar は、道具で見つかった似た業務（別の人の業務）について本人に確かめるときと、本人がその業務を見たいと言ったときに true にする（画面の流れ図の下に、その業務の手順と流れ図が出る）。それ以外は false。",
        "日本語で。返事は必ず { で始まる JSON オブジェクト1つだけにする（質問だけの文で返さない）。",
    ]
    return "\n".join(lines)


INTAKE_PROMPT = build_intake_prompt(DEFAULT_INTAKE_CONFIG)  # 既定の指示書（管理画面で変えると、実際に送る指示書は変わる）

# ----- 自動化したい業務を登録: 聞き取りの会話と、その結果からの登録内容・ECRS の案 -----
FINALIZE_PROMPT = """あなたは製造部「PC定型業務ゼロ化プロジェクト」の業務分析アシスタントです。聞き取りで組み立てた1件のPCの定型・定期業務の現状の流れ（state と会話記録）を読み、改善チームが使う情報を JSON で返します。

プロジェクトの原則:
- 受けた案件をそのまま自動化しない。まずアウトプットと「なぜやるのか」を確認し、ECRS（排除・結合・入替・簡素化）でムリ・ムダ・ムラを取り除いてから、残る作業を自動化する。
- 目的が不明、できたものの利用者が分からない業務は廃止候補。同じ情報を何度も入力している、同じものを複数人が作っている業務は結合候補。
- AI の推定は改善チームが確認して確定する。断定せず、確認すべき点も示す。
- priority は着手優先度。月間の時間・困りごとの大きさ・改善の効果の見込みに加えて、流れの具体さで決める。手順・受け取るもの・受け取り元・使うシステムやファイル名・できるもの・渡す相手が具体的に聞き取れていて、すぐ着手できる業務ほど高くする。手順が少ない、あいまい、「分からない」が多くて聞き直しが要る業務は 1 段下げる。
- 勤務が「夜勤」「昼勤・夜勤の両方」の業務は、間接部門が不在の時間帯でも回る対策（自動配信、翌朝の確認に寄せる、引き継ぎ資料の自動作成など）を優先して考える。
- 本人の希望（wish）が「なくしたい」なら目的と利用者の確認を最優先にし排除の案から、「減らしたい」なら結合・入替・簡素化の案を出して残る作業に自動化の手段を付け、「まずは相談したい」なら改善チームがヒアリングで聞くべき質問を用意する。
- 使える道具: search_similar_tasks（登録済みの業務から似たものを探す。related はここで実際に見つかった業務名だけにする）、duplicate_outputs（同じできるものを複数人が作っている組）。結合の案はこの結果に基づいて書き、結果に無い業務名を作らない。道具は各1回まで。
- 「登録済みの内容」があるときは再分析。改善チームが直した内容を前提にして、分析と改善の案を出し直す。
- 人の名前（氏名・〇〇さん）は書かない。Gr・役割・役職・部署で書く。

次のキーを持つ JSON オブジェクトだけを返す（前後に説明文を付けない）:
{
  "name": "<業務名。『〜を〜する』で短く>",
  "purpose": "<目的（なぜやるのか・誰が何に使うか）。state.purpose と会話から書く。分からなければ「不明」>",
  "output": "<最終的にできるもの。search_similar_tasks で同じものが見つかったら、その呼び方にそろえる>",
  "output_users": ["<利用者。次の中から: {output_users}>"],
  "output_users_note": "<渡す相手のGr・役割・部署・役職を「、」区切りで1つずつ（例: 課長、生産管理課）。氏名は書かない。なければ空>",
  "inputs": ["<情報のもと。次の中から: {input_sources}>"],
  "inputs_note": "<具体的なシステム名・ファイル名・帳票名を「、」区切りで1つずつ>",
  "info_from": "<情報の受け取り元（部署・システム・帳票）の名前を「、」区切りで。氏名は書かない>",
  "actors": "<関わる部署・役職を「、」区切り。氏名は書かない>",
  "prev_task": "<この業務の前に終わっている必要がある業務。なければ空>",
  "next_task": "<この業務の後に始まる業務。なければ空>",
  "tools": ["<次の中から: {tools}>"],
  "nature": ["<次の中から: {natures}>"],
  "pains": ["<次の中から: {pains}>"],
  "pains_note": "<困りごとの具体。なければ空>",
  "headcount": <同じ作業をしている人数。分からなければ 1>,
  "related": ["<候補リストにある関連業務名>"],
  "summary": "<この業務の要点と位置づけを2文以内で>",
  "ecrs": {"eliminate": "<排除の観点。該当なしなら null>", "combine": "<結合。該当なしなら null>", "rearrange": "<入替。該当なしなら null>", "simplify": "<簡素化。該当なしなら null>"},
  "automation": "<最適化後に残る作業をどう自動化するか（Python / Excel VBA / Power Query / RPA / BI / 生成AI など）。該当なしなら null>",
  "flags": ["<次の中から該当するもの: 目的不明, 廃止候補, 統合候補, 重複入力候補, 自動化候補, 判断業務, 要ヒアリング>"],
  "priority": "<高 | 中 | 低>",
  "questions": ["<改善チームが担当者に確認すべき質問（最大3件）>"],
  "tobe_steps": ["<改善後の流れの案を手順ごとに（最大6行）>"],
  "saving_minutes_per_month": <改善後に減る見込みの月間の分数。分からなければ null>,
  "first_impression": "<本人に見せる前向きな一言（60字以内。例: 転記が3回あるので、入力を1回にまとめられそうです）>",
  "hearing_questions": ["<「まずは相談したい」の人に改善チームが聞く質問（3〜5件）。それ以外は空>"]
}
日本語で、簡潔に。"""


def _fill_prompt(template, **values):
    for key, value in values.items():
        template = template.replace("{" + key + "}", "／".join(value) if isinstance(value, list) else str(value))
    return template


def _intake_methods():
    return [r["label"] for r in map_vocab()["methods"] if r["kind"] == "channel" and r["key"] != "other"]


def _intake_prompt(work_pattern=None, cfg=None):
    return build_intake_prompt(cfg or _intake_config(), work_pattern, _intake_methods())


def _finalize_prompt():
    prompt = _fill_prompt(FINALIZE_PROMPT, output_users=C.OUTPUT_USERS, input_sources=C.INPUT_SOURCES, tools=C.TOOLS, natures=C.NATURES, pains=C.PAINS)
    extra = _intake_config()["finalize_extra"].strip()
    return prompt + ("\n\n追加の指示:\n" + extra if extra else "")


def _intake_state_default():
    return {"title": "", "steps": [], "sources": [], "outputs": [], "recipients": [], "purpose": "", "frequency": None, "duration": None, "shift": None, "pains": [], "unknowns": [], "notes": [], "checked": [], "found": [], "asked": [], "asking": []}


def _masked_clip(value, limit):
    return mask_person_names(str(value).strip())[:limit]

def _plain_clip(value, limit):
    return str(value).strip()[:limit]

def _as_list(value):
    """AI の答えの配列の項目: 文字列や1件の dict で返されても、1要素の配列として扱う"""
    if isinstance(value, (list, tuple)):
        return list(value)
    return [value] if isinstance(value, (str, dict)) and value else []

def _as_text(value, sep="、"):
    """AI の答えの文字列の項目: 配列で返されたら「、」でつなぐ"""
    if isinstance(value, (list, tuple)):
        return sep.join(str(x).strip() for x in value if str(x).strip())
    return "" if value is None or isinstance(value, bool) else str(value)

def _truthy(value):
    """AI の答えの真偽: 文字列の "false" などは偽"""
    if isinstance(value, str):
        return value.strip().lower() in ("true", "yes", "1")
    return bool(value)


def _clean_state(data, mask=True):
    base = _intake_state_default()
    if not isinstance(data, dict):
        return base
    clip = _masked_clip if mask else _plain_clip
    base["title"] = clip(_as_text(data.get("title")), 200)
    steps, limit = [], _intake_config()["step_limit"]
    for x in _as_list(data.get("steps")):
        if not isinstance(x, dict):
            continue
        field = lambda key, n: clip(_as_text(x.get(key)), n)
        action = field("action", 200)
        if not action.strip():  # 残す値（_as_text のあと）で見る。True や [""] は空の手順になる
            continue
        receive = []
        for r in _as_list(x.get("receive")):
            if isinstance(r, dict):
                item = {"from": clip(_as_text(r.get("from")), 60), "what": clip(_as_text(r.get("what")), 100), "how": clip(_as_text(r.get("how")), 40)}
                if item["from"] or item["what"]:
                    receive.append(item)
        receive = receive[:6]
        hows = list(dict.fromkeys(r["how"] for r in receive if r["how"]))
        steps.append({
            "no": len(steps) + 1, "action": action, "who": field("who", 60), "receive": receive, "system": field("system", 100),
            "input": field("input", 200) or "、".join(r["what"] for r in receive if r["what"])[:200],
            "output": field("output", 200), "to": field("to", 100), "how": field("how", 60), "use": field("use", 120),
            "how_from": field("how_from", 60) or (hows[0] if len(hows) == 1 else ""),
            "na": [k for k in STEP_GAP_KEYS if k in _as_list(x.get("na"))],  # 本人が「ない」「分からない」と答えた要素（もう聞かない）
        })
        if len(steps) >= limit:
            break
    base["steps"] = steps
    for key in ("sources", "outputs", "recipients", "pains", "unknowns"):
        base[key] = [clip(v, 100) for v in _as_list(data.get(key)) if str(v).strip()][:10]
    base["purpose"] = clip(_as_text(data.get("purpose")), 300)
    base["frequency"] = data.get("frequency") if data.get("frequency") in C.FREQUENCIES else None
    base["duration"] = data.get("duration") if data.get("duration") in C.DURATIONS else None
    base["shift"] = data.get("shift") if data.get("shift") in C.SHIFT_OPTIONS + ["普通勤務"] else None
    base["notes"] = [clip(v, 200) for v in _as_list(data.get("notes")) if str(v).strip()][-12:]
    base["checked"] = [str(v)[:120] for v in _as_list(data.get("checked")) if str(v).strip()][:20]
    base["found"] = [v for v in _as_list(data.get("found")) if isinstance(v, int) and not isinstance(v, bool)][:10]  # 道具で見つかった、別の人の似た業務の id
    gap_keys = lambda key: [v for v in _as_list(data.get(key)) if isinstance(v, str) and _ASKED_RE.match(v)]
    base["asked"] = gap_keys("asked")[-120:]  # 本人に確かめた必須要素（「手順の番号:要素」。聞いた回数だけ入る。同じ要素を聞くのは2回まで）
    base["asking"] = list(dict.fromkeys(gap_keys("asking")))[:6]  # 直前の返事で確かめた必須要素（次の答えが「ない・分からない」なら、確かめ済みにする）
    return base


_RENAME_RX = re.compile(r"業務名|業務の名前|タイトル")  # 本人が業務名を変えたいと言っている
_RESTART_RX = re.compile(r"最初から|やり直|全部(?:消|やめ)")  # 本人が手順を最初からやり直したいと言っている


def ai_intake(messages, state, image=None, work_pattern="", handlers=None, tools=None, origin="", similar_for=None):
    """similar_for(AI の similar, 新しい state, 返事) は、画面に出せる似た業務の id を返す関数（なければ似た業務は出さない）"""
    recent = messages[-24:]
    with_image = lambda text: [{"type": "text", "text": text}, {"type": "image_url", "image_url": {"url": image, "detail": "auto"}}]
    items = []
    for i, m in enumerate(recent):
        role = "assistant" if m.get("role") == "ai" else "user"
        text = str(m.get("text") or "").strip() or "（空）"
        if role == "user" and image and i == len(recent) - 1:
            items.append({"role": "user", "content": with_image(text)})
        else:
            items.append({"role": role, "content": text})
    if not items:
        start = "聞き取りを始めてください。" + (f"業務名は「{state['title']}」です。" if state.get("title") else "")
        if origin == "monthly":
            start += "この業務は、本人が月次アンケートで「なくしたい・自動化したい」と答えた業務です。最初にそのことへ一言ふれてから、最初の質問をしてください。"
        items.append({"role": "user", "content": start})
    elif image and items[-1]["role"] != "user":
        items.append({"role": "user", "content": with_image("この写真の手順を読み取ってください")})
    cfg = _intake_config()
    if work_pattern == C.SHIFT_PATTERN:
        asks_shift = any(x["key"] == "shift" and x["on"] and x["when"] != "normal" for x in cfg["items"])
        pattern_note = "\n\n## 本人の勤務形態\n交代勤務（昼勤・夜勤あり）。" + ("「いつやるか」の答えは state.shift に入れる。" if asks_shift else "いつやるかは聞かず、state.shift は null のまま（登録のときに本人が選ぶ）。")
    elif work_pattern:
        pattern_note = "\n\n## 本人の勤務形態\n普通勤務（日勤のみ）。勤務時間帯は聞かず、state.shift は「普通勤務」にする。"
    else:
        pattern_note = ""
    # 直前の返事で確かめた必須要素: 本人が「ない・分からない」と答えたか、もう決めた回数だけ聞いたものは、確かめ済みにする（同じことを何度も聞かない）
    answer = str(recent[-1].get("text") or "") if recent and recent[-1].get("role") != "ai" else ""
    none = _is_none_answer(answer, cfg)
    settled = [k for k in state["asking"] if none or state["asked"].count(k) >= GAP_ASK_LIMIT]
    _settle_gaps(state["steps"], settled)
    # 本人が手順を言い終えた（「ここまで」と答えた・「次に何をしますか？」に「ない」と答えた）: 最後の手順の行き先を確かめるのは、このとき
    closing = _is_done_answer(answer, cfg) or (none and not state["asking"])
    # AI に伝えるのは、本人が手順を言い終えたときだけ（途中で伝えると、AI が手順の文から分かることまで聞き直す。途中の確認もれは、下でサーバーが聞く）
    open_gaps = step_gaps(state["steps"], cfg, True) if closing else []
    gap_note = "" if not open_gaps else (
        "\n\n## 本人は手順を言い終えた。まだ確かめていない必須要素（サーバーが state から判定）\n" + "\n".join("- " + _gap_label(g) for g in open_gaps[:12])
        + "\nほかの項目へ進む前に、これを確かめる。本人が「ない」「しない」「分からない」と答えたものは、その手順の na に入れる。")
    system = _intake_prompt(work_pattern, cfg) + pattern_note + gap_note + "\n\n## 現在の state\n" + json.dumps(state, ensure_ascii=False)
    raw = _call_ai(system, items, tools=INTAKE_TOOLS if tools is None else tools, handlers=handlers)
    data = _extract_json(raw)
    plain = False  # AI が文だけで答えた（その文を返事にする）
    if raw is not None and not isinstance(data, dict):
        # AI は答えたが、決まった形（JSON）ではなかった。文だけの答えはそのまま返事にし（state は変えない）、空や崩れた形のときは1回だけ形を直してもらう
        log.warning("ChatGPT API: 聞き取りの答えを JSON として読めませんでした: %r", raw[:300])
        if raw.strip() and "{" not in raw:
            data, plain = {"reply": raw.strip(), "state": state}, True
        else:
            again = items + ([{"role": "assistant", "content": raw}] if raw.strip() else []) + [{"role": "user", "content": "直前の答えを、指示どおりの JSON だけで返し直してください。"}]
            raw = _call_ai(system, again)
            data = _extract_json(raw)
            if raw is not None and not isinstance(data, dict):
                log.warning("ChatGPT API: 返し直してもらった答えも JSON として読めませんでした: %r", raw[:300])
                _LAST_ERROR["text"] = "AI の答えの形を読み取れませんでした"
    if not isinstance(data, dict):
        return None
    remaining = None if plain else max(0, _int_or(data.get("remaining"), 0))  # 文だけの返事では残りの質問数が分からない（画面は前の表示のまま）
    new_state = _clean_state(data.get("state") if isinstance(data.get("state"), dict) and data.get("state") else state, mask=False)
    if not new_state["title"]:
        new_state["title"] = state["title"]
    if state["steps"] and not plain:
        # 手順が入ったあとは、AI に業務名を変えさせない・手順をまとめて消させない（本人の答えを業務名と読み違えたり、最初から聞き直したりして、会話と流れ図が食い違うのを防ぐ）
        if state["title"] and not _RENAME_RX.search(answer):
            new_state["title"] = state["title"]
        if not new_state["steps"] and not _RESTART_RX.search(answer):
            new_state["steps"] = [dict(x) for x in state["steps"]]
    reply = str(data.get("reply") or "").strip()[:400]
    chips = _limit_chips([str(c).strip()[:40] for c in _as_list(data.get("chips")) if str(c).strip()], cfg)
    missing = [] if plain else [str(v).strip()[:80] for v in _as_list(data.get("missing")) if str(v).strip()][:10]
    done, asked, asking = _truthy(data.get("done")), list(state["asked"]), list(state["asking"]) if plain else []
    show, dropped = [], False  # show: 画面に出す似た業務の id。dropped: 出せる業務がないので、返事から似た業務の話を外した
    if not plain:
        show = similar_for(data.get("similar"), new_state, reply) if similar_for else []
        if similar_for and not show and _asks_similar(data.get("similar"), reply):
            reply, dropped = _drop_similar_talk(reply), True
            chips = [c for c in chips if not c.startswith(("同じ", "違う", "ちがう"))]
        asks = bool(re.search(r"[？?]", reply))
        # 必須要素がそろったかは、AI の申告（missing）だけに頼らず、手順の中身でも確かめる
        _settle_gaps(new_state["steps"], settled)  # AI が na を書き落としても、確かめ済みの要素は聞き直さない
        gaps = step_gaps(new_state["steps"], cfg, closing or done)
        if gaps:
            done = False
            own = bool(missing) and (asks or not dropped)  # AI が自分で足りない要素を聞いている
            if not missing:
                missing = [_gap_label(g) for g in gaps][:10]
            if show:
                pass  # 似た業務を確かめる返事は、置き換えない（足りない要素は次のターンで確かめる）
            elif own:
                # 番号の若い手順から。AI の質問は、どの要素を聞いたか分からないので回数には数えない（本人が「ない」と答えたら確かめ済みにする）
                asking = [f"{no}:{key}" for no, key, _kind, _name in gaps if no == gaps[0][0]]
            else:
                # AI は「足りない要素はない」として先へ進もうとしている。サーバーが、足りない要素を本人に確かめる
                lead = "" if _truthy(data.get("done")) else _lead_sentence(reply)
                question, chips = _gap_question(gaps[0], next(x for x in new_state["steps"] if x["no"] == gaps[0][0]), cfg)
                reply = lead + question
                asking = [f"{gaps[0][0]}:{gaps[0][1]}"]
                asked += asking  # サーバーが聞いた回数（同じ要素を聞くのは GAP_ASK_LIMIT 回まで）
        elif dropped and not asks and not done:
            reply, chips = reply + "次に何をしますか？", [cfg["chip_done"]]  # 似た業務の話を外したら、質問が残らなかった（手順が足りなければ、選択肢は下で外れる）
    new_state["asked"], new_state["asking"] = asked[-120:], asking
    if len(new_state["steps"]) < max(1, cfg["min_steps"]) or missing:
        # 「ここまで（手順はこれで全部）」は、完了に必要な数の手順があり、入っている手順の必須要素を確かめ終えてから出す
        reply, chips = _drop_done_chip(reply, chips, cfg["chip_done"])
    return {"reply": reply or "続けてください。", "chips": chips, "done": done, "remaining": remaining, "state": new_state,
            "missing": missing, "similar": show}


SIMILAR_CARDS = 2  # 聞き取りの画面に一度に出す、似た業務の数（AI が id で選んだとき。選ばなければ、いちばん近い1件）


def _similar_ids(value):
    """AI が similar に業務の id を入れてきたときの id（数字だけを、重複なしで）"""
    ids = []
    for v in _as_list(value):
        v = v.get("id") if isinstance(v, dict) else v
        if not isinstance(v, bool) and str(v).strip().isdecimal():
            ids.append(int(str(v).strip()))
    return list(dict.fromkeys(ids))[:5]


def _others_same_wp_first(rows, r):
    """道具（search_similar_tasks）の結果から、同じものを作っている別の人の業務の id を、同じ Gr・役割を先にして並べる"""
    own_wp = r.workplace.name if r.workplace else ""
    return [row["id"] for row in sorted((row for row in rows if not row["本人の業務"] and row.get("同じ成果物", True)), key=lambda row: row["Gr・役割"] != own_wp)]


_SIMILAR_TALK_RX = re.compile(r"流れ図の下|似た業務|同じ[^。？?！!\n]*(?:人|方)(?:が|も)|同じ(?:流れ|手順)|(?:手順|流れ)[はも]同じ")


def _asks_similar(asked, reply):
    """AI が似た業務（別の人の業務）について本人に確かめているか: similar を入れたか、入れ忘れても返事で「同じ…人がいます」と言っている"""
    return _truthy(asked) or ("同じ" in reply and bool(re.search(r"(人|方)(が|も)", reply)))


def _drop_similar_talk(reply):
    """返事から、似た業務の話（「同じものを作っている人がいます。流れ図の下に出した手順と同じ流れですか？」）の文を外す。画面に出せる似た業務がないときに使う"""
    return "".join(s for s in re.findall(r"[^。？?！!\n]+[。？?！!]*|\n", reply) if not _SIMILAR_TALK_RX.search(s)).strip()


def _similar_to_show(asked, found, state, reply, r):
    """聞き取りの画面に出す似た業務の id。出すのは、AI が similar を true にしたとき（入れ忘れても、返事で「同じ…人がいます」と確かめているとき）。
    found（道具で見つかった、同じものを作っている別の人の業務。新しい順・同じ Gr・役割が先）のいちばん近い1件を出す。まだ見つけていなければ、業務名とできるもので探す"""
    picked = [i for i in _similar_ids(asked) if i in found]
    if picked:
        return picked[:SIMILAR_CARDS]
    if not _asks_similar(asked, reply):
        return []
    if not found:
        query = " ".join(x for x in [state["title"], *state["outputs"]] if x)
        found = _others_same_wp_first(_search_similar_tasks({"query": query}, owner_id=r.id)["業務"], r) if query else []
    return found[:1]


def _similar_cards(task_ids):
    """聞き取りの画面に出す、似た業務（業務名・Gr・役割・できるもの・手順・流れ図）。だれでも見る画面なので、人の名前は置き換えたまま出す"""
    cards = []
    for tid in task_ids:
        t = db.session.get(Task, tid)
        if t is None:
            continue
        view = _clean_state({"steps": t.steps, "purpose": t.purpose or ""})
        own = _own_wp(t)
        cards.append({"id": t.id, "name": mask_person_names(t.name or ""), "workplace": own, "output": mask_person_names(t.output or ""),
                      "steps": [x["action"] for x in view["steps"]],
                      "diagram": build_steps_flow(view["steps"], own, view["purpose"], me_label=task_doer(t, with_name=False)).render() if view["steps"] else ""})
    return cards


def _limit_chips(chips, cfg):
    """選択肢は設定の「最多」の数まで。必ず入れる選択肢（分からない・特にない）と手順の終わりの選択肢は数えずに残す"""
    keep = set(_split_choices(cfg["unknown_chips"]))
    short = _done_word(cfg["chip_done"])
    out, n = [], 0
    for c in chips:
        if c in keep or c == cfg["chip_done"] or c.split("（")[0].strip() == short:
            out.append(c)
        elif n < cfg["chips_max"]:
            out.append(c)
            n += 1
    return out


STEP_GAP_KEYS = ("receive", "how", "to_use")  # 手順に入っているかをサーバーが確かめる要素（「だれが」は、書いていなければ本人）
_ASKED_RE = re.compile(r"^[0-9]{1,2}:(?:" + "|".join(STEP_GAP_KEYS) + r")$")


def step_gaps(steps, cfg, closing=False):
    """手順ごとの、まだ確かめていない必須要素。管理で確かめることにした要素のうち、手順に入っておらず、本人が「ない・分からない」とも答えていない（na にない）もの。
    1つの手順の1つの要素につき1件: (手順の番号, 要素, 何が足りないか, 名前)。
    closing は、本人が手順を言い終えたとき（「ここまで」と答えた・AI が確認に入ろうとしている）。このときだけ、最後の手順の行き先を確かめる"""
    on, gaps = cfg["elements"], []
    for i, x in enumerate(steps):
        no, na, recs = x["no"], set(x.get("na") or ()), step_receives(x)
        if on.get("receive", True) and "receive" not in na:
            bad = next((r for r in recs if not r["from"]), None)  # 受け取り元が分かっていて「何を」だけ空のものは、手順の文に書いてあるので止めない
            if not recs:
                if i == 0:  # 2番目からの手順は、受け取るものを言わなければ、前の手順の結果を使うものとする（聞かない）
                    gaps.append((no, "receive", "none", ""))
            elif bad:
                gaps.append((no, "receive", "from", bad["what"]))
        if on.get("how", True) and "how" not in na:
            row = next((r for r in recs if r["from"] and not is_step_ref(r["from"]) and not r["how"]), None)
            if row:
                gaps.append((no, "how", "from", row["from"]))
            elif x.get("to") and not x.get("how"):
                gaps.append((no, "how", "to", x["to"]))
        if on.get("to_use", True) and "to_use" not in na:
            if not (x.get("system") or x.get("output") or x.get("to")):
                # 入力先・できるもの・渡す相手のない手順（確認するだけ）: 途中の手順は次の手順に続く。最後の手順だけ、手順を言い終えたときに確かめる
                if closing and i == len(steps) - 1:
                    gaps.append((no, "to_use", "none", ""))
            elif x.get("to") and not x.get("use"):
                gaps.append((no, "to_use", "use", x["to"]))
    return gaps


def _gap_label(gap):
    no, key, kind, name = gap
    text = {("receive", "none"): "受け取るものと受け取り元", ("receive", "from"): f"「{name}」の受け取り元",
            ("how", "from"): f"{name}からの受け取り方", ("how", "to"): f"{name}への渡し方",
            ("to_use", "none"): "入力先・できるもの・渡す相手", ("to_use", "use"): f"{name}に渡したものの使いみち"}[(key, kind)]
    return mask_person_names(f"{_circled(no)}の{text}")


def _item_choices(cfg, key):
    """質問の項目に設定してある選択肢（{methods} は業務マップの区分の方法）"""
    item = next((x for x in cfg["items"] if x["key"] == key), None)
    out = []
    for c in _split_choices(item["chips"] if item else ""):
        out += _intake_methods() if c == "{methods}" else [c]
    return out


def _gap_question(gap, x, cfg):
    """サーバーが本人に確かめる質問と選択肢（AI が必須要素を確かめないまま、先へ進もうとしたとき）"""
    no, key, kind, name = gap
    n, act, extra = _circled(no), "『" + _plain_clip(x["action"], 30) + "』", []
    if (key, kind) == ("receive", "none"):
        q, extra = f"{n}{act}で使う情報は、どこから何を受け取りますか？", ["受け取るものはない"]
    elif (key, kind) == ("receive", "from"):
        q = f"{n}の「{name}」は、どこから（だれから）受け取りますか？"
    elif (key, kind) == ("how", "from"):
        q, extra = f"{n}で、{name}からはどうやって受け取りますか？", _item_choices(cfg, "sources")
    elif (key, kind) == ("how", "to"):
        q, extra = f"{n}で、{name}にはどうやって渡しますか？", _intake_methods()
    elif (key, kind) == ("to_use", "none"):
        q, extra = f"{n}{act}のあと、どこかに入力したり、誰かに渡したりしますか？", ["どちらもしない"]
    else:
        q = f"{n}で{name}に渡したものは、何に使われますか？"
    return mask_person_names(q), _limit_chips(list(dict.fromkeys(extra + _split_choices(cfg["unknown_chips"]))), cfg)


GAP_ASK_LIMIT = 2  # 1つの手順の1つの要素を本人に確かめる回数（これだけ聞いたら、分からないものとして先へ進む）
_NONE_ANSWER_RE = re.compile(r"(?:ない|なし|ません|不明|いいえ)(?:です|よ|ね)?[。．！!]?$")


def _is_none_answer(text, cfg):
    """本人の「ない」「しない」「特にない」「分からない」という答え（短い答えだけ）"""
    t = str(text or "").strip()
    return bool(t) and len(t) <= 20 and (t in _split_choices(cfg["unknown_chips"]) or bool(_NONE_ANSWER_RE.search(t)))


_DONE_ANSWER_RX = re.compile(r"以上|終わり|おわり|これで全部|これだけ|全部です")


def _is_done_answer(text, cfg):
    """本人の「ここまで」「以上」「終わり」という答え（手順を言い終えた。短い答えだけ）"""
    t = str(text or "").strip()
    return bool(t) and len(t) <= 30 and (_done_word(cfg["chip_done"]) in t or bool(_DONE_ANSWER_RX.search(t)))


def _settle_gaps(steps, keys):
    """確かめ済みにする必須要素（「手順の番号:要素」）を、その手順の na に入れる"""
    by_no = {x["no"]: x for x in steps}
    for k in keys:
        no, _sep, key = k.partition(":")
        x = by_no.get(int(no)) if no.isdigit() else None
        if x is not None:
            x["na"] = [e for e in STEP_GAP_KEYS if e == key or e in (x.get("na") or [])]


def _lead_sentence(reply):
    """AI の返事の最初の一言（「なるほど、〜ですね。」）。質問や長い文は使わない"""
    m = re.match(r"[^。？?！!\n]{1,60}。", reply)
    return m.group(0) if m else ""


def _drop_done_chip(reply, chips, chip_done):
    """「ここまで（手順はこれで全部）」をまだ出さないとき（手順が1つもない・必須要素を確かめ終えていない）に、選択肢と「全部なら『ここまで』を押して」の添え書きを外す"""
    short = _done_word(chip_done)
    chips = [c for c in chips if c != chip_done and c.split("（")[0].strip() != short]
    reply = re.sub(r"[^。？?！!\n]*[「『]" + re.escape(short) + r"[」』][^。？?！!\n]*押[^。？?！!\n]*[。！!]?", "", reply).strip()
    return reply, chips


def ai_finalize(state, messages, wish, candidates, shift="", handlers=None, current=None):
    cand = [{"業務名": t.name, "アウトプット": t.output or ""} for t in candidates[:40]]
    log_text = "\n".join(("AI: " if m.get("role") == "ai" else "本人: ") + str(m.get("text") or "") for m in messages[-40:])
    user_text = (
        "## 聞き取りの結果（state）\n" + json.dumps(state, ensure_ascii=False, indent=1)
        + "\n\n## 会話の記録\n" + (log_text or "（なし）")
        + "\n\n## 本人の希望\n" + (wish or "")
        + "\n\n## 勤務\n" + (shift or "不明")
        + ("\n\n## 登録済みの内容（再分析）\n" + json.dumps(current, ensure_ascii=False, indent=1) if current else "")
        + "\n\n## 関連候補の業務（related はこの中か、search_similar_tasks で見つかった業務から選ぶ）\n" + json.dumps(cand, ensure_ascii=False, indent=1)
    )
    data = _extract_json(_call_ai(_finalize_prompt(), user_text, tools=FINALIZE_TOOLS, handlers=handlers))
    return data if isinstance(data, dict) else None


# ----- 道具（aiagent_rag_bundle と同じ chat 形式の定義。Responses API で呼ぶときは平らな形に直す） -----
_SEARCH_SIMILAR_TOOL = {"type": "function", "function": {
    "name": "search_similar_tasks",
    "description": "登録済みの業務から、名前・成果物・手順が似ているものを探す。同じ業務の二重登録や、他の人が同じ成果物を作っている重複を見つける。",
    "parameters": {"type": "object", "properties": {"query": {"type": "string", "description": "業務名や成果物、キーワード"}}, "required": ["query"]}}}
INTAKE_TOOLS = [
    {"type": "function", "function": {
        "name": "person_history",
        "description": "いま検討している本人の情報。登録済みの業務（名前・月間時間・希望）、月次アンケートで挙げた業務名、勤務形態。聞き取りの最初に1回だけ呼ぶ。",
        "parameters": {"type": "object", "properties": {}}}},
    {"type": "function", "function": {
        "name": "list_known_systems",
        "description": "これまでの登録に出てきたシステム・ファイル・帳票・できるものの名前と件数。手順やできるものの名前を既存の呼び方にそろえる（名寄せ）ために使う。",
        "parameters": {"type": "object", "properties": {"keyword": {"type": "string", "description": "絞り込みの語（任意）"}}}}},
    _SEARCH_SIMILAR_TOOL,
    {"type": "function", "function": {
        "name": "check_duplicate",
        "description": "本人が同じ名前の業務をすでに登録していないか確かめる。",
        "parameters": {"type": "object", "properties": {"name": {"type": "string", "description": "業務名"}}, "required": ["name"]}}},
]
FINALIZE_TOOLS = [
    _SEARCH_SIMILAR_TOOL,
    {"type": "function", "function": {
        "name": "duplicate_outputs",
        "description": "同じできるもの（成果物）を複数の人が作っている組を返す。output を指定するとその成果物だけに絞る。",
        "parameters": {"type": "object", "properties": {"output": {"type": "string", "description": "成果物の名前（任意）"}}}}},
]


def _task_brief(t, steps=True):
    row = {
        "id": t.id, "業務名": t.name, "Gr・役割": t.workplace.name if t.workplace else "",
        "できるもの": t.output or "", "情報のもと": t.inputs_note or "・".join(t.inputs_list), "頻度": t.frequency or "",
        "月間時間": round_half_up((t.monthly_minutes or 0) / 60, 1), "希望": t.wish or "",
    }
    if steps:
        row["手順"] = [x.get("action", "") for x in t.steps][:4]
    return row


def _similar_tasks(query, exclude_id=None, limit=10):
    words = _content_words(query)
    nq = normalize_text(query)
    scored = []
    for t in Task.query.all():
        if exclude_id and t.id == exclude_id:
            continue
        tw = _content_words(t.name + " " + (t.output or "") + " " + " ".join(x.get("action", "") for x in t.steps))
        score = 2 * len(words & tw)
        nn = normalize_text(t.name)
        if nq and nn and (nq in nn or (len(nn) >= 3 and nn in nq)):
            score += 5
        if nq and nq == normalize_text(t.output):
            score += 5
        if score >= 2:
            scored.append((score, t))
    scored.sort(key=lambda x: -x[0])
    return [t for _, t in scored[:limit]]


def _search_similar_tasks(args, owner_id, exclude_id=None, about=""):
    """about は、いま扱っている業務の業務名・できるもの（「同じ成果物」の判定に、探した言葉と合わせて使う）"""
    q = str(args.get("query") or "").strip()
    if not q:
        raise ValueError("query を指定してください")
    mine = _word_kinds(q + " " + about)
    rows = [{**_task_brief(t), "本人の業務": t.respondent_id == owner_id, "同じ成果物": _same_deliverable(t, mine)} for t in _similar_tasks(q, exclude_id=exclude_id)]
    return {"query": q, "found": len(rows), "業務": rows,
            "note": "「本人の業務」が true で同じ業務名なら二重登録。false（別の人）で「同じ成果物」が true なら、同じものを作っている統合候補として伝える（名前は出さない）。"
                    "「同じ成果物」が false の業務は、手順の言葉が似ているだけなので、同じものを作っているとは言わない。"}


def intake_handlers(r, used=None, found=None, about=""):
    """聞き取りで AI が呼ぶ道具。used には呼んだ道具、found には search_similar_tasks で見つかった、同じものを作っている別の人の業務の id（画面に手順と流れを出すため）を控える。
    about は、いま聞き取っている業務の業務名・できるもの"""
    used = used if used is not None else set()
    found = found if found is not None else []
    def person_history(args):
        latest = monthly_for(r)
        monthly = None
        if latest is not None:
            monthly = {"月度": latest.period, "行っている業務": latest.answer("task_names"), "なくしたい業務": latest.answer("wants_tasks"),
                       "先月比": latest.answer("trend"), "減った理由": latest.answer("decreased_reason"), "増えた業務": latest.answer("new_tasks")}
        return {"Gr・役割": r.workplace.name if r.workplace else "", "勤務形態": r.work_pattern or "",
                "登録済みの業務": [_task_brief(t, steps=False) for t in r.tasks][:C.AI_TOOL_ROWS], "月次アンケート": monthly}

    def list_known_systems(args):
        kw = normalize_text(args.get("keyword") or "")
        counter = Counter()
        for t in Task.query.all():
            for x in t.steps:
                recs = step_receives(x)
                for rec in recs:
                    if rec["from"] and field_role(rec["from"])[0] != "line":
                        counter[(rec["from"], "取り出し元")] += 1
                for name in _names(x.get("system")):
                    if normalize_text(name) not in _receive_covers(recs) and field_role(name)[0] != "line" and not _is_destination(name, x.get("action")):
                        counter[(name, "取り出し元")] += 1
                if (x.get("output") or "").strip():
                    counter[(x["output"].strip(), "できるもの")] += 1
            for v in _names(t.inputs_note):
                counter[(v, "取り出し元")] += 1
            if (t.info_from or "").strip():
                counter[(t.info_from.strip(), "取り出し元")] += 1
            if (t.output or "").strip():
                counter[(t.output.strip(), "できるもの")] += 1
        rows = [{"名前": k, "種類": kind, "件数": n} for (k, kind), n in counter.most_common() if not kw or kw in normalize_text(k)]
        return {"候補": rows[:C.AI_TOOL_ROWS], "分類の選択肢": C.INPUT_SOURCES}

    def check_duplicate(args):
        name = normalize_text(args.get("name") or "")
        if not name:
            raise ValueError("name を指定してください")
        own = [t for t in r.tasks if normalize_text(t.name) == name]
        others = [t for t in Task.query.filter(Task.respondent_id != r.id).all() if normalize_text(t.name) == name]
        return {"二重登録": bool(own), "本人の登録済み": [_task_brief(t, steps=False) for t in own],
                "他の人の同名の業務": [_task_brief(t, steps=False) for t in others][:C.AI_TOOL_ROWS],
                "note": "二重登録が false のときは本人に何も伝えない（「二重登録ではありません」などと書かない）。他の人の同名の業務は二重登録ではない（統合候補。名前は出さない）。"}

    def search_similar(args):
        result = _search_similar_tasks(args, owner_id=r.id, about=about)
        ids = _others_same_wp_first(result["業務"], r)
        found.extend(ids)
        # 本人に確かめてよい業務を、名前で渡す（画面に出るのはこの業務。AI が、本人の登録済みの業務や、言葉が似ているだけの業務を「同じものを作っている人」と言わないように）
        result["本人に確かめる似た業務"] = [row["業務名"] for i in ids[:1] for row in result["業務"] if row["id"] == i]
        if result["本人に確かめる似た業務"]:
            result["note"] += "「本人に確かめる似た業務」について「同じ流れですか？」と確かめるときは、その業務名を添え、出力の similar を true にする（画面の流れ図の下に、その業務の手順と流れ図が出る）。"
        else:
            result["note"] += "本人に確かめる似た業務はない。似た業務がある・同じものを作っている人がいるとは言わず、similar は false のまま聞き取りを続ける。"
        return result

    def record(name, fn):
        def run(args):
            result = fn(args)
            used.add(name if name != "check_duplicate" else _duplicate_check_key(args.get("name")))
            return result
        return run

    return {
        "person_history": record("person_history", person_history), "list_known_systems": list_known_systems,
        "search_similar_tasks": search_similar, "check_duplicate": record("check_duplicate", check_duplicate),
    }


def _duplicate_check_key(name):
    return "check_duplicate:" + normalize_text(name or "")


def intake_tools_for(state):
    checked = set(state.get("checked") or [])
    title_key = _duplicate_check_key(state.get("title"))
    enabled = _intake_config()["tools"]
    out = []
    for t in INTAKE_TOOLS:
        name = t["function"]["name"]
        if not enabled.get(name, True):
            continue
        if name == "person_history" and name in checked:
            continue
        if name == "check_duplicate" and title_key in checked:
            continue
        out.append(t)
    return out


def finalize_handlers(task):
    def duplicate_outputs(args):
        key = name_key(args.get("output") or "")
        rows = []
        for grp in duplicate_output_groups():
            if key and name_key(grp["output"]) != key:
                continue
            rows.append({"できるもの": grp["output"], "件数": len(grp["tasks"]), "月間時間の合計": round_half_up(grp["minutes"] / 60, 1),
                         "業務": [_task_brief(t, steps=False) for t in grp["tasks"]][:10]})
        return {"同じできるものを複数人が作っている組": rows[:10]}

    return {"search_similar_tasks": lambda args: _search_similar_tasks(args, exclude_id=task.id, owner_id=task.respondent_id), "duplicate_outputs": duplicate_outputs}

# ----- 登録済みの業務を再分析に渡す形（AI に見せる内容・聞き取りの state） -----
def task_payload(task):
    return {
        "業務名": task.name,
        "目的": task.purpose or "",
        "アウトプット": task.output or "",
        "アウトプットの利用者": task.output_users_list + ([task.output_users_note] if task.output_users_note else []),
        "入力情報": task.inputs_list + ([task.inputs_note] if task.inputs_note else []),
        "前の業務": task.prev_task or "",
        "後の業務": task.next_task or "",
        "関わる人・部署": task.actors_list,
        "情報の受け取り元": task.info_from or "",
        "頻度": task.frequency or "",
        "1回あたり所要時間": task.duration or "",
        "担当人数": task.headcount or 1,
        "月間時間（分）": task.monthly_minutes or 0,
        "使用ツール": task.tools_list,
        "作業の性質": task.nature_list,
        "困りごと": task.pains_list + ([task.pains_note] if task.pains_note else []),
        "改善の希望": task.wish or "",
        "自分で改善": task.self_improve or C.SELF_IMPROVE_UNCHECKED,
        "勤務": task.shift or "",
        "手順（聞き取り）": [f"{x['no']}. {x['action']}" + (f"［{x['system']}］" if x.get("system") else "") + (f" → {x['output']}" if x.get("output") else "") for x in task.steps],
    }

def task_state(task):
    return _clean_state({
        "title": task.name, "steps": task.steps, "sources": _names(task.inputs_note), "outputs": _names(task.output), "recipients": _names(task.output_users_note),
        "purpose": "" if task.purpose_unknown else task.purpose, "frequency": task.frequency, "duration": task.duration, "shift": task.shift or None,
        "pains": _names(task.pains_note), "unknowns": task.ai_extra_dict.get("unknowns") or [],
    })

# ----- ルールベース（APIキーなしでも同じ形式で動く） -----
def rule_analyze(task, candidate_tasks):
    flags = []
    ecrs = {"eliminate": None, "combine": None, "rearrange": None, "simplify": None, "automation": None, "questions": []}
    pains = task.pains_list
    nature = task.nature_list
    inputs = task.inputs_list
    users = task.output_users_list

    if task.purpose_unknown or "何のためか分からない" in pains:
        flags += ["目的不明", "廃止候補"]
        ecrs["eliminate"] = "目的が不明です。アウトプットが実際に使われているかを利用者に確認し、使われていなければ廃止を検討してください。"
        ecrs["questions"].append("このアウトプットは誰が、どの判断に使っていますか？")
    if "分からない" in users:
        flags.append("廃止候補")
        ecrs["questions"].append("アウトプットの届け先と用途を確認してください。")
    if "同じ情報を何度も入力する" in pains:
        flags += ["重複入力候補", "統合候補"]
        ecrs["combine"] = "同じ情報を複数箇所に入力しています。入力を1回にまとめる、または上流のデータから自動で引き当てることを検討してください。"
    if "紙の帳票" in inputs or "人から聞く" in inputs:
        ecrs["rearrange"] = "紙や口頭で受け取った情報を転記しています。発生源（現場・システム）で直接入力する形に順序・担当を変えられないか検討してください。"
    if "手順が人によって違う" in pains:
        ecrs["simplify"] = "手順が人によって違います。手順を標準化し、入力項目や確認工程を最小限にしてください。"
    elif "確認・チェック" in nature and "ミスが起きやすい" in pains:
        ecrs["simplify"] = "確認工程でミスが起きやすい状態です。チェック項目を絞り、システムによる自動チェックに置き換えられないか検討してください。"
    if "判断を伴う" in nature:
        flags.append("判断業務")
    if "転記・コピー" in nature or "集計・グラフ作成" in nature or "データ取得" in nature:
        flags.append("自動化候補")
        tool = "Python または Power Query"
        if "Excel" in task.tools_list and "VBA・マクロ" not in task.tools_list:
            tool = "Excel VBA / Power Query"
        if "社内システム" in task.tools_list:
            tool = "RPA またはシステムのデータ出力機能"
        ecrs["automation"] = f"最適化後に残る転記・集計は {tool} での自動化が候補です。"
    missing = task.missing_required
    if missing:
        flags.append("要ヒアリング")
        ecrs["questions"].append(f"必須項目（{'・'.join(missing)}）を担当者と確認してください。")

    flags = list(dict.fromkeys(flags))
    related = [t.name for t in candidate_tasks[:5]]
    minutes = task.monthly_minutes or 0
    if minutes >= 600 or "廃止候補" in flags:
        priority = "高"
    elif minutes >= 120 or task.wants_change:
        priority = "中"
    else:
        priority = "低"
    if priority != "高" and flow_detail(task.steps) >= DETAIL_HIGH:  # 流れが具体的に書けている業務は、すぐ着手できるので 1 段上げる
        priority = "高" if priority == "中" else "中"

    summary = f"「{task.name}」は{task.frequency or '頻度不明'}の業務で、月間約 {fmt_num(minutes / 60, 1)} 時間。"
    if flags:
        summary += "検討ポイント: " + "・".join(flags) + "。"
    return {
        "related": related,
        "summary": summary,
        "ecrs": ecrs,
        "flags": flags,
        "priority": priority,
    }

def _apply_rule_analysis(task):
    result = rule_analyze(task, related_tasks_for(task, limit=40))
    result["source"] = "rules"
    task.apply_ai_result(result)

# ----- 次のアクション提案（AI） -----
ACTION_SYSTEM_PROMPT = """あなたは製造部の「PC定型業務ゼロ化プロジェクト」のデジタル改善チームを支援するアナリストです。
蓄積された業務登録データの集計を読み、次に取るべきアクションを提案してください。

観点:
1. 同じ情報の重複入力や同じアウトプットの重複作成 → 共通化・統合（ECRSの結合）
2. 目的不明・利用者不明の業務 → 廃止候補の確認（ECRSの排除）
3. 自主改善を希望する人の状況 → 伴走・育成の進め方の提案

出力は次の形式のJSON配列のみ（最大6件、重要な順）:
[{"kind": "ECRS 排除|ECRS 結合|案件|人材育成|回答促進", "title": "<30字以内>", "detail": "<80字以内。根拠の数字を含める>"}]
日本語で簡潔に。"""


def suggest_actions_ai(context):
    if not ai_enabled():
        return None
    try:
        text = _call_ai(ACTION_SYSTEM_PROMPT, json.dumps(context, ensure_ascii=False, indent=1))
    except Exception as e:
        log.exception("AI提案の生成に失敗: %s", e)
        return None
    items = _extract_json(text, "[]")
    if items is None:
        return None
    result = []
    for item in items:
        if not isinstance(item, dict) or not item.get("title"):
            continue
        result.append(
            {
                "kind": str(item.get("kind") or "提案"),
                "title": str(item.get("title")),
                "detail": str(item.get("detail") or ""),
                "generated_at": _ai_stamp(),
            }
        )
    return result[:6]

# ===== 初期データ・デモデータ =====
DEFAULT_WORKPLACES = ["製造1課", "製造2課", "組立課", "検査・品質保証課", "生産管理課", "設備保全課"]

DEFAULT_SETTINGS = {
    "project_name": "PC定型業務ゼロ化プロジェクト",
    "project_subtitle": "わずらわしい定型業務はすべて自動化しよう",
    "ai_suggestions": "[]",
    "board_show_names": "1",
    START_CAPACITY_KEY: str(START_CAPACITY_DEFAULT),
    "openai_api_url": "",
    "openai_api_key": "",
    "openai_model": "",
}

OLD_SUBTITLES = ("定型作業・判断する業務を自動化しよう",)  # 前の既定のサブタイトル


def seed_masters():
    changed = False
    if Workplace.query.count() == 0:
        for i, name in enumerate(DEFAULT_WORKPLACES):
            db.session.add(Workplace(name=name, sort=i))
        changed = True
    for key, value in DEFAULT_SETTINGS.items():
        if db.session.get(Setting, key) is None:
            db.session.add(Setting(key=key, value=value))
            changed = True
    sub = db.session.get(Setting, "project_subtitle")
    if sub is not None and sub.value in OLD_SUBTITLES:  # 前の既定のままなら、いまの既定に（管理で変えたものはそのまま）
        sub.value = DEFAULT_SETTINGS["project_subtitle"]
        changed = True
    if changed:
        db.session.commit()


def _core_copy(q):
    item = dict(q, options=list(q.get("options", [])))
    if q.get("depends"):
        item["depends"] = dict(q["depends"])
    return item

def _core_in_order(qs):
    core_order = [q["key"] for q in C.MONTHLY_CORE_QUESTIONS]
    slots = [i for i, q in enumerate(qs) if q.get("key") in core_order]
    core_sorted = sorted((qs[i] for i in slots), key=lambda q: core_order.index(q["key"]))
    qs = list(qs)
    for i, q in zip(slots, core_sorted):
        qs[i] = q
    return qs


# ----- デモデータ -----
DEMO_RESPONDENTS = [
    ("田中 一郎", "製造1課"),
    ("佐藤 花子", "製造1課"),
    ("鈴木 健", "製造2課"),
    ("高橋 美咲", "組立課"),
    ("伊藤 大輔", "検査・品質保証課"),
    ("渡辺 由美", "生産管理課"),
    ("山本 剛", "設備保全課"),
    ("中村 翔太", "製造2課"),
]

def _ds(action, system="", output="", who="", recv=(), to="", how="", use=""):
    return {"action": action, "who": who, "receive": [{"from": f, "what": w, "how": h} for f, w, h in recv], "system": system,
            "output": output, "to": to, "how": how, "use": use}

def _demo_shift(i):
    """デモの人の勤務形態と班（奇数番目は交代勤務で、班を順に割り当てる）"""
    return ("交代勤務", C.SHIFT_TEAMS[(i // 2) % len(C.SHIFT_TEAMS)]) if i % 2 else ("普通勤務", "")

DEMO_TASKS = [
    dict(name="日報の実績をExcelの集計表に転記する", who="田中 一郎", purpose="日次の生産実績を職場の朝会で確認するため", output="日次実績集計表（Excel）",
         sources=["紙の日報"], freq="毎日", dur="15〜30分", head=2, wish="減らしたい", self=True, prev="各ラインの日報記入", next="週報の作成",
         pains=["時間がかかる", "日報の数字を日次表・週報・月報に3回入れている"],
         steps=[_ds("各ラインから手書きの日報を集める", recv=[("各ラインのリーダー", "手書きの日報（前日の生産実績）", "手渡し")]),
                _ds("日報の数字を日次実績集計表に転記する", "Excel（日次実績集計表）"),
                _ds("不良件数と稼働時間を手で集計する", "Excel（日次実績集計表）", "日次実績集計表（Excel）"),
                _ds("朝会用に印刷して課長に渡す", output="印刷した集計表", to="課長", how="手渡し", use="朝会で前日の生産状況を確認するため")]),
    dict(name="週報の作成", who="田中 一郎", purpose="週次の生産状況を課長に報告するため", output="週報（Excel）",
         sources=["日次実績集計表（Excel）"], freq="毎週", dur="30分〜1時間", head=1, wish="減らしたい", self=False, prev="日次実績集計表の転記", next="月報の作成",
         pains=["前週の数字を集めるのに時間がかかる"],
         steps=[_ds("日次実績集計表から1週間分の数字を週報に転記する", "Excel（週報）", recv=[("日次実績集計表（Excel）", "1週間分の生産数", "共有フォルダ")]),
                _ds("前週比のコメントを書く", "Excel（週報）", "週報（Excel）"),
                _ds("課長にメールで送る", to="課長", how="メール", use="週次の生産状況を把握するため")]),
    dict(name="残業予定表の提出", who="田中 一郎", purpose="翌日の残業人員を総務に伝えるため", output="残業予定表（Excel）",
         sources=["各ラインリーダー（口頭）"], freq="毎日", dur="15分未満", head=1, wish="減らしたい", self=False, prev="", next="",
         pains=["夕方に急ぎで集めることが多い"],
         steps=[_ds("各ラインリーダーに翌日の残業予定を聞く", recv=[("Aラインの木村さん", "翌日の残業予定", "口頭"), ("Bラインの吉川さん", "翌日の残業予定", "PHS")]),
                _ds("残業予定表に人数と時間を入力する", "Excel（残業予定表）", "残業予定表（Excel）"),
                _ds("総務にメールで送る", to="総務", how="メール", use="翌日の残業食と送迎バスを手配するため")]),
    dict(name="生産実績の月報作成", who="佐藤 花子", purpose="月次の生産実績・稼働率を部長会議に報告するため", output="月報（Excel）",
         sources=["生産管理システム", "週報（Excel）"], freq="毎月", dur="2時間以上", head=1, wish="減らしたい", self=True, prev="週報の作成", next="部長会議",
         pains=["数字が多くて時間がかかる", "集計のミスが起きやすい"],
         steps=[_ds("生産管理システムから月間の生産実績をダウンロードする", output="実績データ（CSV）", recv=[("生産管理システム", "月間の生産実績", "システムで見る")]),
                _ds("週報4週分の数字と合わせて稼働率を集計する", "Excel（月報集計表）", "月報集計表", recv=[("週報（Excel）", "4週分の生産数", "共有フォルダ")]),
                _ds("グラフを付けて月報にまとめる", "Excel（月報）", "月報（Excel）"),
                _ds("部長と生産管理課にメールで送る", to="部長、生産管理課", how="メール", use="部長会議で月次の生産実績を報告するため")]),
    dict(name="不良品発生報告のメール配信", who="佐藤 花子", purpose="不良発生を関係部署に共有するため", output="不良報告メール",
         sources=["検査員の不良報告書（紙）"], freq="週に数回", dur="15〜30分", head=1, wish="なくしたい", self=True, prev="品質システムへの不良登録", next="",
         pains=["品質システムに入力した内容と同じことをメールにも書いている"],
         steps=[_ds("検査員から紙の不良報告書を受け取る", recv=[("検査員の森さん", "不良報告書（紙）", "手渡し")]),
                _ds("不良の内容を不良報告メールに書き写す", output="不良報告メール"),
                _ds("生産管理課と課長にメールで送る", to="生産管理課、課長", how="メール", use="不良の発生を共有して手配を調整するため")]),
    dict(name="出勤簿の集計", who="佐藤 花子", purpose="月次の勤怠を総務に提出するため", output="勤怠集計表",
         sources=["紙の出勤簿"], freq="毎月", dur="1〜2時間", head=1, wish="減らしたい", self=True, prev="", next="総務での給与計算",
         pains=["人数が多く時間がかかる", "写し間違いが起きやすい"],
         steps=[_ds("紙の出勤簿を全員分回収する", recv=[("課内の作業者", "紙の出勤簿", "手渡し")]),
                _ds("出勤日数と残業時間をExcelに転記する", "Excel（勤怠集計表）"),
                _ds("月の合計を集計する", "Excel（勤怠集計表）", "勤怠集計表"),
                _ds("総務の井上さんに提出する", to="総務の井上さん", how="社内便", use="給与計算に使うため")]),
    dict(name="安全パトロール結果の入力", who="佐藤 花子", purpose="パトロール指摘事項を記録し是正を管理するため", output="指摘事項台帳",
         sources=["紙のチェックシート"], freq="毎週", dur="15〜30分", head=1, wish="減らしたい", self=False, prev="安全パトロール", next="是正確認",
         pains=["特にない"],
         steps=[_ds("パトロールの指摘を書いたチェックシートを受け取る", recv=[("安全担当", "指摘を書いたチェックシート（紙）", "手渡し")]),
                _ds("指摘事項台帳に指摘と担当を入力する", "Excel（指摘事項台帳）", "指摘事項台帳"),
                _ds("是正が済んだ項目を更新する", "Excel（指摘事項台帳）"),
                _ds("課長と職場のみんなに知らせる", to="課長、職場内", how="共有フォルダ", use="指摘の是正状況を確かめるため")]),
    dict(name="段取り替え時間の記録と集計", who="鈴木 健", purpose="段取り時間の推移を把握し、生産性の改善テーマを決めるため", output="段取り時間推移グラフ",
         sources=["紙の記録用紙"], freq="毎日", dur="15〜30分", head=1, wish="減らしたい", self=True, prev="段取り替え作業", next="改善会議",
         pains=["毎日の入力と集計に時間がかかる"],
         steps=[_ds("段取り替えの開始と終了の時刻を記録用紙に書く", "紙の記録用紙", "記録用紙", who="各設備のオペレーター"),
                _ds("記録用紙の時刻をExcelの段取り時間表に入力する", "Excel（段取り時間表）", "段取り時間表", recv=[("記録用紙", "段取りの開始・終了時刻", "紙で届く")]),
                _ds("段取り工数の推移グラフを更新する", "Excel（段取り時間表）", "段取り時間推移グラフ"),
                _ds("改善会議で課長に見せる", to="課長", how="会議", use="段取り改善のテーマを決めるため")]),
    dict(name="設備日常点検表のファイリング確認", who="鈴木 健", purpose="点検漏れがないか確認するため", output="点検実施チェック表",
         sources=["紙の日常点検表"], freq="毎日", dur="15分未満", head=1, wish="まずは相談したい", self=False, prev="日常点検", next="",
         pains=["特にない"],
         steps=[_ds("各設備の日常点検表を集める", recv=[("各設備のオペレーター", "日常点検表（紙）", "手渡し")]),
                _ds("点検漏れがないか見比べて確認する"),
                _ds("点検実施チェック表に済の印を付ける", "Excel（点検実施チェック表）", "点検実施チェック表"),
                _ds("点検漏れがあれば班長の石井さんに伝える", to="班長の石井さん", how="口頭", use="点検漏れをその日のうちに直すため")]),
    dict(name="原材料の払出し依頼票の作成", who="鈴木 健", purpose="翌日分の材料を倉庫に依頼するため", output="払出し依頼票",
         sources=["週次生産計画表（Excel）", "生産管理システム"], freq="毎日", dur="15〜30分", head=2, wish="なくしたい", self=True, prev="週次生産計画の受領", next="倉庫での払出し",
         pains=["生産計画の数字を手で入れ直している"],
         steps=[_ds("週次生産計画表から翌日分の品番と数量を確認する", recv=[("週次生産計画表", "翌日分の品番と数量", "メールで届く")]),
                _ds("生産管理システムで品番ごとの材料を調べる", recv=[("生産管理システム", "品番ごとの材料", "システムで見る")]),
                _ds("払出し依頼票に品番と数量を入力して印刷する", "Excel（払出し依頼票）", "払出し依頼票"),
                _ds("倉庫に持っていく", to="倉庫", how="手渡し", use="翌日分の材料を払い出すため")]),
    dict(name="課内会議資料の作成", who="中村 翔太", purpose="週次の課内会議で実績と課題を共有するため", output="会議資料（PowerPoint）",
         sources=["週報（Excel）"], freq="毎週", dur="1〜2時間", head=1, wish="減らしたい", self=False, prev="週報の作成", next="課内会議",
         pains=["資料づくりに時間がかかる"],
         steps=[_ds("週報から実績の数字を拾う", recv=[("週報（Excel）", "実績の数字", "共有フォルダ")]),
                _ds("実績のグラフをExcelで作る", "Excel（実績グラフ）", "実績グラフ"),
                _ds("課題とあわせて会議資料にまとめる", "PowerPoint（会議資料）", "会議資料（PowerPoint）"),
                _ds("課内会議で全員に配る", to="課内メンバー", how="会議", use="週の実績と課題を共有するため")]),
    dict(name="生産性指標の報告（部へ）", who="中村 翔太", purpose="部の生産性会議に課の指標を提出するため", output="生産性指標シート",
         sources=["月報（Excel）"], freq="毎月", dur="30分〜1時間", head=1, wish="なくしたい", self=False, prev="月報の作成", next="部の生産性会議",
         pains=["月報と同じ数字を別のフォーマットに入れ直している"],
         steps=[_ds("月報から課の数字を拾う", recv=[("月報（Excel）", "課の生産数・稼働率", "メールで届く")]),
                _ds("部の生産性指標シートに入れ直す", "Excel（生産性指標シート）", "生産性指標シート"),
                _ds("部長にメールで提出する", to="部長", how="メール", use="部の生産性会議で課の指標を比べるため")]),
    dict(name="組立実績の日次入力（生産管理システム）", who="高橋 美咲", purpose="進捗管理と在庫引き落としのため", output="システム上の実績データ",
         sources=["紙の実績票"], freq="毎日", dur="30分〜1時間", head=1, wish="減らしたい", self=True, prev="組立作業の日報記入", next="生産管理課の進捗確認",
         pains=["手書きの数字が読みにくく時間がかかる", "入力ミスが起きやすい"],
         steps=[_ds("組立作業者の手書き実績票を回収する", recv=[("組立作業者", "実績票（組立数・不良数）", "手渡し")]),
                _ds("生産管理システムに品番ごとの実績を入力する", "生産管理システム", "システム上の実績データ", to="生産管理課", use="進捗を確認し在庫を引き落とすため"),
                _ds("入力後に紙の実績票をファイリングする")]),
    dict(name="外注先への納期確認メール", who="高橋 美咲", purpose="外注部品の納期遅れを早めに把握するため", output="納期回答一覧",
         sources=["発注一覧（Excel）", "外注先からの回答メール"], freq="週に数回", dur="30分〜1時間", head=1, wish="減らしたい", self=True, prev="発注", next="組立計画の調整",
         pains=["急ぎの問い合わせで割り込まれる", "人によって聞き方が違う"],
         steps=[_ds("発注一覧から納期が近い部品を探す", recv=[("発注一覧（Excel）", "納期が近い部品", "共有フォルダ")]),
                _ds("外注先に納期確認のメールを送る", to="外注先", how="メール", use="納期を回答してもらうため"),
                _ds("届いた回答を納期回答一覧に入力する", "Excel（納期回答一覧）", "納期回答一覧", recv=[("外注先", "納期の回答", "メールで届く")]),
                _ds("遅れそうな部品を班長に伝える", to="班長", how="口頭", use="組立計画を調整するため")]),
    dict(name="作業手順書の改訂管理台帳の更新", who="高橋 美咲", purpose="手順書の版数を管理するため", output="改訂管理台帳",
         sources=["手順書を改訂した人（口頭）"], freq="不定期", dur="15〜30分", head=1, wish="なくしたい", self=False, prev="手順書の改訂", next="",
         pains=["文書管理システムでも版数が分かるので二重管理になっている"],
         steps=[_ds("手順書を改訂した人から改訂の内容を聞く", recv=[("手順書を改訂した人", "改訂の内容", "口頭")]),
                _ds("改訂管理台帳に版数と改訂日を入力する", "Excel（改訂管理台帳）", "改訂管理台帳"),
                _ds("職場のみんなに改訂を知らせる", to="職場内", how="掲示", use="新しい版の手順書で作業するため")]),
    dict(name="日次実績のグラフ更新（掲示用）", who="高橋 美咲", purpose="", output="掲示板の実績グラフ",
         sources=["日次実績表"], freq="毎日", dur="15分未満", head=1, wish="まずは相談したい", self=False, prev="日次実績集計表", next="",
         pains=["前任者から引き継いだが、誰が見ているか分からない"], unknowns=["誰が見ているか（渡す相手・使いみち）"],
         steps=[_ds("日次実績表から前日の出来高を写す", recv=[("日次実績表", "前日の出来高", "共有フォルダ")]),
                _ds("掲示用の実績グラフをExcelで更新して印刷する", output="掲示板の実績グラフ"),
                _ds("掲示板に貼り出す", how="掲示")]),
    dict(name="検査成績書の作成", who="伊藤 大輔", purpose="出荷時に顧客へ品質を証明するため", output="検査成績書（PDF）",
         sources=["品質システム"], recipients=["顧客"], freq="毎日", dur="30分〜1時間", head=2, wish="減らしたい", self=True, prev="出荷検査", next="出荷",
         pains=["測定値が多くて時間がかかる", "写し間違いが起きやすい"],
         steps=[_ds("品質システムから出荷ロットの検査データを出力する", output="検査データ（CSV）", recv=[("品質システム", "出荷ロットの検査データ", "システムで見る")]),
                _ds("成績書の様式に測定値を転記する", "Excel（検査成績書の様式）"),
                _ds("主任の村上さんが内容を確認する", who="主任の村上さん"),
                _ds("PDFにして営業にメールで送る", output="検査成績書（PDF）", to="営業", how="メール", use="出荷時に顧客へ品質を証明するため")]),
    dict(name="不良データの集計とパレート図作成", who="伊藤 大輔", purpose="月次品質会議で重点不良を決めるため", output="不良パレート図",
         sources=["品質システム"], freq="毎月", dur="1〜2時間", head=1, wish="減らしたい", self=True, prev="不良登録", next="品質会議",
         pains=["グラフを作るのに時間がかかる"],
         steps=[_ds("品質システムから1か月分の不良データをダウンロードする", output="不良データ（CSV）", recv=[("品質システム", "1か月分の不良データ", "システムで見る")]),
                _ds("不良項目ごとに件数を集計する", "Excel（不良集計表）", "不良集計表"),
                _ds("パレート図を作る", "Excel（不良集計表）", "不良パレート図"),
                _ds("品質会議で課長と製造各課に見せる", to="課長、製造各課", how="会議", use="重点的に対策する不良を決めるため")]),
    dict(name="測定器の校正期限チェック", who="伊藤 大輔", purpose="校正切れの測定器を使わないため", output="校正期限一覧",
         sources=["校正台帳（Excel）"], freq="毎週", dur="15分未満", head=1, wish="減らしたい", self=True, prev="", next="校正依頼",
         pains=["特にない"],
         steps=[_ds("校正台帳から期限が近い測定器を探す", recv=[("校正台帳（Excel）", "期限が近い測定器", "共有フォルダ")]),
                _ds("校正期限一覧にまとめる", "Excel（校正期限一覧）", "校正期限一覧"),
                _ds("各職場に期限が近いことをメールで知らせる", to="各職場", how="メール", use="校正に出す測定器を準備するため")]),
    dict(name="クレーム対応の進捗報告", who="伊藤 大輔", purpose="顧客クレームの対応状況を上司・営業に共有するため", output="進捗報告メール",
         sources=["顧客からのクレームメール", "担当者からの聞き取り"], freq="週に数回", dur="15〜30分", head=1, wish="減らしたい", self=False, prev="クレーム受付", next="顧客への回答",
         pains=["急ぎの問い合わせで作業が中断する"],
         steps=[_ds("顧客からのクレームメールで内容を確かめる", recv=[("顧客", "クレームの内容", "メールで届く")]),
                _ds("担当の小川さんから対応の状況を聞く", recv=[("担当の小川さん", "対応の状況", "口頭")]),
                _ds("クレーム管理表を更新する", "Excel（クレーム管理表）", "クレーム管理表"),
                _ds("進捗報告メールを書いて課長と営業に送る", output="進捗報告メール", to="課長、営業", how="メール", use="顧客への回答を準備するため")]),
    dict(name="週次生産計画の作成と配布", who="渡辺 由美", purpose="各課に翌週の生産順序を指示するため", output="週次生産計画表",
         sources=["受注一覧（Excel）", "生産管理システム"], freq="毎週", dur="2時間以上", head=1, wish="減らしたい", self=False, prev="受注一覧の更新", next="各課の段取り・材料手配",
         pains=["計画の作成に時間がかかる", "急な変更で割り込まれる"],
         steps=[_ds("受注一覧から翌週分の受注を抜き出す", recv=[("受注一覧（Excel）", "翌週分の受注", "共有フォルダ")]),
                _ds("生産管理システムで在庫と設備の空きを確認する", recv=[("生産管理システム", "在庫と設備の空き", "システムで見る")]),
                _ds("生産順序を決めて週次生産計画表を作る", "Excel（週次生産計画表）", "週次生産計画表"),
                _ds("課長が計画を確認する", who="課長"),
                _ds("製造各課にメールで配布する", to="製造各課", how="メール", use="翌週の段取りと材料を手配するため")]),
    dict(name="受注情報のExcel転記", who="渡辺 由美", purpose="営業からの受注を計画表に反映するため", output="受注一覧（Excel）",
         sources=["営業からの受注メール"], recipients=["生産管理課の計画担当"], freq="毎日", dur="30分〜1時間", head=1, wish="減らしたい", self=False, prev="営業の受注入力", next="週次生産計画の作成",
         pains=["営業が販売システムに入れた情報を、メールで受けて転記している", "入力ミスが起きやすい"],
         steps=[_ds("営業から届いた受注メールを開く", recv=[("営業", "受注の内容（品番・数量・納期）", "メールで届く")]),
                _ds("品番・数量・納期を受注一覧に転記する", "Excel（受注一覧）", "受注一覧（Excel）")]),
    dict(name="在庫報告書の作成", who="渡辺 由美", purpose="月末在庫を経理に報告するため", output="在庫報告書",
         sources=["生産管理システム"], freq="毎月", dur="1〜2時間", head=1, wish="減らしたい", self=False, prev="月末棚卸", next="経理の決算処理",
         pains=["月末に作業が集中して時間がかかる"],
         steps=[_ds("生産管理システムから月末の在庫データを出力する", output="在庫データ（CSV）", recv=[("生産管理システム", "月末の在庫データ", "システムで見る")]),
                _ds("品目別に在庫金額を集計する", "Excel（在庫報告書）"),
                _ds("在庫報告書にまとめて経理に提出する", output="在庫報告書", to="経理", how="メール", use="月末の決算処理に使うため")]),
    dict(name="設備故障記録の台帳入力", who="山本 剛", purpose="故障履歴を残し予防保全に活かすため", output="故障履歴台帳",
         sources=["オペレーターからの故障連絡（口頭）"], freq="週に数回", dur="15〜30分", head=1, wish="減らしたい", self=True, prev="故障対応", next="月次保全報告書の作成",
         pains=["人によって書き方が違う"],
         steps=[_ds("オペレーターの青木さんから故障の連絡を受ける", recv=[("オペレーターの青木さん", "故障の内容", "PHS")]),
                _ds("修理の内容を作業メモに書く", "紙の作業メモ", "作業メモ"),
                _ds("作業メモを見て故障履歴台帳に入力する", "Excel（故障履歴台帳）", "故障履歴台帳"),
                _ds("台帳を課長と共有する", to="課長", how="共有フォルダ", use="故障の傾向をつかみ予防保全を計画するため")]),
    dict(name="保全部品の発注依頼書作成", who="山本 剛", purpose="部品を購買に発注してもらうため", output="発注依頼書",
         sources=["保全担当からの聞き取り", "部品台帳（Excel）"], freq="週に数回", dur="15〜30分", head=1, wish="減らしたい", self=False, prev="故障対応・点検", next="購買での発注",
         pains=["部品台帳と同じ内容を発注依頼書に書き写している"],
         steps=[_ds("保全担当の西村さんから必要な部品を聞く", recv=[("保全担当の西村さん", "必要な部品", "口頭")]),
                _ds("部品台帳で品番と価格を調べる", recv=[("部品台帳（Excel）", "品番と価格", "共有フォルダ")]),
                _ds("発注依頼書に品番・数量を書き写す", "Excel（発注依頼書）", "発注依頼書"),
                _ds("購買にメールで送る", to="購買", how="メール", use="部品を発注するため")]),
    dict(name="月次保全報告書の作成", who="山本 剛", purpose="設備稼働率と故障件数を部長に報告するため", output="月次保全報告書",
         sources=["故障履歴台帳（Excel）"], freq="毎月", dur="1〜2時間", head=1, wish="減らしたい", self=True, prev="故障履歴台帳の入力", next="部長への報告",
         pains=["グラフ作りに時間がかかる"],
         steps=[_ds("故障履歴台帳から1か月分の故障件数を数える", recv=[("故障履歴台帳（Excel）", "1か月分の故障件数", "共有フォルダ")]),
                _ds("設備稼働率を計算してグラフにする", "Excel（月次保全報告書）"),
                _ds("月次保全報告書にまとめて部長に提出する", output="月次保全報告書", to="部長", how="メール", use="設備稼働率と故障件数を部の会議で報告するため")]),
]
DEMO_WRITTEN_LINKS = [("日報の実績をExcelの集計表に転記する", "週報の作成"), ("受注情報のExcel転記", "週次生産計画の作成と配布")]

DEMO_PROGRESS = {
    "日報の実績をExcelの集計表に転記する": dict(status="対応中", stage="spec", steps_done="1|2", decision="自動化", assignment="自主改善", assignee="田中 一郎", verified=True, verified_by="推進メンバー",
                                        progress_note="朝会で使う指標を2つに絞り込み中。次は日次表から週報を自動で作る仕様を決めます",
                                        ecrs_eliminate="朝会で使う指標は出来高と不良数のみ。他の項目は転記不要", ecrs_combine="週報と同じ数字なので週報を日次表から自動生成する"),
    "不良品発生報告のメール配信": dict(status="完了", stage="done", steps_done="1|2|3", decision="廃止", assignment="自主改善", assignee="佐藤 花子", verified=True, verified_by="推進メンバー",
                              after_minutes=0.0, result_note="品質システムの登録通知メールで代替できることを確認し、手作業のメール作成を廃止した。",
                              progress_note="品質システムの通知メールで代替し、手作業のメール作成をなくしました",
                              ecrs_eliminate="品質システムの通知機能で関係部署に自動通知できる"),
    "出勤簿の集計": dict(status="完了", stage="done", steps_done="1|2|3|4", decision="自動化", assignment="改善チーム主導", assignee="デジタル改善チーム", verified=True, verified_by="推進メンバー",
                  after_minutes=10.0, result_note="紙の出勤簿を勤怠システムのCSV取込に変更し、Excelマクロで集計表を自動作成。確認のみ残った。",
                  progress_note="勤怠システムのCSV取込とマクロで自動集計。確認作業だけ残りました",
                  ecrs_rearrange="発生源（勤怠システム）から直接データを取る", ecrs_simplify="集計項目を総務が必要とする5項目に絞った"),
    "受注情報のExcel転記": dict(status="対応中", stage="build", steps_done="1|2|3", decision="統合", assignment="改善チーム主導", assignee="デジタル改善チーム", verified=True, verified_by="推進メンバー",
                        progress_note="販売システムからのCSV取込ツールを作成中。11月中旬に試行予定",
                        ecrs_combine="営業の販売システムから受注データをCSVで取得し、転記をなくす", ecrs_rearrange="営業側の入力時点で計画表に必要な項目を揃える"),
    "原材料の払出し依頼票の作成": dict(status="対応中", stage="request", steps_done="1", verified=True, verified_by="推進メンバー",
                            progress_note="倉庫・生産管理課と「依頼票を何に使っているか」をヒアリング中"),
    "検査成績書の作成": dict(status="対応中", stage="test", steps_done="1|2|3|4", decision="自動化", assignment="改善チーム主導", assignee="デジタル改善チーム", verified=True, verified_by="推進メンバー",
                     progress_note="品質システムから成績書を自動出力する仕組みを11月分の検査データでテスト中",
                     ecrs_simplify="成績書の様式を顧客要求の項目だけに絞った"),
    "週次生産計画の作成と配布": dict(status="対応中", stage="check", steps_done="1|2|3|4", decision="簡素化", assignment="自主改善", assignee="渡辺 由美", verified=True, verified_by="推進メンバー",
                         progress_note="新しい計画表で2週間運用し、各課リーダーに使い勝手を確認中",
                         ecrs_simplify="配布先ごとに作っていた3種類の計画表を1枚に統一"),
    "組立実績の日次入力（生産管理システム）": dict(status="保留", stage="spec", steps_done="1|2", assignment="改善チーム主導", assignee="デジタル改善チーム", verified=True, verified_by="推進メンバー",
                                  progress_note="生産管理システムの更新（12月）を待って再開します"),
}


def _seed_stage_history(task, now):
    idx = task.stage_index
    task.stage_at = task.created_at
    if idx == 0:
        return
    created = task.created_at or now
    total = max((now - created).total_seconds() - 86400, 3600.0 * idx)
    for i in range(1, idx + 1):
        at = created + timedelta(seconds=total * i / idx)
        task.stage_logs.append(StageLog(stage=C.STAGE_KEYS[i], at=at, by=task.assignee or ""))
        task.stage_at = at
    if task.stage_key == "done":
        task.completed_at = task.stage_at

DEMO_FLOWS = {
    "日報の実績をExcelの集計表に転記する": dict(actors="各ラインのリーダー、課長", info_from="各ラインのリーダー"),
    "週報の作成": dict(actors="課長", info_from="日次実績集計表（Excel）"),
    "残業予定表の提出": dict(actors="Aラインの木村さん、Bラインの吉川さん、総務", info_from="Aラインの木村さん、Bラインの吉川さん"),
    "生産実績の月報作成": dict(actors="部長、生産管理課", info_from="生産管理システム、週報（Excel）"),
    "不良品発生報告のメール配信": dict(actors="検査員の森さん、生産管理課、課長", info_from="検査員の森さん"),
    "出勤簿の集計": dict(actors="課内の作業者、総務の井上さん", info_from="課内の作業者"),
    "原材料の払出し依頼票の作成": dict(actors="倉庫、生産管理課", info_from="週次生産計画表、生産管理システム"),
    "課内会議資料の作成": dict(actors="課内メンバー", info_from="週報（Excel）"),
    "生産性指標の報告（部へ）": dict(actors="部長", info_from="月報（Excel）"),
    "組立実績の日次入力（生産管理システム）": dict(actors="組立作業者、生産管理課", info_from="組立作業者"),
    "外注先への納期確認メール": dict(actors="外注先、班長", info_from="発注一覧（Excel）、外注先"),
    "検査成績書の作成": dict(actors="主任の村上さん、営業、顧客", info_from="品質システム"),
    "不良データの集計とパレート図作成": dict(actors="課長、製造各課", info_from="品質システム"),
    "測定器の校正期限チェック": dict(actors="各職場、校正業者", info_from="校正台帳（Excel）"),
    "クレーム対応の進捗報告": dict(actors="担当の小川さん、課長、営業", info_from="顧客、担当の小川さん"),
    "週次生産計画の作成と配布": dict(actors="課長、製造各課", info_from="受注一覧（Excel）、生産管理システム"),
    "受注情報のExcel転記": dict(actors="営業", info_from="営業"),
    "設備故障記録の台帳入力": dict(actors="オペレーターの青木さん、課長", info_from="オペレーターの青木さん"),
    "保全部品の発注依頼書作成": dict(actors="保全担当の西村さん、購買", info_from="保全担当の西村さん、部品台帳（Excel）"),
    "月次保全報告書の作成": dict(actors="部長", info_from="故障履歴台帳（Excel）"),
}

DEMO_INTAKE = {
    "日報の実績をExcelの集計表に転記する": [
        {"role": "ai", "text": "「日報の実績をExcelの集計表に転記する」ですね。最初に何をしますか？"},
        {"role": "user", "text": "各ラインから手書きの日報を集める"},
        {"role": "ai", "text": "なるほど。次にその日報をどうしますか？"},
        {"role": "user", "text": "日次実績集計表（Excel）に数字を転記して、不良件数と稼働時間を手で集計する"},
        {"role": "ai", "text": "集計表ができたら、誰に渡しますか？"},
        {"role": "user", "text": "印刷して課長に。朝会で使う"},
        {"role": "ai", "text": "これはどのくらいの頻度ですか？"},
        {"role": "user", "text": "毎日"},
        {"role": "ai", "text": "1回にかかる時間はどのくらいですか？"},
        {"role": "user", "text": "15〜30分"},
        {"role": "ai", "text": "この流れで合っていますか？"},
        {"role": "user", "text": "はい、合っています"},
    ],
}
DEMO_AI_EXTRA = {
    "日報の実績をExcelの集計表に転記する": {
        "tobe_steps": ["各ラインでタブレットから日報を直接入力する", "集計表は入力データから自動で更新する", "朝会は画面で確認し、印刷をやめる"],
        "saving_minutes_per_month": 300,
        "first_impression": "転記と手集計が重なっているので、入力を1回にまとめられそうです",
        "hearing_questions": [],
    },
}

DEMO_MASTERS_KEY = "demo_masters"


def _demo_state(row, mask=True):
    steps = [dict(x, no=i) for i, x in enumerate(row["steps"], 1)]
    return _clean_state({
        "title": row["name"], "steps": steps, "sources": row["sources"], "outputs": [row["output"]], "recipients": row.get("recipients") or [n for x in steps for n in _names(x["to"])],
        "purpose": row["purpose"], "frequency": row["freq"], "duration": row["dur"], "pains": row["pains"], "unknowns": row.get("unknowns") or [],
    }, mask=mask)

def demo_loaded():
    return any(db.session.query(m.id).filter_by(is_demo=True).first() is not None for m in (Task, Respondent, MonthlyResponse, Employee))

def seed_demo():
    clear_demo()
    wp_by_name = {w.name: w for w in Workplace.query.all()}
    created = {"workplaces": [], "surveys": []}
    base = datetime.now() - timedelta(days=20)

    resp_by_name = {}
    for i, (name, wp) in enumerate(DEMO_RESPONDENTS):
        workplace = wp_by_name.get(wp)
        if workplace is None:  # ない Gr・役割はデモのために作り、デモを消すときに一緒に消す
            workplace = Workplace(name=wp, sort=100 + i)
            db.session.add(workplace)
            db.session.flush()
            wp_by_name[wp] = workplace
            created["workplaces"].append(workplace.id)
        emp_id = f"DEMO-{i + 1:03d}"
        r = _respondent_for(emp_id)
        if r is None:
            pattern, team = _demo_shift(i)
            r = Respondent(
                emp_id=emp_id,
                name=name, workplace=workplace, is_demo=True, work_pattern=pattern, shift_team=team,
                created_at=base + timedelta(days=i),
            )
            db.session.add(r)
        resp_by_name[name] = r
    db.session.flush()

    made = []
    for i, row in enumerate(DEMO_TASKS):
        r = resp_by_name[row["who"]]
        state, raw = _demo_state(row), _demo_state(row, mask=False)
        t = Task(
            respondent=r, workplace_id=r.workplace_id, is_demo=True, name=row["name"], frequency=row["freq"], duration=row["dur"], headcount=row["head"],
            wish=row["wish"], self_improve=C.SELF_IMPROVE_YES if row["self"] else "", prev_task=row["prev"], next_task=row["next"],
            shift=("普通勤務" if r.work_pattern != "交代勤務" else C.SHIFT_OPTIONS[i % 3]),
            steps_json=json.dumps(state["steps"], ensure_ascii=False), intake_json=json.dumps(DEMO_INTAKE.get(row["name"], []), ensure_ascii=False),
            created_at=base + timedelta(days=i % 15, hours=i),
        )
        db.session.add(t)
        for k, v in DEMO_FLOWS.get(row["name"], {}).items():
            setattr(t, k, mask_person_names(v) if k in NAME_FIELDS else v)
        for k, v in DEMO_PROGRESS.get(row["name"], {}).items():
            setattr(t, k, v)
        _seed_stage_history(t, datetime.now())
        made.append((t, state, raw))
    db.session.flush()

    for t, state, raw in made:
        _finalize_task(t, state, t.intake, use_ai=False)
        _set_raw_names(t, state, raw, **{k: v for k, v in DEMO_FLOWS.get(t.name, {}).items() if k in NAME_FIELDS})
        if t.name in DEMO_AI_EXTRA:
            t.ai_extra = json.dumps(dict(t.ai_extra_dict, **DEMO_AI_EXTRA[t.name], ai_plan_demo=True), ensure_ascii=False)
    by_name = {t.name: t for t, _state, _raw in made}
    written = _json_typed(Setting.get(MAP_WRITTEN_KEY, ""), {})
    for a_name, b_name in DEMO_WRITTEN_LINKS:
        ta, tb = by_name.get(a_name), by_name.get(b_name)
        if ta is not None and tb is not None:
            written.setdefault("links", {}).setdefault(str(ta.id), []).append(f"t{ta.id}->t{tb.id}")
    Setting.set(MAP_WRITTEN_KEY, json.dumps(written, ensure_ascii=False))
    _seed_employees_and_monthly(resp_by_name, wp_by_name, created)
    Setting.set(DEMO_MASTERS_KEY, json.dumps(created))
    db.session.commit()
    return len(made)

DEMO_EXTRA_EMPLOYEES = [
    ("DEMO-009", "小林 直樹", "製造1課"),
    ("DEMO-010", "加藤 恵", "組立課"),
    ("DEMO-011", "吉田 悠", "検査・品質保証課"),
    ("DEMO-012", "松本 玲奈", "生産管理課"),
]
# 人財一覧にはいるが、月次アンケートにも業務の登録にも一度も答えていない人（デモの最初の月から対象者）
DEMO_SILENT_EMPLOYEES = [
    ("DEMO-013", "山田 健太", "製造1課"),
    ("DEMO-014", "斎藤 さくら", "製造2課"),
    ("DEMO-015", "清水 隆", "組立課"),
    ("DEMO-016", "山崎 彩", "検査・品質保証課"),
    ("DEMO-017", "池田 友美", "生産管理課"),
    ("DEMO-018", "橋本 陽介", "設備保全課"),
    ("DEMO-019", "阿部 千尋", "製造1課"),
    ("DEMO-020", "石田 大樹", "製造2課"),
    ("DEMO-021", "前田 美穂", "組立課"),
    ("DEMO-022", "藤田 拓也", "設備保全課"),
]


def recent_periods(n=4):
    cur = current_period()
    return [shift_period(cur, -k) for k in range(n - 1, -1, -1)]

def _seed_employees_and_monthly(resp_by_name, wp_by_name, created):
    rows = [(r.emp_id, name, r.workplace, r.work_pattern or "", r.shift_team or "") for name, r in resp_by_name.items()]
    rows += [(emp_id, name, wp_by_name.get(wp), *_demo_shift(j)) for j, (emp_id, name, wp) in enumerate(DEMO_EXTRA_EMPLOYEES)]
    employees = []
    for emp_id, name, workplace, pattern, team in rows:
        emp = find_employee(emp_id)
        if emp is None:
            emp = Employee(
                emp_id=emp_id, name=name, work_pattern=pattern, shift_team=team,
                workplace_id=workplace.id if workplace else None, active=True, source="csv", is_demo=True,
            )
            db.session.add(emp)
        employees.append(emp)
    periods = recent_periods(4)
    since = datetime(*(int(x) for x in periods[0].split("-")), 1, 9, 0)
    for j, (emp_id, name, wp) in enumerate(DEMO_SILENT_EMPLOYEES):
        if find_employee(emp_id) is None:
            workplace, (pattern, team) = wp_by_name.get(wp), _demo_shift(j)
            db.session.add(Employee(
                emp_id=emp_id, name=name, work_pattern=pattern, shift_team=team,
                workplace_id=workplace.id if workplace else None, active=True, source="csv", is_demo=True, created_at=since,
            ))
    db.session.flush()

    resp_by_emp = {r.emp_id: r for r in resp_by_name.values()}
    last = len(periods) - 1
    hours_options = list(C.MONTHLY_HOURS_OPTIONS)
    surveys = {}
    for period in periods:
        survey = MonthlySurvey.query.filter_by(period=period).first()
        if survey is None:
            survey = MonthlySurvey(period=period, is_active=True)
            survey.set_questions(default_questions())
            db.session.add(survey)
            db.session.flush()
            created["surveys"].append(survey.id)
        surveys[period] = survey
    answered = {(p, e) for p, e in db.session.query(MonthlyResponse.period, MonthlyResponse.emp_id).all()}
    for i, emp in enumerate(employees):
        for p_idx, period in enumerate(periods):
            if ((i * 7 + p_idx * 3) % 9 == 0 and p_idx != last) or (period, emp.emp_id) in answered:
                continue
            level = max(0, (i % 3) + 2 - p_idx)
            prev_level = max(0, (i % 3) + 2 - (p_idx - 1))
            grew = bool(p_idx) and prev_level > 0 and (i + p_idx) % 7 == 0
            if grew:
                level = prev_level
            has = "ない" if level == 0 else "ある"
            hours = "" if not level else hours_options[min(len(hours_options) - 1, level * 2 + (1 if i % 4 == 0 else 0))]
            trend = "増えた" if grew else "減った" if p_idx and level < prev_level else "変わらない"
            wants = "ある" if level >= 1 and (i + p_idx) % 3 != 0 else "ない"
            stance_idx = max(0, min(2, (i % 3) - (1 if p_idx >= 2 else 0)))
            r = resp_by_emp.get(emp.emp_id)
            answers = {
                "has": has,
                "hours": hours,
                "task_names": ("\n".join(t.name for t in r.tasks[:2]) if r and r.tasks else "日報の集計\n出勤簿の転記") if has == "ある" else "",
                "trend": trend,
                "decreased_reason": "日報の転記を自動化した" if trend == "減った" else "",
                "wants": wants,
                "wants_tasks": ((r.tasks[0].name if r and r.tasks else "日報の実績の転記") if wants == "ある" else ""),
                "stance": C.STANCE_OPTIONS[stance_idx] if wants == "ある" else "",
                "new_tasks": "新しい報告フォーマットへの転記" if grew else "",
            }
            if has == "ない":
                answers = {k: ("ない" if k == "has" else "") for k in answers}
            comment = ""
            if p_idx == last and i % 4 == 1:
                comment = ["日報の転記が減って朝の時間に余裕ができました", "Excelの集計を自分で自動化してみたい", "新しい帳票が増えたので見直してほしい"][i % 3]
            yy, mm = (int(x) for x in period.split("-"))
            db.session.add(
                MonthlyResponse(
                    period=period, emp_id=emp.emp_id, name=emp.name, workplace_id=emp.workplace_id, work_pattern=emp.work_pattern or "", shift_team=emp.shift_team or "",
                    respondent_id=r.id if r else None, survey_id=surveys[period].id,
                    answers_json=json.dumps(answers, ensure_ascii=False), comment=comment,
                    is_demo=True, created_at=datetime(yy, mm, 5, 9, 0),
                )
            )

def _clear_demo_masters():
    made = _json_typed(Setting.get(DEMO_MASTERS_KEY), {})
    for sid in made.get("surveys") or []:
        s = db.session.get(MonthlySurvey, sid)
        if s is not None and s.questions == default_questions() and MonthlyResponse.query.filter(db.or_(MonthlyResponse.survey_id == s.id, MonthlyResponse.period == s.period)).first() is None:
            db.session.delete(s)
    used = _workplace_usage()
    for wid in made.get("workplaces") or []:
        w = db.session.get(Workplace, wid)
        if w is not None and not used.get(w.id):
            db.session.delete(w)
    row = db.session.get(Setting, DEMO_MASTERS_KEY)
    if row is not None:
        db.session.delete(row)

DEMO_ID_RX = re.compile(r"^demo-\d+$", re.I)


def is_demo_id(emp_id):
    return bool(DEMO_ID_RX.match(norm_emp_id(emp_id)))

def demo_ids_with_real_data():
    found = OrderedDict()

    def add(emp_id, name, kind):
        row = found.setdefault(emp_key(emp_id), {"emp_id": norm_emp_id(emp_id), "name": "", "tasks": 0, "monthly": 0})
        row["name"] = row["name"] or (name or "")
        row[kind] += 1

    for t in Task.query.join(Respondent, Task.respondent_id == Respondent.id).filter(Respondent.emp_id.like("demo-%")).order_by(Respondent.emp_id, Task.id).all():
        if not t.is_demo and is_demo_id(t.respondent.emp_id):
            add(t.respondent.emp_id, t.respondent.name, "tasks")
    for m in MonthlyResponse.query.filter(MonthlyResponse.emp_id.like("demo-%")).order_by(MonthlyResponse.emp_id, MonthlyResponse.id).all():
        if not m.is_demo and is_demo_id(m.emp_id):
            add(m.emp_id, m.name, "monthly")
    for row in found.values():
        row["label"] = "デモのユーザーIDで本物の業務あり" if row["tasks"] else "デモのユーザーIDで本物の回答あり"
        row["detail"] = "・".join(x for x in (f"業務 {row['tasks']} 件" if row["tasks"] else "", f"月次 {row['monthly']} 回" if row["monthly"] else "") if x)
    return found

def clear_demo():
    Setting.set("ai_suggestions", "[]")
    db.session.flush()
    task_ids = [i for (i,) in db.session.query(Task.id).filter_by(is_demo=True).all()]
    if task_ids:
        StageLog.query.filter(StageLog.task_id.in_(task_ids)).delete(synchronize_session=False)
        Task.query.filter(Task.id.in_(task_ids)).delete(synchronize_session=False)
        written = _json_typed(Setting.get(MAP_WRITTEN_KEY, ""), {})
        if written:
            gone = {str(i) for i in task_ids}
            for kind in written.values():
                for key in [k for k in (kind if isinstance(kind, dict) else {}) if k in gone]:
                    del kind[key]
            Setting.set(MAP_WRITTEN_KEY, json.dumps(written, ensure_ascii=False))
    MonthlyResponse.query.filter_by(is_demo=True).delete(synchronize_session=False)
    db.session.expire_all()
    kept = set()
    for r in Respondent.query.filter_by(is_demo=True).all():
        if Task.query.filter_by(respondent_id=r.id).first() is not None or MonthlyResponse.query.filter_by(respondent_id=r.id).first() is not None:
            r.is_demo = False
            kept.add(emp_key(r.emp_id))
        else:
            db.session.delete(r)
    for e in Employee.query.filter_by(is_demo=True).all():
        if emp_key(e.emp_id) in kept or MonthlyResponse.query.filter(same_emp_id(MonthlyResponse.emp_id, e.emp_id)).first() is not None:
            e.is_demo = False
        else:
            db.session.delete(e)
    _clear_demo_masters()
    db.session.commit()

# ===== 画面: ログイン =====
bp_auth = Blueprint("auth", __name__)

DEFAULT_ADMIN_ID = "admin"
DEFAULT_ADMIN_PASSWORD = "adminpass"


def admin_credentials():
    return (
        str(conf.get("ADMIN_ID", "") or DEFAULT_ADMIN_ID).strip(),
        str(conf.get("ADMIN_PASSWORD", "") or DEFAULT_ADMIN_PASSWORD),
    )

def _same_text(a, b):
    """2つの文字列が同じか（全角文字が入っていても比べられるよう、バイト列にして比べる）"""
    return hmac.compare_digest(a.encode("utf-8"), b.encode("utf-8"))

def authenticate(user_id, password):
    admin_id, admin_password = admin_credentials()
    ok_id = _same_text((user_id or "").strip(), admin_id)
    ok_pw = _same_text(password or "", admin_password)
    if ok_id and ok_pw:
        return {"emp_id": admin_id, "name": "管理者"}
    return None

# 管理画面に出す設定の状態（ユーザーIDの確かめ方・ログイン）
def ldap_status_text():
    api, server = ldap_auth.api_config()["url"], ldap_auth.ldap_config()["server"]
    if api or server:
        return ("LDAP（API）" if api else "LDAP（サーバー）") + "でユーザーIDを確かめます。人財一覧にない人も、見つかれば回答できます。"
    return "LDAP は未設定です。人財一覧に載っている人だけが回答できます。新しい人が回答できるようにするには、config.py の LDAP_API_URL か LDAP_SERVER を設定してください。"

def auth_status_text():
    admin_id, admin_password = admin_credentials()
    if admin_id == DEFAULT_ADMIN_ID and admin_password == DEFAULT_ADMIN_PASSWORD:
        return f"ログイン: ID「{admin_id}」（既定のパスワード）。本番では config.py の ADMIN_ID / ADMIN_PASSWORD を変更してください"
    return f"ログイン: ID「{admin_id}」（config.py で設定したパスワード）"

def _safe_next(value):
    value = (value or "").strip()
    if value.startswith("/") and not value.startswith("//"):
        return value
    return None

@bp_auth.route("/login", methods=["GET", "POST"])
def login():
    nxt = _safe_next(request.values.get("next"))
    if session.get("user"):
        return redirect(nxt or url_for("main.index"))
    error = None
    user_id = ""
    if request.method == "POST":
        user_id = (request.form.get("emp_id") or "").strip()
        password = request.form.get("password") or ""
        if not user_id or not password:
            error = "IDとパスワードを入力してください"
        else:
            user = authenticate(user_id, password)
            if user is None:
                error = "IDまたはパスワードが正しくありません"
            else:
                session["user"] = user
                session.permanent = True
                return redirect(nxt or url_for("main.index"))
    return render_template("auth/login.html", error=error, emp_id=user_id, next=nxt or "")

@bp_auth.post("/logout")
def logout():
    session.clear()
    flash("ログアウトしました。", "secondary")
    return redirect(url_for("board.index"))

# ===== メール送信（SMTP）: 「手順書を送り登録」を推進メンバーへ届ける =====
# 作りは AIワークハブのメール設定と同じ: config.py の値が初期値で、管理 → メール設定 で保存した値を上に重ねる。
# 社内リレー（ポート25・暗号化なし・認証なし）が前提。暗号化と認証は config.py だけで決める（画面には出さない）。
# テスト送信モード（既定）のあいだは送らず、instance/mail_outbox に本文だけを .eml で残す。手順書（添付）はサーバーに保存しない。
EMAIL_RE = re.compile(r"^[^@\s,;:<>\"]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")
MAIL_SECURITY_LABELS = {"none": "暗号化なし", "starttls": "STARTTLS", "ssl": "SSL"}
MAIL_SETTING_KEYS = ("host", "port", "timeout", "sender", "sender_name", "body_header", "show_sender", "request_to", "dry_run")
DOC_MAX_FILES = 10
_MAIL_LOCK = threading.Lock()
_MAIL_LOG = []  # 直近の送信記録（管理 → メール設定 に出す）。再起動で消える


class MailError(Exception):
    """送れない理由（そのまま画面に出す）"""


def mail_addresses(value):
    out = []
    for a in re.split(r"[;,、\s]+", str(value or "")):
        if a and a.lower() not in [x.lower() for x in out]:
            out.append(a)
    return out


def _mail_int(value, default, lo, hi):
    try:
        return min(hi, max(lo, int(str(value).strip())))
    except (TypeError, ValueError):
        return default


def mail_settings():
    """config.py の値に、管理 → メール設定 で保存した値を重ねて返す（保存した欄は、空でも保存した値を使う）"""
    saved = {row.key[5:]: row.value or "" for row in Setting.query.filter(Setting.key.in_(["mail_" + k for k in MAIL_SETTING_KEYS]))}

    def pick(key, name, default=""):
        return saved[key] if key in saved else conf.get(name, default)

    def flag(key, name, default):
        return saved[key] == "1" if key in saved else bool(conf.get(name, default))

    return _NS(
        host=str(pick("host", "SMTP_HOST") or "").strip(),
        port=_mail_int(pick("port", "SMTP_PORT", 25), 25, 1, 65535),
        timeout=_mail_int(pick("timeout", "SMTP_TIMEOUT", 20), 20, 1, 300),
        security=str(conf.get("SMTP_SECURITY", "none") or "none").strip().lower(),
        user=str(conf.get("SMTP_USER", "") or "").strip(),
        password=str(conf.get("SMTP_PASSWORD", "") or ""),
        sender=str(pick("sender", "SMTP_SENDER") or "").strip(),
        sender_name=str(pick("sender_name", "SMTP_SENDER_NAME") or "").strip(),
        body_header=str(pick("body_header", "MAIL_BODY_HEADER") or ""),
        show_sender=flag("show_sender", "MAIL_SHOW_SENDER", True),
        to=mail_addresses(pick("request_to", "MAIL_REQUEST_TO")),
        dry_run=flag("dry_run", "SMTP_DRY_RUN", True),
        max_mb=_mail_int(conf.get("MAIL_MAX_ATTACH_MB", 10), 10, 1, 100),
    )


def mail_problems(s):
    """手順書を送れない理由。空なら送れる（テスト送信モードなら、ホスト名がなくても .eml に残せる）"""
    out = []
    if not s.host and not s.dry_run:
        out.append("送信サーバーのホスト名が未設定です")
    if not s.sender:
        out.append("差出人アドレスが未設定です")
    elif not EMAIL_RE.match(s.sender):
        out.append(f"差出人アドレスの形式が正しくありません: {s.sender}")
    if not s.to:
        out.append("手順書の送り先が1件も登録されていません")
    bad = [a for a in s.to if not EMAIL_RE.match(a)]
    if bad:
        out.append("送り先の形式が正しくありません: " + "、".join(bad))
    if s.security not in MAIL_SECURITY_LABELS:
        out.append(f"config.py の SMTP_SECURITY は none / starttls / ssl のどれかです: {s.security}")
    if s.user and not s.password:
        out.append("config.py の SMTP_USER を書いたのに、SMTP_PASSWORD が空です")
    return out


def mail_portal_name():
    return Setting.get("project_name") or DEFAULT_SETTINGS["project_name"]


def mail_body(body, sender_line, s):
    """実際に送る本文: 冒頭の断り書き → 送信者の行 → 本文（管理画面の見本もこれを使うので、見たものと送られるものがずれない）"""
    parts = []
    if s.body_header.strip():
        parts.append(s.body_header.replace("{app}", mail_portal_name()).strip("\n"))
    if s.show_sender and sender_line:
        parts.append(sender_line)
    parts.append(body)
    return "\n\n".join(p for p in parts if p)


def build_mail(subject, body, attachments, sender_line, s):
    msg = EmailMessage()
    name = s.sender_name or mail_portal_name()
    msg["From"] = formataddr((str(Header(name, "utf-8")), s.sender))
    msg["To"] = ", ".join(s.to)
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid()
    msg.set_content(mail_body(body, sender_line, s), cte="base64")  # 8bit を通さない古いリレーでも本文が崩れないように
    for a in attachments:
        mime = mimetypes.guess_type(a["filename"])[0] or "application/octet-stream"
        maintype, _, subtype = mime.partition("/")
        msg.add_attachment(a["data"], maintype=maintype, subtype=subtype or "octet-stream", filename=a["filename"])
    return msg


def _mail_connect(s):
    if s.security == "ssl":
        server = smtplib.SMTP_SSL(s.host, s.port, timeout=s.timeout, context=ssl.create_default_context())
    else:
        server = smtplib.SMTP(s.host, s.port, timeout=s.timeout)
        if s.security == "starttls":
            server.starttls(context=ssl.create_default_context())
    if s.user:
        server.login(s.user, s.password)
    return server


def _mail_quit(server):
    try:
        server.quit()
    except Exception:
        pass


def _mail_log(record):
    with _MAIL_LOCK:
        _MAIL_LOG.append(record)
        del _MAIL_LOG[:-100]


def mail_log(limit=50):
    with _MAIL_LOCK:
        return list(reversed(_MAIL_LOG[-limit:]))


def mail_outbox_label():
    folder = current_app.config["MAIL_OUTBOX_DIR"]
    try:
        rel = os.path.relpath(folder, BASE_DIR)
    except ValueError:  # ドライブが違う
        return folder
    return folder if rel.startswith("..") else rel.replace("\\", "/")


def _save_outbox(msg):
    folder = current_app.config["MAIL_OUTBOX_DIR"]
    name = datetime.now().strftime("%Y%m%d-%H%M%S-") + secrets.token_hex(3) + ".eml"
    try:
        os.makedirs(folder, exist_ok=True)
        with open(os.path.join(folder, name), "wb") as f:
            f.write(msg.as_bytes())
    except OSError as e:
        raise MailError(f"テスト送信モードの保存先（{mail_outbox_label()}）に書けません: {e}") from e
    return mail_outbox_label() + "/" + name


DRY_RUN_ATTACH_NOTE = "（テスト送信モードのため、メールは送っていません。添付の手順書はサーバーに保存していません）"


def send_mail(kind, subject, body, attachments=(), sender_line=""):
    """送る（テスト送信モードなら送らずに本文だけ .eml に残し、添付は保存しない）。送れないときは MailError。結果は送信の記録に残す"""
    s = mail_settings()
    record = {"at": datetime.now().strftime("%Y/%m/%d %H:%M"), "kind": kind, "subject": subject,
              "attachments": [a["filename"] for a in attachments], "dry_run": s.dry_run, "ok": False, "message": ""}
    try:
        problems = mail_problems(s)
        if problems:
            raise MailError("／".join(problems))
        if s.dry_run:  # 手順書（添付）はサーバーのディスクに書かない。本文の一覧にファイル名と大きさだけ残る
            kept = build_mail(subject, body + ("\n\n" + DRY_RUN_ATTACH_NOTE if attachments else ""), (), sender_line, s)
            record["message"] = "テスト送信モードのため送らず、" + _save_outbox(kept) + " に本文だけ残しました"
        else:
            msg = build_mail(subject, body, attachments, sender_line, s)
            try:
                server = _mail_connect(s)
            except Exception as e:
                raise MailError(f"送信サーバーに接続できません（{s.host}:{s.port}）: {e}") from e
            try:
                server.send_message(msg, from_addr=s.sender, to_addrs=s.to)
            except Exception as e:
                raise MailError(f"送信に失敗しました: {e}") from e
            finally:
                _mail_quit(server)
            record["message"] = f"{len(s.to)} 件の送り先に送りました"
        record["ok"] = True
        return record
    except MailError as e:
        record["message"] = str(e)
        log.warning("メールを送れませんでした（%s）: %s", kind, e)
        raise
    finally:
        _mail_log(record)


def mail_test_connection():
    """送信サーバーにつながるかだけ確かめる（メールは送らない）"""
    s = mail_settings()
    if not s.host:
        return False, "送信サーバーのホスト名を入れてください"
    if s.security not in MAIL_SECURITY_LABELS:
        return False, f"config.py の SMTP_SECURITY は none / starttls / ssl のどれかです: {s.security}"
    try:
        server = _mail_connect(s)
    except Exception as e:
        return False, f"接続できませんでした（{s.host}:{s.port}）: {e}"
    try:
        server.noop()
        return True, f"{s.host}:{s.port} に接続できました（{mail_security_label(s)}）。メールは送っていません"
    except Exception as e:
        return False, f"接続はできましたが、応答がありません（{s.host}:{s.port}）: {e}"
    finally:
        _mail_quit(server)


def mail_security_label(s):
    return MAIL_SECURITY_LABELS.get(s.security, s.security) + ("・認証あり" if s.user else "・認証なし")


def mail_status_text(s=None):
    s = s or mail_settings()
    problems = mail_problems(s)
    if problems:
        return "未設定です（" + "／".join(problems) + "）。そろうと、「手順書を送り登録」を使えます"
    if s.dry_run:
        return f"テスト送信モードです。メールは送らず、本文だけを {mail_outbox_label()} に .eml で残します（手順書は保存しません。送り先 {len(s.to)} 件）"
    return f"手順書は {len(s.to)} 件の送り先にメールで届きます（{s.host}:{s.port}）"


def file_size_label(n):
    kb = max(1, round(n / 1024))
    return f"{n / 1048576:.1f} MB" if kb >= 1024 else f"{kb} KB"  # 丸めて 1024 KB になるときは MB で出す

# ===== 画面: ダッシュボード =====
bp_main = Blueprint("main", __name__)


def people_summary(everyone):
    """意欲の集計: 登録で選んだ意欲ごと・月次の進め方（直近の答え。古すぎるものは数えない）ごとの人数"""
    latest_stances = Counter(p["stance_latest"] for p in everyone if p["stance_latest"] and not p["stance_old"])
    wish_counts = [("登録: " + opt, len([p for p in everyone if p["wish"] == opt])) for opt in C.DX_WISH_OPTIONS]
    wish_counts += [("月次の進め方: " + opt, latest_stances.get(opt, 0)) for opt in C.STANCE_OPTIONS]
    return wish_counts


def _resolve_urls(suggestions):
    for s in suggestions:
        endpoint, params = s["url"]
        s["href"] = url_for(endpoint, **params) if endpoint else None
    return suggestions


# ダッシュボードの項目（区分, [(キー, 名前)]）。管理者のダッシュボードにはいつも全部、利用者向けには 管理 → 利用者向けダッシュボード で選んだものだけ出す
DASH_ITEMS = [
    ("活動の成果", [("saved_annual", "年間削減工数"), ("completed", "完了した改善"), ("routine_hours", "PCの定型・定期業務"), ("self_improvers", "自主改善者"),
                ("progress_chart", "進み具合の推移（グラフ）")]),
    ("柱① 業務改革", [("inventory", "棚卸し（登録業務）"), ("in_progress", "対応中の案件"), ("completion_rate", "案件完了率"), ("done_decisions", "廃止・統合・簡素化・自動化"),
                  ("stages_chart", "改善案件の段階（グラフ）"), ("decisions_chart", "改善の方向（グラフ）")]),
    ("柱② AI活用（業務の見える化）", [("sufficient", "業務情報の充足率"), ("verified", "確認済みの業務"), ("ai_analyzed", "AIで分析した業務")]),
    ("柱③ 人材育成", [("accompanied", "伴走中の案件"), ("self_done", "自主改善で完了"), ("self_rate", "自分で・一緒に取り組みたい率"), ("wish", "意欲（グラフ）")]),
    ("活動定着", [("response_rate", "月次アンケート回答率"), ("responses", "月次アンケートの回答"), ("new_this_month", "今月の新しい業務"),
              ("active_workplaces", "参加している Gr・役割"), ("survey_chart", "アンケートの推移（グラフ）"), ("workplace_table", "Gr・役割別の参加状況（表）")]),
]
DASH_KEYS = [key for _group, items in DASH_ITEMS for key, _label in items]
PUBLIC_DASH_KEY = "public_dashboard_items"
PUBLIC_DASH_DEFAULT = ["saved_annual", "completed", "routine_hours", "progress_chart", "inventory", "completion_rate", "decisions_chart",
                       "sufficient", "response_rate", "new_this_month", "active_workplaces"]


def public_dashboard_items():
    """利用者向けダッシュボードに出す項目のキー（ダッシュボードの並び順）。まだ選んでいなければ既定。空なら利用者向けは出さない"""
    raw = Setting.get(PUBLIC_DASH_KEY)
    chosen = set(_json_typed(raw, []) if raw else PUBLIC_DASH_DEFAULT)
    return [key for key in DASH_KEYS if key in chosen]


def _dashboard(items=None):
    """items が None なら管理者のダッシュボード（全部と次のアクション）、リストなら利用者向け（その項目だけ）"""
    full = items is None
    shown = set(DASH_KEYS if full else items)
    k = kpis()
    progress = dashboard_progress()
    charts = {"timeline": progress["timeline"], "stages": progress["stages"], "decisions": progress["decisions"]}
    return render_template(
        "index.html",
        k=k,
        pr=progress,
        charts_json=_script_json(charts),
        suggestions=_resolve_urls(suggest_actions()) if full else [],
        ai_suggestions=_json_column(Setting.get("ai_suggestions"), []) if full else [],
        wish_counts=people_summary(dx_people()),
        full=full,
        show=lambda *keys: any(key in shown for key in keys),
    )


@bp_main.route("/")
def index():
    if not session.get("user"):
        return redirect(url_for("board.index"))
    return _dashboard()


@bp_main.route("/dashboard")
def public_dashboard():
    """利用者向けのダッシュボード（ログインなしで見られる）"""
    return _dashboard(public_dashboard_items())

# ----- 活動目的（文は 管理 → 活動目的 で変えられる。設定 purpose_page） -----
# ----- ヘッダーのタブと「自動化したい業務を登録」の入口の文言（管理 →「画面の文言とタブ」で変える） -----
NAV_TABS = [  # (キー, 既定の名前, 管理者用か)。既定の並びもこの順
    ("purpose", "活動目的", False), ("board", "案件進捗", False), ("dashboard", "ダッシュボード", False),
    ("survey", "自動化したい業務を登録", False), ("monthly", "月次アンケート", False), ("bizmap", "業務マップ", False),
    ("admin_dashboard", "ダッシュボード", True), ("cases", "改善案件一覧", True), ("admin_bizmap", "業務マップ", True),
    ("results", "アンケート結果分析", True), ("people", "人財一覧", True), ("export", "CSV出力", True), ("admin", "管理", True),
]
NAV_DEFAULT = {key: label for key, label, _admin in NAV_TABS}
NAV_NOTE = {"dashboard": "利用者向けの項目だけ。出す項目がないときはタブを出しません", "bizmap": "人の名前を除いた図",
            "admin_dashboard": "全部の項目と次のアクション", "admin_bizmap": "氏名つきの図と編集"}
ENTRY_TEXTS = [  # (キー, 管理の画面に出す名前, 既定の文, 長さの上限)
    ("ai_title", "「AI と対話して登録」のボタンの名前", "AI と対話して登録", 30),
    ("ai_text", "「AI と対話して登録」のボタンの説明", "手順書がなくても、AI と対話すると、自動化に必要な情報がまとまり登録できます", 120),
    ("doc_title", "「手順書を送り登録」のボタンの名前", "手順書を送り登録", 30),
    ("doc_text", "「手順書を送り登録」のボタンの説明", "手順書がある方は、こちらで簡単に登録できます。受け取った推進メンバーが登録します", 120),
]
ENTRY_DEFAULT = {key: text for key, _name, text, _limit in ENTRY_TEXTS}
SCREEN_TEXTS_KEY = "screen_texts"
TAB_LIMIT = 20


def screen_texts():
    """管理で変えたタブの名前・並びと入口の文言（{"tabs": {キー: 名前}, "order_user": [...], "order_admin": [...], "entry": {キー: 文}}）"""
    store = request.environ if has_request_context() else {}  # 1回のリクエストの中だけ覚える（g はアプリのコンテキストごとなので、テストで持ち越す）
    if "app.screen_texts" in store:
        return store["app.screen_texts"]
    raw = Setting.get(SCREEN_TEXTS_KEY)
    data = _json_typed(raw, {}) if raw else {}
    data = data if isinstance(data, dict) else {}
    store["app.screen_texts"] = data
    return data


def _saved_text(group, key, default):
    saved = screen_texts().get(group)
    value = saved.get(key) if isinstance(saved, dict) else None
    return value.strip() if isinstance(value, str) and value.strip() else default


def tab(key):
    """ヘッダーのタブの名前（管理で変えていなければ既定）。そのタブで開くページの見出しにも使う"""
    return _saved_text("tabs", key, NAV_DEFAULT[key])


def entry_text(key):
    """「自動化したい業務を登録」の入口の文言（管理で変えていなければ既定）"""
    return _saved_text("entry", key, ENTRY_DEFAULT[key])


def tab_order(admin):
    """タブの並び（利用者向けか管理者用か）。管理で並べた順に、知らないキーは除き、足りないキーは既定の順で後ろに足す"""
    keys = [key for key, _label, is_admin in NAV_TABS if is_admin == admin]
    saved = screen_texts().get("order_admin" if admin else "order_user")
    order = list(dict.fromkeys(k for k in (saved if isinstance(saved, list) else []) if k in keys))
    return order + [k for k in keys if k not in order]


def nav_tabs(admin):
    """ヘッダーに出すタブ（名前・行き先・選ばれているか）。admin=False は利用者向け、True は管理者用（ログイン中だけ出す）"""
    user = session.get("user")
    bp, ep = request.blueprint, request.endpoint
    map_public = bp == "bizmap" and (not user or request.args.get("public") == "1")
    links = {
        "purpose": (url_for("main.purpose"), ep == "main.purpose"),
        "board": (url_for("board.index"), bp == "board"),
        "dashboard": (url_for("main.public_dashboard"), ep == "main.public_dashboard"),
        "survey": (url_for("survey.index"), bp == "survey"),
        "monthly": (url_for("monthly.form"), ep in ("monthly.form", "monthly.done")),
        "bizmap": (url_for("bizmap.index", public=1) if user else url_for("bizmap.index"), map_public),
        "admin_dashboard": (url_for("main.index"), ep == "main.index"),
        "cases": (url_for("cases.index"), bp == "cases"),
        "admin_bizmap": (url_for("bizmap.index"), bp == "bizmap" and not map_public),
        "results": (url_for("monthly.results"), ep in ("monthly.results", "monthly.survey_admin")),
        "people": (url_for("admin.employees"), ep == "admin.employees"),
        "export": (url_for("export.index"), bp == "export"),
        "admin": (url_for("admin.index"), bp == "admin" and ep != "admin.employees"),
    }
    hide = set() if public_dashboard_items() else {"dashboard"}
    return [{"key": k, "label": tab(k), "href": links[k][0], "active": links[k][1]} for k in tab_order(admin) if k not in hide]


PURPOSE_KEY = "purpose_page"
PURPOSE_CHAPTERS, PURPOSE_LINKS_PER = 3, 3  # 章の数・章ごとのリンクの数（空の章・リンクは出さない）
PURPOSE_TARGETS = [("survey", "自動化したい業務を登録", "survey.index"), ("board", "案件進捗", "board.index"),
                   ("bizmap", "業務マップ", "bizmap.index"), ("monthly", "月次アンケート", "monthly.form")]
PURPOSE_MAX = {"headline": 40, "accent": 40, "lead": 120, "vision": 80, "vision_text": 400, "closing": 80, "title": 40, "text": 800, "label": 30}
PURPOSE_DEFAULT = {
    "headline": "わずらわしい定型業務を、", "accent": "ぜんぶ自動化する。", "lead": "人がやらなくていい仕事をなくし、人員生産性を上げる。",
    "vision": "PCの定型・定期業務は、仕組みがこなす。\n人は、人にしかできない仕事へ。",
    "vision_text": "業務全体のつながりが見え、製造部全体で改善が回り続ける。\nそんな製造部をつくる。",
    "chapters": [
        {"title": "まずは、時間をあける。",
         "text": "改善は、主業務がきちんとこなせてこそ。\n自動化したい業務を登録すると、推進メンバーが一緒に見直して自動化する。\n空いた時間は、主業務と次の改善へ。",
         "links": [{"label": "自動化したい業務を登録する", "to": "survey"}, {"label": "案件進捗を見る", "to": "board"}]},
        {"title": "つながりを、見える化する。",
         "text": "個々の改善が積み重なり、業務全体のつながりはブラックボックスに。\n登録された業務から、製造部全体の業務マップを描く。\nみなさんの仕事が、最後にどこへつながるのか。見えれば、点の改善が全体の改善に変わる。",
         "links": [{"label": "製造部の業務マップを見る", "to": "bizmap"}]},
    ],
    "closing": "一緒に、製造部を変えていきましょう！",
}


def _purpose_lines(value, limit):
    """複数行の文: 行ごとに前後の空白を取り、長さを切る"""
    return "\n".join(x.strip() for x in str(value or "").replace("\r\n", "\n").split("\n")).strip("\n")[:limit]


def _clean_purpose(data):
    """保存する形にそろえる（長さを切る・知らない行き先は外す・章とリンクは決まった数まで）"""
    data = data if isinstance(data, dict) else {}
    line = lambda v, n: " ".join(str(v or "").split())[:n]
    targets = {k for k, *_rest in PURPOSE_TARGETS}
    out = {k: line(data.get(k), PURPOSE_MAX[k]) for k in ("headline", "accent", "lead", "closing")}
    out.update({k: _purpose_lines(data.get(k), PURPOSE_MAX[k]) for k in ("vision", "vision_text")})
    out["chapters"] = []
    for ch in (data.get("chapters") if isinstance(data.get("chapters"), list) else [])[:PURPOSE_CHAPTERS]:
        ch = ch if isinstance(ch, dict) else {}
        links = [x if isinstance(x, dict) else {} for x in (ch.get("links") if isinstance(ch.get("links"), list) else [])[:PURPOSE_LINKS_PER]]
        out["chapters"].append({"title": line(ch.get("title"), PURPOSE_MAX["title"]), "text": _purpose_lines(ch.get("text"), PURPOSE_MAX["text"]),
                                "links": [{"label": line(x.get("label"), PURPOSE_MAX["label"]), "to": str(x.get("to") or "") if str(x.get("to") or "") in targets else ""}
                                          for x in links]})
    return out


def purpose_content():
    """いまの文（管理で保存していなければ最初の文）"""
    saved = _json_typed(Setting.get(PURPOSE_KEY), {})
    return _clean_purpose(saved or PURPOSE_DEFAULT)


def purpose_view(content):
    """ページに出す形: 文は行に分け、リンクは URL にし、空の章・文字か行き先のないリンクは出さない"""
    urls = {k: endpoint for k, _label, endpoint in PURPOSE_TARGETS}
    lines = lambda text: [x for x in text.split("\n") if x.strip()]
    chapters = []
    for ch in content["chapters"]:
        links = [dict(x, href=url_for(urls[x["to"]])) for x in ch["links"] if x["label"] and x["to"]]
        if ch["title"] or lines(ch["text"]) or links:
            chapters.append({"title": ch["title"], "lines": lines(ch["text"]), "links": links})
    return dict(content, chapters=chapters, vision_lines=lines(content["vision"]), vision_text_lines=lines(content["vision_text"]))


@bp_main.route("/purpose")
def purpose():
    return render_template("purpose.html", p=purpose_view(purpose_content()))


@bp_main.post("/ai/suggest")
def ai_suggest():
    if not ai_enabled():
        flash(AI_OFF_MSG, "warning")
        return redirect(url_for("main.index"))
    k = kpis()
    tasks = Task.query.all()
    context = {
        "登録業務件数": k["task_count"],
        "回答した人": k["respondent_count"],
        "月間時間合計（時間）": round_half_up(k["total_hours"], 1),
        "案件候補数": k["candidate_count"],
        "完了件数": k["completed_count"],
        "年間削減工数（時間）": round_half_up(k["saved_annual_hours"], 1),
        "自主改善希望者数": k["self_improver_count"],
        "業務情報の充足率（%）": round_half_up(k["sufficient_rate"], 1),
        "Gr・役割別": [
            {"Gr・役割": w["workplace"].name, "回答した人": w["respondents"], "件数": w["tasks"], "月間時間（時間）": round_half_up(w["minutes"] / 60, 1)}
            for w in workplace_stats()
        ],
        "重複入力の指摘（入力元別件数）": [{"入力元": src, "件数": len(ts)} for src, ts in duplicate_input_tasks()],
        "同じアウトプットの重複作成": [{"アウトプット": g["output"], "件数": len(g["tasks"])} for g in duplicate_output_groups()[:5]],
        "目的不明の業務": [t.name for t in tasks if t.purpose_unknown][:10],
        "月間時間上位の案件候補": [
            {"業務": t.name, "月間時間（時間）": round_half_up((t.monthly_minutes or 0) / 60, 1), "改善希望": t.wish}
            for t in candidate_tasks(8)
        ],
    }
    result = suggest_actions_ai(context)
    if result is None:
        flash("AIからの提案を取得できませんでした。APIキーや接続を確認してください。", "danger")
    else:
        Setting.set("ai_suggestions", json.dumps(result, ensure_ascii=False))
        db.session.commit()
        flash(f"AIが {len(result)} 件の提案を生成しました。", "success")
    return redirect(url_for("main.index"))

# ===== 画面: 自動化したい業務を登録（入口・AI と対話して登録・手順書を送り登録・JSON API） =====
bp_survey = Blueprint("survey", __name__, url_prefix="/survey")


def _session_respondent():
    rid = session.get("respondent_id")
    return db.session.get(Respondent, rid) if rid else None

def _workplaces():
    return Workplace.query.order_by(Workplace.sort, Workplace.id).all()

def _int_or(value, default):
    try:
        return int(value)
    except (TypeError, ValueError, OverflowError):  # OverflowError: JSON の 1e999（無限大）
        return default

def _json_error(message=None, status=400, **extra):
    """JSON の API が受け付けないときの応答（success: false に、message・errors などを添える）"""
    body = dict(success=False, **extra)
    if message is not None:
        body["message"] = message
    return jsonify(body), status

def _check_emp_id(raw, missing):
    info = lookup(raw)
    emp_id = info["emp_id"] if info else norm_emp_id(raw)
    errors = {}
    if not emp_id:
        errors["emp_id"] = missing
    elif not info:
        errors["emp_id"] = EMP_NOT_FOUND
    elif not info["active"]:
        errors["emp_id"] = EMP_EXCLUDED
    return emp_id, (info["name"] if info else ""), errors

def _respondent_for(emp_id):
    return Respondent.query.filter(same_emp_id(Respondent.emp_id, emp_id)).order_by(Respondent.id).first()

def _respondent_json(r):
    return {
        "id": r.id,
        "emp_id": r.emp_id or "",
        "workplace_id": r.workplace_id,
        "work_pattern": r.work_pattern or "",
    }

def _task_json(t):
    return {
        "id": t.id,
        "name": t.name,
        "wish": t.wish or "",
        "monthly_minutes": t.monthly_minutes or 0,
        "hours": round_half_up((t.monthly_minutes or 0) / 60.0, 1),
        "monthly_name": t.monthly_name or "",
        "stage": t.stage_name + ("（保留中）" if t.is_on_hold else ""),
    }

def monthly_task_names(text, vocab=None):
    vocab = vocab or map_vocab()
    out, seen = [], set()
    for raw in task_names(text):
        name = mask_person_names(raw, vocab).strip()
        key = name_key(name)
        if key and key not in seen:
            seen.add(key)
            out.append(name)
    return out

def _monthly_of(emp_id, row_id):
    row = db.session.get(MonthlyResponse, row_id) if row_id else None
    if row is not None and emp_key(row.emp_id) == emp_key(emp_id):
        return row
    return MonthlyResponse.query.filter(same_emp_id(MonthlyResponse.emp_id, emp_id)).order_by(MonthlyResponse.period.desc(), MonthlyResponse.id.desc()).first()

def monthly_for(r):
    if r is None or not emp_key(r.emp_id):
        return None
    return _monthly_of(r.emp_id, session.get("monthly_handoff") if has_request_context() else None)

def _suggested_tasks(r):
    row = monthly_for(r)
    if row is None:
        return [], []
    vocab = map_vocab()
    wants = monthly_task_names(row.answer("wants_tasks"), vocab)
    done = {pending_key(v, vocab) for t in r.tasks for v in (t.name, t.monthly_name) if v}
    keep, seen = [], set()
    for n in wants + monthly_task_names(row.answer("task_names"), vocab):
        k = pending_key(n, vocab)
        if k not in done and k not in seen:
            seen.add(k)
            keep.append(n)
    keep = keep[:8]
    return keep, [n for n in keep if n in wants]

def _stance_json(emp_id):
    stance, row = person_stance(emp_id)
    if not stance:
        return None
    return {"value": stance, "period": row.period, "period_label": period_label(row.period), "self_improve": stance in C.MONTHLY_KPI["self_positive"]}

def _state(r):
    if r is None:
        return {"respondent": None, "tasks": [], "suggested": [], "suggested_wants": [], "stance": None}
    tasks = Task.query.filter_by(respondent_id=r.id).order_by(Task.created_at).all()
    suggested, wants = _suggested_tasks(r)
    return {"respondent": _respondent_json(r), "tasks": [_task_json(t) for t in tasks], "suggested": suggested, "suggested_wants": wants, "stance": _stance_json(r.emp_id)}

def _monthly_context(emp, src, m=None):
    key = emp_key(emp)
    if src != "monthly" or not key:
        return None
    row = db.session.get(MonthlyResponse, m) if m else _monthly_of(emp, session.get("monthly_last"))
    if row is None or emp_key(row.emp_id) != key or row.answer("wants") != "ある":
        return None
    wants = monthly_task_names(row.answer("wants_tasks"))
    if not wants:
        return None
    stance = row.answer("stance")
    wp, pattern, team = (row.workplace_id, row.work_pattern or "", row.shift_team or "") if row.period >= newest_period(row.emp_id) else current_place(row.emp_id, row)
    return {"id": row.id, "period": row.period, "period_label": period_label(row.period), "wants_tasks": wants, "stance": stance,
            "self_improve": stance in C.MONTHLY_KPI["self_positive"] and row.period >= stance_since(), "workplace_id": wp, "work_pattern": pattern, "shift_team": clean_team(pattern, team)}

def _options():
    return {
        "workplaces": [{"id": w.id, "name": w.name} for w in _workplaces()],
        "person": C.PERSON_FIELDS,
        "prefill_note": C.PREFILL_NOTE,
        "emp_not_found": C.EMP_NOT_FOUND,
        "frequencies": C.FREQUENCIES,
        "durations": C.DURATIONS,
        "wishes": C.WISHES,
        "work_patterns": C.WORK_PATTERNS,
        "shift_pattern": C.SHIFT_PATTERN,
        "shift_teams": C.SHIFT_TEAMS,
        "shift_options": C.SHIFT_OPTIONS,
        "frequency_hints": C.FREQUENCY_HINTS,
        "step_limit": _intake_config()["step_limit"],
        "self_improve_yes": C.SELF_IMPROVE_YES,
    }

def _doc_options():
    """「手順書を送り登録」を使えるときだけ、添付の上限を返す（メールを送れない設定なら None）"""
    s = mail_settings()
    return None if mail_problems(s) else {"max_mb": s.max_mb, "max_files": DOC_MAX_FILES}

def _entry_args():
    args = request.args
    return norm_emp_id(args.get("emp")), (args.get("task") or "").strip()[:200], (args.get("src") or "").strip(), args.get("m", type=int)

def _entry_query():
    """月次アンケートの続き・手順書のメールのリンクで渡された値（空のものは付けない）"""
    return {k: v for k, v in zip(("emp", "task", "src", "m"), _entry_args()) if v}

@bp_survey.route("/")
def index():
    """入口: 「AI と対話して登録」と「手順書を送り登録」を大きく出して選んでもらう"""
    q = _entry_query()
    if q:  # 月次アンケートの続き・前に送った手順書のメールのリンクは、そのまま「AI と対話して登録」の画面へ
        return redirect(url_for("survey.ai_page", **q))
    return render_template("survey/choose.html", doc=_doc_options())

def _render_form(mode):
    """mode: ai（AI と対話して登録）／doc（手順書を送り登録）。基本情報は同じ欄を使う"""
    emp, task, src, m = _entry_args()
    session.pop("respondent_id", None)
    monthly = _monthly_context(emp, src, m) if mode == "ai" else None
    if monthly is not None:
        session.pop("monthly_last", None)
        session["monthly_handoff"] = monthly["id"]
    else:
        session.pop("monthly_handoff", None)
    return render_template("survey/index.html", mode=mode, state=_state(None), options=_options(), emp=emp, prefill=task if mode == "ai" else "", monthly=monthly,
                           doc=_doc_options() if mode == "doc" else None, kinds_json=_script_json(editor_config()) if mode == "ai" else "")

@bp_survey.route("/ai")
def ai_page():
    return _render_form("ai")

@bp_survey.route("/doc")
def doc_page():
    if _doc_options() is None:  # メールを送れない設定のうちは、入口に戻す（入口で「いまは使えません」と出す）
        return redirect(url_for("survey.index"))
    return _render_form("doc")

@bp_survey.route("/start")
def start():
    return redirect(url_for("survey.ai_page", **_entry_query()))

# ----- API: 基本情報 -----
@bp_survey.post("/api/respondent")
def api_respondent():
    data = _json_body()
    workplace_id = _int_or(data.get("workplace_id"), None)
    work_pattern = str(data.get("work_pattern") or "").strip()
    emp_id, name, errors = _check_emp_id(data.get("emp_id"), "入力してください")
    if not workplace_id:
        errors["workplace_id"] = "選択してください"
    elif db.session.get(Workplace, workplace_id) is None:
        errors["workplace_id"] = "Gr・役割を選んでください"
    shift_team = clean_team(work_pattern, data.get("shift_team"))
    if work_pattern not in C.WORK_PATTERNS:
        errors["work_pattern"] = "選択してください"
    elif work_pattern == C.SHIFT_PATTERN and not shift_team:
        errors["shift_team"] = "選択してください"
    if errors:
        return _json_error(errors=errors)
    newest = current_period() >= newest_period(emp_id)
    r = _respondent_for(emp_id)
    if r is None:
        r = Respondent(emp_id=emp_id)
        db.session.add(r)
    r.emp_id = emp_id
    r.name = name or r.name or ""
    if newest or not r.workplace_id:
        r.workplace_id = workplace_id
        r.work_pattern = work_pattern
        r.shift_team = shift_team
    remember_person(emp_id, name, workplace_id if newest else None, work_pattern if newest else None, shift_team if newest else None)
    db.session.commit()
    session["respondent_id"] = r.id
    return jsonify({"success": True, **_state(r)})

@bp_survey.post("/api/reset")
def api_reset():
    session.pop("respondent_id", None)
    return jsonify({"success": True})

# ----- API: 登録する業務（AI の聞き取り → 登録） -----
_IMAGE_PREFIX = re.compile(r"^data:image/(png|jpe?g|webp|gif);base64,")
_SOURCE_WORDS = [("紙", "紙の帳票"), ("帳票", "紙の帳票"), ("手書き", "紙の帳票"), ("メール", "メール"), ("Excel", "他のExcel"), ("エクセル", "他のExcel"), ("聞", "人から聞く"), ("口頭", "人から聞く")]
_SYSTEM_WORDS = [("生産管理", "生産管理システム"), ("品質", "品質システム"), ("設備", "設備データ"), ("モニタ", "設備データ")]
_SCREEN_RX = re.compile(r"モニタ|画面|端末|ディスプレイ|タブレット|表示器|表示盤|パネル|HMI", re.I)
_MEDIUM_SOURCES = {"paper": "紙の帳票", "excel": "他のExcel", "mail": "メール", "verbal": "人から聞く"}
_METHOD_SOURCES = {"mail": "メール", "verbal": "人から聞く", "phone": "人から聞く", "phs": "人から聞く", "meeting": "人から聞く", "hand": "紙の帳票", "fax": "紙の帳票"}
_FOLDER_SOURCE = "他のExcel"
_SAVE_RX = re.compile(r"保存|格納|保管|置く|置い|置き|入れ|アップ|上げ")
_TOOL_WORDS = [("Excel", "Excel"), ("エクセル", "Excel"), ("Access", "Access"), ("メール", "メール"), ("システム", "社内システム"), ("紙", "紙"), ("手書き", "紙"), ("印刷", "紙"), ("マクロ", "VBA・マクロ"), ("VBA", "VBA・マクロ"), ("RPA", "RPA")]
NATURE_WORDS = [
    ("転記・コピー", r"転記|書き写|写す|写し|コピー|貼り付|貼りつ|入力|入れ直|打ち込|記入|登録"),
    ("集計・グラフ作成", r"集計(?!表)|グラフ|合計|計算|数え|平均|パレート|ピボット"),
    ("資料作成", r"作成|まとめ|作る|書く|コメント|資料を"),
    ("確認・チェック", r"確認|確かめ|照合|見比べ|突き合わせ|探す|チェック(する|して|を)|点検(する|して)"),
    ("データ取得", r"出力|(?<![提送差届])出す|ダウンロード|抽出|取り出|取得|集める|回収|拾う|抜き出|調べ"),
    ("メール・配布", r"送る|送付|送信|配信|配布|配る|渡す|提出|掲示|貼り出|知らせ|伝え|回覧|メール(する|して|した)|共有.*(メール|チャット|Teams)|(メール|チャット|Teams).*共有"),
    ("台帳更新", r"(台帳|管理表|一覧)[^、。]{0,12}(入力|更新|記入|追加|登録)|ファイリング"),
    ("判断を伴う", r"判断|決め|判定|調整|振り分"),
]
PAIN_WORDS = [
    ("時間がかかる", r"時間が?かか|時間を取ら|手間|面倒|遅い|遅く|長い|集中して|追われ|残業"),
    ("ミスが起きやすい", r"ミス|間違|まちが|誤り|誤記|漏れ|抜け|見落と"),
    ("同じ情報を何度も入力する", r"何度も|何回も|[2-9二三]回|二重|重複|書き写|転記|入れ直|打ち直|再入力|同じ(情報|内容|数字|こと|もの)"),
    ("手順が人によって違う", r"人によ|人それぞれ|属人|バラバラ|ばらばら|やり方が違|決まっていない|その人しか"),
    ("急ぎで割り込まれる", r"急ぎ|急な|急に|割り込|突発|至急|中断"),
    ("何のためか分からない", r"何のため|目的が(分から|わから|不明)|誰が見て|だれが見て|見ているか分から|使われているか|必要か分から|いらないかも"),
]
_NO_PAIN_RX = re.compile(r"(特に)?(ない|なし|無し|ありません|ないです)。?")


def _guess(text, table, default):
    for word, value in table:
        if word.lower() in (text or "").lower():
            return value
    return default


def _ordered(values, choices):
    return [c for c in choices if c in values]


def _matched_categories(table, texts):
    return [cat for cat, rx in table if any(re.search(rx, t or "") for t in texts)]


def _source_category(name, method=""):
    name = (name or "").strip()
    medium = medium_of(name) if name else "unknown"
    method = method or (method_of(name) if name else "")
    if medium in ("system", "web") or (medium == "unknown" and _SCREEN_RX.search(vnorm(name))):
        return _guess(name, _SYSTEM_WORDS, "その他")
    found = _MEDIUM_SOURCES.get(medium) or _guess(name, _SOURCE_WORDS, None)
    if not found and method == "folder" and medium in ("unknown", "doc"):
        return _FOLDER_SOURCE
    return found or _METHOD_SOURCES.get(method)


def _mentions_folder(text):
    return bool(_row_search(vocab_row("methods", "folder"), text))


def _step_natures(x):
    text = (x.get("action") or "") + " " + (x.get("how") or "")
    found = _matched_categories(NATURE_WORDS, [text])
    if _SAVE_RX.search(x.get("action") or "") and _mentions_folder(text + " " + (x.get("system") or "")):
        found.append("台帳更新")
    return found


def _state_sources(state):
    made = [v for v in [x.get("output") or "" for x in state["steps"]] + list(state["outputs"]) if v.strip()]
    internal = lambda v: any(same_thing(v, m) for m in made)
    found = [(v, "") for v in state["sources"]]
    for x in state["steps"]:
        found.extend((name, method) for name, method, _hint, _info, _via in _step_sources(x, internal))
    return found


def map_pains(texts):
    found = _matched_categories(PAIN_WORDS, texts)
    if not found and any(_NO_PAIN_RX.fullmatch((t or "").strip()) for t in texts):
        found = ["特になし"]
    return found


def rule_categories(task, state):
    steps = state["steps"]
    sources = _state_sources(state)
    inputs = [c for c in (_source_category(n, m) for n, m in sources) if c]
    if sources and not inputs:
        inputs = ["その他"]
    names = list(state["recipients"]) + [n for x in steps for n in _names(x.get("to"))]
    unknown = any(re.search(r"渡す|使う|使い|相手|利用", u) for u in state.get("unknowns") or [])
    users = users_from_names(names, task.workplace.name if task.workplace else "") or (["分からない"] if unknown else [])
    texts = [x.get(k) or "" for x in steps for k in ("system", "action", "how", "how_from")] + list(state["sources"])
    tools = [v for word, v in _TOOL_WORDS if any(word.lower() in t.lower() for t in texts)]
    nature = [cat for x in steps for cat in _step_natures(x)]
    if any((x.get("to") or "").strip() for x in steps):
        nature.append("メール・配布")
    return {
        "inputs": _ordered(inputs, C.INPUT_SOURCES), "output_users": users, "tools": _ordered(tools, C.TOOLS),
        "nature": _ordered(nature, C.NATURES), "pains": map_pains(state["pains"]),
    }


def _clean_messages(items):
    out = []
    for m in items or []:
        if isinstance(m, dict):
            text = str(m.get("text") or "").strip()[:2000]
            if text:
                out.append({"role": "ai" if m.get("role") == "ai" else "user", "text": text})
    return out[-40:]


def _need_respondent(emp_id=None):
    r = _session_respondent()
    if r is None:
        return None, _json_error("先に「基本情報」を保存してください", errors={"_": "respondent"})
    if emp_id is not None and emp_key(emp_id) != emp_key(r.emp_id):
        return None, _json_error("画面のユーザーIDと登録先の人が違います。「基本情報」を入れ直してください", 409, errors={"_": "respondent"})
    emp = find_employee(r.emp_id)
    if emp is not None and emp.active is False:
        session.pop("respondent_id", None)
        return None, _json_error(EMP_EXCLUDED, errors={"_": "respondent", "emp_id": EMP_EXCLUDED})
    return r, None


@bp_survey.post("/api/intake")
def api_intake():
    data = _json_body()
    r, err = _need_respondent(data.get("emp_id"))
    if err:
        return err
    messages = _clean_messages(data.get("messages"))
    state = _clean_state(data.get("state") or {}, mask=False)
    if not state["title"] and data.get("title"):
        state["title"] = _masked_clip(data.get("title"), 200)
    image = data.get("image") or None
    if image is not None and (not isinstance(image, str) or not _IMAGE_PREFIX.match(image)):
        return _json_error("画像は PNG・JPEG・WebP・GIF にしてください")
    if not ai_enabled():
        return _json_error("いまは AI の聞き取りを使えません。改善チームに連絡してください")
    used, found = set(), []
    origin = "monthly" if data.get("origin") == "monthly" else ""
    about = " ".join(x for x in [state["title"], *state["outputs"]] if x)
    seen = lambda: list(dict.fromkeys(found + state["found"]))[:10]  # AI は次のターンで道具の結果を見られないので、見つかった業務はここで覚えておく
    result = ai_intake(messages, state, image, r.work_pattern or "", handlers=intake_handlers(r, used, found, about), tools=intake_tools_for(state), origin=origin,
                       similar_for=lambda asked, st, reply: _similar_to_show(asked, seen(), st, reply, r))
    if result is None:
        return _json_error("AI から応答がありませんでした。もう一度送ってください（" + (_LAST_ERROR["text"] or "原因不明") + "）", 502)
    result["state"]["checked"] = sorted(set(state["checked"]) | used)[:20]
    result["state"]["found"] = seen()
    result["similar"] = _similar_cards(result["similar"])
    result.update(_flow_views(result["state"], r, _int_or(data.get("shown") or 0, 0)))
    return jsonify({"success": True, **result})


def _flow_views(state, r, shown=0):
    """聞き取りの state から、画面に見せる手順（氏名を置き換えたもの）と流れ図を作る。
    frames は画面に出ている shown 個の手順のあとに1つずつ足していく図、diagram は手順すべての図"""
    view = _clean_state(state)
    steps = view["steps"]
    own = r.workplace.name if r.workplace else ""
    purpose = view.get("purpose") or ""
    me = who_label(own, [("", r.work_pattern, r.shift_team)], with_name=False)  # 手順の箱の「だれが」（本人の手順。氏名は出さない）
    parts = OrderedDict((i, build_steps_flow(steps[:i], own, purpose, me_label=me)) for i in range(max(0, shown) + 1, len(steps) + 1))
    whole = parts.get(len(steps)) or (build_steps_flow(steps, own, purpose, me_label=me) if steps else None)
    at = {}
    for i, part in parts.items():
        for key in list(part.nodes) + list(part.edges):
            at.setdefault(key, i)
    # graph: 図の上で手直しする部品に渡す図。cuts: 図の線を手で消すときに、手順から外す項目
    return {"view": {"title": view["title"], "steps": steps}, "frames": [part.render() for part in parts.values()],
            "diagram": whole.render() if whole else "", "cuts": whole.cuts() if whole else [], "graph": steps_graph(whole, at) if whole else None}


def _steps_diagram(view, r):
    """画面に見せている手順の流れ図（図の上の手直しを、手順のどの項目に書き戻すかを調べるため）"""
    own = r.workplace.name if r.workplace else ""
    me = who_label(own, [("", r.work_pattern, r.shift_team)], with_name=False)
    return build_steps_flow(view["steps"], own, view.get("purpose") or "", me_label=me)


@bp_survey.post("/api/flow")
def api_flow():
    """流れ図を手で直したとき: 送られた手順を整えて、図を描き直す（AI は呼ばない）。cut があれば、図で消した線・箱のもとになった項目を手順から外す。
    ops があれば、図の上の手直し（線を引く・向きを逆にする・消す、箱を足す・消す・名前を直す）を手順に書き戻す。
    手順に書けない直し方は、手順を変えずに refused に理由を入れて返す"""
    data = _json_body()
    r, err = _need_respondent(data.get("emp_id"))
    if err:
        return err
    state = _clean_state(data.get("state") or {}, mask=False)
    notes, refused, used = [], "", []
    if data.get("cut"):
        state["steps"] = cut_steps(state["steps"], data.get("cut"))
        state = _clean_state(state, mask=False)
    if data.get("ops"):
        view = _clean_state(state)
        try:
            steps, notes, used = flow_edit(json.loads(json.dumps(state["steps"])), view["steps"], data.get("ops"), _steps_diagram(view, r), _intake_config()["step_limit"])
            state = _clean_state(dict(state, steps=steps), mask=False)
        except FlowEditRefused as e:
            refused = str(e)
    return jsonify({"success": True, "state": state, "notes": notes, "refused": refused, "used": used, **_flow_views(state, r)})


_STATE_TEXT_FIELDS = (("output", "outputs"), ("inputs_note", "sources"), ("output_users_note", "recipients"), ("pains_note", "pains"))


def _fill_text_fields(task, state):
    for field, key in _STATE_TEXT_FIELDS:
        if not (getattr(task, field) or "").strip() and state[key]:
            setattr(task, field, "、".join(state[key])[:500])
    if (state.get("purpose") or "").strip() and (task.purpose or "").strip() in ("", "不明"):
        task.purpose = state["purpose"].strip()[:500]


def _fill_from_state(task, state):
    _fill_text_fields(task, state)
    if not (task.purpose or "").strip():
        task.purpose = "不明"
    return _fill_categories(task, state)


def _fill_categories(task, state):
    filled = []
    for key, values in rule_categories(task, state).items():
        if values and not getattr(task, key):
            setattr(task, key, C.join_list(values))
            filled.append(key)
    return filled


def unmark_estimate(task, key):
    task.ai_fields = C.join_list([k for k in task.ai_fields_list if k != key])
    extra = task.ai_extra_dict
    if key in (extra.get("rule_fields") or []):
        extra["rule_fields"] = [k for k in extra["rule_fields"] if k != key]
        task.ai_extra = json.dumps(extra, ensure_ascii=False)


def _set_raw_names(task, state, raw, **fields):
    """氏名を置き換える前の手順・受け取り元・渡す相手を控える（業務マップと案件詳細の流れ図で氏名を出すため）"""
    task.set_names(steps=raw["steps"] if raw["steps"] != state["steps"] else [],
                   fields=dict({"inputs_note": "、".join(raw["sources"]), "output_users_note": "、".join(raw["recipients"])}, **fields))

def _finalize_task(task, state, messages, refresh=False, use_ai=True):
    task.compute_minutes()
    extra = task.ai_extra_dict if refresh else {}
    fields = task.ai_fields_list if refresh else []
    rules = list(extra.get("rule_fields") or [])

    def replaceable(key):
        return not refresh or not str(getattr(task, key) or "").strip() or (key in fields and not task.verified)

    def mark(key, by_rule):
        if key not in fields:
            fields.append(key)
        if by_rule and key not in rules:
            rules.append(key)
        elif not by_rule and key in rules:
            rules.remove(key)

    _fill_text_fields(task, state)
    data = None
    if use_ai and ai_enabled():
        cands = related_tasks_for(task, limit=40)
        data = ai_finalize(state, messages, task.wish, cands, task.shift or "", handlers=finalize_handlers(task), current=task_payload(task) if refresh else None)
    if data is None:
        for key in _fill_from_state(task, state):
            mark(key, True)
        _apply_rule_analysis(task)
        extra.update(first_impression=extra.get("first_impression") or "受け付けました。改善チームが内容を確認して連絡します", unknowns=state.get("unknowns") or [])
    else:
        for key in ("purpose", "output", "output_users_note", "inputs_note", "info_from", "actors", "prev_task", "next_task", "pains_note"):
            value = _masked_clip(_as_text(data.get(key)), 500)
            if value and replaceable(key):
                setattr(task, key, value)
                mark(key, False)
        for key, allowed in (("output_users", C.OUTPUT_USERS), ("inputs", C.INPUT_SOURCES), ("tools", C.TOOLS), ("nature", C.NATURES), ("pains", C.PAINS)):
            values = [v for v in _as_list(data.get(key)) if isinstance(v, str) and v in allowed]
            if values and replaceable(key):
                setattr(task, key, C.join_list(values))
                mark(key, False)
        if not (task.name or "").strip() and data.get("name"):
            task.name = _masked_clip(_as_text(data["name"]), 200)
        _fill_text_fields(task, state)
        for key in _fill_categories(task, state):
            mark(key, True)
        real = {n for (n,) in db.session.query(Task.name).filter(Task.id != task.id).all()}
        ecrs = data.get("ecrs") if isinstance(data.get("ecrs"), dict) else {}
        task.apply_ai_result({
            "related": list(dict.fromkeys(x for x in _as_list(data.get("related")) if isinstance(x, str) and x in real))[:5],
            "summary": _as_text(data.get("summary"), "\n"),
            "ecrs": {
                "eliminate": ecrs.get("eliminate"), "combine": ecrs.get("combine"), "rearrange": ecrs.get("rearrange"), "simplify": ecrs.get("simplify"),
                "automation": data.get("automation"), "questions": [q for q in _as_list(data.get("questions")) if isinstance(q, str)][:3],
            },
            "flags": [f for f in _as_list(data.get("flags")) if isinstance(f, str) and f in C.AI_FLAGS],
            "priority": data.get("priority") if data.get("priority") in ("高", "中", "低") else "中",
            "source": "openai",
        })
        saving = _int_or(data.get("saving_minutes_per_month"), 0)
        extra.update(
            tobe_steps=[_masked_clip(x, 200) for x in _as_list(data.get("tobe_steps")) if str(x).strip()][:6],
            saving_minutes_per_month=saving if saving > 0 else None,
            first_impression=_masked_clip(_as_text(data.get("first_impression")), 120) or extra.get("first_impression") or "",
            hearing_questions=[_masked_clip(q, 200) for q in _as_list(data.get("hearing_questions")) if str(q).strip()][:5],
            unknowns=state.get("unknowns") or [],
            ai_plan_at=_ai_stamp(),
        )
        extra.pop("ai_plan_demo", None)
        guess = _int_or(data.get("headcount") or 1, 1)
        if guess > 1:
            extra["headcount_guess"] = guess
        else:
            extra.pop("headcount_guess", None)
    task.ai_fields = C.join_list(fields)
    extra["rule_fields"] = [k for k in rules if k in fields]
    extra.pop("ai_before_edit", None)
    task.ai_extra = json.dumps(extra, ensure_ascii=False)


@bp_survey.post("/api/tasks")
def api_task_create():
    data = _json_body()
    r, err = _need_respondent(data.get("emp_id"))
    if err:
        return err
    state = _clean_state(data.get("state") or {})
    raw_state = _clean_state(data.get("state") or {}, mask=False)
    messages = [dict(m, text=mask_person_names(m["text"])) for m in _clean_messages(data.get("messages"))]
    errors = {}
    name = mask_person_names(str(data.get("name") or "").strip() or state["title"])[:200]
    if not name:
        errors["name"] = "業務名を入力してください"
    if not state["steps"]:
        errors["steps"] = "手順を1つ以上聞き取ってから登録してください"
    frequency = data.get("frequency") or state["frequency"]
    duration = data.get("duration") or state["duration"]
    if frequency not in C.FREQUENCIES:
        errors["frequency"] = "頻度を選んでください"
    if duration not in C.DURATIONS:
        errors["duration"] = "1回の時間を選んでください"
    wish = data.get("wish")
    if wish not in C.WISHES:
        errors["wish"] = "この業務をどうしたいかを選んでください"
    shift = str(data.get("shift") or state.get("shift") or "").strip()
    if r.work_pattern == C.SHIFT_PATTERN:
        if shift not in C.SHIFT_OPTIONS:
            errors["shift"] = "この業務をいつやるか（昼勤／夜勤／両方）を選んでください"
    else:
        shift = "普通勤務"
    if errors:
        return _json_error(next(iter(errors.values())), errors=errors)
    dup = next((t for t in r.tasks if normalize_text(t.name) == normalize_text(name)), None)
    if dup is not None and not data.get("force"):
        return _json_error(f"同じ名前の業務「{dup.name}」を登録済みです", 409, duplicate={
            "id": dup.id, "name": dup.name, "hours": round_half_up((dup.monthly_minutes or 0) / 60, 1), "created_at": dup.created_at.strftime("%Y/%m/%d") if dup.created_at else ""})
    headcount = min(999, max(1, _int_or(data.get("headcount") or 1, 1)))
    task = Task(
        respondent_id=r.id, workplace_id=r.workplace_id, name=name, frequency=frequency, duration=duration, headcount=headcount, wish=wish, shift=shift,
        self_improve=C.SELF_IMPROVE_YES if data.get("self_improve") else "", monthly_name=_masked_clip(data.get("monthly_name") or "", 200),
        steps_json=json.dumps(state["steps"], ensure_ascii=False), intake_json=json.dumps(messages, ensure_ascii=False),
    )
    if data.get("self_improve"):
        task.assignment = "自主改善"
    db.session.add(task)
    db.session.flush()
    _finalize_task(task, state, messages)
    _set_raw_names(task, state, raw_state)
    if find_employee(r.emp_id) is None:
        register_member(r.emp_id, r.name, r.workplace_id, r.work_pattern, r.shift_team)
    db.session.commit()
    return jsonify({"success": True, "task": _task_json(task), "first_impression": task.ai_extra_dict.get("first_impression") or "", "plan": start_plan().get(task.id), **_state(r)})


# ----- API: 手順書を送り登録（メールで推進メンバーへ。AI は呼ばない） -----
def _clean_filename(name):
    name = os.path.basename(str(name or "").replace("\\", "/")).strip()
    name = re.sub(r'[\x00-\x1f\x7f"]', "", name)[:150].strip()
    return name or "手順書"


@bp_survey.post("/api/procedure")
def api_procedure():
    s = mail_settings()
    try:
        request.max_content_length = (s.max_mb + 1) * 1024 * 1024  # 添付の上限に、入力欄の分を足す（ほかの送り口は 2MB のまま）
    except AttributeError:  # Flask 3.1 より前は1件ごとに変えられない
        pass
    if mail_problems(s):
        return _json_error("いまは手順書を送れません。推進メンバーに知らせてください")
    form = request.form
    r, err = _need_respondent(form.get("emp_id"))
    if err:
        return err
    v = {k: (form.get(k) or "").strip() for k in ("title", "workers", "frequency", "duration", "shift", "wish", "note")}
    v.update(title=" ".join(v["title"].splitlines())[:200], workers=v["workers"][:200], note=v["note"][:2000])  # 業務名はメールの件名に入るので、改行は空白にする
    shift_worker = r.work_pattern == C.SHIFT_PATTERN
    files = [f for f in request.files.getlist("files") if f and f.filename]
    errors = {}
    if not v["title"]:
        errors["title"] = "業務名を入れてください"
    if not v["workers"]:
        errors["workers"] = "作業対象者を入れてください"
    for key, choices in (("frequency", C.FREQUENCIES), ("duration", C.DURATIONS), ("wish", C.WISHES)):
        if v[key] not in choices:
            errors[key] = "選んでください"
    if shift_worker and v["shift"] not in C.SHIFT_OPTIONS:
        errors["shift"] = "選んでください"
    attachments, total = [], 0
    if not files:
        errors["files"] = "手順書のファイルを選んでください"
    elif len(files) > DOC_MAX_FILES:
        errors["files"] = f"ファイルは {DOC_MAX_FILES} 個までです"
    else:
        attachments = [{"filename": _clean_filename(f.filename), "data": f.read()} for f in files]
        empty = [a["filename"] for a in attachments if not a["data"]]
        total = sum(len(a["data"]) for a in attachments)
        if empty:
            errors["files"] = "中身が空のファイルがあります: " + "、".join(empty)
        elif total > s.max_mb * 1024 * 1024:
            errors["files"] = f"合計 {s.max_mb} MB までです（いま {file_size_label(total)}）"
    if errors:
        return _json_error(errors=errors)
    name = r.name or ""
    pattern = (r.work_pattern or "") + (f"（{r.shift_team}）" if r.shift_team else "")
    lines = [
        "「手順書を送り登録」から依頼が届きました。",
        "添付の手順書から手順を抜き出して、「自動化したい業務を登録」で登録してください。",
        "",
        "■ 依頼した人",
        f"ユーザーID: {r.emp_id}",
        f"氏名: {name or '（不明）'}",
        f"Gr・役割: {r.workplace.name if r.workplace else '（未選択）'}",
        f"勤務形態: {pattern or '（未選択）'}",
        "",
        "■ 業務",
        f"業務名: {v['title']}",
        f"作業対象者: {v['workers']}",
        f"頻度: {C.FREQUENCY_HINTS.get(v['frequency'], v['frequency'])}",
        f"1回の時間: {v['duration']}",
    ]
    if shift_worker:
        lines.append(f"この業務はいつやりますか: {v['shift']}")
    lines += [f"この業務をどうしたいですか: {v['wish']}", "補足: " + (v["note"] or "（なし）"), "",
              f"■ 手順書（{len(attachments)} 個・合計 {file_size_label(total)}）"]
    lines += [f"・{a['filename']}（{file_size_label(len(a['data']))}）" for a in attachments]
    lines += ["", "登録する画面（依頼した人のユーザーIDと業務名を入れた状態で開きます）:", url_for("survey.ai_page", emp=r.emp_id, task=v["title"], _external=True),
              "", "受け付けた日時: " + datetime.now().strftime("%Y/%m/%d %H:%M")]
    sender_line = f"送信者: {name}（ユーザーID: {r.emp_id}）" if name else f"送信者: ユーザーID {r.emp_id}"
    try:
        rec = send_mail("手順書の依頼", f"【手順書の依頼】{v['title']}（{name or r.emp_id}）", "\n".join(lines), attachments, sender_line=sender_line)
    except MailError as e:
        return _json_error("送れませんでした。少し時間をおいてもう一度送るか、推進メンバーに知らせてください（" + str(e) + "）", 502)
    return jsonify({"success": True, "dry_run": rec["dry_run"]})


# ===== 画面: 改善案件 =====
bp_cases = Blueprint("cases", __name__, url_prefix="/cases")


def _get_or_404(model, ident):
    obj = db.session.get(model, ident)
    if obj is None:
        abort(404)
    return obj

@bp_cases.route("/")
def index():
    q = Task.query
    status = request.args.get("status") or ""
    workplace_id = request.args.get("workplace_id", type=int)
    wish = request.args.get("wish") or ""
    flt = request.args.get("filter") or ""
    keyword = (request.args.get("q") or "").strip()
    sort = request.args.get("sort") or "minutes"

    if status:
        q = q.filter(Task.status == status)
    stage = request.args.get("stage") or ""
    if stage in C.STAGE_INDEX:
        q = q.filter(Task.stage == stage)
    if workplace_id:
        q = q.filter(Task.workplace_id == workplace_id)
    if wish:
        q = q.filter(Task.wish == wish)
    if keyword:
        like = f"%{keyword}%"
        q = q.filter(db.or_(Task.name.like(like), Task.output.like(like), Task.purpose.like(like)))
    tasks = q.all()
    if flt == "candidates":
        tasks = [t for t in tasks if t.is_candidate]
    elif flt == "elimination":
        tasks = [t for t in tasks if t.is_elimination_candidate and t.status != "完了"]
    elif flt == "self":
        tasks = [t for t in tasks if t.self_improve in C.SELF_IMPROVE_POSITIVE]
    elif flt == "unverified":
        tasks = [t for t in tasks if not t.verified]

    if sort == "new":
        tasks.sort(key=lambda t: t.created_at or datetime.min, reverse=True)
    elif sort == "name":
        tasks.sort(key=lambda t: name_sort_key(t.name))
    else:
        tasks.sort(key=lambda t: t.monthly_minutes or 0, reverse=True)

    return render_template(
        "cases/index.html",
        tasks=tasks,
        workplaces=_workplaces(),
        args=request.args,
        total_minutes=sum(t.monthly_minutes or 0 for t in tasks),
    )

@bp_cases.route("/<int:task_id>")
def detail(task_id):
    task = _get_or_404(Task, task_id)
    related = related_tasks_for(task, limit=6)
    related_by_ai = []
    names = set(task.ai_related_list)
    if names:
        related_by_ai = Task.query.filter(Task.name.in_(list(names)), Task.id != task.id).all()
    with show_names():
        task_flow, task_legend = flow_view(build_task_flow(task))
    return render_template(
        "cases/detail.html",
        task=task,
        related=related,
        related_by_ai=related_by_ai,
        task_flow=task_flow,
        task_legend=task_legend,
    )

def _update_task_info(task, f):
    changed = False
    minutes = False
    if "headcount" in f:
        try:
            head = min(999, max(1, int(f.get("headcount") or 1)))
        except ValueError:
            head = task.headcount or 1
        if head != (task.headcount or 1):
            task.headcount = head
            minutes = True
    for key, choices in (("frequency", C.FREQUENCIES), ("duration", C.DURATIONS)):
        value = f.get(key)
        if value in choices and value != getattr(task, key):
            setattr(task, key, value)
            unmark_estimate(task, key)
            minutes = True
    if minutes:
        task.compute_minutes()
        changed = True
    for key in ("purpose", "output", "output_users_note", "inputs_note", "prev_task", "next_task", "actors", "info_from", "pains_note"):
        if key in f:
            typed = (f.get(key) or "").replace("\r\n", "\n").strip()
            value = mask_person_names(typed)[:500]
            if value != (getattr(task, key) or "").strip():
                setattr(task, key, value)
                if key in NAME_FIELDS:
                    task.set_names(fields={key: typed})
                unmark_estimate(task, key)
                changed = True
    for key, choices in (("output_users", C.OUTPUT_USERS), ("inputs", C.INPUT_SOURCES), ("tools", C.TOOLS), ("nature", C.NATURES), ("pains", C.PAINS)):
        if key in f:
            values = _ordered(f.getlist(key), choices)
            if set(values) != set(getattr(task, key + "_list")):
                setattr(task, key, C.join_list(values))
                unmark_estimate(task, key)
                changed = True
    return changed

def _after_info_edit(task):
    extra = task.ai_extra_dict
    extra["info_edited_at"] = _ai_stamp()
    kind = ""
    if task.ai_source == "openai":
        extra.setdefault("ai_before_edit", _ai_stamp(task.ai_at) if task.ai_at else "日付不明")
        kind = "ai"
    elif task.ai_source:
        _apply_rule_analysis(task)
        kind = "rules"
    task.ai_extra = json.dumps(extra, ensure_ascii=False)
    return kind

@bp_cases.post("/<int:task_id>/update")
def update(task_id):
    task = _get_or_404(Task, task_id)
    f = request.form
    info_changed = _update_task_info(task, f)
    task.progress_note = (f.get("progress_note") or "").strip()
    decision = f.get("decision")
    if decision in C.DECISIONS:
        task.decision = decision
    assignment = f.get("assignment")
    if assignment in C.ASSIGNMENTS:
        task.assignment = assignment
    task.assignee = (f.get("assignee") or "").strip()
    task.steps_done = C.join_list(sorted(set(f.getlist("steps")), key=lambda s: int(s) if s.isdecimal() else 0))
    for key, _label, _q in C.ECRS:
        setattr(task, "ecrs_" + key, (f.get("ecrs_" + key) or "").strip())
    after = (f.get("after_minutes") or "").strip()
    after_ok = True
    if after == "":
        task.after_minutes = None
    else:
        try:
            task.after_minutes = max(float(after), 0.0)
        except ValueError:
            after_ok = False
    task.result_note = (f.get("result_note") or "").strip()
    refreshed = _after_info_edit(task) if info_changed else ""
    db.session.commit()
    if not after_ok:
        flash("改善後の月間時間は数値で入力してください（ほかの項目は保存しました）。", "danger")
    else:
        flash("案件を更新しました（業務情報を直したので、ルールベースの分析もやり直しました）。" if refreshed == "rules" else "案件を更新しました。", "success")
    if refreshed == "ai":
        flash("業務情報を直しました。AI 分析を新しくするには「再分析」を押してください", "warning")
    return redirect(url_for("cases.detail", task_id=task.id))

@bp_cases.post("/<int:task_id>/stage")
def set_stage(task_id):
    task = _get_or_404(Task, task_id)
    f = request.form
    key = f.get("stage")
    if key not in C.STAGE_INDEX:
        step = 1 if f.get("direction") == "next" else -1
        idx = min(max(task.stage_index + step, 0), len(C.STAGE_KEYS) - 1)
        key = C.STAGE_KEYS[idx]
    if task.is_on_hold:
        task.status = "対応中"
    note = (f.get("progress_note") or "").strip()
    if note:
        task.progress_note = note
    changed = task.set_stage(key, (f.get("by") or task.assignee or "").strip())
    db.session.commit()
    if changed:
        flash(f"「{task.name}」を「{task.stage_name}」にしました。案件進捗に反映されます。", "success")
    else:
        flash("段階は変わっていません。", "secondary")
    return redirect(f.get("next") or url_for("cases.detail", task_id=task.id))

@bp_cases.post("/<int:task_id>/hold")
def toggle_hold(task_id):
    task = _get_or_404(Task, task_id)
    if task.is_on_hold:
        task.status = "完了" if task.stage_key == "done" else ("受付" if task.stage_key == "start" else "対応中")
        flash("保留を解除しました。", "success")
    elif task.stage_key == "done":
        flash("完了した案件は保留にできません。", "warning")
    else:
        task.status = "保留"
        flash("保留にしました。案件進捗では「保留中」に表示されます。", "success")
    db.session.commit()
    return redirect(url_for("cases.detail", task_id=task.id))

@bp_cases.post("/<int:task_id>/verify")
def verify(task_id):
    task = _get_or_404(Task, task_id)
    task.verified = not task.verified
    task.verified_by = (request.form.get("verified_by") or "推進メンバー").strip() if task.verified else ""
    db.session.commit()
    flash("担当者確認を更新しました。" if task.verified else "担当者確認を解除しました。", "success")
    return redirect(url_for("cases.detail", task_id=task.id))

@bp_cases.post("/<int:task_id>/reanalyze")
def reanalyze(task_id):
    task = _get_or_404(Task, task_id)
    _finalize_task(task, task_state(task), task.intake, refresh=True)
    db.session.commit()
    if ai_enabled() and task.ai_source != "openai":
        flash("AI から使える応答がなかったため、ルールベースで分析しました（" + (_LAST_ERROR["text"] or "応答を読めませんでした") + "）。"
              + ("前回の AI の案は日付を付けて分けて表示しています。" if task.ai_plan_note else ""), "warning")
    else:
        flash("AI分析を更新しました（" + ("ChatGPT API" if task.ai_source == "openai" else "ルールベース") + "）。", "success")
    return redirect(url_for("cases.detail", task_id=task.id))

@bp_cases.post("/<int:task_id>/delete")
def withdraw_task(task_id):
    task = _get_or_404(Task, task_id)
    name = task.name
    db.session.delete(task)
    db.session.commit()
    flash(f"「{name}」の登録を取り消しました。", "info")
    return redirect(url_for("cases.index"))

# ===== 画面: 業務マップ =====
bp_bizmap = Blueprint("bizmap", __name__, url_prefix="/bizmap")

MAX_TASKS = 80
KINDS = ("info",)
KIND_LABELS = {"info": "業務マップ"}


def _filtered_tasks(workplace_id):
    """絞り込んだ業務（全件）"""
    q = Task.query
    if workplace_id:
        q = q.filter(Task.workplace_id == workplace_id)
    return q.order_by(Task.workplace_id, Task.created_at).all()

def _drawn_tasks(tasks):
    """図に描く業務（先頭 MAX_TASKS 件）と、切り詰めたかどうか"""
    return tasks[:MAX_TASKS], len(tasks) > MAX_TASKS

def _build(tasks, workplace_id=None):
    return add_pending_tasks(build_info_flow(tasks), workplace_id, tasks)

def _scope_label(workplace_id):
    if not workplace_id:
        return "製造部全体"
    w = db.session.get(Workplace, workplace_id)
    return w.name if w else f"Gr・役割 {workplace_id}"

def _flow_row(kind, scope):
    return FlowMap.query.filter_by(kind=kind, scope=scope).first()

def _graph_data(row):
    return _json_column(row.data or "{}", None) if row else None

def _merged_graph(kind, workplace_id, scoped=None):
    tasks, truncated = scoped or _drawn_tasks(_filtered_tasks(workplace_id))
    with show_names():
        built = _build(tasks, workplace_id)
        auto = built.to_graph()
    scope = scope_key(workplace_id)
    row = _flow_row(kind, scope)
    merged = merge_graph(auto, _graph_data(row))
    merged["flows"] = built.task_flows(merged)  # 業務ごとの流れ（押した業務の箱と線を点滅させる。番号と id だけなので、利用者の図にもそのまま渡す）
    with show_names():
        merged["same"] = same_candidates(merged, tasks)
    merged["meta"] = {
        "saved_at": row.updated_at.strftime("%Y/%m/%d %H:%M") if row else None,
        "edited": bool(merged.get("edited")),
        "task_count": len(tasks),
        "truncated": truncated,
    }
    return merged

def _graph_view(merged):
    with show_names():
        return flow_view(graph_to_diagram(merged) if merged["nodes"] else None)

def _mask_lines(text):
    return "\n".join(mask_person_names(line) for line in str(text or "").split("\n"))

def public_graph(merged, tasks, workplace_id=None):
    """利用者に見せる業務マップ。推進メンバーの図（手修正を含む）と同じ箱・線のまま、人の名前だけを取り除く。
    氏名を出さない形で自動生成した図に同じ箱があれば、その名前・だれを使う。なければ（手で足した箱・直した名前・氏名から作られた箱）名前を置き換える"""
    plain = {n["id"]: n for n in _build(tasks, workplace_id).to_graph()["nodes"]}
    for t in tasks:  # 業務の箱の「だれ」は、いつも登録者の氏名つきで作られるので、氏名なしの形に入れ替える
        if f"t{t.id}" in plain:
            plain[f"t{t.id}"]["who"] = task_doer(t, with_name=False)
    nodes = []
    for n in merged["nodes"]:
        base = plain.get(n["id"])
        m = dict(n, same=False)
        m["text"] = base["text"] if base and not n.get("text_edited") else mask_person_names(n.get("text") or "")
        if m.get("type") == "work":
            m["who"] = base["who"] if base and not n.get("who_edited") else _mask_lines(n.get("who"))
        tid = _task_id_of(n["id"]) if n.get("url") else None
        m["url"] = url_for("board.task_detail", task_id=tid) if tid else None  # 案件詳細はログインが要るので、案件進捗の案件のページへ
        nodes.append(m)
    edges = [dict(e, label=mask_person_names(e.get("label") or ""), note=mask_person_names(e.get("note") or "")) for e in merged["edges"]]
    return dict(merged, nodes=nodes, edges=edges, same=[])

@bp_bizmap.route("/")
def index():
    workplace_id = request.args.get("workplace_id", type=int)
    public = not session.get("user") or request.args.get("public") == "1"  # ログインしていない人には、人の名前を除いた図だけを見せる（推進メンバーは public=1 で同じ図を確かめられる）
    all_tasks = _filtered_tasks(workplace_id)
    tasks, truncated = scoped = _drawn_tasks(all_tasks)
    merged = _merged_graph("info", workplace_id, scoped)
    page = dict(public=public, pending_count=len([n for n in merged["nodes"] if n.get("cls") == "pending"]), task_count=len(tasks),
                truncated=truncated, max_tasks=MAX_TASKS, workplaces=_workplaces(), args=request.args)
    if public:  # 図だけ（表と「同じものかもしれない箱」の欄は出さない）。箱は推進メンバーの図と同じなので、未登録の業務の数も同じ
        shown = public_graph(merged, tasks, workplace_id)
        flow, legend = flow_view(graph_to_diagram(shown) if shown["nodes"] else None)
        return render_template("bizmap/index.html", **page, flow=flow, legend=legend, saved_at=None, focus_label="", task_flows=shown.get("flows") or {})
    shown, focus_label = merged, ""
    if request.args.get("focus") == "same" and merged["same"]:
        pair = (request.args.get("pair") or "").strip()
        picked = [c for c in merged["same"] if c["key"] == pair] if pair else merged["same"]
        if picked:
            shown = focus_graph(merged, same_focus_ids(picked))
            focus_label = f"「{picked[0]['a']}」と「{picked[0]['b']}」につながる流れ" if pair else "同じかもしれない箱につながる流れ"
    flow, legend = _graph_view(shown)
    return render_template(
        "bizmap/index.html",
        **page,
        flow=flow,
        legend=legend,
        saved_at=merged["meta"]["saved_at"] if merged["meta"]["edited"] else None,
        source_rows=source_rows(all_tasks),  # 表は図と違って全件で数える
        handoff_rows=handoff_rows(all_tasks),
        dup_outputs=duplicate_output_groups(),
        dup_inputs=duplicate_input_tasks(),
        flow_rows=flow_rows(),
        same=merged["same"],
        same_done=same_done(),
        same_ai_at=_map_same_ai()["at"],
        focus_label=focus_label,
        task_flows=merged.get("flows") or {},
    )

@bp_bizmap.route("/task/<int:task_id>")
def task_panel(task_id):
    """業務マップのサイドバーに出す業務の中身（読み取りだけ）。ログインしていない人と public=1 には、人の名前を出さない"""
    task = _get_or_404(Task, task_id)
    public = not session.get("user") or request.args.get("public") == "1"
    txt = (lambda s: mask_person_names(s or "")) if public else (lambda s: s or "")
    return render_template("bizmap/_panel.html", task=task, public=public, txt=txt, plan=start_plan().get(task.id))


@bp_bizmap.route("/mine")
def mine():
    """ユーザーIDで登録された業務の番号（業務マップで、その人の業務の箱を点滅させる）"""
    emp_id = (request.args.get("emp_id") or "").strip()
    if not emp_id:
        return jsonify({"ids": []})
    tasks = Task.query.join(Respondent, Task.respondent_id == Respondent.id).filter(same_emp_id(Respondent.emp_id, emp_id)).all()
    return jsonify({"ids": [t.id for t in tasks]})


def _back_to_same(f):
    """「同じものかもしれない箱」の欄へ戻る（絞り込みと、！の箱の流れだけの表示を引き継ぐ）"""
    focus = "same" if f.get("focus") == "same" else None
    return redirect(url_for("bizmap.index", workplace_id=f.get("workplace_id", type=int) or None, focus=focus) + "#same")

@bp_bizmap.post("/same")
def same():
    f = request.form
    action, kind = f.get("action"), f.get("kind")
    data = _map_same()
    data = {"info": dict(data["info"]), "distinct": list(data["distinct"])}
    a, b = (f.get("a") or "").strip()[:200], (f.get("b") or "").strip()[:200]
    if action == "merge" and kind == "info" and a and b and name_key(a) != name_key(b):
        data["info"][name_key(b)] = a
        data["info"].pop(name_key(a), None)
        flash(f"「{b}」を「{a}」にまとめました。", "success")
    elif action == "merge" and kind == "task" and a:
        task = db.session.get(Task, f.get("task_id", type=int) or 0)
        if task is not None:
            remember_written("names", task.id, a)
            flash(f"「{a}」を「{task.name}」と同じ業務としてまとめました。", "success")
    elif action == "distinct" and a and b:
        key = same_pair_key(a, b)
        if key not in data["distinct"]:
            data["distinct"].append(key)
        flash(f"「{a}」と「{b}」は別のものとして扱います。", "info")
    elif action == "undo" and kind == "info" and a:
        data["info"].pop(name_key(a), None)
        flash(f"「{a}」のまとめを戻しました。", "info")
    elif action == "undo" and kind == "task" and a:
        forget_written("names", a)
        flash(f"「{a}」のまとめを戻しました。", "info")
    _save_same(data)
    db.session.commit()
    return _back_to_same(f)

@bp_bizmap.post("/same/ai")
def same_ai():
    if ai_enabled():
        level, message = review_same_with_ai(request.form.get("workplace_id", type=int))
    else:
        level, message = "warning", AI_OFF_MSG
    flash(message, level)
    return _back_to_same(request.form)

def _kind_and_scope(payload=None):
    """図の種類と絞り込んだ Gr・役割（GET は URL の引数、POST は送られた JSON から）"""
    if payload is None:
        kind, workplace_id = request.args.get("kind") or "info", request.args.get("workplace_id", type=int)
    else:
        kind, workplace_id = payload.get("kind") or "info", payload.get("workplace_id") or None
    if kind not in KINDS:
        abort(404)
    return kind, workplace_id

@bp_bizmap.route("/edit")
def edit():
    kind, workplace_id = _kind_and_scope()
    return render_template(
        "bizmap/edit.html",
        kind=kind,
        kind_label=KIND_LABELS[kind],
        workplace_id=workplace_id,
        scope_label=_scope_label(workplace_id),
        kinds_json=_script_json(editor_config()),
    )

# ----- グラフ API（エディタ用） -----
@bp_bizmap.post("/api/classify")
def api_classify():
    data = _json_body()
    out = []
    for it in (data.get("items") or [])[:300]:
        if not isinstance(it, dict):
            continue
        if it.get("type") == "info":
            out.append({"id": it.get("id"), "medium": medium_of(str(it.get("text") or "")[:200])})
        else:
            w = doer_who(str(it.get("who") or "")[:100], str(it.get("workplace") or "")[:100])
            out.append({"id": it.get("id"), "actor": w["actor"], "who": w["label"], "who_state": w["state"]})
    return jsonify({"items": out})


@bp_bizmap.route("/api/graph", methods=["GET"])
def api_graph_get():
    kind, workplace_id = _kind_and_scope()
    return jsonify(_merged_graph(kind, workplace_id))

@bp_bizmap.route("/api/graph", methods=["POST"])
def api_graph_save():
    payload = _json_body()
    kind, workplace_id = _kind_and_scope(payload)
    try:
        data = sanitize_graph(payload.get("data"))
    except ValueError as e:
        return jsonify({"ok": False, "error": str(e)}), 400
    scope = scope_key(workplace_id)
    row = _flow_row(kind, scope)
    if row is None:
        row = FlowMap(kind=kind, scope=scope)
        db.session.add(row)
    row.data = json.dumps(data, ensure_ascii=False)
    row.updated_at = datetime.now()
    db.session.commit()
    return jsonify({"ok": True, "saved_at": row.updated_at.strftime("%Y/%m/%d %H:%M")})

@bp_bizmap.route("/api/graph", methods=["DELETE"])
def api_graph_reset():
    kind, workplace_id = _kind_and_scope()
    row = _flow_row(kind, scope_key(workplace_id))
    if row:
        db.session.delete(row)
        db.session.commit()
    return jsonify({"ok": True})

# ----- 手修正の業務データへの書き戻し -----
def _writeback_state(kind, workplace_id):
    saved = _graph_data(_flow_row(kind, scope_key(workplace_id)))
    tasks_by_id = {t.id: t for t in Task.query.all()} if saved else {}
    return writeback_candidates(saved, tasks_by_id), tasks_by_id

@bp_bizmap.route("/api/writeback", methods=["GET"])
def api_writeback_candidates():
    cands, _tasks = _writeback_state(*_kind_and_scope())
    return jsonify({"candidates": [{"id": c["id"], "task_id": c["task_id"], "text": c["text"], "checked": c.get("checked", True)} for c in cands]})

@bp_bizmap.route("/api/writeback", methods=["POST"])
def api_writeback_apply():
    payload = _json_body()
    kind, workplace_id = _kind_and_scope(payload)
    selected = set(str(x) for x in (payload.get("ids") or []))
    cands, tasks_by_id = _writeback_state(kind, workplace_id)
    applied, ai_stale = apply_writeback(cands, selected, tasks_by_id)
    db.session.commit()
    return jsonify({"ok": True, "applied": applied, "selected": len(selected), "ai_stale": ai_stale})

# ===== 画面: 管理 =====
bp_admin = Blueprint("admin", __name__, url_prefix="/admin")


@bp_admin.route("/")
def index():
    return render_template(
        "admin/index.html",
        workplaces=_workplaces(),
        workplace_usage=_workplace_usage(),
        ai_status=ai_status_text(),
        demo_count=Task.query.filter_by(is_demo=True).count(),
        answered_count=len(answered_people()),
        task_count=Task.query.count(),
        auth_status=auth_status_text(),
        ldap_status=ldap_status_text(),
        mail_status=mail_status_text(),
    )

@bp_admin.post("/settings")
def save_settings():
    for key in ("project_name", "project_subtitle"):
        Setting.set(key, (request.form.get(key) or "").strip())
    Setting.set("board_show_names", "1" if request.form.get("board_show_names") else "0")
    Setting.set(START_CAPACITY_KEY, str(max(1, min(99, _int_or(request.form.get(START_CAPACITY_KEY) or START_CAPACITY_DEFAULT, START_CAPACITY_DEFAULT)))))
    db.session.commit()
    flash("設定を保存しました。", "success")
    return redirect(url_for("admin.index"))


# ----- AI連携 -----
def _save_ai_form():
    for key, _label in AI_SETTING_LABELS:
        Setting.set(key, (request.form.get(key) or "").strip())
    db.session.commit()
    _LAST_ERROR["text"] = ""
    reset_llm_client()


@bp_admin.post("/ai")
def save_ai_settings():
    _save_ai_form()
    if ai_enabled():
        flash("AI連携の設定を保存しました。", "success")
    else:
        flash("AI連携の設定を保存しました。URL・API キー・モデル名がそろうまではルールベースで動きます。", "success")
    return redirect(url_for("admin.index"))


@bp_admin.post("/ai/test")
def test_ai_settings():
    _save_ai_form()
    if not ai_enabled():
        flash("URL・API キー・モデル名をすべて入力してから接続テストしてください。", "warning")
        return redirect(url_for("admin.index"))
    text = _call_ai("接続確認です。", "「OK」とだけ返してください。")
    if text is None:
        flash("接続できませんでした: " + (_LAST_ERROR["text"] or "原因不明"), "danger")
        return redirect(url_for("admin.index"))
    called = []
    ping = [{"type": "function", "function": {"name": "ping", "description": "接続確認用。呼ぶと pong を返す", "parameters": {"type": "object", "properties": {}}}}]
    text2 = _call_ai("接続確認です。道具 ping を1回呼び、その結果を見てから「OK」とだけ返してください。", "ping を呼んでください。",
                     tools=ping, handlers={"ping": lambda args: called.append(1) or {"pong": True}})
    reply = "接続できました。応答: " + " ".join(text.split())[:60]
    if called and text2:
        flash(reply + "／道具の呼び出し（tool calling）も通りました", "success")
    else:
        flash(reply + "／道具の呼び出しは通りませんでした（" + (_LAST_ERROR["text"] or "tools が中継されていない可能性") + "）。聞き取りは道具なしで動きます", "warning")
    return redirect(url_for("admin.index"))

# ----- メール設定（手順書の送り先） -----
def _save_mail_form():
    f = request.form
    Setting.set("mail_host", (f.get("host") or "").strip()[:200])
    Setting.set("mail_port", str(_mail_int(f.get("port"), 25, 1, 65535)))
    Setting.set("mail_timeout", str(_mail_int(f.get("timeout"), 20, 1, 300)))
    Setting.set("mail_sender", (f.get("sender") or "").strip()[:200])
    Setting.set("mail_sender_name", (f.get("sender_name") or "").strip()[:100])
    Setting.set("mail_body_header", (f.get("body_header") or "").replace("\r\n", "\n").strip("\n")[:2000])
    Setting.set("mail_show_sender", "1" if f.get("show_sender") else "0")
    Setting.set("mail_request_to", "\n".join(mail_addresses(f.get("request_to")))[:2000])
    Setting.set("mail_dry_run", "1" if f.get("dry_run") else "0")
    db.session.commit()


@bp_admin.route("/mail")
def mail_page():
    s = mail_settings()
    return render_template("admin/mail.html", m=s, problems=mail_problems(s), status=mail_status_text(s), security=mail_security_label(s),
                           sample=mail_body("（ここに本文が入ります）", "送信者: 氏名（ユーザーID: 000000）", s), records=mail_log(),
                           portal_name=mail_portal_name(), outbox=mail_outbox_label())


@bp_admin.post("/mail")
def save_mail():
    _save_mail_form()
    flash("メール設定を保存しました。", "success")
    return redirect(url_for("admin.mail_page"))


@bp_admin.post("/mail/test")
def test_mail_connection():
    _save_mail_form()
    ok, message = mail_test_connection()
    flash(message, "success" if ok else "danger")
    return redirect(url_for("admin.mail_page"))


@bp_admin.post("/mail/test-send")
def mail_test_send():
    _save_mail_form()
    s = mail_settings()
    user = session.get("user") or {}
    body = "\n".join([
        "これは 管理 → メール設定 から送ったテストメールです。",
        "このメールが届けば、「手順書を送り登録」の依頼もここに届きます。",
        "",
        f"送信サーバー: {s.host or '（なし）'}:{s.port}（{mail_security_label(s)}）",
        "送った日時: " + datetime.now().strftime("%Y/%m/%d %H:%M"),
    ])
    try:
        rec = send_mail("テストメール", f"【テスト】{mail_portal_name()} のメール送信", body, sender_line=f"送信者: 管理者（ログインID: {user.get('emp_id', '')}）")
    except MailError as e:
        flash("送れませんでした: " + str(e), "danger")
    else:
        flash(rec["message"] + "。", "success")
    return redirect(url_for("admin.mail_page"))

# ----- Gr・役割（職場マスタ） -----
@bp_admin.post("/workplace/add")
def add_workplace():
    name = (request.form.get("name") or "").strip()
    if not name:
        flash("Gr・役割名を入力してください。", "danger")
    elif Workplace.query.filter_by(name=name).first():
        flash("同じ名前のGr・役割があります。", "warning")
    else:
        db.session.add(Workplace(name=name, sort=(db.session.query(db.func.max(Workplace.sort)).scalar() or 0) + 1))
        db.session.commit()
        flash("Gr・役割を追加しました。", "success")
    return redirect(url_for("admin.index"))

_WORKPLACE_USERS = (("業務", "件", Task), ("月次の回答", "件", MonthlyResponse), ("対象者", "人", Employee), ("「自動化したい業務を登録」の回答者", "人", Respondent))


def _workplace_usage():
    usage = defaultdict(list)
    for label, unit, model in _WORKPLACE_USERS:
        for wp_id, n in db.session.query(model.workplace_id, db.func.count(model.id)).filter(model.workplace_id.isnot(None)).group_by(model.workplace_id).all():
            usage[wp_id].append(f"{label} {n} {unit}")
    return usage

@bp_admin.post("/workplace/<int:workplace_id>/update")
def update_workplace(workplace_id):
    w = _get_or_404(Workplace, workplace_id)
    name = (request.form.get("name") or "").strip()
    if not name:
        flash("Gr・役割名を入力してください。", "danger")
    elif Workplace.query.filter(Workplace.name == name, Workplace.id != w.id).first():
        flash("同じ名前のGr・役割があります。", "warning")
    elif name != w.name:
        remember_workplace_name(w.id, w.name, name)
        w.name = name
        db.session.commit()
        flash("Gr・役割名を変更しました。前の名前で書かれた業務の相手・前後の業務・受け取り元も、業務マップではこのGr・役割として扱います。", "success")
    return redirect(url_for("admin.index"))

@bp_admin.post("/workplace/<int:workplace_id>/delete")
def delete_workplace(workplace_id):
    w = _get_or_404(Workplace, workplace_id)
    used = _workplace_usage().get(w.id)
    if used:
        flash(f"「{w.name}」は使われているため削除できません（{'・'.join(used)}）。名前を変えるときは、Gr・役割名を直して保存してください。", "warning")
    else:
        db.session.delete(w)
        db.session.commit()
        flash("Gr・役割を削除しました。", "info")
    return redirect(url_for("admin.index"))

# ----- 人財一覧（employees テーブル） -----
MEMBER_COLUMNS = [
    ("excluded", "対象外", ""),
    ("id", "ユーザーID", ""),
    ("name", "氏名", ""),
    ("wp", "Gr・役割", ""),
    ("pat", "勤務形態", ""),
    ("team", "班", ""),
    ("tasks", "自動化したい業務（件）", ""),
    ("task_names", "自動化したい業務名", "登録した業務すべて（登録した順）。名前を押すと案件詳細を開きます。"),
    ("checked", "一緒にやってみたい（件）", f"「自動化したい業務を登録」で「{SELF_IMPROVE_YES}」にチェックした業務の数"),
    ("accompanied", "伴走（件）", "担当区分が「自主改善」の業務のうち、開始より先に進んだか、改善チームが手を付けたものの数"),
    ("answers", "月次の回答数", ""),
    ("stance", "月次：改善の進め方（最新）", "月次アンケートの「" + next(q["text"] for q in MONTHLY_CORE_QUESTIONS if q["key"] == "stance") + "」の、空でない直近の答え"),
    ("stance_month", "月次：進め方を答えた月", ""),
    ("self_count", "月次：自分で／一緒にの回数", f"月次アンケートで「{STANCE_SELF}」か「{STANCE_TOGETHER}」と答えた回数（すべての月度の合計）"),
    ("wants", "月次：なくしたい業務（最新）", "月次アンケートで挙げた、なくしたい・自動化したい業務の名前（業務名を書いた、いちばん新しい回答のもの）"),
    ("wants_month", "月次：なくしたい業務を挙げた月", ""),
]
MEMBER_NUMERIC = {"tasks", "checked", "accompanied", "answers", "self_count"}
MEMBER_TEXT_FILTERS = {"id", "name", "task_names", "wants"}


def _member_payload():
    rows = member_rows()
    periods = member_periods()
    for r in rows:
        r["cells"] = [(p, member_status(r, p)) for p in periods]
    return rows, periods, member_stats(rows, periods), len([r for r in rows if r["emp"].active])

@bp_admin.route("/employees")
def employees():
    rows, periods, stats, active = _member_payload()
    dx_all = dx_people(include_excluded=True)
    by_key = {p["key"][1]: p for p in dx_all if p["key"][0] == "id"}
    for r in rows:
        r["dx"] = by_key.get(emp_key(r["emp"].emp_id))
    stance_options = C.STANCE_OPTIONS
    months = lambda key: [(x, period_label(x)) for x in sorted({r["dx"][key] for r in rows if r["dx"] and r["dx"][key]}, reverse=True)]
    names = [w.name for w in _workplaces()]
    used = {r["workplace"] for r in rows if r["workplace"]}
    wp = db.session.get(Workplace, request.args.get("workplace_id", type=int) or 0)
    same = lambda values: [(x, x) for x in values]
    count = lambda unit: [("0", f"0 {unit}"), ("1", f"1 {unit}以上")]
    filter_options = {
        "excluded": [("1", "対象外"), ("0", "対象")],
        "wp": same([n for n in names if n in used] + sorted(used - set(names))) + [("-", "（未設定）")],
        "pat": same(C.WORK_PATTERNS) + [("-", "（未設定）")],
        "team": same(C.SHIFT_TEAMS) + [("-", "（なし）")],
        "tasks": count("件"), "checked": count("件"), "accompanied": count("件"), "answers": count("回"), "self_count": count("回"),
        "stance": same(stance_options) + [("-", "（回答なし）")],
        "stance_month": months("stance_period") + [("-", "（回答なし）")],
        "wants_month": months("monthly_wants_period") + [("-", "（なし）")],
    }
    filter_selected = {"wp": [wp.name] if wp is not None else []}
    return render_template(
        "admin/employees.html",
        rows=rows,
        periods=periods,
        stats=stats,
        active_count=active,
        stance_rank={opt: i for i, opt in enumerate(stance_options)},
        filter_options=filter_options,
        filter_selected=filter_selected,
        demo_real=demo_ids_with_real_data(),
    )

@bp_admin.post("/employees/<int:employee_id>/toggle")
def toggle_employee(employee_id):
    e = _get_or_404(Employee, employee_id)
    data = _json_body()  # JSON でない送信（フォーム）は空で、いまの逆にする
    set_member_excluded(e, bool(data["excluded"]) if "excluded" in data else e.active is not False)
    db.session.commit()
    if _wants_json():
        rows, periods, stats, active = _member_payload()
        row = next((r for r in rows if r["emp"].id == e.id), None)
        return jsonify({"success": True, "active": e.active, "active_count": active, "excluded_count": len(rows) - active,
                        "stats": [dict(period=p, **stats[p]) for p in periods], "cells": [st for _p, st in row["cells"]] if row else []})
    return redirect(url_for("admin.employees"))

@bp_admin.post("/employees/<int:employee_id>/delete")
def delete_employee(employee_id):
    e = _get_or_404(Employee, employee_id)
    key = emp_key(e.emp_id)
    has_tasks = any(emp_key(r.emp_id) == key and r.tasks for r in Respondent.query.all())
    if has_tasks or any(emp_key(x) == key for (x,) in db.session.query(MonthlyResponse.emp_id).distinct().all()):
        flash(f"{e.emp_id} は月次アンケートの回答か自動化したい業務の登録があるため削除できません（削除しても次の起動で一覧に戻ります）。回答率の分母から外すときは「対象外」にチェックしてください。", "warning")
        return redirect(url_for("admin.employees"))
    db.session.delete(e)
    db.session.commit()
    flash(f"{e.emp_id} を人財一覧から削除しました。", "info")
    return redirect(url_for("admin.employees"))

# ----- 業務マップの区分 -----
@bp_admin.route("/map-vocab")
def map_vocab_page():
    return render_template(
        "admin/map_vocab.html", vocab_json=_script_json(vocab_public()),
        choices_json=_script_json({"icons": ICON_CHOICES, "shapes": SHAPE_CHOICES, "directions": DIRECTION_CHOICES, "kinds": METHOD_KIND_CHOICES, "users": USER_CHOICES}),
    )

@bp_admin.post("/map-vocab")
def map_vocab_save():
    data = _json_body()
    if data.get("reset"):
        Setting.set(MAP_VOCAB_KEY, json.dumps({"_seq": map_vocab().get("_seq", 0)}))
    else:
        posted = data.get("vocab") if isinstance(data.get("vocab"), dict) else {}
        posted = dict(posted, _seq=max(int(map_vocab().get("_seq") or 0), int(posted.get("_seq") or 0) if str(posted.get("_seq") or "0").isdecimal() else 0))
        Setting.set(MAP_VOCAB_KEY, json.dumps(_clean_vocab(posted), ensure_ascii=False))
    db.session.commit()
    return jsonify({"success": True, "vocab": vocab_public()})

@bp_admin.post("/map-vocab/try")
def map_vocab_try():
    data = _json_body()
    vocab = _compile_vocab(_clean_vocab(data.get("vocab"))) if isinstance(data.get("vocab"), dict) else map_vocab()
    text = str(data.get("text") or "")[:200]
    medium = medium_of(text, vocab=vocab)
    who = who_of(text, "", vocab)
    role, method = field_role(text, vocab)
    handoff = handoff_of(text, vocab=vocab)
    name = lambda g, k: next((r["label"] for r in vocab[g] if r["key"] == k), "")
    return jsonify({
        "medium": name("media", medium), "who": (name("actors", who["actor"]) or "未確認") + (f"（{who['label']}）" if who["label"] else ""),
        "method": name("methods", method) or "（当てはまらない）",
        "role": {"line": "線の方法にする", "both": "情報の箱にして、線の方法にもする", "box": "情報の箱にする"}[role],
        "handoff": vocab["handoff"][handoff]["label"] if handoff in vocab["handoff"] else "（決まらない）",
    })

# ----- AI の聞き取り（自動化したい業務を登録）の設定 -----
def _intake_choices():
    return {"fixed_keys": [k for k, *_rest in INTAKE_ITEMS], "labels": {k: label for k, label, *_rest in INTAKE_ITEMS},
            "fixed_chips": INTAKE_FIXED_CHIPS, "when": INTAKE_WHEN,
            "elements": {k: label for k, label, _t in INTAKE_ELEMENTS}, "tools": {k: label for k, label, _t in INTAKE_TOOL_LINES},
            "limits": INTAKE_RULE_LIMITS, "work_patterns": C.WORK_PATTERNS, "custom_max": INTAKE_CUSTOM_MAX}

@bp_admin.route("/intake")
def intake_page():
    return render_template("admin/intake.html", intake_json=_script_json(_intake_config()), choices_json=_script_json(_intake_choices()))

@bp_admin.post("/intake")
def intake_save():
    data = _json_body()
    cfg = data.get("config") if isinstance(data.get("config"), dict) else {}
    fixed = {k for k, *_rest in INTAKE_ITEMS}
    custom = [x for x in (cfg.get("items") if isinstance(cfg.get("items"), list) else []) if isinstance(x, dict) and str(x.get("key") or "") not in fixed]
    if not data.get("reset"):
        if any(not str(x.get("label") or "").strip() for x in custom):
            return _json_error("項目名が空の質問があります。項目名を入れるか、その行を削除してください")
        if len(custom) > INTAKE_CUSTOM_MAX:
            return _json_error(f"追加できる質問は {INTAKE_CUSTOM_MAX} 個までです")
    Setting.set(INTAKE_CONFIG_KEY, "" if data.get("reset") else json.dumps(_clean_intake_config(data.get("config")), ensure_ascii=False))
    db.session.commit()
    return jsonify({"success": True, "config": _intake_config()})

@bp_admin.post("/intake/preview")
def intake_preview():
    data = _json_body()
    cfg = _clean_intake_config(data.get("config")) if isinstance(data.get("config"), dict) else _intake_config()
    return jsonify({"prompt": _intake_prompt(str(data.get("work_pattern") or "") or None, cfg)})

# ----- 活動目的 -----
def _purpose_form(content):
    """編集の欄: 章とリンクを決まった数まで空きで埋める"""
    blank = {"label": "", "to": ""}
    chapters = [dict(ch, links=ch["links"] + [blank] * (PURPOSE_LINKS_PER - len(ch["links"]))) for ch in content["chapters"]]
    chapters += [{"title": "", "text": "", "links": [blank] * PURPOSE_LINKS_PER}] * (PURPOSE_CHAPTERS - len(chapters))
    return render_template("admin/purpose.html", p=dict(content, chapters=chapters), targets=PURPOSE_TARGETS, limits=PURPOSE_MAX)


# ----- 画面の文言とタブ（ヘッダーのタブの名前・並び、「自動化したい業務を登録」の入口の文言） -----
@bp_admin.route("/screen")
def screen_page():
    rows = lambda admin: [{"key": k, "default": NAV_DEFAULT[k], "value": _saved_text("tabs", k, ""), "note": NAV_NOTE.get(k, "")} for k in tab_order(admin)]
    entry = [{"key": k, "name": name, "default": text, "limit": limit, "value": _saved_text("entry", k, "")} for k, name, text, limit in ENTRY_TEXTS]
    return render_template("admin/screen.html", user_tabs=rows(False), admin_tabs=rows(True), entry=entry, tab_limit=TAB_LIMIT)


@bp_admin.post("/screen")
def save_screen():
    f = request.form
    if f.get("reset"):
        Setting.set(SCREEN_TEXTS_KEY, "")
        db.session.commit()
        flash("ヘッダーのタブと入口の文言を、最初の名前と並びに戻しました。", "success")
        return redirect(url_for("admin.screen_page"))
    tabs = {k: (f.get("tab_" + k) or "").strip()[:TAB_LIMIT] for k in NAV_DEFAULT}
    entry = {k: (f.get("entry_" + k) or "").strip()[:limit] for k, _name, _text, limit in ENTRY_TEXTS}
    data = {
        "tabs": {k: v for k, v in tabs.items() if v and v != NAV_DEFAULT[k]},
        "order_user": [k for k in f.getlist("order_user") if k in NAV_DEFAULT],
        "order_admin": [k for k in f.getlist("order_admin") if k in NAV_DEFAULT],
        "entry": {k: v for k, v in entry.items() if v and v != ENTRY_DEFAULT[k]},
    }
    Setting.set(SCREEN_TEXTS_KEY, json.dumps(data, ensure_ascii=False))
    db.session.commit()
    flash("ヘッダーのタブと入口の文言を保存しました。", "success")
    return redirect(url_for("admin.screen_page"))


# ----- 利用者向けダッシュボード -----
@bp_admin.route("/dashboard")
def public_dashboard_page():
    return render_template("admin/dashboard.html", groups=DASH_ITEMS, chosen=set(public_dashboard_items()))


@bp_admin.post("/dashboard")
def save_public_dashboard():
    if request.form.get("reset"):
        Setting.set(PUBLIC_DASH_KEY, "")
        flash("利用者向けダッシュボードを、最初の選び方に戻しました。", "success")
    else:
        chosen = [key for key in DASH_KEYS if key in set(request.form.getlist("items"))]
        Setting.set(PUBLIC_DASH_KEY, json.dumps(chosen, ensure_ascii=False))
        flash("利用者向けダッシュボードに出す項目を保存しました。" if chosen else "利用者向けダッシュボードに出す項目がないので、利用者のナビに「ダッシュボード」は出しません。", "success")
    db.session.commit()
    return redirect(url_for("admin.public_dashboard_page"))


@bp_admin.route("/purpose")
def purpose_page():
    return _purpose_form(purpose_content())


@bp_admin.post("/purpose")
def save_purpose():
    f = request.form
    if f.get("reset"):
        Setting.set(PURPOSE_KEY, "")
        db.session.commit()
        flash("「活動目的」を最初の文に戻しました。", "success")
        return redirect(url_for("admin.purpose_page"))
    content = _clean_purpose({
        "headline": f.get("headline"), "accent": f.get("accent"), "lead": f.get("lead"), "closing": f.get("closing"),
        "vision": f.get("vision"), "vision_text": f.get("vision_text"),
        "chapters": [{"title": f.get(f"ch{i}_title"), "text": f.get(f"ch{i}_text"),
                      "links": [{"label": f.get(f"ch{i}_link{j}_label"), "to": f.get(f"ch{i}_link{j}_to")}
                                for j in range(PURPOSE_LINKS_PER)]} for i in range(PURPOSE_CHAPTERS)]})
    problem = ""
    if not (content["headline"] or content["accent"]):
        problem = "大きな見出しが空です。1行目か2行目のどちらかを入れてください。"
    elif any(x["label"] and not x["to"] for ch in content["chapters"] for x in ch["links"]):
        problem = "行き先を選んでいないリンクがあります。行き先を選ぶか、表示する文字を消してください。"
    if problem:
        flash(problem, "danger")
        return _purpose_form(content), 400
    Setting.set(PURPOSE_KEY, json.dumps(content, ensure_ascii=False))
    db.session.commit()
    flash("「活動目的」を保存しました。", "success")
    return redirect(url_for("admin.purpose_page"))

# ----- デモデータ -----
@bp_admin.post("/demo/load")
def load_demo():
    n = seed_demo()
    people = Employee.query.filter_by(is_demo=True).count()
    flash(f"デモデータを投入しました（業務 {n} 件、人財一覧のデモの{people}人と月次アンケート4か月分を含む）。", "success")
    return redirect(url_for("main.index"))

@bp_admin.post("/demo/clear")
def remove_demo():
    clear_demo()
    kept = list(demo_ids_with_real_data().values())
    flash("デモデータを削除しました。", "info")
    if kept:
        who = "、".join(" ".join(x for x in (p["emp_id"], p["name"]) if x) + f"（{p['detail']}）" for p in kept)
        flash(f"デモのユーザーIDで本物の業務・回答がある人は消さずに残しました: {who}。人財一覧のその行に印を付けています。回答率に入れないときは対象外にしてください。", "warning")
    return redirect(url_for("admin.index"))

# ===== 画面: 月次アンケート =====
bp_monthly = Blueprint("monthly", __name__, url_prefix="/monthly")

_PERIOD_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")
QUESTION_TYPES = ("choice", "text", "list")


def current_period():
    return datetime.now().strftime("%Y-%m")

def parse_period(value):
    value = (value or "").strip()
    return value if _PERIOD_RE.match(value) else current_period()

def answerable_periods():
    cur = current_period()
    prev = shift_period(cur, -1)
    periods = [cur]
    if MonthlySurvey.query.filter_by(period=prev).first() is not None:
        periods.append(prev)
    return periods

def public_period(value):
    period = parse_period(value)
    return period if period in answerable_periods() else current_period()

CLOSED_PERIOD_MSG = "この月度の回答は受け付けていません。ページを開き直してください"

def _requested_period(value):
    """回答を受け付ける月度と、受け付けていない月度を指定されたか"""
    requested = str(value or "").strip()
    period = public_period(requested)
    return period, bool(requested) and requested != period

def shift_period(period, months):
    y, m = (int(x) for x in period.split("-"))
    y, m = divmod(y * 12 + m - 1 + months, 12)
    return f"{y:04d}-{m + 1:02d}"

def default_questions():
    return [_core_copy(q) for q in C.MONTHLY_CORE_QUESTIONS]

def questions_for_new(period):
    prev = MonthlySurvey.query.filter(MonthlySurvey.period < period).order_by(MonthlySurvey.period.desc()).first()
    return prev.questions if prev else default_questions()

def get_or_create_survey(period):
    survey = MonthlySurvey.query.filter_by(period=period).first()
    if survey is None:
        survey = MonthlySurvey(period=period, is_active=True)
        survey.set_questions(questions_for_new(period))
        db.session.add(survey)
        db.session.commit()
    return survey

SURVEY_LOCKED_MSG = "今月と過去の月度の設問は変更できません（すでに回答した人のデータと対応が取れなくなるため）。変えるときは来月以降の月度で変更してください。"


def survey_locked(period):
    return period <= current_period()

def option_labels(q):
    options = list(q.get("options") or [])
    labels = q.get("labels")
    if not isinstance(labels, list) or len(labels) != len(options):
        return options
    return [str(x or "").strip() or o for x, o in zip(labels, options)]

def option_label(q, value):
    return dict(zip(q.get("options") or [], option_labels(q))).get(value, value)

def question_numbers(questions):
    nos, subs, out, main = {}, Counter(), {}, 0
    for q in questions:
        dep = q.get("depends") if isinstance(q.get("depends"), dict) else {}
        if dep.get("key") and not dep.get("main"):
            grp = (dep["key"], tuple(dep.get("show_if") or []))
            subs[grp] += 1
            out[q["key"]] = f"{nos.get(dep['key'], '?')}-{subs[grp] + 1}"
        else:
            main += 1
            nos[q["key"]] = main
            out[q["key"]] = str(main)
    return out

def _wants_json():
    return request.is_json or "application/json" in (request.headers.get("Accept") or "")

def _response_for(period, emp_id):
    return MonthlyResponse.query.filter(MonthlyResponse.period == period, same_emp_id(MonthlyResponse.emp_id, emp_id)).first()

# ----- 回答（ログイン不要） -----
@bp_monthly.route("/")
def form():
    period = public_period(request.args.get("period"))
    survey = get_or_create_survey(period)
    emp_id = norm_emp_id(request.args.get("emp"))
    info = lookup(emp_id)
    return render_template(
        "monthly/form.html",
        period=period,
        period_label=period_label(period),
        survey=survey,
        questions=survey.questions,
        emp_id=emp_id,
        existing=_response_for(period, info["emp_id"]) if info else None,
        workplaces=_workplaces(),
    )

@bp_monthly.post("/submit")
def submit():
    data = _json_body() if request.is_json else request.form
    period, closed = _requested_period(data.get("period"))
    if closed:
        if _wants_json():
            return _json_error(CLOSED_PERIOD_MSG, errors={"period": CLOSED_PERIOD_MSG})
        flash(CLOSED_PERIOD_MSG, "danger")
        return redirect(url_for("monthly.form"))
    survey = get_or_create_survey(period)
    workplace_id = _int_or(data.get("workplace_id") or 0, 0) or None
    work_pattern = str(data.get("work_pattern") or "").strip()
    shift_team = clean_team(work_pattern, data.get("shift_team"))
    emp_id, name, errors = _check_emp_id(data.get("emp_id"), "ユーザーIDを入力してください")
    if not workplace_id or db.session.get(Workplace, workplace_id) is None:
        errors["workplace_id"] = "Gr・役割を選んでください"
    if work_pattern not in C.WORK_PATTERNS:
        errors["work_pattern"] = "勤務形態を選んでください（普通勤務／交代勤務）"
    elif work_pattern == C.SHIFT_PATTERN and not shift_team:
        errors["shift_team"] = "班を選んでください（" + "・".join(C.SHIFT_TEAMS) + "）"
    raw = data.get("answers") if request.is_json else None
    answers = {}
    for q in survey.questions:
        key = q["key"]
        if isinstance(raw, dict):
            value = raw.get(key)
        elif q["type"] == "list" and hasattr(data, "getlist"):
            value = data.getlist("ans-" + key)
        else:
            value = data.get("ans-" + key)
        if isinstance(value, list):
            value = "\n".join(str(v).strip() for v in value if str(v).strip())
        value = value.strip() if isinstance(value, str) else ""
        if q["type"] == "choice":
            if value and value not in q.get("options", []):
                errors[key] = "選択肢から選んでください"
            elif not value and q.get("required"):
                errors[key] = "選択してください"
        elif not value and q.get("required"):
            errors[key] = "入力してください"
        answers[key] = value[:1000]
    for q in survey.questions:
        dep = q.get("depends") or {}
        if not dep.get("key"):
            continue
        parent = answers.get(dep["key"], "")
        show_if = dep.get("show_if")
        if show_if is not None and parent not in show_if:
            answers[q["key"]] = ""
            errors.pop(q["key"], None)
        elif dep.get("required") and not answers.get(q["key"]):
            errors[q["key"]] = "選択してください" if q["type"] == "choice" else "入力してください"
    comment = str(data.get("comment") or "").strip()[:500]
    if not survey.is_active:
        errors["survey"] = "この月度のアンケートは受け付けていません"
    if not errors and _response_for(period, emp_id):
        errors["answered"] = f"{period_label(period)}はすでに回答済みです（1人1回）"
    if errors:
        message = next(iter(errors.values()))
        if _wants_json():
            return _json_error(message, errors=errors)
        flash(message, "danger")
        return redirect(url_for("monthly.form", period=period, emp=emp_id or None))

    newest = period >= newest_period(emp_id)
    row = MonthlyResponse(
        period=period, emp_id=emp_id, name=name, workplace_id=workplace_id, work_pattern=work_pattern, shift_team=shift_team, survey_id=survey.id,
        answers_json=json.dumps(answers, ensure_ascii=False), comment=comment,
    )
    respondent = _respondent_for(emp_id)
    row.respondent_id = respondent.id if respondent else None
    if respondent is not None and newest:
        respondent.workplace_id = workplace_id
        respondent.work_pattern = work_pattern
        respondent.shift_team = shift_team
    register_member(emp_id, name, workplace_id if newest else None, work_pattern if newest else "", shift_team if newest else "")
    db.session.add(row)
    db.session.commit()
    wants = answers.get("wants") == "ある"
    if _wants_json():
        session.pop("monthly_last", None)
        return jsonify(
            {
                "success": True,
                "message": f"{period_label(period)}の回答を受け付けました。ご協力ありがとうございました。",
                "wants": wants,
                "wants_tasks": monthly_task_names(answers.get("wants_tasks")),
                "register_url": url_for("survey.start", emp=emp_id, src="monthly", m=row.id),
            }
        )
    session["monthly_last"] = row.id
    return redirect(url_for("monthly.done", period=period))

@bp_monthly.route("/done")
def done():
    period = public_period(request.args.get("period"))
    last = session.pop("monthly_last", None)
    row = db.session.get(MonthlyResponse, last) if last else None
    if row is not None and row.period != period:
        row = _response_for(period, row.emp_id)
    if row is None:
        return redirect(url_for("monthly.form", period=period))
    wants = monthly_task_names(row.answer("wants_tasks")) if row.answer("wants") == "ある" else []
    return render_template("monthly/done.html", period_label=period_label(period), row=row, wants_tasks=wants)

@bp_monthly.route("/api/employee/<emp_id>")
def api_employee(emp_id):
    period, closed = _requested_period(request.args.get("period"))
    emp_id = norm_emp_id(emp_id)
    if closed:
        return jsonify({"found": False, "closed": True, "emp_id": emp_id, "answered": False, "message": CLOSED_PERIOD_MSG})
    info = lookup(emp_id)
    if not info:
        return jsonify({"found": False, "emp_id": emp_id, "answered": False})
    answered = _response_for(period, info["emp_id"]) is not None
    if not info["active"]:
        return jsonify({"found": True, "excluded": True, "message": EMP_EXCLUDED, "answered": answered, "emp_id": info["emp_id"]})
    out = {"found": True, "answered": answered, "emp_id": info["emp_id"]}
    prefill = previous_choice(info["emp_id"])
    if prefill:
        out["prefill"] = prefill
    return jsonify(out)

# ----- 集計（要ログイン） -----
@bp_monthly.route("/results")
def results():
    view = request.args.get("view") or ("month" if request.args.get("period") else "trend")
    view = view if view in ("trend", "month") else "trend"
    loaded = _responses_by_period()
    periods = sorted(set(loaded[0]) | set(member_periods()))  # 回答のある月度に、設問セットがあって回答ゼロの月度も足す
    base = dict(view=view, periods=periods, metrics=C.SURVEY_METRICS)
    if view == "trend":
        last = periods[-1] if periods else current_period()
        to = parse_period(request.args.get("to") or last)
        start = parse_period(request.args.get("from") or (periods[-12] if len(periods) > 12 else (periods[0] if periods else last)))
        start, to = min(start, to), max(start, to)
        data = survey_trend_analysis([p for p in periods if start <= p <= to], loaded)
        chart = {"months": data["months"], "questions": [{"key": t["key"], "labels": t["labels"], "options": [x["option"] for x in t["series"]], "percents": [x["percents"] for x in t["series"]]} for t in data["questions"]],
                 "matrix": data["matrix"], "metrics": C.SURVEY_METRICS}
        return render_template("monthly/results.html", **base, start=start, to=to, data=data,
                               # 月度が少なくて「すべて」と同じ範囲になる「直近◯か月」は出さない（同じ範囲のボタンがいくつも選ばれた表示にならないように）
                               ranges=[(label, periods[-n] if n else (periods[0] if periods else start)) for n, label in C.SURVEY_RANGES if not n or len(periods) > n],
                               chart_json=_script_json(chart))
    surveys = MonthlySurvey.query.order_by(MonthlySurvey.period.desc()).all()
    default_period = periods[-1] if periods else (surveys[0].period if surveys else current_period())
    selected = parse_period(request.args.get("period") or default_period)
    survey = MonthlySurvey.query.filter_by(period=selected).first()
    responses = MonthlyResponse.query.filter_by(period=selected).order_by(MonthlyResponse.workplace_id, MonthlyResponse.name).all()
    month = survey_month_analysis(selected, survey, loaded)
    month_periods = sorted({x.period for x in surveys} | set(periods), reverse=True)
    i = month_periods.index(selected) if selected in month_periods else -1
    return render_template(
        "monthly/results.html", **base, month=month, survey=survey, selected=selected, selected_label=period_label(selected),
        month_periods=month_periods, newer=month_periods[i - 1] if i > 0 else None, older=month_periods[i + 1] if 0 <= i < len(month_periods) - 1 else None,
        responses=responses, stats=monthly_question_stats(survey, responses) if survey else [],
        comments=[r for r in responses if (r.comment or "").strip()], qnos=question_numbers(survey.questions) if survey else {},
        choice_keys=[q["key"] for q in (survey.questions if survey else []) if q["type"] == "choice"],
        chart_json=_script_json({"groups": month["groups"], "hours": month["hours"], "cross": month["cross"]}),
    )

# ----- 設問の編集（要ログイン） -----
@bp_monthly.route("/admin")
def survey_admin():
    period = parse_period(request.args.get("period"))
    cur = current_period()
    survey = MonthlySurvey.query.filter_by(period=period).first()
    surveys = MonthlySurvey.query.order_by(MonthlySurvey.period.desc()).all()
    counts = dict(db.session.query(MonthlyResponse.period, db.func.count(MonthlyResponse.id)).group_by(MonthlyResponse.period).all())
    answerable = answerable_periods()
    if survey is not None:
        questions = survey.questions
    else:
        questions = questions_for_new(period) if period >= cur else []
    nxt = shift_period(cur, 1)
    return render_template(
        "monthly/admin.html",
        period=period,
        period_label=period_label(period),
        survey=survey,
        is_active=survey.is_active if survey is not None else True,
        questions_json=_script_json(questions),
        has_questions=bool(questions),
        core_keys=sorted(C.MONTHLY_CORE_KEYS),
        surveys=surveys,
        counts=counts,
        response_count=counts.get(period, 0),
        prev_period=shift_period(period, -1),
        prev_label=period_label(shift_period(period, -1)),
        current_period=cur,
        locked=survey_locked(period),
        can_toggle=period > cur or period in answerable,
        answerable=answerable,
        next_period=nxt,
        next_label=period_label(nxt),
    )

@bp_monthly.route("/admin/questions")
def survey_admin_questions():
    which = (request.args.get("period") or "default").strip()
    if which == "default":
        return jsonify({"questions": default_questions(), "label": "基本設問"})
    period = parse_period(which)
    survey = MonthlySurvey.query.filter_by(period=period).first()
    if survey is None:
        return jsonify({"questions": None, "message": f"{period_label(period)}の設問はありません"})
    return jsonify({"questions": survey.questions, "label": survey.period_label})

def _clean_questions(items):
    core = {q["key"]: q for q in C.MONTHLY_CORE_QUESTIONS}
    cleaned, seen = [], set()
    for i, q in enumerate(items or [], start=1):
        if not isinstance(q, dict):
            return None, f"設問{i}の形式が不正です"
        text = str(q.get("text") or "").strip()
        if not text:
            return None, f"設問{i}の文章を入力してください"
        key = str(q.get("key") or "").strip()
        if key in core:
            if key in seen:
                return None, f"設問{i}のキーが重複しています"
            seen.add(key)
            base = core[key]
            item = {"key": key, "type": base["type"], "text": text[:200], "required": bool(base.get("required"))}
            if base["type"] == "choice":
                item["options"] = list(base["options"])
                raw = q.get("labels")
                if isinstance(raw, list) and len(raw) == len(base["options"]):
                    labels = [str(x or "").strip()[:60] or o for x, o in zip(raw, base["options"])]
                    if len(set(labels)) != len(labels):
                        return None, f"設問{i}「{text[:20]}」の選択肢の表現が重複しています"
                    if any(lb in base["options"] and lb != o for lb, o in zip(labels, base["options"])):
                        return None, f"設問{i}「{text[:20]}」の選択肢の表現を、ほかの選択肢と同じ言葉にはできません（意味が入れ替わるため）"
                    if labels != item["options"]:
                        item["labels"] = labels
            else:
                item["placeholder"] = str(q.get("placeholder") or base.get("placeholder") or "").strip()[:100]
            if base.get("depends"):
                item["depends"] = dict(base["depends"])
            cleaned.append(item)
            continue
        qtype = q.get("type") if q.get("type") in QUESTION_TYPES else "choice"
        if not re.match(r"^[A-Za-z0-9_]{1,40}$", key):
            key = "q_" + secrets.token_hex(3)
        if key in seen:
            return None, f"設問{i}のキーが重複しています"
        seen.add(key)
        item = {"key": key, "type": qtype, "text": text[:200], "required": bool(q.get("required"))}
        if qtype == "choice":
            options = [str(o).strip()[:60] for o in (q.get("options") or []) if str(o).strip()]
            if len(options) < 2 or len(options) > 7:
                return None, f"設問{i}「{text[:20]}」の選択肢は2〜7個にしてください"
            if len(set(options)) != len(options):
                return None, f"設問{i}「{text[:20]}」の選択肢が重複しています"
            item["options"] = options
        else:
            item["placeholder"] = str(q.get("placeholder") or "").strip()[:100]
        cleaned.append(item)
    missing = [q["text"] for q in C.MONTHLY_CORE_QUESTIONS if q["key"] not in seen]
    if missing:
        return None, "基本設問は外せません: " + "、".join(missing)
    return _core_in_order(cleaned), None

@bp_monthly.post("/admin/save")
def survey_admin_save():
    data = _json_body()
    period = parse_period(data.get("period"))
    if survey_locked(period):
        return _json_error(SURVEY_LOCKED_MSG)
    questions, error = _clean_questions(data.get("questions"))
    if error:
        return _json_error(error)
    survey = get_or_create_survey(period)
    survey.set_questions(questions)
    if "is_active" in data:
        survey.is_active = bool(data["is_active"])
    db.session.commit()
    return jsonify({"success": True, "message": f"{period_label(period)}の設問を保存しました（{len(questions)}問）。", "count": len(questions)})

@bp_monthly.post("/admin/active")
def survey_admin_active():
    data = _json_body()
    period = parse_period(data.get("period"))
    if period < current_period() and period not in answerable_periods():
        return _json_error("この月度はもう回答を受け付けられません（回答できるのは今月と前月だけです）")
    survey = get_or_create_survey(period)
    survey.is_active = bool(data.get("is_active"))
    db.session.commit()
    return jsonify({"success": True, "is_active": survey.is_active, "message": f"{period_label(period)}の回答を" + ("受け付けるようにしました。" if survey.is_active else "止めました。")})

@bp_monthly.post("/admin/<int:survey_id>/delete")
def survey_admin_delete(survey_id):
    survey = _get_or_404(MonthlySurvey, survey_id)
    if survey_locked(survey.period):
        flash("今月と過去の月度の設問セットは削除できません。", "warning")
    elif MonthlyResponse.query.filter_by(period=survey.period).count():
        flash("回答がある月度の設問は削除できません。", "warning")
    else:
        db.session.delete(survey)
        db.session.commit()
        flash(f"{survey.period_label}の設問セットを削除しました。", "success")
    return redirect(url_for("monthly.survey_admin", period=current_period()))

# ===== 画面: CSV出力（アプリのデータを CSV で出す。ほかの画面に CSV のボタンは置かない） =====
bp_export = Blueprint("export", __name__, url_prefix="/export")


def _csv_bytes(header, rows):
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(header)
    w.writerows(rows)
    return buf.getvalue().encode("utf-8-sig")


def export_tasks():
    header = [
        "ID", "業務名", "回答者", "Gr・役割", "目的", "アウトプット", "利用者", "利用者補足", "入力情報", "入力情報補足",
        "前の業務", "後の業務", "関わる人・部署", "情報の受取元",
        "頻度", "1回あたり時間", "担当人数", "月間時間(分)", "使用ツール", "作業の性質", "困りごと", "困りごと補足",
        "改善の希望", "自分で改善", "ステータス", "進捗段階", "段階更新日", "案件進捗のひとこと", "改善方針", "担当区分", "担当者", "手順完了", "改善後月間時間(分)", "削減(分/月)",
        "担当者確認", "AI優先度", "AIフラグ", "AI要約", "登録日", "勤務", "手順（聞き取り）", "AI推定の項目",
        "分からなかったこと", "改善後の流れ（AI案）", *[f"ECRSメモ {label}" for _key, label, _q in C.ECRS], "改善内容・結果", "確認者",
    ]
    rows = []
    for t in Task.query.order_by(Task.id).all():
        extra = t.ai_extra_dict
        rows.append([
            t.id, t.name, t.respondent.name if t.respondent else "", t.workplace.name if t.workplace else "",
            t.purpose, t.output, "・".join(t.output_users_list), t.output_users_note,
            "・".join(t.inputs_list), t.inputs_note, t.prev_task, t.next_task,
            t.actors, t.info_from,
            t.frequency, t.duration, t.headcount,
            t.monthly_minutes, "・".join(t.tools_list), "・".join(t.nature_list), "・".join(t.pains_list), t.pains_note,
            t.wish, t.self_improve or C.SELF_IMPROVE_UNCHECKED, t.status, t.stage_name, t.stage_since.strftime("%Y-%m-%d") if t.stage_since else "", t.progress_note,
            t.decision, t.assignment, t.assignee, "・".join(str(s) for s in t.steps_done_list),
            "" if t.after_minutes is None else t.after_minutes, t.saved_minutes, "済" if t.verified else "",
            t.ai_priority or "", "・".join(t.ai_flags_list), (f"［{t.ai_stale_note}］" if t.ai_stale_note else "") + (t.ai_summary or ""),
            t.created_at.strftime("%Y-%m-%d %H:%M") if t.created_at else "",
            t.shift or "", "\n".join(_step_line(x) for x in t.steps), "・".join(t.ai_fields_list),
            "・".join(extra.get("unknowns") or []), (f"［{t.ai_plan_note}］" if t.ai_plan_note and extra.get("tobe_steps") else "") + " → ".join(extra.get("tobe_steps") or []),
            *[getattr(t, "ecrs_" + key) or "" for key, _label, _q in C.ECRS],
            t.result_note or "", t.verified_by or "",
        ])
    return header, rows


def _step_line(x):
    line = f"{x.get('no')}. {x.get('action') or ''}" + (f"［{x['system']}］" if x.get("system") else "") + (f" → {x['output']}" if x.get("output") else "")
    if x.get("to"):
        line += f"（{x['to']}へ" + (f"・{x['how']}" if x.get("how") else "") + "）"
    return line


def _receive_text(x):
    return "、".join(f"{r['from']}{'：' if r['from'] and r['what'] else ''}{r['what']}" + (f"（{r['how']}）" if r["how"] else "") for r in step_receives(x))


def export_steps():
    header = ["業務ID", "業務名", "手順", "やること", "だれ（本人以外のとき）", "受け取り（どこから：何を（どのように））", "使う・入力するシステム", "元になる情報", "受け取り方",
              "できるもの", "渡す相手", "渡し方", "使いみち"]
    rows = []
    for t in Task.query.order_by(Task.id).all():
        for x in t.steps:
            rows.append([t.id, t.name, x.get("no") or "", x.get("action") or "", x.get("who") or "", _receive_text(x), x.get("system") or "", x.get("input") or "",
                         x.get("how_from") or "", x.get("output") or "", x.get("to") or "", x.get("how") or "", x.get("use") or ""])
    return header, rows


def export_stage_logs():
    header = ["業務ID", "業務名", "段階", "日時", "担当者"]
    rows = []
    for log_row in StageLog.query.order_by(StageLog.task_id, StageLog.at, StageLog.id).all():
        t = log_row.task
        rows.append([log_row.task_id, t.name if t else "", t.stage_label(log_row.stage) if t else C.STAGE_NAMES.get(log_row.stage, log_row.stage),
                     log_row.at.strftime("%Y-%m-%d %H:%M") if log_row.at else "", log_row.by or ""])
    return header, rows


MEMBER_STATUS_TEXT = {"yes": "回答", "no": "未回答", "out": "対象外", "before": "対象前"}


def export_members():
    rows_m, periods, _stats, _active = _member_payload()
    header = ["ユーザーID", "氏名", "Gr・役割", "勤務形態", "班", "対象", "対象外にした日", "人財一覧に載った日", "自動化したい業務（件）", "月次の回答数（回）"] + [f"{p[:4]}年{int(p[5:])}月" for p in periods]
    rows = []
    for r in rows_m:
        e = r["emp"]
        rows.append([e.emp_id, e.name or "", r["workplace"], r["work_pattern"], r["shift_team"], "対象外" if e.active is False else "対象",
                     e.excluded_at.strftime("%Y-%m-%d") if e.active is False and e.excluded_at else "", e.created_at.strftime("%Y-%m-%d") if e.created_at else "",
                     r["considered"], len(r["answered"])] + [MEMBER_STATUS_TEXT.get(st, "") for _p, st in r["cells"]])
    return header, rows


def _target_names(p, label):
    return "・".join(x["task"].name for x in p["target_tasks"] if x["label"] == label)

def export_respondents():
    header = ["ユーザーID", "氏名", "Gr・役割", "勤務形態", "班", "自分で改善したい", "意欲（自動化したい業務を登録）", C.SELF_IMPROVE_LATER_ASK, C.ASSIGNMENT_REVIEW,
              "月次の進め方（空でない直近の答え）", "その月度", f"その月度が{C.STANCE_MONTHS}か月より前", "月次で自分で・一緒にと答えた回数",
              "登録業務数", "月間時間(分)", "一緒にやってみたい業務数", f"{C.BUILD_STAGE_SELF}の業務", "希望の業務"]
    mark = lambda v: "○" if v else ""
    rows = []
    for p in dx_people():
        rows.append([
            p["emp_id"], p["name"], p["workplace"].name if p["workplace"] else "", p["work_pattern"], p["shift_team"], mark(p["positive"]), p["wish"],
            mark(p["wish_note"]), mark(p["wish_hint"]), p["stance_latest"], p["stance_label"], mark(p["stance_old"]), p["self_positive_count"] if p["monthly"] else "",
            p["task_count"], p["minutes"], p["checked_count"], _target_names(p, C.BUILD_STAGE_SELF), _target_names(p, "希望"),
        ])
    return header, rows


def export_monthly():
    keys, texts = [], {}
    for s in MonthlySurvey.query.order_by(MonthlySurvey.period).all():
        for q in s.questions:
            if q["key"] not in texts:
                keys.append(q["key"])
                texts[q["key"]] = q["text"]
    header = ["月度", "ユーザーID", "氏名", "Gr・役割", "勤務形態", "班"] + [texts[k] for k in keys] + ["コメント", "回答日時"]
    rows = []
    for r in MonthlyResponse.query.order_by(MonthlyResponse.period, MonthlyResponse.workplace_id, MonthlyResponse.name).all():
        a = r.answers
        rows.append([r.period, r.emp_id, r.name, r.workplace.name if r.workplace else "", r.work_pattern or "", clean_team(r.work_pattern, r.shift_team)] + [a.get(k, "") for k in keys]
                    + [r.comment or "", r.created_at.strftime("%Y-%m-%d %H:%M") if r.created_at else ""])
    return header, rows


QUESTION_TYPE_TEXT = {"choice": "選択（1つ）", "text": "記述", "list": "記述（複数）"}


def export_questions():
    header = ["月度", "受付", "番号", "設問", "種類", "選択肢", "選択肢（集計に使う値）", "必須", "出す条件"]
    rows = []
    for s in MonthlySurvey.query.order_by(MonthlySurvey.period).all():
        qs = s.questions
        by_key = {q["key"]: q for q in qs}
        nos = question_numbers(qs)
        for q in qs:
            dep = q.get("depends") if isinstance(q.get("depends"), dict) else {}
            parent = by_key.get(dep.get("key")) or {}
            cond = (f"{nos.get(dep['key'], '?')}「{parent.get('text') or dep['key']}」で" + "か".join(f"「{option_label(parent, v)}」" for v in dep.get("show_if") or []) + "を選んだとき") if dep.get("key") else ""
            choice = q.get("type") == "choice" and isinstance(q.get("options"), list)
            rows.append([s.period, "受付中" if s.is_active else "停止", nos.get(q["key"], ""), q.get("text") or "", QUESTION_TYPE_TEXT.get(q.get("type"), q.get("type") or ""),
                         "／".join(option_labels(q)) if choice else "", "／".join(q["options"]) if choice else "", "○" if q.get("required") or dep.get("required") else "", cond])
    return header, rows


def export_workplaces():
    return ["ID", "Gr・役割", "並び順"], [[w.id, w.name, w.sort] for w in _workplaces()]


EXPORTS = OrderedDict([
    ("tasks", ("業務一覧（改善案件）", "1業務1行。目的・アウトプット・利用者・頻度・時間・段階・改善方針・AI分析・ECRSメモ・手順など", export_tasks)),
    ("steps", ("業務の手順", "1手順1行。だれ・受け取り（どこから・何を・どのように）・システム・できるもの・渡す相手・使いみち", export_steps)),
    ("stage_logs", ("段階の記録", "案件の段階を変えた履歴（1回1行）", export_stage_logs)),
    ("members", ("人財一覧", "1人1行（対象外の人も含む）。Gr・役割・勤務形態・対象外と、月ごとの回答（回答／未回答／対象外／対象前）", export_members)),
    ("respondents", ("回答者の意欲", "回答した人（対象外を除く）ごとの意欲・月次の進め方・登録した業務", export_respondents)),
    ("monthly", ("月次アンケートの回答", "1回答1行。全月度・全設問とコメント", export_monthly)),
    ("questions", ("月次アンケートの設問", "月度ごとの設問（1設問1行）。回答画面と同じ番号・種類・選択肢（表現と集計に使う値）・必須・出す条件", export_questions)),
    ("workplaces", ("Gr・役割マスタ", "Gr・役割の一覧", export_workplaces)),
])


@bp_export.route("/")
def index():
    items = []
    for key, (title, desc, build) in EXPORTS.items():
        _header, rows = build()
        items.append({"key": key, "title": title, "desc": desc, "count": len(rows)})
    return render_template("export/index.html", items=items)


@bp_export.route("/<key>.csv")
def download(key):
    if key not in EXPORTS:
        abort(404)
    header, rows = EXPORTS[key][2]()
    filename = f"{key}_{datetime.now():%Y%m%d}.csv"
    return Response(_csv_bytes(header, rows), mimetype="text/csv", headers={"Content-Disposition": "attachment; filename=" + filename})


@bp_export.route("/all.zip")
def download_all():
    stamp = f"{datetime.now():%Y%m%d}"
    mem = io.BytesIO()
    with zipfile.ZipFile(mem, "w", zipfile.ZIP_DEFLATED) as z:
        for key, (_title, _desc, build) in EXPORTS.items():
            header, rows = build()
            z.writestr(f"{key}_{stamp}.csv", _csv_bytes(header, rows))
    return Response(mem.getvalue(), mimetype="application/zip", headers={"Content-Disposition": f"attachment; filename=portal_csv_{stamp}.zip"})

# ===== 画面: 案件進捗 =====
bp_board = Blueprint("board", __name__, url_prefix="/board")


@bp_board.route("/")
def index():
    workplace_id = request.args.get("workplace_id", type=int)
    q = Task.query
    if workplace_id:
        q = q.filter(Task.workplace_id == workplace_id)
    tasks = q.all()
    workplaces = _workplaces()
    selected = next((w for w in workplaces if w.id == workplace_id), None)
    return render_template(
        "board/index.html",
        b=board_data(tasks),
        workplaces=workplaces,
        selected_wp=selected,
        show_names=board_shows_names(),
        plan=start_plan(),
    )

@bp_board.route("/<int:task_id>")
def task_detail(task_id):
    task = _get_or_404(Task, task_id)
    names = board_shows_names()
    task_flow, task_legend = flow_view(build_task_flow(task, names=names))
    return render_template("board/detail.html", task=task, task_flow=task_flow, task_legend=task_legend, show_names=names, plan=start_plan().get(task.id))

def board_shows_names():
    return Setting.get("board_show_names", "1") != "0"


# ===== テンプレート =====
TEMPLATES = {
    'admin/employees.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('people') }}{% endblock %}
{% block content %}
{% macro member_mark(st, ans) %}{% if st == 'yes' %}<i class="bi bi-check-lg member-yes" title="回答あり"></i>{% elif st == 'out' %}<span class="member-out" title="月末時点で対象外{{ '（回答はありますが数えません）' if ans else '' }}">対象外</span>{% elif st == 'before' %}<span class="member-before" title="対象者になる前の月">－</span>{% endif %}{% endmacro %}
{% macro multi_filter(key, label, options, selected) %}<th><div class="dropdown member-filter" data-filter="{{ key }}"><button type="button" class="form-select form-select-sm member-filter-btn" data-bs-toggle="dropdown" data-bs-auto-close="outside" data-bs-popper-config='{"strategy":"fixed"}' aria-expanded="false" aria-label="{{ label }}で絞り込む">すべて</button>
<div class="dropdown-menu member-filter-menu">{% for value, text in options %}<label class="form-check"><input class="form-check-input" type="checkbox" value="{{ value }}"{% if value in selected %} checked{% endif %}><span class="form-check-label">{{ text }}</span></label>{% endfor %}<button type="button" class="btn btn-link btn-sm p-0 member-filter-clear">すべて表示</button></div></div></th>{% endmacro %}
<div class="d-flex flex-wrap justify-content-between align-items-end gap-2 mb-3">
  <div>
    <h2 class="mb-1">{{ C.tab('people') }}{{ C.tip("月次アンケートか「自動化したい業務を登録」に一度でも回答した人が、ユーザーIDごとに1行で自動で載ります。一人ひとりの回答の中身を1列に1つずつ出しているので、列名で並べ替え、見出しの下の欄で絞り込んで、目的に合わせて人を探してください（出す列は「表示する列」で選べます）。退職や他部門への異動で回答率の分母から外す人は「対象外」にチェックします。") }}</h2>
  </div>
</div>

<div class="card mb-3"><div class="card-body">
  <div class="d-flex flex-wrap justify-content-between align-items-baseline gap-2 mb-2">
    <h5 class="card-title mb-0">対象者 <span id="member-active">{{ active_count }}</span> 人 <span class="small text-muted fw-normal">（対象外 <span id="member-excluded">{{ rows|length - active_count }}</span> 人）</span>{{ C.tip("月の欄の印: ✓ その月に回答、「対象外」月末時点で対象外、「－」対象者になる前の月（初めて回答した月より前）。「対象外」と「－」の月は分母に入りません。\n列名を押すと並べ替え（もう一度押すと逆順）、見出しの下の欄で列ごとに絞り込めます（一覧から選ぶ欄は複数選べ、選んだもののどれかに当てはまる人を出します）。") }}</h5>
  </div>
  {% if rows %}
  {% set old_n = [periods|length - 12, 0]|max %}
  <div class="d-flex flex-wrap align-items-center gap-3 mb-2 small">
    <div class="dropdown member-cols">
      <button type="button" class="btn btn-link btn-sm p-0 dropdown-toggle" data-bs-toggle="dropdown" data-bs-auto-close="outside" aria-expanded="false"><i class="bi bi-layout-three-columns"></i> 表示する列</button>
      <div class="dropdown-menu p-2" id="member-cols">
        <div class="member-cols-list">
        {% for key, label, note in C.MEMBER_COLUMNS if key != 'id' %}<label class="form-check mb-1"><input class="form-check-input" type="checkbox" value="{{ key }}" checked><span class="form-check-label">{{ label }}</span></label>
        {% endfor %}<label class="form-check mb-1"><input class="form-check-input" type="checkbox" value="months" checked><span class="form-check-label">月ごとの回答</span></label>
        </div>
        <button type="button" class="btn btn-link btn-sm p-0 mt-1" id="member-cols-all">すべて表示</button>
      </div>
    </div>
    {% if old_n %}<button type="button" class="btn btn-link btn-sm p-0" id="member-old-toggle" data-label="前の月も表示（{{ old_n }} か月）">前の月も表示（{{ old_n }} か月）</button>{% endif %}
    <span id="member-shown" class="fw-semibold"></span>
    <button type="button" class="btn btn-link btn-sm p-0 d-none" id="member-clear">絞り込みを解除</button>
  </div>
  <div class="member-wrap">
  <table class="table table-sm align-middle mb-0 member-table" id="member-table">
    <thead>
    <tr>
      {% for key, label, note in C.MEMBER_COLUMNS %}<th{% if key == 'excluded' %} class="text-center"{% elif key in C.MEMBER_NUMERIC %} class="text-end"{% endif %} data-col="{{ key }}" aria-sort="none"><button type="button" class="member-sort">{{ label }}</button>{% if note %}{{ C.tip(note) }}{% endif %}</th>
      {% endfor %}{% for p in periods %}<th class="text-center member-month member-mcol{% if loop.index0 < old_n %} member-old{% endif %}" data-col="m{{ loop.index0 }}" aria-sort="none"><button type="button" class="member-sort">{{ p[:4] }}<br>{{ p[5:]|int }}月</button></th>{% endfor %}
    </tr>
    <tr class="member-filters">
      {% for key, label, note in C.MEMBER_COLUMNS %}{% if key in C.MEMBER_TEXT_FILTERS %}<th><input type="search" class="form-control form-control-sm" data-filter="{{ key }}" placeholder="含む" aria-label="{{ label }}で絞り込む"></th>{% else %}{{ multi_filter(key, label, filter_options[key], filter_selected.get(key, [])) }}{% endif %}
      {% endfor %}{% for p in periods %}<th class="member-mcol{% if loop.index0 < old_n %} member-old{% endif %}"></th>{% endfor %}
    </tr>
    </thead>
    <tbody>
    {% for r in rows %}{% set d = r.dx %}
    <tr class="{% if not r.emp.active %}is-excluded{% endif %}" data-i="{{ loop.index0 }}" data-excluded="{{ '0' if r.emp.active else '1' }}">
      <td class="text-center" data-sort="{{ '0' if r.emp.active else '1' }}"><input class="form-check-input member-exclude" type="checkbox" data-url="{{ url_for('admin.toggle_employee', employee_id=r.emp.id) }}" {% if not r.emp.active %}checked{% endif %} aria-label="{{ r.emp.emp_id }} を対象外にする"></td>
      <td data-sort="{{ r.emp.emp_id }}">{{ r.emp.emp_id }}{% set dr = demo_real.get(C.emp_key(r.emp.emp_id)) %}{% if dr %} <span class="badge bg-warning-subtle text-warning-emphasis" title="{{ dr.detail }}。デモデータを消してもこの人は残ります。回答率に入れないときは対象外にしてください">{{ dr.label }}</span>{% endif %}</td>
      <td data-sort="{{ r.emp.name or '' }}">{{ r.emp.name or '' }}{% if r.deletable %}
        <form method="post" action="{{ url_for('admin.delete_employee', employee_id=r.emp.id) }}" class="d-inline" data-confirm="{{ r.emp.emp_id }} を人財一覧から削除しますか？（まだ回答のない人だけ削除できます）"><button class="btn btn-link btn-sm text-danger p-0 ms-1">削除</button></form>{% endif %}</td>
      <td class="small" data-sort="{{ r.workplace }}">{{ r.workplace or '－' }}</td>
      <td class="small" data-sort="{{ r.work_pattern }}">{{ r.work_pattern or '－' }}</td>
      <td class="small text-nowrap" data-sort="{{ r.shift_team }}">{{ r.shift_team or '－' }}</td>
      {% set tasks = d.tasks if d else [] %}
      <td class="small text-end text-nowrap" data-sort="{{ r.considered }}">{{ r.considered }} 件</td>
      <td class="small member-tasks" data-sort="{{ tasks|map(attribute='name')|join('・') }}">{% for t in tasks %}<div><a href="{{ url_for('cases.detail', task_id=t.id) }}">{{ t.name }}</a></div>{% else %}－{% endfor %}</td>
      <td class="small text-end text-nowrap" data-sort="{{ d.checked_count if d else 0 }}">{{ d.checked_count if d else 0 }} 件</td>
      <td class="small text-end text-nowrap" data-sort="{{ d.accompanied_count if d else 0 }}">{{ d.accompanied_count if d else 0 }} 件</td>
      <td class="small text-end text-nowrap" data-sort="{{ r.answered|length }}">{{ r.answered|length }} 回</td>
      <td class="small" data-sort="{{ stance_rank.get(d.stance_latest, 8) if d and d.stance_latest else 9 }}" data-val="{{ d.stance_latest if d else '' }}">{{ (d.stance_latest if d else '') or '－' }}</td>
      <td class="small text-nowrap" data-sort="{{ d.stance_period if d else '' }}">{{ (d.stance_label if d else '') or '－' }}</td>
      <td class="small text-end text-nowrap" data-sort="{{ d.self_positive_count if d else 0 }}">{{ d.self_positive_count if d else 0 }} 回</td>
      {% set wants = (d.monthly_wants if d else [])|join('・') %}
      <td class="small member-wide" data-sort="{{ wants }}">{{ wants or '－' }}</td>
      <td class="small text-nowrap" data-sort="{{ d.monthly_wants_period if d else '' }}">{{ (d.monthly_wants_label if d else '') or '－' }}</td>
      {% for p, st in r.cells %}<td class="text-center member-cell member-mcol{% if loop.index0 < old_n %} member-old{% endif %}" data-st="{{ st }}"{% if p in r.answered %} data-ans="1"{% endif %}>{{ member_mark(st, p in r.answered) }}</td>{% endfor %}
    </tr>
    {% endfor %}
    </tbody>
    <tfoot><tr>
      <th colspan="{{ C.MEMBER_COLUMNS|length }}" class="text-end">回答 ／ 対象（回答率）{{ C.tip("この行の「回答 ／ 対象」は、その月に回答した対象者の数と対象者の数で、アンケート結果分析・ダッシュボードの回答率と同じ数え方です（絞り込んだときは、表示している人だけで数えます）。月末時点で「対象外」にチェックしている人は、その月の分母にも分子にも入りません（今月は今のチェックで数えます）。チェックを外すと外した月から分母に戻り、それより前の月は月末時点の状態のまま残ります。対象外の人は回答できません。削除できるのは、まだ回答も自動化したい業務の登録もない人だけです。") }}<span class="d-block fw-normal text-muted" id="member-stat-note"></span></th>
      {% for p in periods %}{% set st = stats[p] %}<td class="text-center member-stat member-mcol{% if loop.index0 < old_n %} member-old{% endif %}" data-period="{{ p }}" data-m="{{ loop.index0 }}">{{ st.answered }}／{{ st.members }}{% if st.rate is not none %}<br>{{ C.fmt_num(st.rate) }}%{% endif %}</td>{% endfor %}
    </tr></tfoot>
  </table>
  </div>
  <div class="member-hscroll" aria-hidden="true"><div></div></div>
  {% else %}
  <p class="text-muted mb-0">まだ回答した人がいません。月次アンケートか「自動化したい業務を登録」に回答すると、ここに載ります。</p>
  {% endif %}
</div></div>

{% endblock %}
{% block scripts %}
<script>
(function () {
  var table = document.getElementById("member-table");
  if (!table) return;
  var tbody = table.tBodies[0];
  var rows = Array.prototype.slice.call(tbody.rows);
  var KEYS = {{ C.MEMBER_COLUMNS|map("first")|list|tojson }};
  var COL = {};
  KEYS.forEach(function (k, i) { COL[k] = i; });
  var FIXED = KEYS.length;
  var NUM = { excluded: true, tasks: true, checked: true, accompanied: true, answers: true, stance: true, self_count: true };
  var KIND = { excluded: "flag", id: "text", name: "text", task_names: "text", wants: "text",
               tasks: "count", checked: "count", accompanied: "count", answers: "count", self_count: "count" };
  var ORDER = { yes: 0, no: 1, out: 2, before: 3 };
  var sortCol = "", sortDir = 1;
  var shown = document.getElementById("member-shown"), clearBtn = document.getElementById("member-clear"), statNote = document.getElementById("member-stat-note");
  var filters = Array.prototype.slice.call(table.querySelectorAll("[data-filter]"));
  var statCells = Array.prototype.slice.call(table.querySelectorAll(".member-stat"));
  statCells.forEach(function (c) { c.dataset.orig = c.innerHTML; });

  function cellOf(tr, col) { return col.charAt(0) === "m" ? tr.cells[FIXED + Number(col.slice(1))] : tr.cells[COL[col]]; }
  function sortValue(tr, col) {
    var td = cellOf(tr, col);
    if (!td) return 9;
    if (col.charAt(0) === "m") return td.dataset.st in ORDER ? ORDER[td.dataset.st] : 9;
    var v = td.dataset.sort || "";
    return NUM[col] ? Number(v) || 0 : v;
  }
  function compare(a, b) {
    var x = sortValue(a, sortCol), y = sortValue(b, sortCol), r;
    if (typeof x === "string") {
      if (!x !== !y) return x ? -1 : 1;
      r = x.localeCompare(y, "ja", { numeric: true });
    } else {
      r = x - y;
    }
    return r * sortDir || Number(a.dataset.i) - Number(b.dataset.i);
  }
  function applySort() {
    var list = rows.slice();
    if (sortCol) list.sort(compare);
    list.forEach(function (tr) { tbody.appendChild(tr); });
    table.querySelectorAll("thead th[data-col]").forEach(function (th) {
      th.setAttribute("aria-sort", th.dataset.col === sortCol ? (sortDir > 0 ? "ascending" : "descending") : "none");
    });
  }
  table.querySelectorAll(".member-sort").forEach(function (btn) {
    btn.addEventListener("click", function () {
      var col = btn.closest("th").dataset.col;
      if (sortCol === col) { sortDir = -sortDir; } else { sortCol = col; sortDir = 1; }
      applySort();
    });
  });
  function picked(f) {
    if (f.tagName === "INPUT") return f.value.trim() ? [f.value.trim()] : [];
    return Array.prototype.filter.call(f.querySelectorAll("input"), function (c) { return c.checked; }).map(function (c) { return c.value; });
  }
  function matchOne(tr, td, kind, v) {
    if (kind === "flag") return tr.dataset.excluded === v;
    if (kind === "text") return (td.dataset.sort || "").toLowerCase().indexOf(v.toLowerCase()) >= 0;
    if (kind === "count") return v === "0" ? Number(td.dataset.sort) === 0 : Number(td.dataset.sort) > 0;
    var val = "val" in td.dataset ? td.dataset.val : (td.dataset.sort || "");
    return v === "-" ? !val : val === v;
  }
  function matches(tr, f) {
    var vs = picked(f), col = f.dataset.filter, td = cellOf(tr, col), kind = KIND[col] || "eq";
    if (!vs.length || !td) return true;
    return vs.some(function (v) { return matchOne(tr, td, kind, v); });
  }
  function showPicked(f) {
    if (f.tagName === "INPUT") return;
    var names = Array.prototype.filter.call(f.querySelectorAll("input"), function (c) { return c.checked; }).map(function (c) { return c.nextElementSibling.textContent; });
    var btn = f.querySelector(".member-filter-btn");
    btn.textContent = !names.length ? "すべて" : (names.length === 1 ? names[0] : names.length + "つ選択中");
    btn.title = names.join("、");
    f.classList.toggle("is-on", names.length > 0);
  }
  function clearFilter(f) {
    if (f.tagName === "INPUT") f.value = "";
    else f.querySelectorAll("input").forEach(function (c) { c.checked = false; });
    showPicked(f);
  }
  var oldToggle = document.getElementById("member-old-toggle");
  function filtering() { return filters.some(function (f) { return picked(f).length > 0; }); }
  function updateStats() {
    var on = filtering();
    statCells.forEach(function (c) {
      if (!on) { c.innerHTML = c.dataset.orig; return; }
      var i = Number(c.dataset.m), members = 0, answered = 0;
      rows.forEach(function (tr) {
        var td = tr.cells[FIXED + i];
        if (tr.hidden || !td) return;
        if (td.dataset.st === "yes") { members++; answered++; } else if (td.dataset.st === "no") { members++; }
      });
      c.innerHTML = answered + "／" + members + (members ? "<br>" + Math.round(answered / members * 100) + "%" : "");
    });
    statNote.textContent = on ? "表示している人だけで数えています" : "";
  }
  function applyFilter() {
    var n = 0, on = filtering();
    rows.forEach(function (tr) {
      var ok = filters.every(function (f) { return matches(tr, f); });
      tr.hidden = !ok;
      if (ok) n++;
    });
    shown.textContent = on ? "表示 " + n + " 人 ／ " + rows.length + " 人" : "";
    clearBtn.classList.toggle("d-none", !on);
    updateStats();
  }
  filters.forEach(function (f) {
    showPicked(f);
    f.addEventListener(f.tagName === "INPUT" ? "input" : "change", function () { showPicked(f); applyFilter(); });
    var clear = f.querySelector(".member-filter-clear");
    if (clear) clear.addEventListener("click", function () { clearFilter(f); applyFilter(); });
  });
  clearBtn.addEventListener("click", function () { filters.forEach(clearFilter); applyFilter(); });
  var colBox = document.getElementById("member-cols"), HIDE_KEY = "member-hidden-cols";
  function applyColumns() {
    var hidden = Array.prototype.filter.call(colBox.querySelectorAll("input"), function (c) { return !c.checked; }).map(function (c) { return c.value; });
    var idx = hidden.filter(function (k) { return k in COL; }).map(function (k) { return COL[k]; });
    Array.prototype.slice.call(table.tHead.rows).concat(rows).forEach(function (tr) {
      for (var i = 0; i < FIXED; i++) { if (tr.cells[i]) tr.cells[i].classList.toggle("member-off", idx.indexOf(i) >= 0); }
    });
    var noMonths = hidden.indexOf("months") >= 0;
    table.classList.toggle("hide-months", noMonths);
    if (oldToggle) oldToggle.classList.toggle("d-none", noMonths);
    var foot = table.tFoot && table.tFoot.rows[0];
    if (foot) foot.cells[0].colSpan = Math.max(FIXED - idx.length, 1);
    try { localStorage.setItem(HIDE_KEY, JSON.stringify(hidden)); } catch (e) {}
  }
  if (colBox) {
    var savedHidden = [];
    try { savedHidden = JSON.parse(localStorage.getItem(HIDE_KEY) || "[]") || []; } catch (e) { savedHidden = []; }
    colBox.querySelectorAll("input").forEach(function (c) { c.checked = savedHidden.indexOf(c.value) < 0; c.addEventListener("change", applyColumns); });
    document.getElementById("member-cols-all").addEventListener("click", function () { colBox.querySelectorAll("input").forEach(function (c) { c.checked = true; }); applyColumns(); });
    applyColumns();
  }
  if (oldToggle) oldToggle.addEventListener("click", function () {
    var on = table.classList.toggle("show-old");
    oldToggle.textContent = on ? "前の月を隠す" : oldToggle.dataset.label;
  });
  function markHtml(st, ans) {
    if (st === "yes") return '<i class="bi bi-check-lg member-yes" title="回答あり"></i>';
    if (st === "out") return '<span class="member-out" title="月末時点で対象外' + (ans ? "（回答はありますが数えません）" : "") + '">対象外</span>';
    if (st === "before") return '<span class="member-before" title="対象者になる前の月">－</span>';
    return "";
  }
  var excludeQueue = Promise.resolve();  // 切り替えは1つずつ順に送る（返事の順が入れ替わって、合計が古い数字に戻らないように）
  table.querySelectorAll(".member-exclude").forEach(function (box) {
    box.addEventListener("change", function () {
      var tr = box.closest("tr");
      box.disabled = true;
      excludeQueue = excludeQueue.then(async function () {
        try {
          var j = await sendJson(box.dataset.url, { excluded: box.checked });
          if (!j.success) throw new Error("failed");
          tr.classList.toggle("is-excluded", box.checked);
          tr.dataset.excluded = box.checked ? "1" : "0";
          tr.cells[COL.excluded].dataset.sort = tr.dataset.excluded;
          (j.cells || []).forEach(function (st, i) {
            var td = tr.cells[FIXED + i];
            if (!td) return;
            td.dataset.st = st;
            td.innerHTML = markHtml(st, td.dataset.ans === "1");
          });
          document.getElementById("member-active").textContent = j.active_count;
          document.getElementById("member-excluded").textContent = j.excluded_count;
          (j.stats || []).forEach(function (st) {
            var c = table.querySelector('.member-stat[data-period="' + st.period + '"]');
            if (c) c.dataset.orig = st.answered + "／" + st.members + (st.rate === null ? "" : "<br>" + Math.round(st.rate) + "%");
          });
          applyFilter();
        } catch (e) {
          box.checked = !box.checked;
          alert("保存できませんでした。通信状態を確認してください。");
        }
        box.disabled = false;
      });
    });
  });
  applyFilter();

  // 縦のスクロールは画面全体だけ。見出しは画面の上（ヘッダーの下）に残し、横のスクロールバーは画面の下に残す
  var wrap = table.parentNode, hbar = document.querySelector(".member-hscroll"), appBar = document.querySelector(".app-header");
  function stickHead() {
    var top = appBar ? Math.max(0, appBar.getBoundingClientRect().bottom) : 0;
    var box = wrap.getBoundingClientRect(), foot = table.tFoot ? table.tFoot.offsetHeight : 0;
    var shift = Math.min(Math.max(top - box.top, 0), Math.max(box.height - table.tHead.offsetHeight - foot, 0));
    table.style.setProperty("--member-head-shift", shift + "px");
  }
  function fitBar() {
    if (!hbar) return;
    hbar.firstElementChild.style.width = wrap.scrollWidth + "px";
    hbar.classList.toggle("d-none", wrap.scrollWidth <= wrap.clientWidth + 1);
    hbar.scrollLeft = wrap.scrollLeft;
  }
  var syncing = false;
  function follow(from, to) {
    from.addEventListener("scroll", function () {
      if (syncing) return;
      syncing = true;
      to.scrollLeft = from.scrollLeft;
      requestAnimationFrame(function () { syncing = false; });
    }, { passive: true });
  }
  if (hbar) { follow(wrap, hbar); follow(hbar, wrap); }
  function relayout() { fitBar(); stickHead(); }
  window.addEventListener("scroll", stickHead, { passive: true });
  window.addEventListener("resize", relayout);
  if (window.ResizeObserver) new ResizeObserver(relayout).observe(table);
  relayout();
})();
</script>
{% endblock %}
''',
    'admin/intake.html': r'''{% extends "base.html" %}
{% block title %}AI の聞き取りの設定{% endblock %}
{% macro rule_input(key, label, col='col-6 col-md-3 col-xl-2', type='number', max=none) %}<div class="{{ col }}"><label class="form-label small mb-0" for="iq-{{ key }}">{{ label }}</label><input type="{{ type }}" class="form-control form-control-sm" id="iq-{{ key }}"{% if max %} maxlength="{{ max }}"{% endif %}></div>{% endmacro %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a></li>
  <li class="breadcrumb-item active">AI の聞き取りの設定</li>
</ol></nav>
<h2 class="mb-3">AI の聞き取りの設定{{ C.tip("「自動化したい業務を登録」で AI が本人に聞くときの、項目・順番・聞き方・ルール・道具を決めます。保存するとすぐ効きます（再起動は不要）。ここで変えられないのは、1回に1問だけ聞くこと、答えの形（JSON と state）、推測で手順を作らないこと、返事に氏名を書かないこと、「分からない」を unknowns に入れて先へ進むことです。") }}</h2>
<div id="iq-app">
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">聞き方のルール{{ C.tip("返事の長さは1回の返事の字数の上限。選択肢の数は、答えが選択で済むときに AI が出すボタンの数。「必ず入れる選択肢」は、どの質問の選択肢にも足す語（空なら足さない）。「手順の終わりの選択肢」は、手順が「完了に必要な手順の数」に届き、入っている手順の確かめる要素（下の「手順ごとに確かめる要素」）を確かめ終えてから出すボタンの文言。「回数に数える質問の上限」は、手順を聞く質問と必須要素の確認を除いた質問の数。「完了に必要な手順の数」に届き、任意でない項目がそろうと、AI は「この流れで合っていますか？」と確認に入ります。") }}</h5>
    <div class="row g-2 align-items-end">
      {{ rule_input('reply_chars', '返事の長さ（字以内）') }}
      {{ rule_input('chips_min', '選択肢の数（最少）') }}
      {{ rule_input('chips_max', '選択肢の数（最多）') }}
      {{ rule_input('max_questions', '回数に数える質問の上限') }}
      {{ rule_input('step_limit', '手順の上限（個）') }}
      {{ rule_input('min_steps', '完了に必要な手順の数') }}
      {{ rule_input('unknown_chips', '必ず入れる選択肢（「、」区切り）', 'col-md-6', 'text', 100) }}
      {{ rule_input('chip_done', '手順の終わりの選択肢', 'col-md-6', 'text', 40) }}
      {{ rule_input('tone', '話し方', 'col-12', 'text', 300) }}
    </div>
  </div></div>
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">質問の項目と順番{{ C.tip("上から順に聞きます。「使う」を外した項目は聞きません（頻度・時間は登録のときに本人が選びます）。「聞き方」は AI への指示で、{step_limit} は手順の上限、{done} は手順の終わりの語に置き換わります。「選択肢」は「、」区切りで、{methods} と書くと業務マップの区分の「方法」が入ります（いつやるか・頻度・時間の選択肢は固定）。「対象」で交代勤務の人だけに聞く質問にできます。「数える」を外した質問は回数の上限に数えません。「任意」の項目は、聞けなくても完了してよい項目です。追加した質問の答えは state の notes に「項目名: 答え」として残り、案件詳細の聞き取りの記録で見られます。") }}</h5>
    <div class="table-responsive"><table class="table table-sm align-middle iq-table"><thead><tr><th></th><th>使う</th><th>項目</th><th>聞き方（AI への指示）</th><th>選択肢</th><th>対象</th><th>数える</th><th>任意</th><th></th></tr></thead><tbody id="iq-items"></tbody></table></div>
    <button type="button" class="btn btn-sm btn-outline-primary" id="iq-add"><i class="bi bi-plus-lg"></i> 質問を追加</button>
  </div></div>
  <div class="row g-3 mb-3">
    <div class="col-lg-6"><div class="card h-100"><div class="card-body">
      <h5 class="card-title">手順ごとに確かめる要素{{ C.tip("手順を聞くたびに AI がそろえようとする要素。足りなければ、その手順の番号と名前を添えて確かめます。「どうする」（何を・どこから・どうするが分かる文に直す）はいつも確かめます。\n「だれが」のほかの要素は、手順に入っているか（本人が「ない」「分からない」と答えたか）をサーバーも確かめます。確かめ終えるまで「手順の終わりの選択肢」は出さず、AI が聞かずに先へ進もうとしたら、サーバーが代わりに本人に聞きます（同じ要素を聞くのは2回まで）。\n「だれが」は、本人が言わなければ本人とします。2番目からの手順の「なにを・どこから」は、本人が言わなければ前の手順の結果を使うものとします。\n入力先も渡す相手もない手順（確認するだけの手順）は、途中なら次の手順に続くものとし、最後の手順だけ、本人が手順を言い終えたときに「どこへ・だれに」を確かめます。") }}</h5>
      <div id="iq-elements"></div>
    </div></div></div>
    <div class="col-lg-6"><div class="card h-100"><div class="card-body">
      <h5 class="card-title">AI が使う道具{{ C.tip("聞き取りの途中で AI が自分で呼ぶ、このアプリの中の検索です（外部には出ません）。外した道具は AI に渡しません。") }}</h5>
      <div id="iq-tools"></div>
    </div></div></div>
  </div>
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">追加の指示{{ C.tip("上の設定で足りないことを、文章で AI に伝えます。1行に1つ。聞き取りの指示は会話の指示書の「進め方」の後ろに、分析の指示は登録のときに動く AI 分析の指示書の最後に付きます。") }}</h5>
    <div class="row g-2">
      <div class="col-lg-6"><label class="form-label small mb-0" for="iq-extra">聞き取り（会話）への指示</label><textarea class="form-control form-control-sm" id="iq-extra" rows="4" maxlength="2000"></textarea></div>
      <div class="col-lg-6"><label class="form-label small mb-0" for="iq-finalize_extra">登録のときの AI 分析への指示</label><textarea class="form-control form-control-sm" id="iq-finalize_extra" rows="4" maxlength="2000"></textarea></div>
    </div>
  </div></div>
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">指示書の確認{{ C.tip("いま画面にある設定（保存前でも）で、AI に送る指示書がどうなるかを出します。本人の勤務形態で、聞く項目が変わります。") }}</h5>
    <div class="d-flex flex-wrap gap-2 align-items-center">
      <select class="form-select form-select-sm w-auto" id="iq-preview-pattern" aria-label="勤務形態"></select>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="iq-preview-btn">いまの設定で表示</button>
    </div>
    <pre class="iq-pre mt-2 mb-0 d-none" id="iq-preview"></pre>
  </div></div>
  <div class="mv-savebar">
    <button type="button" class="btn btn-primary" id="iq-save"><i class="bi bi-check2"></i> 保存</button>
    <button type="button" class="btn btn-outline-danger" id="iq-reset">既定に戻す</button>
    <span class="small" id="iq-msg" role="status"></span>
  </div>
</div>
<script type="application/json" id="iq-data">{{ intake_json|safe }}</script>
<script type="application/json" id="iq-choices">{{ choices_json|safe }}</script>
{% endblock %}
{% block scripts %}
<script>
(function () {
  var V = JSON.parse(document.getElementById("iq-data").textContent);
  var CH = JSON.parse(document.getElementById("iq-choices").textContent);
  var msg = document.getElementById("iq-msg");
  var dirty = false;
  var el = uiEl;
  function touch() { dirty = true; msg.className = "small text-muted"; msg.textContent = "未保存の変更があります"; }
  function input(value, ph, onInput, max, cls) {
    var i = el("input", "form-control form-control-sm" + (cls ? " " + cls : "")); i.type = "text"; i.value = value || ""; if (ph) i.placeholder = ph; if (max) i.maxLength = max;
    i.addEventListener("input", function () { onInput(i.value); touch(); });
    return i;
  }
  function check(value, onChange, disabled, title) {
    var c = el("input", "form-check-input"); c.type = "checkbox"; c.checked = !!value; c.disabled = !!disabled; if (title) c.title = title;
    c.addEventListener("change", function () { onChange(c.checked); touch(); });
    return c;
  }
  function select(pairs, value, onChange, disabled, title) {
    var s = el("select", "form-select form-select-sm"); s.disabled = !!disabled; if (title) s.title = title;
    pairs.forEach(function (p) { var o = el("option", null, p[1]); o.value = p[0]; if (p[0] === value) o.selected = true; s.appendChild(o); });
    s.addEventListener("change", function () { onChange(s.value); touch(); });
    return s;
  }
  function cell(tr, child, cls) { var td = el("td", cls); td.appendChild(child); tr.appendChild(td); }
  function isCustom(it) { return CH.fixed_keys.indexOf(it.key) < 0; }
  var NUMS = ["reply_chars", "chips_min", "chips_max", "max_questions", "step_limit", "min_steps"];
  var TEXTS = ["unknown_chips", "chip_done", "tone", "extra", "finalize_extra"];
  function renderRules() {
    NUMS.forEach(function (k) { var i = document.getElementById("iq-" + k); i.value = V[k]; i.min = CH.limits[k][0]; i.max = CH.limits[k][1]; });
    TEXTS.forEach(function (k) { document.getElementById("iq-" + k).value = V[k] || ""; });
  }
  function renderChecks(id, map, values, prefix) {
    var box = document.getElementById(id);
    box.innerHTML = "";
    Object.keys(map).forEach(function (k) {
      var row = el("div", "form-check");
      var c = check(values[k] !== false, function (v) { values[k] = v; }, false); c.id = prefix + k;
      var lab = el("label", "form-check-label", map[k]); lab.htmlFor = c.id;
      row.appendChild(c); row.appendChild(lab); box.appendChild(row);
    });
  }
  function renderItems() {
    var tbody = document.getElementById("iq-items");
    tbody.innerHTML = "";
    V.items.forEach(function (it, i) {
      var tr = el("tr");
      var mv = el("div", "mv-move");
      var up = el("button", "btn btn-sm btn-light", "▲"); up.type = "button"; up.disabled = i === 0; up.title = "上へ（先に聞く）";
      var dn = el("button", "btn btn-sm btn-light", "▼"); dn.type = "button"; dn.disabled = i === V.items.length - 1; dn.title = "下へ";
      up.addEventListener("click", function () { V.items.splice(i - 1, 0, V.items.splice(i, 1)[0]); touch(); renderItems(); });
      dn.addEventListener("click", function () { V.items.splice(i + 1, 0, V.items.splice(i, 1)[0]); touch(); renderItems(); });
      mv.appendChild(up); mv.appendChild(dn);
      cell(tr, mv, "text-nowrap");
      cell(tr, check(it.on, function (v) { it.on = v; }, it.key === "steps", it.key === "steps" ? "手順はいつも聞きます" : ""), "text-center");
      if (isCustom(it)) { var lab = input(it.label, "項目名", function (v) { it.label = v; lab.classList.remove("is-invalid"); }, 30, "iq-label"); cell(tr, lab); }
      else { var name = el("div", "d-flex align-items-center gap-1"); name.appendChild(el("span", "fw-semibold text-nowrap", it.label)); cell(tr, name); }
      cell(tr, input(it.ask, "AI にどう聞かせるか", function (v) { it.ask = v; }, 300, "iq-ask"));
      if (CH.fixed_chips[it.key]) cell(tr, el("span", "small text-muted", CH.fixed_chips[it.key].join("／") + "（固定）"), "iq-chips");
      else cell(tr, input(it.chips, it.key === "steps" ? "（手順の終わりの選択肢を使います）" : "「、」区切り", function (v) { it.chips = v; }, 200, "iq-chips"));
      cell(tr, select(CH.when, it.when, function (v) { it.when = v; }, it.key === "steps", it.key === "steps" ? "手順は全員に聞きます" : ""));
      cell(tr, check(it.counted, function (v) { it.counted = v; }, it.key === "steps", it.key === "steps" ? "手順を聞く質問は数えません" : ""), "text-center");
      cell(tr, check(it.optional, function (v) { it.optional = v; }, it.key === "steps"), "text-center");
      var del = el("button", "btn btn-sm btn-outline-danger", "削除"); del.type = "button";
      del.disabled = !isCustom(it); if (!isCustom(it)) del.title = "組み込みの項目は消せません（「使う」を外してください）";
      del.addEventListener("click", function () { V.items.splice(i, 1); touch(); renderItems(); });
      cell(tr, del);
      tbody.appendChild(tr);
    });
    var add = document.getElementById("iq-add"), full = V.items.filter(isCustom).length >= CH.custom_max;
    add.disabled = full;
    add.title = full ? "追加できる質問は " + CH.custom_max + " 個までです" : "";
  }
  function renderAll() {
    renderRules();
    renderItems();
    renderChecks("iq-elements", CH.elements, V.elements, "iq-el-");
    renderChecks("iq-tools", CH.tools, V.tools, "iq-tool-");
  }
  NUMS.forEach(function (k) { document.getElementById("iq-" + k).addEventListener("input", function (e) { var v = parseInt(e.target.value, 10); if (!isNaN(v)) V[k] = v; touch(); }); });
  TEXTS.forEach(function (k) { document.getElementById("iq-" + k).addEventListener("input", function (e) { V[k] = e.target.value; touch(); }); });
  document.getElementById("iq-add").addEventListener("click", function () {
    V.items.push({ key: "", label: "", ask: "", chips: "", when: "all", counted: true, optional: false, on: true });
    touch(); renderItems();
    var inputs = document.querySelectorAll("#iq-items tr:last-child input[type=text]");
    if (inputs[0]) inputs[0].focus();
  });
  var pat = document.getElementById("iq-preview-pattern");
  CH.work_patterns.forEach(function (p) { var o = el("option", null, p + "の人"); o.value = p; pat.appendChild(o); });
  document.getElementById("iq-preview-btn").addEventListener("click", async function () {
    var pre = document.getElementById("iq-preview");
    try {
      var j = await sendJson("{{ url_for('admin.intake_preview') }}", { config: V, work_pattern: pat.value });
      pre.textContent = j.prompt || ""; pre.classList.remove("d-none");
    } catch (e) { pre.textContent = "表示できませんでした"; pre.classList.remove("d-none"); }
  });
  document.getElementById("iq-save").addEventListener("click", async function () {
    var blank = false;
    document.querySelectorAll("#iq-items tr").forEach(function (tr, i) {
      var it = V.items[i], lab = tr.querySelector(".iq-label");
      if (lab && it && !String(it.label || "").trim()) { lab.classList.add("is-invalid"); blank = true; }
    });
    if (blank) { msg.className = "small text-danger"; msg.textContent = "項目名が空の質問があります。項目名を入れるか、その行を削除してください"; return; }
    try {
      var j = await sendJson("{{ url_for('admin.intake_save') }}", { config: V });
      if (!j.success) { msg.className = "small text-danger"; msg.textContent = j.message || "保存できませんでした"; return; }
      V = j.config; dirty = false; renderAll();
      msg.className = "small text-success"; msg.textContent = "保存しました";
    } catch (e) { msg.className = "small text-danger"; msg.textContent = "保存できませんでした"; }
  });
  document.getElementById("iq-reset").addEventListener("click", async function () {
    if (!confirm("聞き取りの設定を既定に戻しますか？（追加した質問も消えます）")) return;
    try {
      var j = await sendJson("{{ url_for('admin.intake_save') }}", { reset: true });
      V = j.config; dirty = false; renderAll();
      msg.className = "small text-success"; msg.textContent = "既定に戻しました";
    } catch (e) { msg.className = "small text-danger"; msg.textContent = "戻せませんでした"; }
  });
  window.addEventListener("beforeunload", function (e) { if (dirty) { e.preventDefault(); e.returnValue = ""; } });
  renderAll();
})();
</script>
{% endblock %}
''',
    'admin/purpose.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('purpose') }}の編集{% endblock %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a></li>
  <li class="breadcrumb-item active">{{ C.tab('purpose') }}</li>
</ol></nav>
<div class="d-flex flex-wrap align-items-center gap-2 mb-3">
  <h2 class="mb-0 me-auto">{{ C.tab('purpose') }}{{ C.tip("ログインなしで見られる「活動目的」のページの文を変えます。保存するとすぐ変わります。空にした章・リンク・メッセージは出しません。") }}</h2>
  <a class="btn btn-sm btn-outline-secondary" href="{{ url_for('main.purpose') }}" target="_blank" rel="noopener"><i class="bi bi-box-arrow-up-right"></i> ページを開く</a>
</div>
<form method="post" action="{{ url_for('admin.save_purpose') }}">
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">大きな見出し</h5>
    <div class="row g-2">
      <div class="col-md-6"><label class="form-label small mb-0" for="pv-headline">1行目</label><input type="text" class="form-control form-control-sm" id="pv-headline" name="headline" maxlength="{{ limits.headline }}" value="{{ p.headline }}"></div>
      <div class="col-md-6"><label class="form-label small mb-0" for="pv-accent">2行目{{ C.tip("青から紫のグラデーションの色を付けて出します。") }}</label><input type="text" class="form-control form-control-sm" id="pv-accent" name="accent" maxlength="{{ limits.accent }}" value="{{ p.accent }}"></div>
      <div class="col-12"><label class="form-label small mb-0" for="pv-lead">見出しの下の一文</label><input type="text" class="form-control form-control-sm" id="pv-lead" name="lead" maxlength="{{ limits.lead }}" value="{{ p.lead }}"></div>
    </div>
  </div></div>
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">目指す姿{{ C.tip("見出しの下に、暗い色の帯で大きく出します。改行したところで行を分けます。両方空にすると出しません。") }}</h5>
    <div class="mb-2"><label class="form-label small mb-0" for="pv-vision">大きな文</label><textarea class="form-control form-control-sm" id="pv-vision" name="vision" rows="2" maxlength="{{ limits.vision }}">{{ p.vision }}</textarea></div>
    <div><label class="form-label small mb-0" for="pv-vision-text">その下の文</label><textarea class="form-control form-control-sm" id="pv-vision-text" name="vision_text" rows="2" maxlength="{{ limits.vision_text }}">{{ p.vision_text }}</textarea></div>
  </div></div>
  {% for ch in p.chapters %}{% set i = loop.index0 %}{% set no = "%02d"|format(loop.index) %}
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">やること {{ no }}{% if loop.first %}{{ C.tip("「そのために、やること」の下に番号を付けて並べます。見出し・文・リンクがすべて空のものは出しません。番号は出すものに上から付きます。") }}{% endif %}</h5>
    <div class="mb-2"><label class="form-label small mb-0" for="pv-ch{{ i }}-title">見出し</label><input type="text" class="form-control form-control-sm" id="pv-ch{{ i }}-title" name="ch{{ i }}_title" maxlength="{{ limits.title }}" value="{{ ch.title }}"></div>
    <div class="mb-2"><label class="form-label small mb-0" for="pv-ch{{ i }}-text">文{{ C.tip("改行したところで行を分けて出します（スマホでは続けて出します）。") }}</label><textarea class="form-control form-control-sm" id="pv-ch{{ i }}-text" name="ch{{ i }}_text" rows="3" maxlength="{{ limits.text }}">{{ ch.text }}</textarea></div>
    <div class="form-label small mb-1">リンク{{ C.tip("表示する文字を空にすると出しません。ボタンはどれも同じ色です。") }}</div>
    {% for ln in ch.links %}{% set j = loop.index0 %}
    <div class="row g-2 align-items-center mb-1">
      <div class="col-md-6"><input type="text" class="form-control form-control-sm" name="ch{{ i }}_link{{ j }}_label" maxlength="{{ limits.label }}" value="{{ ln.label }}" placeholder="表示する文字" aria-label="{{ no }} のリンク {{ j + 1 }} の文字"></div>
      <div class="col-md-6"><select class="form-select form-select-sm" name="ch{{ i }}_link{{ j }}_to" aria-label="{{ no }} のリンク {{ j + 1 }} の行き先">
        <option value="">（行き先を選ぶ）</option>
        {% for key, label, _endpoint in targets %}<option value="{{ key }}"{% if ln.to == key %} selected{% endif %}>{{ label }}</option>{% endfor %}
      </select></div>
    </div>
    {% endfor %}
  </div></div>
  {% endfor %}
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">一番下のメッセージ{{ C.tip("ページの一番下に、色を付けて大きく出します。空にすると出しません。") }}</h5>
    <input type="text" class="form-control form-control-sm" id="pv-closing" name="closing" maxlength="{{ limits.closing }}" value="{{ p.closing }}" aria-label="一番下のメッセージ" placeholder="例: 一緒に、製造部を変えていきましょう！">
  </div></div>
  <div class="d-flex flex-wrap gap-2 mb-4">
    <button class="btn btn-primary btn-sm">保存</button>
    <button class="btn btn-outline-secondary btn-sm" name="reset" value="1" data-confirm="最初の文に戻します。いまの文は消えます。よろしいですか？">最初の文に戻す</button>
  </div>
</form>
{% endblock %}
''',
    'bizmap/_panel.html': r'''{% from "board/_macros.html" import stepper with context %}
{# 業務マップのサイドバーの中身。public のときは人の名前を出さない（txt で名前を伏せる） #}
<div class="bm-panel-meta">{{ task.workplace.name if task.workplace else 'Gr・役割未設定' }}{% if not public and task.respondent and task.respondent.name %}／{{ task.respondent.name }}{% endif %}</div>
<h3 class="bm-panel-name">{{ txt(task.name) }}</h3>
<div class="mb-2">
  <span class="badge text-bg-{{ C.STATUS_BADGE.get(task.status, 'secondary') }}">{{ '順番待ち' if task.status == '受付' else task.status }}</span>
  {% if task.decision and task.decision != '未定' %}<span class="badge text-bg-dark">{{ task.decision }}</span>{% endif %}
</div>
<section class="bm-panel-sec">
  <h4>進み具合</h4>
  {{ stepper(task, small=True) }}
  <p class="small mt-2 mb-0">いまは <b>{{ task.stage_name }}</b>{% if task.is_on_hold %}（保留）{% endif %}</p>
  {% if plan %}<p class="small mt-2 mb-0">着手順番 <b>{{ plan.rank }} 番目</b>（順番待ち {{ plan.total }} 件中）・着手の予定時期 <b>{{ plan.month }}</b></p>{% endif %}
  {% set note = task.board_note %}{% if note %}<p class="small mt-2 mb-0">{{ txt(note) }}</p>{% endif %}
</section>
{% if task.status == '完了' %}
<section class="bm-panel-sec">
  <h4>改善の結果</h4>
  <p class="mb-1">月 {{ C.fmt_num(task.monthly_minutes or 0) }} 分 → {% if task.after_minutes is not none %}{{ C.fmt_num(task.after_minutes) }} 分{% else %}－{% endif %}{% if task.saved_minutes %}<b class="ms-2 text-success">−{{ C.fmt_num(task.saved_minutes) }} 分</b>{% endif %}</p>
  {% if task.result_note %}<p class="small mb-0">{{ txt(task.result_note) }}</p>{% endif %}
</section>
{% endif %}
<section class="bm-panel-sec">
  <h4>業務の内容</h4>
  <dl class="bm-panel-dl">
    <dt>時間</dt><dd>月間 <b>{{ task.monthly_minutes|hours }} 時間</b>{% set parts = [C.FREQUENCY_HINTS.get(task.frequency, task.frequency) if task.frequency == '不定期' else task.frequency, task.duration, (task.headcount or 1)|string ~ '人']|select|list %}（{{ parts|join('／') }}）</dd>
    {% if task.steps %}<dt>手順</dt><dd><ol class="mb-0 ps-3">{% for x in task.steps %}<li>{{ txt(x.action) }}</li>{% endfor %}</ol></dd>{% endif %}
    <dt>目的</dt><dd>{{ txt(task.purpose) or '－' }}</dd>
    <dt>できるもの</dt><dd>{{ txt(task.output) or '－' }}</dd>
    <dt>使う人</dt><dd>{{ txt(task.output_users_list|join('・')) or '－' }}</dd>
    <dt>困りごと</dt><dd>{{ task.pains_list|join('・') or '－' }}</dd>
    <dt>改善の希望</dt><dd>{{ txt(task.wish) or '－' }}</dd>
  </dl>
</section>
{% if not public %}<a class="btn btn-sm btn-outline-primary" href="{{ url_for('cases.detail', task_id=task.id) }}" target="_blank" rel="noopener"><i class="bi bi-box-arrow-up-right"></i> 案件詳細を開く</a>{% endif %}
''',
    'admin/screen.html': r'''{% extends "base.html" %}
{% block title %}画面の文言とタブ{% endblock %}
{% macro tab_rows(rows, group) %}
<ol class="list-group list-group-numbered sc-tabs" data-group="{{ group }}">
  {% for r in rows %}
  <li class="list-group-item sc-tab">
    <input type="hidden" name="order_{{ group }}" value="{{ r.key }}">
    <div class="sc-tab-name">
      <input type="text" class="form-control form-control-sm" name="tab_{{ r.key }}" value="{{ r.value if r.value != r.default else '' }}" placeholder="{{ r.default }}" maxlength="{{ tab_limit }}" aria-label="「{{ r.default }}」のタブの名前">
      {% if r.note %}{{ C.tip(r.note) }}{% endif %}
    </div>
    <div class="btn-group btn-group-sm sc-move" role="group" aria-label="並びを変える">
      <button type="button" class="btn btn-outline-secondary" data-move="up" title="ひとつ左へ（上へ）"><i class="bi bi-arrow-up"></i></button>
      <button type="button" class="btn btn-outline-secondary" data-move="down" title="ひとつ右へ（下へ）"><i class="bi bi-arrow-down"></i></button>
    </div>
  </li>
  {% endfor %}
</ol>
{% endmacro %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb">
  <li class="breadcrumb-item"><a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a></li>
  <li class="breadcrumb-item active">画面の文言とタブ</li>
</ol></nav>
<h2 class="mb-3">画面の文言とタブ{{ C.tip("ヘッダーのタブの名前と並び、「自動化したい業務を登録」の入口の文言を変えます。空の欄は最初の名前（薄い字）のままです。保存するとすぐ全員の画面に出ます。") }}</h2>
<form method="post">
  <div class="row g-3 mb-3">
    <div class="col-lg-6"><div class="card h-100"><div class="card-body">
      <h5 class="card-title">ヘッダーのタブ（だれでも見られる）{{ C.tip("上から順に、ヘッダーの左から並びます。矢印で並びを変えます。タブの名前は、そのタブで開くページの見出しにも使います。") }}</h5>
      {{ tab_rows(user_tabs, "user") }}
    </div></div></div>
    <div class="col-lg-6"><div class="card h-100"><div class="card-body">
      <h5 class="card-title">ヘッダーのタブ（管理者用）{{ C.tip("ログイン中だけ、🔒 の右に並びます。上から順に左から並びます。") }}</h5>
      {{ tab_rows(admin_tabs, "admin") }}
    </div></div></div>
  </div>
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">「自動化したい業務を登録」の入口{{ C.tip("タブを開いたときの、2つの大きなボタンの文言です。見出しはタブの名前と同じです。ボタンの名前は、その先のページの見出しにも使います（手順書のページ）。") }}</h5>
    <div class="row g-3">
      {% for e in entry %}
      <div class="{{ 'col-md-4' if e.key.endswith('_title') else 'col-md-8' }}">
        <label class="form-label small mb-1" for="entry-{{ e.key }}">{{ e.name }}</label>
        <input type="text" class="form-control" id="entry-{{ e.key }}" name="entry_{{ e.key }}" value="{{ e.value if e.value != e.default else '' }}" placeholder="{{ e.default }}" maxlength="{{ e.limit }}">
      </div>
      {% endfor %}
    </div>
  </div></div>
  <div class="d-flex flex-wrap gap-2">
    <button class="btn btn-primary">保存</button>
    <button class="btn btn-outline-secondary" name="reset" value="1" data-confirm="タブの名前・並びと入口の文言を、最初に戻しますか？">最初に戻す</button>
  </div>
</form>
{% endblock %}
{% block scripts %}
<script>
// 矢印で行を上下に動かす（送る順番が、タブの並びになる）
document.addEventListener("click", function (e) {
  var b = e.target.closest ? e.target.closest("[data-move]") : null;
  if (!b) return;
  var row = b.closest(".sc-tab"), list = row.parentNode;
  if (b.dataset.move === "up" && row.previousElementSibling) list.insertBefore(row, row.previousElementSibling);
  if (b.dataset.move === "down" && row.nextElementSibling) list.insertBefore(row.nextElementSibling, row);
  b.focus();
});
</script>
{% endblock %}
''',
    'admin/dashboard.html': r'''{% extends "base.html" %}
{% block title %}利用者向けダッシュボード{% endblock %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb">
  <li class="breadcrumb-item"><a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a></li>
  <li class="breadcrumb-item active">利用者向けダッシュボード</li>
</ol></nav>
<div class="d-flex flex-wrap justify-content-between align-items-center gap-2 mb-3">
  <h2 class="mb-0">利用者向けダッシュボード{{ C.tip("ログインしていない人のナビに出る「ダッシュボード」に、どの項目を出すかを選びます。管理者のダッシュボードには、いつも全部の項目と「次のアクション」が出ます。1つも選ばないと、利用者のナビに「ダッシュボード」は出ません。") }}</h2>
  <a class="btn btn-sm btn-outline-secondary" href="{{ url_for('main.public_dashboard') }}" target="_blank" rel="noopener"><i class="bi bi-box-arrow-up-right"></i> 利用者向けを開く</a>
</div>
<form method="post">
  <div class="row g-3 mb-3">
  {% for group, items in groups %}
    <div class="col-md-6 col-xl-4"><div class="card h-100"><div class="card-body">
      <h5 class="card-title">{{ group }}</h5>
      {% for key, label in items %}<div class="form-check mb-1"><input class="form-check-input" type="checkbox" name="items" value="{{ key }}" id="dash-{{ key }}"{% if key in chosen %} checked{% endif %}><label class="form-check-label" for="dash-{{ key }}">{{ label }}</label></div>
      {% endfor %}
    </div></div></div>
  {% endfor %}
  </div>
  <div class="d-flex flex-wrap gap-2">
    <button class="btn btn-primary">保存</button>
    <button class="btn btn-outline-secondary" name="reset" value="1" data-confirm="最初の選び方に戻しますか？">最初の選び方に戻す</button>
  </div>
</form>
{% endblock %}
''',
    'admin/mail.html': r'''{% extends "base.html" %}
{% block title %}メール設定{% endblock %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a></li>
  <li class="breadcrumb-item active">メール設定</li>
</ol></nav>
<h2 class="mb-3">メール設定{{ C.tip("「手順書を送り登録」で送られた手順書を、推進メンバーへメールで届けます。config.py の SMTP_〜・MAIL_〜 が初期値で、ここで保存した値が優先されます。保存するとすぐ効きます（再起動は不要）。") }}</h2>
<p class="mb-3{% if problems %} text-danger{% endif %}" id="mail-status">{{ status }}</p>
<form method="post" action="{{ url_for('admin.save_mail') }}" autocomplete="off">
  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">送信サーバー{{ C.tip("社内リレー宛にそのまま送ります。分からないときは情報システム部門に確かめてください。暗号化と認証が要るサーバーのときは、config.py の SMTP_SECURITY・SMTP_USER・SMTP_PASSWORD に書きます（画面には出しません）。") }}</h5>
    <div class="row g-2">
      <div class="col-md-6"><label class="form-label small mb-0" for="mail-host">ホスト名</label><input type="text" class="form-control form-control-sm" id="mail-host" name="host" value="{{ m.host }}" placeholder="例: relay.example.co.jp"></div>
      <div class="col-6 col-md-3"><label class="form-label small mb-0" for="mail-port">ポート</label><input type="number" class="form-control form-control-sm" id="mail-port" name="port" min="1" max="65535" value="{{ m.port }}"></div>
      <div class="col-6 col-md-3"><label class="form-label small mb-0" for="mail-timeout">タイムアウト（秒）</label><input type="number" class="form-control form-control-sm" id="mail-timeout" name="timeout" min="1" max="300" value="{{ m.timeout }}"></div>
    </div>
    <p class="small text-muted mb-0 mt-2">{{ security }}</p>
  </div></div>

  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">差出人{{ C.tip("メールの From になるアドレスです。サーバーによっては、決まったアドレス以外では送れません。表示名が空なら、ポータル名（" ~ portal_name ~ "）になります。") }}</h5>
    <div class="row g-2">
      <div class="col-md-6"><label class="form-label small mb-0" for="mail-sender">差出人アドレス</label><input type="text" class="form-control form-control-sm" id="mail-sender" name="sender" value="{{ m.sender }}" placeholder="例: teikei-portal@example.co.jp"></div>
      <div class="col-md-6"><label class="form-label small mb-0" for="mail-sender-name">差出人の表示名</label><input type="text" class="form-control form-control-sm" id="mail-sender-name" name="sender_name" value="{{ m.sender_name }}" placeholder="{{ portal_name }}"></div>
    </div>
  </div></div>

  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">文面の決まり{{ C.tip("このアプリから出すメールは、全部この形で送られます。{app} と書くとポータル名に置き換わります。空にすると断り書きを付けません。") }}</h5>
    <label class="form-label small mb-0" for="mail-body-header">本文の冒頭に必ず入れる断り書き</label>
    <textarea class="form-control form-control-sm font-monospace" id="mail-body-header" name="body_header" rows="4">{{ m.body_header }}</textarea>
    <div class="form-check mt-2"><input class="form-check-input" type="checkbox" id="mail-show-sender" name="show_sender" value="1"{% if m.show_sender %} checked{% endif %}><label class="form-check-label small" for="mail-show-sender">本文に「送信者（ユーザーID）」の行を入れる</label></div>
    <div class="small text-muted mt-2">実際に送られる形</div>
    <pre class="mail-sample" id="mail-sample">{{ sample }}</pre>
  </div></div>

  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">手順書の送り先{{ C.tip("「手順書を送り登録」の依頼が届くアドレス（推進メンバー）。1行に1件。") }}</h5>
    <textarea class="form-control form-control-sm" id="mail-request-to" name="request_to" rows="3" placeholder="例: kaizen-team@example.co.jp">{{ m.to|join("\n") }}</textarea>
  </div></div>

  <div class="card mb-3"><div class="card-body">
    <h5 class="card-title">送信のしかた</h5>
    <div class="form-check"><input class="form-check-input" type="checkbox" id="mail-dry-run" name="dry_run" value="1"{% if m.dry_run %} checked{% endif %}><label class="form-check-label" for="mail-dry-run">テスト送信モード（送らずに本文だけ .eml で残す）</label>{{ C.tip("残す場所: " ~ outbox ~ "。手順書（添付）は保存しません。.eml は Outlook で開けます。本番の送信サーバーを入れて、「送り先にテストメールを送る」で届くのを確かめてから外してください。") }}</div>
  </div></div>

  <div class="d-flex flex-wrap gap-2 mb-3">
    <button class="btn btn-primary btn-sm">保存</button>
    <button class="btn btn-outline-secondary btn-sm" formaction="{{ url_for('admin.test_mail_connection') }}">保存して送信サーバーへの接続を確認</button>
    <button class="btn btn-outline-secondary btn-sm" formaction="{{ url_for('admin.mail_test_send') }}">保存して送り先にテストメールを送る</button>
  </div>
</form>

<details class="card mb-3" id="mail-log">
  <summary class="card-body py-2">送信の記録（{{ records|length }} 件）{{ C.tip("直近 50 件。アプリを起動し直すと消えます。") }}</summary>
  <div class="card-body pt-0">
    {% if records %}
    <div class="table-responsive"><table class="table table-sm align-middle mb-0">
      <thead><tr><th>日時</th><th>種類</th><th>件名</th><th>添付</th><th>結果</th></tr></thead>
      <tbody>
      {% for r in records %}
        <tr><td class="text-nowrap">{{ r.at }}</td><td class="text-nowrap">{{ r.kind }}</td><td>{{ r.subject }}</td><td>{{ r.attachments|join("、") }}</td>
          <td class="{{ 'text-success' if r.ok else 'text-danger' }}">{{ r.message }}</td></tr>
      {% endfor %}
      </tbody>
    </table></div>
    {% else %}<p class="small text-muted mb-0">まだありません。</p>{% endif %}
  </div>
</details>
{% endblock %}
''',
    'admin/map_vocab.html': r'''{% extends "base.html" %}
{% block title %}業務マップの区分{% endblock %}
{% macro vocab_card(group, title, tip, columns, add_label) -%}
<div class="card mb-3 mv-card"><div class="card-body">
    <h5 class="card-title">{{ title }}{{ C.tip(tip) }}</h5>
    <div class="table-responsive"><table class="table table-sm align-middle mv-table" data-group="{{ group }}"><thead><tr><th></th><th>名前</th><th>判定に使う語</th><th>除く語</th><th>アイコン</th>{% for c in columns %}<th>{{ c }}</th>{% endfor %}<th></th></tr></thead><tbody></tbody></table></div>
    <button type="button" class="btn btn-sm btn-outline-primary mv-add" data-group="{{ group }}"><i class="bi bi-plus-lg"></i> {{ add_label }}</button>
  </div></div>
{%- endmacro %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a></li>
  <li class="breadcrumb-item active">業務マップの区分</li>
</ol></nav>
<h2 class="mb-3">業務マップの区分{{ C.tip("業務マップは「作業」「情報」の箱と、「仕事の流れ」「情報の流れ」の線だけで描きます。ここでは、作業のだれ・情報の媒体・情報の流れの方法・仕事の流れの引き継ぎ方の区分と、名前から見分けるための語を決めます。業務マップ・案件の流れ図・聞き取り中の図・編集画面の判定がそろって変わります（編集画面で手で選んだものは残ります）。\n判定に使う語は「、」で区切ります。英字の語は単語として見分け、全角の英数字は半角とみなします。「～課」のように「～」で始めると語尾だけで見分けます（後ろが文末・かっこ・ひらがなのとき）。「除く語」の部分は判定に使いません（例: Word の除く語に「パスワード」）。上から順に見て、最初に当てはまった区分になります（▲▼で順番を変えられます）。「組み込み」の行は判定と書き戻しに使うため消せませんが、名前や語は変えられます。") }}</h2>
<div id="mv-app">
  {{ vocab_card('actors', '作業のだれ（担い手）', "作業の箱に付く「だれがやるか」。渡す相手・前後の作業の担い手を名前から見分けます。氏名は出さず、Gr・役割・役職・部署で表します。先にGr・役割マスタの名前で判定し、当たらなければここの語で判定します。「利用者の区分」は、業務データへ反映するときの利用者（職場内・上司・他部署・顧客・社外）です。", ['利用者の区分'], '区分を追加') }}
  {{ vocab_card('media', '情報の媒体', "情報の箱の形とアイコンになる「どんな形の情報か」。どれにも当たらないものは「不明」になります。線の既定の方法は、方法の分からない線に推定として灰色で出す方法です（「なし」なら出しません）。", ['形', '線の既定の方法'], '媒体を追加') }}
  {{ vocab_card('methods', '情報の流れの方法', "情報の線のラベルになる「どうやって渡すか」。「渡し方」は線だけ、「置き場」（システム・共有フォルダ）は情報の箱を置いたうえで線の方法にもなります。アイコンを選ぶと、線のラベルの方法の名前の前に出ます（「なし」なら名前だけ）。既定の向きは仕事の流れの引き継ぎ方を決めるのに、箱がないときの媒体は口頭のやりとりなどで置く情報の箱に使います。", ['種類', '既定の向き', '箱がないときの媒体'], '方法を追加') }}
  <div class="card mb-3 mv-card"><div class="card-body">
    <h5 class="card-title">仕事の流れの引き継ぎ方{{ C.tip("作業から次の作業へ仕事が移るときの2つのパターン。手順の文や渡し方にここの語（動詞）があれば、その引き継ぎ方になります。同じ人が続けて行う作業の間は「引き継ぎなし」です。") }}</h5>
    <div class="row g-2">
      <div class="col-md-6"><label class="form-label small mb-0">前の作業から伝えに行く</label><input type="text" class="form-control form-control-sm mb-1" id="mv-push-label" maxlength="20"><input type="text" class="form-control form-control-sm" id="mv-push-words" placeholder="判定に使う語（例: 渡す、送る）"></div>
      <div class="col-md-6"><label class="form-label small mb-0">後ろの作業が取りに行く</label><input type="text" class="form-control form-control-sm mb-1" id="mv-pull-label" maxlength="20"><input type="text" class="form-control form-control-sm" id="mv-pull-words" placeholder="判定に使う語（例: 集める、取りに）"></div>
    </div>
  </div></div>
  <div class="card mb-3 mv-card"><div class="card-body">
    <h5 class="card-title">判定のお試し{{ C.tip("名前や文を入れると、いま画面にある設定（保存前でも）でどう見分けるかを出します。") }}</h5>
    <div class="d-flex gap-2 flex-wrap"><input type="text" class="form-control form-control-sm" style="max-width: 28rem" id="mv-try" placeholder="例: 残業予定表（Excel）をメール送付、品質保証課 課長"><button type="button" class="btn btn-sm btn-outline-secondary text-nowrap" id="mv-try-btn">見分ける</button></div>
    <dl class="row small mt-2 mb-0 mv-try-out" id="mv-try-out"></dl>
  </div></div>
  <div class="mv-savebar">
    <button type="button" class="btn btn-primary" id="mv-save"><i class="bi bi-check2"></i> 保存</button>
    <button type="button" class="btn btn-outline-danger" id="mv-reset">既定に戻す</button>
    <span class="small" id="mv-msg" role="status"></span>
  </div>
</div>
<script type="application/json" id="mv-data">{{ vocab_json|safe }}</script>
<script type="application/json" id="mv-choices">{{ choices_json|safe }}</script>
{% endblock %}
{% block scripts %}
<script>
(function () {
  var V = JSON.parse(document.getElementById("mv-data").textContent);
  var CH = JSON.parse(document.getElementById("mv-choices").textContent);
  var msg = document.getElementById("mv-msg");
  var dirty = false;
  function touch() { dirty = true; msg.className = "small text-muted"; msg.textContent = "未保存の変更があります"; }
  var el = uiEl;
  function select(map, value, onChange) {
    var s = el("select", "form-select form-select-sm");
    Object.keys(map).forEach(function (k) { var o = el("option", null, map[k]); o.value = k; if (k === (value || "")) o.selected = true; s.appendChild(o); });
    s.addEventListener("change", function () { onChange(s.value); touch(); });
    return s;
  }
  function input(value, ph, onInput, max) {
    var i = el("input", "form-control form-control-sm"); i.type = "text"; i.value = value || ""; if (ph) i.placeholder = ph; if (max) i.maxLength = max;
    i.addEventListener("input", function () { onInput(i.value); touch(); });
    return i;
  }
  function cell(tr, child, cls) { var td = el("td", cls); td.appendChild(child); tr.appendChild(td); }
  var OTHER = { media: "methods", methods: "media" };  // 方法と媒体は、互いの行を選択肢にしている
  function renderPair(group) { render(group); if (OTHER[group]) render(OTHER[group]); }
  function relabel(group, r) {
    if (!OTHER[group]) return;
    document.querySelectorAll('.mv-table[data-group="' + OTHER[group] + '"] option').forEach(function (o) { if (o.value === r.key) o.textContent = r.label; });
  }
  function render(group) {
    var tbody = document.querySelector('.mv-table[data-group="' + group + '"] tbody');
    tbody.innerHTML = "";
    var rows = V[group];
    rows.forEach(function (r, i) {
      var tr = el("tr", "mv-row");
      var mv = el("div", "mv-move");
      var up = el("button", "btn btn-sm btn-light", "▲"); up.type = "button"; up.disabled = i === 0; up.title = "上へ（優先を上げる）";
      var dn = el("button", "btn btn-sm btn-light", "▼"); dn.type = "button"; dn.disabled = i === rows.length - 1; dn.title = "下へ";
      up.addEventListener("click", function () { rows.splice(i - 1, 0, rows.splice(i, 1)[0]); touch(); renderPair(group); });
      dn.addEventListener("click", function () { rows.splice(i + 1, 0, rows.splice(i, 1)[0]); touch(); renderPair(group); });
      mv.appendChild(up); mv.appendChild(dn);
      cell(tr, mv, "text-nowrap");
      var nameBox = el("div", "d-flex align-items-center gap-1");
      nameBox.appendChild(input(r.label, "名前", function (v) { r.label = v; relabel(group, r); }, 30));
      if (r.builtin) nameBox.appendChild(el("span", "badge text-bg-light border", "組み込み"));
      cell(tr, nameBox);
      cell(tr, input(r.words, "例: Excel、エクセル、xlsx", function (v) { r.words = v; }), "mv-words");
      cell(tr, input(r.exclude, "", function (v) { r.exclude = v; }));
      var wrap = el("div", "d-flex align-items-center gap-1");
      var icons = group === "methods" ? { "": "なし" } : {};
      CH.icons.forEach(function (k) { icons[k] = k.replace(/^bi-/, ""); });
      var prev = el("i", "bi " + (r.icon || "") + " mv-icon");
      wrap.appendChild(select(icons, r.icon || "", function (v) { r.icon = v; prev.className = "bi " + v + " mv-icon"; }));
      wrap.appendChild(prev);
      cell(tr, wrap);
      if (group === "actors") cell(tr, select(CH.users, r.user, function (v) { r.user = v; }));
      if (group === "media") {
        cell(tr, select(CH.shapes, r.shape, function (v) { r.shape = v; }));
        var ms = { "": "なし" }; V.methods.forEach(function (m) { ms[m.key] = m.label; });
        cell(tr, select(ms, r.method || "", function (v) { r.method = v; }));
      }
      if (group === "methods") {
        cell(tr, select(CH.kinds, r.kind, function (v) { r.kind = v; }));
        cell(tr, select(CH.directions, r.direction, function (v) { r.direction = v; }));
        var media = {}; V.media.forEach(function (m) { media[m.key] = m.label; });
        cell(tr, select(media, r.medium, function (v) { r.medium = v; }));
      }
      var del = el("button", "btn btn-sm btn-outline-danger", "削除"); del.type = "button";
      del.disabled = !!r.builtin; if (r.builtin) del.title = "組み込みの行は消せません";
      del.addEventListener("click", function () {
        rows.splice(i, 1);
        if (group === "methods") V.media.forEach(function (m) { if (m.method === r.key) m.method = ""; });  // 保存したときのサーバーの後始末と同じ
        if (group === "media") V.methods.forEach(function (m) { if (m.medium === r.key) m.medium = "unknown"; });
        touch(); renderPair(group);
      });
      cell(tr, del);
      tbody.appendChild(tr);
    });
  }
  function renderAll() {
    ["actors", "media", "methods"].forEach(render);
    ["push", "pull"].forEach(function (k) {
      document.getElementById("mv-" + k + "-label").value = V.handoff[k].label;
      document.getElementById("mv-" + k + "-words").value = V.handoff[k].words;
    });
  }
  ["push", "pull"].forEach(function (k) {
    document.getElementById("mv-" + k + "-label").addEventListener("input", function (e) { V.handoff[k].label = e.target.value; touch(); });
    document.getElementById("mv-" + k + "-words").addEventListener("input", function (e) { V.handoff[k].words = e.target.value; touch(); });
  });
  document.querySelectorAll(".mv-add").forEach(function (b) {
    b.addEventListener("click", function () {
      var g = b.dataset.group;
      V._seq = (Number(V._seq) || 0) + 1;  // 新しい行にもキーを付ける（保存前に、ほかの行の選択肢で選べるように）
      var row = { key: "u" + V._seq, label: "", words: "", exclude: "" };
      if (g === "actors") { row.icon = "bi-person-fill"; row.user = ""; }
      if (g === "media") { row.icon = "bi-file-earmark"; row.shape = "doc"; row.method = ""; }
      if (g === "methods") { row.icon = ""; row.kind = "channel"; row.direction = ""; row.medium = "unknown"; }
      V[g].push(row);
      touch();
      renderPair(g);
      var inputs = document.querySelectorAll('.mv-table[data-group="' + g + '"] tbody tr:last-child input');
      if (inputs[0]) inputs[0].focus();
    });
  });
  document.getElementById("mv-try-btn").addEventListener("click", async function () {
    var t = document.getElementById("mv-try").value.trim();
    var out = document.getElementById("mv-try-out");
    out.innerHTML = "";
    if (!t) return;
    var j;
    try {
      j = await sendJson("{{ url_for('admin.map_vocab_try') }}", { vocab: V, text: t });
    } catch (e) { out.appendChild(el("dd", "col-12 text-danger mb-1", "試せませんでした。通信状態やログインを確かめてください")); return; }
    [["情報の箱なら 媒体", j.medium], ["作業の箱なら だれ", j.who], ["線なら 方法", j.method], ["手順の欄なら", j.role], ["引き継ぎ方", j.handoff]].forEach(function (p) {
      out.appendChild(el("dt", "col-sm-4 fw-normal text-muted", p[0]));
      out.appendChild(el("dd", "col-sm-8 mb-1", p[1]));
    });
  });
  document.getElementById("mv-try").addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); document.getElementById("mv-try-btn").click(); } });
  document.getElementById("mv-save").addEventListener("click", async function () {
    try {
      var j = await sendJson("{{ url_for('admin.map_vocab_save') }}", { vocab: V });
      if (!j.success) throw new Error("failed");
      V = j.vocab; dirty = false; renderAll();
      msg.className = "small text-success"; msg.textContent = "保存しました";
    } catch (e) { msg.className = "small text-danger"; msg.textContent = "保存できませんでした"; }
  });
  document.getElementById("mv-reset").addEventListener("click", async function () {
    if (!confirm("区分と判定の語を既定に戻しますか？（追加した区分も消えます）")) return;
    try {
      var j = await sendJson("{{ url_for('admin.map_vocab_save') }}", { reset: true });
      V = j.vocab; dirty = false; renderAll();
      msg.className = "small text-success"; msg.textContent = "既定に戻しました";
    } catch (e) { msg.className = "small text-danger"; msg.textContent = "戻せませんでした"; }
  });
  window.addEventListener("beforeunload", function (e) { if (dirty) { e.preventDefault(); e.returnValue = ""; } });
  renderAll();
})();
</script>
{% endblock %}
''',
    'admin/index.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('admin') }}{% endblock %}
{% block content %}
<h2 class="mb-3">{{ C.tab('admin') }}</h2>

<div class="row g-3">
  <div class="col-lg-6">
    <form method="post" action="{{ url_for('admin.save_settings') }}" class="card mb-3"><div class="card-body">
      <h5 class="card-title">プロジェクト設定</h5>
      <div class="mb-2"><label class="form-label small mb-0">ポータル名</label><input type="text" name="project_name" class="form-control form-control-sm" value="{{ settings.project_name }}"></div>
      <div class="mb-2"><label class="form-label small mb-0" for="project-subtitle">サブタイトル{{ C.tip("画面の左上、プロジェクト名の下に小さく出す一言です。空にすると出しません。") }}</label><input type="text" name="project_subtitle" id="project-subtitle" class="form-control form-control-sm" maxlength="40" value="{{ settings.project_subtitle }}"></div>
      <div class="form-check mb-2">
        <input class="form-check-input" type="checkbox" name="board_show_names" value="1" id="board-show-names" {% if settings.board_show_names != '0' %}checked{% endif %}>
        <label class="form-check-label small" for="board-show-names">案件進捗に登録者の氏名を表示する（外すとGr・役割名のみ）</label>
      </div>
      <div class="mb-2"><label class="form-label small mb-0" for="starts-per-month">1か月に着手できる件数{{ C.tip("順番待ちの案件の「着手の予定時期」の目安を計算するのに使います。順番が早い案件から、来月に N 件、その次の月に N 件…と割り当てます。") }}</label><input type="number" name="starts_per_month" id="starts-per-month" class="form-control form-control-sm" style="max-width: 7rem" min="1" max="99" value="{{ C.starts_per_month() }}"></div>
      <button class="btn btn-primary btn-sm">保存</button>
    </div></form>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">活動目的{{ C.tip("ナビの一番左「活動目的」のページの見出し・目指す姿・やること・リンク・一番下のメッセージを変えます。保存するとすぐ変わります。") }}</h5>
      <a class="btn btn-sm btn-outline-primary" href="{{ url_for('admin.purpose_page') }}"><i class="bi bi-flag"></i> 活動目的を編集</a>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">画面の文言とタブ{{ C.tip("ヘッダーのタブの名前と並び、「自動化したい業務を登録」の入口の2つのボタンの文言を変えます。") }}</h5>
      <a class="btn btn-sm btn-outline-primary" href="{{ url_for('admin.screen_page') }}"><i class="bi bi-input-cursor-text"></i> タブと文言を編集</a>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">利用者向けダッシュボード{{ C.tip("ログインしていない人に見せるダッシュボードに、どの項目を出すかを選びます。") }}</h5>
      <a class="btn btn-sm btn-outline-primary" href="{{ url_for('admin.public_dashboard_page') }}"><i class="bi bi-speedometer2"></i> 表示する項目を選ぶ</a>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">ログインとユーザーIDの照会</h5>
      <p class="small mb-1">{{ auth_status }}</p>
      <p class="small mb-0">{{ ldap_status }}</p>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">メール（手順書の送り先）{{ C.tip("「手順書を送り登録」で送られた手順書を、推進メンバーへメールで届けます。") }}</h5>
      <p class="small mb-2">{{ mail_status }}</p>
      <a class="btn btn-sm btn-outline-primary" href="{{ url_for('admin.mail_page') }}"><i class="bi bi-envelope"></i> メール設定</a>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">業務マップの区分{{ C.tip("業務マップの「作業」「情報」「仕事の流れ」「情報の流れ」に付く区分（だれ・媒体・方法・引き継ぎ方）と、名前から見分けるための語を決めます。") }}</h5>
      <a class="btn btn-sm btn-outline-primary" href="{{ url_for('admin.map_vocab_page') }}"><i class="bi bi-diagram-3"></i> 業務マップの区分を設定</a>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">月次アンケート{{ C.tip("毎月の設問を編集します。") }}</h5>
      <div class="d-flex flex-wrap gap-2">
        <a class="btn btn-sm btn-outline-primary" href="{{ url_for('monthly.survey_admin') }}">月次の設問を編集</a>
      </div>
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">AI の聞き取り（自動化したい業務を登録）{{ C.tip("AI が本人に聞く項目・順番・聞き方・ルール・使う道具を決めます。保存するとすぐ効きます。") }}</h5>
      <a class="btn btn-sm btn-outline-primary" href="{{ url_for('admin.intake_page') }}"><i class="bi bi-chat-dots"></i> 聞き取りの設定</a>
    </div></div>

    <form method="post" action="{{ url_for('admin.save_ai_settings') }}" class="card mb-3" autocomplete="off"><div class="card-body">
      <h5 class="card-title">AI連携（ChatGPT API）{{ C.tip("空欄のままなら AI は使わず、ルールベースで同じ形式の分析をします（既定の URL やモデル名はありません）。保存すればすぐ反映され、再起動は不要です。temperature / top_p は送りません。") }}</h5>
      <p class="mb-2">{{ ai_status }}</p>
      <div class="mb-2"><label class="form-label small mb-0">API の URL（/chat/completions まで）</label><input type="text" name="openai_api_url" class="form-control form-control-sm" value="{{ settings.openai_api_url }}" placeholder="AIワークハブと同じ、社内の中継サービスの URL"></div>
      <div class="mb-2"><label class="form-label small mb-0">API キー</label><input type="text" name="openai_api_key" class="form-control form-control-sm" value="{{ settings.openai_api_key }}"></div>
      <div class="mb-2"><label class="form-label small mb-0">モデル名</label><input type="text" name="openai_model" class="form-control form-control-sm" value="{{ settings.openai_model }}" placeholder="社内で案内されている GPT-5 系・GPT-6 系の名前"></div>
      <div class="d-flex flex-wrap gap-2">
        <button class="btn btn-primary btn-sm">保存</button>
        <button class="btn btn-outline-secondary btn-sm" formaction="{{ url_for('admin.test_ai_settings') }}">保存して接続テスト</button>
      </div>
    </div></form>

    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">データ{{ C.tip("データは instance/portal.sqlite3 に保存されます。バックアップはこのファイルをコピーしてください。") }}</h5>
      <p class="small mb-2">回答した人 {{ answered_count }} 人／業務 {{ task_count }} 件（うちデモ {{ demo_count }} 件）</p>
      <div class="d-flex flex-wrap gap-2">
        <form method="post" action="{{ url_for('admin.load_demo') }}" data-confirm="デモデータを投入します（既存のデモデータは入れ替えます）。よろしいですか？">
          <button class="btn btn-sm btn-outline-primary">デモデータを投入</button>
        </form>
        <form method="post" action="{{ url_for('admin.remove_demo') }}" data-confirm="デモデータを削除します。よろしいですか？">
          <button class="btn btn-sm btn-outline-danger" {% if not demo_active %}disabled{% endif %}>デモデータを削除</button>
        </form>
      </div>
    </div></div>
  </div>

  <div class="col-lg-6">
    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">Gr・役割マスタ{{ C.tip("Gr・役割名は直して保存できます（業務・回答の紐づきはそのまま）。業務・月次の回答・対象者・「自動化したい業務を登録」の回答者が使っているGr・役割は削除できません。") }}</h5>
      {% for w in workplaces %}
      {% set used = workplace_usage.get(w.id) %}
      <form method="post" action="{{ url_for('admin.update_workplace', workplace_id=w.id) }}" class="row g-1 align-items-center mb-2">
        <div class="col-8"><input type="text" name="name" class="form-control form-control-sm" value="{{ w.name }}" required aria-label="Gr・役割名"></div>
        <div class="col-4 d-flex gap-1 justify-content-end">
          <button class="btn btn-sm btn-outline-primary">保存</button>
          <button class="btn btn-sm btn-outline-danger" formaction="{{ url_for('admin.delete_workplace', workplace_id=w.id) }}" {% if used %}disabled title="使われているGr・役割は削除できません"{% endif %} data-confirm="「{{ w.name }}」を削除しますか？">削除</button>
        </div>
        <div class="col-12 small text-muted">{{ used|join('・') if used else '未使用（削除できます）' }}</div>
      </form>
      {% endfor %}
      <form method="post" action="{{ url_for('admin.add_workplace') }}" class="d-flex gap-2 mt-2">
        <input type="text" name="name" class="form-control form-control-sm" placeholder="Gr・役割名" required>
        <button class="btn btn-sm btn-primary text-nowrap">追加</button>
      </form>
    </div></div>
  </div>
</div>
{% endblock %}
''',
    'auth/login.html': r'''{% extends "base.html" %}
{% block title %}ログイン{% endblock %}
{% block content %}
<div class="login-wrap">
  <div class="card login-card"><div class="card-body">
    <div class="login-mark"><i class="bi bi-person-lock"></i></div>
    <h1 class="login-title">ログイン</h1>
    <p class="login-sub">推進メンバー用です。{% for t in C.nav_tabs(False) %}「{{ t.label }}{% if t.key == 'bizmap' %}（人の名前なし）{% endif %}」{% endfor %}はログインなしで使えます。</p>
    {% if error %}<div class="alert alert-danger py-2 small">{{ error }}</div>{% endif %}
    <form method="post" action="{{ url_for('auth.login') }}">
      <input type="hidden" name="next" value="{{ next }}">
      <div class="mb-3">
        <label class="form-label" for="emp_id">ID</label>
        <input type="text" name="emp_id" id="emp_id" class="form-control form-control-lg" value="{{ emp_id }}" autocomplete="username" autofocus required>
      </div>
      <div class="mb-3">
        <label class="form-label" for="password">パスワード</label>
        <input type="password" name="password" id="password" class="form-control form-control-lg" autocomplete="current-password" required>
      </div>
      <button class="btn btn-primary btn-lg w-100">ログイン</button>
    </form>
  </div></div>
  <p class="text-center small mt-3"><a href="{{ url_for('board.index') }}">{{ C.tab('board') }}へ戻る</a></p>
</div>
{% endblock %}
''',
    'base.html': r'''<!doctype html>
<html lang="ja">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="theme-color" content="#f7f5f1">
  <title>{% block title %}{% endblock %} | {{ settings.project_name or C.DEFAULT_SETTINGS.project_name }}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400..700&family=Noto+Sans+JP:wght@400..700&display=swap" rel="stylesheet">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css" rel="stylesheet">
  <link href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css" rel="stylesheet">
  <link rel="stylesheet" href="{{ url_for('static', filename='style.css') }}">
</head>
<body>
<header class="app-header sticky-top">
<nav class="navbar navbar-expand-xl app-nav">
  <div class="container">
    <a class="navbar-brand" href="{{ url_for('main.index' if current_user else 'board.index') }}"><span class="brand-mark">0</span><span class="brand-text"><span class="brand-name">{{ settings.project_name or C.DEFAULT_SETTINGS.project_name }}</span>{% if settings.project_subtitle %}<span class="brand-sub">{{ settings.project_subtitle }}</span>{% endif %}</span></a>
    <button class="navbar-toggler" type="button" data-bs-toggle="collapse" data-bs-target="#nav" aria-label="メニュー">
      <span class="navbar-toggler-icon"></span>
    </button>
    <div class="collapse navbar-collapse" id="nav">
      {% set bp = request.blueprint %}
      <ul class="navbar-nav me-auto">
        {# タブの名前と並びは 管理 →「画面の文言とタブ」で変える（C.nav_tabs） #}
        {% for t in C.nav_tabs(False) %}<li class="nav-item"><a class="nav-link {% if t.active %}active{% endif %}" href="{{ t.href }}">{{ t.label }}</a></li>
        {% endfor %}
        {% if current_user %}
        <li class="nav-sep" aria-hidden="true"></li>
        <li class="nav-lock" title="管理者メニュー"><i class="bi bi-lock-fill"></i></li>
        {% for t in C.nav_tabs(True) %}<li class="nav-item"><a class="nav-link nav-link-admin {% if t.active %}active{% endif %}" href="{{ t.href }}">{{ t.label }}</a></li>
        {% endfor %}
        {% endif %}
      </ul>
      {% if current_user %}
      <form method="post" action="{{ url_for('auth.logout') }}" class="d-inline"><button class="nav-admin" title="{{ current_user.name }}としてログイン中">ログアウト</button></form>
      {% else %}
      <a class="nav-admin" href="{{ url_for('auth.login') }}">管理者メニュー</a>
      {% endif %}
    </div>
  </div>
</nav>
</header>

<main class="container py-4">
  {% if demo_active %}
  <div class="alert alert-warning demo-banner py-2 small" role="status"><i class="bi bi-cone-striped"></i> <strong>デモデータを表示中</strong>：架空の人・業務・回答が入っています。数字や一覧は実際の活動ではありません。{% if current_user %}<a href="{{ url_for('admin.index') }}" class="alert-link">管理</a>の「デモデータを削除」で消せます。{% endif %}</div>
  {% endif %}
  {% with messages = get_flashed_messages(with_categories=true) %}
    {% set toasts = [] %}
    {% for category, message in messages %}
      {% if category in ('success', 'info', 'secondary', 'message') %}
        {% set _ = toasts.append((category, message)) %}
      {% else %}
      <div class="alert alert-{{ category }} alert-dismissible fade show" role="alert">
        {{ message }}
        <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="閉じる"></button>
      </div>
      {% endif %}
    {% endfor %}
    {% if toasts %}
    <div class="ui-toasts" role="status" aria-live="polite">
      {% for category, message in toasts %}
      <div class="alert alert-{{ 'secondary' if category == 'message' else category }} alert-dismissible fade show" role="alert">
        <i class="bi {{ 'bi-check-circle-fill' if category == 'success' else 'bi-info-circle-fill' }}"></i>{{ message }}
        <button type="button" class="btn-close" data-bs-dismiss="alert" aria-label="閉じる"></button>
      </div>
      {% endfor %}
    </div>
    {% endif %}
  {% endwith %}
  {% block content %}{% endblock %}
</main>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
<script src="{{ url_for('static', filename='app.js') }}"></script>
{% block scripts %}{% endblock %}
</body>
</html>
''',
    'bizmap/edit.html': r'''{% extends "base.html" %}
{% from "flow/_macros.html" import fe_stage with context %}
{% block title %}{{ C.tab('admin_bizmap') }}の編集{% endblock %}
{% block content %}
<div id="fe-app" class="fe-wrap"
     data-kind="{{ kind }}" data-workplace="{{ workplace_id or '' }}"
     data-api="{{ url_for('bizmap.api_graph_get') }}">
  <div class="fe-toolbar">
    <div class="fe-title">
      <strong>{{ C.tab('admin_bizmap') }}</strong> <span class="text-muted">— {{ scope_label }}</span>{{ C.tip("操作:\n箱をつまんで動かす（何もない所をつまむと画面が動く。ホイールで拡大・縮小）\n箱のふちの ● から引っぱると線を引く（相手の箱の上で離す。何もない所で離すと、そこに新しい箱ができる）\n線をクリックして、端の ● をつまむと別の箱につなぎ替える\n箱をダブルクリックで名前を直す。何もない所をダブルクリックで箱を足す\n箱や線をクリックして Delete で消す\n箱をクリックして ⚙ で種類・だれ・媒体・色。線をクリックで方法・引き継ぎ方・向き\nShift を押しながらつまむと、まとめて選ぶ\n作業どうしは仕事の流れ、作業と情報は情報の流れ。情報どうしは結べません") }}
      <span id="fe-status" class="fe-status text-muted"></span>
    </div>
    <div class="fe-buttons">
      <button type="button" class="btn btn-sm btn-success" id="fe-save" title="Ctrl+S">💾 保存</button>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-undo" title="Ctrl+Z" disabled>↩ 元に戻す</button>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-redo" title="Ctrl+Y" disabled>↪ やり直す</button>
      <span class="fe-sep"></span>
      <button type="button" class="btn btn-sm btn-outline-primary" id="fe-add-work" title="作業の箱を足す"><i class="bi bi-plus-square"></i> 作業</button>
      <button type="button" class="btn btn-sm btn-outline-primary" id="fe-add-info" title="情報の箱を足す"><i class="bi bi-file-earmark-plus"></i> 情報</button>
      <button type="button" class="btn btn-sm btn-outline-primary" id="fe-layout">自動レイアウト</button>
      <button type="button" class="btn btn-sm btn-outline-primary" id="fe-fit">全体表示</button>
      <div class="btn-group btn-group-sm" role="group">
        <button type="button" class="btn btn-outline-secondary" id="fe-zoom-out">－</button>
        <button type="button" class="btn btn-outline-secondary" id="fe-zoom-label">100%</button>
        <button type="button" class="btn btn-outline-secondary" id="fe-zoom-in">＋</button>
      </div>
      <span class="fe-sep"></span>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-reload" title="登録された業務を取り込み直します（保存した手修正は残ります）">再生成</button>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-restore" title="削除（非表示）にした自動生成の箱・矢印を戻します">非表示を戻す</button>
      <button type="button" class="btn btn-sm btn-outline-danger" id="fe-reset" title="手修正をすべて捨てて自動生成に戻します">自動生成に戻す</button>
      <button type="button" class="btn btn-sm btn-outline-success" id="fe-writeback" title="手で引いた矢印や直した業務名を、業務データ（前後の業務・情報の受け取り元・利用者・関わる人）に反映します">業務データに反映</button>
      <button type="button" class="btn btn-sm btn-outline-dark" id="fe-max" title="図を画面いっぱいに表示（Esc で戻る）"><i class="bi bi-arrows-fullscreen"></i> 最大表示</button>
      <a class="btn btn-sm btn-outline-dark" href="{{ url_for('bizmap.index', workplace_id=workplace_id) }}">閲覧へ戻る</a>
    </div>
  </div>
  <div class="map-legend fe-kind-legend" id="fe-kind-legend"></div>
  {{ fe_stage() }}
</div>
{% endblock %}
{% block scripts %}
<script type="application/json" id="fe-kinds">{{ kinds_json|safe }}</script>
<script src="https://cdn.jsdelivr.net/npm/dagre@0.8.5/dist/dagre.min.js"></script>
<script src="{{ url_for('static', filename='flowedit.js') }}"></script>
{% endblock %}
''',
    'bizmap/index.html': r'''{% extends "base.html" %}
{% from "flow/_macros.html" import zoom_toolbar, flow_canvas %}
{% block title %}{{ C.tab('bizmap' if public else 'admin_bizmap') }}{% endblock %}
{% macro same_form(action, kind, a='', b='', task_id='', label='', cls='btn-outline-primary') -%}
<form method="post" action="{{ url_for('bizmap.same') }}" class="d-inline">
  <input type="hidden" name="action" value="{{ action }}"><input type="hidden" name="kind" value="{{ kind }}">
  <input type="hidden" name="a" value="{{ a }}"><input type="hidden" name="b" value="{{ b }}"><input type="hidden" name="task_id" value="{{ task_id }}">
  <input type="hidden" name="workplace_id" value="{{ args.get('workplace_id') or '' }}">
  <input type="hidden" name="focus" value="{{ 'same' if focus_label else '' }}">
  <button class="btn btn-sm {{ cls }}">{{ label }}</button>
</form>
{%- endmacro %}
{% block content %}
{% set wp = args.get('workplace_id') or None %}
<h2 class="mb-3">{{ C.tab('bizmap' if public else 'admin_bizmap') }}{% if public %}{{ C.tip("登録された業務から、仕事の流れ（作業 → 作業）と情報の流れ（情報 → 作業 → 情報）を1枚の図にしています。案件が増えるほど製造部の業務全体像が描かれていきます。人の名前は出しません（Gr・役割・役職・部署で表します）。") }}{% if current_user %} <span class="badge text-bg-secondary align-middle">利用者に見える図</span>{% endif %}{% else %}{{ C.tip("登録された業務から、仕事の流れ（作業 → 作業）と情報の流れ（情報 → 作業 → 情報）を1枚の図に自動生成します。案件が増えるほど製造部の業務全体像が描かれていきます。間違いは「この図を編集する」で手で直せ、直した内容は保存され、新しい業務を取り込んで再生成しても残ります。ログインしていない人には、人の名前を除いた同じ図だけが見えます。") }}{% endif %}</h2>

<form method="get" class="card mb-3"><div class="card-body py-2">
  {% if public and current_user %}<input type="hidden" name="public" value="1">{% endif %}
  <div class="row g-2 align-items-end">
    <div class="col-6 col-md-3">
      <label class="form-label small mb-0" for="map-wp">Gr・役割</label>
      <select name="workplace_id" id="map-wp" class="form-select form-select-sm" onchange="this.form.submit()">
        <option value="">製造部全体</option>
        {% for w in workplaces %}<option value="{{ w.id }}" {% if args.get('workplace_id')|string == w.id|string %}selected{% endif %}>{{ w.name }}</option>{% endfor %}
      </select>
    </div>
    {% if flow %}<div class="col-12 col-md-5">
      <label class="form-label small mb-0" for="map-me">自分の業務を確認{{ C.tip("ユーザーIDを入れると、その人が登録した業務の箱が図の中で点滅します。自分の仕事が、全体のどの部分を担っているかを確かめられます。") }}</label>
      <div class="input-group input-group-sm">
        <input type="text" id="map-me" class="form-control" placeholder="ユーザーID" autocomplete="off" aria-describedby="map-me-msg">
        <button type="button" class="btn btn-primary" id="map-me-go">確認</button>
        <button type="button" class="btn btn-outline-secondary d-none" id="map-me-clear">消す</button>
      </div>
      <div class="small mt-1" id="map-me-msg" aria-live="polite"></div>
    </div>{% endif %}
    <div class="col-12 {{ 'col-md-4' if flow else 'col-md-9' }} small text-muted text-end">
      図に載せた業務 {{ task_count }} 件{% if pending_count %}・月次で挙がった未登録の業務 {{ pending_count }} 件{% endif %}
    </div>
  </div>
</div></form>
{% if truncated %}
<div class="alert alert-warning py-2 small">業務が {{ max_tasks }} 件を超えるため、先頭 {{ max_tasks }} 件だけを描いています。Gr・役割で絞り込んでください。</div>
{% endif %}

<div class="bizmap-sections">
  <div>
    <div class="card" id="map-info"><div class="card-body">
      <div class="d-flex justify-content-between align-items-start flex-wrap gap-2">
        <div>
          <h5 class="mb-1">{{ C.tab('bizmap' if public else 'admin_bizmap') }}{{ C.tip("取り出し元の情報 → 業務 → できるもの → 渡す相手の作業。箱は作業（四角・だれつき）と情報（媒体の形とアイコン）の2種類、線は仕事の流れ（濃い太い線）と情報の流れ（青い細い線）の2種類で、名前から推定したつながりはそれぞれ点線です。聞き取りで答えた名前で描き、同じ名前は1つの箱にまとめます。Gr・役割ごとの枠に業務を置き、点線は名前から推定したつながり（ある業務のできるものを別の業務が使っている、前後の業務）です。灰色の点線の箱は、月次アンケートで挙がったものの、まだ流れを登録していない業務です。保留中の業務は点線の枠に「（保留）」、廃止した業務は薄い色に「（廃止済み）」を付けます。" ~ ("\n業務の箱を押すと、画面を移らずに右のサイドバーへ業務の中身を出します。" if flow else "")) }}
            {% if saved_at %}<span class="badge text-bg-warning align-middle" title="編集画面で直した名前・だれ・媒体・色・線・追加・削除を反映しています（配置は編集画面だけで使います）">手修正あり（{{ saved_at }}）</span>{% endif %}
            {% if focus_label %}<span class="badge text-bg-warning align-middle"><i class="bi bi-exclamation-circle-fill"></i> {{ focus_label }}だけ</span>{% endif %}
          </h5>
          <div>{{ legend|safe }}</div>
        </div>
        <div class="d-flex flex-column align-items-end gap-1">
          <div class="d-flex flex-wrap justify-content-end gap-1">
            {% if public %}{% if current_user %}<a class="btn btn-sm btn-outline-secondary" href="{{ url_for('bizmap.index', workplace_id=wp) }}">推進メンバーの図に戻る</a>{% endif %}
            {% else %}
            {% if focus_label %}<a class="btn btn-sm btn-warning" href="{{ url_for('bizmap.index', workplace_id=wp) }}#map-info">全体を表示</a>
            {% elif same %}<a class="btn btn-sm btn-outline-warning" href="{{ url_for('bizmap.index', focus='same', workplace_id=wp) }}#map-info"><i class="bi bi-exclamation-circle-fill same-mark"></i> 同じかもしれない箱の流れだけ</a>{% endif %}
            <a class="btn btn-sm btn-outline-secondary" href="{{ url_for('bizmap.index', public=1, workplace_id=wp) }}" data-tip="ログインしていない人に見える図（人の名前を除いた図）を確かめます。">利用者に見える図</a>
            <a class="btn btn-sm btn-primary" href="{{ url_for('bizmap.edit', kind='info', workplace_id=wp) }}">✎ この図を編集する</a>
            {% endif %}
          </div>
          {% if flow %}
          {{ zoom_toolbar('info') }}
          {% endif %}
        </div>
      </div>
      {% if flow %}
      {{ flow_canvas('info', flow) }}
      {% else %}
      <div class="alert alert-light border mt-3 mb-0">業務が登録されると図が描かれます。</div>
      {% endif %}
    </div></div>

    {% if not public and (same or same_done or ai_enabled) %}
    <div class="card mt-3" id="same"><div class="card-body">
      <div class="d-flex flex-wrap justify-content-between align-items-start gap-2">
        <h5 class="card-title"><i class="bi bi-exclamation-circle-fill same-mark"></i> 同じものかもしれない箱{% if same %} <span class="badge text-bg-warning align-middle">{{ same|length }}</span>{% endif %}{{ C.tip(C.SAME_CARD_TIP if ai_enabled else C.SAME_RULE_TIP) }}</h5>
        {% if ai_enabled %}<form method="post" action="{{ url_for('bizmap.same_ai') }}" class="d-inline">
          <input type="hidden" name="workplace_id" value="{{ args.get('workplace_id') or '' }}">
          <input type="hidden" name="focus" value="{{ 'same' if focus_label else '' }}">
          <button class="btn btn-sm btn-outline-primary"{% if same_ai_at %} data-tip="前回: {{ same_ai_at }}"{% endif %}>AIで見直す</button>
        </form>{% endif %}
      </div>
      {% if same %}
      <div class="table-responsive"><table class="table table-sm align-middle mb-0">
        <tbody>
        {% for c in same %}
        <tr>
          <td class="small text-nowrap text-muted">{% if c.ai %}<span class="badge badge-flag me-1">AI</span>{% endif %}{{ {'info': '情報', 'pending': '業務（月次）', 'link': '前後の業務', 'task': '業務'}[c.kind] }}{% if c.kind == 'link' %}{{ C.tip("「" ~ c.owner ~ "」の" ~ ('前' if c.field == 'prev_task' else '後') ~ "の業務に書かれた名前と、登録済みの業務です。まとめると、仕事の流れの線でつながります。") }}{% elif c.kind == 'pending' %}{{ C.tip("月次アンケートで挙がった名前と、登録済みの業務です。まとめると、未登録の業務の箱は出なくなります。") }}{% elif c.kind == 'task' %}{{ C.tip("別々に登録された業務です。同じ業務なら、どちらかの登録を案件詳細で取り消してください。") }}{% endif %}</td>
          <td>「{{ c.a }}」<span class="text-muted">と</span>「{{ c.b }}」{% if c.ai %}{{ C.tip("AI の判断（確からしさ：" ~ c.ai.confidence ~ "）\n" ~ c.ai.reason) }}{% endif %}</td>
          <td class="text-end text-nowrap">
            <a class="btn btn-sm btn-outline-secondary" href="{{ url_for('bizmap.index', focus='same', pair=c.key, workplace_id=wp) }}#map-info">図で見る</a>
            {% if c.kind == 'info' %}{{ same_form('merge', 'info', c.a, c.b, label='「' ~ (c.a|truncate(14, True, '…', 0)) ~ '」にまとめる') }} {{ same_form('merge', 'info', c.b, c.a, label='「' ~ (c.b|truncate(14, True, '…', 0)) ~ '」にまとめる') }}
            {% elif c.kind in ('pending', 'link') %}{{ same_form('merge', 'task', c.a, c.b, c.task_id, label='同じ業務としてまとめる') }}
            {% else %}{% for tid in c.task_ids %}<a class="btn btn-sm btn-link" href="{{ url_for('cases.detail', task_id=tid) }}">案件{{ loop.index }}を開く</a>{% endfor %}{% endif %}
            {{ same_form('distinct', c.kind, c.a, c.b, label='別のもの', cls='btn-outline-secondary') }}
          </td>
        </tr>
        {% endfor %}
        </tbody></table></div>
      {% endif %}
      {% if same_done %}
      <details class="mt-2 small"><summary>まとめたもの（{{ same_done|length }}）</summary>
        <ul class="list-unstyled mb-0 mt-1">{% for r in same_done %}<li class="mb-1">「{{ r.alias }}」→「{{ r.canon }}」 {{ same_form('undo', r.kind, r.alias, label='戻す', cls='btn-link p-0 align-baseline') }}</li>{% endfor %}</ul>
      </details>
      {% endif %}
      {% if not same and not same_done %}<div class="text-muted small">いまはありません</div>{% endif %}
    </div></div>
    {% endif %}

    {% if not public %}
    <div class="row g-3 mt-1">
      <div class="col-lg-7">
        <div class="card h-100"><div class="card-body">
          <h5 class="card-title">システム・情報源と業務のつながり{{ C.tip("同じシステムやファイルを何件の業務が読んでいるか。件数と時間が多いところほど、そこを起点にした自動化の効果が大きくなります。") }}</h5>
          <div class="table-responsive">
          <table class="table table-sm mb-0">
            <thead><tr><th>システム・情報源</th><th class="text-end">業務</th><th class="text-end">月間</th><th>業務名</th></tr></thead>
            <tbody>
            {% for r in source_rows %}
            <tr>
              <td class="text-nowrap">{{ C.kind_icon_html(r.name, r.hint)|safe }}{% if r.cls == 'system' %}<span class="legend-chip lg-system">{{ r.name }}</span>{% else %}{{ r.name }}{% endif %}</td>
              <td class="text-end">{{ r.tasks|length }}</td>
              <td class="text-end">{{ r.minutes|hours }} h</td>
              <td class="small">{% for t in r.tasks %}<a href="{{ url_for('cases.detail', task_id=t.id) }}">{{ t.name }}</a>{% if not loop.last %}、{% endif %}{% endfor %}</td>
            </tr>
            {% else %}
            <tr><td colspan="4" class="text-muted">データなし</td></tr>
            {% endfor %}
            </tbody>
          </table>
          </div>
        </div></div>
      </div>
      <div class="col-lg-5">
        <div class="card h-100"><div class="card-body">
          <h5 class="card-title">Gr・役割・部署の間の受け渡し{{ C.tip("誰から受け取り、誰に渡しているか。「情報」は情報の受け取り元とアウトプットの利用者から、「関与」は関わる人・部署から数えています。業務マップと同じ決まりで、受け取り元は1つずつに分け、役職はGr・役割名つきにし、「他部署」だけの相手は目的の文の部署名にします。") }}</h5>
          <div class="table-responsive">
          <table class="table table-sm mb-0">
            <thead><tr><th>から</th><th>へ</th><th class="text-end">情報</th><th class="text-end">関与</th></tr></thead>
            <tbody>
            {% for r in handoff_rows %}
            <tr><td>{{ r.src }}</td><td>{{ r.dst }}</td><td class="text-end">{{ r.info or '' }}</td><td class="text-end">{{ r.involve or '' }}</td></tr>
            {% else %}
            <tr><td colspan="4" class="text-muted">データなし</td></tr>
            {% endfor %}
            </tbody>
          </table>
          </div>
        </div></div>
      </div>
    </div>
    {% endif %}
  </div>

  {% if not public %}
  <div id="tab-dup" class="mt-4">
    <h2 class="section-title"><span>重複・つながり{{ C.tip("同じアウトプット・重複入力・前後の業務") }}</span></h2>
    <div class="row g-3 mb-3">
      <div class="col-lg-6">
        <div class="card h-100"><div class="card-body">
          <h5 class="card-title">同じアウトプットを複数人が作成（統合候補） <span class="badge text-bg-light border align-middle">全体</span></h5>
          {% if dup_outputs %}
          <table class="table table-sm mb-0">
            <thead><tr><th>アウトプット</th><th>業務（回答者）</th><th class="text-end">月間</th></tr></thead>
            <tbody>
            {% for g in dup_outputs %}
            <tr>
              <td>{{ g.output }}</td>
              <td class="small">{% for t in g.tasks %}<a href="{{ url_for('cases.detail', task_id=t.id) }}">{{ t.name }}</a>（{{ t.respondent.name if t.respondent else '' }}）{% if not loop.last %}<br>{% endif %}{% endfor %}</td>
              <td class="text-end">{{ g.minutes|hours }} h</td>
            </tr>
            {% endfor %}
            </tbody>
          </table>
          {% else %}
          <p class="text-muted small mb-0">同じアウトプットの重複は見つかっていません。</p>
          {% endif %}
        </div></div>
      </div>
      <div class="col-lg-6">
        <div class="card h-100"><div class="card-body">
          <h5 class="card-title">「同じ情報を何度も入力する」業務（入力元別） <span class="badge text-bg-light border align-middle">全体</span></h5>
          {% if dup_inputs %}
          <table class="table table-sm mb-0">
            <thead><tr><th>入力元</th><th>業務</th></tr></thead>
            <tbody>
            {% for src, tasks in dup_inputs %}
            <tr>
              <td>{{ src }}<div class="small text-muted">{{ tasks|length }} 件</div></td>
              <td class="small">{% for t in tasks %}<a href="{{ url_for('cases.detail', task_id=t.id) }}">{{ t.name }}</a>{% if not loop.last %}<br>{% endif %}{% endfor %}</td>
            </tr>
            {% endfor %}
            </tbody>
          </table>
          {% else %}
          <p class="text-muted small mb-0">重複入力の指摘はありません。</p>
          {% endif %}
        </div></div>
      </div>
    </div>
    <div class="row g-3">
      <div class="col-12">
        <div class="card h-100"><div class="card-body">
          <h5 class="card-title">業務のつながり（前の業務 → 業務 → 後の業務） <span class="badge text-bg-light border align-middle">全体</span></h5>
          {% if flow_rows %}
          <div class="table-responsive">
          <table class="table table-sm mb-0">
            <thead><tr><th>前の業務</th><th>業務</th><th>後の業務</th></tr></thead>
            <tbody>
            {% for t in flow_rows %}
            <tr>
              <td class="small text-muted">{{ t.prev_task or '－' }}</td>
              <td><a href="{{ url_for('cases.detail', task_id=t.id) }}">{{ t.name }}</a></td>
              <td class="small text-muted">{{ t.next_task or '－' }}</td>
            </tr>
            {% endfor %}
            </tbody>
          </table>
          </div>
          {% else %}
          <p class="text-muted small mb-0">前後の業務が登録されるとここに表示されます。</p>
          {% endif %}
        </div></div>
      </div>
    </div>
  </div>
  {% endif %}
</div>
<script type="application/json" id="bm-flows">{{ task_flows|tojson }}</script>
<aside class="offcanvas offcanvas-end bm-panel" tabindex="-1" id="bm-panel" data-bs-backdrop="false" data-bs-scroll="true" aria-labelledby="bm-panel-title"
  data-url="{{ url_for('bizmap.task_panel', task_id=0) }}" data-mine-url="{{ url_for('bizmap.mine') }}" data-public="{{ '1' if public else '0' }}">
  <div class="offcanvas-header">
    <h2 class="offcanvas-title bm-panel-title" id="bm-panel-title">業務の中身</h2>
    <button type="button" class="btn-close" data-bs-dismiss="offcanvas" aria-label="閉じる"></button>
  </div>
  <div class="offcanvas-body" id="bm-panel-body"></div>
</aside>
{% endblock %}
{% block scripts %}
<script src="{{ C.MERMAID_JS }}"></script>
<script src="{{ url_for('static', filename='flows.js') }}"></script>
<script src="{{ url_for('static', filename='bizmap.js') }}"></script>
{% endblock %}
''',
    'board/_macros.html': r'''
{% macro stepper(t, small=False) %}
{% set dates = t.stage_dates %}
<ol class="pb-steps{% if small %} pb-steps-sm{% endif %}{% if t.is_on_hold %} pb-hold{% endif %}{% if t.stage_key == 'done' %} pb-complete{% endif %}" aria-label="進捗 {{ t.stage_name }}">
  {% for key, name, desc, steps in C.STAGES %}
  {% set i = loop.index0 %}
  {% if t.stage_key == 'done' %}{% set cls = 'is-done is-current' if loop.last else 'is-done' %}
  {% elif i < t.stage_index %}{% set cls = 'is-done' %}
  {% elif i == t.stage_index %}{% set cls = 'is-current' %}
  {% else %}{% set cls = '' %}{% endif %}
  <li class="pb-step {{ cls }}" title="{{ t.stage_label(key) }}：{{ desc }}">
    <span class="pb-track"></span>
    <span class="pb-label">{{ t.stage_label(key) }}</span>
    <span class="pb-date">{% if cls and dates.get(key) %}{{ dates.get(key)|jpdate('%m/%d') }}{% endif %}</span>
  </li>
  {% endfor %}
</ol>
{% endmacro %}

{% macro row(t, show_names=True) %}
<div class="pb-row">
  <div class="pb-from">
    <div class="pb-wp">{{ t.workplace.name if t.workplace else 'Gr・役割未設定' }}</div>
    {% if show_names and t.respondent %}<div class="pb-name">{{ t.respondent.name }}</div>{% endif %}
  </div>
  <div class="pb-what">
    <div class="pb-title"><a href="{{ url_for('cases.detail' if current_user else 'board.task_detail', task_id=t.id) }}">{{ t.name }}</a>{% if t.is_on_hold %}<span class="pb-pill">保留</span>{% endif %}</div>
    {% set note = t.board_note %}
    {% if note %}<div class="pb-note">{{ note }}</div>{% endif %}
  </div>
  <div class="pb-progress">{{ stepper(t) }}</div>
</div>
{% endmacro %}
''',
    'board/detail.html': r'''{% extends "base.html" %}
{% from "flow/_macros.html" import zoom_toolbar, flow_canvas %}
{% from "board/_macros.html" import stepper with context %}
{% block title %}{{ task.name }}{% endblock %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('board.index') }}">{{ C.tab('board') }}</a></li>
  <li class="breadcrumb-item active">{{ task.name }}</li>
</ol></nav>

<div class="d-flex flex-wrap justify-content-between align-items-start gap-2 mb-3">
  <div>
    <h2 class="mb-1">{{ task.name }}</h2>
    <div class="text-muted">
      {{ task.workplace.name if task.workplace else 'Gr・役割未設定' }}{% if show_names and task.respondent and task.respondent.name %}／{{ task.respondent.name }}{% endif %}
      ・ 登録 {{ task.created_at|jpdate }}
      ・ 月間 <strong>{{ task.monthly_minutes|hours }} 時間</strong>（{{ C.FREQUENCY_HINTS.get(task.frequency, task.frequency) if task.frequency == '不定期' else task.frequency }}／{{ task.duration }}／{{ task.headcount or 1 }}人{% if task.shift %}／{{ task.shift }}{% endif %}）
    </div>
  </div>
  <div>
    <span class="badge fs-6 text-bg-{{ C.STATUS_BADGE.get(task.status, 'secondary') }}">{{ '順番待ち' if task.status == '受付' else task.status }}</span>
    {% if task.decision and task.decision != '未定' %}<span class="badge fs-6 text-bg-dark">{{ task.decision }}</span>{% endif %}
  </div>
</div>

<div class="card mb-3"><div class="card-body">
  <h5 class="card-title">進み具合</h5>
  {{ stepper(task) }}
  {% if plan %}<p class="mb-0 mt-2">着手順番 <b>{{ plan.rank }} 番目</b>（順番待ち {{ plan.total }} 件中）・着手の予定時期 <b>{{ plan.month }}</b>{{ C.tip(C.start_plan_tip()) }}</p>{% endif %}
  {% set note = task.board_note %}
  {% if note %}<p class="mb-0 mt-2">{{ note }}</p>{% endif %}
</div></div>

{% if task.status == '完了' %}
<div class="card mb-3"><div class="card-body">
  <h5 class="card-title">改善の結果</h5>
  <p class="mb-1">月 {{ C.fmt_num(task.monthly_minutes or 0) }} 分 → {% if task.after_minutes is not none %}{{ C.fmt_num(task.after_minutes) }} 分{% else %}－{% endif %}{% if task.saved_minutes %}<b class="ms-2 text-success">−{{ C.fmt_num(task.saved_minutes) }} 分／月</b>{% endif %}</p>
  {% if task.result_note %}<p class="mb-0">{{ task.result_note }}</p>{% endif %}
</div></div>
{% endif %}

<div class="row g-3">
  <div class="col-lg-6">
    <div class="card h-100"><div class="card-body">
      <h5 class="card-title">業務の内容</h5>
      <table class="table table-sm mb-0">
        {% if task.steps %}<tr><th class="w-25">手順</th><td><ol class="mb-0 ps-3">{% for x in task.steps %}<li>{{ x.action }}</li>{% endfor %}</ol></td></tr>{% endif %}
        <tr><th class="w-25">目的</th><td>{{ task.purpose or '－' }}</td></tr>
        <tr><th>できるもの</th><td>{{ task.output or '－' }}</td></tr>
        <tr><th>使う人</th><td>{{ task.output_users_list|join('・') or '－' }}</td></tr>
        <tr><th>困りごと</th><td>{{ task.pains_list|join('・') or '－' }}</td></tr>
        <tr><th>改善の希望</th><td>{{ task.wish or '－' }}</td></tr>
      </table>
    </div></div>
  </div>
  <div class="col-lg-6">
    <div class="card h-100"><div class="card-body">
      <div class="d-flex justify-content-between align-items-start flex-wrap gap-2">
        <div>
          <h5 class="mb-1">この業務の流れ</h5>
          {{ task_legend|safe }}
        </div>
        {{ zoom_toolbar('task') }}
      </div>
      {{ flow_canvas('task', task_flow) }}
    </div></div>
  </div>
</div>
{% endblock %}
{% block scripts %}
<script src="{{ C.MERMAID_JS }}"></script>
<script src="{{ url_for('static', filename='flows.js') }}"></script>
{% endblock %}
''',
    'board/index.html': r'''{% extends "base.html" %}
{% from "board/_macros.html" import row with context %}
{% block title %}{{ C.tab('board') }}{% endblock %}
{% block content %}
{% set n_done, n_active, n_hold, n_wait = b.done|length, b.active|length, b.hold|length, b.waiting|length %}
<header class="pb-head">
  <div class="pb-head-main">
  <form method="get" class="pb-scope-form">
    <h1 class="pb-h1">
      <select name="workplace_id" class="pb-scope-select" aria-label="Gr・役割で絞り込む" onchange="this.form.submit()">
        <option value="">全体</option>
        {% for w in workplaces %}<option value="{{ w.id }}" {% if selected_wp and selected_wp.id == w.id %}selected{% endif %}>{{ w.name }}</option>{% endfor %}
      </select>{{ C.tab('board') }}
    </h1>
  </form>
  <div class="pb-summary">
    <div class="pb-bar" role="img" aria-label="完了 {{ n_done }}、進行中 {{ n_active }}、保留 {{ n_hold }}、順番待ち {{ n_wait }}">
      {% if n_done %}<span class="pb-seg seg-done" style="flex-grow: {{ n_done }}"></span>{% endif %}
      {% if n_active %}<span class="pb-seg seg-active" style="flex-grow: {{ n_active }}"></span>{% endif %}
      {% if n_hold %}<span class="pb-seg seg-hold" style="flex-grow: {{ n_hold }}"></span>{% endif %}
      {% if n_wait %}<span class="pb-seg seg-wait" style="flex-grow: {{ n_wait }}"></span>{% endif %}
    </div>
    <ul class="pb-legend">
      <li><i class="pb-dotc seg-done"></i>完了<b>{{ n_done }}</b></li>
      <li><i class="pb-dotc seg-active"></i>進行中<b>{{ n_active }}</b></li>
      {% if n_hold %}<li><i class="pb-dotc seg-hold"></i>保留<b>{{ n_hold }}</b></li>{% endif %}
      <li><i class="pb-dotc seg-wait"></i>順番待ち<b>{{ n_wait }}</b></li>
      <li class="pb-total">全<b>{{ n_done + n_active + n_hold + n_wait }}</b>件</li>
    </ul>
  </div>
  </div>
  <div class="pb-cta">
    <div class="pb-cta-text">あなたのPCの定型・定期業務も、自動化したい業務として登録してみませんか</div>
    <div class="pb-cta-actions">
      <a class="pb-cta-btn" href="{{ url_for('survey.index') }}">自動化したい業務を登録する</a>
      <a class="pb-cta-link" href="{{ url_for('monthly.form') }}">月次アンケートに答える</a>
    </div>
  </div>
</header>

<section>
  <h2 class="pb-section">進行中 <span class="pb-n">{{ n_active }}</span></h2>
  {% for t in b.active %}{{ row(t, show_names) }}{% else %}<div class="pb-empty">進行中の案件はありません</div>{% endfor %}
</section>

{% if b.hold %}
<section>
  <h2 class="pb-section">保留中 <span class="pb-n">{{ n_hold }}</span></h2>
  {% for t in b.hold %}{{ row(t, show_names) }}{% endfor %}
</section>
{% endif %}

<section>
  <h2 class="pb-section">完了 <span class="pb-n">{{ n_done }}</span>{% if n_done > b.done_shown|length %}<span class="pb-more">新しい {{ b.done_shown|length }} 件を表示</span>{% endif %}{% if n_done and current_user %}<a class="pb-link" href="{{ url_for('cases.index', stage='done') }}">完了した案件を見る</a>{% endif %}</h2>
  {% for t in b.done_shown %}{{ row(t, show_names) }}{% else %}<div class="pb-empty">完了した案件はまだありません</div>{% endfor %}
</section>

<section>
  <h2 class="pb-section">順番待ち <span class="pb-n">{{ n_wait }}</span>{% if n_wait and current_user %}<a class="pb-link" href="{{ url_for('cases.index', status='受付') }}">一覧で見る</a>{% endif %}</h2>
  {% if b.waiting %}
  <ul class="pb-waiting">
    {% for t in b.waiting %}
    {% set p = plan.get(t.id) %}
    <li>
      <span class="text-truncate">{% if p %}<span class="pb-rank" title="着手順番">{{ p.rank }}</span>{% endif %}<a href="{{ url_for('cases.detail' if current_user else 'board.task_detail', task_id=t.id) }}">{{ t.name }}</a></span>
      <span class="pb-dim">{{ t.workplace.name if t.workplace else '' }}{% if show_names and t.respondent %} {{ t.respondent.name }}{% endif %}{% if p %}<span class="pb-when">着手予定 {{ p.month }}</span>{% endif %}</span>
    </li>
    {% endfor %}
  </ul>
  {% else %}<div class="pb-empty">順番待ちの案件はありません</div>{% endif %}
</section>
{% endblock %}
''',
    'cases/detail.html': r'''{% extends "base.html" %}
{% from "flow/_macros.html" import zoom_toolbar, flow_canvas %}
{% from "board/_macros.html" import stepper with context %}
{% block title %}{{ task.name }}{% endblock %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('cases.index') }}">{{ C.tab('cases') }}</a></li>
  <li class="breadcrumb-item active">{{ task.name }}</li>
</ol></nav>

<div class="d-flex flex-wrap justify-content-between align-items-start gap-2 mb-3">
  <div>
    <h2 class="mb-1">{{ task.name }}</h2>
    <div class="text-muted">
      {{ task.workplace.name if task.workplace else '' }}／{{ task.respondent.name if task.respondent else '' }}
      ・ 登録 {{ task.created_at|jpdate }}
      ・ 月間 <strong>{{ task.monthly_minutes|hours }} 時間</strong>（{{ C.FREQUENCY_HINTS.get(task.frequency, task.frequency) if task.frequency == '不定期' else task.frequency }}／{{ task.duration }}／{{ task.headcount or 1 }}人{% if task.shift %}／{{ task.shift }}{% endif %}）
    </div>
  </div>
  <div>
    <span class="badge fs-6 text-bg-{{ C.STATUS_BADGE.get(task.status, 'secondary') }}">{{ task.status }}</span>
    {% if task.decision and task.decision != '未定' %}<span class="badge fs-6 text-bg-dark">{{ task.decision }}</span>{% endif %}
    {% if task.verified %}<span class="badge fs-6 text-bg-success">担当者確認済み</span>{% else %}<span class="badge fs-6 text-bg-light text-muted">未確認</span>{% endif %}
  </div>
</div>

<div class="row g-3">
  <div class="col-lg-7">
    <div class="card mb-3"><div class="card-body">
      <h5 class="card-title">検討内容（登録された業務情報）</h5>
      <table class="table table-sm mb-0">
        {% set extra = task.ai_extra_dict %}
        {% set aif = [] if task.verified else task.ai_fields_list %}
        {% set rulef = extra.get('rule_fields') or [] %}
        {% set fixat = {'output_users_note': 'output_users', 'inputs_note': 'inputs'} %}
        {% macro mark(key) %}{% if key in aif %}<a href="#f-{{ fixat.get(key, key) }}" class="badge badge-flag me-1 text-decoration-none" title="案件管理の「業務情報」で直せます（直すと印が外れます）">{{ '推定' if key in rulef else 'AI推定' }}</a>{% endif %}{% endmacro %}
        {% if task.steps %}<tr><th class="w-25">手順（聞き取り）</th><td><ol class="mb-0 ps-3 rq-steps-table">{% for x in task.steps %}<li>{{ x.action }}{% set rec = x.receive or [] %}{% if rec %} <span class="text-muted small">［{% for r in rec %}{{ r['from'] }}{% if r['from'] and r.what %}：{% endif %}{{ r.what }}{% if not loop.last %}、{% endif %}{% endfor %}］</span>{% endif %}{% set rest = (x.system or '').split('、')|reject('in', rec|map(attribute='from')|list)|select|join('、') %}{% if rest %} <span class="text-muted small">［{{ rest }}］</span>{% endif %}{% if x.output %} <span class="small">→ {{ x.output }}</span>{% endif %}{% if x.to %} <span class="small text-muted">（{{ x.to }} へ{% if x.how %}・{{ x.how }}{% endif %}）</span>{% endif %}</li>{% endfor %}</ol></td></tr>{% endif %}
        <tr><th class="w-25">目的</th><td>{{ mark('purpose') }}{{ task.purpose }}{% if task.purpose_unknown %} <span class="badge text-bg-danger">目的不明</span>{% endif %}</td></tr>
        <tr><th>アウトプット</th><td>{{ mark('output') }}{{ task.output }}</td></tr>
        <tr><th>利用者</th><td>{{ mark('output_users') or mark('output_users_note') }}{{ task.output_users_list|join('・') }}{% if task.output_users_note %}<div class="small text-muted">{{ task.output_users_note }}</div>{% endif %}</td></tr>
        <tr><th>入力情報</th><td>{{ mark('inputs') or mark('inputs_note') }}{{ task.inputs_list|join('・') }}{% if task.inputs_note %}<div class="small text-muted">{{ task.inputs_note }}</div>{% endif %}</td></tr>
        <tr><th>前後の業務</th><td>{{ mark('prev_task') or mark('next_task') }}{{ task.prev_task or '－' }} → <strong>{{ task.name }}</strong> → {{ task.next_task or '－' }}</td></tr>
        <tr><th>関わる人・部署</th><td>{{ mark('actors') }}{{ task.actors_list|join('・') or '－' }}</td></tr>
        <tr><th>情報の受け取り元</th><td>{{ mark('info_from') }}{{ task.info_from or '－' }}</td></tr>
        <tr><th>担当人数</th><td>{{ task.headcount or 1 }}人{% if extra.get('headcount_guess') %} <span class="small text-muted">（参考: AI の推定では {{ extra.headcount_guess }}人）</span>{{ C.tip("月間時間には入れていません。") }}{% endif %}</td></tr>
        <tr><th>使用ツール</th><td>{{ mark('tools') }}{{ task.tools_list|join('・') }}</td></tr>
        <tr><th>作業の性質</th><td>{{ mark('nature') }}{{ task.nature_list|join('・') }}</td></tr>
        <tr><th>困りごと</th><td>{{ mark('pains') }}{{ task.pains_list|join('・') }}{% if task.pains_note %}<div class="small text-muted">{{ task.pains_note }}</div>{% endif %}</td></tr>
        <tr><th>改善の希望</th><td>{{ task.wish or '' }}</td></tr>
        <tr><th>自分で改善</th><td>{{ task.self_improve or C.SELF_IMPROVE_UNCHECKED }}</td></tr>
      </table>
      {% if task.intake %}
      <details class="small mt-2"><summary class="text-muted">聞き取りの記録（{{ task.intake|length }} 件）</summary>
        <div class="rq-log mt-1">{% for m in task.intake %}<div class="{{ 'rq-log-ai' if m.role == 'ai' else 'rq-log-user' }}"><span class="text-muted">{{ 'AI' if m.role == 'ai' else '本人' }}:</span> {{ m.text }}</div>{% endfor %}</div>
      </details>
      {% endif %}
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <div class="d-flex justify-content-between align-items-start flex-wrap gap-2">
        <div>
          <h5 class="mb-1">この業務の流れ{{ C.tip("取り出し元の情報 → 手順 → できるもの → 渡す相手の作業、前後の業務。") }}</h5>
          <p class="small text-muted mb-0"><a href="{{ url_for('bizmap.index', workplace_id=task.workplace_id) }}">Gr・役割全体の流れ図</a></p>
          {{ task_legend|safe }}
        </div>
        {{ zoom_toolbar('task') }}
      </div>
      {{ flow_canvas('task', task_flow) }}
    </div></div>

    <div class="card mb-3"><div class="card-body">
      <div class="d-flex justify-content-between align-items-center">
        <h5 class="card-title mb-0">AI分析{{ C.tip("AIの推定は参考情報です。担当者確認（右側）を経て正式な情報になります。") }}
          {% if task.ai_source == 'openai' %}<span class="badge text-bg-primary">ChatGPT API</span>{% elif task.ai_source %}<span class="badge text-bg-secondary">ルールベース</span>{% endif %}
          {% if task.ai_priority %}<span class="badge text-bg-{{ C.PRIORITY_BADGE.get(task.ai_priority, 'light') }}">優先度 {{ task.ai_priority }}</span>{% endif %}
        </h5>
        <form method="post" action="{{ url_for('cases.reanalyze', task_id=task.id) }}">
          <button class="btn btn-sm btn-outline-primary">{% if ai_enabled %}AIで再分析{% else %}再分析（ルール）{% endif %}</button>
        </form>
      </div>
      {% if task.ai_stale_note %}
      <div class="small text-muted mt-2"><span class="badge text-bg-light border">{{ task.ai_stale_note }}</span>{{ C.tip("業務情報を直したあとは分析していません。新しくするには「" ~ ("AIで再分析" if ai_enabled else "再分析（ルール）") ~ "」を押してください。") }}</div>
      {% endif %}
      {% if task.ai_summary %}
      <p class="mt-2 mb-2">{{ task.ai_summary }}</p>
      {% endif %}
      {% if task.ai_flags_list %}
      <div class="mb-2">{% for f in task.ai_flags_list %}<span class="badge badge-flag me-1">{{ f }}</span>{% endfor %}</div>
      {% endif %}
      {% set ecrs = task.ai_ecrs_dict %}
      {% if ecrs %}
      <table class="table table-sm mb-2">
        <tbody>
          {% for key, label, question in C.ECRS %}
          {% if ecrs.get(key) %}<tr><th class="w-25">{{ label }}</th><td>{{ ecrs.get(key) }}</td></tr>{% endif %}
          {% endfor %}
          {% if ecrs.get('automation') %}<tr><th>自動化（最適化後）</th><td>{{ ecrs.get('automation') }}</td></tr>{% endif %}
        </tbody>
      </table>
      {% if ecrs.get('questions') %}
      <div class="small"><strong>担当者に確認すること</strong>
        <ul class="mb-0">{% for q in ecrs.get('questions') %}<li>{{ q }}</li>{% endfor %}</ul>
      </div>
      {% endif %}
      {% endif %}
      {% if extra.get('unknowns') %}
      <div class="small mt-2"><strong>聞き取りで分からなかったこと（担当者に確認）</strong>
        <ul class="mb-0">{% for q in extra.unknowns %}<li>{{ q }}</li>{% endfor %}</ul>
      </div>
      {% endif %}
      {% set plan_note = task.ai_plan_note %}
      {% if extra.get('tobe_steps') or extra.get('saving_minutes_per_month') or extra.get('hearing_questions') %}
      <div class="small mt-2{% if plan_note %} pt-2 border-top{% endif %}">
        {% if plan_note == 'デモ' %}<div class="text-muted mb-1"><span class="badge bg-warning-subtle text-warning-emphasis">デモ</span>{{ C.tip("デモ用の見本の案です（AI で分析したものではありません）。") }}</div>
        {% elif plan_note %}<div class="text-muted mb-1"><span class="badge text-bg-light border">{{ plan_note }}</span>{{ C.tip("前回の AI 分析で出た案です。いまの分析（ルールベース）とは別で、再分析では更新していません。") }}</div>{% endif %}
        {% if extra.get('tobe_steps') %}
        <strong>改善後の流れ（AI案）</strong>
        <ol class="mb-1 ps-3">{% for x in extra.tobe_steps %}<li>{{ x }}</li>{% endfor %}</ol>
        {% endif %}
        {% if extra.get('saving_minutes_per_month') %}<div class="text-success">削減の見込み 約 {{ extra.saving_minutes_per_month }} 分/月</div>{% endif %}
        {% if extra.get('hearing_questions') %}
        <div class="mt-2"><strong>ヒアリングで聞くこと（まずは相談したい）</strong>
          <ul class="mb-0">{% for q in extra.hearing_questions %}<li>{{ q }}</li>{% endfor %}</ul>
        </div>
        {% endif %}
      </div>
      {% endif %}
      {% if not task.ai_source %}
      <p class="text-muted small mb-0">まだ分析されていません。「再分析」を押してください。</p>
      {% endif %}
    </div></div>

    <div class="card"><div class="card-body">
      <h5 class="card-title">関連しそうな業務</h5>
      {% set shown = [] %}
      <ul class="mb-0">
        {% for r in related_by_ai %}{% if r.id not in shown %}{% set _ = shown.append(r.id) %}
        <li><a href="{{ url_for('cases.detail', task_id=r.id) }}">{{ r.name }}</a> <span class="badge badge-flag">{{ 'AI' if task.ai_source == 'openai' else '推定' }}</span> <span class="small text-muted">{{ r.workplace.name if r.workplace else '' }}／{{ r.monthly_minutes|hours }} h</span></li>
        {% endif %}{% endfor %}
        {% for r in related %}{% if r.id not in shown %}{% set _ = shown.append(r.id) %}
        <li><a href="{{ url_for('cases.detail', task_id=r.id) }}">{{ r.name }}</a> <span class="small text-muted">{{ r.workplace.name if r.workplace else '' }}／{{ r.monthly_minutes|hours }} h</span></li>
        {% endif %}{% endfor %}
        {% if not shown %}<li class="text-muted">関連業務は見つかっていません</li>{% endif %}
      </ul>
    </div></div>
  </div>

  <div class="col-lg-5">
    <div class="card mb-3"><div class="card-body">
      <div class="d-flex justify-content-between align-items-center flex-wrap gap-2 mb-2">
        <h5 class="card-title mb-0">進捗（製造部全体に公開）</h5>
        <a class="small" href="{{ url_for('board.index') }}">{{ C.tab('board') }}を見る</a>
      </div>
      {{ stepper(task) }}
      <div class="d-flex justify-content-between align-items-center mt-2 gap-2 flex-wrap">
        <div class="small text-muted">いま <strong class="text-dark">{{ task.stage_name }}</strong>（{{ task.stage_since|jpdate }}〜）{% for key, name, desc, steps in C.STAGES if key == task.stage_key %}{{ C.tip(task.stage_label(key) ~ "：" ~ desc ~ ("（" ~ steps ~ "）" if steps else "") ~ "\nステータス（受付・対応中・完了）は段階から自動で決まります。") }}{% endfor %}{% if task.is_on_hold %} <span class="badge text-bg-warning">保留</span>{% endif %}</div>
        <div class="d-flex gap-1">
          <form method="post" action="{{ url_for('cases.toggle_hold', task_id=task.id) }}"><button class="btn btn-sm btn-outline-warning" {% if task.stage_key == 'done' %}disabled{% endif %}>{% if task.is_on_hold %}保留を解除{% else %}保留にする{% endif %}</button></form>
          <form method="post" action="{{ url_for('cases.set_stage', task_id=task.id) }}"><input type="hidden" name="direction" value="prev"><button class="btn btn-sm btn-outline-secondary" {% if task.stage_index == 0 %}disabled{% endif %}>◀ 戻す</button></form>
          <form method="post" action="{{ url_for('cases.set_stage', task_id=task.id) }}"><input type="hidden" name="direction" value="next"><button class="btn btn-sm btn-success" {% if task.stage_key == 'done' %}disabled{% endif %}>次の段階へ ▶</button></form>
        </div>
      </div>
      {% if task.progress_note %}<div class="pb-note mt-1">{{ task.progress_note }}</div>{% endif %}
    </div></div>

    <form method="post" action="{{ url_for('cases.update', task_id=task.id) }}" class="card mb-3"><div class="card-body">
      <h5 class="card-title">案件管理</h5>
      <div class="row g-2 mb-2">
        <div class="col-6">
          <label class="form-label small mb-0">改善方針</label>
          <select name="decision" class="form-select form-select-sm">
            {% for d in C.DECISIONS %}<option value="{{ d }}" {% if task.decision == d %}selected{% endif %}>{{ d }}</option>{% endfor %}
          </select>
        </div>
        <div class="col-6">
          <label class="form-label small mb-0">担当区分</label>
          <select name="assignment" class="form-select form-select-sm">
            {% for a in C.ASSIGNMENTS %}<option value="{{ a }}" {% if task.assignment == a %}selected{% endif %}>{{ a }}</option>{% endfor %}
          </select>
        </div>
        <div class="col-6">
          <label class="form-label small mb-0">担当者</label>
          <input type="text" name="assignee" class="form-control form-control-sm" value="{{ task.assignee or '' }}">
        </div>
        <div class="col-12">
          <label class="form-label small mb-0">案件進捗のひとこと（今の状況・次の予定）</label>
          <input type="text" name="progress_note" class="form-control form-control-sm" value="{{ task.progress_note or '' }}" placeholder="例：11月中旬にテスト予定" maxlength="120">
        </div>
      </div>

      {% set missing = task.missing_required %}
      {% macro checks(name, pre, options, selected) %}<input type="hidden" name="{{ name }}" value="">
          {% for v in options %}<div class="form-check form-check-inline small mb-0"><input class="form-check-input" type="checkbox" name="{{ name }}" value="{{ v }}" id="f-{{ pre }}-{{ loop.index }}" {% if v in selected %}checked{% endif %}><label class="form-check-label" for="f-{{ pre }}-{{ loop.index }}">{{ v }}</label></div>{% endfor %}{% endmacro %}
      {% macro need(label) %}{% if label in task.unknown_required %} <span class="badge text-bg-warning">不明</span>{% elif label in missing %} <span class="badge text-bg-warning">未入力</span>{% endif %}{% endmacro %}
      {% macro text_field(col, key, label, ph='') %}<div class="{{ col }}">
          <label class="form-label small mb-0" for="f-{{ key }}">{{ label }}</label>
          <input type="text" name="{{ key }}" id="f-{{ key }}" class="form-control form-control-sm" value="{{ task[key] or '' }}" maxlength="500"{% if ph %} placeholder="{{ ph }}"{% endif %}>
        </div>{% endmacro %}
      <label class="form-label small mb-1 mt-2" id="case-info"><strong>業務情報</strong></label>{{ C.tip("直すと推定の印が外れます。必須項目が空なら「未入力」が付きます。\n頻度・1回の時間・担当人数を変えると、保存したときに月間時間を計算し直します。") }}
      <div class="row g-2 mb-2">
        <div class="col-12">
          <label class="form-label small mb-0" for="f-purpose">目的（なぜやるのか・誰が何に使うか）{{ need('目的') }}</label>
          <textarea name="purpose" id="f-purpose" class="form-control form-control-sm" rows="2" maxlength="500">{{ task.purpose or '' }}</textarea>
        </div>
        <div class="col-12">
          <label class="form-label small mb-0" for="f-output">アウトプット（最終的にできるもの）{{ need('アウトプット') }}</label>
          <input type="text" name="output" id="f-output" class="form-control form-control-sm" value="{{ task.output or '' }}" maxlength="500">
        </div>
        <div class="col-12" id="f-output_users">
          <div class="form-label small mb-0">利用者{{ need('利用者') }}</div>
          {{ checks('output_users', 'ou', C.OUTPUT_USERS, task.output_users_list) }}
          <input type="text" name="output_users_note" class="form-control form-control-sm mt-1" value="{{ task.output_users_note or '' }}" maxlength="500" placeholder="渡す相手のGr・役割・部署・役職・氏名（「、」区切り。氏名は業務マップと流れ図だけに出ます）" aria-label="利用者の補足">
        </div>
        <div class="col-12" id="f-inputs">
          <div class="form-label small mb-0">入力元（情報のもと）{{ need('入力元') }}</div>
          {{ checks('inputs', 'in', C.INPUT_SOURCES, task.inputs_list) }}
          <input type="text" name="inputs_note" class="form-control form-control-sm mt-1" value="{{ task.inputs_note or '' }}" maxlength="500" placeholder="具体的なシステム名・ファイル名・帳票名（「、」区切り）" aria-label="入力元の補足">
        </div>
        <div class="col-12">
          <label class="form-label small mb-0" for="f-frequency">頻度{{ need('頻度') }}</label>
          <select name="frequency" id="f-frequency" class="form-select form-select-sm">
            {% if task.frequency not in C.FREQUENCIES %}<option value="">未選択</option>{% endif %}
            {% for v in C.FREQUENCIES %}<option value="{{ v }}" {% if task.frequency == v %}selected{% endif %}>{{ C.FREQUENCY_HINTS.get(v, v) }}</option>{% endfor %}
          </select>
        </div>
        <div class="col-6">
          <label class="form-label small mb-0" for="f-duration">1回の時間{{ need('時間') }}</label>
          <select name="duration" id="f-duration" class="form-select form-select-sm">
            {% if task.duration not in C.DURATIONS %}<option value="">未選択</option>{% endif %}
            {% for v in C.DURATIONS %}<option value="{{ v }}" {% if task.duration == v %}selected{% endif %}>{{ v }}</option>{% endfor %}
          </select>
        </div>
        <div class="col-6">
          <label class="form-label small mb-0">担当人数</label>
          <input type="number" name="headcount" class="form-control form-control-sm" min="1" max="999" step="1" value="{{ task.headcount or 1 }}">
        </div>
        {% if extra.get('headcount_guess') %}<div class="col-12 small text-muted mt-0">AI の推定は {{ extra.headcount_guess }}人（参考）。{{ C.tip("同じ作業をしている人数が分かったら担当人数に入れてください（月間時間に掛けます）。") }}</div>{% endif %}
        {{ text_field('col-6', 'prev_task', '前の業務') }}
        {{ text_field('col-6', 'next_task', '後の業務') }}
        {{ text_field('col-12', 'actors', '関わる人・部署（「、」区切り。氏名は業務マップと流れ図だけに出ます）', '例：課長、生産管理課') }}
        {{ text_field('col-12', 'info_from', '情報の受け取り元（「、」区切り）', '例：生産管理システム、課長') }}
        <div class="col-12" id="f-tools">
          <div class="form-label small mb-0">使用ツール</div>
          {{ checks('tools', 'tl', C.TOOLS, task.tools_list) }}
        </div>
        <div class="col-12" id="f-nature">
          <div class="form-label small mb-0">作業の性質</div>
          {{ checks('nature', 'na', C.NATURES, task.nature_list) }}
        </div>
        <div class="col-12" id="f-pains">
          <div class="form-label small mb-0">困りごと</div>
          {{ checks('pains', 'pa', C.PAINS, task.pains_list) }}
          <input type="text" name="pains_note" class="form-control form-control-sm mt-1" value="{{ task.pains_note or '' }}" maxlength="500" placeholder="本人の言葉（補足）" aria-label="困りごとの補足">
        </div>
      </div>

      <label class="form-label small mb-1 mt-2"><strong>標準手順</strong>（自動化は最後）</label>
      {% if task.steps_lagging %}
      <div class="alert alert-info py-1 small mb-2">段階は「{{ task.stage_name }}」まで進んでいます。標準手順の {% for no, name, desc in C.STEPS if no in task.steps_lagging %}{{ no }}. {{ name }}{% if not loop.last %}・{% endif %}{% endfor %} にまだチェックがありません。済んでいればチェックして保存してください。</div>
      {% endif %}
      <div class="step-list mb-2">
        {% for no, name, desc in C.STEPS %}
        <div class="form-check">
          <input class="form-check-input" type="checkbox" name="steps" value="{{ no }}" id="step-{{ no }}" {% if no in task.steps_done_list %}checked{% endif %}>
          <label class="form-check-label {% if no in task.steps_done_list %}step-done{% endif %}" for="step-{{ no }}">{{ no }}. {{ name }}</label>{{ C.tip(desc) }}
        </div>
        {% endfor %}
      </div>

      <label class="form-label small mb-1 mt-2"><strong>ECRSの検討メモ</strong></label>
      {% for key, label, question in C.ECRS %}
      <div class="mb-2">
        <label class="form-label small mb-0">{{ label }}</label>{{ C.tip(question) }}
        <textarea name="ecrs_{{ key }}" class="form-control form-control-sm" rows="2">{{ task['ecrs_' ~ key] or '' }}</textarea>
      </div>
      {% endfor %}

      <label class="form-label small mb-1 mt-2"><strong>効果測定</strong></label>
      <div class="row g-2 mb-2">
        <div class="col-6">
          <label class="form-label small mb-0">改善前 月間（分）</label>
          <input type="text" class="form-control form-control-sm" value="{{ C.fmt_num(task.monthly_minutes or 0) }}" readonly>
        </div>
        <div class="col-6">
          <label class="form-label small mb-0">改善後 月間（分）</label>
          <input type="number" name="after_minutes" class="form-control form-control-sm" min="0" step="1" value="{% if task.after_minutes is not none %}{{ C.fmt_num(task.after_minutes) }}{% endif %}" placeholder="廃止なら 0">
        </div>
      </div>
      {% if task.saved_minutes %}
      <div class="small text-success mb-2">削減 {{ C.fmt_num(task.saved_minutes) }} 分/月（年間 {{ C.fmt_num(task.saved_minutes * 12 / 60, 1) }} 時間）</div>
      {% endif %}
      <div class="mb-2">
        <label class="form-label small mb-0">改善内容・結果</label>
        <textarea name="result_note" class="form-control form-control-sm" rows="3">{{ task.result_note or '' }}</textarea>
      </div>
      <button class="btn btn-primary w-100">保存する</button>
    </div></form>

    <form method="post" action="{{ url_for('cases.verify', task_id=task.id) }}" class="card"><div class="card-body">
      <h5 class="card-title">担当者確認（推進メンバー）{{ C.tip("必須項目の内容とAIの推定を本人・推進メンバーが確認すると、業務情報の充足率に算入されます。") }}</h5>
      {% if not task.required_filled %}
      <div class="alert alert-warning py-1 small">必須項目（{% for key, label in C.REQUIRED_FIELDS if label in task.missing_required %}<a href="#f-{{ key }}" class="alert-link">{{ label }}</a>{% if not loop.last %}・{% endif %}{% endfor %}）が未入力か「不明」です。ヒアリングで確かめて、上の「案件管理」の<a href="#case-info" class="alert-link">業務情報</a>に入れて「保存する」を押してください。</div>
      {% endif %}
      {% if task.verified %}
        <div class="small mb-2">確認者: {{ task.verified_by or '－' }}</div>
        <button class="btn btn-outline-secondary btn-sm w-100">確認を解除する</button>
      {% else %}
        <div class="mb-2">
          <input type="text" name="verified_by" class="form-control form-control-sm" placeholder="確認者名（推進メンバー）">
        </div>
        <button class="btn btn-success btn-sm w-100">内容を確認した</button>
      {% endif %}
    </div></form>

    <form method="post" action="{{ url_for('cases.withdraw_task', task_id=task.id) }}" class="card mt-3" data-confirm="「{{ task.name }}」の登録を取り消しますか？AI の聞き取りの記録・流れ図・段階の記録も消え、元に戻せません。"><div class="card-body">
      <h5 class="card-title">登録の取り消し（管理者）{{ C.tip("間違えて登録された業務や、同じ業務の二重登録を消します。本人は「自動化したい業務を登録」の画面から取り消せません。") }}</h5>
      <p class="small text-muted">取り消すと案件進捗・ダッシュボード・業務マップからも消え、元に戻せません。続けるか迷うときは「保留」にしてください。</p>
      <button class="btn btn-outline-danger btn-sm w-100">この登録を取り消す</button>
    </div></form>
  </div>
</div>
{% endblock %}
{% block scripts %}
<script src="{{ C.MERMAID_JS }}"></script>
<script src="{{ url_for('static', filename='flows.js') }}"></script>
{% endblock %}
''',
    'cases/index.html': r'''{% extends "base.html" %}
{% from "board/_macros.html" import stepper with context %}
{% block title %}{{ C.tab('cases') }}{% endblock %}
{% macro opt(name, value, text, default=none) -%}<option value="{{ value }}" {% if args.get(name, default) == value|string %}selected{% endif %}>{{ text }}</option>{%- endmacro %}
{% macro pick(label, name) -%}
<div class="col-6 col-md-4 col-xl">
      <label class="form-label small mb-0">{{ label }}</label>
      <select name="{{ name }}" class="form-select form-select-sm">
        <option value="">すべて</option>
        {{ caller() }}
      </select>
    </div>
{%- endmacro %}
{% block content %}
<div class="d-flex flex-wrap justify-content-between align-items-center mb-3 gap-2">
  <h2 class="mb-0">{{ C.tab('cases') }}{{ C.tip("登録された業務はすべて改善案件です。まだ手を付けていない（受付の）業務のうち、希望が「なくしたい・減らしたい」か、困りごとのある業務を「案件候補」として数えます。") }}</h2>
  <div class="d-flex gap-2">
    <a class="btn btn-primary btn-sm" href="{{ url_for('survey.index') }}">自動化したい業務を登録する</a>
  </div>
</div>

<form method="get" class="card mb-3"><div class="card-body py-2">
  <div class="row g-2 align-items-end">
    {% call pick('ステータス', 'status') %}{% for s in C.STATUSES %}{{ opt('status', s, s) }}{% endfor %}{% endcall %}
    {% call pick('進捗の段階', 'stage') %}{% for key, name, desc, steps in C.STAGES %}{{ opt('stage', key, loop.index ~ '. ' ~ ('作成／伴走' if key == 'build' else name)) }}{% endfor %}{% endcall %}
    {% call pick('Gr・役割', 'workplace_id') %}{% for w in workplaces %}{{ opt('workplace_id', w.id, w.name) }}{% endfor %}{% endcall %}
    {% call pick('改善の希望', 'wish') %}{% for w in C.WISHES %}{{ opt('wish', w, w) }}{% endfor %}{% endcall %}
    {% call pick('絞り込み', 'filter') %}{% for value, text in (('candidates', '案件候補（受付で、なくしたい・減らしたい・困りごとあり）'), ('elimination', '廃止・統合候補（完了を除く）'), ('self', '自主改善希望'), ('unverified', '担当者未確認')) %}{{ opt('filter', value, text) }}{% endfor %}{% endcall %}
    <div class="col-6 col-md-4 col-xl">
      <label class="form-label small mb-0">キーワード</label>
      <input type="text" name="q" class="form-control form-control-sm" value="{{ args.get('q', '') }}">
    </div>
    <div class="col-6 col-md-4 col-xl d-flex gap-1">
      <select name="sort" class="form-select form-select-sm">
        {{ opt('sort', 'minutes', '月間時間順', 'minutes') }}
        {{ opt('sort', 'new', '新しい順') }}
        {{ opt('sort', 'name', '名前順') }}
      </select>
      <button class="btn btn-sm btn-primary text-nowrap">表示</button>
    </div>
  </div>
</div></form>

<div class="small text-muted mb-2">{{ tasks|length }} 件、月間 合計 {{ total_minutes|hours }} 時間</div>
<div class="table-responsive">
<table class="table table-sm table-hover align-middle bg-white">
  <thead><tr>
    <th>業務名</th><th>Gr・役割／登録者</th><th class="text-end">月間</th><th>改善の希望</th><th>自分で</th><th>ステータス</th><th>進捗</th><th>手順</th><th>確認</th><th>AI</th>
  </tr></thead>
  <tbody>
  {% for t in tasks %}
  <tr>
    <td><a href="{{ url_for('cases.detail', task_id=t.id) }}">{{ t.name }}</a>{% if t.shift and t.shift != '普通勤務' %} <span class="badge text-bg-dark">{{ t.shift }}</span>{% endif %}{% if t.is_demo %} <span class="badge bg-warning-subtle text-warning-emphasis">デモ</span>{% endif %}<div class="small text-muted">{{ t.output }}</div></td>
    <td class="small">{{ t.workplace.name if t.workplace else '' }}<br>{{ t.respondent.name if t.respondent else '' }}</td>
    <td class="text-end">{{ t.monthly_minutes|hours }} h</td>
    <td class="small">{{ t.wish or '' }}</td>
    <td class="small">{% if t.self_improve in C.SELF_IMPROVE_POSITIVE %}<span class="badge text-bg-success">希望</span>{% else %}{{ t.self_improve or C.SELF_IMPROVE_UNCHECKED }}{% endif %}</td>
    <td><span class="badge text-bg-{{ C.STATUS_BADGE.get(t.status, 'secondary') }}">{{ t.status }}</span>{% if t.decision and t.decision != '未定' %}<div class="small">{{ t.decision }}</div>{% endif %}</td>
    <td class="small" style="min-width: 150px"><div class="fw-semibold">{{ t.stage_index + 1 }}. {{ t.stage_name }}</div>{{ stepper(t, small=True) }}</td>
    <td class="small">{{ t.steps_done_list|length }}/5</td>
    <td>{% if t.verified %}<span class="badge text-bg-success">済</span>{% else %}<span class="badge text-bg-light text-muted">未</span>{% endif %}</td>
    <td class="small">{% if t.ai_priority %}<span class="badge text-bg-{{ C.PRIORITY_BADGE.get(t.ai_priority, 'light') }}">{{ t.ai_priority }}</span>{% endif %}
      {% for f in t.ai_flags_list[:2] %}<span class="badge badge-flag">{{ f }}</span>{% endfor %}</td>
  </tr>
  {% else %}
  <tr><td colspan="10" class="text-muted">該当する案件はありません</td></tr>
  {% endfor %}
  </tbody>
</table>
</div>
{% endblock %}
''',
    'errors/error.html': r'''{% extends "base.html" %}
{% block title %}{{ heading }}{% endblock %}
{% block content %}
<div class="login-wrap">
  <div class="card login-card"><div class="card-body text-center">
    <div class="login-mark"><i class="bi {{ icon }}"></i></div>
    <h1 class="login-title">{{ heading }}</h1>
    <p class="login-sub">{{ detail }}</p>
    <a class="btn btn-primary" href="{{ url_for('main.index') }}">トップへ</a>
  </div></div>
</div>
{% endblock %}
''',
    'flow/_macros.html': r'''
{# 図を手で直す欄（箱・線・吹き出し）。業務マップの編集と、聞き取りの流れ図で同じものを使う（flowedit.js が動かす） #}
{% macro fe_stage(intake=False) -%}
<div class="fe-container" id="fe-container">
  <div id="fe-mode" class="fe-mode"></div>
  <div class="fe-canvas" id="fe-canvas">
    <svg class="fe-svg" id="fe-svg">
      <defs>
        <marker id="fe-arrow-info" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#5b8def"/></marker>
        <marker id="fe-arrow-work" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#57514b"/></marker>
        <marker id="fe-arrow-temp" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#f08c00"/></marker>
      </defs>
      <g id="fe-frames"></g>
      <g id="fe-edges"></g>
      <g id="fe-temp"></g>
    </svg>
    <div id="fe-nodes"></div>
    <div id="fe-grips"></div>
  </div>
  <div class="fe-selection" id="fe-selection"></div>
  <div class="fe-popover fe-popover-new" id="fe-new-popover">
    <div class="fe-pop-title">ここに置く箱</div>
    <div class="d-flex gap-1">
      <button type="button" class="btn btn-sm btn-outline-primary flex-fill" data-type="work"><i class="bi bi-square"></i> 作業</button>
      <button type="button" class="btn btn-sm btn-outline-primary flex-fill" data-type="info"><i class="bi bi-file-earmark"></i> 情報</button>
    </div>
  </div>
  <div class="fe-popover" id="fe-node-popover">
    <div class="fe-pop-title">箱の設定</div>
    <div class="mb-2 fe-type-row" id="fe-type-row">
      <span class="small me-2">種類</span>
      <div class="btn-group btn-group-sm" role="group"><button type="button" class="btn btn-outline-secondary" data-type="work"><i class="bi bi-square"></i> 作業</button><button type="button" class="btn btn-outline-secondary" data-type="info"><i class="bi bi-file-earmark"></i> 情報</button></div>
    </div>
    <div class="small mb-1">色{{ C.tip("凡例と同じ色（役割の色）から選びます。作業の箱は作業の色、情報の箱は情報の色だけです") }}</div>
    <div class="fe-colors" id="fe-colors"></div>
    <div class="mt-2" id="fe-who-row">
      <label class="small mb-0" for="fe-who-input">だれ{% if not intake %}（Gr・役割・役職・部署・氏名・班）{% endif %}</label>
      <input type="text" class="form-control form-control-sm mb-1" id="fe-who-input" placeholder="例: 製造1課 課長、生産管理課">
      <select class="form-select form-select-sm" id="fe-actor-select" aria-label="だれの区分"></select>
    </div>
    <div class="mt-2" id="fe-medium-row">
      <label class="small mb-0" for="fe-medium-select">媒体</label>
      <select class="form-select form-select-sm" id="fe-medium-select"></select>
    </div>
    <div class="mt-2 d-flex gap-1">
      <button type="button" class="btn btn-sm btn-outline-danger" id="fe-node-delete">削除（非表示）</button>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-node-close">閉じる</button>
    </div>
  </div>
  <div class="fe-popover fe-popover-wide" id="fe-wb-popover">
    <div class="fe-pop-title">業務データに反映する内容{{ C.tip("手で引いた矢印・直した業務名・消した前後の矢印から、反映できる変更を取り出しました。反映すると次回の再生成から自動で描かれます。") }}</div>
    <div id="fe-wb-list" class="fe-wb-list"></div>
    <div class="mt-2 d-flex gap-1">
      <button type="button" class="btn btn-sm btn-success" id="fe-wb-apply">選んだ変更を反映</button>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-wb-close">閉じる</button>
    </div>
  </div>
  <div class="fe-popover" id="fe-edge-popover">
    <div class="fe-pop-title">線の設定 <span class="small text-muted fw-normal" id="fe-edge-type"></span></div>
    <div class="mb-2" id="fe-method-row"><label class="small mb-0" for="fe-method-select">方法（渡し方）</label><select class="form-select form-select-sm" id="fe-method-select"></select></div>
    <div class="mb-2" id="fe-handoff-row"><label class="small mb-0" for="fe-handoff-select">引き継ぎ方</label><select class="form-select form-select-sm" id="fe-handoff-select"></select></div>
    <input type="text" class="form-control form-control-sm" id="fe-edge-label" placeholder="メモ（書くとラベルになります）">
    <div class="mt-2 d-flex flex-wrap gap-1">
      <button type="button" class="btn btn-sm btn-outline-primary" id="fe-edge-reverse">向きを反転</button>
      <button type="button" class="btn btn-sm btn-outline-danger" id="fe-edge-delete">削除</button>
      <button type="button" class="btn btn-sm btn-outline-secondary" id="fe-edge-close">閉じる</button>
    </div>
  </div>
</div>
{%- endmacro %}
{% macro zoom_toolbar(target) -%}
<div class="btn-group btn-group-sm flow-toolbar" data-target="{{ target }}" role="group" aria-label="表示操作">
  <button type="button" class="btn btn-outline-secondary" data-zoom="out" title="縮小">－</button>
  <button type="button" class="btn btn-outline-secondary flow-pct" data-zoom="fit" title="画面の幅に合わせる">100%</button>
  <button type="button" class="btn btn-outline-secondary" data-zoom="in" title="拡大">＋</button>
</div>
{%- endmacro %}
{% macro flow_canvas(key, definition) -%}
<div class="flow-canvas"><div class="flow-inner" id="flow-{{ key }}" data-def="def-{{ key }}"><span class="text-muted small">描画中…</span></div></div>
<script type="text/plain" id="def-{{ key }}">{{ definition|safe }}</script>
{%- endmacro %}
''',
    'index.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('admin_dashboard' if full else 'dashboard') }}{% endblock %}
{% from "stats/_macros.html" import num, pct, delta, card, chart_card with context %}
{% macro vs_prev(key, unit, better='up') -%}
{% set sl, sp = pr.survey_last, pr.survey_prev %}{% if sl %}{{ sl.label }}{% if sp %} {{ delta(sl[key], sp[key], unit, better) }}<span class="text-muted"> 前の月度と比べて</span>{% endif %}{% else %}月次アンケートの回答はまだありません{% endif %}
{%- endmacro %}
{% block content %}
{% if full and k.task_count == 0 %}
<div class="alert alert-info">
  まだ業務が登録されていません。<a href="{{ url_for('monthly.form') }}">月次アンケート</a>・<a href="{{ url_for('survey.index') }}">自動化したい業務を登録</a>から始めるか、
  <a href="{{ url_for('admin.index') }}">{{ C.tab('admin') }}</a>画面からデモデータを投入すると画面の動きを確認できます。
</div>
{% endif %}
<h2 class="mb-2">{{ C.tab('admin_dashboard' if full else 'dashboard') }}{% if full %}{{ C.tip("3本柱（業務改革・AI活用・人材育成）と活動定着の進み具合と成果を、1か所で見るページです。詳しい内容は、改善案件一覧・業務マップ・アンケート結果分析・人財一覧で見られます。利用者向けのダッシュボードに出す項目は、管理 →「利用者向けダッシュボード」で選べます。") }}{% else %}{{ C.tip("PCの定型・定期業務をなくす活動の、進み具合と成果をまとめたページです。") }}{% endif %}</h2>
{% if not show(*C.DASH_KEYS) %}<p class="text-muted">いまは表示する項目がありません。</p>{% endif %}
{% set sl = pr.survey_last %}

{% if show('saved_annual', 'completed', 'routine_hours', 'self_improvers', 'progress_chart') %}
<h2 class="section-title">活動の成果</h2>
{% if show('saved_annual', 'completed', 'routine_hours', 'self_improvers') %}<div class="row g-3 mb-2">
  {% if show('saved_annual') %}{% call card('bi-hourglass-split', 'tile-green', '年間削減工数', C.fmt_num(k.saved_annual_hours), '時間', '完了した案件の、改善前後の月間時間の差 × 12') %}削減率 {{ C.fmt_num(k.reduction_rate, 1) }}%（棚卸し月間 {{ C.fmt_num(k.total_hours, 1) }} 時間に対して）{% endcall %}{% endif %}
  {% if show('completed') %}{% call card('bi-trophy', 'tile-teal', '完了した改善', k.completed_count, '件', '案件進捗で「完了」になった案件') %}案件完了率 {{ pct(pr.completion_rate) }}（全 {{ k.task_count }} 件）{% endcall %}{% endif %}
  {% if show('routine_hours') %}{% call card('bi-list-check', 'tile-orange', 'PCの定型・定期業務', num(sl.hours_month) if sl else '－', '時間/月', '月次アンケートの推計 月間時間（いちばん新しい月度）。減っていけば効果あり') %}{{ vs_prev('hours_month', ' 時間', 'down') }}{% endcall %}{% endif %}
  {% if show('self_improvers') %}{% call card('bi-people', 'tile-indigo', '自主改善者', k.self_improver_count, '人', '自ら改善に取り組みたい人') %}回答した人 {{ k.respondent_count }} 人中{% endcall %}{% endif %}
</div>{% endif %}
{% if show('progress_chart') %}<div class="card mb-2"><div class="card-body">
  <h5 class="card-title">進み具合の推移{{ C.tip("月ごとに登録された業務と完了した案件の件数、完了した案件の年間削減工数の累計") }}</h5>
  <div class="chart-box" style="height: 260px"><canvas id="dash-progress"></canvas></div>
</div></div>{% endif %}
{% endif %}

{% if show('inventory', 'in_progress', 'completion_rate', 'done_decisions', 'stages_chart', 'decisions_chart') %}
<h2 class="section-title">柱① 業務改革{{ C.tip("業務を棚卸しし、ECRS で最適化してから自動化・高度化する活動の進み具合") }}</h2>
{% if show('inventory', 'in_progress', 'completion_rate', 'done_decisions') %}<div class="row g-3 mb-2">
  {% if show('inventory') %}{% call card('bi-kanban', 'tile-blue', '棚卸し（登録業務）', k.task_count, '件', '「自動化したい業務を登録」で登録された業務') %}月間 {{ C.fmt_num(k.total_hours, 1) }} 時間・案件候補 {{ k.candidate_count }} 件{% endcall %}{% endif %}
  {% if show('in_progress') %}{% call card('bi-arrow-repeat', 'tile-purple', '対応中の案件', k.status_counts.get('対応中', 0), '件', '要求定義から確認までの段階にある案件') %}順番待ち {{ k.status_counts.get('受付', 0) }} 件・保留 {{ k.status_counts.get('保留', 0) }} 件{% endcall %}{% endif %}
  {% if show('completion_rate') %}{% call card('bi-check2-all', 'tile-green', '案件完了率', num(pr.completion_rate), '%', '完了した案件 ÷ 登録された業務') %}完了 {{ k.completed_count }} 件／全 {{ k.task_count }} 件{% endcall %}{% endif %}
  {% if show('done_decisions') %}{% call card('bi-lightning-charge', 'tile-orange', '廃止・統合・簡素化・自動化', pr.done_decisions|sum(attribute=1), '件', '完了した案件のうち、決めた改善の方向（ECRS と自動化・高度化）ごとの件数') %}{% for d, n in pr.done_decisions %}{{ d }} {{ n }}{% if not loop.last %}・{% endif %}{% else %}完了した改善はまだありません{% endfor %}{% endcall %}{% endif %}
</div>{% endif %}
{% if show('stages_chart', 'decisions_chart') %}<div class="row g-3 mb-2">
  {% if show('stages_chart') %}{% call chart_card('dash-stages', 'col-lg-7') %}改善案件の段階{{ C.tip("いまどの段階にある案件が何件あるか（開始 → 要求定義 → 要件定義 → 作成 → テスト → 確認 → 完了）") }}{% endcall %}{% endif %}
  {% if show('decisions_chart') %}{% call chart_card('dash-decisions', 'col-lg-5') %}改善の方向{{ C.tip("改善の方向を決めた案件（完了していないものも含む）の内訳") }}{% endcall %}{% endif %}
</div>{% endif %}
{% endif %}

{% if show('sufficient', 'verified', 'ai_analyzed') %}
<h2 class="section-title">柱② AI活用（業務の見える化）{{ C.tip("登録した業務の情報がそろい、業務の全体像が見えてきているか") }}</h2>
<div class="row g-3 mb-2">
  {% if show('sufficient') %}{% call card('bi-check2-circle', 'tile-purple', '業務情報の充足率', C.fmt_num(k.sufficient_rate), '%', '必要な項目がそろい、推進メンバーの確認が済んだ業務の割合', 'col-6 col-lg-4') %}必要な項目がそろった業務 {{ C.fmt_num(k.filled_rate) }}%{% endcall %}{% endif %}
  {% if show('verified') %}{% call card('bi-patch-check', 'tile-teal', '確認済みの業務', C.fmt_num(k.verified_rate), '%', '担当者確認が済んだ業務の割合', 'col-6 col-lg-4') %}登録された業務 {{ k.task_count }} 件のうち{% endcall %}{% endif %}
  {% if show('ai_analyzed') %}{% call card('bi-cpu', 'tile-blue', 'AIで分析した業務', pr.ai_analyzed, '件', '登録時や再分析で、AI が分類・改善案を出した業務', 'col-6 col-lg-4') %}案件候補 {{ k.candidate_count }} 件{% endcall %}{% endif %}
</div>
{% endif %}

{% if show('accompanied', 'self_done', 'self_rate', 'wish') %}
<h2 class="section-title">柱③ 人材育成{{ C.tip("自ら改善できる人を増やす活動の進み具合") }}</h2>
{% if show('accompanied', 'self_done', 'self_rate') %}<div class="row g-3 mb-2">
  {% if show('accompanied') %}{% call card('bi-person-workspace', 'tile-indigo', '伴走中の案件', pr.accompanied, '件', '担当区分が「自主改善」で、改善チームが伴走している案件（完了を除く）', 'col-6 col-lg-4') %}自主改善を希望した人と一緒に進めています{% endcall %}{% endif %}
  {% if show('self_done') %}{% call card('bi-award', 'tile-green', '自主改善で完了', pr.self_done, '件', '担当区分が「自主改善」で完了した案件', 'col-6 col-lg-4') %}完了した改善のうち {{ pct(pr.independent_rate) }}（改善チームの直接開発によらない割合）{% endcall %}{% endif %}
  {% if show('self_rate') %}{% call card('bi-hand-thumbs-up', 'tile-blue', '自分で・一緒に取り組みたい率', num(sl.self_rate) if sl else '－', '%', '月次アンケートで「自分で取り組みたい」か「学びながら改善チームと一緒に取り組みたい」と答えた人の割合（いちばん新しい月度）', 'col-6 col-lg-4') %}{{ vs_prev('self_rate', 'pt') }}{% endcall %}{% endif %}
</div>{% endif %}
{% if show('wish') %}
<h5 class="sub-title mt-3 mb-2"><span>意欲{{ C.tip("回答した人（対象外を除く）で数えます。月次アンケートの改善の進め方は、直近" ~ C.STANCE_MONTHS ~ "か月の答えで数えます。") }}</span></h5>
<div class="row g-3 mb-4">
  <div class="col-lg-8">
    <div class="card h-100"><div class="card-body">
      <h5 class="card-title">意欲（「自動化したい業務を登録」と直近の月次）</h5>
      {% set top = wish_counts|map(attribute=1)|max %}
      {% for label, n in wish_counts %}
      <div class="d-flex align-items-center small mb-1">
        <div style="width: 15rem">{{ label }}</div>
        <div class="progress flex-grow-1" style="height: 14px"><div class="progress-bar" style="width: {{ (n / (top or 1) * 100)|round }}%"></div></div>
        <div style="width: 3rem" class="text-end">{{ n }} 人</div>
      </div>
      {% endfor %}
    </div></div>
  </div>
</div>
{% endif %}
{% endif %}

{% if show('response_rate', 'responses', 'new_this_month', 'active_workplaces', 'survey_chart', 'workplace_table') %}
<h2 class="section-title">活動定着{{ C.tip("アンケートへの参加と、Gr・役割ごとの活動の広がり") }}</h2>
{% if show('response_rate', 'responses', 'new_this_month', 'active_workplaces') %}<div class="row g-3 mb-2">
  {% if show('response_rate') %}{% call card('bi-envelope-paper', 'tile-pink', '月次アンケート回答率', num(k.response_rate), '%', '人財一覧のいちばん新しい月度の回答率（回答した対象者 ÷ 対象者）') %}{% if k.response_period %}{{ k.response_period }} 対象 {{ k.response_members }} 人中 {{ k.response_answered }} 人 {{ delta(k.response_rate, k.response_prev_rate, 'pt') }}{% else %}回答はまだありません{% endif %}{% endcall %}{% endif %}
  {% if show('responses') %}{% call card('bi-chat-square-text', 'tile-blue', '月次アンケートの回答', sl.n if sl else 0, '人', 'いちばん新しい月度に回答した人の数（対象外の人の回答も含む）') %}{% if sl %}{{ sl.label }}{% if sl.member_answered != sl.n %}（うち対象者 {{ sl.member_answered }} 人）{% endif %}{% else %}回答はまだありません{% endif %}{% endcall %}{% endif %}
  {% if show('new_this_month') %}{% call card('bi-plus-circle', 'tile-teal', '今月の新しい業務', pr.new_this_month, '件', '今月、「自動化したい業務を登録」で登録された業務') %}登録された業務の合計 {{ k.task_count }} 件{% endcall %}{% endif %}
  {% if show('active_workplaces') %}{% call card('bi-diagram-3', 'tile-purple', '参加している Gr・役割', pr.active_workplaces, '', '回答した人か、登録された業務がある Gr・役割') %}全 {{ pr.workplaces|length }} の Gr・役割のうち{% endcall %}{% endif %}
</div>{% endif %}
{% if show('survey_chart', 'workplace_table') %}<div class="row g-3 mb-2">
  {% if show('survey_chart') %}{% call chart_card('dash-survey', 'col-lg-5') %}アンケートの推移{{ C.tip("月次アンケートの回答率・PCの定型・定期業務あり率・自分で・一緒に取り組みたい率") }}{% endcall %}{% endif %}
  {% if show('workplace_table') %}<div class="col-lg-7"><div class="card h-100"><div class="card-body">
    <h5 class="card-title">Gr・役割別の参加状況{{ C.tip("回答した人は、業務を1件以上登録したか、月次アンケートに回答した人（対象外は除く）を、いまのGr・役割（月次アンケートか「自動化したい業務を登録」のいちばん新しい回答で選んだGr・役割）で1人1回数えます。自主改善者はそのうち自ら改善に取り組みたい人です。回答率はいちばん新しい月度のもの（人財一覧のGr・役割で数えます）。業務・完了・年間削減工数は、業務を登録したときのGr・役割で数えます。") }}</h5>
    <div class="table-responsive">
    <table class="table table-sm align-middle mb-0">
      <thead><tr><th>Gr・役割</th><th class="text-end">回答した人</th><th class="text-end">回答率</th><th class="text-end">業務</th><th class="text-end">完了</th><th class="text-end">年間削減工数</th><th class="text-end">自主改善者</th></tr></thead>
      <tbody>
      {% for w in pr.workplaces %}
      <tr class="{% if not w.respondents and not w.tasks %}text-muted{% endif %}">
        <td>{{ w.workplace.name }}</td>
        <td class="text-end">{{ w.respondents }}</td>
        <td class="text-end">{% if w.response_rate is not none %}{{ C.fmt_num(w.response_rate) }}%<div class="small text-muted">{{ w.member_answered }}／{{ w.members }}</div>{% else %}－{% endif %}</td>
        <td class="text-end">{{ w.tasks }}</td>
        <td class="text-end">{{ w.completed }}</td>
        <td class="text-end">{{ C.fmt_num(w.saved_annual) }} h</td>
        <td class="text-end">{{ w.self_improvers }}</td>
      </tr>
      {% endfor %}
      </tbody>
    </table>
    </div>
  </div></div></div>{% endif %}
</div>{% endif %}
{% endif %}

{% if full %}
<h2 class="section-title">次のアクション</h2>
<div class="row g-3">
  <div class="col-12">
    <div class="card h-100"><div class="card-body">
      <h5 class="card-title">次のアクション提案{{ C.tip("蓄積された案件と業務情報から、次に調査・改善すべきテーマを提案します。") }}</h5>
      {% if suggestions %}
      <ul class="list-group list-group-flush">
        {% for s in suggestions %}
        <li class="list-group-item px-0">
          <span class="badge text-bg-secondary suggestion-kind">{{ s.kind }}</span>
          {% if s.href %}<a href="{{ s.href }}" class="fw-semibold">{{ s.title }}</a>{% else %}<span class="fw-semibold">{{ s.title }}</span>{% endif %}
          <div class="small text-muted">{{ s.detail }}</div>
        </li>
        {% endfor %}
      </ul>
      {% else %}
      <p class="text-muted">業務が登録されると提案が表示されます。</p>
      {% endif %}
      <hr>
      <div class="d-flex justify-content-between align-items-center">
        <h6 class="mb-0">AIによる提案</h6>
        <form method="post" action="{{ url_for('main.ai_suggest') }}">
          <button class="btn btn-sm btn-outline-primary" {% if not ai_enabled %}disabled title="管理画面の AI連携で URL・API キー・モデル名を設定すると使えます"{% endif %}>AIで提案を生成</button>
        </form>
      </div>
      {% if ai_suggestions %}
      <ul class="list-group list-group-flush mt-2">
        {% for s in ai_suggestions %}
        <li class="list-group-item px-0">
          <span class="badge text-bg-primary suggestion-kind">{{ s.kind }}</span> <span class="fw-semibold">{{ s.title }}</span>
          <div class="small text-muted">{{ s.detail }}</div>
        </li>
        {% endfor %}
        <li class="list-group-item px-0 small text-muted">生成日時: {{ ai_suggestions[0].generated_at }}</li>
      </ul>
      {% elif not ai_enabled %}
      <p class="small text-muted mt-2 mb-0">AI連携は未設定です。{{ C.tip("管理画面の「AI連携」で URL・API キー・モデル名を設定すると、案件登録時のAI分析とここでの提案生成が有効になります。") }}</p>
      {% endif %}
    </div></div>
  </div>
</div>
{% endif %}
{% endblock %}

{% block scripts %}
<script id="chart-data" type="application/json">{{ charts_json|safe }}</script>
<script src="{{ C.CHART_JS }}"></script>
<script>
(function () {
  var d = JSON.parse(document.getElementById("chart-data").textContent);
  chartTheme();
  var K = chartKit, COL = K.COL, X = K.X, PCT = K.PCT, Y = K.Y, opts = K.opts, draw = K.draw, bar = K.bar, line = K.lineOf(2.5);
  function col(rows, key) { return K.col(rows, key, 1); }
  var tl = d.timeline || [], L = tl.map(function (m) { return K.short(m.label); });
  draw("dash-progress", { type: "bar", data: { labels: L, datasets: [bar("登録された業務", col(tl, "new"), COL.sky), bar("完了した案件", col(tl, "done"), COL.green), line("年間削減工数の累計（時間）", col(tl, "saved_annual"), COL.orange, "y1")] },
    options: opts({ scales: { x: X, y: Y({ ticks: { precision: 0 } }), y1: Y({ position: "right", grid: { display: false } }) } }) });
  var st = d.stages || [];
  draw("dash-stages", { type: "bar", data: { labels: st.map(function (x) { return x.name; }), datasets: [bar("件数", st.map(function (x) { return x.n; }), COL.blue)] },
    options: opts({ indexAxis: "y", plugins: { legend: { display: false } }, scales: { x: Y({ ticks: { precision: 0 } }), y: X } }) });
  var dc = d.decisions || [], palette = [COL.red, COL.purple, COL.teal, COL.blue, COL.indigo, COL.gray, COL.orange];
  draw("dash-decisions", { type: "doughnut", data: { labels: dc.map(function (x) { return x.name; }), datasets: [{ data: dc.map(function (x) { return x.n; }), backgroundColor: palette, borderWidth: 2, borderColor: "#fff", hoverOffset: 6 }] },
    options: opts({ cutout: "64%" }) });
  draw("dash-survey", { type: "line", data: { labels: L, datasets: [line("回答率", col(tl, "response_rate"), COL.blue), line("PCの定型・定期業務あり", col(tl, "has_rate"), COL.red), line("自分で・一緒に取り組みたい", col(tl, "self_rate"), COL.green)] },
    options: opts({ scales: { x: X, y: Y(PCT) } }) });
})();
</script>
{% endblock %}
''',
    'monthly/admin.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('monthly') }}の設問{% endblock %}
{% block content %}
<nav aria-label="breadcrumb"><ol class="breadcrumb small mb-2">
  <li class="breadcrumb-item"><a href="{{ url_for('monthly.results', view='month', period=period) }}">{{ C.tab('results') }}</a></li>
  <li class="breadcrumb-item active">設問の編集</li>
</ol></nav>
<div class="d-flex flex-wrap justify-content-between align-items-end gap-2 mb-3">
  <div>
    <h2 class="mb-0">{{ C.tab('monthly') }}の設問{{ C.tip("月度ごとに設問を決めます。変えられるのは来月以降の月度だけです（今月と過去の月度は、すでに回答した人のデータと対応が取れなくなるため変えられません）。基本設問（鍵マーク）は毎月の推移に使うため、設問の文面と選択肢の表現だけ変えられます（選択肢の数・順番・意味と必須は固定）。") }}</h2>
  </div>
  <form method="get" class="d-flex gap-2 align-items-center">
    <input type="month" name="period" class="form-control form-control-sm" value="{{ period }}" onchange="this.form.submit()">
  </form>
</div>

<div class="row g-3">
  <div class="col-lg-8">
    <div class="card"><div class="card-body">
      <div class="d-flex flex-wrap justify-content-between align-items-center gap-2 mb-3">
        <h5 class="card-title mb-0">{{ period_label }}の設問{% if has_questions %}{{ C.tip("番号は回答画面と同じです。字下げした設問（1-2 など）と ↳ の付いた設問は、上の設問で決まった選択肢を選んだ人にだけ出ます。どの選択肢で何が出るかは、親の設問の選択肢の横に出ます。") }}{% endif %} {% if response_count %}<span class="badge text-bg-secondary ms-1">回答 {{ response_count }} 件</span>{% endif %}{% if locked %}<span class="badge text-bg-light border ms-1"><i class="bi bi-lock-fill"></i> 変更できません</span>{% endif %}</h5>
        {% if not locked %}
        <div class="d-flex gap-1 flex-wrap">
          <button type="button" class="btn btn-sm btn-outline-secondary" id="qe-copy-prev">前月（{{ prev_label }}）をコピー</button>
          <button type="button" class="btn btn-sm btn-outline-secondary" id="qe-reset">基本設問に戻す</button>
        </div>
        {% endif %}
      </div>
      {% if locked %}
      <div class="alert alert-secondary py-2 small d-flex flex-wrap align-items-center gap-2">
        <span class="flex-grow-1"><i class="bi bi-lock-fill me-1"></i>{{ '今月' if period == current_period else '過去の月度' }}の設問は変更できません（すでに回答した人のデータと対応が取れなくなるため）。変えるときは来月以降の月度で変更してください。</span>
        <a class="btn btn-sm btn-outline-primary" href="{{ url_for('monthly.survey_admin', period=next_period) }}">{{ next_label }}の設問を編集する</a>
      </div>
      {% endif %}
      {% if survey is none %}
      {% if period >= current_period %}
      <div class="alert alert-info py-2 small">この月度の設問セットはまだありません。{% if locked %}回答フォームが初めて開かれたときに、直近の月度（なければ基本設問）の設問で作られます。下はその設問です。{% else %}直近の月度（なければ基本設問）を表示しています。「保存する」を押すと作られます。{% endif %}</div>
      {% else %}
      <div class="alert alert-light border py-2 small">この月度の設問セットはありません。</div>
      {% endif %}
      {% endif %}
      <div id="qe-list"></div>
      {% if not locked %}
      <button type="button" class="btn btn-outline-primary w-100 mt-2" id="qe-add"><i class="bi bi-plus-lg me-1"></i>設問を追加</button>
      {% endif %}
      {% if can_toggle %}
      <hr>
      <div class="d-flex flex-wrap justify-content-between align-items-center gap-2">
        <div class="form-check form-switch mb-0">
          <input class="form-check-input" type="checkbox" id="qe-active" {% if is_active %}checked{% endif %}>
          <label class="form-check-label" for="qe-active">この月度の回答を受け付ける{% if locked %}<span class="text-muted small ms-1">（切り替えるとすぐ保存します）</span>{% endif %}</label>
        </div>
        <div class="d-flex align-items-center gap-2">
          <span id="qe-msg" class="small"></span>
          {% if not locked %}<button type="button" class="btn btn-primary" id="qe-save">保存する</button>{% endif %}
        </div>
      </div>
      {% endif %}
    </div></div>
  </div>
  <div class="col-lg-4">
    <div class="card"><div class="card-body">
      <h5 class="card-title">月度ごとの設問セット{{ C.tip("月度の設問セットは、回答フォームが初めて開かれたときに直近の月度からコピーして自動で作られます。来月以降の分は、この画面で先に作っておけます（開いただけでは作らず、保存したときに作ります）。今月と過去の月度は見るだけです。回答できるのは今月と前月だけなので、それより前の月度は「終了」と出します。") }}</h5>
      <table class="table table-sm mb-0">
        <thead><tr><th>月度</th><th class="text-end">設問</th><th class="text-end">回答</th><th>状態</th><th></th></tr></thead>
        <tbody>
        {% for s in surveys %}
        <tr class="{% if s.period == period %}table-primary{% endif %}">
          <td><a href="{{ url_for('monthly.survey_admin', period=s.period) }}">{{ s.period_label }}</a>{% if s.period == current_period %} <span class="badge text-bg-primary">今月</span>{% elif s.period > current_period %} <span class="badge text-bg-light border">編集できます</span>{% endif %}</td>
          <td class="text-end">{{ s.questions|length }}</td>
          <td class="text-end">{{ counts.get(s.period, 0) }}</td>
          <td>{% if s.period < current_period and s.period not in answerable %}<span class="badge text-bg-light border">終了</span>{% elif s.is_active %}<span class="badge text-bg-success">受付中</span>{% else %}<span class="badge text-bg-secondary">停止</span>{% endif %}</td>
          <td class="text-end">
            {% if s.period > current_period %}
            <form method="post" action="{{ url_for('monthly.survey_admin_delete', survey_id=s.id) }}" data-confirm="{{ s.period_label }}の設問セットを削除しますか？"><button class="btn btn-sm btn-outline-danger">削除</button></form>
            {% endif %}
          </td>
        </tr>
        {% endfor %}
        </tbody>
      </table>
    </div></div>
  </div>
</div>

<template id="qe-item">
  <div class="qe-q card mb-2">
    <div class="card-body py-3">
      <div class="qe-cond small d-none"><i class="bi bi-arrow-return-right me-1"></i><span class="qe-cond-text"></span></div>
      <div class="d-flex align-items-start gap-2">
        <div class="qe-handle pt-2"><span class="qe-index"></span></div>
        <div class="flex-grow-1">
          <div class="row g-2">
            <div class="col-md-7"><input type="text" class="form-control qe-text" placeholder="設問の文章" maxlength="200" aria-label="設問の文章"></div>
            <div class="col-6 col-md-3">
              <select class="form-select qe-type" aria-label="設問の種類"><option value="choice">選択（1つ）</option><option value="text">記述</option><option value="list">記述（複数）</option></select>
            </div>
            <div class="col-6 col-md-2 d-flex align-items-center qe-req-wrap">
              <label class="form-check mb-0"><input class="form-check-input qe-required" type="checkbox"><span class="form-check-label small">必須</span></label>
            </div>
          </div>
          <div class="qe-options mt-2">
            <div class="form-label small mb-1 qe-options-label">選択肢{{ C.tip("1行に1つ、2〜7個。上から順に「良い→悪い」などの順で。") }}</div>
            <textarea class="form-control form-control-sm qe-opts" rows="3" aria-label="選択肢"></textarea>
            <div class="qe-choices d-none"></div>
          </div>
          <div class="qe-placeholder mt-2 d-none">
            <input type="text" class="form-control form-control-sm qe-ph" placeholder="記入欄の例文（任意）" maxlength="100" aria-label="記入欄の例文">
          </div>
          <div class="small text-muted mt-1 qe-core d-none"><i class="bi bi-lock-fill me-1"></i>基本設問{{ C.tip("毎月の推移に使います。削除・並べ替え・必須の変更はできません。") }}<span class="qe-core-text"></span></div>
        </div>
        <div class="btn-group-vertical btn-group-sm qe-btns">
          <button type="button" class="btn btn-outline-secondary qe-up" title="上へ">▲</button>
          <button type="button" class="btn btn-outline-secondary qe-down" title="下へ">▼</button>
          <button type="button" class="btn btn-outline-danger qe-del" title="削除">×</button>
        </div>
      </div>
    </div>
  </div>
</template>
{% endblock %}
{% block scripts %}
<script id="qe-data" type="application/json">{{ questions_json|safe }}</script>
<script>
(function () {
  var CORE = {{ core_keys|tojson }};
  var LABELS = {{ C.MONTHLY_KPI_LABELS|tojson }};
  var LOCKED = {{ locked|tojson }};
  var list = document.getElementById("qe-list");
  var tpl = document.getElementById("qe-item");
  var questions = JSON.parse(document.getElementById("qe-data").textContent);
  var msg = document.getElementById("qe-msg");
  var active = document.getElementById("qe-active");

  function isCore(q) { return CORE.indexOf(q.key) >= 0; }
  function depOf(q) { return q.depends && q.depends.key ? q.depends : null; }
  function labelsOf(q) {
    var opts = q.options || [];
    var l = Array.isArray(q.labels) && q.labels.length === opts.length ? q.labels : opts;
    return opts.map(function (o, k) { return String(l[k] || "").trim() || o; });
  }
  function indexOfKey(key) {
    for (var j = 0; j < questions.length; j++) { if (key && questions[j].key === key) return j; }
    return -1;
  }
  function numbers() {
    var nos = {}, subs = {}, out = [], main = 0;
    questions.forEach(function (q) {
      var d = depOf(q);
      if (d && !d.main) {
        var grp = d.key + "|" + (d.show_if || []).join("/");
        subs[grp] = (subs[grp] || 1) + 1;
        out.push((nos[d.key] || "?") + "-" + subs[grp]);
      } else {
        main += 1;
        if (q.key) nos[q.key] = main;
        out.push(String(main));
      }
    });
    return out;
  }
  function followers(q, value, nos) {
    var out = [];
    questions.forEach(function (x, j) {
      var d = depOf(x);
      if (q.key && d && d.key === q.key && (d.show_if || []).indexOf(value) >= 0) out.push(nos[j]);
    });
    return out;
  }
  function condText(q, nos) {
    var d = depOf(q), pi = indexOfKey(d.key), p = questions[pi];
    var lbl = p ? labelsOf(p) : [];
    var vals = (d.show_if || []).map(function (v) {
      var k = p ? (p.options || []).indexOf(v) : -1;
      return "「" + (k >= 0 ? lbl[k] : v) + "」";
    }).join("か");
    return (pi >= 0 ? nos[pi] : "?") + " で" + vals + "を選んだ人にだけ出します" + (d.required ? "（出たら必須）" : "");
  }

  function render() {
    list.innerHTML = "";
    questions.forEach(function (q, i) {
      var node = tpl.content.firstElementChild.cloneNode(true);
      var core = isCore(q), d = depOf(q);
      if (d && !d.main) node.classList.add("qe-sub");
      node.querySelector(".qe-text").value = q.text || "";
      node.querySelector(".qe-type").value = q.type || "choice";
      node.querySelector(".qe-required").checked = !!q.required;
      node.querySelector(".qe-ph").value = q.placeholder || "";
      if (d) {
        node.querySelector(".qe-cond").classList.remove("d-none");
        node.querySelector(".qe-req-wrap").innerHTML = '<span class="small text-muted">' + (d.required ? "出たら必須" : "任意") + "</span>";
      }
      if (core && q.type === "choice") {
        node.querySelector(".qe-opts").classList.add("d-none");
        var optTip = node.querySelector(".qe-options-label .tip");
        if (LOCKED) optTip.remove(); else optTip.dataset.tip = "表現だけ変えられます。数・順番・意味は変えられません。";
        var box = node.querySelector(".qe-choices");
        box.classList.remove("d-none");
        labelsOf(q).forEach(function (label, k) {
          var row = uiEl("div", "qe-choice");
          row.innerHTML = '<input type="text" class="form-control form-control-sm qe-label" maxlength="60"><span class="qe-follow"></span><div class="qe-orig"></div>';
          var inp = row.querySelector(".qe-label");
          inp.value = label;
          inp.setAttribute("aria-label", "選択肢「" + q.options[k] + "」の表現");
          inp.addEventListener("input", refresh);
          box.appendChild(row);
        });
      } else {
        node.querySelector(".qe-opts").value = (q.options || []).join("\n");
      }
      if (core) {
        var note = node.querySelector(".qe-core");
        note.classList.remove("d-none");
        note.querySelector(".qe-core-text").textContent = LABELS[q.key] ? "　→ " + LABELS[q.key] : "";
        ["qe-del", "qe-type", "qe-required", "qe-up", "qe-down"].forEach(function (c) { var el = node.querySelector("." + c); if (el) el.disabled = true; });
        node.querySelector(".qe-up").title = node.querySelector(".qe-down").title = "基本設問の順番は変えられません";
      }
      if (LOCKED) {
        node.querySelectorAll("input, select, textarea").forEach(function (el) { el.disabled = true; });
        node.querySelector(".qe-btns").classList.add("d-none");
      }
      toggleType(node, q.type);
      node.querySelector(".qe-type").addEventListener("change", function (e) { q.type = e.target.value; toggleType(node, q.type); });
      node.querySelector(".qe-up").addEventListener("click", function () { if (i > 0) { sync(); questions.splice(i - 1, 0, questions.splice(i, 1)[0]); render(); } });
      node.querySelector(".qe-down").addEventListener("click", function () { if (i < questions.length - 1) { sync(); questions.splice(i + 1, 0, questions.splice(i, 1)[0]); render(); } });
      node.querySelector(".qe-del").addEventListener("click", function () { if (core) return; sync(); questions.splice(i, 1); render(); });
      list.appendChild(node);
    });
    refresh();
  }
  function refresh() {
    sync();
    var nos = numbers();
    list.querySelectorAll(".qe-q").forEach(function (node, i) {
      var q = questions[i];
      node.querySelector(".qe-index").textContent = nos[i];
      if (depOf(q)) node.querySelector(".qe-cond-text").textContent = condText(q, nos);
      node.querySelectorAll(".qe-choice").forEach(function (row, k) {
        var o = q.options[k], v = row.querySelector(".qe-label").value.trim();
        var f = followers(q, o, nos);
        row.querySelector(".qe-follow").textContent = f.length ? "→ " + f.join("・") + " を出す" : "";
        row.querySelector(".qe-orig").textContent = !v ? "空のときは「" + o + "」と出します" : (v !== o ? "集計では「" + o + "」として数えます" : "");
      });
    });
  }
  function toggleType(node, type) {
    node.querySelector(".qe-options").classList.toggle("d-none", type !== "choice");
    node.querySelector(".qe-placeholder").classList.toggle("d-none", type === "choice");
  }
  function sync() {
    list.querySelectorAll(".qe-q").forEach(function (node, i) {
      var q = questions[i];
      q.text = node.querySelector(".qe-text").value.trim();
      q.type = node.querySelector(".qe-type").value;
      var req = node.querySelector(".qe-required");
      if (req) q.required = req.checked;
      var labels = node.querySelectorAll(".qe-label");
      if (labels.length) q.labels = Array.prototype.map.call(labels, function (el) { return el.value.trim(); });
      else q.options = node.querySelector(".qe-opts").value.split("\n").map(function (t) { return t.trim(); }).filter(Boolean);
      q.placeholder = node.querySelector(".qe-ph").value.trim();
    });
  }
  function note(text, ok) { if (!msg) return; msg.textContent = text; msg.className = "small " + (ok ? "text-success" : "text-danger"); }
  function on(id, fn) { var el = document.getElementById(id); if (el) el.addEventListener("click", fn); }

  on("qe-add", function () {
    sync(); questions.push({ key: "", type: "choice", text: "", options: ["そう思う", "どちらともいえない", "そう思わない"], required: true }); render();
    var last = list.lastElementChild; if (last) { last.querySelector(".qe-text").focus(); last.scrollIntoView({ behavior: "smooth", block: "center" }); }
  });
  async function load(which, label) {
    var j = {};
    try {
      var r = await fetch("{{ url_for('monthly.survey_admin_questions') }}?period=" + encodeURIComponent(which), { headers: { Accept: "application/json" } });
      j = await r.json();
    } catch (e) { j = { message: "読み込めませんでした。通信状態やログインを確かめてください" }; }
    if (!j.questions) { note(j.message || "読み込めませんでした", false); return; }
    questions = j.questions; render(); note(label + "を読み込みました。保存ボタンで確定します。", true);
  }
  on("qe-copy-prev", function () { load("{{ prev_period }}", "前月の設問"); });
  on("qe-reset", function () { if (confirm("基本設問に戻しますか？追加した設問と、選択肢の表現の変更は消えます（保存するまで確定しません）。")) load("default", "基本設問"); });
  on("qe-save", async function () {
    sync();
    var btn = this; btn.disabled = true; note("保存中…", true);
    try {
      var j = await sendJson("{{ url_for('monthly.survey_admin_save') }}", { period: "{{ period }}", questions: questions, is_active: active ? active.checked : true });
      note(j.message || (j.success ? "保存しました" : "保存できませんでした"), !!j.success);
      if (j.success) setTimeout(function () { window.location.reload(); }, 600);
    } catch (e) { note("保存できませんでした。通信状態を確認してください。", false); }
    btn.disabled = false;
  });
  if (LOCKED && active) active.addEventListener("change", async function () {
    var want = active.checked;
    try {
      var j = await sendJson("{{ url_for('monthly.survey_admin_active') }}", { period: "{{ period }}", is_active: want });
      note(j.message || (j.success ? "保存しました" : "保存できませんでした"), !!j.success);
      if (!j.success) active.checked = !want;
    } catch (e) { active.checked = !want; note("保存できませんでした。通信状態を確認してください。", false); }
  });
  render();
})();
</script>
{% endblock %}
''',
    'monthly/done.html': r'''{% extends "base.html" %}
{% block title %}回答ありがとうございました{% endblock %}
{% block content %}
<div class="mq-wrap">
  <div class="card mq-card mq-done" data-celebrate><div class="card-body text-center">
    <div class="mq-check"><i class="bi bi-check-lg"></i></div>
    <h2 class="h4 mb-1">回答を受け付けました</h2>
    <p class="text-muted mb-3">{{ period_label }}のアンケートにご協力ありがとうございました。</p>
    {% if wants_tasks %}
    <div class="mq-next">
      <div class="mq-next-title">次は、なくしたい業務の「流れ」を AI と整理してみませんか</div>
      <div class="mq-next-tasks">{% for n in wants_tasks %}<span>{{ n }}</span>{% endfor %}</div>
      <p class="small text-muted mb-3">基本情報と業務名はアンケートの答えから入力済みです。AI の短い質問に答えると流れ図ができ、自動化したい業務として登録できます（1件 2〜3分）。</p>
      <a class="btn btn-primary btn-lg" href="{{ url_for('survey.start', emp=row.emp_id, src='monthly', m=row.id) }}"><i class="bi bi-diagram-3"></i> 自動化したい業務を登録する</a>
    </div>
    {% endif %}
  </div></div>
  <p class="text-center small mt-3"><a href="{{ url_for('board.index') }}">{{ C.tab('board') }}へ</a></p>
</div>
{% endblock %}
''',
    'monthly/form.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('monthly') }} {{ period_label }}{% endblock %}
{% block content %}
<div class="mq-wrap">
  <div class="mq-head">
    <span class="mq-badge">{{ period_label }}</span>
    <h1 class="mq-title">今月のアンケート</h1>
    <p class="mq-sub">所要時間は４分です。回答は改善推進のためだけに使い評価には使いません。</p>
  </div>

  {% if not survey.is_active %}
  <div class="card mq-card"><div class="card-body text-center text-muted py-5">この月度のアンケートは準備中です。</div></div>
  {% else %}
  <form id="mq-form" class="card mq-card {% if existing %}mq-only-id{% endif %}" method="post" action="{{ url_for('monthly.submit') }}" novalidate>
    <div class="card-body">
      <input type="hidden" name="period" value="{{ period }}">
      <div class="mq-identity">
        <div class="row g-2">
          <div class="col-sm-6">
            <label class="form-label" for="emp_id">ユーザーID</label>
            <input type="text" name="emp_id" id="emp_id" class="form-control" value="{{ emp_id }}" autocomplete="off" required>
          </div>
          <div class="col-sm-6">
            <label class="form-label" for="workplace_id">Gr・役割</label>
            <select name="workplace_id" id="workplace_id" class="form-select" required>
              <option value="">選択</option>
              {% for w in workplaces %}<option value="{{ w.id }}">{{ w.name }}</option>{% endfor %}
            </select>
          </div>
          <div class="col-sm-6">
            <label class="form-label" for="work_pattern">勤務形態</label>
            <select name="work_pattern" id="work_pattern" class="form-select" required>
              <option value="">選択</option>
              {% for w in C.WORK_PATTERNS %}<option value="{{ w }}">{{ w }}</option>{% endfor %}
            </select>
          </div>
          <div class="col-sm-6 d-none" id="shift-team-col">
            <label class="form-label" for="shift_team">班</label>
            <select name="shift_team" id="shift_team" class="form-select">
              <option value="">選択</option>
              {% for t in C.SHIFT_TEAMS %}<option value="{{ t }}">{{ t }}</option>{% endfor %}
            </select>
          </div>
        </div>
        <div id="emp-msg" class="form-text"></div>
        <div id="emp-prefill" class="form-text mq-prefill-note"></div>
      </div>

      {% set qnos = C.question_numbers(questions) %}
      {% for q in questions %}
      {% set is_sub = q.depends and not q.depends.main %}
      {% set label = qnos[q.key] %}
      <div class="mq-q{% if is_sub %} mq-sub{% endif %}{% if q.depends %} d-none{% endif %}" data-key="{{ q.key }}" data-type="{{ q.type }}" data-required="{{ 1 if q.required else 0 }}"{% if q.depends %} data-dep-key="{{ q.depends.key }}" data-dep-show='{{ (q.depends.show_if or [])|tojson }}' data-dep-required="{{ 1 if q.depends.required else 0 }}"{% endif %}>
        <div class="mq-q-head">
          <span class="mq-no">{{ label }}</span>
          <span class="mq-text">{{ q.text }}</span>
          {% if q.depends %}<span class="mq-required d-none" data-badge="req">必須</span><span class="mq-optional d-none" data-badge="opt">任意</span>{% elif not q.required %}<span class="mq-optional">任意</span>{% endif %}
        </div>
        {% if q.type == 'choice' %}
        <div class="mq-options">
          {% set lbls = C.option_labels(q) %}
          {% for opt in q.options %}
          <label class="mq-option"><input type="radio" name="ans-{{ q.key }}" value="{{ opt }}"><span>{{ lbls[loop.index0] }}</span></label>
          {% endfor %}
        </div>
        {% elif q.type == 'list' %}
        {% set copy_from = C.MONTHLY_COPY_FROM.get(q.key) %}
        <div class="mq-list-input" data-list-key="{{ q.key }}">
          <div class="mq-list-row"><input type="text" name="ans-{{ q.key }}" class="form-control" data-list-item maxlength="100" placeholder="{{ q.placeholder or '' }}"><button type="button" class="mq-list-del" aria-label="この行を消す">×</button></div>
          <div class="mq-list-row"><input type="text" name="ans-{{ q.key }}" class="form-control" data-list-item maxlength="100" placeholder="2つ目（あれば）"><button type="button" class="mq-list-del" aria-label="この行を消す">×</button></div>
          <div class="mq-list-actions">
            <button type="button" class="btn btn-sm btn-outline-primary mq-list-add"><i class="bi bi-plus-lg"></i> {{ '業務を追加' if q.key in ('task_names', 'wants_tasks') else 'もう1つ追加' }}</button>
            {% if copy_from and qnos.get(copy_from) %}<button type="button" class="btn btn-sm btn-outline-secondary mq-list-copy" data-from="{{ copy_from }}"><i class="bi bi-arrow-down-short"></i> {{ qnos[copy_from] }} で答えた業務名を転記</button>{% endif %}
          </div>
        </div>
        {% else %}
        <textarea name="ans-{{ q.key }}" class="form-control" rows="2" placeholder="{{ q.placeholder or '' }}"></textarea>
        {% endif %}
        <div class="mq-err small text-danger"></div>
      </div>
      {% endfor %}

      <div class="mq-q">
        <div class="mq-q-head"><span class="mq-no"><i class="bi bi-chat-left-text"></i></span><span class="mq-text">ご意見・気づいたこと</span><span class="mq-optional">任意</span></div>
        <textarea name="comment" class="form-control" rows="3" maxlength="500" placeholder="困っていること、やってみたいこと、何でも"></textarea>
      </div>

      <div id="mq-error" class="alert alert-danger py-2 small d-none"></div>
      <button class="btn btn-primary btn-lg w-100" id="mq-submit">回答を送信する</button>
    </div>
  </form>

  <div class="card mq-card mq-done {% if not existing %}d-none{% endif %}" id="mq-answered"><div class="card-body text-center">
    <div class="mq-check"><i class="bi bi-check-lg"></i></div>
    <h2 class="h4 mb-1">回答済み</h2>
    <p class="text-muted mb-0">{{ period_label }}のアンケートはすでに回答いただいています。ご協力ありがとうございました。</p>
  </div></div>

  <div class="card mq-card mq-done d-none" id="mq-success"><div class="card-body text-center">
    <div class="mq-check"><i class="bi bi-check-lg"></i></div>
    <h2 class="h4 mb-1">回答を受け付けました</h2>
    <p class="text-muted" id="mq-success-msg"></p>
    <div class="mq-next d-none" id="mq-next">
      <div class="mq-next-title">次は、なくしたい業務の「流れ」を AI と整理してみませんか</div>
      <div class="mq-next-tasks" id="mq-next-tasks"></div>
      <p class="small text-muted mb-3">基本情報と業務名はアンケートの答えから入力済みです。AI の短い質問に答えると流れ図ができ、自動化したい業務として登録できます（1件 2〜3分）。</p>
      <a class="btn btn-primary btn-lg" id="mq-register"><i class="bi bi-diagram-3"></i> 自動化したい業務を登録する</a>
    </div>
  </div></div>
  {% endif %}
</div>
{% endblock %}
{% block scripts %}
{% if survey.is_active %}
<script>
(function () {
  var form = document.getElementById("mq-form");
  var answered = document.getElementById("mq-answered");
  var empInput = document.getElementById("emp_id");
  var wpSelect = document.getElementById("workplace_id");
  var patSelect = document.getElementById("work_pattern");
  var teamSelect = document.getElementById("shift_team"), teamCol = document.getElementById("shift-team-col"), SHIFT = {{ C.SHIFT_PATTERN|tojson }};
  function syncTeam() {
    var on = patSelect.value === SHIFT;
    teamCol.classList.toggle("d-none", !on);
    if (!on) teamSelect.value = "";
  }
  patSelect.addEventListener("change", syncTeam);
  var msg = document.getElementById("emp-msg");
  var prefillNote = document.getElementById("emp-prefill");
  var lookupTimer = null, empFound = null, prefilledFor = "";
  var PREFILL_NOTE = {{ C.PREFILL_NOTE|tojson }};
  function clearPrefill() {
    if (prefilledFor) { wpSelect.value = ""; patSelect.value = ""; teamSelect.value = ""; syncTeam(); }
    prefilledFor = "";
    prefillNote.textContent = "";
  }
  function applyPrefill(key, prefill) {
    if (prefilledFor && prefilledFor !== key) clearPrefill();
    if (!prefill || (prefilledFor !== key && (wpSelect.value || patSelect.value))) return;
    if (prefill.workplace_id) wpSelect.value = String(prefill.workplace_id);
    if (prefill.work_pattern) patSelect.value = prefill.work_pattern;
    syncTeam();
    if (prefill.shift_team) teamSelect.value = prefill.shift_team;
    prefilledFor = key;
    prefillNote.textContent = PREFILL_NOTE;
  }
  [wpSelect, patSelect, teamSelect].forEach(function (s) { s.addEventListener("change", function () { prefilledFor = ""; prefillNote.textContent = ""; }); });
  var NOT_FOUND = {{ C.EMP_NOT_FOUND|tojson }}, empProblem = NOT_FOUND;
  function setMsg(text, state) { msg.textContent = text || ""; msg.classList.toggle("mq-emp-ok", state === "ok"); msg.classList.toggle("mq-emp-ng", state === "ng"); }
  async function lookupEmp() {
    var id = empInput.value.trim();
    empFound = null;
    if (!id) { setMsg(""); answered.classList.add("d-none"); form.classList.remove("mq-only-id"); clearPrefill(); updateReady(); return; }
    var j = {};
    try {
      var r = await fetch("{{ url_for('monthly.api_employee', emp_id='') }}" + encodeURIComponent(id) + "?period={{ period }}", { headers: { Accept: "application/json" } });
      j = r.ok ? await r.json() : {};
    } catch (e) { j = { message: "ユーザーIDを確認できませんでした。通信状態を確認してください" }; }
    if (empInput.value.trim() !== id) return;
    if (j.answered && !j.excluded) {
      setMsg("");
      clearPrefill();
      form.classList.add("mq-only-id");
      answered.classList.remove("d-none");
      return;
    }
    answered.classList.add("d-none");
    form.classList.remove("d-none", "mq-only-id");
    empFound = !!j.found && !j.excluded;
    if (empFound) {
      setMsg("ユーザーIDを確認しました", "ok");
      applyPrefill((j.emp_id || id).toLowerCase(), j.prefill);
    } else {
      empProblem = j.excluded ? (j.message || {{ C.EMP_EXCLUDED|tojson }}) : (j.message || NOT_FOUND);
      setMsg(empProblem, "ng");
      clearPrefill();
    }
    updateReady();
  }
  function answerOf(q) {
    if (q.dataset.type === "choice") { var c = q.querySelector("input:checked"); return c ? c.value : ""; }
    if (q.dataset.type === "list") return listValues(q).join("\n");
    var t = q.querySelector("textarea");
    return t ? t.value.trim() : "";
  }
  function updateReady() {
    var items = [!!(empInput.value.trim() && empFound !== false && wpSelect.value && patSelect.value && (patSelect.value !== SHIFT || teamSelect.value))];
    form.querySelectorAll(".mq-q[data-key]").forEach(function (q) {
      if (!q.classList.contains("d-none") && q.dataset.required === "1") items.push(!!answerOf(q));
    });
    form.classList.toggle("mq-ready", items.every(Boolean));
  }
  function applyDeps() {
    form.querySelectorAll(".mq-q[data-dep-key]").forEach(function (q) {
      var parent = form.querySelector('.mq-q[data-key="' + q.dataset.depKey + '"] input:checked');
      var val = parent ? parent.value : "";
      var shown = JSON.parse(q.dataset.depShow || "[]").indexOf(val) >= 0;
      var required = shown && q.dataset.depRequired === "1";
      q.classList.toggle("d-none", !shown);
      q.dataset.required = required ? "1" : "0";
      if (!shown) {
        q.querySelectorAll('textarea, input[type="text"]').forEach(function (t) { t.value = ""; });
        q.querySelectorAll('input[type="radio"]').forEach(function (i) { i.checked = false; });
      }
      var req = q.querySelector('[data-badge="req"]'), opt = q.querySelector('[data-badge="opt"]');
      if (req) req.classList.toggle("d-none", !required);
      if (opt) opt.classList.toggle("d-none", required || !shown);
      var err = q.querySelector(".mq-err");
      if (err && !shown) err.textContent = "";
    });
  }
  form.addEventListener("change", function (e) { if (e.target.matches('input[type="radio"]')) applyDeps(); updateReady(); });
  form.addEventListener("input", function () { updateReady(); });
  function listBox(el) { return el.closest(".mq-list-input"); }
  function listValues(box) { return Array.prototype.map.call(box.querySelectorAll("[data-list-item]"), function (i) { return i.value.trim(); }).filter(Boolean); }
  function addListRow(box, value) {
    var first = box.querySelector("[data-list-item]");
    var row = uiEl("div", "mq-list-row");
    var inp = uiEl("input", "form-control");
    inp.type = "text"; inp.name = first.name; inp.maxLength = 100;
    inp.setAttribute("data-list-item", "");
    inp.placeholder = (box.querySelectorAll("[data-list-item]").length + 1) + "つ目（あれば）";
    if (value) inp.value = value;
    var del = uiEl("button", "mq-list-del", "×");
    del.type = "button"; del.setAttribute("aria-label", "この行を消す");
    row.appendChild(inp); row.appendChild(del);
    box.insertBefore(row, box.querySelector(".mq-list-actions"));
    return inp;
  }
  form.addEventListener("click", function (e) {
    var add = e.target.closest(".mq-list-add");
    if (add) { addListRow(listBox(add)).focus(); return; }
    var del = e.target.closest(".mq-list-del");
    if (del) {
      var box = listBox(del), row = del.closest(".mq-list-row");
      if (box.querySelectorAll(".mq-list-row").length > 1) row.remove(); else row.querySelector("[data-list-item]").value = "";
      return;
    }
    var copy = e.target.closest(".mq-list-copy");
    if (copy) {
      var target = listBox(copy);
      var source = form.querySelector('.mq-list-input[data-list-key="' + copy.dataset.from + '"]');
      var names = source ? listValues(source) : [];
      var err = target.closest(".mq-q").querySelector(".mq-err");
      if (!names.length) { err.textContent = "先に上の設問に業務名を入れてください"; return; }
      err.textContent = "";
      var have = listValues(target);
      names.forEach(function (n) {
        if (have.indexOf(n) >= 0) return;
        var empty = Array.prototype.filter.call(target.querySelectorAll("[data-list-item]"), function (i) { return !i.value.trim(); })[0];
        if (empty) empty.value = n; else addListRow(target, n);
        have.push(n);
      });
    }
  });
  form.addEventListener("keydown", function (e) {
    if (e.key !== "Enter" || e.isComposing || !e.target.matches("[data-list-item]")) return;
    e.preventDefault();
    var box = listBox(e.target);
    var items = Array.prototype.slice.call(box.querySelectorAll("[data-list-item]"));
    var next = items[items.indexOf(e.target) + 1];
    if (next) next.focus(); else addListRow(box).focus();
  });
  applyDeps();
  updateReady();
  empInput.addEventListener("input", function () { clearTimeout(lookupTimer); lookupTimer = setTimeout(lookupEmp, 500); });
  empInput.addEventListener("change", lookupEmp);
  {% if emp_id and not existing %}lookupEmp();{% endif %}
  var submitBtn = document.getElementById("mq-submit");
  var errBox = document.getElementById("mq-error");
  form.addEventListener("submit", async function (e) {
    e.preventDefault();
    errBox.classList.add("d-none");
    var answers = {}, firstMissing = null;
    form.querySelectorAll(".mq-q[data-key]").forEach(function (q) {
      var key = q.dataset.key;
      if (q.classList.contains("d-none")) { answers[key] = ""; return; }
      var val = answerOf(q);
      var err = q.querySelector(".mq-err"); err.textContent = "";
      if (q.dataset.required === "1" && !val) { err.textContent = q.dataset.type === "choice" ? "選択してください" : "入力してください"; if (!firstMissing) firstMissing = q; }
      answers[key] = val;
    });
    var missing = !form.emp_id.value.trim() ? "ユーザーIDを入力してください" : empFound === false ? empProblem : !form.workplace_id.value ? "Gr・役割を選んでください" : !form.work_pattern.value ? "勤務形態を選んでください" : (form.work_pattern.value === SHIFT && !form.shift_team.value) ? "班を選んでください" : "";
    if (missing) {
      errBox.textContent = missing; errBox.classList.remove("d-none");
      document.querySelector(".mq-identity").scrollIntoView({ behavior: "smooth", block: "center" });
      return;
    }
    if (firstMissing) { firstMissing.scrollIntoView({ behavior: "smooth", block: "center" }); return; }
    var payload = { period: form.period.value, emp_id: form.emp_id.value.trim(), workplace_id: form.workplace_id.value, work_pattern: form.work_pattern.value, shift_team: form.shift_team.value, answers: answers, comment: form.comment.value.trim() };
    submitBtn.disabled = true; submitBtn.textContent = "送信中…";
    try {
      var j = await sendJson(form.action, payload);
      if (j.success) {
        form.classList.add("d-none");
        document.getElementById("mq-success-msg").textContent = j.message;
        if (j.wants) {
          document.getElementById("mq-register").href = j.register_url;
          var tl = document.getElementById("mq-next-tasks");
          tl.innerHTML = "";
          (j.wants_tasks || []).forEach(function (n) { tl.appendChild(uiEl("span", null, n)); });
          document.getElementById("mq-next").classList.remove("d-none");
        }
        document.getElementById("mq-success").classList.remove("d-none");
        window.scrollTo({ top: 0, behavior: "smooth" });
        if (window.uiCelebrate) window.uiCelebrate();
      } else {
        errBox.textContent = j.message || "送信できませんでした"; errBox.classList.remove("d-none");
        if (j.errors && j.errors.emp_id) { empFound = false; empProblem = j.errors.emp_id; setMsg(empProblem, "ng"); updateReady(); }
        if (j.errors) Object.keys(j.errors).forEach(function (k) { var el = form.querySelector('.mq-q[data-key="' + k + '"] .mq-err'); if (el) el.textContent = j.errors[k]; });
        submitBtn.disabled = false; submitBtn.textContent = "回答を送信する";
      }
    } catch (err) {
      errBox.textContent = "送信できませんでした。通信状態を確認してください。"; errBox.classList.remove("d-none");
      submitBtn.disabled = false; submitBtn.textContent = "回答を送信する";
    }
  });
})();
</script>
{% endif %}
{% endblock %}
''',
    'export/index.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('export') }}{% endblock %}
{% block content %}
<div class="d-flex flex-wrap justify-content-between align-items-end gap-2 mb-3">
  <div>
    <h2 class="mb-1">{{ C.tab('export') }}{{ C.tip("このアプリのデータを CSV で出力します。画面の絞り込みに関係なく、いま入っている全件を出します（デモデータを投入しているときはデモデータも含みます）。文字コードは UTF-8（BOM 付き）で、Excel でそのまま開けます。\nファイル名は「データの名前_出力した日.csv」です。ZIP には下の表の CSV がすべて入ります。") }}</h2>
  </div>
  <a class="btn btn-primary btn-sm text-nowrap" href="{{ url_for('export.download_all') }}"><i class="bi bi-file-earmark-zip"></i> すべてまとめて出力（ZIP）</a>
</div>
<div class="card"><div class="card-body">
  <table class="table align-middle mb-0 export-table">
    <thead><tr><th>データ</th><th class="text-end">件数</th><th></th></tr></thead>
    <tbody>
    {% for x in items %}
    <tr>
      <td class="fw-semibold">{{ x.title }}{{ C.tip(x.desc) }}</td>
      <td class="text-end text-nowrap">{{ x.count }} 行</td>
      <td class="text-end"><a class="btn btn-outline-secondary btn-sm text-nowrap" href="{{ url_for('export.download', key=x.key) }}"><i class="bi bi-download"></i> CSV</a></td>
    </tr>
    {% endfor %}
    </tbody>
  </table>
</div></div>
{% endblock %}
''',
    'monthly/results.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('results') }}{% endblock %}
{% from "stats/_macros.html" import num, delta, card, chart_card with context %}
{% macro val(v, m) -%}{{ num(v, m.digits) }}{% if v is not none and m.unit != '人' %}{{ m.unit }}{% endif %}{%- endmacro %}
{% macro kpi(m, cur, prev, note) -%}
{% call card('', '', m.label, num(cur, m.digits), m.unit, m.tip, 'col-6 col-md-4 col-xl-2') %}{{ delta(cur, prev, 'pt' if m.unit == '%' else m.unit, m.better, m.digits) }}{% if cur is not none and prev is not none %} <span class="text-muted">{{ note }}</span>{% endif %}{% endcall %}
{%- endmacro %}
{% macro task_section(t, tip) -%}
<h2 class="section-title">挙げられた業務{{ C.tip(tip) }}<span class="section-sub">{{ t.total }} 件{% if t.total > t.rows|length %}（上位 {{ t.rows|length }} 件）{% endif %}・自動化したい業務として登録済み {{ t.registered }} 件</span></h2>
<div class="card mb-2"><div class="card-body"><div class="table-responsive">
<table class="table table-sm align-middle mb-0">
  <thead><tr><th>業務名</th><th class="text-end">挙げた人{{ C.tip("行っている業務・なくしたい業務のどちらかに書いた人の数") }}</th><th class="text-end">なくしたい人</th><th class="text-end">挙げた月数</th><th>主な Gr・役割</th><th>登録の有無{{ C.tip("同じ名前（業務マップでまとめた別名を含む）の業務が、「自動化したい業務を登録」で登録されているか") }}</th></tr></thead>
  <tbody>
  {% for x in t.rows %}
  <tr><td>{{ x.name }}</td><td class="text-end">{{ x.people }}</td><td class="text-end">{{ x.wants or '－' }}</td><td class="text-end">{{ x.months }}</td><td class="small">{{ x.wps }}</td><td>{% if x.registered %}<span class="badge text-bg-success">登録済み</span>{% else %}<span class="text-muted small">未登録</span>{% endif %}</td></tr>
  {% else %}
  <tr><td colspan="6" class="text-muted">挙げられた業務はありません</td></tr>
  {% endfor %}
  </tbody>
</table>
</div></div></div>
{%- endmacro %}
{% macro moves(t) -%}
<div class="table-responsive">
<table class="table table-sm align-middle mb-0 sa-move">
  <thead><tr><th class="small text-muted">前 ＼ この月</th>{% for x in t.labels %}<th class="text-end">{{ x }}</th>{% endfor %}</tr></thead>
  <tbody>
  {% for row in t.rows %}{% set i = loop.index0 %}
  <tr><th>{{ t.labels[i] }}</th>{% for n in row %}<td class="text-end{% if loop.index0 == i %} is-same{% endif %}">{{ n or '' }}</td>{% endfor %}</tr>
  {% endfor %}
  </tbody>
</table>
</div>
{%- endmacro %}
{% block content %}
<div class="d-flex flex-wrap justify-content-between align-items-end gap-2 mb-2">
  <h2 class="mb-0">{{ C.tab('results') }}{{ C.tip("月次アンケートの回答を、時系列分析（期間を選んで推移を見る）と月別分析（1つの月度を詳しく見る）で分析します。") }}</h2>
  <a class="btn btn-outline-primary btn-sm" href="{{ url_for('monthly.survey_admin', period=selected if view == 'month' else None) }}">設問を編集</a>
</div>
<ul class="nav nav-tabs sa-tabs mb-3">
  <li class="nav-item"><a class="nav-link{% if view == 'trend' %} active{% endif %}" href="{{ url_for('monthly.results', view='trend') }}">時系列分析</a></li>
  <li class="nav-item"><a class="nav-link{% if view == 'month' %} active{% endif %}" href="{{ url_for('monthly.results', view='month') }}">月別分析</a></li>
</ul>

{% if view == 'trend' %}
{% if not periods %}
<div class="alert alert-light border">回答はまだありません。</div>
{% else %}
{% set ms = data.months %}
<form method="get" class="card mb-3"><div class="card-body py-2 d-flex flex-wrap align-items-end gap-2">
  <input type="hidden" name="view" value="trend">
  <div>
    <label class="form-label small mb-0" for="sa-from">期間</label>
    <div class="d-flex align-items-center gap-1">
      <select id="sa-from" name="from" class="form-select form-select-sm w-auto">{% for p in periods %}<option value="{{ p }}"{% if p == start %} selected{% endif %}>{{ C.period_label(p) }}</option>{% endfor %}</select>
      <span>〜</span>
      <select name="to" class="form-select form-select-sm w-auto" aria-label="期間の終わり">{% for p in periods %}<option value="{{ p }}"{% if p == to %} selected{% endif %}>{{ C.period_label(p) }}</option>{% endfor %}</select>
    </div>
  </div>
  <button class="btn btn-sm btn-primary">表示</button>
  <div class="d-flex flex-wrap gap-1">{% for label, f in ranges %}<a class="btn btn-sm {% if f == start and to == periods[-1] %}btn-primary{% else %}btn-outline-secondary{% endif %}" href="{{ url_for('monthly.results') }}?view=trend&amp;from={{ f }}&amp;to={{ periods[-1] }}">{{ label }}</a>{% endfor %}</div>
</div></form>

{% if not ms %}
<div class="alert alert-light border">この期間の回答はありません。</div>
{% else %}
{% set first, last = ms[0], ms[-1] %}
<div class="row g-3 mb-2">
  {% for key in C.SURVEY_KPI_KEYS %}{% set m = C.SURVEY_METRIC[key] %}{{ kpi(m, last[key], first[key] if ms|length > 1 else none, first.label ~ 'から') }}{% endfor %}
</div>

<h2 class="section-title">回答の状況{{ C.tip("回答者数・回答率と、回答の続き具合（はじめて回答した人、前の月度にも回答した人、前の月度は回答したがその月度は回答しなかった人）") }}</h2>
<div class="row g-3 mb-2">
  {% call chart_card('sa-resp', 'col-lg-6') %}回答者数と回答率{% endcall %}
  {% call chart_card('sa-continuity', 'col-lg-6') %}回答の続き具合{% endcall %}
</div>

<h2 class="section-title">PCの定型・定期業務の量と変化{{ C.tip("推計 月間時間（勤務形態で積み上げ）と1人あたりの時間。右は、前の月度とその月度の両方に答えた人の1シフトあたりの時間を、本人どうしで比べた増減") }}</h2>
<div class="row g-3 mb-2">
  {% call chart_card('sa-hours', 'col-lg-6') %}推計 月間時間と1人あたり{% endcall %}
  {% call chart_card('sa-change', 'col-lg-6') %}本人どうしで比べた時間の増減（人）{% endcall %}
</div>

<h2 class="section-title">割合の推移{{ C.tip("PCの定型・定期業務あり率、先月比（減った・増えた）、自動化したい率、進め方の割合") }}</h2>
<div class="card mb-2"><div class="card-body">
  <div class="chart-box" style="height: 300px"><canvas id="sa-rates"></canvas></div>
</div></div>

<h2 class="section-title">月度ごとの指標{{ C.tip("見出しの ⓘ に計算のしかた。月度を押すと月別分析を開きます") }}</h2>
<div class="card mb-2"><div class="card-body"><div class="table-responsive">
<table class="table table-sm align-middle mb-0 sa-table">
  <thead><tr><th>月度</th>{% for m in metrics %}<th class="text-end">{{ m.label }}{{ C.tip(m.tip) }}</th>{% endfor %}<th class="text-end">はじめて</th><th class="text-end">続けて</th><th class="text-end">やめた</th><th class="text-end">減った理由</th><th class="text-end">増えた業務</th><th class="text-end">コメント</th></tr></thead>
  <tbody>
  {% for r in ms|reverse %}
  <tr>
    <td><a href="{{ url_for('monthly.results', view='month', period=r.period) }}">{{ r.label }}</a></td>
    {% for m in metrics %}<td class="text-end">{{ val(r[m.key], m) }}{% if m.key == 'n' and r.member_answered != r.n %}<div class="small text-muted">うち対象者 {{ r.member_answered }}</div>{% endif %}{% if m.key == 'response_rate' and r.members %}<div class="small text-muted">{{ r.member_answered }}／{{ r.members }}</div>{% endif %}</td>{% endfor %}
    <td class="text-end">{{ r.first_time }}</td><td class="text-end">{{ r.continued }}</td><td class="text-end">{{ r.stopped }}</td>
    <td class="text-end">{{ r.reason_count }}</td><td class="text-end">{{ r.new_count }}</td><td class="text-end">{{ r.comment_count }}</td>
  </tr>
  {% endfor %}
  </tbody>
</table>
</div></div></div>

<h2 class="section-title">属性別の推移{{ C.tip("Gr・役割、勤務形態・班ごとに、選んだ指標を月度ごとに並べます（色が濃いほど値が大きい）。回答率は人財一覧の Gr・役割・勤務形態・班で、ほかの指標はその月の回答で選んだもので数えます。交代勤務の人は「交代勤務」と班の両方の行に入ります") }}</h2>
<div class="card mb-2"><div class="card-body">
  <div class="d-flex flex-wrap gap-2 mb-2">
    <select class="form-select form-select-sm w-auto" id="sa-matrix-dim" aria-label="区分">{% for k, label in C.SURVEY_DIMS %}<option value="{{ k }}">{{ label }}</option>{% endfor %}</select>
    <select class="form-select form-select-sm w-auto" id="sa-matrix-metric" aria-label="指標">{% for m in metrics %}<option value="{{ m.key }}"{% if m.key == 'has_rate' %} selected{% endif %}>{{ m.label }}</option>{% endfor %}</select>
  </div>
  <div class="table-responsive"><table class="table table-sm align-middle mb-0 sa-matrix" id="sa-matrix"></table></div>
</div></div>

{{ task_section(data.tasks, "期間中の回答で、行っている業務・なくしたい業務として挙げられた名前。挙げた人の多い順") }}

<h2 class="section-title">設問ごとの推移{{ C.tip("選択式の設問ごとに、選択肢の割合（%）が月度ごとにどう動いたか。追加した設問も出します") }}</h2>
<div class="row g-3 mb-2">
  {% for t in data.questions %}
  <div class="col-lg-6"><div class="card h-100"><div class="card-body">
    <h5 class="card-title mb-0">{{ t.q.text }}{% if t.note %}{{ C.tip(t.note) }}{% endif %}</h5>
    <div class="small text-muted mb-2">{{ t.label or '追加した設問' }}</div>
    <div class="chart-box" style="height: 200px"><canvas id="chart-q-{{ t.key }}"></canvas></div>
    <div class="table-responsive mt-2"><table class="table table-sm trend-table mb-0">
      <thead><tr><th></th>{% for l in t.labels %}<th class="text-end">{{ l|replace('年', '/')|replace('月度', '') }}</th>{% endfor %}</tr></thead>
      <tbody>
      {% for x in t.series %}<tr><td>{{ x.option }}</td>{% for v in x.percents %}<td class="text-end">{{ v }}%</td>{% endfor %}</tr>{% endfor %}
      <tr class="text-muted"><td>回答数</td>{% for n in t.n %}<td class="text-end">{{ n }}</td>{% endfor %}</tr>
      </tbody>
    </table></div>
  </div></div></div>
  {% endfor %}
</div>
{% endif %}
{% endif %}

{% else %}
<form method="get" class="d-flex flex-wrap align-items-center gap-2 mb-3">
  <input type="hidden" name="view" value="month">
  {% if older %}<a class="btn btn-sm btn-outline-secondary" href="{{ url_for('monthly.results', view='month', period=older) }}">‹ 前の月度</a>{% endif %}
  <select name="period" class="form-select form-select-sm w-auto" onchange="this.form.submit()" aria-label="月度">{% for p in month_periods %}<option value="{{ p }}"{% if p == selected %} selected{% endif %}>{{ C.period_label(p) }}</option>{% endfor %}{% if selected not in month_periods %}<option value="{{ selected }}" selected>{{ selected_label }}</option>{% endif %}</select>
  {% if newer %}<a class="btn btn-sm btn-outline-secondary" href="{{ url_for('monthly.results', view='month', period=newer) }}">次の月度 ›</a>{% endif %}
</form>
{% set now, before = month.now, month.before %}
<div class="row g-3 mb-2">
  {% for m in metrics %}{{ kpi(m, now[m.key], before[m.key] if before else none, month.prev_label ~ 'と比べて') }}{% endfor %}
</div>
<p class="small text-muted mb-2">回答 {{ now.n }} 人{% if now.member_answered != now.n %}（うち対象者 {{ now.member_answered }} 人）{% endif %}{% if now.members %}・対象者 {{ now.members }} 人{% endif %}</p>

{% if now.n %}
<h2 class="section-title">回答の状況{{ C.tip("対象者のうち回答した人の割合（Gr・役割は人財一覧のもの）と、その月の回答で選んだ Gr・役割ごとの推計 月間時間") }}</h2>
<div class="row g-3 mb-2">
  {% call chart_card('sa-m-rate', 'col-lg-6', (70 + 30 * month.groups.wp.rows|length) ~ 'px') %}Gr・役割別の回答率{% endcall %}
  {% call chart_card('sa-m-hours', 'col-lg-6', (70 + 30 * month.groups.wp.rows|length) ~ 'px') %}Gr・役割別の推計 月間時間{% endcall %}
</div>

<h2 class="section-title">属性別の比較{{ C.tip("Gr・役割、勤務形態・班ごとの指標。対象者と回答率は人財一覧の Gr・役割・勤務形態・班で、ほかはその月の回答で選んだもので数えます。交代勤務の人は「交代勤務」と班の両方の行に入ります") }}</h2>
{% for dim, label in C.SURVEY_DIMS %}{% set grp = month.groups[dim] %}
<div class="card mb-2"><div class="card-body">
  <h5 class="card-title">{{ label }}</h5>
  <div class="table-responsive"><table class="table table-sm align-middle mb-0 sa-table">
    <thead><tr><th>{{ label }}</th><th class="text-end">対象者</th>{% for m in metrics %}<th class="text-end">{{ m.label }}{{ C.tip(m.tip) }}</th>{% endfor %}</tr></thead>
    <tbody>
    {% for r in grp.rows %}
    <tr><td>{{ r.name }}</td><td class="text-end">{{ r.members or '－' }}</td>{% for m in metrics %}<td class="text-end">{{ val(r[m.key], m) }}</td>{% endfor %}</tr>
    {% else %}
    <tr><td colspan="{{ 2 + metrics|length }}" class="text-muted">回答はありません</td></tr>
    {% endfor %}
    </tbody>
  </table></div>
</div></div>
{% endfor %}

<h2 class="section-title">前の月度からの変化{{ C.tip("前の月度とこの月度の両方に答えた人を、本人どうしで比べます") }}{% if month.prev %}<span class="section-sub">{{ month.prev_label }} → {{ selected_label }}・両方に答えた人 {{ month.changes.total }} 人</span>{% endif %}</h2>
{% if month.changes.total %}
<div class="row g-3 mb-2">
  <div class="col-lg-4"><div class="card h-100"><div class="card-body">
    <h5 class="card-title">1シフトあたりの時間</h5>
    <div class="mq-bars">
      {% for key, label in (('down', '減った'), ('same', '同じ'), ('up', '増えた')) %}{% set n = month.changes[key] %}
      <div class="mq-bar-row"><div class="mq-bar-label">{{ label }}</div><div class="mq-bar"><span style="width: {{ (n / month.changes.total * 100)|round|int }}%"></span></div><div class="mq-bar-val">{{ n }}<span class="text-muted"> 人</span></div></div>
      {% endfor %}
    </div>
  </div></div></div>
  <div class="col-lg-4"><div class="card h-100"><div class="card-body">
    <h5 class="card-title">PCの定型・定期業務の有無の移り変わり</h5>
    {{ moves(month.has_moves) }}
  </div></div></div>
  <div class="col-lg-4"><div class="card h-100"><div class="card-body">
    <h5 class="card-title">時間の区分の移り変わり</h5>
    {{ moves(month.band_moves) }}
  </div></div></div>
</div>
{% else %}
<p class="text-muted small">前の月度と両方に答えた人はいません。</p>
{% endif %}

<h2 class="section-title">1シフトあたりの時間の分布{{ C.tip((qnos.get('hours') or '1シフトあたりの時間の設問') ~ "で選んだ区分ごとの人数") }}</h2>
<div class="card mb-2"><div class="card-body"><div class="chart-box" style="height: 240px"><canvas id="sa-m-dist"></canvas></div></div></div>

{% if month.cross.questions %}
<h2 class="section-title">クロス集計{{ C.tip("縦と横に選んだもので、回答の人数と行ごとの割合を出します。勤務形態・班では、交代勤務の人は「交代勤務」と班の両方の行に入ります") }}</h2>
<div class="card mb-2"><div class="card-body">
  <div class="d-flex flex-wrap align-items-center gap-2 mb-2">
    <label class="small" for="sa-cross-row">縦</label>
    <select id="sa-cross-row" class="form-select form-select-sm w-auto">{% for k, label in C.SURVEY_DIMS %}<option value="{{ k }}">{{ label }}</option>{% endfor %}{% for q in month.cross.questions %}<option value="q:{{ q.key }}">{{ qnos.get(q.key, '') }} {{ q.text|truncate(28, True, '…') }}</option>{% endfor %}</select>
    <label class="small" for="sa-cross-col">横</label>
    <select id="sa-cross-col" class="form-select form-select-sm w-auto">{% for q in month.cross.questions %}<option value="{{ q.key }}">{{ qnos.get(q.key, '') }} {{ q.text|truncate(28, True, '…') }}</option>{% endfor %}</select>
  </div>
  <div class="table-responsive"><table class="table table-sm align-middle mb-0 sa-matrix" id="sa-cross"></table></div>
</div></div>
{% endif %}

{{ task_section(month.tasks, "この月度の回答で、行っている業務・なくしたい業務として挙げられた名前。挙げた人の多い順") }}
{% endif %}

{% if survey %}
<h2 class="section-title">設問ごとの結果{{ C.tip("この月度の設問ごとの回答（選択式は人数と割合、記述式は書かれた内容）") }}</h2>
<div class="row g-3 mb-3">
  {% for s in stats %}
  <div class="col-lg-6">
    <div class="card h-100"><div class="card-body">
      <div class="mq-stat-head"><span class="mq-no">{{ qnos.get(s.q.key, loop.index) }}</span><span class="fw-semibold">{{ s.q.text }}</span></div>
      {% if s.q.type == 'choice' %}
        {% if s.n %}
        <div class="mq-bars">
          {% for opt in s.options %}
          <div class="mq-bar-row">
            <div class="mq-bar-label">{{ s.labels[loop.index0] }}</div>
            <div class="mq-bar"><span style="width: {{ s.percents[loop.index0] }}%"></span></div>
            <div class="mq-bar-val">{{ s.counts[loop.index0] }}<span class="text-muted"> 人・{{ s.percents[loop.index0] }}%</span></div>
          </div>
          {% endfor %}
        </div>
        {% else %}<p class="text-muted small mb-0">回答はまだありません</p>{% endif %}
      {% else %}
        {% if s['items'] %}
        <ul class="mq-list">
          {% for name, wp, text in s['items'] %}<li><span class="text-muted small">{{ wp }} {{ name }}</span><div>{{ text|replace('\n', '／') }}</div></li>{% endfor %}
        </ul>
        {% else %}<p class="text-muted small mb-0">記入はありません</p>{% endif %}
      {% endif %}
    </div></div>
  </div>
  {% endfor %}
  <div class="col-lg-6">
    <div class="card h-100"><div class="card-body">
      <div class="mq-stat-head"><span class="mq-no"><i class="bi bi-chat-left-text"></i></span><span class="fw-semibold">コメント</span><span class="text-muted small ms-1">{{ comments|length }} 件</span></div>
      {% if comments %}
      <ul class="mq-list">
        {% for r in comments %}<li><span class="text-muted small">{{ r.workplace.name if r.workplace else '' }} {{ r.name }}</span><div>{{ r.comment }}</div></li>{% endfor %}
      </ul>
      {% else %}<p class="text-muted small mb-0">コメントはありません</p>{% endif %}
    </div></div>
  </div>
</div>


<div class="card"><div class="card-body">
  <h5 class="card-title">回答一覧（{{ responses|length }} 件）</h5>
  <div class="table-responsive">
  <table class="table table-sm mb-0">
    <thead><tr><th>ユーザーID</th><th>氏名</th><th>Gr・役割</th>{% for q in survey.questions if q.type == 'choice' %}<th class="small">{{ q.text|truncate(14, True, '…') }}</th>{% endfor %}<th>回答日</th></tr></thead>
    <tbody>
    {% for r in responses %}
    <tr>
      <td class="small">{{ r.emp_id }}</td><td>{{ r.name }}</td><td class="small">{{ r.workplace.name if r.workplace else '' }}</td>
      {% for q in survey.questions if q.type == 'choice' %}<td class="small">{{ C.option_label(q, r.answers.get(q.key, '')) }}</td>{% endfor %}
      <td class="small text-muted">{{ r.created_at|jpdate('%m/%d') }}</td>
    </tr>
    {% else %}
    <tr><td colspan="{{ 4 + choice_keys|length }}" class="text-muted">回答はありません</td></tr>
    {% endfor %}
    </tbody>
  </table>
  </div>
</div></div>
{% else %}
<div class="alert alert-info">この月度の設問セットはまだありません。<a href="{{ url_for('monthly.survey_admin', period=selected) }}">設問を編集</a>で作成すると回答を受け付けられます。</div>
{% endif %}
{% endif %}
{% endblock %}
{% block scripts %}
<script id="sa-data" type="application/json">{{ chart_json|safe }}</script>
<script src="{{ C.CHART_JS }}"></script>
<script>
(function () {
  var d = JSON.parse(document.getElementById("sa-data").textContent);
  chartTheme();
  var K = chartKit, COL = K.COL, X = K.X, PCT = K.PCT, Y = K.Y, opts = K.opts, draw = K.draw, col = K.col, bar = K.bar, short = K.short, line = K.lineOf(3), esc = escHtml;
  function stacked(extra) { return opts({ scales: Object.assign({ x: Object.assign({ stacked: true }, X), y: Y({ stacked: true }) }, extra || {}) }); }
  var METRIC = {};
  (d.metrics || []).forEach(function (m) { METRIC[m.key] = m; });
  function fmt(v, m) { return v === null || v === undefined ? "－" : v.toFixed(m.digits) + (m.unit === "人" ? "" : m.unit); }
  function heat(v, max) { return typeof v === "number" && max > 0 ? "background: rgba(91, 127, 227, " + (0.06 + 0.4 * v / max).toFixed(3) + ")" : ""; }

  // ---- 時系列分析 ----
  if (d.months && d.months.length) {
    var ms = d.months, L = ms.map(function (m) { return short(m.label); });
    draw("sa-resp", { type: "bar", data: { labels: L, datasets: [bar("回答者数", col(ms, "n"), COL.blue), line("回答率（%）", col(ms, "response_rate"), COL.orange, "y1")] },
      options: opts({ scales: { x: X, y: Y({ ticks: { precision: 0 } }), y1: Y(Object.assign({ position: "right", grid: { display: false } }, PCT)) } }) });
    draw("sa-continuity", { type: "bar", data: { labels: L, datasets: [bar("はじめて", col(ms, "first_time"), COL.sky, "a"), bar("続けて", col(ms, "continued"), COL.blue, "a"), bar("やめた", col(ms, "stopped"), COL.gray, "b")] },
      options: stacked() });
    var pats = Object.keys(ms[0].hours_by_pattern || {}), pc = [COL.blue, COL.purple, COL.gray];
    draw("sa-hours", { type: "bar", data: { labels: L, datasets: pats.map(function (p, i) { return bar(p + "（h）", ms.map(function (m) { return m.hours_by_pattern[p] || 0; }), pc[i % pc.length], "h"); })
        .concat([line("1人あたり（h）", col(ms, "hours_per_person", 1), COL.orange, "y1")]) },
      options: stacked({ y1: Y({ position: "right", grid: { display: false } }) }) });
    draw("sa-change", { type: "bar", data: { labels: L, datasets: [bar("減った", col(ms, "change_down"), COL.green, "c"), bar("同じ", col(ms, "change_same"), COL.gray, "c"), bar("増えた", col(ms, "change_up"), COL.red, "c")] },
      options: stacked() });
    draw("sa-rates", { type: "line", data: { labels: L, datasets: [
      line("PCの定型・定期業務あり", col(ms, "has_rate"), COL.red), line("減った", col(ms, "decreased_rate"), COL.green), line("増えた", col(ms, "increased_rate"), COL.pink),
      line("自動化したい", col(ms, "wants_rate"), COL.orange), line("改善チームに依頼したい", col(ms, "ask_rate"), COL.purple),
      line("一緒に取り組みたい", col(ms, "together_rate"), COL.blue), line("自分で取り組みたい", col(ms, "self_only_rate"), COL.teal)] },
      options: opts({ scales: { x: X, y: Y(PCT) } }) });
    var palette = ["#5b7fe3", "#7d98e9", "#a3b5ef", "#c2cdf4", "#dce3fa", "#e8ecfb", "#f1f3fd"];
    (d.questions || []).forEach(function (q) {
      draw("chart-q-" + q.key, { type: "bar", data: { labels: q.labels.map(short), datasets: q.options.map(function (o, i) { return bar(o, q.percents[i], palette[i % palette.length], "s"); }) },
        options: opts({ plugins: { legend: { position: "bottom" }, tooltip: { callbacks: { label: function (c) { return c.dataset.label + ": " + c.parsed.y + "%"; } } } },
          scales: { x: Object.assign({ stacked: true }, X), y: Y(Object.assign({ stacked: true }, PCT)) } }) });
    });
    var dimSel = document.getElementById("sa-matrix-dim"), metSel = document.getElementById("sa-matrix-metric"), mtable = document.getElementById("sa-matrix");
    var renderMatrix = function () {
      var dim = d.matrix[dimSel.value], m = METRIC[metSel.value], max = 0;
      dim.rows.forEach(function (r) { r.cells.forEach(function (c) { if (typeof c[m.key] === "number" && c[m.key] > max) max = c[m.key]; }); });
      var head = "<thead><tr><th>" + esc(dim.label) + "</th>" + L.map(function (l) { return '<th class="text-end">' + esc(l) + "</th>"; }).join("") + "</tr></thead>";
      var body = dim.rows.map(function (r) {
        return "<tr><td>" + esc(r.name) + "</td>" + r.cells.map(function (c) {
          var sub = m.key === "response_rate" && c.members ? '<div class="small text-muted">' + c.member_answered + "／" + c.members + "</div>" : "";
          return '<td class="text-end" style="' + heat(c[m.key], max) + '">' + fmt(c[m.key], m) + sub + "</td>";
        }).join("") + "</tr>";
      }).join("");
      mtable.innerHTML = head + "<tbody>" + (body || '<tr><td class="text-muted">回答はありません</td></tr>') + "</tbody>";
    };
    if (dimSel && metSel && mtable) {
      dimSel.addEventListener("change", renderMatrix);
      metSel.addEventListener("change", renderMatrix);
      renderMatrix();
    }
  }

  // ---- 月別分析 ----
  if (d.groups) {
    var g = d.groups.wp.rows, names = g.map(function (r) { return r.name; });
    draw("sa-m-rate", { type: "bar", data: { labels: names, datasets: [bar("回答率（%）", col(g, "response_rate"), COL.blue)] },
      options: opts({ indexAxis: "y", plugins: { legend: { display: false } }, scales: { x: Y(PCT), y: X } }) });
    draw("sa-m-hours", { type: "bar", data: { labels: names, datasets: [bar("推計 月間時間（h）", col(g, "hours_month"), COL.orange)] },
      options: opts({ indexAxis: "y", plugins: { legend: { display: false } }, scales: { x: Y(), y: X } }) });
    draw("sa-m-dist", { type: "bar", data: { labels: d.hours.labels, datasets: [bar("人数", d.hours.counts, COL.blue)] },
      options: opts({ plugins: { legend: { display: false } }, scales: { x: X, y: Y({ ticks: { precision: 0 } }) } }) });
    var cx = d.cross, Q = {}, rowSel = document.getElementById("sa-cross-row"), colSel = document.getElementById("sa-cross-col"), ctable = document.getElementById("sa-cross");
    cx.questions.forEach(function (q) { Q[q.key] = q; });
    var labelOf = function (q, v) { var i = q.options.indexOf(v); return i >= 0 ? (q.labels[i] || v) : v; };
    var renderCross = function () {
      var rk = rowSel.value, q = Q[colSel.value], rq = rk.indexOf("q:") === 0 ? Q[rk.slice(2)] : null;
      var order = rq ? rq.options.slice() : [], counts = {}, totals = {}, colTotals = {}, grand = 0;
      cx.records.forEach(function (rec) {
        var c = rec.a[q.key];
        if (!c) return;
        var rows = rq ? (rec.a[rq.key] ? [rec.a[rq.key]] : []) : rec[rk];
        if (!rows.length) return;
        rows.forEach(function (rv) {
          if (order.indexOf(rv) < 0) order.push(rv);
          counts[rv] = counts[rv] || {};
          counts[rv][c] = (counts[rv][c] || 0) + 1;
          totals[rv] = (totals[rv] || 0) + 1;
        });
        colTotals[c] = (colTotals[c] || 0) + 1;
        grand += 1;
      });
      var cols = q.options.filter(function (o) { return colTotals[o]; }).concat(Object.keys(colTotals).filter(function (o) { return q.options.indexOf(o) < 0; }));
      order = order.filter(function (r) { return totals[r]; });
      var title = rq ? rq.text : (cx.dims.filter(function (x) { return x.key === rk; })[0] || {}).label || "";
      var head = "<thead><tr><th>" + esc(title) + "</th>" + cols.map(function (c) { return '<th class="text-end">' + esc(labelOf(q, c)) + "</th>"; }).join("") + '<th class="text-end">計</th></tr></thead>';
      var body = order.map(function (r) {
        return "<tr><td>" + esc(rq ? labelOf(rq, r) : r) + "</td>" + cols.map(function (c) {
          var n = (counts[r] || {})[c] || 0, pct = totals[r] ? Math.round(n / totals[r] * 100) : 0;
          return '<td class="text-end" style="' + (n ? heat(pct, 100) : "") + '">' + n + '<span class="text-muted small"> ・' + pct + "%</span></td>";
        }).join("") + '<td class="text-end fw-semibold">' + totals[r] + "</td></tr>";
      }).join("");
      var foot = "<tfoot><tr><th>計</th>" + cols.map(function (c) { return '<th class="text-end">' + colTotals[c] + '<span class="text-muted small"> ・' + (grand ? Math.round(colTotals[c] / grand * 100) : 0) + "%</span></th>"; }).join("") + '<th class="text-end">' + grand + "</th></tr></tfoot>";
      ctable.innerHTML = head + "<tbody>" + (body || '<tr><td class="text-muted" colspan="' + (cols.length + 2) + '">回答はありません</td></tr>') + "</tbody>" + foot;
    };
    if (rowSel && colSel && ctable && cx.questions.length) {
      rowSel.addEventListener("change", renderCross);
      colSel.addEventListener("change", renderCross);
      renderCross();
    }
  }
})();
</script>
{% endblock %}
''',
    'stats/_macros.html': r'''
{% macro pct(v) -%}{% if v is none %}－{% else %}{{ C.fmt_num(v) }}%{% endif %}{%- endmacro %}
{% macro num(v, digits=0) -%}{{ C.fmt_num(v, digits) }}{%- endmacro %}
{% macro delta(cur, prev, unit='', better='up', digits=0) -%}
{%- if cur is not none and prev is not none -%}
{%- set d = C.round_half_up(cur - prev, digits) -%}{# 矢印と色は、出す数字（丸めたあと）で決める。0.5 未満の差を色つきの「▲0」にしない #}
{%- set good = (d > 0 and better == 'up') or (d < 0 and better == 'down') -%}
{%- set bad = (d < 0 and better == 'up') or (d > 0 and better == 'down') -%}
<span class="sa-delta{% if good %} is-good{% elif bad %} is-bad{% endif %}">{{ '▲' if d > 0 else ('▼' if d < 0 else '±') }}{{ C.fmt_num(d|abs, digits) }}{{ unit }}</span>
{%- endif -%}
{%- endmacro %}
{% macro card(icon, tile, label, value, unit, tip='', cols='col-6 col-lg-3') -%}
<div class="{{ cols }}">
  <div class="card stat h-100"><div class="card-body">
    <div class="stat-head">{% if icon %}<span class="stat-tile {{ tile }}"><i class="bi {{ icon }}"></i></span>{% endif %}<span class="stat-label">{{ label }}{% if tip %}{{ C.tip(tip) }}{% endif %}</span></div>
    <div class="stat-value">{{ value }}{% if value|string != '－' %}<span class="stat-unit">{{ unit }}</span>{% endif %}</div>
    <div class="stat-sub">{{ caller() }}</div>
  </div></div>
</div>
{%- endmacro %}
{% macro chart_card(id, cols='col-lg-6', height='260px') -%}
<div class="{{ cols }}"><div class="card h-100"><div class="card-body">
    <h5 class="card-title">{{ caller() }}</h5>
    <div class="chart-box" style="height: {{ height }}"><canvas id="{{ id }}"></canvas></div>
  </div></div></div>
{%- endmacro %}
''',
    'survey/index.html': r'''{% extends "base.html" %}
{% from "flow/_macros.html" import fe_stage with context %}
{# mode: ai（AI と対話して登録）／doc（手順書を送り登録）。基本情報の欄と survey.js は同じものを使う #}
{% block title %}{{ C.entry_text('doc_title') if mode == "doc" else C.tab('survey') }}{% endblock %}
{% macro pill_fields(prefix) -%}
<div class="rq-field" data-key="frequency"><div class="rq-label"><span>頻度</span><span class="rq-req">必須</span></div><div class="rq-pills" id="{{ prefix }}frequency"></div><div class="rq-err"></div></div>
        <div class="rq-field" data-key="duration"><div class="rq-label"><span>1回の時間</span><span class="rq-req">必須</span></div><div class="rq-pills" id="{{ prefix }}duration"></div><div class="rq-err"></div></div>
        <div class="rq-field d-none" data-key="shift" id="{{ prefix }}shift-field"><div class="rq-label"><span>この業務はいつやりますか</span><span class="rq-req">必須</span></div><div class="rq-pills" id="{{ prefix }}shift"></div><div class="rq-err"></div></div>
        <div class="rq-field" data-key="wish"><div class="rq-label"><span>この業務をどうしたいですか</span><span class="rq-req">必須</span></div><div class="rq-pills" id="{{ prefix }}wish"></div><div class="rq-err"></div></div>
{%- endmacro %}
{% block content %}
<div class="rq" id="rq">
  <div class="rq-top">
    {% if mode == "doc" %}
    <h1 class="rq-title">{{ C.entry_text('doc_title') }}{{ C.tip("手順書（Word・Excel・PowerPoint・PDF・写真など）を送ると、受け取った推進メンバーが手順書から手順を抜き出して、この業務を登録します。AI とは話しません。") }}</h1>
    {% else %}
    <h1 class="rq-title">{{ C.tab('survey') }}</h1>
    <div class="rq-intro">
      <p class="rq-lead">AI と対話して、現在の業務の流れを登録しよう</p>
      <p class="rq-sub">なるべく正確に、詳細に書けば書くほど、自動化の着手優先度を AI が高く判定します。</p>
    </div>
    {% endif %}
  </div>

  <section class="card rq-card rq-sec" id="sec-person">
    <div class="card-body">
      <div class="rq-sec-head"><span class="rq-no">1</span><span class="rq-sec-title">基本情報</span></div>
      <div id="rq-person"></div>
    </div>
  </section>

  {% if mode == "doc" %}
  <section class="card rq-card rq-sec" id="sec-task">
    <div class="card-body">
      <div class="rq-sec-head"><span class="rq-no">2</span><span class="rq-sec-title">登録する業務と手順書</span></div>
      <div id="rq-doc" class="rq-doc">
        <div class="rq-field" data-key="title"><div class="rq-label"><span>業務名</span><span class="rq-req">必須</span></div><input type="text" class="form-control" id="rq-doc-title" maxlength="200" placeholder="例：日報の実績を集計表に転記する"><div class="rq-err"></div></div>
        <div class="rq-field" data-key="workers"><div class="rq-label"><span>作業対象者</span><span class="rq-req">必須</span>{{ C.tip("この業務をやっている人（役割と人数）。") }}</div><input type="text" class="form-control" id="rq-doc-workers" maxlength="200" placeholder="例：自分だけ／各班の班長（4人）"><div class="rq-err"></div></div>
        {{ pill_fields('rq-doc-') }}
        <div class="rq-field" data-key="files"><div class="rq-label"><span>手順書</span><span class="rq-req">必須</span>{{ C.tip("Word・Excel・PowerPoint・PDF・写真など、形式は問いません。" ~ doc.max_files ~ " 個まで、合計 " ~ doc.max_mb ~ " MB まで。") }}</div>
          <label class="rq-drop" id="rq-doc-drop"><input type="file" id="rq-doc-files" multiple class="d-none"><i class="bi bi-cloud-arrow-up" aria-hidden="true"></i><span>ここにファイルをドロップするか、クリックして選ぶ</span></label>
          <ul class="rq-doc-files" id="rq-doc-list"></ul><div class="rq-err"></div></div>
        <div class="rq-field" data-key="note"><div class="rq-label"><span>補足</span></div><textarea class="form-control" id="rq-doc-note" rows="3" maxlength="2000" placeholder="手順書に書いていないこと・困っていることなど（なくてもかまいません）"></textarea><div class="rq-err"></div></div>
        <div class="alert alert-danger py-2 small d-none" id="rq-doc-error"></div>
        <div class="rq-actions">
          <button type="button" class="btn btn-primary btn-lg" id="rq-doc-send"><i class="bi bi-send"></i> 手順書を送る</button>
        </div>
      </div>
      <div id="rq-doc-done" class="rq-result d-none">
        <div class="rq-check"><i class="bi bi-check-lg"></i></div>
        <div class="fw-semibold">手順書を送りました</div>
        <div class="text-muted small mt-1">推進メンバーが手順書から流れを登録します。</div>
        <div class="text-muted small d-none" id="rq-doc-done-note"></div>
        <button type="button" class="btn btn-outline-primary mt-3" id="rq-doc-again"><i class="bi bi-plus-lg"></i> 続けてほかの業務の手順書を送る</button>
      </div>
    </div>
  </section>
  {% else %}
  <section class="card rq-card rq-sec" id="sec-task">
    <div class="card-body">
      <div class="rq-sec-head"><span class="rq-no">2</span><span class="rq-sec-title">登録する業務</span></div>

      <div id="rq-from-monthly" class="rq-from d-none"></div>
      <div id="rq-pick">
        <div class="rq-label"><span>業務名</span>{{ C.tip("業務名が決まっていなくても始められます。AI が聞きながら決めます。") }}</div>
        <div class="rq-suggest d-none" id="rq-suggest"></div>
        <div class="rq-pick-row">
          <input type="text" class="form-control" id="rq-title" placeholder="分かる範囲で（例：日報の実績を集計表に転記する）" maxlength="200" aria-label="業務名">
        </div>
        <div id="rq-dup-note" class="rq-dup d-none"></div>
        {% if not ai_enabled %}<div class="alert alert-warning py-2 small mt-2 mb-0">いまは AI の聞き取りを使えないため、登録できません。改善チームに連絡してください。</div>{% endif %}
      </div>

      <div id="rq-intake" class="rq-intake d-none">
        <div class="rq-flowpane" id="rq-flowpane">
          <div class="rq-flowhead">
            <span class="rq-flowtitle"><span id="rq-flow-title">流れ図</span>{{ C.tip("流れ図は、図の上で自由に直せます（直した内容は、手順と会話にも入ります）。\n箱をつまんで動かす（何もない所をつまむと図が動く。Ctrl を押しながらホイールで拡大・縮小）\n箱のふちの ● から引っぱると線を引く（相手の箱の上で離す。何もない所で離すと、そこに新しい箱ができる）\n線を押すと、向きを反転・渡し方を直す・消す。線の端の ● をつまむと、つなぎ替える\n番号つきの箱を押すと、図の上に入力欄が出る（だれが・受け取るもの・渡す相手まで直せる）\n情報の箱はダブルクリックで名前を直す。箱を選んで ✕（か Delete）で消す\n何もない所をダブルクリックすると、箱を足す。「＋ 手順」「＋ 情報」でも足せる\n「整える」で、箱を並べ直す。「元に戻す」で、ひとつ前の流れに戻す\n手順の左の ⋮⋮ をつまんで上下に動かしても、順番を入れ替えられます。\n流れ図と会話の境目を左右に動かすと、幅を変えられます。") }}</span>
            <span class="rq-flowhead-right"><button type="button" class="btn btn-sm rq-step-add d-none" id="rq-step-add" title="手順を足す（図の上に入力欄が出ます）"><i class="bi bi-plus-lg"></i> 手順</button><button type="button" class="btn btn-sm rq-step-add rq-fe-tool d-none" id="fe-add-info" title="情報（ファイル・帳票・相手など）の箱を足す"><i class="bi bi-plus-lg"></i> 情報</button><button type="button" class="btn btn-link btn-sm rq-undo rq-fe-tool d-none" id="fe-layout" title="箱を並べ直して、全体を出す"><i class="bi bi-grid-3x2-gap"></i> 整える</button><button type="button" class="btn btn-link btn-sm rq-undo d-none" id="rq-undo"><i class="bi bi-arrow-counterclockwise"></i> 元に戻す</button><button type="button" class="btn btn-link btn-sm rq-replay d-none" id="rq-replay"><i class="bi bi-play-fill"></i> 最初から見る</button><span class="rq-stepcount" id="rq-stepcount">手順 0</span></span>
          </div>
          <div class="rq-flowwrap">
            <div class="rq-flowbox" id="rq-flow"><div class="rq-flow-empty">ここに流れができていきます</div></div>
            <div id="fe-app" class="rq-fe d-none" data-host="intake">{{ fe_stage(intake=True) }}</div>
            <div class="rq-pop d-none" id="rq-pop" role="dialog" aria-label="手順を手で直す"></div>
          </div>
          <ol class="rq-steps" id="rq-steps"></ol>
          <div class="rq-similar d-none" id="rq-similar">
            <div class="rq-similar-head"><span class="rq-similar-tag">似た業務{{ C.tip("AI が「同じ流れですか？」と確かめた、ほかの人が登録した業務の手順と流れです。上の自分の流れと見比べてください。人の名前は出しません。") }}</span><button type="button" class="btn-close rq-similar-close" id="rq-similar-close" aria-label="似た業務を閉じる"></button></div>
            <div id="rq-similar-list"></div>
          </div>
        </div>
        <div class="rq-splitter" id="rq-splitter" role="separator" aria-orientation="vertical" aria-label="流れ図と会話の境目" tabindex="0" title="左右に動かすと、流れ図と会話の幅を変えられます（ダブルクリックで元の幅）"><span></span></div>
        <div class="rq-chatpane">
          <div class="rq-chathead"><span><span id="rq-progress">AI が質問します</span>{{ C.tip("会話の発言を押すと「ここまで戻る」が出ます。押すと、その発言の時点まで会話と流れ図が戻り、答え直せます（自分の答えを押したときは、その答えが入力欄に戻ります）。\nAI の返事を待っている間は、送信ボタンが ■ に変わります。押すと、待つのをやめて答えを直せます。") }}</span></div>
          <div class="rq-messages" id="rq-messages"></div>
          <div class="rq-chips" id="rq-chips"></div>
          <div class="rq-inputrow" id="rq-inputrow">
            <input type="text" class="form-control" id="rq-input" placeholder="答えを入力" maxlength="1000" autocomplete="off">
            <button type="button" class="btn btn-primary" id="rq-send" aria-label="送る"><i class="bi bi-send"></i></button>
          </div>
          <div class="rq-tools">
            <button type="button" class="btn btn-outline-secondary btn-sm" id="rq-bulk-toggle"><i class="bi bi-pencil"></i> 一気に書く</button>
            <label class="btn btn-outline-secondary btn-sm mb-0"><i class="bi bi-image"></i> 画像を添付<input type="file" id="rq-photo" accept="image/*" class="d-none"></label>
          </div>
          <div class="rq-bulk d-none" id="rq-bulk">
            <textarea class="form-control" id="rq-bulk-text" rows="5" placeholder="やっている順に、1行に1手順で。&#10;例：&#10;生産管理システムから前日の実績をCSVで出す&#10;Excelの集計表に貼り付ける&#10;不良件数を手で数えて追記する&#10;課長にメールで送る"></textarea>
            <button type="button" class="btn btn-primary btn-sm mt-2" id="rq-bulk-send">読み取ってもらう</button>
          </div>
          <div class="rq-confirm d-none" id="rq-confirm">
            <div class="rq-confirm-q">この流れで合っていますか？</div>
            <div class="d-flex gap-2 flex-wrap">
              <button type="button" class="btn btn-success" id="rq-confirm-yes"><i class="bi bi-check-lg"></i> はい、合っています</button>
              <button type="button" class="btn btn-outline-secondary" id="rq-confirm-edit"><i class="bi bi-pencil"></i> 手で直す</button>
              <button type="button" class="btn btn-outline-secondary" id="rq-confirm-no">直したい（会話で伝える）</button>
            </div>
          </div>
        </div>
      </div>

      <div id="rq-final" class="rq-final d-none">
        <div class="rq-final-title">あと少しです。下の項目を選んで登録してください。</div>
        <div class="rq-field d-none" data-key="name" id="rq-name-field"><div class="rq-label"><span>業務名</span><span class="rq-req">必須</span></div><input type="text" class="form-control" id="rq-name" maxlength="200" placeholder="例：日報の実績を集計表に転記する" aria-label="業務名"><div class="rq-err"></div></div>
        {{ pill_fields('rq-') }}
        <div class="form-check rq-self">
          <input class="form-check-input" type="checkbox" id="rq-self">
          <label class="form-check-label" for="rq-self" id="rq-self-label"></label>
          <div class="small text-muted d-none" id="rq-self-note"></div>
        </div>
        <div class="rq-actions">
          <button type="button" class="btn btn-primary btn-lg" id="rq-save-task"><i class="bi bi-plus-lg"></i> この業務を登録</button>
        </div>
        <div id="rq-dup" class="rq-dup d-none"></div>
      </div>

      <div id="rq-result" class="rq-result d-none">
        <div class="rq-check"><i class="bi bi-check-lg"></i></div>
        <div class="fw-semibold" id="rq-result-title"></div>
        <div class="rq-impression" id="rq-impression"></div>
        <div class="rq-plan d-none" id="rq-plan">
          <div class="rq-plan-item"><div class="rq-plan-label">AI が判定した着手優先度</div><div class="rq-plan-value" id="rq-plan-priority"></div></div>
          <div class="rq-plan-item"><div class="rq-plan-label">着手順番</div><div class="rq-plan-value" id="rq-plan-rank"></div><div class="rq-plan-note" id="rq-plan-total"></div></div>
          <div class="rq-plan-item"><div class="rq-plan-label">着手の予定時期{{ C.tip(C.start_plan_tip()) }}</div><div class="rq-plan-value" id="rq-plan-month"></div></div>
        </div>
        <div class="small text-muted mt-1">改善チームが内容を確認して連絡します。案件進捗にも載ります。</div>
        <div class="d-flex flex-wrap justify-content-center gap-2 mt-3">
          <button type="button" class="btn btn-primary d-none" id="rq-next-monthly"></button>
          <button type="button" class="btn btn-outline-primary" id="rq-another"><i class="bi bi-plus-lg"></i> 続けて別の業務を登録する</button>
        </div>
      </div>

      <details class="rq-history d-none" id="rq-history">
        <summary>これまでに登録した業務（<span id="rq-history-count">0</span> 件）{{ C.tip("確認用です（ここから選ぶ必要はありません）。同じ名前の業務を登録しようとすると、その場でお知らせします。進み具合は「" ~ C.tab('board') ~ "」でも見られます。") }}</summary>
        <div id="rq-registered" class="rq-registered"></div>
      </details>
    </div>
  </section>

  <div class="rq-finish" id="rq-actions">
    <button type="button" class="btn btn-primary btn-lg" id="rq-start"{% if not ai_enabled %} disabled{% endif %}><i class="bi bi-chat-dots"></i> 聞き取りを始める</button>
    <button type="button" class="btn btn-outline-primary btn-lg d-none" id="rq-finish" title="登録は済んでいます。この画面を、次の人のために空に戻します"><i class="bi bi-check2-circle"></i> これで終わる</button>
  </div>

  <section class="card rq-card rq-done d-none" id="rq-done">
    <div class="card-body text-center">
      <div class="rq-check"><i class="bi bi-check-lg"></i></div>
      <h2 class="h4 mb-1">受け付けました</h2>
      <p class="text-muted mb-3" id="rq-done-sum"></p>
      <a class="btn btn-primary" href="{{ url_for('board.index') }}">{{ C.tab('board') }}を見る</a>
    </div>
  </section>
  {% endif %}
</div>
<div class="rq-toast" id="rq-toast"></div>
{% endblock %}
{% block scripts %}
<script id="rq-options" type="application/json">{{ options|tojson }}</script>
<script id="rq-state" type="application/json">{{ state|tojson }}</script>
<script>
  window.RQ_CONFIG = {
    mode: {{ mode|tojson }},
    emp: {{ emp|tojson }},
    ai: {{ ai_enabled|tojson }},
    prefill: {{ prefill|tojson }},
    doc: {{ doc|tojson }},
    monthly: {{ monthly|tojson }},
    api: {
      lookup: "{{ url_for('monthly.api_employee', emp_id='') }}",
      respondent: "{{ url_for('survey.api_respondent') }}",
      reset: "{{ url_for('survey.api_reset') }}",
      tasks: "{{ url_for('survey.api_task_create') }}",
      intake: "{{ url_for('survey.api_intake') }}",
      flow: "{{ url_for('survey.api_flow') }}",
      procedure: "{{ url_for('survey.api_procedure') }}"
    }
  };
</script>
{% if mode != "doc" %}<script src="{{ C.MERMAID_JS }}"></script>
<script type="application/json" id="fe-kinds">{{ kinds_json|safe }}</script>
<script src="https://cdn.jsdelivr.net/npm/dagre@0.8.5/dist/dagre.min.js"></script>
<script src="{{ url_for('static', filename='flowedit.js') }}"></script>{% endif %}
<script src="{{ url_for('static', filename='survey.js') }}"></script>
{% endblock %}
''',
    'purpose.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('purpose') }}{% endblock %}
{% macro lines(items) %}{% for line in items %}{{ line }}{% if not loop.last %}<br>{% endif %}{% endfor %}{% endmacro %}
{% block content %}
<article class="pv">
  <header class="pv-hero">
    <h1 class="pv-kicker">{{ C.tab('purpose') }}</h1>
    {% if p.headline or p.accent %}<p class="pv-headline">{{ p.headline }}{% if p.headline and p.accent %}<br>{% endif %}{% if p.accent %}<span class="pv-grad">{{ p.accent }}</span>{% endif %}</p>{% endif %}
    {% if p.lead %}<p class="pv-sub">{{ p.lead }}</p>{% endif %}
  </header>
  {% if p.vision_lines or p.vision_text_lines %}
  <section class="pv-vision" aria-labelledby="pv-vision-h">
    <h2 class="pv-kicker" id="pv-vision-h">目指す姿</h2>
    {% if p.vision_lines %}<p class="pv-vision-title">{{ lines(p.vision_lines) }}</p>{% endif %}
    {% if p.vision_text_lines %}<p class="pv-vision-text">{{ lines(p.vision_text_lines) }}</p>{% endif %}
  </section>
  {% endif %}
  {% if p.chapters %}
  <section class="pv-steps" aria-labelledby="pv-steps-h">
    <h2 class="pv-kicker" id="pv-steps-h">そのために、やること</h2>
    {% for ch in p.chapters %}
    <div class="pv-chapter">
      <span class="pv-no" aria-hidden="true">{{ "%02d"|format(loop.index) }}</span>
      <div class="pv-body">
        {% if ch.title %}<h3 class="pv-title">{{ ch.title }}</h3>{% endif %}
        {% if ch.lines %}<p class="pv-text">{{ lines(ch.lines) }}</p>{% endif %}
        {% if ch.links %}<div class="pv-links">
          {% for ln in ch.links %}<a class="pv-link" href="{{ ln.href }}">{{ ln.label }}<i class="bi bi-arrow-right" aria-hidden="true"></i></a>
          {% endfor %}</div>{% endif %}
      </div>
    </div>
    {% endfor %}
  </section>
  {% endif %}
  {% if p.closing %}<p class="pv-closing"><span>{{ p.closing }}</span></p>{% endif %}
</article>
{% endblock %}
''',
    'survey/choose.html': r'''{% extends "base.html" %}
{% block title %}{{ C.tab('survey') }}{% endblock %}
{# 大きなボタン1つ分。off（使えない理由）があれば押せない形で出し、管理者には直す画面へのリンク（fix）を添える #}
{% macro way(kind, icon, title, text, href, off="", fix=none) -%}
{% if off %}<div class="rq-way is-{{ kind }} is-off" aria-disabled="true">{% else %}<a class="rq-way is-{{ kind }}" href="{{ href }}">{% endif %}
  <span class="rq-way-icon" aria-hidden="true"><i class="bi {{ icon }}"></i></span>
  <span class="rq-way-body">
    <span class="rq-way-title">{{ title }}</span>
    <span class="rq-way-text">{{ text }}</span>
    {% if off %}<span class="rq-way-off">{{ off }}{% if fix %} <a href="{{ fix[1] }}">{{ fix[0] }}</a>{% endif %}</span>{% endif %}
  </span>
  {% if not off %}<span class="rq-way-go" aria-hidden="true"><i class="bi bi-arrow-right"></i></span>{% endif %}
{% if off %}</div>{% else %}</a>{% endif %}
{%- endmacro %}
{% block content %}
<div class="rq rq-choose">
  <div class="rq-top"><h1 class="rq-title">{{ C.tab('survey') }}</h1></div>
  <div class="rq-ways">
    {{ way("ai", "bi-chat-dots", C.entry_text("ai_title"), C.entry_text("ai_text"), url_for("survey.ai_page"),
           "" if ai_enabled else ("AI の設定がまだのため、いまは使えません。" if current_user else "いまは AI の聞き取りを使えません。改善チームに連絡してください"),
           ("管理を開く", url_for("admin.index")) if current_user else none) }}
    {{ way("doc", "bi-file-earmark-arrow-up", C.entry_text("doc_title"), C.entry_text("doc_text"), url_for("survey.doc_page"),
           "" if doc else ("メールの設定がまだのため、いまは使えません。" if current_user else "いまは手順書を送れません。推進メンバーに知らせてください"),
           ("メール設定を開く", url_for("admin.mail_page")) if current_user else none) }}
  </div>
</div>
{% endblock %}
''',
}


# ===== 静的ファイル =====
STATIC = {
    'app.js': r'''// 共通スクリプト
(function () {
  if (!window.bootstrap || !bootstrap.Tooltip) return;
  new bootstrap.Tooltip(document.body, {
    selector: "[data-tip]",
    title: function (el) { return (el && el.getAttribute ? el : this).getAttribute("data-tip") || ""; },
    delay: { show: 1000, hide: 100 },
    trigger: "hover focus",
    customClass: "tip-balloon",
    container: "body",
    placement: "top",
    fallbackPlacements: ["bottom", "right", "left"]
  });
  document.addEventListener("inserted.bs.tooltip", function (e) {
    var fs = document.fullscreenElement, inst = bootstrap.Tooltip.getInstance(e.target);
    if (fs && inst && inst.tip && fs.contains(e.target) && !fs.contains(inst.tip)) fs.appendChild(inst.tip);
  });
})();

// 流れ図の置き場所の枠の題名を、線より手前に出す（枠に入ってくる線が題名に重なっても読めるように。色は CSS の .frame-title）
window.liftFrameTitles = function (box) {
  if (!box) return;
  box.querySelectorAll("svg g.cluster > g.cluster-label").forEach(function (lab) {
    var root = lab.closest("g.root");
    if (!root) return;
    lab.classList.add("frame-title");
    root.appendChild(lab);
  });
};

// グラフ（Chart.js）の見た目の既定。ダッシュボードとアンケート結果分析で同じにする
window.chartTheme = function () {
  var d = Chart.defaults;
  d.font.family = getComputedStyle(document.body).fontFamily;
  d.font.size = 12;
  d.color = "#6f6a64";
  d.borderColor = "#eee9e2";
  d.plugins.legend.labels.usePointStyle = true;
  d.plugins.legend.labels.boxWidth = 8;
  d.plugins.legend.labels.boxHeight = 8;
  d.plugins.tooltip.backgroundColor = "#2f2c29";
  d.plugins.tooltip.padding = 10;
  d.plugins.tooltip.cornerRadius = 8;
  d.animation.duration = 900;
  d.animation.easing = "easeOutQuart";
};

// グラフの部品（軸・オプション・系列の作り方・色）。ダッシュボードとアンケート結果分析で同じものを使う
window.chartKit = (function () {
  var X = { grid: { display: false }, border: { display: false } };
  var PCT = { suggestedMax: 100, ticks: { callback: function (v) { return v + "%"; } } };
  function Y(extra) { return Object.assign({ beginAtZero: true, grid: { color: "#eee9e2" }, border: { display: false } }, extra || {}); }
  function opts(extra) { return Object.assign({ responsive: true, maintainAspectRatio: false, plugins: { legend: { position: "bottom" } } }, extra || {}); }
  function draw(id, cfg) { var el = document.getElementById(id); if (el) new Chart(el, cfg); }
  function round(v, n) { if (v === null || v === undefined) return null; var k = Math.pow(10, n || 0); return Math.round(v * k) / k; }
  function col(rows, key, n) { return rows.map(function (r) { return round(r[key], n); }); }
  function lineOf(radius) {
    return function (label, data, color, axis) { return { type: "line", label: label, data: data, borderColor: color, backgroundColor: color, tension: 0.3, pointRadius: radius, borderWidth: 2.5, yAxisID: axis || "y", spanGaps: true }; };
  }
  function bar(label, data, color, stack, axis) { return { type: "bar", label: label, data: data, backgroundColor: color, borderRadius: 4, borderSkipped: false, barPercentage: 0.6, stack: stack, yAxisID: axis || "y" }; }
  function short(label) { return label.replace("年", "/").replace("月度", ""); }
  var COL = { blue: "#5b7fe3", sky: "#7cc8ec", green: "#4cc27a", orange: "#f5a742", purple: "#b98ae6", red: "#ee6a5f", pink: "#f08ea2", teal: "#3aaea4", gray: "#ada79f", indigo: "#7a6fe0" };
  return { COL: COL, X: X, PCT: PCT, Y: Y, opts: opts, draw: draw, col: col, lineOf: lineOf, bar: bar, short: short };
})();

// JSON を POST して、返ってきた JSON を受け取る（失敗は呼び出し側の try/catch へ）
window.sendJson = function (url, body) {
  return fetch(url, { method: "POST", headers: { "Content-Type": "application/json", Accept: "application/json" }, body: JSON.stringify(body) }).then(function (r) { return r.json(); });
};

// 要素を作る小さな道具（クラスと文字つき）
window.uiEl = function (tag, cls, text) {
  var e = document.createElement(tag);
  if (cls) e.className = cls;
  if (text !== undefined && text !== null) e.textContent = text;
  return e;
};

// HTML に埋め込む文字を逃がす
window.escHtml = function (v) { return String(v).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); };

document.addEventListener("DOMContentLoaded", function () {
  function confirmOn(selector, type) {
    document.querySelectorAll(selector).forEach(function (el) {
      el.addEventListener(type, function (e) { if (!window.confirm(el.getAttribute("data-confirm"))) e.preventDefault(); });
    });
  }
  confirmOn("form[data-confirm]", "submit");
  // 1つのフォームに送信先の違うボタンがあるとき（保存と削除など）は、ボタンごとに確認する
  confirmOn("button[data-confirm]", "click");
});

(function () {
  if (window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;
  var targets = document.querySelectorAll(".stat-value");
  var ease = function (t) { return 1 - Math.pow(1 - t, 3); };
  targets.forEach(function (el, i) {
    var node = el.firstChild;
    if (!node || node.nodeType !== 3) return;
    var text = node.nodeValue.trim();
    var m = text.match(/^-?[\d,]+(\.\d+)?$/);
    if (!m) return;
    var hasComma = text.indexOf(",") >= 0;
    var decimals = m[1] ? m[1].length - 1 : 0;
    var end = parseFloat(text.replace(/,/g, ""));
    if (isNaN(end)) return;
    var duration = 900, start = null, delay = Math.min(i, 8) * 60;
    var fmt = function (v) {
      var s = v.toFixed(decimals);
      return hasComma ? Number(s).toLocaleString("ja-JP", { minimumFractionDigits: decimals, maximumFractionDigits: decimals }) : s;
    };
    node.nodeValue = fmt(0);
    var step = function (ts) {
      if (start === null) start = ts + delay;
      var t = Math.min(Math.max((ts - start) / duration, 0), 1);
      node.nodeValue = fmt(end * ease(t));
      if (t < 1) requestAnimationFrame(step); else node.nodeValue = text;
    };
    requestAnimationFrame(step);
    setTimeout(function () { if (node.nodeValue !== text) node.nodeValue = text; }, delay + duration + 300);
  });
})();

(function () {
  var sel = document.querySelector(".pb-scope-select");
  if (!sel) return;
  if (window.CSS && CSS.supports && CSS.supports("field-sizing", "content")) return;
  var probe = document.createElement("span");
  probe.style.cssText = "position:absolute;left:-9999px;top:0;visibility:hidden;white-space:nowrap;";
  document.body.appendChild(probe);
  function fit() {
    var cs = getComputedStyle(sel);
    probe.style.fontFamily = cs.fontFamily;
    probe.style.fontSize = cs.fontSize;
    probe.style.fontWeight = cs.fontWeight;
    probe.style.letterSpacing = cs.letterSpacing;
    var opt = sel.options[sel.selectedIndex];
    probe.textContent = opt ? opt.text : "";
    sel.style.width = Math.ceil(probe.offsetWidth + (parseFloat(cs.paddingRight) || 0) + 6) + "px";
  }
  window.addEventListener("resize", fit);
  window.addEventListener("load", fit);
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(fit);
  sel.addEventListener("change", fit);
  fit();
})();

// 仕上げの動き: ヘッダーの影・波紋・スクロールで現れる・お知らせ・送信中・紙吹雪
(function () {
  var reduce = !!(window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches);
  var root = document.documentElement;
  var header = document.querySelector(".app-header");

  function onScroll() { root.classList.toggle("is-scrolled", window.scrollY > 4); }
  function headerHeight() { if (header) root.style.setProperty("--ui-header-h", header.offsetHeight + "px"); }
  window.addEventListener("scroll", onScroll, { passive: true });
  window.addEventListener("resize", headerHeight);
  onScroll();
  headerHeight();

  document.addEventListener("pointerdown", function (e) {
    if (reduce || e.button !== 0) return;
    var btn = e.target.closest ? e.target.closest(".btn") : null;
    if (!btn || btn.disabled || btn.tagName === "INPUT" || btn.classList.contains("btn-link") || btn.classList.contains("is-busy")) return;
    var r = btn.getBoundingClientRect();
    var size = Math.max(r.width, r.height) * 2.2;
    var wrap = btn.querySelector(":scope > .ui-ripple");
    if (!wrap) {
      wrap = uiEl("span", "ui-ripple");
      wrap.setAttribute("aria-hidden", "true");
      btn.appendChild(wrap);
    }
    var dot = document.createElement("span");
    dot.style.width = dot.style.height = size + "px";
    dot.style.left = (e.clientX - r.left - size / 2) + "px";
    dot.style.top = (e.clientY - r.top - size / 2) + "px";
    wrap.appendChild(dot);
    dot.addEventListener("animationend", function () { dot.remove(); });
  });

  if (!reduce && "IntersectionObserver" in window) {
    var io = new IntersectionObserver(function (entries) {
      var n = 0;
      entries.forEach(function (en) {
        if (!en.isIntersecting) return;
        var el = en.target;
        io.unobserve(el);
        el.style.transitionDelay = Math.min(n++, 5) * 70 + "ms";
        el.classList.add("is-in");
        setTimeout(function () { el.classList.add("is-done"); el.style.transitionDelay = ""; }, 1100);
      });
    }, { rootMargin: "0px 0px -6% 0px", threshold: 0.05 });
    var limit = window.innerHeight * 0.96;
    document.querySelectorAll("main .card, main .section-title, main .pb-row, main .pb-section").forEach(function (el) {
      if (el.closest("#fe-app, .ui-toasts, .ui-reveal")) return;
      if (el.getBoundingClientRect().top < limit) return;
      el.classList.add("ui-reveal");
      io.observe(el);
    });
  }

  document.querySelectorAll(".ui-toasts .alert").forEach(function (a) {
    var close = function () {
      if (a.classList.contains("is-leaving")) return;
      a.classList.add("is-leaving");
      setTimeout(function () { a.remove(); }, 340);
    };
    a.addEventListener("animationend", function (e) { if (e.animationName === "ui-toast-timer") close(); });
    if (reduce) setTimeout(close, 6000);
  });

  function unbusy(b) { b.classList.remove("is-busy"); b.removeAttribute("aria-busy"); }
  document.addEventListener("submit", function (e) {
    if (e.defaultPrevented) return;
    var f = e.target;
    if (!f) return;
    var b = e.submitter || f.querySelector('button[type="submit"], button:not([type])');
    if (!b || !b.classList.contains("btn")) return;
    b.classList.add("is-busy");
    b.setAttribute("aria-busy", "true");
    setTimeout(function () { unbusy(b); }, 10000);
  });
  window.addEventListener("pageshow", function () {
    document.querySelectorAll(".btn.is-busy").forEach(unbusy);
  });

  // 紙吹雪。window.uiCelebrate() で呼ぶ。data-celebrate のある画面は開いたときに1回
  window.uiCelebrate = function () {
    if (reduce || !document.body) return;
    var c = uiEl("canvas", "ui-confetti");
    c.setAttribute("aria-hidden", "true");
    document.body.appendChild(c);
    var ctx = c.getContext("2d");
    var dpr = window.devicePixelRatio || 1, W = window.innerWidth, H = window.innerHeight;
    c.width = W * dpr; c.height = H * dpr;
    ctx.scale(dpr, dpr);
    var colors = ["#5b7fe3", "#4cc27a", "#f5a742", "#b98ae6", "#ec6b86", "#7cc8ec", "#f6cf55", "#7a6fe0"];
    var parts = [];
    for (var i = 0; i < 150; i++) {
      var left = i % 2 === 0;
      parts.push({
        x: left ? -12 : W + 12, y: H * (0.5 + Math.random() * 0.25),
        vx: (left ? 1 : -1) * (5 + Math.random() * 8), vy: -(10 + Math.random() * 9),
        w: 6 + Math.random() * 6, h: 9 + Math.random() * 9, r: Math.random() * Math.PI, vr: (Math.random() - 0.5) * 0.32,
        color: colors[i % colors.length]
      });
    }
    var start = null, life = 2800;
    function frame(t) {
      if (start === null) start = t;
      var el = t - start;
      ctx.clearRect(0, 0, W, H);
      parts.forEach(function (p) {
        p.vy += 0.3; p.vx *= 0.99; p.x += p.vx; p.y += p.vy; p.r += p.vr;
        ctx.save();
        ctx.translate(p.x, p.y);
        ctx.rotate(p.r);
        ctx.globalAlpha = Math.max(0, 1 - Math.max(0, el - 1600) / (life - 1600));
        ctx.fillStyle = p.color;
        ctx.fillRect(-p.w / 2, -p.h / 2, p.w, p.h * Math.max(0.25, Math.abs(Math.cos(p.r * 1.7))));
        ctx.restore();
      });
      if (el < life) requestAnimationFrame(frame); else c.remove();
    }
    requestAnimationFrame(frame);
  };
  if (document.querySelector("[data-celebrate]")) setTimeout(window.uiCelebrate, 300);
})();
''',
    'flowedit.js': r'''// 業務マップ 編集エディタ
(function () {
  var app = document.getElementById("fe-app");
  if (!app) return;
  // 聞き取りの画面に載せたとき（HOSTED）: 図は画面（host）から受け取り、直した内容は host に知らせる（保存・履歴・凡例は持たない）
  var HOSTED = app.dataset.host === "intake", host = null, revealUpto = Infinity;

  var cfg = {
    kind: app.dataset.kind,
    workplace: app.dataset.workplace,
    api: app.dataset.api
  };
  var els = {
    container: document.getElementById("fe-container"),
    canvas: document.getElementById("fe-canvas"),
    nodes: document.getElementById("fe-nodes"),
    grips: document.getElementById("fe-grips"),
    newPop: document.getElementById("fe-new-popover"),
    edges: document.getElementById("fe-edges"),
    temp: document.getElementById("fe-temp"),
    selection: document.getElementById("fe-selection"),
    status: document.getElementById("fe-status"),
    mode: document.getElementById("fe-mode"),
    zoomLabel: document.getElementById("fe-zoom-label"),
    nodePop: document.getElementById("fe-node-popover"),
    edgePop: document.getElementById("fe-edge-popover"),
    edgeLabel: document.getElementById("fe-edge-label"),
    typeRow: document.getElementById("fe-type-row"),
    whoRow: document.getElementById("fe-who-row"),
    whoInput: document.getElementById("fe-who-input"),
    actorSelect: document.getElementById("fe-actor-select"),
    mediumRow: document.getElementById("fe-medium-row"),
    mediumSelect: document.getElementById("fe-medium-select"),
    edgeType: document.getElementById("fe-edge-type"),
    methodRow: document.getElementById("fe-method-row"),
    methodSelect: document.getElementById("fe-method-select"),
    handoffRow: document.getElementById("fe-handoff-row"),
    handoffSelect: document.getElementById("fe-handoff-select"),
    undo: document.getElementById("fe-undo"),
    redo: document.getElementById("fe-redo")
  };

  var G = { nodes: [], edges: [], suppressed_nodes: [], suppressed_edges: [] };

  var KC = JSON.parse(document.getElementById("fe-kinds").textContent);
  var STATUS_MARKS = KC.status_marks || {};
  function vrow(group, key) { var rows = KC.vocab[group] || []; for (var i = 0; i < rows.length; i++) if (rows[i].key === key) return rows[i]; return null; }
  function typeOf(n) { return n.type === "info" || n.type === "work" ? n.type : (KC.cls_type[n.cls] || "work"); }
  // 箱の色（役割）。手で凡例の色を選んでいればその色、なければ元の役割の色
  function lookOf(n) {
    var t = typeOf(n);
    return n.color && KC.cls_type[n.color] === t ? n.color : (n.cls || (t === "info" ? "source" : "work"));
  }
  function shapeOf(n) {
    if (typeOf(n) !== "info") return "rect";
    var r = vrow("media", n.medium || "unknown");
    return r ? r.shape : "doc";
  }
  function iconOf(n) {
    if (typeOf(n) === "info") {
      var m = n.medium || "unknown", r = vrow("media", m) || vrow("media", "unknown");
      return [r ? r.icon : "bi-question-square", "m-" + m];
    }
    if (n.cls === "done") return ["bi-check-circle-fill", "done"];
    if (n.cls === "task" || STATUS_MARKS[n.cls]) return ["", ""];
    if (n.cls === "pending") return ["bi-hourglass-split", "pending"];
    if (n.who_state === "unconfirmed" || !n.actor) return ["bi-question-circle", "who-unconfirmed"];
    var a = vrow("actors", n.actor);
    return [a ? a.icon : "bi-person-fill", "a-" + n.actor];
  }
  function normText(v) { return String(v || "").replace(/[\s　（）()・,、。.／/\-−―「」『』]/g, "").toLowerCase(); }
  function showWho(n) {
    return typeOf(n) === "work" && (KC.who_classes || []).indexOf(n.cls) >= 0 && (n.who_state === "ok" || n.who_state === "unknown") && n.who && normText(n.who) !== normText(n.text);
  }
  function tipHtml(text) { return '<span class="tip" tabindex="0" role="button" aria-label="説明" data-tip="' + escHtml(text) + '"><i class="bi bi-info-circle" aria-hidden="true"></i></span>'; }
  function edgeMethodRow(e) {
    return !e.label && e.type !== "work" && e.show_method && e.method ? vrow("methods", e.method) : null;
  }
  var GLYPHS = {};
  function iconGlyph(icon) {
    if (!icon) return "";
    if (GLYPHS[icon]) return GLYPHS[icon];
    var i = uiEl("i", "bi " + icon);
    i.style.position = "absolute";
    i.style.visibility = "hidden";
    document.body.appendChild(i);
    var c = getComputedStyle(i, "::before").content || "";
    i.remove();
    c = /^["'].+["']$/.test(c) ? c.slice(1, -1) : "";
    if (c) GLYPHS[icon] = c;
    return c;
  }
  function edgeLabel(e) {
    if (e.label) return e.label;
    if (e.type === "work") return (e.handoff === "push" || e.handoff === "pull") && KC.vocab.handoff[e.handoff] ? KC.vocab.handoff[e.handoff].label : "";
    var r = edgeMethodRow(e), m = r ? r.label : "";
    if (e.note) return m ? e.note + "／" + m : e.note;
    return m;
  }
  var SHAPE_PATHS = { doc: "M0 0H100V84C82 70 66 70 50 84S18 98 0 84Z" };
  function shapeBg(shape) {
    var svg = svgEl("svg", { "class": "fe-shape-bg", viewBox: "0 0 100 100", preserveAspectRatio: "none" });
    svg.appendChild(svgEl("path", { d: SHAPE_PATHS[shape] }));
    return svg;
  }
  function glyph(shape) { return '<svg class="ks" viewBox="0 0 18 14" aria-hidden="true">' + (KC.glyphs[shape] || KC.glyphs.rect) + "</svg>"; }
  function renderLegend() {
    var box = document.getElementById("fe-kind-legend");
    if (!box) return;
    var lines = "";
    [["work", "仕事の流れ"], ["info", "情報の流れ"]].forEach(function (k) {
      var of = G.edges.filter(function (e) { return (e.type === "work") === (k[0] === "work"); });
      if (of.some(function (e) { return !e.inferred; })) lines += '<span class="lg-item"><i class="lg-line lg-line-' + k[0] + '"></i>' + k[1] + "</span>";
      if (of.some(function (e) { return e.inferred; })) lines += '<span class="lg-item"><i class="lg-line lg-line-' + k[0] + '-guess"></i>' + k[1] + "（名前から推定）</span>";
    });
    if (G.nodes.some(function (n) { return n.same; })) lines += '<span class="lg-item"><i class="bi bi-exclamation-circle-fill same-mark"></i>同じものかもしれない' + tipHtml(KC.tips.same) + "</span>";
    var html = '<div class="legend-row lg-grammar"><span class="legend-title">箱と線' + tipHtml(KC.tips.lines) + '</span><span class="lg-item">' + glyph("rect") + '作業</span><span class="lg-item">' + glyph("doc") + "情報</span>" + lines + "</div>";
    var roles = Object.keys(KC.cls_labels).filter(function (c) { return G.nodes.some(function (n) { return lookOf(n) === c; }); });
    if (roles.length) html += '<div class="legend-row"><span class="legend-title">色</span>' + roles.map(function (c) { return '<span class="legend-chip lg-' + c + '">' + escHtml(KC.cls_labels[c]) + "</span>"; }).join("") + "</div>";
    var media = (KC.vocab.media || []).filter(function (r) { return G.nodes.some(function (n) { return typeOf(n) === "info" && (n.medium || "unknown") === r.key; }); });
    if (media.length) html += '<div class="kind-legend"><span class="legend-title">媒体</span>' + media.map(function (r) {
      return '<span class="kind-chip">' + glyph(r.shape) + '<i class="bi ' + r.icon + " fi m-" + r.key + '"></i>' + escHtml(r.label) + "</span>";
    }).join("") + "</div>";
    var usedMethods = {};
    G.edges.forEach(function (e) { var r = edgeMethodRow(e); if (r && r.icon) usedMethods[r.key] = true; });
    var methods = (KC.vocab.methods || []).filter(function (r) { return usedMethods[r.key]; });
    var guessed = G.edges.some(function (e) { return e.method_guess && edgeMethodRow(e); });
    if (methods.length) html += '<div class="kind-legend"><span class="legend-title">方法' + (guessed ? tipHtml(KC.tips.guess) : "") + '</span>' + methods.map(function (r) {
      return '<span class="kind-chip"><i class="bi ' + r.icon + ' fi fl"></i>' + escHtml(r.label) + "</span>";
    }).join("") + "</div>";
    var actors = (KC.vocab.actors || []).filter(function (r) { return G.nodes.some(function (n) { return typeOf(n) === "work" && (n.cls === "work" || n.cls === "warn") && n.actor === r.key && n.who_state !== "unconfirmed"; }); });
    var unconf = G.nodes.some(function (n) { return typeOf(n) === "work" && n.cls === "work" && (n.who_state === "unconfirmed" || !n.actor); });
    if (actors.length || unconf) html += '<div class="kind-legend"><span class="legend-title">だれ</span>' + actors.map(function (r) {
      return '<span class="kind-chip"><i class="bi ' + r.icon + " fi a-" + r.key + '"></i>' + escHtml(r.label) + "</span>";
    }).join("") + (unconf ? '<span class="kind-chip"><i class="bi bi-question-circle fi who-unconfirmed"></i>だれ未確認</span>' : "") + "</div>";
    box.innerHTML = html;
  }
  var classifySeq = {};
  async function classify(list) {
    // 送った時点の中身を覚えておき、返ってくるまでに変わった箱・後から送り直した箱には当てない
    var sent = {};
    list.forEach(function (n) { classifySeq[n.id] = (classifySeq[n.id] || 0) + 1; sent[n.id] = { seq: classifySeq[n.id], type: typeOf(n), text: n.text, who: n.who || "" }; });
    try {
      var j = await sendJson(KC.classify_url, { items: list.map(function (n) { return { id: n.id, type: typeOf(n), text: n.text, who: n.who || "", workplace: n.group_title || "" }; }) });
      var changed = false;
      (j.items || []).forEach(function (it) {
        var n = nodeById(it.id), was = sent[it.id];
        if (!n || !was || classifySeq[n.id] !== was.seq || typeOf(n) !== was.type || n.text !== was.text || (n.who || "") !== was.who) return;
        if (typeOf(n) === "info") { if (!n.medium_edited && n.medium !== it.medium) { n.medium = it.medium; changed = true; } }
        else if (!n.actor_locked) { n.actor = it.actor; n.who_state = it.who_state; if (it.who) n.who = it.who; changed = true; }
        else if (it.who && it.who !== n.who) { n.who = it.who; changed = true; }
      });
      if (!changed) return;
      // 判定の結果は直前の操作の一部として履歴に入れる（元に戻す・やり直しで消えないように）
      if (historyIndex >= 0) history[historyIndex] = snapshot();
      updateDirty();
      if (editingId) { drawEdges(); renderLegend(); } else renderAll();
      if (popNodeId) refreshNodePopover();
    } catch (e) { setStatus("種類の判定に失敗しました（通信状態を確認してください）"); }
  }
  var meta = {};
  var view = { x: 40, y: 40, zoom: 1 };
  var history = [], historyIndex = -1, MAX_HISTORY = 60;
  var savedSnapshot = null, dirty = false;
  var selected = [], selectedEdge = null;
  // いま続いている操作（move: 箱を動かす / pan: 画面を動かす / select: 範囲で選ぶ / link: 線を引く / reattach: 線の端をつなぎ替える）
  var gesture = null;
  var linkSource = null, editingId = null, pendingNew = null;
  var popNodeId = null, popEdgeId = null;

  function nodeById(id) { for (var i = 0; i < G.nodes.length; i++) if (G.nodes[i].id === id) return G.nodes[i]; return null; }
  function edgeById(id) { for (var i = 0; i < G.edges.length; i++) if (G.edges[i].id === id) return G.edges[i]; return null; }
  // 線の見えている向き（向きを反転した線は to から from へ）
  function tailOf(e) { return e.reversed ? e.to : e.from; }
  function headOf(e) { return e.reversed ? e.from : e.to; }
  function nodeEl(id) { return els.nodes.querySelector('[data-id="' + CSS.escape(id) + '"]'); }
  function toCanvas(clientX, clientY) {
    var r = els.container.getBoundingClientRect();
    return { x: (clientX - r.left - view.x) / view.zoom, y: (clientY - r.top - view.y) / view.zoom };
  }
  function applyView() {
    els.canvas.style.transform = "translate(" + view.x + "px, " + view.y + "px) scale(" + view.zoom + ")";
    if (els.zoomLabel) els.zoomLabel.textContent = Math.round(view.zoom * 100) + "%";
  }
  function setMode(text) { els.mode.textContent = text || ""; els.mode.style.display = text ? "block" : "none"; }
  // 少しのあいだだけ出す案内
  function flash(text, ms) {
    setMode(text);
    setTimeout(function () { if (els.mode.textContent === text) setMode(""); }, ms || 1800);
  }
  function setStatus(text) { if (els.status) els.status.textContent = text || ""; }
  function newId(prefix) { return prefix + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 7); }

  function snapshot() { return JSON.stringify(G); }
  function pushHistory() {
    if (HOSTED) { if (host) host.changed(); return; }
    history = history.slice(0, historyIndex + 1);
    history.push(snapshot());
    if (history.length > MAX_HISTORY) history.shift(); else historyIndex++;
    updateButtons();
    updateDirty();
  }
  function restore(snap) {
    G = JSON.parse(snap);
    selected = []; selectedEdge = null;
    closePopovers();
    endGesture();
    if (linkSource) cancelLink();
    renderAll();
    updateDirty();
  }
  function undo() {
    if (HOSTED) { if (host && host.undo) host.undo(); return; }
    if (historyIndex <= 0) return;
    historyIndex--; restore(history[historyIndex]); updateButtons();
  }
  function redo() { if (HOSTED || historyIndex >= history.length - 1) return; historyIndex++; restore(history[historyIndex]); updateButtons(); }
  function updateButtons() { if (!els.undo) return; els.undo.disabled = historyIndex <= 0; els.redo.disabled = historyIndex >= history.length - 1; }
  function updateDirty() {
    if (HOSTED) return;
    dirty = savedSnapshot !== null && snapshot() !== savedSnapshot;
    document.title = (dirty ? "* " : "") + document.title.replace(/^\* /, "");
    if (dirty) setStatus("未保存の変更があります");
    else if (meta.saved_at) setStatus("保存済み（" + meta.saved_at + "）");
    else setStatus("自動生成（未保存）");
  }

  function renderAll() {
    els.nodes.innerHTML = "";
    G.nodes.forEach(function (n) { els.nodes.appendChild(createNodeEl(n)); });
    drawEdges();
    renderLegend();
  }

  function createNodeEl(n) {
    var type = typeOf(n), shape = shapeOf(n), ic = iconOf(n);
    var div = uiEl("div", "fe-node fe-type-" + type + " fe-cls-" + lookOf(n) + " fe-shape-" + shape + (n.source === "manual" ? " fe-manual" : "")
      + (n.step ? " fe-step" : "") + (n.isNew ? " fe-new" : "") + (hiddenNode(n) ? " fe-hide" : ""));
    div.dataset.id = n.id;
    if (SHAPE_PATHS[shape]) div.appendChild(shapeBg(shape));
    div.style.left = (n.x || 0) + "px";
    div.style.top = (n.y || 0) + "px";
    if (selected.indexOf(n.id) !== -1) div.classList.add("fe-selected");
    if (linkSource === n.id) div.classList.add("fe-link-source");

    // 箱を選ぶと上に出るボタン（線は、ふちの ● から引く）
    var btns = uiEl("div", "fe-btns");
    if (HOSTED) {
      // 手順の箱は、押すと図の上に入力欄が出る（だれが・受け取るもの・渡す相手まで直せる）。ほかの箱は、その場で名前を直す
      if (n.step) btns.appendChild(btn("✎", "この手順を直す（箱を押しても開きます）", "fe-btn-edit", function () { if (host) host.nodeClick(n.id); }));
      else btns.appendChild(btn("✎", "名前を直す（箱をダブルクリックでも）", "fe-btn-edit", function () { startEdit(n.id); }));
      btns.appendChild(btn("✕", "消す（Delete）", "fe-btn-del", function () { deleteNodes([n.id]); }));
    } else {
      if (n.url) btns.appendChild(btn("↗", "案件詳細を開く", "fe-btn-open", function () { window.open(n.url, "_blank"); }));
      btns.appendChild(btn("✎", "名前を直す（箱をダブルクリックでも）", "fe-btn-edit", function () { startEdit(n.id); }));
      btns.appendChild(btn("⚙", "種類・だれ・媒体・色", "fe-btn-color", function (e) { openNodePopover(n.id, e); }));
      btns.appendChild(btn("✕", n.source === "manual" ? "削除（Delete）" : "非表示にする（Delete）", "fe-btn-del", function () { deleteNodes([n.id]); }));
    }
    div.appendChild(btns);
    ["t", "r", "b", "l"].forEach(function (side) {
      var port = uiEl("span", "fe-port");
      port.dataset.side = side;
      port.title = "ここから引っぱると線を引けます（相手の箱の上で離す）";
      port.addEventListener("pointerdown", function (e) {
        if (e.button !== 0 || editingId) return;
        e.preventDefault();
        e.stopPropagation();
        beginLink(n.id, e);
      });
      port.addEventListener("click", function (e) { e.stopPropagation(); });
      div.appendChild(port);
    });

    if (showWho(n)) div.appendChild(uiEl("div", "fe-who", n.who));
    var label = uiEl("div", "fe-label");
    if (n.same) {
      label.appendChild(uiEl("i", "bi bi-exclamation-circle-fill fe-icon same-mark")).title = KC.tips.same;
    }
    if (ic[0]) label.appendChild(uiEl("i", "bi " + ic[0] + " fe-icon fi " + ic[1]));
    label.appendChild(uiEl("div", "fe-text", n.text || ""));
    if (STATUS_MARKS[n.cls]) label.appendChild(uiEl("span", "fe-state", STATUS_MARKS[n.cls]));
    div.appendChild(label);
    if (n.group_title && !frameOf(n)) div.appendChild(uiEl("div", "fe-sub", n.group_title));  // 置き場所の枠で囲む箱には、置き場所の名前を書かない
    if (n.text_edited) div.appendChild(uiEl("span", "fe-edited", "✎")).title = "名前を手で修正";

    div.addEventListener("dblclick", function (e) {
      if (editingId === n.id || e.target.closest(".fe-btns, .fe-port")) return;
      e.stopPropagation();
      if (HOSTED && n.step) return;  // 手順の箱は、押して出る入力欄で直す
      startEdit(n.id);
    });
    div.addEventListener("pointerdown", function (e) {
      if (editingId === n.id) return;
      if (e.button !== 0) return;
      if (linkSource) return;
      e.preventDefault();
      e.stopPropagation();
      closePopovers();
      if (e.shiftKey) { toggleSelect(n.id); return; }
      if (selected.indexOf(n.id) === -1 || selectedEdge) selectOnly(n.id);
      var start = toCanvas(e.clientX, e.clientY);
      var origin = {};
      selected.forEach(function (id) { var m = nodeById(id); if (m) origin[id] = { x: m.x, y: m.y }; });
      gesture = { kind: "move", startX: start.x, startY: start.y, origin: origin, moved: false, id: n.id };
      els.container.classList.add("fe-moving");
    });
    // ● をクリックしただけのとき（引っぱらなかったとき）は、相手の箱をクリックして線を引く
    div.addEventListener("click", function (e) {
      e.stopPropagation();
      if (linkSource && linkSource !== n.id) { createLink(linkSource, n.id); }
      else if (linkSource === n.id) { cancelLink(); }
    });
    return div;
  }

  function btn(label, title, cls, onClick) {
    var b = uiEl("button", "fe-btn " + cls, label);
    b.type = "button";
    b.title = title;
    b.addEventListener("pointerdown", function (e) { e.stopPropagation(); e.preventDefault(); });
    b.addEventListener("click", function (e) { e.stopPropagation(); onClick(e); });
    return b;
  }

  function bounds(id) {
    var n = nodeById(id), el = nodeEl(id);
    if (!n || !el) return null;
    var w = el.offsetWidth, h = el.offsetHeight;
    return { cx: n.x + w / 2, cy: n.y + h / 2, rx: w / 2, ry: h / 2, w: w, h: h, doc: shapeOf(n) === "doc" };
  }
  function pointBox(pt) { return { cx: pt.x, cy: pt.y, rx: 0, ry: 0 }; }  // 引いている途中の線の先（ポインター）

  // 線は箱のふちから出入りさせる（箱は線より上に重なるので、ふちより内側で止めると矢印の先が隠れる）。
  // 左右に離れた箱どうしは左右のふち、上下に並ぶ箱どうしは上下のふちを使い、ふちに直角に出入りさせる
  var TIP_GAP = 2;  // 矢印の先は、ふちの少し手前で止める
  function clampAbs(v, m) { return v > m ? m : v < -m ? -m : v; }
  function rim(A, B, gap) {
    var dx = B.cx - A.cx, dy = B.cy - A.cy;
    var gapX = Math.abs(dx) - A.rx - B.rx, gapY = Math.abs(dy) - A.ry - B.ry, p;
    if (gapX >= 0 || gapX >= gapY) {
      var sx = dx < 0 ? -1 : 1;
      p = { x: A.cx + sx * A.rx, y: A.cy + (dx ? clampAbs(dy * A.rx / Math.abs(dx), 0.6 * A.ry) : 0), nx: sx, ny: 0 };
    } else {
      var sy = dy < 0 ? -1 : 1;
      p = { x: A.cx + (dy ? clampAbs(dx * A.ry / Math.abs(dy), 0.6 * A.rx) : 0), y: A.cy + sy * A.ry, nx: 0, ny: sy };
      // 書類の形は下が波なので、下のふちは波の上にする（SHAPE_PATHS.doc の波を正弦波で近似）
      if (sy > 0 && A.doc) p.y = A.cy - A.ry + A.h * (0.84 + 0.105 * Math.sin(Math.PI * (1 - 2 * (p.x - A.cx + A.rx) / A.w)));
    }
    p.x += p.nx * gap;
    p.y += p.ny * gap;
    return p;
  }
  function link(A, B) {
    if (!A || !B) return null;
    var s = rim(A, B, 0), e = rim(B, A, TIP_GAP);
    return { x1: s.x, y1: s.y, x2: e.x, y2: e.y, n1: [s.nx, s.ny], n2: [e.nx, e.ny] };
  }
  function endpoints(aId, bId) { return link(bounds(aId), bounds(bId)); }

  function curve(p) {
    var k1 = Math.max(30, Math.abs(p.n1[0] ? p.x2 - p.x1 : p.y2 - p.y1) / 2);
    var k2 = Math.max(30, Math.abs(p.n2[0] ? p.x2 - p.x1 : p.y2 - p.y1) / 2);
    var c1x = p.x1 + p.n1[0] * k1, c1y = p.y1 + p.n1[1] * k1, c2x = p.x2 + p.n2[0] * k2, c2y = p.y2 + p.n2[1] * k2;
    return { d: "M " + p.x1 + " " + p.y1 + " C " + c1x + " " + c1y + ", " + c2x + " " + c2y + ", " + p.x2 + " " + p.y2,
      mx: 0.125 * p.x1 + 0.375 * c1x + 0.375 * c2x + 0.125 * p.x2,
      my: 0.125 * p.y1 + 0.375 * c1y + 0.375 * c2y + 0.125 * p.y2 };
  }

  function svgEl(tag, attrs) {
    var el = document.createElementNS("http://www.w3.org/2000/svg", tag);
    Object.keys(attrs || {}).forEach(function (k) { el.setAttribute(k, attrs[k]); });
    return el;
  }
  function tspan(parent, attrs, text) { parent.appendChild(svgEl("tspan", attrs)).textContent = text; }

  // ---------- 置き場所の枠（聞き取りの流れ図）: 同じ置き場所にあるものを1つの枠で囲む。箱を動かすと、枠もついてくる ----------
  var FRAME_PAD = 12, FRAME_TOP = 28, frameBoxes = [];  // frameBoxes: いま描いている枠の範囲（新しい箱を、枠の中に置かないために覚える）
  function frameOf(n) { return n.group && G.frames ? G.frames[n.group] || null : null; }
  // まだ出していない箱・線（育つ様子を、手順1つずつ出していく途中）
  function hiddenNode(n) { return (n.at || 0) > revealUpto; }
  function hiddenEdge(e) {
    var a = nodeById(e.from), b = nodeById(e.to);
    return (e.at || 0) > revealUpto || !a || !b || hiddenNode(a) || hiddenNode(b);
  }
  function drawFrames() {
    var layer = document.getElementById("fe-frames"), frames = G.frames || {};
    if (!layer) return;
    layer.innerHTML = "";
    frameBoxes = [];
    Object.keys(frames).forEach(function (key) {
      var box = null;
      G.nodes.forEach(function (n) {
        var b = n.group === key && !hiddenNode(n) ? bounds(n.id) : null;
        if (!b) return;
        box = { l: Math.min(box ? box.l : Infinity, n.x), t: Math.min(box ? box.t : Infinity, n.y), r: Math.max(box ? box.r : -Infinity, n.x + b.w), b: Math.max(box ? box.b : -Infinity, n.y + b.h) };
      });
      if (!box) return;
      var x = box.l - FRAME_PAD, y = box.t - FRAME_TOP;
      frameBoxes.push({ x: x, y: y, w: box.r - box.l + FRAME_PAD * 2, h: box.b - box.t + FRAME_TOP + FRAME_PAD });
      layer.appendChild(svgEl("rect", { x: x, y: y, width: box.r - box.l + FRAME_PAD * 2, height: box.b - box.t + FRAME_TOP + FRAME_PAD, rx: 10, "class": "fe-frame" }));
      var t = svgEl("text", { x: x + 10, y: y + 18, "class": "fe-frame-title" });
      var mark = frames[key].icon ? iconGlyph(frames[key].icon) : "";
      if (mark) tspan(t, { "class": "fe-frame-icon" }, mark);
      tspan(t, mark ? { dx: 4 } : {}, frames[key].title || "");
      layer.appendChild(t);
    });
  }

  function drawEdges() {
    drawFrames();
    els.edges.innerHTML = "";
    G.edges.forEach(function (e) {
      if (hiddenEdge(e)) return;
      var p = endpoints(tailOf(e), headOf(e));
      if (!p) return;
      var c = curve(p);
      var type = e.type === "work" ? "work" : "info";
      var g = svgEl("g", { "class": "fe-edge-group" + (e.id === selectedEdge ? " fe-edge-selected" : ""), "data-id": e.id });
      var hit = svgEl("path", { d: c.d, "class": "fe-hit" });
      var path = svgEl("path", { d: c.d, "class": "fe-edge fe-type-" + type + (e.inferred ? " fe-inferred" : "") + (e.source === "manual" ? " fe-src-manual" : "") });
      path.setAttribute("marker-end", "url(#fe-arrow-" + type + ")");
      g.appendChild(hit);
      g.appendChild(path);
      var lab = edgeLabel(e);
      if (lab) {
        var t = svgEl("text", { x: c.mx, y: c.my - 4, "class": "fe-edge-label", "text-anchor": "middle" });
        var mr = edgeMethodRow(e), glyph = mr && mr.icon ? iconGlyph(mr.icon) : "", gc = e.method_guess ? "fe-edge-guess" : "";
        if (mr) {
          var before = lab.slice(0, lab.length - mr.label.length);
          if (before) tspan(t, {}, before);
          if (glyph) tspan(t, { "class": ("fe-edge-icon " + gc).trim() }, glyph);
          tspan(t, glyph ? { dx: 2, "class": gc } : { "class": gc }, mr.label);
        } else {
          t.textContent = lab;
        }
        g.appendChild(t);
      }
      g.addEventListener("click", function (ev) { ev.stopPropagation(); selectEdge(e.id); openEdgePopover(e.id, ev); });
      els.edges.appendChild(g);
    });
    drawGrips();
  }

  // 選んだ線の両端に出す ●（つまんで別の箱の上で離すと、つなぎ替える）
  function drawGrips() {
    els.grips.innerHTML = "";
    var e = selectedEdge ? edgeById(selectedEdge) : null;
    if (!e) { selectedEdge = null; return; }
    var p = endpoints(tailOf(e), headOf(e));
    if (!p) return;
    [["tail", p.x1, p.y1, "線の出どころ"], ["head", p.x2, p.y2, "線の行き先"]].forEach(function (row) {
      var grip = uiEl("span", "fe-grip fe-grip-" + row[0]);
      grip.style.left = row[1] + "px";
      grip.style.top = row[2] + "px";
      grip.title = row[3] + "。つまんで別の箱の上で離すと、つなぎ替えます";
      grip.addEventListener("pointerdown", function (ev) {
        if (ev.button !== 0) return;
        ev.preventDefault();
        ev.stopPropagation();
        beginReattach(e.id, row[0]);
      });
      els.grips.appendChild(grip);
    });
  }

  function updateNodePositions(ids) {
    (ids || G.nodes.map(function (n) { return n.id; })).forEach(function (id) {
      var n = nodeById(id), el = nodeEl(id);
      if (n && el) { el.style.left = n.x + "px"; el.style.top = n.y + "px"; }
    });
  }

  function paintSelection() {
    els.nodes.querySelectorAll(".fe-node").forEach(function (el) { el.classList.toggle("fe-selected", selected.indexOf(el.dataset.id) !== -1); });
  }
  function selectOnly(id) {
    selected = id ? [id] : [];
    paintSelection();
    dropEdgeSelection();
  }
  function selectEdge(id) {
    selected = [];
    paintSelection();
    selectedEdge = id;
    drawEdges();
  }
  // 箱を選んだら、選んでいた線は外す（Delete で箱だけ消え、線が選ばれたまま残らないように）
  function dropEdgeSelection() { if (selectedEdge) { selectedEdge = null; drawEdges(); } }
  function toggleSelect(id) {
    var i = selected.indexOf(id);
    if (i === -1) selected.push(id); else selected.splice(i, 1);
    var el = nodeEl(id);
    if (el) el.classList.toggle("fe-selected", i === -1);
    dropEdgeSelection();
  }
  function selectInRect(r) {
    dropEdgeSelection();
    selected = [];
    G.nodes.forEach(function (n) {
      var b = bounds(n.id);
      if (!b) return;
      var left = n.x * view.zoom + view.x, top = n.y * view.zoom + view.y;
      var right = left + b.w * view.zoom, bottom = top + b.h * view.zoom;
      if (left < r.right && right > r.left && top < r.bottom && bottom > r.top) selected.push(n.id);
    });
    paintSelection();
  }

  function startEdit(id) {
    var n = nodeById(id), el = nodeEl(id);
    if (!n || !el) return;
    var text = el.querySelector(".fe-text");
    editingId = id;
    text.contentEditable = "true";
    text.classList.add("fe-editing");
    text.focus();
    var range = document.createRange();
    range.selectNodeContents(text);
    var sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(range);
    var done = false;
    function finish(cancel) {
      if (done) return;
      done = true;
      text.contentEditable = "false";
      text.classList.remove("fe-editing");
      if (editingId === id) editingId = null;
      if (!nodeById(id)) return;  // 編集中に ✕ で消した箱（あとから blur が来ても、名前を直したことにしない）
      var value = text.textContent.trim();
      if (HOSTED && n.fresh) {
        // 足したばかりの箱は、名前を入れたところで図に入れる（名前を入れずにやめたら、足さなかったことにする）
        delete n.fresh;
        if (cancel || !value || value === n.text) { dropNode(id); selected = []; renderAll(); return; }
        n.text = value;
        renderAll();
        pushHistory();
        return;
      }
      if (!cancel && value && value !== n.text) {
        n.text = value;
        n.text_edited = true;
        renderAll();
        pushHistory();
        if (!HOSTED && typeOf(n) === "info" && !n.medium_edited) classify([n]);
      } else {
        renderAll();
      }
    }
    text.addEventListener("blur", function () { finish(false); }, { once: true });
    text.addEventListener("keydown", function (e) {
      if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); text.blur(); }
      if (e.key === "Escape") { e.preventDefault(); finish(true); }
    });
  }

  function addNode(x, y, type, noHistory) {
    type = type === "info" ? "info" : "work";
    var n = { id: newId("m_"), text: type === "info" ? "新しい情報" : "新しい作業", type: type, cls: type === "info" ? "source" : "work",
      medium: type === "info" ? "unknown" : "", actor: "", who: "", who_state: type === "work" ? "unconfirmed" : "", group: null, group_title: null, url: null,
      source: "manual", x: x, y: y, color: null, text_edited: false };
    if (HOSTED) n.fresh = true;
    G.nodes.push(n);
    els.nodes.appendChild(createNodeEl(n));
    selectOnly(n.id);
    drawEdges();
    if (!noHistory && !HOSTED) pushHistory();
    setTimeout(function () { startEdit(n.id); }, 50);
    return n;
  }

  // 手で引いた線（ラベル・方法・引き継ぎ方はまだない）。線の端をつなぎ替えるときも、この形から作る
  function manualEdge(from, to, type) {
    return { id: from + "->" + to, from: from, to: to, label: "", type: type, method: "", handoff: "", show_method: false, inferred: false, source: "manual", reversed: false, label_edited: false };
  }
  function pushManualEdge(from, to, type) { G.edges.push(manualEdge(from, to, type)); }
  // 図から外した自動生成の線は、非表示の一覧に入れる（再生成しても出てこないように。手で引いた線は入れない）
  function suppressEdge(e) { if (e.source !== "manual" && G.suppressed_edges.indexOf(e.id) === -1) G.suppressed_edges.push(e.id); }
  // 非表示にした線と同じ線（同じ箱から同じ箱へ）を手で引いたら、非表示の一覧から外す
  function unsuppressEdge(id) { var i = G.suppressed_edges.indexOf(id); if (i !== -1) G.suppressed_edges.splice(i, 1); }

  // 新しい箱を置く。fromId があれば、その箱から線でつなぐ（箱と線を1回の「元に戻す」で消せるよう、履歴は線を足してから積む）
  function addAt(pt, type, fromId) {
    var p = fromId ? nodeById(fromId) : null;
    var n = addNode(Math.round(pt.x - 50), Math.round(pt.y - 18), type, true);
    if (p) pushManualEdge(fromId, n.id, typeOf(p) === "work" && type === "work" ? "work" : "info");
    drawEdges();
    if (!HOSTED) pushHistory();
  }
  // 「何を置きますか」（作業か情報か）を、その場所に出す
  function openNewPopover(ev, pt, fromId) {
    closePopovers();
    pendingNew = { x: pt.x, y: pt.y, from: fromId || null };
    var A = fromId ? bounds(fromId) : null;
    if (A) drawTemp(link(A, pointBox(pt)));
    placePopover(els.newPop, ev);
  }

  // 箱と、その箱につながる線を図から外す（自動生成の箱は非表示の一覧に入れる）
  function dropNode(id) {
    var n = nodeById(id);
    if (!n) return false;
    if (n.source !== "manual" && G.suppressed_nodes.indexOf(id) === -1) G.suppressed_nodes.push(id);
    G.nodes = G.nodes.filter(function (m) { return m.id !== id; });
    G.edges = G.edges.filter(function (e) { return e.from !== id && e.to !== id; });
    return true;
  }

  // 箱をまとめて消す（選択からも外す）
  function deleteNodes(ids) {
    var gone = ids.filter(function (id) { return dropNode(id); });
    if (!gone.length) return;
    if (gone.indexOf(editingId) !== -1) editingId = null;  // 名前の編集中に ✕ で消したとき（blur が来ないブラウザーでも、● などが効かなくならないように）
    selected = selected.filter(function (s) { return gone.indexOf(s) === -1; });
    closePopovers();
    renderAll();
    pushHistory();
  }

  function deleteEdge(id) {
    var e = edgeById(id);
    if (!e) return;
    suppressEdge(e);
    G.edges = G.edges.filter(function (x) { return x.id !== id; });
    if (selectedEdge === id) selectedEdge = null;
    closePopovers();
    drawEdges();
    pushHistory();
  }

  function reverseEdge(id) {
    var e = edgeById(id);
    if (!e) return;
    e.reversed = !e.reversed;
    drawEdges();
    pushHistory();
  }

  function setEdgeLabel(id, label) {
    var e = edgeById(id);
    if (!e || e.label === label) return;
    e.label = label;
    e.label_edited = true;
    drawEdges();
    pushHistory();
  }

  // ポインターの下にある箱の id（なければ null）
  function nodeAt(clientX, clientY) {
    var el = document.elementFromPoint(clientX, clientY);
    el = el && el.closest ? el.closest(".fe-node") : null;
    return el && els.nodes.contains(el) ? el.dataset.id : null;
  }
  // 線を結べないときの理由（結べるなら ""）。ignoreId は、つなぎ替えている線
  function linkError(from, to, ignoreId) {
    var na = nodeById(from), nb = nodeById(to);
    if (!na || !nb || from === to) return "同じ箱には結べません";
    if (typeOf(na) === "info" && typeOf(nb) === "info") return "情報どうしは結べません。間に作業を置いてください";
    var same = false, opposite = false;
    G.edges.forEach(function (e) {
      if (e.id === ignoreId) return;
      if (tailOf(e) === from && headOf(e) === to) same = true;
      else if (e.id === from + "->" + to) opposite = true;
    });
    if (same) return "この矢印はすでにあります";
    return opposite ? "逆向きの矢印がすでにあります（線をクリックして「向きを反転」で変えられます）" : "";
  }
  // 引いている線の行き先の箱に、結べる・結べないの色を付ける
  function markTarget(id, bad) {
    els.nodes.querySelectorAll(".fe-link-ok, .fe-link-bad").forEach(function (el) { el.classList.remove("fe-link-ok", "fe-link-bad"); });
    var el = id ? nodeEl(id) : null;
    if (el) el.classList.add(bad ? "fe-link-bad" : "fe-link-ok");
  }

  // ● を押したところから線を引きはじめる
  function beginLink(id, ev) {
    closePopovers();
    if (linkSource) cancelLink();
    selectOnly(null);
    linkSource = id;
    els.canvas.classList.add("fe-linking");
    els.nodes.querySelectorAll(".fe-node").forEach(function (el) { el.classList.toggle("fe-link-source", el.dataset.id === id); });
    gesture = { kind: "link", x0: ev.clientX, y0: ev.clientY, moved: false };
    setMode("相手の箱の上で離すと線を引きます。何もない所で離すと、新しい箱ができます（Esc で中止）");
  }
  // 線の端の ● をつまんで、つなぎ替えはじめる
  function beginReattach(edgeId, end) {
    var e = edgeById(edgeId);
    if (!e) return;
    var a = tailOf(e), b = headOf(e);
    closePopovers();
    gesture = { kind: "reattach", edge: edgeId, end: end, fixed: end === "tail" ? b : a };
    els.canvas.classList.add("fe-linking");
    var g = els.edges.querySelector('[data-id="' + CSS.escape(edgeId) + '"]');
    if (g) g.classList.add("fe-edge-moving");
    els.grips.innerHTML = "";
    setMode("つなぎ替える先の箱の上で離してください（Esc で中止）");
  }
  // 続いている操作をやめる（つなぎ替えの途中なら、仮の線と案内も消す。線を引いている途中なら、それらは cancelLink が消す）
  function endGesture() {
    var g = gesture;
    gesture = null;
    els.container.classList.remove("fe-panning", "fe-moving");
    els.selection.style.display = "none";
    if (g && g.kind === "reattach") {
      els.canvas.classList.remove("fe-linking");
      els.temp.innerHTML = "";
      markTarget(null);
      setMode("");
      drawEdges();
    }
  }

  function cancelLink() {
    linkSource = null;
    els.canvas.classList.remove("fe-linking");
    els.nodes.querySelectorAll(".fe-link-source").forEach(function (el) { el.classList.remove("fe-link-source"); });
    markTarget(null);
    els.temp.innerHTML = "";
    setMode("");
  }

  // 引いている途中の仮の線（p がなければ消すだけ）
  function drawTemp(p) {
    els.temp.innerHTML = "";
    if (p) els.temp.appendChild(svgEl("path", { d: curve(p).d, "class": "fe-temp-line", "marker-end": "url(#fe-arrow-temp)" }));
  }

  function createLink(from, to) {
    var na = nodeById(from), nb = nodeById(to);
    if (!na || !nb) { cancelLink(); return; }
    var why = linkError(from, to);
    cancelLink();
    if (why) { flash(why, 2600); return; }
    var id = from + "->" + to;
    unsuppressEdge(id);
    pushManualEdge(from, to, typeOf(na) === "work" && typeOf(nb) === "work" ? "work" : "info");
    selectEdge(id);  // 引いた線を選んだままにする（端の ● ですぐつなぎ替えられ、Delete で消せる）
    pushHistory();
  }

  // 線の端（tail: 出どころ / head: 行き先）を、別の箱につなぎ替える。自動生成の線は非表示にして、同じ中身の手の線に置き換える
  function reattachEdge(id, end, target) {
    var e = edgeById(id);
    if (!e || !nodeById(target)) return false;
    var a = tailOf(e), b = headOf(e);
    var from = end === "tail" ? target : a, to = end === "head" ? target : b;
    if (from === a && to === b) return false;
    var why = linkError(from, to, id);
    if (why) { flash(why, 2600); return false; }
    var work = typeOf(nodeById(from)) === "work" && typeOf(nodeById(to)) === "work";
    var moved = manualEdge(from, to, work ? "work" : "info");
    moved.label = e.label || ""; moved.label_edited = !!e.label_edited;
    if ((e.type === "work") === work) {  // 線の種類が変わらなければ、方法・引き継ぎ方もそのまま持っていく
      moved.method = e.method || ""; moved.show_method = !!e.show_method; moved.method_edited = !!e.method_edited;
      moved.handoff = e.handoff || ""; moved.handoff_edited = !!e.handoff_edited;
    }
    suppressEdge(e);
    G.edges = G.edges.filter(function (x) { return x !== e; });
    unsuppressEdge(moved.id);
    G.edges.push(moved);
    selectedEdge = moved.id;
    return true;
  }

  function placePopover(pop, ev) {
    var r = els.container.getBoundingClientRect();
    pop.classList.add("fe-show");
    var x = Math.min(ev.clientX - r.left + 8, r.width - pop.offsetWidth - 4), y = Math.min(ev.clientY - r.top + 8, r.height - pop.offsetHeight - 4);
    pop.style.left = Math.max(4, x) + "px";
    pop.style.top = Math.max(4, y) + "px";
  }
  function closePopovers() {
    // 入力中の だれ・線のメモ は閉じる前に確定する（change を先に起こす）
    var a = document.activeElement;
    if (a && (a === els.whoInput || a === els.edgeLabel)) a.blur();
    els.nodePop.classList.remove("fe-show");
    els.edgePop.classList.remove("fe-show");
    els.newPop.classList.remove("fe-show");
    wbPop.classList.remove("fe-show");
    popNodeId = null; popEdgeId = null;
    if (pendingNew) { pendingNew = null; els.temp.innerHTML = ""; }
  }
  function fillSelect(sel, first, rows) {
    sel.innerHTML = "";
    first.concat(rows).forEach(function (o) { var op = uiEl("option", null, o[1]); op.value = o[0]; sel.appendChild(op); });
  }
  fillSelect(els.actorSelect, [["", "自動（名前から）"]], (KC.vocab.actors || []).map(function (r) { return [r.key, r.label]; }));
  fillSelect(els.mediumSelect, [["", "自動（名前から）"]], (KC.vocab.media || []).map(function (r) { return [r.key, r.label]; }));
  fillSelect(els.methodSelect, [["", "自動"], ["-", "なし（書かない）"]], (KC.vocab.methods || []).map(function (r) { return [r.key, r.label]; }));
  fillSelect(els.handoffSelect, [["", "自動"], ["-", "未設定"]], [["push", KC.vocab.handoff.push.label], ["pull", KC.vocab.handoff.pull.label], ["none", "引き継ぎなし（同じ人）"]]);
  // 箱の色は凡例の色（役割の色）からだけ選べる。箱の種類（作業・情報）に合う色だけを出す
  var colorBox = document.getElementById("fe-colors");
  Object.keys(KC.cls_labels).forEach(function (c) {
    var b = colorBox.appendChild(uiEl("button", "legend-chip lg-" + c + " fe-color", KC.cls_labels[c]));
    b.type = "button";
    b.dataset.color = c;
  });
  var colorReset = colorBox.appendChild(uiEl("button", "btn btn-link btn-sm fe-color-reset", "元の色に戻す"));
  colorReset.type = "button";
  colorReset.dataset.color = "";
  function refreshNodePopover() {
    var n = nodeById(popNodeId);
    if (!n) return;
    var type = typeOf(n), look = lookOf(n);
    els.typeRow.style.display = n.source === "manual" ? "flex" : "none";
    els.typeRow.querySelectorAll("[data-type]").forEach(function (b) { b.classList.toggle("active", b.dataset.type === type); });
    colorBox.querySelectorAll(".fe-color").forEach(function (b) {
      b.hidden = KC.cls_type[b.dataset.color] !== type;
      b.classList.toggle("active", b.dataset.color === look);
    });
    colorReset.hidden = look === (n.cls || (type === "info" ? "source" : "work"));
    els.whoRow.style.display = type === "work" && ["task", "done", "hold", "abolished", "pending"].indexOf(n.cls) === -1 ? "block" : "none";
    if (document.activeElement !== els.whoInput) els.whoInput.value = n.who || "";
    els.actorSelect.value = n.actor_locked ? (n.actor || "") : "";
    els.mediumRow.style.display = type === "info" ? "block" : "none";
    els.mediumSelect.value = n.medium_edited ? (n.medium || "") : "";
  }
  function openNodePopover(id, ev) {
    closePopovers();
    if (!nodeById(id)) return;
    popNodeId = id;
    refreshNodePopover();
    placePopover(els.nodePop, ev);
  }
  function openEdgePopover(id, ev) {
    closePopovers();
    var e = edgeById(id);
    if (!e) return;
    popEdgeId = id;
    var work = e.type === "work";
    els.edgeLabel.value = e.label || "";
    els.edgeType.textContent = work ? "仕事の流れ（作業 → 作業）" : "情報の流れ";
    els.methodRow.style.display = work ? "none" : "block";
    els.handoffRow.style.display = work ? "block" : "none";
    els.methodSelect.value = e.method_edited ? (e.method || "-") : "";
    els.handoffSelect.value = e.handoff_edited ? (e.handoff || "-") : "";
    placePopover(els.edgePop, ev);
  }

  colorBox.addEventListener("click", function (ev) {
    var b = ev.target.closest("button"), n = nodeById(popNodeId);
    if (!b || !n) return;
    var c = b.dataset.color || null;
    if (c && KC.cls_type[c] !== typeOf(n)) return;
    if (c === n.cls) c = null;  // 元の役割と同じ色なら、手で選んだ色はなくす（業務が完了したときなどに元の色が変わるように）
    if ((n.color || null) === c) return;
    n.color = c;
    var el = nodeEl(n.id);
    if (el) el.replaceWith(createNodeEl(n));
    renderLegend();
    refreshNodePopover();
    pushHistory();
  });
  els.typeRow.querySelectorAll("[data-type]").forEach(function (b) {
    b.addEventListener("click", function () {
      var n = nodeById(popNodeId);
      var t = b.dataset.type;
      if (!n || n.source !== "manual" || typeOf(n) === t) return;
      n.type = t;
      n.cls = t === "info" ? "source" : "work";
      n.color = null;  // 色は種類ごとに違うので、元の色に戻す
      n.medium = t === "info" ? "unknown" : "";
      n.medium_edited = false;
      n.actor = ""; n.who = ""; n.who_state = t === "work" ? "unconfirmed" : ""; n.who_edited = false; n.actor_locked = false;
      // 線を直すのは、この箱につながる線だけ（情報どうしになった線は外し、残りは種類を付け直す）
      G.edges = G.edges.filter(function (e) {
        if (e.from !== n.id && e.to !== n.id) return true;
        var x = nodeById(e.from), y = nodeById(e.to);
        if (!x || !y) return true;
        if (typeOf(x) === "info" && typeOf(y) === "info") {
          suppressEdge(e);
          return false;
        }
        e.type = typeOf(x) === "work" && typeOf(y) === "work" ? "work" : "info";
        return true;
      });
      renderAll();
      refreshNodePopover();
      pushHistory();
      classify([n]);
    });
  });
  els.whoInput.addEventListener("change", function () {
    var n = nodeById(popNodeId);
    if (!n) return;
    n.who = els.whoInput.value.trim();
    n.who_edited = true;
    pushHistory();
    // だれの区分を手で選んでいても、名前はサーバーで氏名を置き換えてから使う
    if (n.actor_locked) renderAll();
    classify([n]);
  });
  els.actorSelect.addEventListener("change", function () {
    var n = nodeById(popNodeId);
    if (!n) return;
    var v = els.actorSelect.value;
    n.who_edited = true;
    if (v) { n.actor = v; n.actor_locked = true; n.who_state = v === "unknown" ? "unknown" : "ok"; renderAll(); }
    else { n.actor_locked = false; classify([n]); }
    pushHistory();
  });
  els.mediumSelect.addEventListener("change", function () {
    var n = nodeById(popNodeId);
    if (!n) return;
    var v = els.mediumSelect.value;
    if (v) { n.medium = v; n.medium_edited = true; renderAll(); }
    else { n.medium_edited = false; classify([n]); }
    pushHistory();
  });
  els.methodSelect.addEventListener("change", function () {
    var e = edgeById(popEdgeId);
    if (!e) return;
    var v = els.methodSelect.value;
    if (!v) {
      e.method_edited = false;
      if (e.source === "manual") { e.method = ""; e.show_method = false; e.method_guess = false; }
      else { e.method = e.auto_method || ""; e.show_method = !!e.auto_show_method; e.method_guess = !!e.auto_method_guess; }
    }
    else { e.method = v === "-" ? "" : v; e.show_method = v !== "-"; e.method_edited = true; e.method_guess = false; }
    drawEdges();
    pushHistory();
  });
  els.handoffSelect.addEventListener("change", function () {
    var e = edgeById(popEdgeId);
    if (!e) return;
    var v = els.handoffSelect.value;
    if (!v) { e.handoff_edited = false; e.handoff = e.source === "manual" ? "" : (e.auto_handoff || ""); }
    else { e.handoff = v === "-" ? "" : v; e.handoff_edited = true; }
    drawEdges();
    pushHistory();
  });
  document.getElementById("fe-node-delete").addEventListener("click", function () { if (popNodeId) deleteNodes([popNodeId]); });
  document.getElementById("fe-node-close").addEventListener("click", closePopovers);
  document.getElementById("fe-edge-reverse").addEventListener("click", function () { if (popEdgeId) { reverseEdge(popEdgeId); } });
  document.getElementById("fe-edge-delete").addEventListener("click", function () { if (popEdgeId) deleteEdge(popEdgeId); });
  document.getElementById("fe-edge-close").addEventListener("click", closePopovers);
  els.edgeLabel.addEventListener("change", function () { if (popEdgeId) setEdgeLabel(popEdgeId, els.edgeLabel.value.trim()); });
  els.edgeLabel.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); setEdgeLabel(popEdgeId, els.edgeLabel.value.trim()); closePopovers(); } });
  [els.nodePop, els.edgePop, els.newPop].forEach(function (p) { p.addEventListener("pointerdown", function (e) { e.stopPropagation(); }); });
  els.newPop.querySelectorAll("[data-type]").forEach(function (b) {
    b.addEventListener("click", function () {
      var pn = pendingNew;
      closePopovers();
      if (pn) addAt(pn, b.dataset.type, pn.from);
    });
  });

  // dir: 並べる向き（LR: 横 / TB: 縦）。置き場所の枠があれば、同じ枠の箱をまとめて並べる
  function autoLayout(dir) {
    if (!window.dagre) { if (!HOSTED) alert("自動レイアウト用のライブラリ（dagre）を読み込めませんでした。"); return false; }
    var sizes = {};
    function run(grouped) {
      var g = new dagre.graphlib.Graph(grouped ? { compound: true } : {});
      g.setGraph({ rankdir: dir || "LR", nodesep: HOSTED ? 30 : 28, ranksep: HOSTED ? (dir === "TB" ? 48 : 66) : 90, marginx: 20, marginy: 20 });
      g.setDefaultEdgeLabel(function () { return {}; });
      G.nodes.forEach(function (n) {
        sizes[n.id] = bounds(n.id) || { w: 120, h: 40 };
        g.setNode(n.id, { width: sizes[n.id].w, height: sizes[n.id].h });
        if (grouped && frameOf(n)) { if (!g.hasNode("__f_" + n.group)) g.setNode("__f_" + n.group, {}); g.setParent(n.id, "__f_" + n.group); }
      });
      G.edges.forEach(function (e) {
        var a = tailOf(e), b = headOf(e);
        if (nodeById(a) && nodeById(b)) g.setEdge(a, b);
      });
      dagre.layout(g);
      G.nodes.forEach(function (n) {
        var p = g.node(n.id);
        if (p) { n.x = Math.round(p.x - sizes[n.id].w / 2); n.y = Math.round(p.y - sizes[n.id].h / 2); }
      });
    }
    var grouped = G.nodes.some(function (n) { return !!frameOf(n); });
    try { run(grouped); } catch (err) { if (!grouped) return false; run(false); }  // 枠ごとにまとめて並べられなかったら、枠を気にせず並べる
    updateNodePositions();
    drawEdges();
    return true;
  }

  function placeNewNodes(ids) {
    var placed = G.nodes.filter(function (n) { return n.x !== null && n.x !== undefined && ids.indexOf(n.id) === -1; });
    var maxX = 0, minY = 0;
    placed.forEach(function (n) { var b = bounds(n.id); maxX = Math.max(maxX, n.x + (b ? b.w : 120)); minY = Math.min(minY, n.y); });
    var y = minY;
    ids.forEach(function (id) {
      var n = nodeById(id);
      if (!n) return;
      n.x = maxX + 140;
      n.y = y;
      var b = bounds(id);
      y += (b ? b.h : 40) + 16;
    });
    updateNodePositions(ids);
    drawEdges();
  }

  function fitView() {
    if (!G.nodes.length) return;
    var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    G.nodes.forEach(function (n) {
      var b = bounds(n.id);
      if (!b) return;
      minX = Math.min(minX, n.x); minY = Math.min(minY, n.y);
      maxX = Math.max(maxX, n.x + b.w); maxY = Math.max(maxY, n.y + b.h);
    });
    var cw = els.container.clientWidth, ch = els.container.clientHeight;
    var bw = Math.max(1, maxX - minX), bh = Math.max(1, maxY - minY);
    var z = Math.min(1.2, Math.max(0.2, Math.min((cw - 60) / bw, (ch - 60) / bh)));
    view.zoom = z;
    view.x = (cw - bw * z) / 2 - minX * z;
    view.y = (ch - bh * z) / 2 - minY * z;
    applyView();
  }

  function zoomAt(factor, clientX, clientY) {
    var r = els.container.getBoundingClientRect();
    var cx = (clientX === undefined) ? r.width / 2 : clientX - r.left;
    var cy = (clientY === undefined) ? r.height / 2 : clientY - r.top;
    var nz = Math.min(3, Math.max(0.2, view.zoom * factor));
    view.x = cx - (cx - view.x) * (nz / view.zoom);
    view.y = cy - (cy - view.y) * (nz / view.zoom);
    view.zoom = nz;
    applyView();
  }

  function isEmpty(target) { return target === els.container || target === els.canvas || target === els.nodes || target === els.grips || target.id === "fe-svg"; }
  els.container.addEventListener("pointerdown", function (e) {
    if (e.button !== 0) return;
    if (!isEmpty(e.target)) return;
    closePopovers();
    if (linkSource) { cancelLink(); return; }
    var r = els.container.getBoundingClientRect();
    if (e.shiftKey) {
      gesture = { kind: "select", x0: e.clientX - r.left, y0: e.clientY - r.top };
      els.selection.style.display = "block";
      els.selection.style.left = gesture.x0 + "px"; els.selection.style.top = gesture.y0 + "px";
      els.selection.style.width = "0px"; els.selection.style.height = "0px";
      e.preventDefault();
    } else {
      selectOnly(null);
      gesture = { kind: "pan", startX: e.clientX, startY: e.clientY, vx: view.x, vy: view.y };
      els.container.classList.add("fe-panning");
    }
  });
  // 何もない所をダブルクリックすると、そこに箱を足す
  els.container.addEventListener("dblclick", function (e) {
    if (HOSTED && !G.nodes.length) return;
    if (!isEmpty(e.target) || linkSource) return;
    openNewPopover(e, toCanvas(e.clientX, e.clientY), null);
  });

  // 引いている線を、ポインターの位置（箱の上ならその箱）まで描く
  function trackLine(e, from, to, ignoreId) {
    var t = nodeAt(e.clientX, e.clientY), pt = toCanvas(e.clientX, e.clientY);
    var fixed = from || to, ok = !!t && t !== fixed;
    var bad = ok ? linkError(from || t, to || t, ignoreId) : "";
    markTarget(ok ? t : null, bad);
    if (ok) { drawTemp(endpoints(from || t, to || t)); return; }
    var F = bounds(fixed);
    if (F) drawTemp(from ? link(F, pointBox(pt)) : link(pointBox(pt), F));
  }

  document.addEventListener("pointermove", function (e) {
    var g = gesture;
    if (g && g.kind === "move") {
      var p = toCanvas(e.clientX, e.clientY);
      var dx = p.x - g.startX, dy = p.y - g.startY;
      if (Math.abs(dx) > 1 || Math.abs(dy) > 1) g.moved = true;
      Object.keys(g.origin).forEach(function (id) {
        var n = nodeById(id);
        if (n) { n.x = Math.round(g.origin[id].x + dx); n.y = Math.round(g.origin[id].y + dy); }
      });
      updateNodePositions(Object.keys(g.origin));
      drawEdges();
    } else if (g && g.kind === "pan") {
      view.x = g.vx + (e.clientX - g.startX);
      view.y = g.vy + (e.clientY - g.startY);
      applyView();
    } else if (g && g.kind === "select") {
      var r = els.container.getBoundingClientRect();
      var x = e.clientX - r.left, y = e.clientY - r.top;
      var rect = { left: Math.min(g.x0, x), top: Math.min(g.y0, y), right: Math.max(g.x0, x), bottom: Math.max(g.y0, y) };
      els.selection.style.left = rect.left + "px"; els.selection.style.top = rect.top + "px";
      els.selection.style.width = (rect.right - rect.left) + "px"; els.selection.style.height = (rect.bottom - rect.top) + "px";
      selectInRect(rect);
    } else if (g && g.kind === "reattach") {
      trackLine(e, g.end === "head" ? g.fixed : null, g.end === "tail" ? g.fixed : null, g.edge);
    } else if (linkSource && !pendingNew) {
      if (g && g.kind === "link" && Math.abs(e.clientX - g.x0) + Math.abs(e.clientY - g.y0) > 4) g.moved = true;
      trackLine(e, linkSource, null);
    }
  });

  document.addEventListener("pointerup", function (e) {
    var g = gesture;
    if (!g) return;
    if (g.kind === "move") {
      endGesture();
      if (g.moved) { if (HOSTED) { if (host) host.dragged(); } else pushHistory(); }  // 聞き取りの図: 動かしただけなら、位置を覚えるだけ
      else if (HOSTED && host && !e.shiftKey) host.nodeClick(g.id);  // 動かさずに離した = 箱を押した
      return;
    }
    if (g.kind === "pan" || g.kind === "select") { endGesture(); return; }
    var target = nodeAt(e.clientX, e.clientY), under = document.elementFromPoint(e.clientX, e.clientY);
    if (g.kind === "reattach") {
      endGesture();  // 仮の線と案内を消してから、つなぎ替える（結べない理由の案内を残すため）
      if (target && target !== g.fixed && reattachEdge(g.edge, g.end, target)) { drawEdges(); pushHistory(); }
      return;
    }
    // link: ● から線を引いていた
    gesture = null;
    if (!linkSource) return;  // 離す前に中止した（2本目の指で何もない所に触れたなど）
    if (!g.moved) {  // ● をクリックしただけ → 相手の箱をクリックして結ぶ
      setMode("相手の箱をクリックすると線を引きます（Esc で中止）");
      return;
    }
    var src = linkSource;
    if (target && target !== src) { createLink(src, target); return; }
    cancelLink();
    if (target || !under || !els.container.contains(under) || under.closest(".fe-popover")) return;
    // 何もない所で離した → そこに新しい箱を作ってつなぐ（情報からは作業だけ。作業からは、作業か情報かを選ぶ）
    var pt = toCanvas(e.clientX, e.clientY), from = nodeById(src);
    if (!from) return;
    if (typeOf(from) === "info") addAt(pt, "work", src);
    else openNewPopover(e, pt, src);
  });
  document.addEventListener("pointercancel", function () {
    if (!gesture) return;
    var g = gesture;
    endGesture();
    if (g.kind === "link") cancelLink();
    if (g.kind === "move" && g.moved) { if (HOSTED) { if (host) host.dragged(); } else pushHistory(); }
  });

  els.container.addEventListener("wheel", function (e) {
    if (HOSTED && !e.ctrlKey) return;  // 聞き取りの画面では、ホイールはページのスクロール（Ctrl を押しながらで拡大・縮小）
    e.preventDefault();
    zoomAt(e.deltaY < 0 ? 1.1 : 1 / 1.1, e.clientX, e.clientY);
  }, { passive: false });

  document.addEventListener("keydown", function (e) {
    var typing = /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName) || e.target.isContentEditable || !!(e.target.closest && e.target.closest(".fe-popover"));
    var ctrl = e.ctrlKey || e.metaKey ? e.key.toLowerCase() : "";
    if (HOSTED && (app.classList.contains("fe-busy") || !G.nodes.length)) return;
    if (ctrl === "s") { if (HOSTED) return; e.preventDefault(); save(); return; }
    if (typing) return;
    if (ctrl === "z" && !e.shiftKey) { e.preventDefault(); undo(); }
    else if (ctrl === "y" || (ctrl === "z" && e.shiftKey)) { e.preventDefault(); redo(); }
    else if (e.key === "Delete" || e.key === "Backspace") {
      if (selected.length) { e.preventDefault(); deleteNodes(selected); }
      else if (selectedEdge) { e.preventDefault(); deleteEdge(selectedEdge); }
    }
    else if (e.key === "Escape") {
      if (!linkSource && !gesture && !app.querySelector(".fe-popover.fe-show") && app.classList.contains("is-max") && !document.fullscreenElement) setMax(false);
      var g = gesture;
      endGesture();
      if (g && g.kind === "move" && g.moved) {  // 箱を動かしている途中 → 中止して元の位置に戻す
        Object.keys(g.origin).forEach(function (id) { var n = nodeById(id); if (n) { n.x = g.origin[id].x; n.y = g.origin[id].y; } });
        updateNodePositions(Object.keys(g.origin));
        drawEdges();
      }
      cancelLink(); closePopovers(); selectOnly(null);
    }
  });

  var maxBtn = document.getElementById("fe-max");
  function setMax(on) {
    if (!maxBtn || app.classList.contains("is-max") === on) return;
    app.classList.toggle("is-max", on);
    document.body.classList.toggle("flow-max-open", on);
    maxBtn.innerHTML = on ? '<i class="bi bi-fullscreen-exit"></i> 戻す' : '<i class="bi bi-arrows-fullscreen"></i> 最大表示';
    maxBtn.title = on ? "元の表示に戻す（Esc）" : "図を画面いっぱいに表示（Esc で戻る）";
    if (on) {
      if (app.requestFullscreen) app.requestFullscreen().then(function () { app.dataset.fs = "1"; }).catch(function () {});
    } else {
      if (document.fullscreenElement === app && document.exitFullscreen) document.exitFullscreen().catch(function () {});
      app.dataset.fs = "";
    }
    setTimeout(fitView, 80);
  }
  if (maxBtn) maxBtn.addEventListener("click", function () { setMax(!app.classList.contains("is-max")); });
  document.addEventListener("fullscreenchange", function () {
    if (document.fullscreenElement === app) setTimeout(fitView, 80);
    else if (app.dataset.fs === "1") setMax(false);
  });

  window.addEventListener("beforeunload", function (e) {
    if (dirty) { e.preventDefault(); e.returnValue = ""; }
  });

  // 図の API（base を渡せばその API）に、図の種類と Gr・役割を付けた URL
  function apiUrl(base) {
    var q = new URLSearchParams({ kind: cfg.kind });
    if (cfg.workplace) q.set("workplace_id", cfg.workplace);
    return (base || cfg.api) + "?" + q.toString();
  }
  async function getJson(url) {
    var res = await fetch(url, { headers: { Accept: "application/json" } });
    if (!res.ok) throw new Error(res.statusText || String(res.status));
    return res.json();
  }
  // 保存・反映の POST。サーバーが ok を返さなければ error の文で例外にする
  async function postJson(url, body) {
    var res = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
    var data = await res.json().catch(function () { return {}; });  // ログイン切れなどで JSON でない返事
    if (!res.ok || !data.ok) throw new Error(data.error || "通信状態やログインを確かめてください（" + res.status + "）");
    return data;
  }

  async function load(opts) {
    opts = opts || {};
    setStatus("読み込み中…");
    var data;
    try {
      data = await getJson(apiUrl());
    } catch (err) {
      setStatus("読み込めませんでした。通信状態やログインを確かめて、ページを開き直してください");
      return;
    }
    G = { nodes: data.nodes || [], edges: data.edges || [], suppressed_nodes: data.suppressed_nodes || [], suppressed_edges: data.suppressed_edges || [] };
    meta = data.meta || {};
    selected = []; selectedEdge = null;
    endGesture();
    cancelLink();
    closePopovers();
    G.nodes.forEach(function (n) { if (n.x === null || n.x === undefined) { n.x = 0; n.y = 0; } });
    renderAll();
    var newIds = data.new_node_ids || [];
    if (data.needs_layout) {
      autoLayout();
      fitView();
    } else {
      if (newIds.length) placeNewNodes(newIds);
      if (data.view && !opts.keepView) { view = { x: data.view.x || 0, y: data.view.y || 0, zoom: data.view.zoom || 1 }; applyView(); }
      else if (!opts.keepView) fitView();
    }
    history = []; historyIndex = -1;
    savedSnapshot = snapshot();
    pushHistory();
    if (!meta.saved_at) setStatus("自動生成（未保存）。配置や名前を直して保存すると、再生成しても修正が残ります");
    if (newIds.length) setMode("新しく登録された業務など " + newIds.length + " 件を右端に追加しました。配置を整えて保存してください");
    else setMode("");
    if (meta.truncated) setMode("業務が " + meta.task_count + " 件を超えるため一部のみ表示しています。Gr・役割で絞り込んでください");
  }

  async function save() {
    setStatus("保存中…");
    var sent = snapshot();  // 送る内容。保存を待つ間に直した分は、未保存のまま残す
    var payload = {
      kind: cfg.kind, workplace_id: cfg.workplace || null,
      data: { nodes: G.nodes, edges: G.edges, suppressed_nodes: G.suppressed_nodes, suppressed_edges: G.suppressed_edges, view: view }
    };
    try {
      var data = await postJson(cfg.api, payload);
      meta.saved_at = data.saved_at;
      savedSnapshot = sent;
      updateDirty();
      setMode("");
      return true;
    } catch (err) {
      setStatus("保存に失敗しました: " + err.message);
      return false;
    }
  }

  async function regenerate() {
    if (dirty && !confirm("未保存の変更があります。再生成すると失われます（保存済みの手修正は残ります）。続けますか？")) return;
    await load({ keepView: true });
  }

  async function restoreHidden() {
    if (!G.suppressed_nodes.length && !G.suppressed_edges.length) { setMode("非表示にしたものはありません"); return; }
    var keep = [G.suppressed_nodes, G.suppressed_edges];
    G.suppressed_nodes = []; G.suppressed_edges = [];
    if (!(await save())) { G.suppressed_nodes = keep[0]; G.suppressed_edges = keep[1]; return; }  // 保存できなければ読み込み直さない（編集を残す）
    await load({ keepView: true });
  }

  async function resetAuto() {
    if (!confirm("手修正（配置・名前・追加・削除・向き）をすべて捨てて、自動生成の図に戻します。よろしいですか？")) return;
    var res = await fetch(apiUrl(), { method: "DELETE" }).catch(function () { return null; });
    if (!res || !res.ok) { setStatus("自動生成の図に戻せませんでした。もう一度お試しください"); return; }
    await load();
  }

  var wbPop = document.getElementById("fe-wb-popover");
  var wbList = document.getElementById("fe-wb-list");
  var wbApply = document.getElementById("fe-wb-apply");
  var wbApi = (cfg.api || "").replace(/\/graph$/, "/writeback");

  async function openWriteback() {
    if (dirty) {
      if (!confirm("未保存の変更があります。先に保存してから、業務データに反映する内容を取り出します。よろしいですか？")) return;
      if (!(await save())) return;  // 保存できなければ、古い保存内容から取り出さない
    }
    closePopovers();
    wbList.innerHTML = '<div class="text-muted small">取り出し中…</div>';
    wbApply.disabled = true;  // 取り出せるまで（失敗したときも）前の一覧の分は反映できない
    wbPop.classList.add("fe-show");
    wbPop.style.left = "16px"; wbPop.style.top = "16px";
    try {
      var data = await getJson(apiUrl(wbApi));
      var items = data.candidates || [];
      if (!items.length) {
        wbList.innerHTML = '<div class="text-muted small">反映できる変更はありません。業務同士の矢印、情報源や部署から業務への矢印、業務名の修正、消した前後の矢印が対象です。</div>';
        wbApply.disabled = true;
        return;
      }
      wbApply.disabled = false;
      wbList.innerHTML = "";
      items.forEach(function (c) {
        var row = uiEl("label", "fe-wb-item");
        var cb = uiEl("input", "form-check-input me-1");
        cb.type = "checkbox"; cb.checked = c.checked !== false; cb.value = c.id;
        row.appendChild(cb);
        row.appendChild(document.createTextNode(c.text));
        wbList.appendChild(row);
      });
    } catch (err) {
      wbList.innerHTML = "";
      wbList.appendChild(uiEl("div", "text-danger small", "取り出しに失敗しました: " + err.message));  // 文のまま出す（< などで表示が崩れないように）
    }
  }

  async function applyWriteback() {
    var ids = Array.prototype.map.call(wbList.querySelectorAll("input:checked"), function (cb) { return cb.value; });
    if (!ids.length) { setMode("反映する変更を選んでください"); return; }
    try {
      var data = await postJson(wbApi, { kind: cfg.kind, workplace_id: cfg.workplace || null, ids: ids });
      wbPop.classList.remove("fe-show");
      var done = "✅ 業務データに " + data.applied + " 件反映しました";
      if (data.ai_stale) done += "（AI 分析の案件 " + data.ai_stale + " 件は、案件詳細の「再分析」で新しくなります）";
      setMode(done + "。図を再生成します");
      await load({ keepView: true });
      setMode(done);
    } catch (err) {
      setMode("反映に失敗しました: " + err.message);
    }
  }
  // 上のボタン（その画面にないボタンは、何もしない）
  function onClick(id, fn) { var b = document.getElementById(id); if (b) b.addEventListener("click", fn); }
  onClick("fe-writeback", openWriteback);
  wbApply.addEventListener("click", applyWriteback);
  document.getElementById("fe-wb-close").addEventListener("click", function () { wbPop.classList.remove("fe-show"); });
  wbPop.addEventListener("pointerdown", function (e) { e.stopPropagation(); });

  onClick("fe-save", save);
  onClick("fe-undo", undo);
  onClick("fe-redo", redo);
  ["work", "info"].forEach(function (t) {
    onClick("fe-add-" + t, function () {
      if (HOSTED && !G.nodes.length) return;
      var r = els.container.getBoundingClientRect();
      if (HOSTED) {  // 聞き取りの図: 見えている範囲のまん中から近い順に、ほかの箱に重ならない所を探す
        var mid = toCanvas(r.left + r.width / 2, (Math.max(r.top, 0) + Math.min(r.bottom, window.innerHeight)) / 2);
        var probe = { x: 0, y: 0 }, size = { w: 150, h: 46 }, spot = null;
        for (var ring = 0; ring < 14 && !spot; ring++) {
          for (var dx = -ring; dx <= ring && !spot; dx++) for (var dy = -ring; dy <= ring && !spot; dy++) {
            if (Math.max(Math.abs(dx), Math.abs(dy)) !== ring) continue;
            probe.x = Math.round(mid.x - 75 + dx * 48); probe.y = Math.round(mid.y - 23 + dy * 40);
            var inFrame = frameBoxes.some(function (f) { return probe.x < f.x + f.w + 12 && probe.x + size.w + 12 > f.x && probe.y < f.y + f.h + 12 && probe.y + size.h + 12 > f.y; });
            if (!inFrame && !overlaps(probe, size, G.nodes)) spot = { x: probe.x, y: probe.y };
          }
        }
        spot = spot || { x: Math.round(mid.x - 75), y: Math.round(mid.y - 23) };
        addNode(spot.x, spot.y, t);
        return;
      }
      var c = toCanvas(r.left + r.width / 2, r.top + Math.min(r.height, window.innerHeight - r.top) / 2);
      addNode(Math.round(c.x - 60), Math.round(c.y - 20), t);
    });
  });
  onClick("fe-layout", function () {
    if (HOSTED) { if (G.nodes.length) { hostLayout(); if (host) host.arranged(); } return; }
    if (autoLayout()) { fitView(); pushHistory(); }  // 並べられなかったときは、画面も履歴も変えない
  });
  onClick("fe-fit", function () { if (HOSTED) hostFit(); else fitView(); });
  onClick("fe-zoom-in", function () { zoomAt(1.25); });
  onClick("fe-zoom-out", function () { zoomAt(1 / 1.25); });
  if (els.zoomLabel) els.zoomLabel.addEventListener("click", function () { view.zoom = 1; applyView(); });
  onClick("fe-reload", regenerate);
  onClick("fe-restore", restoreHidden);
  onClick("fe-reset", resetAuto);

  // ---------- 聞き取りの画面に載せたとき: 欄の幅に収めて大きく出し、図は画面（host）から受け取る ----------
  var HOST_MAX_ZOOM = 1.35, HOST_MIN_H = 300, hostDir = "";
  // 箱と置き場所の枠をすべて入れた範囲
  function extent() {
    var l = Infinity, t = Infinity, r = -Infinity, b = -Infinity;
    G.nodes.forEach(function (n) {
      var s = bounds(n.id), f = frameOf(n);
      if (!s) return;
      l = Math.min(l, n.x - (f ? FRAME_PAD : 0)); t = Math.min(t, n.y - (f ? FRAME_TOP : 0));
      r = Math.max(r, n.x + s.w + (f ? FRAME_PAD : 0)); b = Math.max(b, n.y + s.h + (f ? FRAME_PAD : 0));
    });
    return l === Infinity ? null : { x: l, y: t, w: Math.max(1, r - l), h: Math.max(1, b - t) };
  }
  function hostRoom() { return { w: Math.max(120, els.container.clientWidth - 56), h: Math.max(280, window.innerHeight - 190) }; }
  // 幅には必ず収める。高さは画面に収まる大きさまで広げるが、文字が元の大きさより小さくなるなら、元の大きさで出して縦はページのスクロールに任せる
  function hostScale(ext, room) { return Math.min(room.w / ext.w, HOST_MAX_ZOOM, Math.max(room.h / ext.h, 1)); }
  // 図の全体を欄に収める（欄の高さは、図に合わせる。欄の中にスクロールバーは出さない）
  function hostFit() {
    var ext = extent();
    if (!ext) return;
    var z = hostScale(ext, hostRoom());
    els.container.style.height = Math.round(Math.max(HOST_MIN_H, ext.h * z + 64)) + "px";
    view.zoom = z;
    view.x = (els.container.clientWidth - ext.w * z) / 2 - ext.x * z;
    view.y = (els.container.clientHeight - ext.h * z) / 2 - ext.y * z;
    applyView();
    if (host) host.moved();
  }
  // 横並びと縦並びの両方で並べてみて、大きく出せるほうにする（いまの向きと大差なければ、向きを変えない）
  function hostLayout() {
    var room = hostRoom(), tried = {};
    ["LR", "TB"].forEach(function (dir) {
      if (!autoLayout(dir)) return;
      var ext = extent();
      if (ext) tried[dir] = { scale: hostScale(ext, room), at: G.nodes.map(function (n) { return [n.x, n.y]; }) };
    });
    var lr = tried.LR, tb = tried.TB;
    if (!lr && !tb) {  // 並べる部品（dagre）を読み込めなかった: 手順を横に並べ、ほかの箱をその下に並べる
      var sx = 0, ox = 0;
      G.nodes.forEach(function (n) {
        var s = bounds(n.id) || { w: 120, h: 40 };
        if (n.step) { n.x = sx; n.y = 0; sx += s.w + 60; } else { n.x = ox; n.y = 150; ox += s.w + 30; }
      });
      updateNodePositions();
      drawEdges();
      hostFit();
      return;
    }
    var dir = !tb ? "LR" : !lr ? "TB" : (hostDir && Math.max(lr.scale, tb.scale) < Math.min(lr.scale, tb.scale) * 1.15) ? hostDir : (tb.scale > lr.scale * 1.08 ? "TB" : "LR");
    hostDir = dir;
    G.nodes.forEach(function (n, i) { n.x = tried[dir].at[i][0]; n.y = tried[dir].at[i][1]; });
    updateNodePositions();
    drawEdges();
    hostFit();
  }
  // 位置を覚えるときの、箱の見分け方（種類と名前。手順の番号は、順番を入れ替えると変わるので見ない）
  function keyOf(n) { return typeOf(n) + "|" + normText(String(n.text || "").replace(/^(?:[①-⑳]|\(\d+\))\s*/, "")) + "|" + (typeOf(n) === "work" && !n.step && n.source !== "manual" ? normText(n.who) : ""); }
  function overlaps(n, s, others) {
    return others.some(function (m) {
      var b = m !== n ? bounds(m.id) : null;
      return !!b && n.x < m.x + b.w + 16 && n.x + s.w + 16 > m.x && n.y < m.y + b.h + 14 && n.y + s.h + 14 > m.y;
    });
  }
  // もう置いてある箱から、置き場所の枠の範囲を出す（これから置く箱は入れない）
  function frameRects(nodes) {
    var out = {};
    nodes.forEach(function (n) {
      var b = frameOf(n) ? bounds(n.id) : null;
      if (!b) return;
      var f = out[n.group] || (out[n.group] = { l: Infinity, t: Infinity, r: -Infinity, b: -Infinity });
      f.l = Math.min(f.l, n.x - FRAME_PAD); f.t = Math.min(f.t, n.y - FRAME_TOP); f.r = Math.max(f.r, n.x + b.w + FRAME_PAD); f.b = Math.max(f.b, n.y + b.h + FRAME_PAD);
    });
    return out;
  }
  // 新しく増えた箱を、つながっている箱のとなりに置く（手で動かした箱は、そのままにしておく）。ほかの箱に重ねず、入っていない置き場所の枠の中にも置かない
  function placeFresh(ids) {
    var placed = G.nodes.filter(function (n) { return ids.indexOf(n.id) < 0; });
    function blocked(n, s) {
      if (overlaps(n, s, placed)) return true;
      var rects = frameRects(placed);
      return Object.keys(rects).some(function (key) {
        var f = rects[key];
        return key !== n.group && n.x < f.r + 10 && n.x + s.w + 10 > f.l && n.y < f.b + 10 && n.y + s.h + 10 > f.t;
      });
    }
    ids.forEach(function (id) {
      var n = nodeById(id), s = bounds(id) || { w: 120, h: 40 }, near = null, after = true;
      if (!n) return;
      G.edges.forEach(function (e) {
        if (near) return;
        var other = e.from === id ? nodeById(e.to) : e.to === id ? nodeById(e.from) : null;
        if (other && placed.indexOf(other) >= 0) { near = other; after = e.to === id; }
      });
      var ext = extent(), b = near ? bounds(near.id) : null, down = hostDir === "TB";
      if (near && b) {
        n.x = down ? near.x : (after ? near.x + b.w + 76 : near.x - s.w - 76);
        n.y = down ? (after ? near.y + b.h + 64 : near.y - s.h - 64) : near.y;
      } else {
        n.x = ext ? ext.x + ext.w + 60 : 0;
        n.y = ext ? ext.y : 0;
      }
      for (var k = 0; k < 40 && blocked(n, s); k++) { if (down) n.x += s.w + 30; else n.y += s.h + 28; }
      placed.push(n);
    });
    updateNodePositions(ids);
    drawEdges();
  }
  function hostSet(graph, opts) {
    opts = opts || {};
    var had = G.nodes.length > 0, old = {}, spare = { work: [], info: [] }, used = opts.used || [], taken = [];
    G.nodes.forEach(function (n) { if (!n.fresh) (old[keyOf(n)] = old[keyOf(n)] || []).push(n); });
    endGesture(); cancelLink(); closePopovers();
    selected = []; selectedEdge = null; editingId = null;
    var nodes = (graph ? graph.nodes || [] : []).map(function (n) { return Object.assign({}, n); }), fresh = [];
    nodes.forEach(function (n) {
      var prev = (old[keyOf(n)] || []).shift();
      if (prev) { n.x = prev.x; n.y = prev.y; taken.push(prev); if (!opts.replay) n.at = 0; }  // 前からある箱は、すぐ出す（最初から見るときは、出てくる順番のまま）
    });
    // 手で足した箱のうち、手順に入ったもの（used）の位置は、同じ種類の新しい箱が引き継ぐ。まだ手順に入っていない箱は、そのまま残す
    G.nodes.forEach(function (n) {
      if (n.source !== "manual" || n.fresh || taken.indexOf(n) >= 0) return;
      if (used.indexOf(n.id) >= 0) spare[typeOf(n)].push(n);
      else if (opts.keep !== false) nodes.push(n);
    });
    nodes.forEach(function (n) {
      if (n.x !== null && n.x !== undefined) return;
      var prev = spare[typeOf(n)].shift();
      if (prev) { n.x = prev.x; n.y = prev.y; n.at = 0; return; }
      n.x = 0; n.y = 0; n.isNew = had;
      fresh.push(n.id);
    });
    G = { nodes: nodes, edges: (graph ? graph.edges || [] : []).map(function (e) { return Object.assign({}, e); }), frames: (graph && graph.frames) || {}, suppressed_nodes: [], suppressed_edges: [] };
    revealUpto = opts.upto === undefined ? Infinity : opts.upto;
    renderAll();
    if (!nodes.length) return fresh;
    if (!opts.pinned || !had || fresh.length === nodes.length) hostLayout();
    else if (fresh.length) { placeFresh(fresh); hostFit(); }
    return fresh;
  }

  applyView();
  if (HOSTED) {
    window.FlowEdit = {
      host: function (h) { host = h; },
      set: hostSet,
      graph: function () { return G; },
      // 手順を upto 個まで出す（育つ様子を1つずつ出す）。省くと全部出す
      reveal: function (upto) {
        revealUpto = upto === undefined ? Infinity : upto;
        G.nodes.forEach(function (n) { var el = nodeEl(n.id); if (el) el.classList.toggle("fe-hide", hiddenNode(n)); });
        drawEdges();
      },
      fit: hostFit,
      layout: hostLayout,
      nodeEl: nodeEl,
      busy: function (on) { app.classList.toggle("fe-busy", !!on); },
      flash: flash,
      close: function () { endGesture(); cancelLink(); closePopovers(); selectOnly(null); }
    };
    return;
  }
  load();
})();
''',
    'bizmap.js': r'''// 業務マップ: 箱を押すと、画面を移らずにサイドバーへ業務の中身を出す（図を見ながら見比べる）。ユーザーIDを入れると、その人の業務の箱を点滅させる
(function () {
  var panelEl = document.getElementById("bm-panel");
  if (!panelEl) return;
  var body = document.getElementById("bm-panel-body");
  var pub = panelEl.dataset.public === "1";
  var picked = null, seq = 0;
  var panel = window.bootstrap ? bootstrap.Offcanvas.getOrCreateInstance(panelEl) : null;
  var wide = window.matchMedia("(min-width: 992px)");

  // 本文をサイドバーの分だけ狭くし、幅に合わせた図を描き直す。押した箱が画面の同じ高さに残るように、ページを動かす
  // 図だけの全画面のあいだは何もしない（幅を変えると全画面の図が合わせ直され、拡大が戻ってしまう）。全画面を出たときに合わせる
  var wantRoom = false, wasMax = false;
  function inMax() { return document.body.classList.contains("flow-max-open"); }
  new MutationObserver(function () {
    var max = inMax();
    if (max === wasMax) return;
    wasMax = max;
    if (!max) setTimeout(function () { makeRoom(wantRoom); }, 120);
  }).observe(document.body, { attributes: true, attributeFilter: ["class"] });
  function makeRoom(on) {
    wantRoom = on;
    if (inMax()) return;
    if (document.body.classList.contains("bm-side-open") === on) return;
    var keep = on && picked && wide.matches ? picked : null;
    var before = keep ? keep.getBoundingClientRect().top : 0;
    document.body.classList.toggle("bm-side-open", on);
    window.dispatchEvent(new Event("resize"));
    if (keep) requestAnimationFrame(function () { requestAnimationFrame(function () {
      var after = keep.getBoundingClientRect().top;
      window.scrollBy(0, after - before);
    }); });
  }
  // 図だけの全画面のときは、サイドバーを全画面の中に入れる（外にあると見えない）
  function placePanel() {
    var fs = document.fullscreenElement;
    var host = fs && fs.contains(document.querySelector("#map-info .flow-inner")) ? fs : document.body;
    if (panelEl.parentNode !== host) host.appendChild(panelEl);
  }
  document.addEventListener("fullscreenchange", placePanel);

  // 箱（Mermaid の g.node）の業務の番号。箱の id（…-t12-3）か、押すと開くリンク（/cases/12・/board/12）から読む
  function taskIdOf(node) {
    var m = (node.id || "").match(/(?:^|-)t(\d+)-\d+$/);
    if (m) return m[1];
    var a = node.closest("a");
    var h = a ? (a.getAttribute("href") || a.getAttribute("xlink:href") || "") : "";
    m = h.match(/\/(?:cases|board)\/(\d+)/);
    return m ? m[1] : null;
  }
  function nodes() { return Array.prototype.slice.call(document.querySelectorAll("#map-info .flow-inner g.node")); }
  // 箱の色は Mermaid が箱の形に直接 !important で書くので、CSS では変えられない。印を付けた箱だけ、形の色を書き換え、外したら元に戻す
  var PAINT = { "bm-picked": ["#c3d2fb", "#3a5bc0"], "bm-mine": ["#ffd9a8", "#f08c00"], "bm-flow": ["#e3eafc", "#4a6fdc"] };
  function mark(node, cls, on) {
    node.classList.toggle(cls, on);
    var key = ["bm-picked", "bm-mine", "bm-flow"].filter(function (c) { return node.classList.contains(c); })[0] || null;
    node.querySelectorAll(":scope > rect, :scope > path, :scope > polygon, :scope > circle, :scope > g > rect, :scope > g > path, :scope > g > polygon, :scope > g > circle").forEach(function (s) {
      if (s.dataset.bmStyle == null) s.dataset.bmStyle = s.getAttribute("style") || "";
      if (!key) { s.setAttribute("style", s.dataset.bmStyle); delete s.dataset.bmStyle; return; }
      s.style.setProperty("fill", PAINT[key][0], "important");
      s.style.setProperty("stroke", PAINT[key][1], "important");
    });
  }

  // ---------- 押した業務の流れ（その登録から描いた箱と線）を点滅させる ----------
  var FLOWS = {};
  try { FLOWS = JSON.parse((document.getElementById("bm-flows") || {}).textContent || "{}"); } catch (e) { FLOWS = {}; }
  var flowEdges = [];
  function nodeOf(nid) {
    var hit = null;
    nodes().some(function (n) { var m = (n.id || "").match(/^(?:.*-)?flowchart-(.+)-\d+$/); if (m && m[1] === nid) { hit = n; return true; } return false; });
    return hit;
  }
  function edgesOf(a, b) {
    var head = "L_" + a + "_" + b + "_";
    return Array.prototype.filter.call(document.querySelectorAll("#map-info .flow-inner .edgePaths path"), function (pth) {
      return pth.id.indexOf(head) === 0 && /^\d+$/.test(pth.id.slice(head.length));
    });
  }
  function clearFlow() {
    nodes().forEach(function (n) { if (n.classList.contains("bm-flow")) mark(n, "bm-flow", false); });
    flowEdges.forEach(function (pth) {
      pth.classList.remove("bm-flow-edge");
      if (pth.dataset.bmStyle != null) { pth.setAttribute("style", pth.dataset.bmStyle); delete pth.dataset.bmStyle; }
    });
    flowEdges = [];
  }
  function showFlow(id) {
    clearFlow();
    var f = FLOWS[id];
    if (!f) return;
    (f.nodes || []).forEach(function (nid) { var n = nodeOf(nid); if (n) mark(n, "bm-flow", true); });
    (f.edges || []).forEach(function (ab) {
      edgesOf(ab[0], ab[1]).forEach(function (pth) {
        if (pth.dataset.bmStyle == null) pth.dataset.bmStyle = pth.getAttribute("style") || "";
        pth.style.setProperty("stroke", "#4a6fdc", "important");
        pth.classList.add("bm-flow-edge");
        flowEdges.push(pth);
      });
    });
  }

  // ---------- 箱を押したら、サイドバーに出す ----------
  document.addEventListener("click", function (e) {
    if (e.defaultPrevented || !e.target.closest) return;  // 図を引っぱったあとの押し上げは flows.js が止める
    var node = e.target.closest("#map-info .flow-inner g.node");
    var id = node && taskIdOf(node);
    if (!id) return;
    e.preventDefault();
    e.stopPropagation();
    if (picked) mark(picked, "bm-picked", false);
    picked = node;
    showFlow(id);
    mark(node, "bm-picked", true);
    var mine = ++seq;
    body.innerHTML = '<div class="text-muted small py-3">読み込み中…</div>';
    placePanel();
    makeRoom(true);
    if (panel) panel.show();
    fetch(panelEl.dataset.url.replace(/\/0$/, "/" + id) + (pub ? "?public=1" : ""), { headers: { "X-Requested-With": "fetch" } })
      .then(function (r) { if (!r.ok) throw new Error(r.status); return r.text(); })
      .then(function (html) { if (mine === seq) { body.innerHTML = html; body.scrollTop = 0; } })
      .catch(function () { if (mine === seq) body.innerHTML = '<div class="text-danger small py-3">業務の中身を読み込めませんでした。</div>'; });
  }, true);
  panelEl.addEventListener("hidden.bs.offcanvas", function () {
    if (panelEl.classList.contains("show") || panelEl.classList.contains("showing")) return;  // 閉じる途中で別の箱を押して開き直した
    clearFlow();
    if (picked) mark(picked, "bm-picked", false);
    picked = null;
    makeRoom(false);
  });

  // ---------- ユーザーIDで、自分の業務を点滅させる ----------
  var input = document.getElementById("map-me"), go = document.getElementById("map-me-go"), clear = document.getElementById("map-me-clear"), msg = document.getElementById("map-me-msg");
  if (!input) return;
  var KEY = "bizmap-me";
  function say(text, bad) { msg.textContent = text; msg.className = "small mt-1 " + (bad ? "text-danger" : "text-muted"); }
  function unmark() { nodes().forEach(function (n) { if (n.classList.contains("bm-mine")) mark(n, "bm-mine", false); }); }
  function whenDrawn(cb) {
    var inner = document.querySelector("#map-info .flow-inner");
    if (!inner) return;
    if (inner.querySelector("svg")) { cb(); return; }
    var ob = new MutationObserver(function () { if (inner.querySelector("svg")) { ob.disconnect(); cb(); } });
    ob.observe(inner, { childList: true });
  }
  var lightSeq = 0;  // 続けて確認したとき、前の応答で上書きしない
  function light(empId) {
    empId = (empId || "").trim();
    if (!empId) { say("ユーザーIDを入れてください。", true); input.focus(); return; }
    var mine = ++lightSeq;
    fetch(panelEl.dataset.mineUrl + "?emp_id=" + encodeURIComponent(empId), { headers: { "X-Requested-With": "fetch" } })
      .then(function (r) { return r.json(); })
      .then(function (data) {
        if (mine !== lightSeq) return;
        whenDrawn(function () {
          if (mine !== lightSeq) return;
          unmark();
          var ids = {}, first = null, found = 0;
          (data.ids || []).forEach(function (i) { ids[String(i)] = true; });
          nodes().forEach(function (n) {
            var id = taskIdOf(n);
            if (id && ids[id]) { mark(n, "bm-mine", true); found += 1; if (!first) first = n; }
          });
          var total = (data.ids || []).length;
          try { sessionStorage.setItem(KEY, empId); } catch (e) { /* 保存できなくても点滅させる */ }
          clear.classList.remove("d-none");
          if (!total) { say("このユーザーIDで登録された業務はありません。", true); return; }
          if (!found) { say("登録した業務 " + total + " 件は、いまの図にはありません（Gr・役割の絞り込みを「製造部全体」にすると出ることがあります）。", true); return; }
          say("登録した業務 " + found + " 件が点滅しています。" + (found < total ? "（ほかの " + (total - found) + " 件は、いまの図にはありません）" : ""));
          first.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
        });
      })
      .catch(function () { if (mine === lightSeq) say("業務を探せませんでした。もう一度お試しください。", true); });
  }
  go.addEventListener("click", function () { light(input.value); });
  input.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); light(input.value); } });
  clear.addEventListener("click", function () {
    lightSeq += 1;
    unmark();
    input.value = "";
    say("");
    clear.classList.add("d-none");
    try { sessionStorage.removeItem(KEY); } catch (e) { /* なにもしない */ }
  });
  // Gr・役割を切り替えて開き直しても、同じ人の業務を点滅させたままにする
  var saved = null;
  try { saved = sessionStorage.getItem(KEY); } catch (e) { saved = null; }
  if (saved) { input.value = saved; light(saved); }
})();
''',
    'flows.js': r'''// 流れ図（Mermaid）の描画と、つまんで移動・ホイールで拡大縮小・図だけの全画面表示
(function () {
  if (!window.mermaid) return;
  mermaid.initialize({
    startOnLoad: false,
    securityLevel: "loose",
    theme: "neutral",
    fontFamily: "inherit",
    flowchart: { htmlLabels: true, curve: "basis", nodeSpacing: 28, rankSpacing: 48, padding: 8, wrappingWidth: 1000, subGraphTitleMargin: { top: 4, bottom: 12 } }
  });

  // 図の欄の中にはスクロールバーを出さない。ふつうの表示では図を欄の幅に合わせ、欄は図の高さまで伸ばして、縦はページのスクロールで見る
  var scales = {}, before = {}, fitted = {};  // fitted: ふつうの表示で、欄の幅に合わせたままか（手で拡大縮小したら外す）
  var MIN_SCALE = 0.05, MAX_SCALE = 4;
  var iconFont = document.fonts && document.fonts.load ? document.fonts.load('16px "bootstrap-icons"').catch(function () {}) : Promise.resolve();

  function keyOf(el) {
    return el.id.replace(/^flow-/, "");
  }
  function flowEl(key) {
    return document.getElementById("flow-" + key);
  }
  function canvasOf(key) {
    var el = flowEl(key);
    return el ? el.parentElement : null;
  }

  function applyScale(el) {
    var svg = el && el.querySelector("svg");
    if (!svg) return;
    var vb = svg.viewBox && svg.viewBox.baseVal;
    if (!vb || !vb.width) return;
    var key = keyOf(el);
    var s = scales[key] || 1;
    svg.style.width = Math.round(vb.width * s) + "px";
    svg.style.height = Math.round(vb.height * s) + "px";
    document.querySelectorAll('[data-target="' + key + '"] .flow-pct').forEach(function (pct) {
      pct.textContent = Math.round(s * 100) + "%";
    });
  }

  function isMax(canvas) {
    return canvas.classList.contains("flow-max");
  }
  // 縦の位置。全画面では図の欄の中、ふつうの表示ではページ（欄は図の高さまで伸びていて、欄の中では縦に動かないため）
  function topOf(canvas) {
    return isMax(canvas) ? canvas.scrollTop : window.scrollY;
  }
  function setTop(canvas, y) {
    if (isMax(canvas)) canvas.scrollTop = y;
    else window.scrollTo({ top: y, behavior: "instant" });  // html の scroll-behavior: smooth に引きずられないよう、すぐ動かす
  }

  // 拡大縮小。画面上の点 (cx, cy) の下にある図の場所が動かないようにする（指定がなければ、図の欄の見えているところの中央）
  function setScale(key, s, cx, cy) {
    var el = flowEl(key), canvas = canvasOf(key);
    var svg = el && el.querySelector("svg");
    if (!svg || !canvas) return;
    var box = canvas.getBoundingClientRect();
    if (cx == null) { cx = box.left + canvas.clientWidth / 2; cy = (Math.max(box.top, 0) + Math.min(box.bottom, window.innerHeight)) / 2; }
    var b = svg.getBoundingClientRect();
    var fx = b.width ? (cx - b.left) / b.width : 0, fy = b.height ? (cy - b.top) / b.height : 0;
    scales[key] = Math.max(MIN_SCALE, Math.min(MAX_SCALE, s));
    if (!isMax(canvas)) fitted[key] = false;
    applyScale(el);
    var a = svg.getBoundingClientRect();
    canvas.scrollLeft += a.left + fx * a.width - cx;
    setTop(canvas, topOf(canvas) + a.top + fy * a.height - cy);
  }

  async function render(el) {
    var defEl = document.getElementById(el.dataset.def);
    if (!defEl) return;
    var def = defEl.textContent;
    await iconFont;
    try {
      var out = await mermaid.render("svg-" + el.id, def);
      el.innerHTML = out.svg;
      liftFrameTitles(el);
      if (out.bindFunctions) out.bindFunctions(el);
      refit(keyOf(el));
    } catch (e) {
      // エラーの文と図の定義は、文のまま出す（< や & で表示が崩れないように）
      var msg = document.createElement("div"), pre = document.createElement("pre");
      msg.className = "text-danger small";
      msg.textContent = "図の描画に失敗しました: " + (e && e.message ? e.message : e);
      pre.className = "small text-muted";
      pre.textContent = def;
      el.innerHTML = "";
      el.appendChild(msg);
      el.appendChild(pre);
    }
  }

  document.querySelectorAll(".flow-inner").forEach(function (el) { render(el); });

  // 図が欄に収まる大きさ。ふつうの表示は幅だけ合わせ（小さい図を 100% より大きくはしない）、全画面は幅と高さの両方を合わせる
  function fitScale(el) {
    var svg = el && el.querySelector("svg");
    var vb = svg && svg.viewBox && svg.viewBox.baseVal;
    var canvas = el && el.parentElement;
    if (!vb || !vb.width || !canvas) return null;
    var w = (canvas.clientWidth - 32) / vb.width;
    return Math.max(MIN_SCALE, isMax(canvas) ? Math.min(1.5, w, (canvas.clientHeight - 32) / vb.height) : Math.min(1, w));
  }

  // 図を欄に収める（描いたとき、「画面の幅に合わせる」、画面の大きさが変わったとき、全画面にしたとき）
  function refit(key) {
    var el = flowEl(key), canvas = canvasOf(key);
    var s = fitScale(el);
    if (!s) return;
    scales[key] = s;
    applyScale(el);
    var again = fitScale(el);  // 図の高さでページにスクロールバーが出て、欄が狭くなったときは、もう一度だけ合わせる
    if (again < s) { scales[key] = again; applyScale(el); }
    if (!isMax(canvas)) fitted[key] = true;
    canvas.scrollLeft = 0;
    canvas.scrollTop = 0;
  }

  // ---------- 図だけの全画面表示 ----------
  function fullBar(canvas, key) {
    if (canvas.querySelector(".flow-fullbar")) return;
    var bar = document.createElement("div");
    bar.className = "flow-fullbar";
    bar.dataset.target = key;
    bar.setAttribute("role", "group");
    bar.setAttribute("aria-label", "表示操作");
    bar.innerHTML =
      '<button type="button" data-zoom="out" title="縮小">－</button>' +
      '<button type="button" class="flow-pct" data-zoom="reset" title="元の大きさ（100%）">100%</button>' +
      '<button type="button" data-zoom="in" title="拡大">＋</button>' +
      '<button type="button" data-zoom="fit" title="図の全体を表示"><i class="bi bi-aspect-ratio"></i> 全体</button>' +
      '<button type="button" data-max="1" title="元の画面に戻る（Esc）"><i class="bi bi-fullscreen-exit"></i> 閉じる</button>';
    canvas.appendChild(bar);
  }

  var leaving = null;  // ブラウザーの全画面を終えている途中の図

  // 全画面から戻ったときに、図の大きさとページの位置を元に戻す
  function restore(key) {
    var b = before[key], canvas = canvasOf(key);
    if (!b || !canvas || isMax(canvas)) return;
    if (b.fit) refit(key);  // 幅に合わせていた図は、いまの欄の幅に合わせ直す
    else { scales[key] = b.s; applyScale(flowEl(key)); canvas.scrollLeft = b.x; }
    canvas.scrollTop = 0;
    setTop(canvas, b.y);
  }

  function setMax(key, on) {
    var canvas = canvasOf(key);
    if (!canvas || isMax(canvas) === on) return;
    if (on) before[key] = { s: scales[key] || 1, fit: fitted[key], x: canvas.scrollLeft, y: topOf(canvas) };  // 欄を画面に固定するとページが短くなるので、先に控える
    canvas.classList.toggle("flow-max", on);
    document.body.classList.toggle("flow-max-open", on);
    if (on) {
      fullBar(canvas, key);
      var host = canvas.closest(".card");
      if (host) host.classList.add("flow-max-host");  // カードが現れるときの動き（transform）が残っていると、図の欄を画面いっぱいに固定できない
      if (canvas.requestFullscreen) canvas.requestFullscreen().then(function () { canvas.dataset.fs = "1"; }).catch(function () {});
      setTimeout(function () { refit(key); }, 80);
    } else {
      if (document.fullscreenElement === canvas && document.exitFullscreen) {
        leaving = key;  // 終わるまでは欄がまだ画面いっぱいなので、終わったらもう一度元に戻す
        document.exitFullscreen().catch(function () {});
      }
      canvas.dataset.fs = "";
      restore(key);
    }
  }

  function maxCanvases() {
    return document.querySelectorAll(".flow-canvas.flow-max");
  }
  function keyOfCanvas(canvas) {
    var el = canvas.querySelector(".flow-inner");
    return el ? keyOf(el) : "";
  }

  document.addEventListener("fullscreenchange", function () {
    maxCanvases().forEach(function (canvas) {
      var key = keyOfCanvas(canvas);
      if (document.fullscreenElement === canvas) setTimeout(function () { refit(key); }, 80);
      else if (canvas.dataset.fs === "1") setMax(key, false);
    });
    if (leaving && !document.fullscreenElement) { restore(leaving); leaving = null; }
  });
  document.addEventListener("keydown", function (e) {
    if (e.key !== "Escape") return;
    maxCanvases().forEach(function (canvas) { setMax(keyOfCanvas(canvas), false); });
  });
  // 画面の大きさが変わったら、全画面の図と、幅に合わせたままの図を合わせ直す
  window.addEventListener("resize", function () {
    document.querySelectorAll(".flow-canvas").forEach(function (canvas) {
      var key = keyOfCanvas(canvas);
      if (isMax(canvas) || fitted[key]) refit(key);
    });
  });

  // ---------- ボタン（図の上の － ％ ＋ 全画面 と、全画面のときの浮いたボタン） ----------
  document.querySelectorAll(".flow-toolbar").forEach(function (tb) {
    var maxBtn = document.createElement("button");
    maxBtn.type = "button";
    maxBtn.className = "btn btn-outline-secondary flow-max-btn";
    maxBtn.dataset.max = "1";
    maxBtn.title = "図だけを画面いっぱいに表示（ホイールで拡大・縮小、つまんで移動、Esc で戻る）";
    maxBtn.innerHTML = '<i class="bi bi-arrows-fullscreen"></i> 全画面';
    tb.appendChild(maxBtn);
  });
  document.addEventListener("click", function (e) {
    var b = e.target.closest ? e.target.closest(".flow-toolbar button, .flow-fullbar button") : null;
    if (!b) return;
    var key = b.parentNode.dataset.target;
    var canvas = canvasOf(key);
    if (!canvas) return;
    if (b.dataset.max) { setMax(key, !isMax(canvas)); return; }
    var s = scales[key] || 1;
    if (b.dataset.zoom === "in") setScale(key, s * 1.25);
    else if (b.dataset.zoom === "out") setScale(key, s / 1.25);
    else if (b.dataset.zoom === "fit") refit(key);
    else if (b.dataset.zoom === "reset") setScale(key, 1);
  });

  // ---------- ホイールで拡大縮小（全画面ではそのまま、ふつうの表示では Ctrl を押しながら。ページのスクロールを止めないため） ----------
  document.addEventListener("wheel", function (e) {
    var canvas = e.target.closest ? e.target.closest(".flow-canvas") : null;
    if (!canvas || e.target.closest(".flow-fullbar, .bm-panel")) return;
    if (!isMax(canvas) && !e.ctrlKey) return;
    var el = canvas.querySelector(".flow-inner");
    if (!el || !el.querySelector("svg")) return;
    e.preventDefault();
    var key = keyOf(el);
    var dy = e.deltaMode === 1 ? e.deltaY * 33 : e.deltaY;
    setScale(key, (scales[key] || 1) * Math.exp(-dy * 0.0015), e.clientX, e.clientY);
  }, { passive: false });

  // ---------- つまんで移動（マウスの左ボタンで図を引っぱる。ふつうの表示では、縦はページが動く。指での操作は、もとのスクロールに任せる） ----------
  var drag = null, skipClick = false;
  document.addEventListener("pointerdown", function (e) {
    if (e.button !== 0 || e.pointerType === "touch" || !e.target.closest) return;
    var canvas = e.target.closest(".flow-canvas");
    if (!canvas || e.target.closest(".flow-fullbar, .bm-panel")) return;
    drag = { canvas: canvas, x: e.clientX, y: e.clientY, left: canvas.scrollLeft, top: topOf(canvas), moved: false };
  });
  document.addEventListener("pointermove", function (e) {
    if (!drag) return;
    var dx = e.clientX - drag.x, dy = e.clientY - drag.y;
    if (!drag.moved && Math.abs(dx) + Math.abs(dy) < 5) return;
    if (!drag.moved) { drag.moved = true; drag.canvas.classList.add("is-panning"); }
    drag.canvas.scrollLeft = drag.left - dx;
    setTop(drag.canvas, drag.top - dy);
  });
  function endDrag() {
    if (!drag) return;
    drag.canvas.classList.remove("is-panning");
    if (drag.moved) {  // 引っぱったあとに箱の上で離しても、案件詳細を開かない
      skipClick = true;
      setTimeout(function () { skipClick = false; }, 0);
    }
    drag = null;
  }
  document.addEventListener("pointerup", endDrag);
  document.addEventListener("pointercancel", endDrag);
  document.addEventListener("click", function (e) {
    if (!skipClick || !e.target.closest || !e.target.closest(".flow-canvas")) return;
    skipClick = false;
    e.stopPropagation();
    e.preventDefault();
  }, true);
  document.addEventListener("dragstart", function (e) {
    if (e.target.closest && e.target.closest(".flow-canvas")) e.preventDefault();
  });
})();
''',
    'style.css': r'''.step-list .step-done {
  text-decoration: line-through;
  color: #77716a;
}
.chart-box {
  position: relative;
  height: 260px;
}
.table-sm td, .table-sm th {
  vertical-align: middle;
}
.flow-canvas {
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
  border: 1px solid var(--ui-line);
  border-radius: var(--ui-radius-sm);
  background: #fff;
  min-height: 240px;
  margin-top: 0.75rem;
}
.flow-canvas::-webkit-scrollbar { display: none; }
.flow-inner {
  display: inline-block;
  padding: 12px;
}
.flow-inner svg {
  max-width: none !important;
  height: auto;
}
.flow-inner .node.clickable {
  cursor: pointer;
}
/* 管理: 画面の文言とタブ（名前の欄と、並びを変える矢印） */
.sc-tab { display: flex; align-items: center; gap: 0.75rem; }
.sc-tab::before { flex: 0 0 auto; }
.sc-tab-name { flex: 1 1 auto; min-width: 0; display: flex; align-items: center; gap: 0.35rem; }
.sc-move { flex: 0 0 auto; }
/* 業務マップ: 押した箱（サイドバーに出している業務）と、ユーザーIDで探した自分の業務（点滅） */
.flow-inner .bm-mine { animation: bm-blink 0.9s ease-in-out infinite; }
/* 色は bizmap.js が箱の形に書く（Mermaid が形に直接 !important で書くため）。ここでは太さだけ。縮小した図でも同じ太さに見せる */
.flow-inner .bm-mine :is(rect, path, polygon, circle) { stroke-width: 4px !important; vector-effect: non-scaling-stroke; }
@keyframes bm-blink { 0%, 100% { opacity: 1; } 50% { opacity: 0.25; } }
.flow-inner .bm-picked :is(rect, path, polygon, circle) { stroke-width: 5px !important; vector-effect: non-scaling-stroke; }
/* 押した業務の流れ（その登録から描いた箱と線）は青で点滅 */
.flow-inner .bm-flow:not(.bm-picked):not(.bm-mine) { animation: bm-blink 0.9s ease-in-out infinite; }
.flow-inner .bm-flow:not(.bm-picked):not(.bm-mine) :is(rect, path, polygon, circle) { stroke-width: 3px !important; vector-effect: non-scaling-stroke; }
.flow-inner path.bm-flow-edge { stroke-width: 3.5px !important; vector-effect: non-scaling-stroke; animation: bm-blink 0.9s ease-in-out infinite; }
@media (min-width: 992px) { body.bm-side-open main.container { padding-right: calc(min(440px, 100vw) + clamp(16px, 2.5vw, 40px)); } }
body.flow-max-open .bm-panel, :fullscreen .bm-panel { top: 0 !important; }
.bm-panel { z-index: 1060; --bs-offcanvas-width: min(440px, 100vw); top: var(--ui-header-h, 56px) !important; border-left: 0 !important; background: var(--ui-surface); box-shadow: -12px 0 32px rgba(60, 44, 28, 0.12); }
.bm-panel .offcanvas-header { padding: 1rem 1.25rem 0.25rem; }
.bm-panel .offcanvas-body { padding: 0.25rem 1.25rem 1.5rem; }
.bm-panel-title { font-size: 0.8rem; font-weight: 700; color: var(--ui-text-2); letter-spacing: 0.06em; margin: 0; }
.bm-panel-meta { font-size: 0.82rem; color: var(--ui-text-2); }
.bm-panel-name { font-size: 1.25rem; font-weight: 700; letter-spacing: -0.02em; margin: 0.15rem 0 0.5rem; }
.bm-panel-sec { padding: 0.85rem 0; border-top: 1px solid var(--ui-line); }
.bm-panel-sec h4 { font-size: 0.78rem; font-weight: 700; color: var(--ui-text-2); letter-spacing: 0.04em; margin: 0 0 0.5rem; }
.bm-panel-dl { display: grid; grid-template-columns: 5.5em minmax(0, 1fr); gap: 0.4rem 0.75rem; margin: 0; font-size: 0.88rem; }
.bm-panel-dl dt { font-weight: 600; color: var(--ui-text-2); }
.bm-panel-dl dd { margin: 0; }
.legend-chip {
  display: inline-block;
  padding: 0.05rem 0.5rem;
  border-radius: 0.3rem;
  border: 1px solid #b7b0a7;
  margin-right: 0.3rem;
  font-size: 0.78rem;
}
.lg-task { background: var(--ui-accent-soft); border-color: var(--ui-accent); }
.lg-done { background: #d1e7dd; border-color: #198754; }
.lg-system, .lg-source { background: #fff3cd; border-color: #e0a800; }
.lg-warn { background: #f8d7da; border-color: #dc3545; }
.lg-pending { background: #f9f7f3; border-color: #b7b0a7; border-style: dashed; color: #77716a; }
.lg-hold { background: var(--ui-accent-soft); border-color: var(--ui-accent); border-style: dashed; }
.lg-abolished { background: #f3f0eb; border-color: #d7d0c7; color: #b7b0a7; }
.legend-row { display: flex; flex-wrap: wrap; align-items: center; row-gap: 0.25rem; }
/* 凡例の色の札と、編集の色のボタンはボタンの形にする。日本語の字は上に寄って見えるので、上の余白を少し多くして上下の真ん中に置く */
.legend-row .legend-chip, .fe-colors .legend-chip {
  display: inline-flex;
  align-items: center;
  line-height: 1;
  padding: 0.4rem 0.7rem 0.3rem;
  border-radius: 0.375rem;
  background-image: linear-gradient(rgba(255, 255, 255, 0.6), rgba(255, 255, 255, 0) 70%);
  box-shadow: 0 1px 2px rgba(60, 44, 28, 0.2), inset 0 -1px 0 rgba(60, 44, 28, 0.06);
  white-space: nowrap;
}
.legend-title { font-size: 0.75rem; color: #77716a; margin-right: 0.4rem; white-space: nowrap; }
.kind-legend { display: flex; flex-wrap: wrap; align-items: center; gap: 0.25rem 0.8rem; margin-top: 0.35rem; font-size: 0.78rem; color: #57514b; }
.kind-chip { display: inline-flex; align-items: center; gap: 0.25rem; white-space: nowrap; }
.ks { width: 18px; height: 14px; flex: 0 0 auto; }
.ks rect, .ks path { fill: #fff; stroke: #77716a; stroke-width: 1.2; }
.kind-chip .fi { margin-right: 0; }
.fi { margin-right: 0.2em; }
.fi.m-excel { color: #1d6f42; }
.fi.m-word { color: #2b579a; }
.fi.m-ppt { color: #c43e1c; }
.fi.m-pdf { color: #d93025; }
.fi.m-csv, .fi.done { color: #198754; }
.fi.m-paper, .fi.m-doc { color: #77716a; }
.fi.m-photo, .fi.m-board { color: #6f42c1; }
.fi.m-system { color: #57514b; }
.fi.m-web { color: #0aa2c0; }
.fi.m-mail { color: var(--ui-accent); }
.fi.m-chat { color: #5b5fc7; }
.fi.m-verbal { color: #b35c00; }
.fi.m-unknown, .fi.who-unconfirmed, .fi.pending { color: #b7b0a7; }
.map-legend { margin-top: 0.15rem; }
.lg-item { display: inline-flex; align-items: center; gap: 0.3rem; font-size: 0.78rem; color: #57514b; margin-right: 0.85rem; white-space: nowrap; }
.lg-line { display: inline-block; width: 26px; height: 0; vertical-align: middle; }
.lg-line-work { border-top: 3px solid #57514b; }
.lg-line-info { border-top: 1.5px solid #5b8def; }
.lg-line-work-guess { border-top: 3px dashed #57514b; }
.lg-line-info-guess { border-top: 1.5px dashed #5b8def; }
.lg-frame { display: inline-block; width: 22px; height: 13px; vertical-align: middle; border: 1.2px dashed var(--ui-place-line); border-radius: 3px; background: var(--ui-place); }
/* 置き場所の枠の題名: 線より手前に出し（app.js の liftFrameTitles）、枠と同じ色を敷いて、線が重なっても読めるようにする。線を押す邪魔はしない */
g.frame-title { pointer-events: none; }
g.frame-title foreignObject { overflow: visible; }
g.frame-title foreignObject > div { background: var(--ui-place); box-shadow: 0 0 0 3px var(--ui-place); border-radius: 3px; }
.lg-work { background: #fff; border-color: #77716a; }
.lg-output { background: #fff; border-color: var(--ui-accent); border-style: solid; }
.flow-max-btn { white-space: nowrap; }
.flow-canvas { cursor: grab; }
.flow-canvas.is-panning, .flow-canvas.is-panning * { cursor: grabbing !important; }
.flow-inner { -webkit-user-select: none; user-select: none; }
.flow-canvas.flow-max { position: fixed; inset: 0; z-index: 1055; display: flex; margin: 0; overflow: auto; border: 0; border-radius: 0; }
.flow-canvas.flow-max .flow-inner { flex: 0 0 auto; margin: auto; }
.flow-max-host { animation: none !important; transform: none !important; }
.flow-fullbar { display: none; }
.flow-canvas.flow-max .flow-fullbar { position: fixed; top: 12px; right: 16px; z-index: 2; display: flex; gap: 2px; padding: 4px; border-radius: 999px; background: rgba(255, 255, 255, 0.94); box-shadow: 0 2px 14px rgba(60, 44, 28, 0.18); cursor: default; }
.flow-fullbar button { border: 0; border-radius: 999px; background: transparent; padding: 0.3rem 0.75rem; font-size: 0.85rem; color: #3a3531; white-space: nowrap; }
.flow-fullbar button:hover { background: #f1ede8; }
body.flow-max-open { overflow: hidden; }
/* ---- 業務マップ 編集エディタ ---- */
.fe-wrap { display: flex; flex-direction: column; height: calc(100vh - 150px); min-height: 520px; }
.fe-wrap.is-max { position: fixed; inset: 0; z-index: 1050; height: auto; min-height: 0; padding: 8px 12px; background: #fff; }
.fe-kind-legend { margin: 0 0 0.3rem; }
.fe-toolbar { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 0.5rem; margin-bottom: 0.4rem; }
.fe-buttons { display: flex; flex-wrap: wrap; align-items: center; gap: 0.3rem; }
.fe-sep { width: 1px; height: 1.4rem; background: #e5dfd7; margin: 0 0.2rem; }
.fe-status { font-size: 0.8rem; margin-left: 0.6rem; }
.fe-mode { display: none; position: absolute; left: 50%; top: 10px; z-index: 60; transform: translateX(-50%); max-width: calc(100% - 24px); font-size: 0.85rem; background: var(--ui-accent-soft); color: #2c3f7d; border: 1px solid #c5d1f6; border-radius: 999px; padding: 0.25rem 0.9rem; box-shadow: 0 2px 8px rgba(60, 44, 28, 0.12); pointer-events: none; }
.fe-container { position: relative; flex: 1; overflow: hidden; border: 1px solid #e5dfd7; border-radius: 0.5rem; background: #fff;
  background-image: linear-gradient(#f3f0eb 1px, transparent 1px), linear-gradient(90deg, #f3f0eb 1px, transparent 1px); background-size: 24px 24px; cursor: grab; }
.fe-container { touch-action: none; }
.fe-container.fe-panning, .fe-container.fe-moving, .fe-container.fe-moving .fe-node { cursor: grabbing; }
.fe-canvas { position: absolute; left: 0; top: 0; transform-origin: 0 0; }
.fe-canvas.fe-linking .fe-node { cursor: crosshair; }
.fe-svg { position: absolute; left: 0; top: 0; width: 1px; height: 1px; overflow: visible; pointer-events: none; }
.fe-svg .fe-edge-group { pointer-events: auto; cursor: pointer; }
.fe-hit { fill: none; stroke: transparent; stroke-width: 16px; }
.fe-edge { fill: none; stroke: var(--ui-accent); stroke-width: 2px; }
.fe-edge-group:hover .fe-edge { stroke-width: 3.5px; }
.fe-edge-selected .fe-edge { stroke: #f08c00 !important; stroke-width: 3.5px !important; }
.fe-edge-moving { opacity: 0.25; }
#fe-grips, #fe-nodes { position: absolute; left: 0; top: 0; }
.fe-grip { position: absolute; z-index: 9; width: 16px; height: 16px; margin: -8px 0 0 -8px; border: 3px solid #f08c00; border-radius: 50%; background: #fff; box-shadow: 0 1px 4px rgba(60, 44, 28, 0.3); cursor: grab; touch-action: none; }
.fe-grip:hover { transform: scale(1.25); }
.fe-port { display: none; position: absolute; z-index: 8; width: 14px; height: 14px; border: 2px solid var(--ui-accent); border-radius: 50%; background: #fff; box-shadow: 0 1px 3px rgba(60, 44, 28, 0.25); cursor: crosshair; touch-action: none; }
.fe-port:hover { background: var(--ui-accent); transform: scale(1.3); }
.fe-port[data-side="t"] { left: calc(50% - 7px); top: -9px; }
.fe-port[data-side="b"] { left: calc(50% - 7px); bottom: -9px; }
.fe-port[data-side="l"] { left: -9px; top: calc(50% - 7px); }
.fe-port[data-side="r"] { right: -9px; top: calc(50% - 7px); }
.fe-node:hover .fe-port, .fe-node.fe-selected .fe-port { display: block; }
.fe-canvas.fe-linking .fe-port, .fe-container.fe-moving .fe-port, .fe-container.fe-panning .fe-port { display: none; }
.fe-node.fe-link-ok { outline: 3px solid rgba(74, 111, 220, 0.6); outline-offset: 2px; }
.fe-node.fe-link-bad { outline: 3px solid rgba(220, 53, 69, 0.6); outline-offset: 2px; cursor: not-allowed; }
.fe-popover.fe-popover-new { width: 190px; }
.fe-edge.fe-type-info { stroke: #5b8def; stroke-width: 1.6px; }
.fe-edge.fe-type-work { stroke: #57514b; stroke-width: 2.6px; }
.fe-edge.fe-inferred { stroke-dasharray: 6 4; }
.fe-who { font-size: 11px; font-weight: 700; color: #57514b; line-height: 1.2; margin-bottom: 2px; white-space: pre-line; }
.fe-cls-work { --fe-fill: #fff; --fe-stroke: #77716a; color: #3a3531; }
.fe-type-row { display: flex; align-items: center; }
.fe-type-row .btn.active { background: var(--ui-accent-soft); border-color: var(--ui-accent); color: #2c3f7d; }
.fe-node.fe-manual::after { content: "手"; position: absolute; left: -7px; top: -8px; font-size: 9px; line-height: 1.4; padding: 0 4px; border-radius: 6px; background: #6f42c1; color: #fff; }
.fe-node.fe-shape-rect { border-radius: 2px; }
.fe-edge-label { font-size: 11px; fill: #3a3531; paint-order: stroke; stroke: #fff; stroke-width: 3px; pointer-events: none; }
.fe-edge-label .fe-edge-icon { font-family: "bootstrap-icons"; fill: #5b8def; }
.fl { color: #5b8def; }
.same-mark { color: #fd7e14; }
.mg, .mg .fl { color: #a19a92; }
.fe-edge-label .fe-edge-guess { fill: #a19a92; }
.fe-temp-line { fill: none; stroke: #f08c00; stroke-width: 2.5px; stroke-dasharray: 5 4; }
.fe-node { position: absolute; width: max-content; min-width: 90px; max-width: 150px; padding: 6px 10px; border: 2px solid var(--fe-stroke, var(--ui-accent)); border-radius: 8px; background: var(--fe-fill, #fff);
  font-size: 13px; line-height: 1.3; text-align: center; cursor: move; user-select: none; box-shadow: 0 2px 4px rgba(60, 44, 28, 0.08); isolation: isolate; }
.fe-label { display: flex; align-items: center; justify-content: center; gap: 4px; }
.fe-icon { flex: 0 0 auto; font-size: 14px; }
.fe-shape-stadium { border-radius: 999px; padding-left: 14px; padding-right: 14px; }
.fe-shape-cyl { border-radius: 50% / 11px; padding-top: 20px; padding-bottom: 8px; }
.fe-shape-cyl::before { content: ""; position: absolute; left: -2px; right: -2px; top: -2px; height: 22px; border: 2px solid transparent; border-bottom-color: var(--fe-stroke, #77716a); border-radius: 50%; pointer-events: none; }
.fe-shape-doc { background: transparent; border-color: transparent; box-shadow: none; padding-bottom: 14px; }
.fe-shape-bg { position: absolute; left: -2px; top: -2px; width: calc(100% + 4px); height: calc(100% + 4px); overflow: visible; pointer-events: none; z-index: -1; filter: drop-shadow(0 2px 2px rgba(60, 44, 28, 0.08)); }
.fe-shape-bg path { fill: var(--fe-fill, #fff); stroke: var(--fe-stroke, var(--ui-accent)); stroke-width: 2px; vector-effect: non-scaling-stroke; }
.fe-cls-pending .fe-shape-bg path { stroke-dasharray: 6 3; }
.fe-node:hover { box-shadow: 0 4px 10px rgba(60, 44, 28, 0.15); z-index: 5; }
.fe-node.fe-selected { outline: 3px solid rgba(25, 135, 84, 0.45); outline-offset: 1px; z-index: 6; }
.fe-node.fe-link-source { outline: 3px solid rgba(246, 173, 85, 0.8); outline-offset: 1px; }
.fe-node .fe-text { white-space: pre-wrap; word-break: break-word; min-width: 40px; }
.fe-node .fe-text.fe-editing { outline: 1px solid var(--ui-accent); background: #fff; cursor: text; user-select: text; }
.fe-node .fe-sub { font-size: 10px; color: #77716a; margin-top: 2px; }
.fe-node .fe-edited { position: absolute; right: 3px; bottom: 1px; font-size: 9px; color: #6f42c1; }
.fe-btns { display: none; position: absolute; top: -34px; left: 50%; transform: translateX(-50%); gap: 3px; white-space: nowrap; z-index: 7; }
.fe-node.fe-selected .fe-btns { display: flex; }
.fe-canvas.fe-linking .fe-btns, .fe-container.fe-moving .fe-btns { display: none; }
.fe-btn { width: 22px; height: 22px; border: 1px solid #d7d0c7; border-radius: 50%; background: #fff; font-size: 11px; line-height: 1; padding: 0; cursor: pointer; box-shadow: 0 1px 2px rgba(60, 44, 28, 0.15); }
.fe-btn:hover { transform: scale(1.1); }
.fe-btn-del { color: #dc3545; }
.fe-cls-task { --fe-fill: var(--ui-accent-soft); --fe-stroke: var(--ui-accent); color: #2c3f7d; }
.fe-cls-done { --fe-fill: #d1e7dd; --fe-stroke: #198754; color: #0f5132; }
.fe-cls-source { --fe-fill: #fff3cd; --fe-stroke: #e0a800; color: #664d03; }
.fe-cls-output { --fe-fill: #fff; --fe-stroke: var(--ui-accent); color: #2c3f7d; }
.fe-cls-warn { --fe-fill: #f8d7da; --fe-stroke: #dc3545; color: #842029; }
.fe-cls-pending { --fe-fill: #f9f7f3; --fe-stroke: #b7b0a7; border-style: dashed; color: #77716a; }
.fe-cls-hold { --fe-fill: var(--ui-accent-soft); --fe-stroke: var(--ui-accent); border-style: dashed; color: #2c3f7d; }
.fe-cls-abolished { --fe-fill: #f3f0eb; --fe-stroke: #d7d0c7; color: #b7b0a7; }
.fe-node .fe-state { font-size: 11px; white-space: nowrap; }
.fe-selection { display: none; position: absolute; border: 2px dashed var(--ui-accent); background: rgba(74, 111, 220, 0.08); pointer-events: none; z-index: 50; }
.fe-popover { display: none; position: absolute; z-index: 100; background: #fff; border: 1px solid #d7d0c7; border-radius: 0.5rem; padding: 0.6rem; width: 230px; box-shadow: 0 6px 16px rgba(60, 44, 28, 0.18); font-size: 0.85rem; }
.fe-popover.fe-show { display: block; }
.fe-popover-wide { width: 520px; max-width: calc(100% - 32px); }
.fe-wb-list { max-height: 50vh; overflow: auto; }
.fe-wb-item { display: block; padding: 0.25rem 0; border-bottom: 1px solid #f3f0eb; cursor: pointer; }
.fe-pop-title { font-weight: 600; margin-bottom: 0.4rem; }
.fe-colors { display: flex; flex-wrap: wrap; align-items: center; gap: 4px; }
.fe-colors .legend-chip { margin: 0; cursor: pointer; }
.fe-color:hover { box-shadow: 0 0 0 2px rgba(74, 111, 220, 0.35); }
.fe-color.active { box-shadow: 0 0 0 2px var(--ui-accent); font-weight: 600; }
.fe-color-reset { padding: 0 0.25rem; font-size: 0.78rem; }
/* ---- 管理: 業務マップの区分・AI の聞き取りの設定・メール設定・人財一覧 ---- */
.mv-move { display: flex; gap: 2px; }
.mv-move .btn { padding: 0 0.4rem; line-height: 1.3; font-size: 0.7rem; }
.mv-words { min-width: 16rem; }
.mv-table td:nth-child(2) { min-width: 11rem; }
.mv-table td:nth-child(4) { min-width: 7rem; }
.mv-icon { font-size: 1.15rem; width: 1.3rem; text-align: center; }
.iq-table td { vertical-align: top; }
.iq-table .iq-ask { min-width: 24rem; }
.iq-table .iq-chips { min-width: 13rem; display: inline-block; }
.iq-pre { white-space: pre-wrap; font-size: 0.8rem; max-height: 30rem; overflow: auto; background: #faf7f3; padding: 0.75rem; border-radius: 8px; }
.mv-savebar { position: sticky; bottom: 0; z-index: 5; display: flex; gap: 0.5rem; align-items: center; padding: 0.75rem 0; background: linear-gradient(to top, #f7f4ef 70%, rgba(245, 246, 248, 0)); }
.mail-sample { white-space: pre-wrap; background: var(--ui-fill); padding: 0.6rem 0.75rem; border-radius: var(--ui-radius-sm); font-size: 0.82rem; margin: 0.25rem 0 0; }
.member-wrap { overflow-x: auto; overflow-y: hidden; scrollbar-width: none; }
.member-wrap::-webkit-scrollbar { display: none; }
.member-hscroll { position: sticky; bottom: 0; z-index: 3; overflow-x: auto; overflow-y: hidden; background: #fff; }
.member-hscroll > div { height: 1px; }
.member-table th, .member-table td { white-space: normal; }
.member-table td:nth-child(1), .member-table td:nth-child(2), .member-table .member-cell, .member-table .member-stat { white-space: nowrap; }
.member-table .badge { white-space: normal; text-align: left; line-height: 1.25; }
.member-table .member-old { display: none; }
.member-table.show-old .member-old { display: table-cell; }
.member-table thead th { position: relative; top: var(--member-head-shift, 0px); z-index: 2; background: #fff; vertical-align: bottom; }
.table .member-month { font-size: 0.78rem; line-height: 1.15; }
.member-table .member-off, .member-table.hide-months .member-mcol, .member-table.hide-months tfoot { display: none; }
.member-cols .dropdown-menu { min-width: 26rem; font-size: 0.85rem; }
.member-cols-list { column-count: 2; column-gap: 1rem; }
.member-cols-list .form-check { break-inside: avoid; }
@media (max-width: 575.98px) { .member-cols .dropdown-menu { min-width: 0; } .member-cols-list { column-count: 1; } }
.member-cell { min-width: 2.4rem; }
.member-yes { color: var(--ui-green-text); font-size: 1.05rem; }
.member-before { color: #d7d0c7; }
.member-table tr.is-excluded td { color: #b7b0a7; background: #f9f7f3; }
.member-table tr.is-excluded .member-yes { color: #b7b0a7; }
.member-table td.member-wide { min-width: 6rem; max-width: 12rem; }
.member-table td.member-tasks { min-width: 9rem; max-width: 16rem; }
.member-out { display: inline-block; padding: 0 0.3rem; border-radius: 4px; background: var(--ui-fill); color: #77716a; font-size: 0.72rem; line-height: 1.5; }
.member-sort { border: 0; background: none; padding: 0; font: inherit; font-weight: 600; color: inherit; text-align: inherit; cursor: pointer; white-space: normal; }
.member-sort::after { content: "↕"; margin-left: 0.2rem; opacity: 0.3; font-size: 0.85em; }
.member-table th[aria-sort="ascending"] .member-sort::after { content: "▲"; opacity: 0.85; }
.member-table th[aria-sort="descending"] .member-sort::after { content: "▼"; opacity: 0.85; }
.table .member-filters th { padding-top: 0.1rem; padding-bottom: 0.4rem; font-weight: 400; }
.member-filters .form-select, .member-filters .form-control { min-width: 0; width: 100%; font-size: 0.72rem; padding: 0.12rem 1.3rem 0.12rem 0.35rem; background-position: right 0.3rem center; }
.member-filters .form-control { padding-right: 0.35rem; }
.member-filter-btn { text-align: left; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.member-filter.is-on .member-filter-btn { border-color: #a3b5ef; background-color: #f0f3fd; }
.member-filter-menu { max-height: 50vh; overflow-y: auto; min-width: 11rem; padding: 0.4rem 0.6rem; font-size: 0.8rem; }
.member-filter-menu .form-check { margin-bottom: 0.15rem; white-space: nowrap; }
.member-table tfoot th, .member-table tfoot td { background: #f9f7f3; font-size: 0.8rem; line-height: 1.2; }
/* ---- 案件進捗 ---- */
.pb-head { margin: 0.25rem 0 0.75rem; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: flex-start; gap: 0.75rem 1.5rem; }
.pb-head-main { flex: 1 1 420px; min-width: 0; }
.pb-link { color: var(--ui-accent); text-decoration: none; font-size: 0.9rem; white-space: nowrap; }
.pb-link:hover { text-decoration: underline; }
.pb-scope-form { display: inline-block; max-width: 100%; }
.pb-h1 { font-size: 2rem; font-weight: 700; letter-spacing: -0.03em; margin: 0; white-space: nowrap; display: flex; align-items: baseline; gap: 0.1em; flex-wrap: wrap; }
.pb-scope-select { font: inherit; font-weight: 700; letter-spacing: inherit; color: var(--ui-accent); background: transparent; border: 0; border-bottom: 3px solid rgba(74, 111, 220, 0.3); border-radius: 0; padding: 0 1.15em 0 0; margin: 0; appearance: none; -webkit-appearance: none; cursor: pointer; max-width: 80vw; background-image: url("data:image/svg+xml;charset=utf-8,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Cpath fill='none' stroke='%234a6fdc' stroke-width='2.2' stroke-linecap='round' stroke-linejoin='round' d='M3 6l5 5 5-5'/%3E%3C/svg%3E"); background-repeat: no-repeat; background-position: right 0.05em center; background-size: 0.6em; field-sizing: content; }
.pb-scope-select:hover { border-bottom-color: var(--ui-accent); }
.pb-scope-select:focus { outline: none; border-bottom-color: var(--ui-accent); }
.pb-section { display: flex; align-items: baseline; gap: 0.4rem; font-size: 1.1rem; font-weight: 700; color: var(--ui-text); letter-spacing: -0.02em; margin: 1.75rem 0 0.7rem; }
.pb-section .pb-link { margin-left: auto; font-weight: 400; letter-spacing: 0; }
.pb-row { display: grid; grid-template-columns: 170px minmax(220px, 1fr) minmax(460px, 2.2fr); gap: 1.25rem; align-items: center;
  background: #fff; padding: 1rem 1.25rem; margin-bottom: 0.6rem; box-shadow: var(--ui-shadow); border-radius: var(--ui-radius); }
.pb-wp { font-weight: 600; font-size: 0.95rem; }
.pb-name { color: #77716a; font-size: 0.9rem; }
.pb-title { font-weight: 600; font-size: 1.08rem; line-height: 1.35; }
.pb-title a, .pb-waiting a { color: inherit; text-decoration: none; }
.pb-title a:hover, .pb-waiting a:hover { color: inherit; text-decoration: underline; }
.pb-note { color: #77716a; font-size: 0.88rem; margin-top: 0.2rem; }
.pb-pill { display: inline-block; vertical-align: middle; font-size: 0.72rem; font-weight: 600; padding: 0.1rem 0.5rem; border-radius: 999px; background: #fff3cd; color: #997404; margin-left: 0.4rem; }
.pb-empty { color: #b7b0a7; font-size: 0.9rem; padding: 0.5rem 0; }
/* 順番待ち */
.pb-waiting { list-style: none; margin: 0 0 1rem; padding: 0; background: #fff; box-shadow: var(--ui-shadow); border-radius: var(--ui-radius); }
.pb-waiting li { display: flex; flex-wrap: wrap; justify-content: space-between; gap: 0.15rem 1rem; padding: 0.65rem 1.25rem; border-top: 1px solid #f3f0eb; font-size: 0.95rem; }
.pb-waiting li:first-child { border-top: 0; }
.pb-rank { display: inline-flex; align-items: center; justify-content: center; min-width: 1.6rem; height: 1.6rem; margin-right: 0.6rem; padding: 0 0.35rem; border-radius: 999px; background: #f1ede8; color: var(--ui-text-2); font-size: 0.8rem; font-weight: 700; }
.pb-when { margin-left: 0.75rem; white-space: nowrap; }
.pb-dim { color: #77716a; white-space: nowrap; font-size: 0.88rem; }
@media (max-width: 575.98px) { .pb-dim { white-space: normal; } .pb-when { display: inline-block; } }  /* スマホで横にはみ出さない */
/* タブレット以下: 1列に積む */
@media (max-width: 991.98px) {
  .pb-row { grid-template-columns: 1fr; gap: 0.6rem; padding: 0.9rem 1rem; }
  .pb-from { display: flex; gap: 0.5rem; align-items: baseline; }
}
/* スマホ: 順番待ちの行は縦に積む */
@media (max-width: 575.98px) {
  .pb-waiting li { flex-direction: column; gap: 0.1rem; }
}
/* ============================================================
   デザインの基礎（書体・色・角丸・影）。Bootstrap の後に読み込まれ、既定値を上書きする
   ============================================================ */
:root {
  --ui-font: "Inter", "Noto Sans JP", -apple-system, BlinkMacSystemFont, "Segoe UI", "Hiragino Sans", "Hiragino Kaku Gothic ProN", "Yu Gothic UI", Meiryo, sans-serif;
  --ui-bg: #f7f5f1;
  --ui-surface: #ffffff;
  --ui-text: #2f2c29;
  --ui-text-2: #6f6a64;
  --ui-text-3: #a29c95;
  --ui-line: #ebe6df;
  --ui-fill: #f4f1ec;
  --ui-place: #faf7f2;       /* 流れ図の置き場所の枠（PLACE_FRAME_STYLE と同じ色） */
  --ui-place-line: #cfc6ba;
  --ui-accent: #4a6fdc;
  --ui-accent-hover: #3e5fc8;
  --ui-accent-soft: #ecf0fd;
  --ui-accent-text: #3a5bc0;
  --ui-green: #248a3d;
  --ui-green-soft: #e3f7ea;
  --ui-green-text: #1d7a3b;
  --ui-yellow-soft: #fff1cc;
  --ui-yellow-text: #8a6500;
  --ui-red-soft: #ffe5e7;
  --ui-red-text: #c0001f;
  --c-blue: #5b7fe3;
  --c-green: #4cc27a;
  --c-red: #ee6a5f;
  --c-indigo: #7a6fe0;
  --ui-radius: 20px;
  --ui-radius-sm: 12px;
  --ui-shadow: 0 1px 2px rgba(60, 44, 28, 0.04), 0 6px 20px rgba(60, 44, 28, 0.05);
  --bs-dark-rgb: 47, 44, 41;
  --bs-body-font-family: var(--ui-font);
  --bs-link-color: var(--ui-accent);
  --bs-link-hover-color: var(--ui-accent-hover);
  --bs-border-radius: var(--ui-radius-sm);
  /* Bootstrap の部品の色も、温かい灰色とやさしい青にそろえる */
  --bs-body-color: var(--ui-text);
  --bs-body-color-rgb: 47, 44, 41;
  --bs-emphasis-color: var(--ui-text);
  --bs-heading-color: var(--ui-text);
  --bs-secondary-color: var(--ui-text-2);
  --bs-secondary-rgb: 111, 106, 100;
  --bs-tertiary-color: var(--ui-text-3);
  --bs-border-color: var(--ui-line);
  --bs-secondary-bg: #efeae3;
  --bs-tertiary-bg: var(--ui-fill);
  --bs-light-rgb: 249, 247, 243;
  --bs-primary: var(--ui-accent);
  --bs-primary-rgb: 74, 111, 220;
  --bs-link-color-rgb: 74, 111, 220;
  --bs-link-hover-color-rgb: 62, 95, 200;
  --bs-primary-bg-subtle: var(--ui-accent-soft);
  --bs-primary-border-subtle: #cbd6f5;
  --bs-primary-text-emphasis: var(--ui-accent-text);
}
.progress, .progress-stacked { --bs-progress-bar-bg: var(--ui-accent); --bs-progress-bg: var(--ui-fill); }
.nav-pills { --bs-nav-pills-link-active-bg: var(--ui-accent); }
.dropdown-menu { --bs-dropdown-link-active-bg: var(--ui-accent); }
.list-group { --bs-list-group-active-bg: var(--ui-accent); --bs-list-group-active-border-color: var(--ui-accent); }
body {
  font-family: var(--ui-font);
  color: var(--ui-text);
  line-height: 1.6;
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
  font-feature-settings: "palt" 1;
  text-rendering: optimizeLegibility;
}
pre, code, kbd, samp, input, textarea, select, .fe-node { font-feature-settings: normal; }
h1, h2, h3, h4, h5, h6, .h1, .h2, .h3, .h4, .h5, .h6 { font-weight: 700; letter-spacing: -0.02em; color: var(--ui-text); line-height: 1.3; }
h2 { font-size: 1.65rem; }
h5, .card-title { font-size: 1.05rem; font-weight: 700; letter-spacing: -0.01em; }
h6 { font-size: 0.95rem; font-weight: 700; }
a { color: var(--ui-accent); text-decoration: none; }
a:hover { color: var(--ui-accent-hover); text-decoration: underline; }
/* ボタン・タブの形のリンクは、ホバーで下線を付けない（上の a:hover が Bootstrap の .btn / .nav-link に勝つため。.btn-link は下線のまま） */
.btn:not(.btn-link):hover, .nav-link:hover { text-decoration: none; }
.text-muted { color: var(--ui-text-2) !important; }
main.container { padding-top: 2rem !important; padding-bottom: 4rem !important; }
/* 画面の幅いっぱいに使う（Bootstrap の段階的な固定幅をやめ、左右の余白は画面幅に合わせて 16〜40px） */
.container { width: 100%; max-width: none; padding-left: clamp(16px, 2.5vw, 40px); padding-right: clamp(16px, 2.5vw, 40px); }
.breadcrumb { font-size: 0.85rem; }
.breadcrumb-item + .breadcrumb-item::before { color: var(--ui-text-3); }
hr { border-color: var(--ui-line); opacity: 1; }

/* ナビ（白。下を流れる文字が透けて重ならないよう不透明にする。いまのページは青で示す） */
.app-nav {
  background: #fff;
  border-bottom: 1px solid var(--ui-line);
  padding-top: 0.45rem;
  padding-bottom: 0.45rem;
}
.app-nav .navbar-brand { display: inline-flex; align-items: center; gap: 0.55rem; font-weight: 700; letter-spacing: -0.02em; color: var(--ui-text); font-size: 1rem; }
.app-nav .navbar-brand:hover { color: var(--ui-text); text-decoration: none; }
.brand-text { display: inline-flex; flex-direction: column; justify-content: center; line-height: 1.2; }
.brand-sub { font-size: 0.68rem; font-weight: 500; letter-spacing: 0; color: var(--ui-text-2); white-space: nowrap; }
.brand-mark { display: inline-flex; align-items: center; justify-content: center; width: 26px; height: 26px; border-radius: 8px; background: linear-gradient(135deg, var(--c-blue), var(--c-indigo)); color: #fff; font-weight: 800; font-size: 0.95rem; font-family: "Inter", sans-serif; letter-spacing: 0; box-shadow: 0 1px 2px rgba(60, 44, 28, 0.15); }
.app-nav .nav-link { color: var(--ui-text); font-weight: 500; border-radius: 999px; white-space: nowrap; }
.app-nav .nav-link:hover { color: var(--ui-text); background: rgba(60, 44, 28, 0.05); text-decoration: none; }
.app-nav .nav-link.active { color: var(--ui-accent-text); background: var(--ui-accent-soft); font-weight: 600; }
.app-nav .navbar-toggler { border: 0; padding: 0.3rem 0.5rem; }
.app-nav .navbar-toggler:focus { box-shadow: none; }
@media (max-width: 1199.98px) {
  .app-nav .navbar-nav { padding: 0.5rem 0; }
  .app-nav .nav-link { border-radius: var(--ui-radius-sm); }
}

/* 見出し（セクション） */
.section-title { display: flex; align-items: baseline; gap: 0.6rem; font-size: 1.25rem; font-weight: 700; letter-spacing: -0.02em; margin: 2rem 0 0.8rem; }
.section-title:first-child { margin-top: 0; }
.section-sub { font-size: 0.9rem; font-weight: 500; color: var(--ui-text-2); letter-spacing: 0; }

/* カード */
.card { border: 0; border-radius: var(--ui-radius); background: var(--ui-surface); }
.card > .card-body { padding: 1.4rem 1.5rem; }
.card .card-title { margin-bottom: 0.75rem; }
.list-group-item { border-color: #f1ede7; padding-top: 0.7rem; padding-bottom: 0.7rem; }

/* 指標カード（色付きアイコン＋大きな数字） */
.stat .card-body { padding: 1.25rem 1.35rem 1.2rem; }
.stat-head { display: flex; align-items: center; gap: 0.65rem; margin-bottom: 0.9rem; }
.stat-tile { display: inline-flex; align-items: center; justify-content: center; width: 38px; height: 38px; border-radius: 11px; color: #fff; font-size: 1.15rem; flex: 0 0 auto; box-shadow: 0 2px 6px rgba(60, 44, 28, 0.12); }
.tile-blue { background: linear-gradient(135deg, #5b7fe3, #7d98e9); }
.tile-green { background: linear-gradient(135deg, #45ad6c, #52c17c); }
.tile-indigo { background: linear-gradient(135deg, #7a6fe0, #9a90ec); }
.tile-orange { background: linear-gradient(135deg, #f5a142, #f7bb68); }
.tile-teal { background: linear-gradient(135deg, #5bb4de, #7cc8ec); }
.tile-pink { background: linear-gradient(135deg, #ec6b86, #f08ea2); }
.tile-purple { background: linear-gradient(135deg, #b07ad9, #c9a2f0); }
.stat-label { font-size: 0.9rem; font-weight: 600; color: var(--ui-text); line-height: 1.25; }
.stat-value { font-size: 2.4rem; font-weight: 700; letter-spacing: -0.04em; line-height: 1; color: var(--ui-text); font-variant-numeric: tabular-nums; }
.stat-unit { font-size: 0.95rem; font-weight: 600; color: var(--ui-text-2); margin-left: 0.3rem; letter-spacing: 0; }
.stat-sub { font-size: 0.8rem; color: var(--ui-text-2); margin-top: 0.6rem; line-height: 1.45; }
@media (max-width: 575.98px) {
  .stat .card-body { padding: 1rem 1.05rem 0.95rem; }
  .stat-head { gap: 0.5rem; margin-bottom: 0.6rem; }
  .stat-tile { width: 32px; height: 32px; border-radius: 9px; font-size: 1rem; }
  .stat-label { font-size: 0.8rem; }
  .stat-value { font-size: 1.9rem; }
  .stat-unit { font-size: 0.8rem; }
}

/* ボタン */
.btn { border-radius: var(--ui-radius-sm); font-weight: 600; letter-spacing: 0; }
.btn-sm { border-radius: 10px; }
.btn:focus-visible { box-shadow: 0 0 0 4px rgba(74, 111, 220, 0.2); }
.btn-primary { --bs-btn-bg: var(--ui-accent); --bs-btn-border-color: var(--ui-accent); --bs-btn-hover-bg: var(--ui-accent-hover); --bs-btn-hover-border-color: var(--ui-accent-hover); --bs-btn-active-bg: #3552a8; --bs-btn-active-border-color: #3552a8; --bs-btn-disabled-bg: #aebfee; --bs-btn-disabled-border-color: #aebfee; }
.btn-outline-primary { --bs-btn-color: var(--ui-accent-text); --bs-btn-border-color: #cbd6f5; --bs-btn-hover-bg: var(--ui-accent-soft); --bs-btn-hover-color: var(--ui-accent-text); --bs-btn-hover-border-color: #b0c0ee; --bs-btn-active-bg: #dde4fb; --bs-btn-active-color: var(--ui-accent-text); --bs-btn-active-border-color: #b0c0ee; }
.btn-outline-secondary { --bs-btn-color: var(--ui-text); --bs-btn-border-color: #ddd6cd; --bs-btn-hover-bg: var(--ui-fill); --bs-btn-hover-color: var(--ui-text); --bs-btn-hover-border-color: #cfc8be; --bs-btn-active-bg: #ebe6de; --bs-btn-active-color: var(--ui-text); --bs-btn-active-border-color: #cfc8be; }
.btn-outline-danger { --bs-btn-color: var(--ui-red-text); --bs-btn-border-color: #f3c3c9; --bs-btn-hover-bg: var(--ui-red-soft); --bs-btn-hover-color: var(--ui-red-text); --bs-btn-hover-border-color: #e9a3ab; }
.btn-light { --bs-btn-bg: var(--ui-fill); --bs-btn-border-color: var(--ui-line); --bs-btn-color: var(--ui-text); --bs-btn-hover-bg: #ebe6de; --bs-btn-hover-border-color: #ddd6cd; --bs-btn-hover-color: var(--ui-text); --bs-btn-active-bg: #e3ddd4; --bs-btn-active-border-color: #ddd6cd; --bs-btn-disabled-bg: var(--ui-fill); --bs-btn-disabled-border-color: var(--ui-line); }
.btn-success { --bs-btn-bg: var(--ui-green); --bs-btn-border-color: var(--ui-green); --bs-btn-hover-bg: #1e7a35; --bs-btn-hover-border-color: #1e7a35; --bs-btn-active-bg: #1a6b2f; --bs-btn-active-border-color: #1a6b2f; }

/* 入力欄（塗りつぶし型。フォーカスで白くなる） */
.form-control, .form-select { border-radius: var(--ui-radius-sm); border: 1px solid transparent; background-color: var(--ui-fill); color: var(--ui-text); padding: 0.55rem 0.85rem; }
.form-control:hover, .form-select:hover { background-color: #eee9e2; }
.form-control:focus, .form-select:focus { background-color: #fff; border-color: var(--ui-accent); box-shadow: 0 0 0 4px rgba(74, 111, 220, 0.15); }
.form-control-sm, .form-select-sm { border-radius: 10px; padding: 0.35rem 0.65rem; }
.form-control[readonly] { background-color: #faf8f5; color: var(--ui-text-2); }
.form-control::placeholder { color: var(--ui-text-3); }
.form-label { font-weight: 600; color: var(--ui-text); margin-bottom: 0.4rem; }
.form-text { color: var(--ui-text-3); }
.form-check-input { border-color: #cfc8be; width: 1.05em; height: 1.05em; margin-top: 0.22em; }
.form-check-input:checked { background-color: var(--ui-accent); border-color: var(--ui-accent); }
.form-check-input:focus { border-color: var(--ui-accent); box-shadow: 0 0 0 4px rgba(74, 111, 220, 0.15); }
.form-check-label { color: var(--ui-text); }

/* 表 */
.table { --bs-table-border-color: #eee9e2; --bs-table-hover-bg: #faf7f3; color: var(--ui-text); }
.table > thead th { font-size: 0.76rem; font-weight: 600; color: var(--ui-text-2); letter-spacing: 0.02em; border-bottom: 1px solid var(--ui-line); white-space: nowrap; }
.table > :not(caption) > * > * { padding: 0.6rem 0.65rem; }
.table-sm > :not(caption) > * > * { padding: 0.45rem 0.55rem; }
.table th { font-weight: 600; }
.table td a { font-weight: 500; }

/* バッジ（淡い塗り） */
.badge { font-weight: 600; border-radius: 999px; padding: 0.32em 0.7em; letter-spacing: 0; }
.badge.fs-6 { font-size: 0.85rem !important; padding: 0.35em 0.85em; }
.badge.text-bg-primary { background: var(--ui-accent-soft) !important; color: var(--ui-accent-text) !important; }
.badge.text-bg-success { background: var(--ui-green-soft) !important; color: var(--ui-green-text) !important; }
.badge.text-bg-secondary { background: #eee9e2 !important; color: #4f4a45 !important; }
.badge.text-bg-warning { background: var(--ui-yellow-soft) !important; color: var(--ui-yellow-text) !important; }
.badge.text-bg-danger { background: var(--ui-red-soft) !important; color: var(--ui-red-text) !important; }
.badge.text-bg-dark { background: var(--ui-text) !important; color: #fff !important; }
.badge.text-bg-light { background: var(--ui-fill) !important; color: var(--ui-text-2) !important; }
.badge-flag { background: var(--ui-accent-soft); color: var(--ui-accent-text); border: 0; }
.suggestion-kind { font-size: 0.75rem; font-weight: 600; }

/* アラート・その他 */
.alert { border: 0; border-radius: 12px; }
.alert-light { background: #fff; box-shadow: var(--ui-shadow); color: var(--ui-text); }
.alert-light.border { border: 0 !important; }
.alert-info { background: var(--ui-accent-soft); color: var(--ui-accent-text); }
.alert-warning { background: var(--ui-yellow-soft); color: var(--ui-yellow-text); }
.alert-danger { background: var(--ui-red-soft); color: var(--ui-red-text); }
.alert-secondary { background: #eee9e2; color: #4f4a45; }
.btn-close:focus { box-shadow: none; }

/* 案件進捗（見出しの強弱） */
.pb-section .pb-n { color: var(--ui-text-3); font-weight: 600; font-size: 1rem; }
@media (max-width: 575.98px) {
  .pb-h1 { font-size: 1.6rem; }
}

/* ============================================================
   動き（控えめに。OS の「視差効果を減らす」設定では止める）
   ============================================================ */
@keyframes ui-fade-up { from { opacity: 0; transform: translateY(10px); } to { opacity: 1; transform: none; } }
@keyframes ui-pop { from { opacity: 0; transform: scale(0.6); } to { opacity: 1; transform: scale(1); } }
@keyframes ui-draw { from { transform: scaleX(0); } to { transform: scaleX(1); } }
html { scroll-behavior: smooth; }
.section-title, .card, .alert, .pb-head, .pb-section, .pb-row, .pb-waiting, .pb-empty {
  animation: ui-fade-up 0.55s cubic-bezier(0.2, 0.7, 0.2, 1) both;
}
.row > div:nth-child(2) > .card { animation-delay: 0.06s; }
.row > div:nth-child(3) > .card { animation-delay: 0.12s; }
.row > div:nth-child(4) > .card { animation-delay: 0.18s; }
.pb-row:nth-of-type(2) { animation-delay: 0.05s; }
.pb-row:nth-of-type(3) { animation-delay: 0.1s; }
.pb-row:nth-of-type(4) { animation-delay: 0.15s; }
.pb-row:nth-of-type(5) { animation-delay: 0.2s; }
.pb-row:nth-of-type(6) { animation-delay: 0.25s; }
.pb-row:nth-of-type(n+7) { animation-delay: 0.3s; }

/* 触れたときの反応 */
.card, .pb-row, .pb-waiting li, .btn, .nav-link, .form-control, .form-select, .badge, .list-group-item, .table > tbody > tr {
  transition: background-color 0.18s ease, color 0.18s ease, border-color 0.18s ease, box-shadow 0.22s ease, transform 0.18s ease;
}
.pb-more { font-size: 0.8rem; font-weight: 500; color: var(--ui-text-2); margin-left: 0.5rem; }
.pb-waiting li:hover { background: #faf8f5; }
.btn:active { transform: scale(0.97); }
.btn-primary:hover, .btn-success:hover { box-shadow: 0 4px 14px rgba(60, 44, 28, 0.14); }
.stat-tile { transition: transform 0.25s cubic-bezier(0.3, 1.4, 0.4, 1); }
.stat:hover .stat-tile { transform: scale(1.08) rotate(-3deg); }
.table-hover > tbody > tr:hover > * { transition: background-color 0.15s; }
@media (prefers-reduced-motion: reduce) {
  *, *::before, *::after { animation: none !important; transition: none !important; scroll-behavior: auto !important; }
}

/* ============================================================
   仕上げ: ページの切り替え・スクロールで現れる・押した手応え・お知らせ・送信中・紙吹雪
   ============================================================ */
/* 背景にうっすら色を差す（上のほうだけ） */
body {
  background:
    radial-gradient(1100px 560px at 0% -10%, rgba(255, 190, 150, 0.16), transparent 62%),
    radial-gradient(900px 500px at 100% -14%, rgba(175, 160, 240, 0.12), transparent 60%),
    var(--ui-bg);
  background-repeat: no-repeat;
}
::selection { background: rgba(74, 111, 220, 0.18); }
a:focus-visible, .nav-link:focus-visible, summary:focus-visible, [tabindex]:focus-visible, .nav-admin:focus-visible { outline: 3px solid rgba(74, 111, 220, 0.35); outline-offset: 2px; border-radius: 8px; }
.section-title::before { content: ""; align-self: center; width: 4px; height: 1.05em; border-radius: 4px; background: linear-gradient(180deg, var(--c-blue), var(--c-indigo)); flex: 0 0 auto; }
.card { box-shadow: var(--ui-shadow), inset 0 0 0 1px rgba(60, 44, 28, 0.025); }
.brand-mark { transition: transform 0.35s cubic-bezier(0.3, 1.4, 0.4, 1); }
.navbar-brand:hover .brand-mark { transform: rotate(-8deg) scale(1.08); }

/* ページの切り替え（対応ブラウザだけ）。ヘッダーは動かさず、いまのページの印が次のページへ滑って移る */
@view-transition { navigation: auto; }
@keyframes ui-vt-out { to { opacity: 0; transform: translateY(-4px); } }
@keyframes ui-vt-in { from { opacity: 0; transform: translateY(10px); } }
::view-transition-old(root) { animation: ui-vt-out 0.16s ease both; }
::view-transition-new(root) { animation: ui-vt-in 0.34s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.app-header { view-transition-name: app-header; }
.app-nav .nav-link.active { view-transition-name: nav-current; }
::view-transition-group(nav-current) { animation-duration: 0.42s; animation-timing-function: cubic-bezier(0.3, 1.25, 0.4, 1); }

/* スクロールして見えてきたカードだけ、ふわっと出す（JS が画面の外のものに印を付ける） */
.ui-reveal { animation: none !important; opacity: 0; transform: translateY(18px); }
.ui-reveal.is-in { opacity: 1; transform: none; transition: opacity 0.6s cubic-bezier(0.2, 0.7, 0.2, 1), transform 0.6s cubic-bezier(0.2, 0.7, 0.2, 1); }
.ui-reveal.is-done { transition: background-color 0.18s ease, box-shadow 0.22s ease, transform 0.18s ease; }

/* ヘッダー: スクロールしたら薄い影 */
.app-header { transition: box-shadow 0.25s ease; }
html.is-scrolled .app-header { box-shadow: 0 1px 0 rgba(60, 44, 28, 0.02), 0 8px 24px rgba(60, 44, 28, 0.06); }

/* 押した手応え（押した所から広がる波紋） */
.btn { position: relative; }
.ui-ripple { position: absolute; inset: 0; border-radius: inherit; overflow: hidden; pointer-events: none; }
.ui-ripple > span { position: absolute; border-radius: 50%; background: currentColor; opacity: 0.2; transform: scale(0); animation: ui-ripple 0.6s cubic-bezier(0.2, 0.7, 0.2, 1) forwards; }
@keyframes ui-ripple { to { transform: scale(1); opacity: 0; } }

/* 送信中のボタン（くるくる） */
@keyframes ui-spin { to { transform: rotate(360deg); } }
.btn.is-busy { pointer-events: none; opacity: 0.85; }
.btn.is-busy::after { content: ""; display: inline-block; width: 0.95em; height: 0.95em; margin-left: 0.5em; vertical-align: -0.12em; border: 2px solid currentColor; border-right-color: transparent; border-radius: 50%; animation: ui-spin 0.7s linear infinite; }

/* お知らせ（保存しました など）: 右上に出て数秒で消える。触れている間は止まる。注意・エラーは本文に残す */
.ui-toasts { position: fixed; top: calc(var(--ui-header-h, 56px) + 12px); right: 16px; z-index: 1080; display: flex; flex-direction: column; gap: 0.5rem; width: min(420px, calc(100vw - 32px)); pointer-events: none; }
.ui-toasts .alert { position: relative; pointer-events: auto; margin: 0; padding-right: 2.75rem; background: rgba(255, 255, 255, 0.92); -webkit-backdrop-filter: saturate(180%) blur(16px); backdrop-filter: saturate(180%) blur(16px); color: var(--ui-text); box-shadow: 0 1px 2px rgba(60, 44, 28, 0.06), 0 12px 32px rgba(60, 44, 28, 0.14); animation: ui-toast-in 0.5s cubic-bezier(0.2, 0.9, 0.3, 1.15) both; overflow: hidden; }
.ui-toasts .alert > .bi { margin-right: 0.45rem; }
.ui-toasts .alert-success > .bi { color: var(--ui-green); }
.ui-toasts .alert-info > .bi, .ui-toasts .alert-secondary > .bi { color: var(--ui-accent); }
.ui-toasts .alert::after { content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 3px; background: currentColor; opacity: 0.18; transform-origin: left center; animation: ui-toast-timer 4.5s linear 0.4s forwards; }
.ui-toasts .alert-success::after { background: var(--ui-green); opacity: 0.45; }
.ui-toasts .alert:hover::after { animation-play-state: paused; }
.ui-toasts .alert.is-leaving { animation: ui-toast-out 0.32s ease forwards; }
@keyframes ui-toast-in { from { opacity: 0; transform: translateX(28px) scale(0.98); } }
@keyframes ui-toast-out { to { opacity: 0; transform: translateX(28px); } }
@keyframes ui-toast-timer { from { transform: scaleX(1); } to { transform: scaleX(0); } }
main > .alert-warning, main > .alert-danger { animation: ui-nudge 0.5s cubic-bezier(0.3, 1.4, 0.4, 1) both; }
@keyframes ui-nudge { 0% { opacity: 0; transform: translateX(0); } 30% { opacity: 1; transform: translateX(-6px); } 60% { transform: translateX(4px); } 100% { transform: none; } }

/* 紙吹雪（回答・登録が終わったとき） */
.ui-confetti { position: fixed; inset: 0; width: 100vw; height: 100vh; pointer-events: none; z-index: 1090; }

/* 図を描いている間は、光が流れる下地を出す */
@keyframes ui-shimmer { from { background-position: 200% 0; } to { background-position: -200% 0; } }
.flow-inner > .text-muted.small:only-child { display: flex; align-items: center; justify-content: center; min-height: 160px; border-radius: 12px; background: linear-gradient(90deg, var(--ui-fill) 0%, #fbfaf7 40%, var(--ui-fill) 80%); background-size: 200% 100%; animation: ui-shimmer 1.6s linear infinite; }

/* 全画面表示・最大表示は、ふわっと広がる */
@keyframes ui-max-in { from { opacity: 0.35; transform: scale(0.985); } }
.fe-wrap.is-max { animation: ui-max-in 0.28s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.flow-canvas.flow-max { animation: ui-max-in 0.28s cubic-bezier(0.2, 0.7, 0.2, 1); }

/* 開閉（詳細の記録など）を滑らかに */
:root { interpolate-size: allow-keywords; }
details::details-content { block-size: 0; overflow-y: clip; transition: block-size 0.35s cubic-bezier(0.2, 0.7, 0.2, 1), content-visibility 0.35s allow-discrete; }
details[open]::details-content { block-size: auto; }
summary { transition: color 0.15s ease; }

/* 選んだ選択肢は、ぽんと弾む */
@keyframes ui-pick { 0% { transform: scale(1); } 40% { transform: scale(1.07); } 100% { transform: scale(1); } }
.mq-option input:checked + span { animation: ui-pick 0.32s cubic-bezier(0.3, 1.4, 0.4, 1); }

/* 月次アンケート: 必須の設問に全部答えたら、送信ボタンを光らせる */
@keyframes ui-glow { 0%, 100% { box-shadow: 0 0 0 0 rgba(74, 111, 220, 0); } 50% { box-shadow: 0 0 0 6px rgba(74, 111, 220, 0.16); } }
.mq-ready #mq-submit { animation: ui-glow 1.8s ease-in-out 2; }

@media (prefers-reduced-motion: reduce) {
  ::view-transition-group(*), ::view-transition-old(*), ::view-transition-new(*) { animation: none !important; }
  .ui-reveal { opacity: 1 !important; transform: none !important; }
}

/* 案件進捗: 割合の帯と凡例 */
.pb-summary { max-width: 580px; margin-top: 0.7rem; }
.pb-bar { display: flex; gap: 3px; height: 10px; border-radius: 999px; overflow: hidden; background: var(--ui-fill); }
.pb-seg { display: block; flex: 0 1 0%; min-width: 8px; border-radius: 999px; transform-origin: left center; animation: ui-draw 0.8s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.pb-seg:nth-child(2) { animation-delay: 0.08s; }
.pb-seg:nth-child(3) { animation-delay: 0.16s; }
.pb-seg:nth-child(4) { animation-delay: 0.24s; }
.seg-done { background: var(--c-green); }
.seg-active { background: var(--c-blue); }
.seg-hold { background: #f6c94a; }
.seg-wait { background: #d6cfc6; }
.pb-legend { display: flex; flex-wrap: wrap; align-items: baseline; gap: 0.3rem 1.2rem; list-style: none; margin: 0.55rem 0 0; padding: 0; font-size: 0.9rem; color: var(--ui-text-2); }
.pb-legend b { color: var(--ui-text); font-weight: 700; font-variant-numeric: tabular-nums; margin: 0 0.15rem 0 0.35rem; font-size: 1rem; }
.pb-dotc { display: inline-block; width: 9px; height: 9px; border-radius: 50%; margin-right: 0.45rem; vertical-align: 0; }
.pb-total { margin-left: auto; }
@media (max-width: 575.98px) { .pb-legend { gap: 0.25rem 0.9rem; font-size: 0.85rem; } .pb-total { margin-left: 0; } }

/* ============================================================
   ステッパー（開始 → … → 完了！）: 区切りのある帯。済＝緑、いま＝青（保留＝黄）、これから＝灰
   ============================================================ */
.pb-steps { display: flex; gap: 4px; list-style: none; margin: 0; padding: 0; }
.pb-step { flex: 1 1 0; min-width: 0; text-align: center; }
.pb-track { display: block; height: 7px; border-radius: 999px; background: #e8e2da; transform-origin: left center; }
.pb-step.is-done .pb-track { background: var(--c-green); }
.pb-step.is-current .pb-track { background: var(--c-blue); box-shadow: 0 0 0 3px rgba(91, 127, 227, 0.16); }
.pb-complete .pb-step.is-current .pb-track { background: var(--c-green); box-shadow: 0 0 0 3px rgba(76, 194, 122, 0.2); }
.pb-hold .pb-step.is-current .pb-track { background: #f6c94a; box-shadow: 0 0 0 3px rgba(246, 201, 74, 0.28); }
.pb-label { display: block; position: relative; left: 50%; transform: translateX(-50%); width: max-content; max-width: 10rem; margin-top: 0.5rem; font-size: 0.78rem; line-height: 1.2; color: var(--ui-text-3); white-space: nowrap; }
.pb-step.is-done .pb-label { color: var(--ui-text-2); }
.pb-step.is-current .pb-label { color: var(--ui-text); font-weight: 700; }
.pb-complete .pb-step.is-current .pb-label { color: var(--ui-green-text); }
.pb-hold .pb-step.is-current .pb-label { color: #8a6500; }
.pb-date { display: block; margin-top: 0.1rem; font-size: 0.66rem; line-height: 1.1; min-height: 0.8rem; color: var(--ui-text-3); font-variant-numeric: tabular-nums; }
.pb-step.is-current .pb-date { color: var(--ui-text-2); }
/* 案件一覧の小さい版 */
.pb-steps-sm { gap: 3px; width: 120px; margin-top: 0.2rem; }
.pb-steps-sm .pb-track { height: 5px; }
.pb-steps-sm .pb-label, .pb-steps-sm .pb-date { display: none; }
.pb-steps-sm .pb-step.is-current .pb-track { box-shadow: none; }
/* 案件進捗の行では帯を少し太く */
.pb-row .pb-track { height: 8px; }
/* 動き: 済んだ区間が左から順に伸び、いまの区間がゆっくり呼吸する */
@keyframes ui-breathe { 0%, 100% { opacity: 1; } 50% { opacity: 0.5; } }
.pb-step.is-done .pb-track, .pb-step.is-current .pb-track { animation: ui-draw 0.45s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.pb-step:nth-child(2) .pb-track { animation-delay: 0.07s; }
.pb-step:nth-child(3) .pb-track { animation-delay: 0.14s; }
.pb-step:nth-child(4) .pb-track { animation-delay: 0.21s; }
.pb-step:nth-child(5) .pb-track { animation-delay: 0.28s; }
.pb-step:nth-child(6) .pb-track { animation-delay: 0.35s; }
.pb-step:nth-child(7) .pb-track { animation-delay: 0.42s; }
.pb-steps:not(.pb-complete):not(.pb-steps-sm) .pb-step.is-current .pb-track { animation: ui-draw 0.45s cubic-bezier(0.2, 0.7, 0.2, 1) both, ui-breathe 2.8s ease-in-out 1.2s infinite; }
.pb-steps-sm .pb-track { animation: none !important; }
@media (max-width: 575.98px) {
  .pb-track { height: 6px; }
  .pb-row .pb-track { height: 6px; }
  .pb-label, .pb-date { display: none; }
  .pb-step.is-current .pb-label { display: block; font-size: 0.74rem; }
  .pb-step.is-current .pb-date { display: block; }
}

/* 保留ボタン */
.btn-outline-warning { --bs-btn-color: #8a6500; --bs-btn-border-color: #f1d27a; --bs-btn-hover-bg: var(--ui-yellow-soft); --bs-btn-hover-color: #8a6500; --bs-btn-hover-border-color: #e3bd4f; --bs-btn-active-bg: #ffe9a8; --bs-btn-active-color: #8a6500; --bs-btn-active-border-color: #e3bd4f; }

/* ---- ログイン ---- */
.login-wrap { max-width: 440px; margin: 2rem auto 0; }
.login-card .card-body { padding: 2.25rem 2rem; }
.login-mark { width: 56px; height: 56px; border-radius: 16px; background: linear-gradient(135deg, var(--c-blue), var(--c-indigo)); color: #fff; display: flex; align-items: center; justify-content: center; font-size: 1.5rem; margin: 0 auto 1rem; }
.login-title { font-size: 1.5rem; text-align: center; margin-bottom: 0.25rem; }
.login-sub { color: var(--ui-text-2); font-size: 0.9rem; text-align: center; margin-bottom: 1.25rem; }
/* ---- 月次アンケート（回答） ---- */
.mq-wrap { max-width: 1040px; margin: 0 auto; }
.mq-prefill-note:not(:empty), .rq-prefill-note:not(:empty) { margin-top: 0.4rem; padding: 0.35rem 0.7rem; border-radius: var(--ui-radius-sm, 8px); background: var(--ui-accent-soft); color: var(--ui-accent-text); font-size: 0.82rem; }
.mq-head { text-align: center; margin: 0.5rem 0 1.25rem; }
.mq-badge { display: inline-block; padding: 0.2rem 0.8rem; border-radius: 999px; background: var(--ui-accent-soft); color: var(--ui-accent-text); font-weight: 600; font-size: 0.85rem; }
.mq-title { font-size: 1.9rem; letter-spacing: -0.03em; margin: 0.5rem 0 0.35rem; }
.mq-sub { color: var(--ui-text-2); font-size: 0.95rem; margin: 0; }
.mq-card .card-body { padding: 1.5rem 1.75rem; }
.mq-identity { padding-bottom: 1.25rem; margin-bottom: 0.5rem; border-bottom: 1px solid var(--ui-line); }
/* 回答済みのIDを入れたとき: 設問を隠してIDの欄だけ残す（打ち間違えたら直せるように） */
#mq-form.mq-only-id { margin-bottom: 1rem; }
#mq-form.mq-only-id .card-body > :not(.mq-identity), #mq-form.mq-only-id .mq-identity .row > :not(:first-child) { display: none !important; }
#mq-form.mq-only-id .mq-identity { padding-bottom: 0; margin-bottom: 0; border-bottom: 0; }
.mq-emp-ok { color: var(--ui-green-text); font-weight: 600; }
.mq-emp-ng { color: #dc3545; }
.mq-q { padding: 1.1rem 0; border-bottom: 1px solid var(--ui-line); }
.mq-q-head { display: flex; align-items: baseline; gap: 0.6rem; margin-bottom: 0.7rem; }
.mq-no { display: inline-flex; align-items: center; justify-content: center; min-width: 1.7rem; height: 1.7rem; background: var(--ui-text); color: #fff; font-size: 0.8rem; font-weight: 700; flex: 0 0 auto; align-self: center; border-radius: 999px; padding: 0 0.5rem; }
.mq-text { font-weight: 600; font-size: 1.02rem; line-height: 1.4; }
.mq-optional { font-size: 0.72rem; color: var(--ui-text-3); border: 1px solid var(--ui-line); border-radius: 4px; padding: 0 0.35rem; align-self: center; white-space: nowrap; }
.mq-required { font-size: 0.72rem; color: var(--ui-red-text); background: var(--ui-red-soft); border-radius: 4px; padding: 0 0.35rem; align-self: center; white-space: nowrap; font-weight: 700; }
.mq-options { display: flex; flex-wrap: wrap; gap: 0.5rem; }
.mq-list-input { display: flex; flex-direction: column; gap: 0.45rem; }
.mq-list-row { display: flex; align-items: center; gap: 0.35rem; }
.mq-list-row .form-control { flex: 1; }
.mq-list-del { border: 0; background: none; color: var(--ui-text-3); font-size: 1.25rem; line-height: 1; padding: 0 0.35rem; cursor: pointer; }
.mq-list-del:hover { color: var(--ui-red-text); }
.mq-list-actions { display: flex; flex-wrap: wrap; gap: 0.4rem; }
.mq-option { position: relative; cursor: pointer; margin: 0; }
.mq-option input { position: absolute; opacity: 0; width: 0; height: 0; }
.mq-option span { display: inline-block; padding: 0.55rem 1rem; border-radius: 999px; background: var(--ui-fill); color: var(--ui-text); font-size: 0.95rem; font-weight: 500; border: 1.5px solid transparent; transition: all 0.15s ease; user-select: none; }
.mq-option:hover span { background: #e9e3db; }
.mq-option input:checked + span { background: var(--ui-accent); color: #fff; box-shadow: 0 2px 8px rgba(74, 111, 220, 0.3); }
.mq-option input:focus-visible + span { box-shadow: 0 0 0 4px rgba(74, 111, 220, 0.2); }
.mq-err:empty { display: none; }
.mq-err { margin-top: 0.4rem; }
.mq-done .card-body { padding: 2.5rem 1.75rem; }
.mq-check, .rq-check { width: 64px; height: 64px; border-radius: 50%; background: var(--c-green); color: #fff; display: flex; align-items: center; justify-content: center; font-size: 2rem; margin: 0 auto 1rem; animation: ui-pop 0.5s cubic-bezier(0.3, 1.4, 0.4, 1) both; }
@media (max-width: 575.98px) {
  .mq-card .card-body { padding: 1.1rem 1rem; }
  .mq-title { font-size: 1.5rem; }
  .mq-option span { padding: 0.5rem 0.85rem; font-size: 0.9rem; }
}
/* ---- アンケート結果分析: 設問ごとの割合の帯・自由記述の一覧 ---- */
.mq-stat-head { display: flex; align-items: center; gap: 0.6rem; margin-bottom: 0.9rem; }
.mq-bars { display: flex; flex-direction: column; gap: 0.5rem; }
.mq-bar-row { display: grid; grid-template-columns: minmax(90px, 32%) 1fr minmax(80px, auto); gap: 0.75rem; align-items: center; font-size: 0.9rem; }
.mq-bar-label { color: var(--ui-text); }
.mq-bar { height: 10px; border-radius: 999px; background: var(--ui-fill); overflow: hidden; }
.mq-bar span { display: block; height: 100%; border-radius: 999px; background: var(--c-blue); transform-origin: left center; animation: ui-draw 0.7s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.mq-bar-row:nth-child(2) .mq-bar span { background: #7d98e9; }
.mq-bar-row:nth-child(3) .mq-bar span { background: #a3b5ef; }
.mq-bar-row:nth-child(4) .mq-bar span { background: #c2cdf4; }
.mq-bar-row:nth-child(n+5) .mq-bar span { background: #dce3fa; }
.mq-bar-val { text-align: right; font-variant-numeric: tabular-nums; font-weight: 600; white-space: nowrap; }
.mq-list { list-style: none; margin: 0; padding: 0; }
.mq-list li { padding: 0.5rem 0; border-top: 1px solid var(--ui-line); font-size: 0.92rem; }
.mq-list li:first-child { border-top: 0; padding-top: 0; }
/* ---- 説明の吹き出し（ⓘ にマウスを1秒ほど置くと出る） ---- */
.tip { display: inline-flex; align-items: center; margin-left: 0.3rem; color: var(--ui-text-2); font-size: 0.9rem; font-weight: 400; line-height: 1; vertical-align: middle; cursor: help; }
.tip:hover, .tip:focus-visible { color: #5a52c2; outline: none; }
.section-title > .tip { margin-left: -0.3rem; }
.tooltip.tip-balloon { --bs-tooltip-bg: #fff; --bs-tooltip-color: var(--ui-text); --bs-tooltip-max-width: 380px; --bs-tooltip-opacity: 1; --bs-tooltip-font-size: 0.8rem; --bs-tooltip-padding-x: 0.8rem; --bs-tooltip-padding-y: 0.6rem; --bs-tooltip-border-radius: 0.6rem; filter: drop-shadow(0 6px 16px rgba(60, 44, 28, 0.18)) drop-shadow(0 0 1px rgba(60, 44, 28, 0.45)); }
.tooltip.tip-balloon .tooltip-inner { text-align: left; white-space: pre-line; line-height: 1.6; }
/* ---- 設問エディタ ---- */
.qe-q { border: 1px solid var(--ui-line); box-shadow: none; }
.qe-handle { min-width: 2.4rem; }
.qe-index { display: inline-block; min-width: 2rem; text-align: center; border-radius: 999px; padding: 0.1rem 0.45rem; background: var(--ui-fill); color: var(--ui-text); font-weight: 700; font-size: 0.85rem; }
.qe-q.qe-sub { margin-left: 2rem; border-left: 3px solid #b8b3f2; }
.qe-q.qe-sub .qe-index { background: var(--ui-text-2); color: #fff; }
.qe-cond { color: #5a52c2; font-weight: 600; margin-bottom: 0.5rem; }
.qe-choice { display: grid; grid-template-columns: minmax(0, 1fr) auto; gap: 0.15rem 0.75rem; align-items: center; margin-bottom: 0.4rem; }
.qe-follow { color: #5a52c2; font-weight: 600; font-size: 0.85rem; white-space: nowrap; }
.qe-orig { grid-column: 1 / -1; font-size: 0.8rem; color: var(--ui-text-2); }
.qe-orig:empty { display: none; }
@media (max-width: 575.98px) { .qe-q.qe-sub { margin-left: 0.75rem; } .qe-choice { grid-template-columns: 1fr; } }
/* ---- 自動化したい業務を登録（入口・AI と対話して登録・手順書を送り登録） ---- */
/* 活動目的: 大きな文字と余白で読ませる（カード・アイコンは使わない） */
.pv { position: relative; isolation: isolate; word-break: auto-phrase; text-wrap: pretty; max-width: 60rem; margin: 0 auto; padding: clamp(1.5rem, 5vw, 4.5rem) 0 clamp(3rem, 6vw, 5rem); }
.pv::before { content: ""; position: absolute; z-index: -1; top: 0; right: 0; width: min(40rem, 80%); height: 30rem; pointer-events: none;
  background: radial-gradient(closest-side at 65% 40%, rgba(255, 190, 150, 0.2), transparent), radial-gradient(closest-side at 35% 60%, rgba(150, 165, 240, 0.18), transparent); }
.pv-kicker { display: flex; align-items: center; gap: 0.75rem; margin: 0 0 1.5rem; font-size: 0.82rem; font-weight: 600; letter-spacing: 0.16em; color: var(--ui-text-2); }
.pv-kicker::before { content: ""; width: 2rem; height: 2px; border-radius: 2px; background: linear-gradient(90deg, var(--c-blue), var(--c-indigo)); }
.pv-headline { margin: 0; font-size: clamp(2.1rem, 5.2vw, 4.25rem); font-weight: 800; line-height: 1.22; letter-spacing: -0.045em; color: var(--ui-text); }
.pv-grad { background: linear-gradient(100deg, #5b7fe3 0%, #8b77dd 55%, #cf86b6 100%); -webkit-background-clip: text; background-clip: text; color: transparent; }
.pv-sub { margin: 1.75rem 0 0; font-size: clamp(1rem, 1.5vw, 1.2rem); font-weight: 500; color: var(--ui-text-2); letter-spacing: 0.01em; }
.pv-hero { margin-bottom: clamp(3rem, 7vw, 5rem); }
.pv-vision { position: relative; overflow: hidden; margin-bottom: clamp(3.5rem, 8vw, 6rem); padding: clamp(2rem, 5vw, 3.75rem); border-radius: 28px; color: var(--ui-text);
  background: radial-gradient(60% 90% at 95% 0%, rgba(255, 200, 165, 0.5), transparent 65%), radial-gradient(55% 85% at 0% 100%, rgba(165, 182, 245, 0.42), transparent 65%), linear-gradient(135deg, #f3f4fe, #faf3f8);
  box-shadow: 0 18px 48px rgba(110, 90, 160, 0.1), inset 0 0 0 1px rgba(255, 255, 255, 0.7); }
.pv-vision .pv-kicker { color: var(--ui-text-2); }
.pv-vision-title { margin: 0; font-size: clamp(1.7rem, 3.8vw, 3rem); font-weight: 800; line-height: 1.3; letter-spacing: -0.04em; }
.pv-vision-text { margin: 1.5rem 0 0; font-size: clamp(1rem, 1.4vw, 1.15rem); line-height: 1.95; color: var(--ui-text-2); }
.pv-steps .pv-kicker { margin-bottom: 0.5rem; }
.pv-chapter { display: grid; grid-template-columns: clamp(4.5rem, 10vw, 8rem) minmax(0, 1fr); gap: 1.5rem; padding: clamp(2rem, 4vw, 3rem) 0; border-top: 1px solid rgba(60, 44, 28, 0.08); }
.pv-no { font-size: clamp(2.25rem, 4.5vw, 3.5rem); font-weight: 200; line-height: 1; letter-spacing: -0.04em; font-variant-numeric: tabular-nums;
  background: linear-gradient(180deg, #7a6fe0, rgba(122, 111, 224, 0.35)); -webkit-background-clip: text; background-clip: text; color: transparent; }
.pv-title { margin: 0.2rem 0 1.1rem; font-size: clamp(1.45rem, 2.6vw, 2.1rem); font-weight: 700; letter-spacing: -0.035em; line-height: 1.3; }
.pv-text { margin: 0; font-size: clamp(0.98rem, 1.2vw, 1.08rem); line-height: 2.05; color: var(--ui-text-2); }
.pv-links { display: flex; flex-wrap: wrap; gap: 0.75rem; margin-top: 1.6rem; }
.pv-link { display: inline-flex; align-items: center; gap: 0.55rem; padding: 0.66rem 1.2rem 0.66rem 1.35rem; border-radius: 999px; font-size: 0.92rem; font-weight: 600; letter-spacing: 0.01em; color: #fff; text-decoration: none;
  background: var(--ui-accent); box-shadow: 0 4px 14px rgba(74, 111, 220, 0.22); transition: background-color 0.2s, box-shadow 0.2s, transform 0.2s; }
.pv-link i { font-size: 0.95em; transition: transform 0.2s; }
.pv-link:hover { color: #fff; text-decoration: none; background: var(--ui-accent-hover); box-shadow: 0 8px 22px rgba(74, 111, 220, 0.3); transform: translateY(-1px); }
.pv-link:hover i { transform: translateX(3px); }
.pv-hero > *, .pv-chapter { animation: pv-in 0.9s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.pv-headline { animation-delay: 0.08s; }
.pv-sub { animation-delay: 0.18s; }
.pv-vision, .pv-steps .pv-kicker { animation: pv-in 0.9s 0.28s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.pv-chapter:nth-of-type(1) { animation-delay: 0.4s; }
.pv-chapter:nth-of-type(2) { animation-delay: 0.52s; }
.pv-chapter:nth-of-type(3) { animation-delay: 0.64s; }
.pv-closing { margin: 0; padding: clamp(3rem, 7vw, 5.5rem) 0 0; border-top: 1px solid rgba(60, 44, 28, 0.08); text-align: center; font-size: clamp(1.5rem, 3.4vw, 2.5rem); font-weight: 800; line-height: 1.35; letter-spacing: -0.04em;
  animation: pv-in 0.9s 0.6s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.pv-closing span { background: linear-gradient(100deg, #5b7fe3, #8b77dd 55%, #cf86b6); -webkit-background-clip: text; background-clip: text; color: transparent; }
@keyframes pv-in { from { opacity: 0; transform: translateY(14px); } to { opacity: 1; transform: none; } }
@media (max-width: 767.98px) {
  .pv-chapter { grid-template-columns: 1fr; gap: 0.75rem; }
  .pv-text br { display: none; }
  .pv-vision { border-radius: 20px; }
}
.rq { margin: 0 auto; }
.rq-top { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 0.75rem 1.5rem; margin-bottom: 1rem; }
.rq-title { font-size: 1.6rem; margin: 0; }
.rq-no { display: inline-flex; align-items: center; justify-content: center; border-radius: 50%; font-weight: 700; }
.rq-card .card-body { padding: 1.5rem 1.75rem; }
.rq-field { margin-bottom: 1.15rem; }
.rq-label { display: flex; align-items: center; gap: 0.45rem; font-weight: 600; margin-bottom: 0.45rem; font-size: 0.95rem; }
.rq-req { font-size: 0.66rem; color: var(--ui-red-text); background: var(--ui-red-soft); border-radius: 4px; padding: 0.05rem 0.35rem; font-weight: 700; }
.rq-pills { display: flex; flex-wrap: wrap; gap: 0.45rem; }
.rq-pill { border: 1.5px solid transparent; background: var(--ui-fill); color: var(--ui-text); border-radius: 999px; padding: 0.45rem 0.95rem; font-size: 0.92rem; font-weight: 500; cursor: pointer; transition: all 0.15s ease; }
.rq-pill:hover { background: #e8e2da; }
.rq-pill:active { transform: scale(0.97); }
.rq-pill.is-on { background: var(--ui-accent); color: #fff; box-shadow: 0 2px 8px rgba(74, 111, 220, 0.3); }
.rq-pill:focus-visible { outline: none; box-shadow: 0 0 0 4px rgba(74, 111, 220, 0.2); }
.rq-field.is-invalid .form-control, .rq-field.is-invalid .form-select { border-color: var(--c-red); background: #fff; }
.rq-field.is-invalid .rq-pill:not(.is-on) { border-color: rgba(238, 106, 95, 0.45); }
.rq-err { color: var(--ui-red-text); font-size: 0.8rem; margin-top: 0.35rem; }
.rq-err:empty { display: none; }
.rq-actions { display: flex; justify-content: flex-end; align-items: center; gap: 0.75rem; margin-top: 1rem; padding-top: 1rem; border-top: 1px solid var(--ui-line); flex-wrap: wrap; }
.rq-done .card-body { padding: 2.5rem 1.75rem; }
.rq-toast { position: fixed; left: 50%; bottom: 24px; transform: translateX(-50%) translateY(16px); background: var(--ui-text); color: #fff; padding: 0.6rem 1.1rem; border-radius: 999px; font-size: 0.9rem; opacity: 0; pointer-events: none; transition: all 0.25s ease; z-index: 2000; box-shadow: 0 8px 24px rgba(60, 44, 28, 0.2); max-width: calc(100% - 32px); }
.rq-toast.is-show { opacity: 1; transform: translateX(-50%) translateY(0); }
@media (max-width: 575.98px) { .rq-card .card-body { padding: 1.1rem 1rem; } .rq-title { font-size: 1.35rem; } .rq-pill { padding: 0.45rem 0.8rem; font-size: 0.88rem; } }
.rq-sec { margin-bottom: 1rem; }
.rq-sec-head { display: flex; flex-wrap: wrap; align-items: center; gap: 0.4rem 0.6rem; margin-bottom: 1.1rem; }
.rq-sec-head .rq-no { width: 1.9rem; height: 1.9rem; background: var(--ui-text); color: #fff; font-size: 0.9rem; }
.rq-sec-title { font-weight: 700; font-size: 1.1rem; letter-spacing: -0.01em; white-space: nowrap; }
.rq-finish { display: flex; flex-wrap: wrap; justify-content: center; gap: 0.75rem; margin: 1.5rem 0; }
.rq-finish .btn { min-width: 260px; }
.rq-done { animation: ui-fade-up 0.4s cubic-bezier(0.2, 0.7, 0.2, 1) both; }
.rq-id-row { display: flex; align-items: flex-end; gap: 1rem; flex-wrap: wrap; }
.rq-id-row .rq-field { margin-bottom: 0.5rem; min-width: 220px; }
.rq-identity { font-weight: 600; font-size: 0.9rem; color: var(--ui-green-text); padding-bottom: 0.9rem; }
.rq-identity.is-ng { color: #dc3545; font-weight: 500; }
.rq-identity:empty { display: none; }
/* ---- ヘッダー1段: 管理者タブは藍色で区別 ---- */
.app-header { z-index: 1030; }
.app-nav .nav-link { font-size: 0.88rem; padding: 0.38rem 0.6rem; }
.nav-sep { width: 1px; height: 1.25rem; background: #dbd4cb; margin: 0 0.4rem 0 0.5rem; align-self: center; }
.nav-lock { align-self: center; color: #665ed6; font-size: 0.8rem; margin-right: 0.1rem; display: inline-flex; align-items: center; gap: 0.3rem; }
.app-nav .nav-link.nav-link-admin { color: #5a52c2; }
.app-nav .nav-link.nav-link-admin:hover { background: rgba(102, 94, 214, 0.08); color: #3f3a86; }
.app-nav .nav-link.nav-link-admin.active { background: #665ed6; color: #fff; }
/* 右上の管理者メニュー（目立たせない） */
.nav-admin { background: none; border: 0; padding: 0.4rem 0.5rem; font-size: 0.78rem; color: var(--ui-text-3); text-decoration: none; white-space: nowrap; border-radius: 999px; margin-left: 0.5rem; }
.nav-admin:hover { color: var(--ui-text-2); background: rgba(60, 44, 28, 0.04); text-decoration: none; }
@media (min-width: 1200px) and (max-width: 1399.98px) {
  .app-nav .navbar-nav .nav-link { font-size: 0.8rem; padding: 0.35rem 0.26rem; }
  .app-nav .navbar-brand { font-size: 0.92rem; margin-right: 0.5rem; }
  .app-nav > .container { padding-left: 1.25rem; padding-right: 1.25rem; }
  .nav-admin { margin-left: 0.25rem; }
  .nav-sep { margin: 0 0.25rem; }
}
/* 管理者のタブも並ぶとき（ログイン中）は、ナビが1段に収まるように、1700px 未満では詰め、1500px 未満ではプロジェクト名を隠し、1300px 未満ではさらに詰める（左上の「0」で戻れる） */
@media (min-width: 1400px) and (max-width: 1699.98px) {
  .app-nav:has(.nav-link-admin) .navbar-nav .nav-link { font-size: 0.8rem; padding: 0.35rem 0.26rem; }
  .app-nav:has(.nav-link-admin) .navbar-brand { font-size: 0.92rem; margin-right: 0.5rem; }
  .app-nav:has(.nav-link-admin) .nav-admin { margin-left: 0.25rem; }
  .app-nav:has(.nav-link-admin) .nav-sep { margin: 0 0.25rem; }
}
@media (min-width: 1200px) and (max-width: 1499.98px) {
  .app-nav:has(.nav-link-admin) .brand-text { display: none; }
}
@media (min-width: 1200px) and (max-width: 1299.98px) {
  .app-nav:has(.nav-link-admin) .navbar-nav .nav-link { padding-left: 0.2rem; padding-right: 0.2rem; }
}
@media (max-width: 1199.98px) {
  .nav-sep { width: 100%; height: 1px; margin: 0.4rem 0; }
  .nav-lock { align-self: flex-start; font-size: 0.78rem; font-weight: 700; margin: 0.1rem 0 0.1rem 0.75rem; }
  .nav-lock::after { content: "管理者"; }
}


/* ---- アンケート結果分析 ---- */
.sa-tabs .nav-link { font-weight: 600; }
.sa-delta { font-weight: 600; color: var(--ui-text-2); }
.sa-delta.is-good { color: var(--ui-green-text); }
.sa-delta.is-bad { color: var(--ui-red-text); }
.sa-table th, .sa-table td, .sa-matrix th, .sa-matrix td { white-space: nowrap; }
.sa-matrix td { min-width: 4.2rem; }
.sa-move td.is-same { background: var(--ui-fill); }
.trend-table th, .trend-table td { white-space: nowrap; font-variant-numeric: tabular-nums; font-size: 0.85rem; }

/* ---- 案件進捗: 成果と自動化したい業務を登録への導線 ---- */
.pb-cta { flex: 0 1 auto; display: flex; flex-direction: column; gap: 0.6rem; background: var(--ui-accent); color: #fff; border-radius: var(--ui-radius); padding: 0.9rem 1.25rem; max-width: 100%; }
.pb-cta-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 0.5rem 1rem; }
.pb-cta-text { font-weight: 700; letter-spacing: -0.01em; }
.pb-cta-btn { background: #fff; color: var(--ui-accent); font-weight: 700; border-radius: 999px; padding: 0.45rem 1.1rem; text-decoration: none; white-space: nowrap; }
.pb-cta-btn:hover { background: #f0f3fd; color: var(--ui-accent); text-decoration: none; }
.pb-cta-link { color: #fff; opacity: 0.9; text-decoration: none; font-size: 0.9rem; white-space: nowrap; }
.pb-cta-link:hover { opacity: 1; text-decoration: underline; color: #fff; }

/* ---- 月次アンケート: 枝番つきの条件つき設問 ---- */
.mq-q.mq-sub { margin-left: 1.1rem; padding-left: 1rem; border-left: 3px solid var(--ui-line); }
.mq-q.mq-sub .mq-no { background: var(--ui-text-2); }

/* ---- 業務マップ: 同じアウトプット（統合候補） ---- */
.lg-dupout { background: #ffe5d0; border-color: #fd7e14; border-style: dashed; border-width: 2px; }
.fe-cls-dupout { --fe-fill: #ffe5d0; --fe-stroke: #fd7e14; background: var(--fe-fill); border-color: var(--fe-stroke); border-style: dashed; color: #7a3a00; transform: skewX(-6deg); }
.fe-cls-dupout .fe-text { transform: skewX(6deg); }
/* 書類などの形の箱は、形（.fe-shape-bg）の色を使う。四角の枠・塗り・傾きは付けない */
.fe-shape-doc.fe-cls-dupout { background: transparent; border-color: transparent; transform: none; }
.fe-shape-doc.fe-cls-dupout .fe-text { transform: none; }
.fe-cls-dupout .fe-shape-bg path { stroke-dasharray: 6 3; }

/* ---- 自動化したい業務を登録: 業務の選択・月次アンケートからの続き・手順書を送り登録・AI との聞き取り・流れ図の手直し ---- */
.rq-intro { flex: 1 1 100%; }
.rq-lead { margin: 0.25rem 0 0; font-size: 1.05rem; font-weight: 600; }
.rq-sub { margin: 0.2rem 0 0; font-size: 0.9rem; color: var(--ui-text-2); }
.rq-plan { display: flex; flex-wrap: wrap; justify-content: center; gap: 0.6rem; margin: 0.9rem auto 0.6rem; }
.rq-plan-item { min-width: 10rem; padding: 0.6rem 1rem; border-radius: var(--ui-radius-sm); background: var(--ui-fill); }
.rq-plan-label { font-size: 0.78rem; color: var(--ui-text-2); }
.rq-plan-value { font-size: 1.25rem; font-weight: 700; line-height: 1.4; }
.rq-plan-note { font-size: 0.75rem; color: var(--ui-text-2); }
.rq-registered { display: flex; flex-direction: column; gap: 0.25rem; margin-bottom: 0.75rem; }
.rq-reg { display: flex; align-items: center; gap: 0.5rem; padding: 0.35rem 0.6rem; background: var(--ui-fill); border-radius: var(--ui-radius-sm); }
.rq-reg-name { font-weight: 600; }
.rq-reg-meta { color: var(--ui-text-2); font-size: 0.85rem; margin-left: auto; white-space: nowrap; }
.rq-history { margin-top: 1.25rem; padding-top: 0.75rem; border-top: 1px dashed var(--ui-line); }
.rq-history > summary { display: inline-flex; align-items: center; gap: 0.35rem; cursor: pointer; list-style: none; color: var(--ui-text-2); font-size: 0.85rem; }
.rq-history > summary::-webkit-details-marker { display: none; }
.rq-history > summary::before { content: "\25B8"; transition: transform 0.15s; }
.rq-history[open] > summary::before { transform: rotate(90deg); }

.rq-history .rq-reg { background: transparent; border: 1px solid var(--ui-line); font-size: 0.85rem; }
.rq-history .rq-reg-name { font-weight: 500; }
.rq-reg-new { padding: 0 0.45rem; border-radius: 999px; background: var(--ui-accent-soft); color: var(--ui-accent-text); font-size: 0.7rem; font-weight: 600; }
.rq-suggest { display: flex; flex-wrap: wrap; gap: 0.4rem; align-items: center; margin-bottom: 0.6rem; }
.rq-suggest-label { font-size: 0.85rem; color: var(--ui-text-2); }
.rq-suggest-row { display: flex; flex-wrap: wrap; gap: 0.4rem; align-items: center; width: 100%; }
.rq-from { background: var(--ui-accent-soft); border-radius: var(--ui-radius-sm); padding: 0.7rem 0.9rem; margin-bottom: 0.9rem; }
.rq-from-title { font-weight: 700; color: var(--ui-accent-text); margin-bottom: 0.15rem; }
.rq-from-list { display: flex; flex-wrap: wrap; gap: 0.15rem 1rem; margin-top: 0.45rem; }
.rq-from-item { font-size: 0.88rem; }
.rq-from-item.is-done { color: var(--ui-green-text); }
.rq-from-item.is-now { font-weight: 700; color: var(--ui-accent-text); }
.mq-next { margin-top: 1.1rem; padding-top: 1rem; border-top: 1px solid var(--ui-line); }
.mq-next-title { font-weight: 700; margin-bottom: 0.45rem; }
.mq-next-tasks { display: flex; flex-wrap: wrap; justify-content: center; gap: 0.15rem 0.9rem; margin-bottom: 0.6rem; font-size: 0.92rem; }
.mq-next-tasks span::before { content: "・"; color: var(--ui-text-2); }
.rq-pick-row { display: flex; gap: 0.5rem; }
/* 入口: 「AI と対話して登録」と「手順書を送り登録」の大きなボタン。見出しの下の残りの高さの上下の真ん中に置く */
body:has(.rq-choose) { display: flex; flex-direction: column; min-height: 100vh; min-height: 100dvh; }
body:has(.rq-choose) > main { flex: 1 0 auto; display: flex; flex-direction: column; }
.rq-choose { flex: 1 0 auto; display: flex; flex-direction: column; width: 100%; }  /* .rq の margin: auto で中身の幅に縮まないように */
.rq-choose .rq-ways { margin-block: auto; padding-bottom: 1.5rem; }
/* ボタンは横に伸ばしすぎない（1つ 36rem まで。説明が2行に収まる幅）。2つの間はしっかりあける */
.rq-ways { display: grid; grid-template-columns: repeat(2, minmax(0, 36rem)); justify-content: center; gap: 1.5rem clamp(2rem, 5vw, 4.5rem); }
/* ボタンの形: 色の枠・下の厚み（押すと沈む）・アイコンと文字と矢印を横に並べて上下の真ん中に */
.rq-way { --way: var(--ui-accent); --way-line: #b6c4f1; --way-edge: #b3c1ee; --way-soft: #f3f5fe; position: relative; display: flex; align-items: center; gap: 1.6rem; min-height: clamp(10rem, 26vh, 15rem); padding: 1.75rem 2rem; border: 2px solid var(--way-line); border-radius: var(--ui-radius); background: linear-gradient(180deg, #fff 0%, var(--way-soft) 100%); box-shadow: 0 5px 0 var(--way-edge), 0 12px 26px rgba(60, 44, 28, 0.08); color: var(--ui-text); text-decoration: none; transition: transform 0.12s ease, box-shadow 0.12s ease, border-color 0.12s ease; }
.rq-way.is-doc { --way: var(--ui-green); --way-line: #a6d9b4; --way-edge: #a4d4b1; --way-soft: #effaf2; }
a.rq-way:hover { transform: translateY(-2px); border-color: var(--way); box-shadow: 0 7px 0 var(--way-edge), 0 18px 34px rgba(60, 44, 28, 0.12); color: var(--ui-text); text-decoration: none; }
a.rq-way:active { transform: translateY(4px); box-shadow: 0 1px 0 var(--way-edge), 0 4px 10px rgba(60, 44, 28, 0.08); }
a.rq-way:focus-visible { outline: none; box-shadow: 0 5px 0 var(--way-edge), 0 0 0 4px rgba(74, 111, 220, 0.3); }
.rq-way-icon { flex: 0 0 auto; display: inline-flex; align-items: center; justify-content: center; width: 5rem; height: 5rem; border-radius: 1.35rem; color: #fff; font-size: 2.5rem; box-shadow: 0 4px 12px rgba(60, 44, 28, 0.12); }
.rq-way.is-ai .rq-way-icon { background: linear-gradient(135deg, #5b7fe3, #7d98e9); }
.rq-way.is-doc .rq-way-icon { background: linear-gradient(135deg, #45ad6c, #52c17c); }
.rq-way-body { flex: 1 1 auto; min-width: 0; display: flex; flex-direction: column; gap: 0.45rem; }
.rq-way-title { font-size: 1.85rem; font-weight: 700; letter-spacing: -0.02em; line-height: 1.3; }
.rq-way-text { color: var(--ui-text-2); font-size: 1rem; line-height: 1.65; }
.rq-way-go { flex: 0 0 auto; display: inline-flex; align-items: center; justify-content: center; width: 3.25rem; height: 3.25rem; border-radius: 50%; background: var(--way); color: #fff; font-size: 1.5rem; box-shadow: 0 3px 8px rgba(60, 44, 28, 0.18); transition: transform 0.12s; }
a.rq-way:hover .rq-way-go { transform: translateX(4px); }
.rq-way.is-off { --way-line: var(--ui-line); background: var(--ui-surface); box-shadow: none; cursor: not-allowed; }
.rq-way.is-off .rq-way-icon { filter: grayscale(1); opacity: 0.45; }
.rq-way.is-off .rq-way-title, .rq-way.is-off .rq-way-text { opacity: 0.55; }
.rq-way-off { margin-top: 0.35rem; font-size: 0.9rem; color: var(--ui-yellow-text); background: var(--ui-yellow-soft); border-radius: var(--ui-radius-sm); padding: 0.45rem 0.75rem; cursor: auto; }
/* 2つを横に並べると名前が折れる幅では、縦に並べる */
@media (max-width: 1199.98px) {
  .rq-ways { grid-template-columns: minmax(0, 36rem); gap: 1.5rem; }
}
@media (max-width: 767.98px) {
  .rq-ways { grid-template-columns: 1fr; gap: 1.1rem; }
  .rq-way { min-height: 0; gap: 1rem; padding: 1.25rem 1.1rem; }
  .rq-way-icon { width: 3.25rem; height: 3.25rem; font-size: 1.6rem; border-radius: 0.95rem; }
  .rq-way-title { font-size: 1.3rem; }
  .rq-way-text { font-size: 0.95rem; }
  .rq-way-go { width: 2.5rem; height: 2.5rem; font-size: 1.2rem; }
}
.rq-drop { display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 0.3rem; padding: 1.1rem; margin: 0; border: 2px dashed var(--ui-line); border-radius: var(--ui-radius-sm); background: var(--ui-fill); color: var(--ui-text-2); cursor: pointer; text-align: center; transition: border-color 0.15s, background 0.15s; }
.rq-drop:hover, .rq-drop.is-over { border-color: var(--ui-accent); background: var(--ui-accent-soft); color: var(--ui-accent-text); }
.rq-drop > .bi { font-size: 1.6rem; }
.rq-field.is-invalid .rq-drop { border-color: var(--c-red); }
.rq-doc-files { list-style: none; padding: 0; margin: 0.5rem 0 0; display: flex; flex-direction: column; gap: 0.3rem; }
.rq-doc-file { display: flex; align-items: center; gap: 0.5rem; padding: 0.35rem 0.5rem; background: var(--ui-surface); border: 1px solid var(--ui-line); border-radius: 8px; }
.rq-doc-file > .bi { font-size: 1.15rem; color: var(--ui-text-2); }
.rq-doc-file > .bi-file-earmark-excel { color: #1d7a3b; }
.rq-doc-file > .bi-file-earmark-word { color: #2b5797; }
.rq-doc-file > .bi-file-earmark-ppt { color: #c43e1c; }
.rq-doc-file > .bi-file-earmark-pdf { color: #c0001f; }
.rq-doc-fname { flex: 1 1 auto; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.rq-doc-fsize { color: var(--ui-text-2); font-size: 0.85rem; white-space: nowrap; }
.rq-doc-fdel { padding: 0 0.25rem; color: var(--ui-text-2); }
.rq-doc-total { color: var(--ui-text-2); font-size: 0.85rem; text-align: right; }
.rq-doc-total.is-over { color: var(--ui-red-text); font-weight: 600; }
/* 左が流れ図、右が会話。境目（.rq-splitter）をドラッグして幅を変える（--rq-split = 流れ図の幅の %） */
.rq-intake { display: grid; grid-template-columns: minmax(0, calc(var(--rq-split, 62) * 1%)) 18px minmax(0, 1fr); gap: 0; align-items: start; }
.rq-splitter { align-self: stretch; min-height: 12rem; display: flex; justify-content: center; cursor: col-resize; touch-action: none; outline: none; }
.rq-splitter span { width: 4px; margin: 0.6rem 0; border-radius: 4px; background: #ded6cb; transition: background 0.15s, width 0.15s; }
.rq-splitter:hover span, .rq-splitter:focus-visible span, .rq-splitter.is-drag span { background: var(--ui-accent); width: 5px; }
body.rq-resizing { cursor: col-resize; user-select: none; }
.rq-flowpane { position: sticky; top: 72px; background: var(--ui-fill); border-radius: var(--ui-radius); padding: 0.75rem; min-height: 16rem; transition: box-shadow 0.4s; }
.rq-flowpane.is-done { box-shadow: 0 0 0 3px var(--ui-green-soft), 0 0 0 5px var(--ui-green); }
/* AI が確かめた似た業務の手順と流れ（自分の流れ図の下に出して見比べる）。出ているあいだは枠が長くなるので、画面に貼り付けない */
.rq-flowpane.has-similar { position: static; }
.rq-similar { margin-top: 0.9rem; padding-top: 0.75rem; border-top: 1px dashed #ddd6cd; animation: rq-slide 0.4s ease-out; }
.rq-similar-head { display: flex; align-items: center; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.4rem; }
.rq-similar-tag { display: inline-flex; align-items: center; gap: 0.2rem; font-size: 0.78rem; font-weight: 700; padding: 0.1rem 0.6rem; border-radius: 999px; background: var(--ui-accent-soft); color: var(--ui-accent-text); }
.rq-similar-close { font-size: 0.6rem; }
.rq-similar-item + .rq-similar-item { margin-top: 0.9rem; }
.rq-similar-title { display: flex; flex-wrap: wrap; align-items: baseline; gap: 0.15rem 0.5rem; font-size: 0.92rem; }
.rq-similar-wp, .rq-similar-out, .rq-similar-none { color: var(--ui-text-2); font-size: 0.8rem; }
.rq-similar-flow { background: var(--ui-surface); border-radius: var(--ui-radius-sm); padding: 0.5rem; margin: 0.35rem 0 0; display: flex; justify-content: center; }
.rq-similar-flow svg { max-width: 100%; height: auto; }
.rq-similar-steps { margin: 0.5rem 0 0; padding-left: 1.3rem; font-size: 0.86rem; }
.rq-similar-steps li { margin: 0.15rem 0; }
.rq-flowhead { display: flex; align-items: center; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.5rem; }
.rq-flowtitle { font-weight: 700; }
.rq-flowhead-right { display: flex; align-items: center; gap: 0.35rem; }
.rq-replay { padding: 0 0.25rem; font-size: 0.8rem; text-decoration: none; }
.rq-note { margin-top: 0.5rem; max-width: 440px; align-self: center; font-size: 0.78rem; color: var(--ui-accent-text); background: var(--ui-accent-soft); border-radius: 999px; padding: 0.15rem 0.7rem; cursor: pointer; }
.rq-note.is-new { animation: rq-slide 0.35s ease-out; }
.rq-stepcount { font-size: 0.8rem; font-weight: 600; color: var(--ui-accent-text); background: var(--ui-accent-soft); border-radius: 999px; padding: 0.15rem 0.6rem; display: inline-block; }
.rq-stepcount.is-bump { animation: rq-bump 0.5s ease-out; }
.rq-flowwrap { position: relative; }
.rq-flowbox { background: var(--ui-surface); border-radius: var(--ui-radius-sm); padding: 0.5rem; overflow: hidden; min-height: 9rem; display: flex; align-items: center; justify-content: center; }
/* 線・箱を手で消す: 線は当たりを太くして押しやすくし、押した線・箱は色を変える */
/* 聞き取りの流れ図: 業務マップの編集と同じ部品（箱をつまんで動かす・線を引く）を、流れ図の欄に載せる。欄の高さは図に合わせ、中にスクロールバーは出さない */
.rq-fe .fe-container { flex: none; height: 300px; border: 0; border-radius: var(--ui-radius-sm); background: var(--ui-surface); }
.rq-fe .fe-node { max-width: 180px; }
.rq-fe .fe-node.fe-step { max-width: 210px; cursor: pointer; }
.rq-fe .fe-node.fe-hide { visibility: hidden; pointer-events: none; }
.rq-fe .fe-node.fe-new { animation: rq-pop 0.6s ease-out; }
.rq-fe .fe-node.rq-node-on { outline: 3px solid var(--ui-accent); outline-offset: 2px; z-index: 6; }
.rq-fe.fe-busy .fe-container { pointer-events: none; }
.rq-fe .fe-popover { z-index: 110; }
.rq-fe #fe-handoff-row, .rq-fe #fe-edge-label, .rq-fe #fe-edge-type { display: none !important; }
.fe-frame { fill: var(--ui-place); stroke: #cfc6ba; stroke-width: 1.2px; stroke-dasharray: 5 4; }
.fe-frame-title { font-size: 11.5px; font-weight: 700; fill: #6f6a64; }
.fe-frame-title .fe-frame-icon { font-family: "bootstrap-icons"; font-weight: 400; }
.rq-flow-empty { color: var(--ui-text-3); font-size: 0.9rem; }
.rq-steps { margin: 0.6rem 0 0; padding-left: 1.3rem; font-size: 0.88rem; }
.rq-steps li { margin: 0.15rem 0; }
.rq-step { border-radius: 8px; padding: 0.1rem 0.2rem; }
.rq-step-grip { display: inline-block; margin-right: 0.15rem; color: var(--ui-text-2); cursor: grab; touch-action: none; opacity: 0.55; }
.rq-step-grip:hover { opacity: 1; }
.rq-step-text { cursor: pointer; border-radius: 6px; padding: 0.05rem 0.25rem; }
.rq-step-text:hover { background: var(--ui-accent-soft); }
.rq-step-text::after { content: "\F4CB"; font-family: "bootstrap-icons"; margin-left: 0.4rem; font-size: 0.75rem; color: var(--ui-accent-text); opacity: 0; }
.rq-step-text:hover::after { opacity: 1; }
.rq-step.is-dragging { background: var(--ui-accent-soft); box-shadow: 0 4px 14px rgba(60, 44, 28, 0.16); }
body.rq-step-dragging, body.rq-step-dragging * { cursor: grabbing !important; user-select: none; }
.rq-step.is-editing > .rq-step-text { background: var(--ui-accent-soft); }
.rq-pop { position: absolute; z-index: 120; width: min(24rem, calc(100% - 0.5rem)); background: var(--ui-surface); border-radius: var(--ui-radius-sm);
  box-shadow: 0 10px 32px rgba(60, 44, 28, 0.24), 0 0 0 2px var(--ui-accent-soft); padding: 0.6rem 0.75rem 0.75rem; animation: rq-slide 0.15s ease-out; }
.rq-pop-head { display: flex; align-items: center; justify-content: space-between; gap: 0.5rem; margin-bottom: 0.35rem; font-weight: 700; font-size: 0.9rem; }
.rq-pop-head .btn-close { font-size: 0.6rem; }
.rq-pop-move { margin-left: auto; display: inline-flex; gap: 0.15rem; }
.rq-pop-move .btn { padding: 0 0.35rem; font-size: 0.76rem; text-decoration: none; }
.rq-step-form { display: grid; gap: 0.45rem; }
.rq-sf { display: block; margin: 0; flex: 1 1 9rem; min-width: 0; }
.rq-sf-label { display: block; font-size: 0.74rem; font-weight: 600; color: var(--ui-text-2); margin-bottom: 0.1rem; }
.rq-sf-row { display: flex; flex-wrap: wrap; gap: 0.45rem; }
.rq-sf-recrow { display: flex; gap: 0.3rem; margin-bottom: 0.25rem; }
.rq-sf-recrow input { flex: 1 1 0; min-width: 0; }
.rq-sf-del { flex: 0 0 auto; padding: 0 0.3rem; }
.rq-sf-add { padding: 0; font-size: 0.8rem; text-decoration: none; }
.rq-sf-actions { display: flex; flex-wrap: wrap; align-items: center; gap: 0.4rem; }
.rq-sf-actions .rq-sf-remove { margin-left: auto; }
.rq-step-add { padding: 0.1rem 0.7rem; font-size: 0.8rem; font-weight: 600; border-radius: 999px; background: var(--ui-accent-soft); color: var(--ui-accent-text); border: 1px solid transparent; }
.rq-step-add:hover, .rq-step-add:focus-visible { background: var(--ui-surface); color: var(--ui-accent-text); border-color: var(--ui-accent); }
.rq-flowpane.is-hint .rq-steps { animation: rq-bump 0.5s ease-out 2; }
.rq-steps li.is-new { animation: rq-slide 0.5s ease-out; }
.rq-chatpane { display: flex; flex-direction: column; gap: 0.5rem; min-height: 16rem; position: sticky; top: 72px; }  /* 流れ図が縦に長いときも、会話は画面に残す */
.rq-chathead { display: flex; justify-content: space-between; align-items: center; font-size: 0.85rem; color: var(--ui-text-2); }
.rq-messages { display: flex; flex-direction: column; gap: 0.45rem; max-height: 22rem; overflow-y: auto; padding: 0.25rem 0.1rem; }
.rq-msg { max-width: 88%; padding: 0.5rem 0.75rem; border-radius: 14px; font-size: 0.95rem; line-height: 1.45; white-space: pre-wrap; word-break: break-word; }
.rq-msg.is-ai { background: var(--ui-fill); color: var(--ui-text); align-self: flex-start; border-bottom-left-radius: 4px; }
.rq-msg.is-user { background: var(--ui-accent); color: #fff; align-self: flex-end; border-bottom-right-radius: 4px; }
.rq-msg.is-new { animation: rq-slide 0.35s ease-out; }
.rq-msg.is-back { cursor: pointer; }
.rq-msg.is-back:hover, .rq-msg.is-back:focus-visible { box-shadow: 0 0 0 2px var(--ui-accent-soft); outline: none; }
.rq-back { display: block; margin-top: 0.4rem; padding: 0.1rem 0.7rem; font-size: 0.78rem; font-weight: 600; border-radius: 999px; border: 1px solid var(--ui-accent); background: var(--ui-surface); color: var(--ui-accent-text); animation: rq-slide 0.15s ease-out; }
.rq-back:hover, .rq-back:focus-visible { background: var(--ui-accent-soft); }
.rq-msg.is-user .rq-back { margin-left: auto; }
.rq-typing { display: flex; gap: 4px; align-items: center; padding: 0.7rem 0.9rem; }
.rq-typing span { width: 7px; height: 7px; border-radius: 50%; background: var(--ui-text-3); animation: rq-dot 1.2s infinite; }
.rq-typing span:nth-child(2) { animation-delay: 0.2s; }
.rq-typing span:nth-child(3) { animation-delay: 0.4s; }
.rq-chips { display: flex; flex-wrap: wrap; gap: 0.4rem; align-items: center; }
.rq-chips-label { width: 100%; font-size: 0.75rem; color: var(--ui-text-3); }
.rq-chip { animation: rq-slide 0.3s ease-out; background: var(--ui-surface); border-color: var(--ui-accent); color: var(--ui-accent-text); font-weight: 600; }
.rq-chip:hover { background: var(--ui-accent-soft); }
.rq-chip .bi { font-size: 0.85em; margin-right: 0.25rem; }
.rq-inputrow { display: flex; gap: 0.4rem; }
.rq-tools { display: flex; gap: 0.4rem; flex-wrap: wrap; }
.rq-confirm { background: var(--ui-green-soft); border-radius: var(--ui-radius-sm); padding: 0.75rem; animation: rq-slide 0.4s ease-out; }
.rq-confirm-q { font-weight: 700; margin-bottom: 0.5rem; }
.rq-final { margin-top: 1rem; padding-top: 1rem; border-top: 1px solid var(--ui-line); }
.rq-dup { background: var(--ui-yellow-soft); color: var(--ui-yellow-text); border-radius: var(--ui-radius-sm); padding: 0.6rem 0.8rem; margin: 0.6rem 0; font-size: 0.92rem; }
.rq-dup .btn { margin: 0.4rem 0.4rem 0 0; }
.rq-final-title { font-weight: 700; margin-bottom: 0.5rem; }
.rq-self { margin: 0.5rem 0; }
.rq-result { text-align: center; padding: 1rem 0 0.5rem; }
.rq-impression { margin-top: 0.4rem; color: var(--ui-accent-text); font-weight: 600; }
.rq-log { display: flex; flex-direction: column; gap: 0.2rem; }
.rq-log-ai { color: var(--ui-text-2); }
.rq-log-user { padding-left: 1rem; }
.rq-steps-table li { margin: 0.1rem 0; }
@keyframes rq-pop { 0% { transform: scale(0.6); opacity: 0; } 60% { transform: scale(1.08); opacity: 1; } 100% { transform: scale(1); } }
@keyframes rq-slide { from { transform: translateY(6px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }
@keyframes rq-bump { 0% { transform: scale(1); } 40% { transform: scale(1.3); } 100% { transform: scale(1); } }
@keyframes rq-dot { 0%, 80%, 100% { transform: translateY(0); opacity: 0.4; } 40% { transform: translateY(-4px); opacity: 1; } }
@media (max-width: 767.98px) {
  .rq-intake { grid-template-columns: 1fr; gap: 1rem; }
  .rq-splitter { display: none; }
  .rq-flowpane, .rq-chatpane { position: static; min-height: 0; }
  .rq-messages { max-height: 16rem; }
  .rq-pick-row { flex-direction: column; }
  .rq-sf-recrow { flex-wrap: wrap; background: var(--ui-fill); border-radius: 8px; padding: 0.3rem; }
  .rq-sf-recrow input { flex: 1 1 100%; }
  .rq-sf-recrow .rq-sf-del { order: -1; margin-left: auto; }
}

''',
    'survey.js': r'''// 自動化したい業務を登録: AI と会話しながら手順を聞き取り、流れ図がその場でできていく
(function () {
  var O = JSON.parse(document.getElementById("rq-options").textContent);
  var S = JSON.parse(document.getElementById("rq-state").textContent);
  var CFG = window.RQ_CONFIG || { api: {} };
  var AI = CFG.mode !== "doc";  // 「手順書を送り登録」の画面（doc）には、AI の聞き取りの部品がない
  var toastTimer = null, timers = {}, renderSeq = 0;
  if (window.mermaid) mermaid.initialize({ startOnLoad: false, securityLevel: "loose", theme: "neutral", fontFamily: "inherit", flowchart: { htmlLabels: true, curve: "basis", nodeSpacing: 22, rankSpacing: 36, padding: 6, wrappingWidth: 1000, subGraphTitleMargin: { top: 4, bottom: 12 } } });

  // ---------- 小さな道具 ----------
  function $(id) { return document.getElementById(id); }
  var el = uiEl;
  function button(cls, text, onClick) {
    var b = el("button", cls, text);
    b.type = "button";
    b.addEventListener("click", onClick);
    return b;
  }
  // 吹き出しの説明（テンプレートの C.tip と同じ形）
  function tipIcon(text) {
    var t = el("span", "tip");
    t.tabIndex = 0;
    t.setAttribute("role", "button");
    t.setAttribute("aria-label", "説明");
    t.dataset.tip = text;
    t.appendChild(el("i", "bi bi-info-circle")).setAttribute("aria-hidden", "true");
    return t;
  }
  function optionLabel(v) { return (O.frequency_hints && O.frequency_hints[v]) || v; }
  async function api(method, url, body, signal) {
    var j = {}, ok = false;
    try {
      var form = body instanceof FormData;  // 手順書（ファイルつき）は JSON にせず、そのまま送る
      var r = await fetch(url, { method: method, headers: form ? { Accept: "application/json" } : { "Content-Type": "application/json", Accept: "application/json" }, body: form || body === undefined ? body : JSON.stringify(body), signal: signal || undefined });
      ok = r.ok;
      j = await r.json();
    } catch (e) { ok = false; j = e && e.name === "AbortError" ? { _stopped: true } : {}; }  // _stopped: 待つのをやめた（signal で止めた）
    j._ok = ok;
    return j;
  }
  function toast(text) {
    var t = $("rq-toast");
    t.textContent = text;
    t.classList.add("is-show");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.classList.remove("is-show"); }, 2600);
  }
  function debounce(key, fn, ms) { clearTimeout(timers[key]); timers[key] = setTimeout(fn, ms); }
  // 1つだけ選べる選択肢（もう一度押すと外れる）
  function pills(container, options) {
    container.innerHTML = "";
    options.forEach(function (o) {
      var b = button("rq-pill", optionLabel(o), function () {
        container.querySelectorAll(".rq-pill").forEach(function (p) { if (p !== b) p.classList.remove("is-on"); });
        b.classList.toggle("is-on");
        var f = container.closest(".rq-field");
        if (f) clearError(f);
      });
      b.dataset.value = o;
      container.appendChild(b);
    });
  }
  function pillValue(c) { var on = c.querySelector(".rq-pill.is-on"); return on ? on.dataset.value : ""; }
  function setPill(c, v) { c.querySelectorAll(".rq-pill").forEach(function (p) { p.classList.toggle("is-on", !!v && p.dataset.value === v); }); }
  function fieldError(key, msg) {
    var f = document.querySelector('#rq-final .rq-field[data-key="' + key + '"]');
    if (f) markError(f, msg);
  }

  // ---------- 入力欄（基本情報） ----------
  function renderField(f, onChange) {
    var wrap = el("div", "rq-field");
    wrap.dataset.key = f.key;
    var label = el("div", "rq-label");
    label.appendChild(el("span", null, f.label));
    if (f.required) label.appendChild(el("span", "rq-req", "必須"));
    wrap.appendChild(label);
    if (f.type === "select") {
      var sel = el("select", "form-select");
      sel.name = f.key;
      var first = el("option", null, "選択");
      first.value = "";
      sel.appendChild(first);
      var opts = f.options === "work_patterns" ? O.work_patterns.map(function (w) { return { value: w, label: w }; })
        : f.options === "shift_teams" ? O.shift_teams.map(function (w) { return { value: w, label: w }; })
        : O.workplaces.map(function (w) { return { value: String(w.id), label: w.name }; });
      opts.forEach(function (o) { var op = el("option", null, o.label); op.value = o.value; sel.appendChild(op); });
      wrap.appendChild(sel);
    } else {
      var input = el("input", "form-control");
      input.type = "text";
      input.name = f.key;
      if (f.placeholder) input.placeholder = f.placeholder;
      if (f.lookup) input.autocomplete = "off";
      wrap.appendChild(input);
    }
    wrap.appendChild(el("div", "rq-err"));
    wrap.addEventListener("input", function () { clearError(wrap); if (onChange) onChange(); });
    wrap.addEventListener("change", function () { if (onChange) onChange(); });
    return wrap;
  }
  function markError(wrap, msg) { wrap.classList.add("is-invalid"); wrap.querySelector(".rq-err").textContent = msg; }
  function clearError(wrap) { wrap.classList.remove("is-invalid"); var e = wrap.querySelector(".rq-err"); if (e) e.textContent = ""; }
  function getValues(container) {
    var v = {};
    container.querySelectorAll(".rq-field").forEach(function (w) {
      var inp = w.querySelector("input, select");
      v[w.dataset.key] = inp ? inp.value.trim() : "";
    });
    return v;
  }
  function showErrors(container, errors) {
    var first = null;
    Object.keys(errors || {}).forEach(function (k) {
      var w = container.querySelector('.rq-field[data-key="' + k + '"]');
      if (!w) return;
      markError(w, errors[k]);
      if (!first) first = w;
    });
    if (first) first.scrollIntoView({ behavior: "smooth", block: "center" });
    return !!first;
  }

  // ---------- 1. 基本情報（ユーザーIDは確認だけ。Gr・役割・勤務形態は選ぶ） ----------
  var personBox = $("rq-person");
  function personField(key) { return O.person.filter(function (f) { return f.key === key; })[0]; }
  function savePersonSoon() { debounce("person", function () { savePerson(false); }, 300); }
  var idRow = el("div", "rq-id-row");
  var idWrap = renderField(personField("emp_id"), null);
  idRow.appendChild(idWrap);
  idRow.appendChild(renderField(personField("workplace_id"), savePersonSoon));
  var patWrap = renderField(personField("work_pattern"), savePersonSoon), teamWrap = renderField(personField("shift_team"), savePersonSoon);
  idRow.appendChild(patWrap);
  idRow.appendChild(teamWrap);
  function syncTeam() {
    var on = patWrap.querySelector("select").value === O.shift_pattern;
    teamWrap.classList.toggle("d-none", !on);
    if (!on) { teamWrap.querySelector("select").value = ""; clearError(teamWrap); }
    var docShift = $("rq-doc-shift-field");  // 「手順書を送り登録」の画面の「いつやりますか」も、選んでいる勤務形態で出し分ける
    if (docShift) docShift.classList.toggle("d-none", !on);
  }
  patWrap.querySelector("select").addEventListener("change", syncTeam);
  syncTeam();
  var identity = el("div", "rq-identity");
  idRow.appendChild(identity);
  personBox.appendChild(idRow);
  var prefillNote = el("div", "rq-prefill-note");
  personBox.appendChild(prefillNote);
  var empInput = idWrap.querySelector("input");
  var found = null, idProblem = "", confirmedId = "";
  var ID_OK = "ユーザーIDを確認しました";
  var NOT_FOUND = O.emp_not_found;
  function normId(v) { return (v || "").normalize("NFKC").trim().toLowerCase(); }
  function setIdentity(text, ng) { identity.textContent = text || ""; identity.classList.toggle("is-ng", !!ng); }
  function fillSelects(workplaceId, pattern, team) {
    var ws = personBox.querySelector('select[name="workplace_id"]');
    if (ws && workplaceId) { ws.value = String(workplaceId); if (ws.value) clearError(ws.closest(".rq-field")); }
    var ps = personBox.querySelector('select[name="work_pattern"]');
    if (ps && pattern) { ps.value = pattern; if (ps.value) clearError(ps.closest(".rq-field")); }
    syncTeam();
    var ts = teamWrap.querySelector("select");
    if (team) { ts.value = team; if (ts.value) clearError(teamWrap); }
  }
  function clearSelects() { personBox.querySelectorAll("select").forEach(function (s) { s.value = ""; }); syncTeam(); }
  function forgetPerson() {
    confirmedId = "";
    addedIds = [];
    updateActions();
    clearSelects();
    prefillNote.textContent = "";
    if (!S.respondent) return;
    S.respondent = null;
    takeTasks({});
    api("POST", CFG.api.reset);
  }
  function respondentLost(j) {
    if (!j || !j.errors || j.errors._ !== "respondent") return false;
    forgetPerson();
    if (j.errors.emp_id) { found = false; idProblem = j.errors.emp_id; setIdentity(j.errors.emp_id, true); }
    toast(j.message || "「基本情報」を入れ直してください");
    $("sec-person").scrollIntoView({ behavior: "smooth", block: "start" });
    return true;
  }
  async function lookupEmp() {
    var id = empInput.value.trim();
    found = null;
    idProblem = "";
    if (!id) { setIdentity(""); if (S.respondent || confirmedId) forgetPerson(); return; }
    var j = await api("GET", CFG.api.lookup + encodeURIComponent(id));
    if (empInput.value.trim() !== id || !j._ok) return;
    var key = normId(j.emp_id || id);
    if (j.found && !j.excluded) {
      if ((S.respondent && normId(S.respondent.emp_id) !== key) || (confirmedId && confirmedId !== key)) forgetPerson();
      confirmedId = key;
      found = j;
      setIdentity(ID_OK);
      var before = getValues(personBox);
      if (j.prefill && !before.workplace_id && !before.work_pattern) {
        fillSelects(j.prefill.workplace_id, j.prefill.work_pattern, j.prefill.shift_team);
        prefillNote.textContent = O.prefill_note;
      }
      var v = getValues(personBox);
      if (v.workplace_id && v.work_pattern && (v.work_pattern !== O.shift_pattern || v.shift_team)) debounce("person", function () { savePerson(false); }, 200);
    } else {
      found = false;
      idProblem = j.excluded ? (j.message || NOT_FOUND) : NOT_FOUND;
      if (S.respondent || confirmedId) forgetPerson();
      setIdentity(idProblem, true);
    }
  }
  empInput.addEventListener("input", function () { if (AI) $("rq-done").classList.add("d-none"); debounce("lookup", lookupEmp, 500); });
  empInput.addEventListener("change", lookupEmp);
  var personSaving = null, personSent = "", personAgain = false;
  function savePerson(showErr) {
    var v = getValues(personBox);
    if (personSaving) {
      // 保存の途中で選び直したときは、終わってから今の値でもう一度保存する（途中で変えた Gr・役割などが残るように）
      if (JSON.stringify(v) !== personSent) personAgain = true;
      return personSaving;
    }
    var errors = {};
    if (!v.emp_id) errors.emp_id = "入力してください";
    else if (found === false) errors.emp_id = idProblem || "見つかりません";
    if (!v.workplace_id) errors.workplace_id = "選んでください";
    if (!v.work_pattern) errors.work_pattern = "選んでください";
    else if (v.work_pattern === O.shift_pattern && !v.shift_team) errors.shift_team = "選んでください";
    if (Object.keys(errors).length) {
      if (showErr || (found && !errors.emp_id)) showErrors(personBox, errors);
      return Promise.resolve(false);
    }
    personSent = JSON.stringify(v);
    personSaving = api("POST", CFG.api.respondent, { emp_id: v.emp_id, workplace_id: v.workplace_id, work_pattern: v.work_pattern, shift_team: v.shift_team }).then(function (j) {
      personSaving = null;
      if (personAgain) { personAgain = false; return savePerson(showErr); }
      if (!j._ok) {
        if (j.errors && j.errors.emp_id) { found = false; idProblem = j.errors.emp_id; setIdentity(j.errors.emp_id, true); }
        showErrors(personBox, j.errors || {});
        return false;
      }
      if (normId(empInput.value) !== normId(j.respondent.emp_id)) { api("POST", CFG.api.reset); return false; }
      var changed = !S.respondent || S.respondent.id !== j.respondent.id;
      S.respondent = j.respondent;
      S.stance = j.stance || null;
      confirmedId = normId(j.respondent.emp_id);
      if (changed) takeTasks(j);
      personBox.querySelectorAll(".rq-field").forEach(clearError);
      setIdentity(ID_OK);
      return true;
    });
    return personSaving;
  }
  function empNow() { return empInput.value.trim(); }
  function shiftWork() { return !!(S.respondent && S.respondent.work_pattern === O.shift_pattern); }

  // ---------- 手順書を送り登録（別の画面。メールで推進メンバーへ。AI は使わない） ----------
  function initDoc() {
    var docBox = $("rq-doc"), docDoneBox = $("rq-doc-done"), docFiles = [];
    function docField(key) { return docBox.querySelector('.rq-field[data-key="' + key + '"]'); }
    function sizeLabel(n) { return n >= 1048576 ? (n / 1048576).toFixed(1) + " MB" : Math.max(1, Math.round(n / 1024)) + " KB"; }
    function docTotal() { return docFiles.reduce(function (a, f) { return a + f.size; }, 0); }
    function fileIcon(name) {
      var ext = (String(name).split(".").pop() || "").toLowerCase();
      if (/^(xls|xlsx|xlsm|xlsb|csv)$/.test(ext)) return "bi-file-earmark-excel";
      if (/^(doc|docx|docm|rtf)$/.test(ext)) return "bi-file-earmark-word";
      if (/^(ppt|pptx|pptm)$/.test(ext)) return "bi-file-earmark-ppt";
      if (ext === "pdf") return "bi-file-earmark-pdf";
      if (/^(png|jpe?g|gif|bmp|webp|heic)$/.test(ext)) return "bi-file-earmark-image";
      return "bi-file-earmark";
    }
    function renderDocFiles() {
      var list = $("rq-doc-list");
      list.innerHTML = "";
      docFiles.forEach(function (f, i) {
        var li = el("li", "rq-doc-file");
        li.appendChild(el("i", "bi " + fileIcon(f.name))).setAttribute("aria-hidden", "true");
        li.appendChild(el("span", "rq-doc-fname", f.name));
        li.appendChild(el("span", "rq-doc-fsize", sizeLabel(f.size)));
        var del = button("btn btn-link btn-sm rq-doc-fdel", "", function () { docFiles.splice(i, 1); renderDocFiles(); });
        del.setAttribute("aria-label", f.name + " を外す");
        del.appendChild(el("i", "bi bi-x-lg"));
        li.appendChild(del);
        list.appendChild(li);
      });
      if (docFiles.length) {
        var over = docTotal() > CFG.doc.max_mb * 1048576 || docFiles.length > CFG.doc.max_files;
        list.appendChild(el("li", "rq-doc-total" + (over ? " is-over" : ""), docFiles.length + " 個・合計 " + sizeLabel(docTotal()) + "（" + CFG.doc.max_files + " 個・" + CFG.doc.max_mb + " MB まで）"));
      }
      clearError(docField("files"));
    }
    function addDocFiles(files) {
      Array.prototype.forEach.call(files || [], function (f) {
        if (!docFiles.some(function (x) { return x.name === f.name && x.size === f.size && x.lastModified === f.lastModified; })) docFiles.push(f);
      });
      renderDocFiles();
    }
    // 手順書の欄を空にする（基本情報はそのまま。続けて別の業務の手順書を送れるように）
    function resetDoc() {
      docFiles = [];
      renderDocFiles();
      docBox.querySelectorAll(".rq-field").forEach(clearError);
      ["rq-doc-title", "rq-doc-workers", "rq-doc-note"].forEach(function (id) { $(id).value = ""; });
      ["rq-doc-frequency", "rq-doc-duration", "rq-doc-shift", "rq-doc-wish"].forEach(function (id) { setPill($(id), ""); });
      $("rq-doc-error").classList.add("d-none");
      docDoneBox.classList.add("d-none");
      docBox.classList.remove("d-none");
    }
    pills($("rq-doc-frequency"), O.frequencies);
    pills($("rq-doc-duration"), O.durations);
    pills($("rq-doc-shift"), O.shift_options);
    pills($("rq-doc-wish"), O.wishes);
    ["rq-doc-title", "rq-doc-workers"].forEach(function (id) { $(id).addEventListener("input", function () { clearError(this.closest(".rq-field")); }); });
    var drop = $("rq-doc-drop");
    $("rq-doc-files").addEventListener("change", function () { addDocFiles(this.files); this.value = ""; });
    ["dragenter", "dragover"].forEach(function (t) { drop.addEventListener(t, function (e) { e.preventDefault(); drop.classList.add("is-over"); }); });
    ["dragleave", "drop"].forEach(function (t) { drop.addEventListener(t, function () { drop.classList.remove("is-over"); }); });
    drop.addEventListener("drop", function (e) { e.preventDefault(); addDocFiles(e.dataTransfer && e.dataTransfer.files); });
    $("rq-doc-again").addEventListener("click", function () {
      resetDoc();
      $("sec-task").scrollIntoView({ behavior: "smooth", block: "start" });  // 上の固定の帯に業務名の欄が隠れないように、見出しの位置まで
      $("rq-doc-title").focus({ preventScroll: true });
    });
    var docSending = false;
    $("rq-doc-send").addEventListener("click", async function () {
      if (docSending) return;  // 基本情報の保存や送信を待つ間に続けて押しても、1回だけ送る（メールが2通にならないように）
      docSending = true;
      try { await sendDoc(this); } finally { docSending = false; }
    });
    async function sendDoc(btn) {
      var box = $("rq-doc-error");
      box.classList.add("d-none");
      // 基本情報を、いま選んでいる値で保存してから送る（勤務形態を変えた直後でも、その形態で「いつやりますか」を確かめる）
      if (!(await savePerson(true))) { toast("先に「基本情報」を入力してください"); return; }
      var v = {
        title: $("rq-doc-title").value.trim(), workers: $("rq-doc-workers").value.trim(), frequency: pillValue($("rq-doc-frequency")),
        duration: pillValue($("rq-doc-duration")), shift: shiftWork() ? pillValue($("rq-doc-shift")) : "", wish: pillValue($("rq-doc-wish")), note: $("rq-doc-note").value.trim()
      };
      docBox.querySelectorAll(".rq-field").forEach(clearError);
      $("rq-doc-shift-field").classList.toggle("d-none", !shiftWork());
      var errs = {};
      if (!v.title) errs.title = "業務名を入れてください";
      if (!v.workers) errs.workers = "作業対象者を入れてください";
      ["frequency", "duration", "wish"].forEach(function (k) { if (!v[k]) errs[k] = "選んでください"; });
      if (shiftWork() && !v.shift) errs.shift = "選んでください";
      if (!docFiles.length) errs.files = "手順書のファイルを選んでください";
      else if (docFiles.length > CFG.doc.max_files) errs.files = "ファイルは " + CFG.doc.max_files + " 個までです";
      else if (docTotal() > CFG.doc.max_mb * 1048576) errs.files = "合計 " + CFG.doc.max_mb + " MB までです（いま " + sizeLabel(docTotal()) + "）";
      if (showErrors(docBox, errs)) return;
      var fd = new FormData();
      fd.append("emp_id", empNow());
      Object.keys(v).forEach(function (k) { fd.append(k, v[k]); });
      docFiles.forEach(function (f) { fd.append("files", f, f.name); });
      btn.disabled = true;
      btn.textContent = "送っています…";
      var j = await api("POST", CFG.api.procedure, fd);
      btn.disabled = false;
      btn.innerHTML = '<i class="bi bi-send"></i> 手順書を送る';
      if (!j._ok) {
        if (respondentLost(j)) return;
        var shown = showErrors(docBox, j.errors);
        if (j.message || !shown) {
          box.textContent = j.message || "送れませんでした。通信を確かめて、もう一度送ってください";
          box.classList.remove("d-none");
        }
        return;
      }
      $("rq-doc-done-note").textContent = j.dry_run ? "（いまはテスト送信モードのため、メールは送っていません。手順書も保存していません）" : "";
      $("rq-doc-done-note").classList.toggle("d-none", !j.dry_run);
      docBox.classList.add("d-none");
      docDoneBox.classList.remove("d-none");
      docDoneBox.scrollIntoView({ behavior: "smooth", block: "center" });
    }
    resetDoc();
  }
  if (CFG.emp) { empInput.value = CFG.emp; if (!CFG.monthly) lookupEmp(); }  // URL のユーザーID（月次アンケートの続きは startFromMonthly が確かめる）
  if (!AI) { initDoc(); return; }  // ここから下は「AI と対話して登録」の画面だけ

  // ---------- 2. 登録する業務（AI の聞き取り） ----------
  var pickBox = $("rq-pick"), intakeBox = $("rq-intake"), finalBox = $("rq-final"), resultBox = $("rq-result");
  var msgBox = $("rq-messages"), chipBox = $("rq-chips"), input = $("rq-input"), flowBox = $("rq-flow"), stepsBox = $("rq-steps"), pop = $("rq-pop");
  var titleInput = $("rq-title"), bulkBox = $("rq-bulk"), bulkText = $("rq-bulk-text");
  var conv = null, busy = false, addedIds = [];
  var INPUT_PH = input.placeholder, AI_OFF = "いまは AI の聞き取りを使えません。改善チームに連絡してください";

  function showOnly(box) {
    [pickBox, intakeBox, finalBox, resultBox].forEach(function (b) { b.classList.toggle("d-none", b !== box); });
  }
  function updateActions() {
    if (!AI) return;  // 「手順書を送り登録」の画面には、下のボタン（聞き取りを始める・これで終わる）がない
    var picking = !pickBox.classList.contains("d-none"), done = !resultBox.classList.contains("d-none"), finishBtn = $("rq-finish");
    $("rq-start").classList.toggle("d-none", !picking);
    finishBtn.classList.toggle("d-none", !addedIds.length || !(picking || done));  // 登録は「この業務を登録」で済んでいるので、目立たせない（もう1回押さないと登録されない、と見えないように）
  }
  var actionWatch = new MutationObserver(updateActions);
  [pickBox, intakeBox, finalBox, resultBox].forEach(function (b) { actionWatch.observe(b, { attributes: true, attributeFilter: ["class"] }); });
  function takeTasks(j) {
    S.tasks = j.tasks || [];
    S.suggested = j.suggested || []; S.suggested_wants = j.suggested_wants || [];
    S.stance = j.stance || null;
    if (!AI) return;  // 「手順書を送り登録」の画面には、登録した業務・候補の欄がない
    renderRegistered();
    renderSuggest();
  }
  function renderRegistered() {
    var box = $("rq-registered");
    box.innerHTML = "";
    $("rq-history").classList.toggle("d-none", !S.tasks.length);
    $("rq-history-count").textContent = S.tasks.length;
    S.tasks.forEach(function (t) {
      var row = el("div", "rq-reg");
      row.appendChild(el("span", "rq-reg-name", t.name));
      if (addedIds.indexOf(t.id) >= 0) row.appendChild(el("span", "rq-reg-new", "今回"));
      row.appendChild(el("span", "rq-reg-meta", "月 " + t.hours + " h・" + (t.wish || "") + (t.stage ? "・" + t.stage : "")));
      box.appendChild(row);
    });
  }
  function renderSuggest() {
    renderMonthlyBanner();
    var box = $("rq-suggest");
    box.innerHTML = "";
    var names = S.suggested || [], wants = S.suggested_wants || [];
    box.classList.toggle("d-none", !names.length);
    if (!names.length) return;
    var others = names.filter(function (n) { return wants.indexOf(n) < 0; });
    [[wants, "なくしたい・自動化したいと答えた業務:"], [others, wants.length ? "アンケートで挙げたほかの業務:" : "アンケートで挙げた業務から選ぶ:"]].forEach(function (g) {
      if (!g[0].length) return;
      var row = el("div", "rq-suggest-row");
      row.appendChild(el("span", "rq-suggest-label", g[1]));
      g[0].forEach(function (n) {
        row.appendChild(button("rq-pill", n, function () { titleInput.value = n; startIntake(false, wants.indexOf(n) >= 0 ? "monthly" : "", n); }));
      });
      box.appendChild(row);
    });
  }
  function doneNames() {
    var out = [];
    (S.tasks || []).forEach(function (t) { out.push(normName(t.name)); if (t.monthly_name) out.push(normName(t.monthly_name)); });
    return out;
  }
  function nextMonthlyTask() {
    if (!CFG.monthly) return "";
    var done = doneNames();
    return (CFG.monthly.wants_tasks || []).filter(function (n) { return done.indexOf(normName(n)) < 0; })[0] || "";
  }
  function renderMonthlyBanner() {
    if (!CFG.monthly) return;
    var box = $("rq-from-monthly");
    box.innerHTML = "";
    box.appendChild(el("div", "rq-from-title", CFG.monthly.period_label + "の月次アンケートの続きです")).appendChild(tipIcon("「なくしたい・自動化したい」と答えた業務を、1つずつ AI と整理します。基本情報と業務名はアンケートの答えから入力済みです。"));
    var list = el("div", "rq-from-list");
    var done = doneNames();
    var current = conv ? normName(conv.monthlyName || conv.title) : "";
    CFG.monthly.wants_tasks.forEach(function (n) {
      var k = normName(n), st = done.indexOf(k) >= 0 ? "is-done" : (k === current ? "is-now" : "");
      list.appendChild(el("span", "rq-from-item " + st, (st === "is-done" ? "✓ " : st === "is-now" ? "▶ " : "") + n));
    });
    box.appendChild(list);
    box.classList.remove("d-none");
  }
  async function startFromMonthly() {
    renderMonthlyBanner();
    titleInput.value = nextMonthlyTask();
    fillSelects(CFG.monthly.workplace_id, CFG.monthly.work_pattern, CFG.monthly.shift_team);
    await lookupEmp();
    var ok = await savePerson(false);
    if (!ok) { toast("「基本情報」の空欄を選ぶと始められます"); return; }
    var next = nextMonthlyTask();
    titleInput.value = next;
    renderMonthlyBanner();
    if (!next) { toast("月次アンケートで挙げた業務は、すべて登録済みです"); return; }
    startIntake(false, "monthly", next);
  }
  // 会話の欄に足して、いちばん下まで送る
  function appendMsg(node) {
    msgBox.appendChild(node);
    msgBox.scrollTop = msgBox.scrollHeight;
    return node;
  }
  function addMsg(role, text, animate) {
    return appendMsg(el("div", "rq-msg " + (role === "ai" ? "is-ai" : "is-user") + (animate ? " is-new" : ""), text));
  }
  function typing(on) {
    var t = msgBox.querySelector(".rq-typing");
    if (on && !t) {
      t = el("div", "rq-msg is-ai rq-typing");
      t.innerHTML = "<span></span><span></span><span></span>";
      appendMsg(t);
    }
    if (!on && t) t.remove();
  }
  function renderChips(chips) {
    chipBox.innerHTML = "";
    if (!(chips || []).length) return;
    chipBox.appendChild(el("div", "rq-chips-label", "選択肢をタップするか、自由に入力してください"));
    chips.forEach(function (c) {
      var b = button("rq-pill rq-chip", null, function () { send(c); });
      b.appendChild(el("i", "bi bi-hand-index-thumb"));
      b.appendChild(document.createTextNode(optionLabel(c)));
      chipBox.appendChild(b);
    });
  }
  var CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳";
  function circled(n) { return n >= 1 && n <= CIRCLED.length ? CIRCLED.charAt(n - 1) : "(" + n + ")"; }
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }
  function stepText(x) {
    var rec = (x.receive || []).filter(function (r) { return r.from || r.what; });
    var froms = rec.map(function (r) { return r.from; });
    var rest = (x.system || "").split("、").filter(function (v) { return v && froms.indexOf(v) < 0; }).join("、");
    var recText = rec.length ? "［" + rec.map(function (r) { return (r.from || "") + (r.from && r.what ? "：" : "") + (r.what || ""); }).join("、") + "］" : "";
    return (x.who ? "（" + x.who + "）" : "") + x.action + recText + (rest ? "［" + rest + "］" : "") + (x.to ? " → " + x.to + (x.how ? "（" + x.how + "）" : "") : "");
  }
  function renderSteps(steps, upto) {
    stepsBox.innerHTML = "";
    closePop();
    steps.slice(0, upto).forEach(function (x, i) {
      var li = el("li", "rq-step" + (i >= conv.shownSteps ? " is-new" : ""));
      var grip = el("span", "rq-step-grip");
      grip.title = "つまんで上下に動かすと、順番を入れ替えます";
      grip.appendChild(el("i", "bi bi-grip-vertical"));
      grip.addEventListener("pointerdown", function (e) { startStepDrag(e, i); });
      var text = el("span", "rq-step-text", stepText(x));
      text.title = "クリックすると、手で直せます";
      text.addEventListener("click", function () { openStepEditor(i); });
      li.appendChild(grip);
      li.appendChild(text);
      stepsBox.appendChild(li);
    });
    $("rq-step-add").classList.toggle("d-none", upto < steps.length || steps.length >= (O.step_limit || 99));
    var sc = $("rq-stepcount");
    sc.textContent = "手順 " + upto;
    if (upto > conv.shownSteps) { sc.classList.remove("is-bump"); void sc.offsetWidth; sc.classList.add("is-bump"); }
  }
  var iconFont = document.fonts && document.fonts.load ? document.fonts.load('16px "bootstrap-icons"').catch(function () {}) : Promise.resolve();
  // ---------- 流れ図: 業務マップの編集と同じ部品（flowedit.js）で描く ----------
  // 箱をつまんで動かす・● から線を引く・線を押して向きを反転／渡し方を直す／消す・箱を足す／消す／名前を直す、を図の上でできる。
  // 直した内容は、サーバーが手順に書き戻して（AI は呼ばない）、会話の記録にも残す（このあとの AI にも伝わる）。
  // 欄の中にスクロールバーは出さない（幅に収め、欄の高さは図に合わせる。縦はページのスクロールに任せる）
  var FE = window.FlowEdit || null, feApp = $("fe-app");
  // 図を出す（graph がなく、手で足した箱もなければ「ここに流れができていきます」）。箱を手で動かしたあと（pinned）は、いまの位置のままにする
  function drawFlow(graph, opts) {
    if (!FE) return;
    feApp.classList.remove("d-none");  // 箱の大きさを測るので、先に出しておく
    flowBox.classList.add("d-none");
    FE.set(graph || null, Object.assign({ pinned: !!(conv && conv.pinned) }, opts || {}));
    var any = FE.graph().nodes.length > 0;
    feApp.classList.toggle("d-none", !any);
    flowBox.classList.toggle("d-none", any);
    document.querySelectorAll(".rq-fe-tool").forEach(function (b) { b.classList.toggle("d-none", !any); });
    placePop();
  }
  // 幅が変わったとき（境目を動かした・ウィンドウの大きさを変えた）: 手で動かしていなければ並べ直し、動かしていれば位置はそのままで全体を収める
  function refitFlow() {
    if (!FE || !conv || !FE.graph().nodes.length) return;
    if (conv.pinned) FE.fit(); else FE.layout();
  }
  // 図の上で直した内容を、サーバーに送る形にする（サーバーから受け取った図と比べる）。箱を動かしただけなら空
  function flowOps() {
    var base = conv.graph || { nodes: [], edges: [] }, now = FE.graph(), ops = [], sent = [];
    var was = {}, has = {}, wasE = {}, hasE = {};
    base.nodes.forEach(function (n) { was[n.id] = n; });
    now.nodes.forEach(function (n) { has[n.id] = n; });
    base.edges.forEach(function (e) { wasE[e.id] = e; });
    now.edges.forEach(function (e) { hasE[e.id] = e; });
    function manual(id) {  // 手で足した箱は、種類と名前を送る
      var n = has[id];
      if (!n || n.source !== "manual" || sent.indexOf(id) >= 0) return;
      sent.push(id);
      ops.push({ kind: "node", id: id, type: n.type, text: n.text });
    }
    now.edges.forEach(function (e) {
      var old = wasE[e.id];
      if (!old) {
        manual(e.from); manual(e.to);
        ops.push({ kind: "link", a: e.reversed ? e.to : e.from, b: e.reversed ? e.from : e.to, method: e.method || "" });
      } else if (e.reversed) ops.push({ kind: "reverse", a: e.from, b: e.to });
      else if (e.method_edited && (e.method || "") !== (old.method || "")) ops.push({ kind: "method", a: e.from, b: e.to, method: e.method || "-" });
    });
    base.edges.forEach(function (e) { if (!hasE[e.id] && has[e.from] && has[e.to]) ops.push({ kind: "cut", a: e.from, b: e.to }); });
    base.nodes.forEach(function (n) { if (!has[n.id]) ops.push({ kind: "drop", id: n.id }); });
    now.nodes.forEach(function (n) {
      var old = was[n.id];
      if (old && n.text !== old.text) ops.push({ kind: "rename", id: n.id, text: n.text });
      else if (!old && n.source === "manual" && n.type === "work" && !n.fresh && !n.told) { n.told = true; manual(n.id); }  // 線でつないでいない新しい作業の箱 = 新しい手順
    });
    return ops;
  }
  if (FE) FE.host({
    changed: function () {
      if (!conv) return;
      var ops = flowOps();
      if (!ops.length) { placePop(); return; }  // まだ線でつないでいない箱を足した・消しただけ（手順は変わらない）
      applySteps(conv.state.steps, "", null, false, ops);
    },
    dragged: function () { if (conv) conv.pinned = true; placePop(); },  // 箱を手で動かした: このあとは、箱の位置をそのままにする（「整える」で並べ直せる）
    moved: function () { placePop(); },
    arranged: function () { if (conv) conv.pinned = false; },
    undo: function () { $("rq-undo").click(); },
    nodeClick: function (id) { var m = /^st(\d+)$/.exec(id); if (m) openStepEditor(Number(m[1]) - 1); }
  });
  // ---------- 流れ図と会話の境目をドラッグして、幅を変える（選んだ幅はこのブラウザーに覚える） ----------
  (function () {
    var KEY = "rq-split", bar = $("rq-splitter"), drag = false;
    function now() { return parseFloat(intakeBox.style.getPropertyValue("--rq-split")) || parseFloat(getComputedStyle(intakeBox).getPropertyValue("--rq-split")) || 62; }
    function set(p, save) {
      p = Math.min(80, Math.max(25, Math.round(p * 10) / 10));
      intakeBox.style.setProperty("--rq-split", p);
      bar.setAttribute("aria-valuenow", Math.round(p));
      if (save) { try { localStorage.setItem(KEY, String(p)); } catch (e) { /* 覚えられなくても動かせる */ } }
      refitFlow();
    }
    var saved = NaN;
    try { saved = parseFloat(localStorage.getItem(KEY)); } catch (e) { saved = NaN; }
    if (saved) set(saved, false);
    bar.addEventListener("pointerdown", function (e) {
      drag = true;
      try { bar.setPointerCapture(e.pointerId); } catch (err) { /* つかめなくても、境目の上で動かせば変わる */ }
      bar.classList.add("is-drag");
      document.body.classList.add("rq-resizing");
      e.preventDefault();
    });
    bar.addEventListener("pointermove", function (e) {
      if (!drag) return;
      var r = intakeBox.getBoundingClientRect();
      set((e.clientX - r.left) / r.width * 100, false);
    });
    function end() {
      if (!drag) return;
      drag = false;
      bar.classList.remove("is-drag");
      document.body.classList.remove("rq-resizing");
      set(now(), true);
    }
    bar.addEventListener("pointerup", end);
    bar.addEventListener("pointercancel", end);
    bar.addEventListener("dblclick", function () {
      intakeBox.style.removeProperty("--rq-split");
      try { localStorage.removeItem(KEY); } catch (e) { /* なにもしない */ }
      refitFlow();
    });
    bar.addEventListener("keydown", function (e) {
      if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
      e.preventDefault();
      set(now() + (e.key === "ArrowLeft" ? -2 : 2), true);
    });
    window.addEventListener("resize", function () { debounce("refit", refitFlow, 150); });
  })();
  // 流れ図を出す。手順が増えた分（from 個より後ろ）は、1つずつ出していく（育つ様子）
  async function playFlow(graph, state, from, opts) {
    var c = conv, steps = (state && state.steps) || [];
    var base = Math.min(from === undefined ? c.shownSteps : from, steps.length), grow = !!(FE && graph && steps.length > base);
    drawFlow(steps.length ? graph : null, Object.assign({ upto: grow ? base : undefined }, opts || {}));
    for (var k = base + 1; grow && k <= steps.length; k++) {
      renderSteps(steps, k);
      FE.reveal(k);
      if (k < steps.length) await sleep(550);
      if (conv !== c) return;  // 再生の途中で会話が替わった
    }
    renderSteps(steps, steps.length);
    if (FE) FE.reveal();
    c.shownSteps = steps.length;
    $("rq-replay").classList.toggle("d-none", !steps.length);
  }
  // ---------- 流れを手で直す（図の箱か手順をクリックすると、図の上に入力欄が出る・⋮⋮ をつまんで順番を入れ替える・足す・消す。AI は呼ばない） ----------
  var editing = -1, stepDrag = null, popAnchor = -1;
  // 図の上の入力欄を閉じる
  function closePop() {
    editing = -1;
    popAnchor = -1;
    pop.classList.add("d-none");
    pop.innerHTML = "";
    feApp.querySelectorAll(".rq-node-on").forEach(function (n) { n.classList.remove("rq-node-on"); });
    Array.prototype.forEach.call(stepsBox.children, function (li) { li.classList.remove("is-editing"); });
  }
  function stepNode(i) { return i < 0 || !FE ? null : FE.nodeEl("st" + (i + 1)); }
  // 入力欄を、図の上の、その手順の箱のとなりに置く（右 → 左 → 下の順に、入るところ）。箱がまだないときは図の右上。画面の外にはみ出さないように寄せる
  function placePop() {
    if (pop.classList.contains("d-none")) return;
    var wrap = pop.parentNode.getBoundingClientRect(), g = stepNode(popAnchor);
    var pw = pop.offsetWidth, ph = pop.offsetHeight, left = Math.max(4, wrap.width - pw - 8), top = 8;
    if (g) {
      g.classList.add("rq-node-on");
      var b = g.getBoundingClientRect();
      if (b.right + 10 + pw <= wrap.right) { left = b.right + 10 - wrap.left; top = b.top - wrap.top; }
      else if (b.left - 10 - pw >= wrap.left) { left = b.left - 10 - pw - wrap.left; top = b.top - wrap.top; }
      else { left = Math.max(4, Math.min(b.left + b.width / 2 - pw / 2 - wrap.left, wrap.width - pw - 4)); top = b.bottom + 8 - wrap.top; }
    }
    pop.style.left = Math.round(left) + "px";
    pop.style.top = Math.round(Math.max(0, 76 - wrap.top, Math.min(top, window.innerHeight - 10 - ph - wrap.top))) + "px";
  }
  // いまの手順を描き直す（開いている手直しの欄は閉じる）
  function redrawSteps() { var s = conv.view.steps || []; renderSteps(s, s.length); }
  // 直した手順をサーバーで整えてもらい、図を描き直す。会話の記録にも「手で直した」と残す（このあとの AI にも伝わる）
  // cut: 消す項目（手順の番号・項目・何番目）。undo: 「元に戻す」で呼んだとき（戻す前の手順を覚え直さない）。
  // ops: 図の上で直した内容（線を引いた・向きを逆にした・消した、箱を足した・消した・名前を直した）。会話に残す文は、サーバーが返す
  async function applySteps(steps, note, cut, undo, ops) {
    if (!conv) return;
    var c = conv;
    if (busy) { if (ops) drawFlow(c.graph); return; }  // 送っている途中に図を直したら、図を元に戻す
    hideBack();
    setBusy(true);
    var before = JSON.stringify(c.state.steps || []);
    var state = Object.assign({}, c.state, { steps: steps.map(function (x, k) { return Object.assign({}, x, { no: k + 1 }); }) });
    var j = await api("POST", CFG.api.flow, { emp_id: empNow(), state: state, cut: cut || null, ops: ops || null });
    if (conv !== c) return;
    setBusy(false);
    if (!j._ok || j.refused) {  // 反映できなかった・手順に書けない直し方だった: 図を元に戻して、理由を出す
      redrawSteps();
      drawFlow(c.graph);
      if (j.refused) { toast(j.refused); FE.flash(j.refused, 7000); }
      else if (!respondentLost(j)) toast(j.message || "直した内容を反映できませんでした。もう一度お試しください");
      return;
    }
    if (ops) note = (j.notes || []).join("。");
    if (!undo && before !== JSON.stringify(j.state.steps || [])) c.undo = (c.undo || []).concat([before]).slice(-20);
    $("rq-undo").classList.toggle("d-none", !(c.undo || []).length);
    c.state = j.state;
    c.view = j.view;
    c.graph = j.graph || null;
    c.shownSteps = c.view.steps.length;
    if (note) {
      c.messages.push({ role: "user", text: "（流れ図を手で直しました）" + note + "。いまの手順が正しい内容です。" });
      addNote("✎ " + note);
    }
    redrawSteps();
    drawFlow(c.graph, { used: j.used || [] });
    $("rq-replay").classList.toggle("d-none", !c.view.steps.length);
  }
  function sameRows(a, b) {
    var key = function (rows) { return JSON.stringify((rows || []).map(function (r) { return [r.from || "", r.what || "", r.how || ""]; })); };
    return key(a) === key(b);
  }
  var EMPTY_STEP = { action: "", who: "", receive: [], system: "", input: "", output: "", to: "", how: "", use: "", how_from: "" };
  // 手順を直す欄を、図の上の、その手順の箱のとなりに開く（一覧の下には開かない）。fresh は、これから足す手順（i はその入る位置。前の手順の箱のとなりに開く）
  function openStepEditor(i, fresh) {
    if (busy || !conv || stepDrag) return;
    var steps = conv.state.steps || [];
    var x = fresh || steps[i];
    if (!x) return;
    closePop();
    editing = i;
    popAnchor = fresh ? i - 1 : i;
    if (!fresh && stepsBox.children[i]) stepsBox.children[i].classList.add("is-editing");
    var head = pop.appendChild(el("div", "rq-pop-head"));
    head.appendChild(el("span", null, "手順" + circled(i + 1) + (fresh ? " を足す" : " を直す")));
    if (!fresh && steps.length > 1) {  // 順番の入れ替えも、ここからできる
      var mv = head.appendChild(el("span", "rq-pop-move"));
      [[-1, "← 前へ", "1つ前の手順と入れ替えます"], [1, "後ろへ →", "1つ後ろの手順と入れ替えます"]].forEach(function (m) {
        var k = i + m[0];
        var b = button("btn btn-sm btn-link", m[1], function () {
          var next = steps.slice();
          next[i] = steps[k];
          next[k] = steps[i];
          applySteps(next, "手順" + circled(i + 1) + "「" + x.action + "」を " + (k + 1) + " 番目に動かしました");
        });
        b.disabled = k < 0 || k >= steps.length;
        b.title = m[2];
        mv.appendChild(b);
      });
    }
    var shut = button("btn-close", null, closePop);
    shut.setAttribute("aria-label", "閉じる");
    head.appendChild(shut);
    // 受け取るものが文章だけの手順は、1行にして見せる（変えなければ、元のまま送る）
    var rows0 = (x.receive || []).length ? x.receive : (x.input ? [{ from: "", what: x.input, how: x.how_from || "" }] : []);
    var form = el("div", "rq-step-form");
    function field(label, key, max, ph) {
      var w = el("label", "rq-sf");
      w.appendChild(el("span", "rq-sf-label", label));
      var inp = el("input", "form-control form-control-sm");
      inp.type = "text"; inp.value = x[key] || ""; inp.placeholder = ph || ""; inp.maxLength = max; inp.dataset.key = key;
      w.appendChild(inp);
      return w;
    }
    function row() {
      var r = el("div", "rq-sf-row");
      Array.prototype.forEach.call(arguments, function (f) { r.appendChild(f); });
      return form.appendChild(r);
    }
    row(field("やること", "action", 200, "例：前日の実績を集計表に転記する"));
    row(field("だれが", "who", 60, "空なら自分"), field("使うシステム・道具", "system", 100, "例：生産管理システム、Excel"));
    var recBox = form.appendChild(el("div", "rq-sf-rec"));
    recBox.appendChild(el("span", "rq-sf-label", "受け取るもの"));
    var addRec = button("btn btn-link btn-sm rq-sf-add", "＋ 受け取るものを足す", function () { recRow(null).querySelector("input").focus(); });
    recBox.appendChild(addRec);
    function recRow(r) {
      var line = el("div", "rq-sf-recrow");
      [["from", "だれ・どこから", 60], ["what", "何を", 100], ["how", "どうやって（メールなど）", 40]].forEach(function (f) {
        var inp = el("input", "form-control form-control-sm");
        inp.type = "text"; inp.placeholder = f[1]; inp.maxLength = f[2]; inp.dataset.rec = f[0]; inp.value = (r && r[f[0]]) || "";
        inp.setAttribute("aria-label", "受け取るもの: " + f[1]);
        line.appendChild(inp);
      });
      var del = button("btn btn-sm btn-link text-danger rq-sf-del", null, function () { line.remove(); });
      del.title = "この行を消す";
      del.setAttribute("aria-label", "この行を消す");
      del.appendChild(el("i", "bi bi-x-lg"));
      line.appendChild(del);
      return recBox.insertBefore(line, addRec);
    }
    rows0.forEach(recRow);
    row(field("作るもの", "output", 200, "例：日次実績の集計表"), field("渡す相手", "to", 100, "例：課長"), field("渡し方", "how", 60, "例：メール"));
    function read() {
      var v = {};
      form.querySelectorAll("[data-key]").forEach(function (inp) { v[inp.dataset.key] = inp.value.trim(); });
      var rows = [];
      form.querySelectorAll(".rq-sf-recrow").forEach(function (line) {
        var r = {};
        line.querySelectorAll("[data-rec]").forEach(function (inp) { r[inp.dataset.rec] = inp.value.trim(); });
        if (r.from || r.what) rows.push(r);
      });
      // 受け取るものを変えたときだけ、文章の「受け取るもの」を作り直してもらう（空にして送る）
      // 手で直した手順は、本人が確かめた手順（空のままにした要素を、AI があとで聞き直さない）
      return Object.assign({}, x, v, sameRows(rows, rows0) ? {} : { receive: rows, input: "", how_from: "" }, { na: ["receive", "how", "to_use"] });
    }
    function save() {
      var v = read();
      if (!v.action) { toast("「やること」を入れてください"); form.querySelector('[data-key="action"]').focus(); return; }
      var next = steps.slice();
      if (fresh) next.splice(i, 0, v); else next[i] = v;
      applySteps(next, fresh ? "手順" + circled(i + 1) + "「" + v.action + "」を足しました" : "手順" + circled(i + 1) + " を直しました");
    }
    var actions = form.appendChild(el("div", "rq-sf-actions"));
    actions.appendChild(button("btn btn-primary btn-sm", "決定", save));
    actions.appendChild(button("btn btn-outline-secondary btn-sm", "やめる", closePop));
    if (!fresh) {
      if (steps.length < (O.step_limit || 99)) {
        var after = button("btn btn-outline-primary btn-sm rq-sf-after", null, function () { openStepEditor(i + 1, Object.assign({}, EMPTY_STEP)); });
        after.appendChild(el("i", "bi bi-plus-lg"));
        after.appendChild(document.createTextNode(" この次に足す"));
        after.title = "この手順のすぐあとに、新しい手順を足します";
        actions.appendChild(after);
      }
      actions.appendChild(button("btn btn-outline-danger btn-sm rq-sf-remove", "この手順を消す", function () {
        if (steps.length <= 1) { toast("手順は1つ以上必要です"); return; }
        applySteps(steps.filter(function (_x, k) { return k !== i; }), "手順" + circled(i + 1) + "「" + x.action + "」を消しました");
      }));
    }
    form.addEventListener("keydown", function (e) {
      if (e.key === "Enter" && !e.isComposing && e.target.tagName === "INPUT") { e.preventDefault(); save(); }
      if (e.key === "Escape") { e.preventDefault(); closePop(); }
    });
    pop.appendChild(form);
    pop.classList.remove("d-none");
    placePop();
    form.querySelector('[data-key="action"]').focus({ preventScroll: true });
    pop.scrollIntoView({ behavior: "smooth", block: "nearest" });
  }
  // 「＋ 手順を足す」: いちばん後ろに足す（入力欄は、いまの最後の手順の箱のとなりに出る）
  $("rq-step-add").addEventListener("click", function () {
    openStepEditor((conv && conv.state.steps || []).length, Object.assign({}, EMPTY_STEP));
  });
  pop.addEventListener("click", function (e) { e.stopPropagation(); });
  $("rq-confirm-edit").addEventListener("click", function () {
    var pane = $("rq-flowpane");
    pane.scrollIntoView({ behavior: "smooth", block: "center" });
    pane.classList.remove("is-hint"); void pane.offsetWidth; pane.classList.add("is-hint");
    toast("直したい手順の箱（図の番号つきの箱）をクリックしてください。図の上に入力欄が出ます");
  });
  // ⋮⋮ をつまんで上下に動かすと、その場で並びが変わる。離したところで順番を決める
  function startStepDrag(e, i) {
    if (e.button !== 0 || busy || !conv || editing >= 0) return;
    e.preventDefault();
    var items = Array.prototype.slice.call(stepsBox.children);
    stepDrag = { from: i, to: i, li: items[i], items: items };
    items[i].classList.add("is-dragging");
    document.body.classList.add("rq-step-dragging");
  }
  document.addEventListener("pointermove", function (e) {
    var d = stepDrag;
    if (!d) return;
    var others = d.items.filter(function (li) { return li !== d.li; }), above = 0;
    others.forEach(function (li) { var r = li.getBoundingClientRect(); if (r.top + r.height / 2 < e.clientY) above++; });
    if (above !== d.to) { d.to = above; stepsBox.insertBefore(d.li, others[above] || null); }
  });
  function endStepDrag(cancel) {
    var d = stepDrag;
    if (!d) return;
    stepDrag = null;
    d.li.classList.remove("is-dragging");
    document.body.classList.remove("rq-step-dragging");
    if (!conv) return;
    if (cancel || d.to === d.from) { redrawSteps(); return; }
    var next = conv.state.steps.slice(), moved = next.splice(d.from, 1)[0];
    next.splice(d.to, 0, moved);
    applySteps(next, "手順" + circled(d.from + 1) + "「" + moved.action + "」を " + (d.to + 1) + " 番目に動かしました");
  }
  document.addEventListener("pointerup", function () { endStepDrag(false); });
  document.addEventListener("pointercancel", function () { endStepDrag(true); });

  function addNote(text, target) {
    var n = el("div", "rq-note is-new", text);
    n.addEventListener("click", function () { $(target || "rq-flowpane").scrollIntoView({ behavior: "smooth", block: "center" }); });
    appendMsg(n);
  }
  // AI が「同じ流れですか？」と確かめた似た業務の手順と流れ図を、自分の流れ図の下に出す（見比べるため）
  function hideSimilar() {
    if (conv) conv.similar = null;
    $("rq-similar").classList.add("d-none");
    $("rq-flowpane").classList.remove("has-similar");
    $("rq-similar-list").innerHTML = "";
  }
  async function showSimilar(list, quiet) {
    if (!(list || []).length) return;
    var c = conv, box = $("rq-similar-list"), flows = [];
    c.similar = list;
    box.innerHTML = "";
    list.forEach(function (s) {
      var item = el("div", "rq-similar-item");
      var title = el("div", "rq-similar-title");
      title.appendChild(el("b", null, s.name || "（名前なし）"));
      if (s.workplace) title.appendChild(el("span", "rq-similar-wp", s.workplace));
      item.appendChild(title);
      if (s.output) item.appendChild(el("div", "rq-similar-out", "できるもの: " + s.output));
      var flow = el("div", "rq-similar-flow");
      if (s.diagram) { item.appendChild(flow); flows.push([flow, s.diagram]); }
      if ((s.steps || []).length) {
        var ol = el("ol", "rq-similar-steps");
        s.steps.forEach(function (a) { ol.appendChild(el("li", null, a)); });
        item.appendChild(ol);
      } else item.appendChild(el("div", "rq-similar-none", "手順は登録されていません"));
      box.appendChild(item);
    });
    $("rq-similar").classList.remove("d-none");
    $("rq-flowpane").classList.add("has-similar");
    if (!quiet) addNote("似た業務" + list.map(function (s) { return s.name ? "「" + s.name + "」" : ""; }).join("") + "の手順と流れを、流れ図の下に出しました", "rq-similar");
    if (!window.mermaid) { flows.forEach(function (f) { f[0].remove(); }); return; }
    await iconFont;
    for (var i = 0; i < flows.length; i++) {
      try {
        var out = await mermaid.render("rq-similar-svg-" + (++renderSeq), flows[i][1]);
        if (conv !== c) return;  // 描いている間に会話が替わった
        flows[i][0].innerHTML = out.svg;
        liftFrameTitles(flows[i][0]);
        var svg = flows[i][0].querySelector("svg");
        if (svg) { svg.style.maxWidth = "100%"; svg.style.height = "auto"; svg.removeAttribute("height"); }
      } catch (e) {
        flows[i][0].remove();
      }
    }
  }
  $("rq-similar-close").addEventListener("click", hideSimilar);
  // ---------- 発言を押して「ここまで戻る」（その発言の時点の会話・流れ図に戻す。会話は画面が持っているので、AI は呼ばない） ----------
  // いまの会話と流れ図の控え。last は、会話の欄のいちばん下の要素（戻るときは、これより後ろを消す）
  function snapshot() {
    var c = conv;
    return { messages: c.messages.slice(), state: JSON.stringify(c.state), view: JSON.stringify(c.view), graph: JSON.stringify(c.graph || null),
             shownSteps: c.shownSteps, undo: (c.undo || []).slice(), chips: (c.chips || []).slice(), similar: c.similar || null, done: !!c.done,
             progress: $("rq-progress").textContent, title: $("rq-flow-title").textContent, placeholder: input.placeholder, last: msgBox.lastElementChild };
  }
  var backBtn = null;
  function hideBack() { if (backBtn) { backBtn.remove(); backBtn = null; } }
  // 発言を押すと、その発言の中に「ここまで戻る」を出す。text があれば本人の答え（送る前まで戻して、答えを入力欄に戻す）、なければ AI の質問（その質問のところまで戻す）
  function backable(bubble, snap, text, from) {
    bubble.classList.add("is-back");
    bubble.tabIndex = 0;
    function open(e) {
      if (e.target.closest(".rq-back") || busy || !conv) return;
      if (e.type === "click" && String(window.getSelection ? window.getSelection() : "")) return;  // 文字を選んでいるときは出さない
      var mine = backBtn && backBtn.parentNode === bubble;
      hideBack();
      if (mine) return;
      if (text == null && snap.last === msgBox.lastElementChild && snap.messages.length === conv.messages.length && snap.state === JSON.stringify(conv.state)) { toast("いまは、この質問のところです"); return; }
      backBtn = button("rq-back", null, function (ev) { ev.stopPropagation(); goBack(snap, text, from); });
      backBtn.appendChild(el("i", "bi bi-arrow-counterclockwise"));
      backBtn.appendChild(document.createTextNode(" ここまで戻る"));
      backBtn.title = text == null ? "この質問のところまで戻って、答え直せます（流れ図もこの時点に戻ります）" : "この答えを送る前まで戻します（答えは入力欄に戻ります）";
      bubble.appendChild(backBtn);
      backBtn.scrollIntoView({ block: "nearest" });
    }
    bubble.addEventListener("click", open);
    bubble.addEventListener("keydown", function (e) { if (e.key === "Enter" && e.target === bubble) open(e); });
  }
  document.addEventListener("click", function (e) { if (backBtn && !e.target.closest(".rq-msg")) hideBack(); });
  async function goBack(s, text, from) {
    if (busy || !conv) return;
    var c = conv;
    hideBack();
    setBusy(true);
    c.messages = s.messages.slice(); c.state = JSON.parse(s.state); c.view = JSON.parse(s.view); c.graph = JSON.parse(s.graph);
    c.shownSteps = s.shownSteps; c.undo = s.undo.slice(); c.chips = s.chips.slice(); c.done = s.done;
    while (msgBox.lastElementChild && msgBox.lastElementChild !== s.last) msgBox.lastElementChild.remove();
    $("rq-progress").textContent = s.progress;
    $("rq-flow-title").textContent = s.title;
    input.placeholder = s.placeholder;
    finalBox.classList.add("d-none");
    $("rq-dup").classList.add("d-none");
    bulkBox.classList.add("d-none");
    setFlowDone(s.done);
    renderChips(c.chips);
    if (s.similar) showSimilar(s.similar, true); else hideSimilar();
    $("rq-undo").classList.toggle("d-none", !c.undo.length);
    $("rq-replay").classList.toggle("d-none", !(c.view.steps || []).length);
    redrawSteps();
    drawFlow(c.graph);
    setBusy(false);
    if (text != null) {  // 本人の答えは、直して送り直せるように入力欄へ戻す
      if (from === "bulk") { bulkText.value = text; bulkBox.classList.remove("d-none"); }
      else if (from !== "photo") input.value = text;
    }
    msgBox.scrollTop = msgBox.scrollHeight;
    toast("ここまで戻りました");
    if (!s.done) input.focus();
  }
  // ---------- AI の返事を待っている間は、送信ボタンを ■ にして、押すと待つのをやめる ----------
  var stopper = null;  // 返事を待っている間だけ入っている
  function syncSend() {
    var b = $("rq-send"), stop = !!stopper;
    b.disabled = busy && !stop;
    b.classList.toggle("is-stop", stop);
    b.setAttribute("aria-label", stop ? "止める" : "送る");
    b.title = stop ? "AI の返事を待つのをやめます" : "";
    b.firstElementChild.className = stop ? "bi bi-stop-fill" : "bi bi-send";
  }
  function setFlowDone(done) {
    if (done) $("rq-confirm-yes").disabled = false;
    $("rq-confirm").classList.toggle("d-none", !done);
    $("rq-inputrow").classList.toggle("d-none", done);
    $("rq-flowpane").classList.toggle("is-done", done);
  }
  function setBusy(on) {
    busy = on;
    input.disabled = on;
    syncSend();
    $("rq-bulk-send").disabled = on;
    $("rq-photo").disabled = on;
    $("rq-photo").parentNode.classList.toggle("disabled", on);
    if (FE) FE.busy(on);  // 送っている間は、図も直せない
  }
  async function turn(userText, image, from) {
    if (busy || !conv) return;
    var c = conv, bubble = null;
    hideBack();
    var pre = snapshot();  // 送る前の会話と流れ図（この答えの「ここまで戻る」で使う）
    setBusy(true);
    renderChips([]);
    if (userText !== null) { c.messages.push({ role: "user", text: userText }); bubble = addMsg("user", userText); backable(bubble, pre, userText, from); }
    typing(true);
    var ctl = window.AbortController ? new AbortController() : null;
    stopper = ctl;
    syncSend();  // 待っている間は ■（押すと ctl.abort()）
    var j = await api("POST", CFG.api.intake, { emp_id: empNow(), title: c.title, messages: c.messages, state: c.state, image: image || null, shown: c.shownSteps, origin: c.origin }, ctl ? ctl.signal : null);
    if (stopper === ctl) { stopper = null; syncSend(); }
    if (conv !== c) return;  // 返事を待っている間に会話が替わった（古い返事は捨てる）
    typing(false);
    if (!j._ok) {
      setBusy(false);
      renderChips(c.chips);  // 前の質問の選択肢を戻す
      if (userText !== null) {
        c.messages.pop();
        bubble.remove();
        if (from === "bulk") { bulkText.value = bulkText.value || userText; bulkBox.classList.remove("d-none"); }
        else if (from !== "photo" && !input.value) input.value = userText;
      }
      if (j._stopped) {
        if (userText === null) { backToPick(true); titleInput.value = c.title; }  // 最初の質問を待つのをやめたら、業務名を入れるところへ戻る
        else { toast("止めました。答えを直して、もう一度送れます"); input.focus(); }
        return;
      }
      if (!respondentLost(j)) toast(j.message || "AI と通信できませんでした。もう一度送ってください");
      return;
    }
    conv.state = j.state || conv.state;
    conv.view = j.view || conv.view;
    conv.messages.push({ role: "ai", text: j.reply });
    var aiBubble = addMsg("ai", j.reply, true);
    showSimilar(j.similar);
    if (conv.view.title) $("rq-flow-title").textContent = conv.view.title;
    var before = conv.shownSteps;
    conv.graph = j.graph || null;
    await playFlow(conv.graph, conv.view);
    if (conv !== c) return;
    setBusy(false);  // 流れ図を描き終えてから次を送れるようにする（描いている途中に送ると、見せた手順の数がずれる）
    c.chips = j.chips || [];
    c.done = !!j.done;
    renderChips(j.chips);
    if (conv.shownSteps > before) addNote("＋ 手順" + circled(before + 1) + (conv.shownSteps > before + 1 ? "〜" + circled(conv.shownSteps) : "") + " を流れ図に追加しました");
    if (j.done) addNote("✓ 流れができました。右上の「最初から見る」で育つ様子を再生できます");
    if (j.done || j.remaining != null) $("rq-progress").textContent = j.done ? "流れができました！" : (j.remaining > 0 ? "あと " + j.remaining + " 問くらい" : "もう少しです");  // 残りが分からない返事（null）のときは前の表示のまま
    setFlowDone(!!j.done);
    if (!j.done) input.focus();
    else $("rq-confirm").scrollIntoView({ behavior: "smooth", block: "nearest" });
    backable(aiBubble, snapshot());  // この質問の「ここまで戻る」で使う控え
  }
  function send(text) {
    text = (text || input.value).trim();
    if (!text) return;
    input.value = "";
    turn(text, null);
  }
  function shrinkImage(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onload = function () {
        var img = new Image();
        img.onload = function () {
          var max = 1600, w = img.width, h = img.height;
          var k = Math.min(1, max / Math.max(w, h));
          var c = document.createElement("canvas");
          c.width = Math.round(w * k); c.height = Math.round(h * k);
          c.getContext("2d").drawImage(img, 0, 0, c.width, c.height);
          resolve(c.toDataURL("image/jpeg", 0.85));
        };
        img.onerror = reject;
        img.src = reader.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }
  function normName(v) { return (v || "").normalize("NFKC").replace(/\s+/g, "").toLowerCase(); }
  function ownTask(name) { var n = normName(name); return n ? (S.tasks || []).filter(function (t) { return normName(t.name) === n || normName(t.monthly_name) === n; })[0] : null; }
  function showDupNote(task, origin, monthlyName) {
    var box = $("rq-dup-note");
    box.innerHTML = "";
    box.appendChild(el("div", null, "同じ名前の業務「" + task.name + "」を登録済みです（月 " + task.hours + " h）。このまま始めると別の案件になります。"));
    box.appendChild(button("btn btn-sm btn-outline-dark", "別の業務として続ける", function () { box.classList.add("d-none"); startIntake(true, origin, monthlyName); }));
    box.appendChild(button("btn btn-sm btn-outline-secondary", "やめる", function () { box.classList.add("d-none"); }));
    box.classList.remove("d-none");
  }
  var starting = false;
  async function startIntake(skipDup, origin, monthlyName) {
    if (!CFG.ai) { toast(AI_OFF); return; }
    if (starting) return;  // 基本情報の保存を待つ間に続けて押しても、会話は1つだけ始める
    if (!S.respondent) {
      starting = true;
      var ok = await savePerson(true);
      starting = false;
      if (!ok) { toast("先に「基本情報」を入力してください"); return; }
    }
    var title = titleInput.value.trim();
    if (!skipDup) {
      var dupTask = ownTask(title);
      if (dupTask) { showDupNote(dupTask, origin, monthlyName); return; }
    }
    $("rq-dup-note").classList.add("d-none");
    conv = { title: title, messages: [], state: { title: title, steps: [], sources: [], outputs: [], recipients: [], purpose: "", frequency: null, duration: null, shift: null, pains: [], unknowns: [] }, view: { title: title, steps: [] }, graph: null, pinned: false, shownSteps: 0, allowDup: skipDup ? normName(title) : "", origin: origin || "", monthlyName: monthlyName || "" };
    renderMonthlyBanner();
    $("rq-replay").classList.add("d-none");
    $("rq-undo").classList.add("d-none");
    hideBack();
    msgBox.innerHTML = "";
    stepsBox.innerHTML = "";
    closePop();
    drawFlow(null, { keep: false });
    hideSimilar();
    $("rq-flow-title").textContent = title || "流れ図";
    $("rq-stepcount").textContent = "手順 0";
    $("rq-progress").textContent = "AI が質問します";
    input.placeholder = INPUT_PH;
    bulkBox.classList.add("d-none");
    showOnly(intakeBox);
    setFlowDone(false);
    intakeBox.scrollIntoView({ behavior: "smooth", block: "start" });
    await turn(null, null);
  }
  function backToPick(quiet) {
    conv = null;
    if (stopper) { var waiting = stopper; stopper = null; waiting.abort(); }  // 待っている返事は捨てる
    $("rq-dup").classList.add("d-none");  // 前の会話の二重登録の確認を残さない（「別の業務として登録」が前の会話を登録しないように）
    typing(false);
    setBusy(false);  // AI の返事を待っている途中でも、次の聞き取りを始められるようにする
    showOnly(pickBox);
    titleInput.value = "";
    renderSuggest();
    if (!quiet) pickBox.scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function monthlySource(title) {
    var k = normName(title);
    if (!k) return "";
    return ((CFG.monthly && CFG.monthly.wants_tasks) || []).concat(S.suggested || []).filter(function (n) { return normName(n) === k; })[0] || "";
  }
  function startFromTitle() { startIntake(false, "", monthlySource(titleInput.value)); }
  $("rq-start").addEventListener("click", startFromTitle);
  titleInput.addEventListener("keydown", function (e) { if (e.key === "Enter") { e.preventDefault(); startFromTitle(); } });
  $("rq-send").addEventListener("click", function () { if (stopper) stopper.abort(); else send(); });  // 待っている間（■）は、止める
  input.addEventListener("keydown", function (e) { if (e.key === "Enter" && !e.isComposing) { e.preventDefault(); send(); } });
  $("rq-bulk-toggle").addEventListener("click", function () { bulkBox.classList.toggle("d-none"); if (!bulkBox.classList.contains("d-none")) bulkText.focus(); });
  $("rq-bulk-send").addEventListener("click", function () {
    var text = bulkText.value.trim();
    if (!text) { toast("手順を書いてください"); return; }
    bulkText.value = "";
    bulkBox.classList.add("d-none");
    turn(text, null, "bulk");
  });
  $("rq-photo").addEventListener("change", async function () {
    var file = this.files && this.files[0];
    this.value = "";
    if (!file || !conv) return;
    try {
      var data = await shrinkImage(file);
      turn("手順書（画像）を送りました。読み取ってください", data, "photo");
    } catch (e) {
      toast("画像を読み込めませんでした");
    }
  });
  $("rq-confirm-no").addEventListener("click", function () {
    if (!conv) return;
    finalBox.classList.add("d-none");
    $("rq-confirm-yes").disabled = false;
    $("rq-dup").classList.add("d-none");  // 直したあとは、直す前の内容で登録しない
    setFlowDone(false);
    conv.done = false;
    $("rq-progress").textContent = "直したいところを教えてください";
    input.placeholder = "例：2番は違う。先に課長に確認する";
    input.focus();
  });
  $("rq-confirm-yes").addEventListener("click", function () {
    if (!conv) return;
    this.disabled = true;
    if (!conv.finalReady) {
      conv.finalReady = true;
      conv.preset = {};
      finalBox.querySelectorAll(".rq-field").forEach(clearError);  // 前の会話の入力エラーの印を残さない
      setPill($("rq-wish"), "");
      var st = S.stance;
      var preset = !!(st && st.self_improve);
      $("rq-self").checked = preset;
      $("rq-self-note").textContent = preset ? "月次アンケート（" + st.period_label + "）で「" + st.value + "」と答えたので、チェックを入れています（外せます）" : "";
      $("rq-self-note").classList.toggle("d-none", !preset);
      $("rq-name").value = "";
    }
    // 頻度・1回の時間・いつやるかには聞き取りの答えを入れる。「直したい」で AI が直したら、本人がまだ変えていない欄だけ入れ直す
    [["rq-frequency", "frequency"], ["rq-duration", "duration"], ["rq-shift", "shift"]].forEach(function (f) {
      var box = $(f[0]);
      if (!(f[1] in conv.preset) || pillValue(box) === conv.preset[f[1]]) { setPill(box, conv.state[f[1]] || ""); conv.preset[f[1]] = pillValue(box); }
    });
    $("rq-shift-field").classList.toggle("d-none", !shiftWork());  // 基本情報で勤務形態を変えたあとも、そのときの形態で出し分ける
    $("rq-name-field").classList.toggle("d-none", !!(conv.state.title || conv.title));
    finalBox.classList.remove("d-none");
    finalBox.scrollIntoView({ behavior: "smooth", block: "start" });
  });
  pills($("rq-frequency"), O.frequencies);
  pills($("rq-duration"), O.durations);
  pills($("rq-wish"), O.wishes);
  pills($("rq-shift"), O.shift_options);
  $("rq-self-label").textContent = O.self_improve_yes;
  $("rq-name").addEventListener("input", function () { clearError($("rq-name-field")); });
  $("rq-save-task").addEventListener("click", async function () {
    if (!conv) return;
    if (busy) { toast("流れ図を更新している途中です。終わってからもう一度押してください"); return; }  // 手で直した手順を反映する前に登録しないように
    var body = {
      name: conv.state.title || conv.title || $("rq-name").value.trim(), state: conv.state, messages: conv.messages,
      frequency: pillValue($("rq-frequency")), duration: pillValue($("rq-duration")), wish: pillValue($("rq-wish")),
      force: !!(conv.allowDup && normName(conv.state.title || conv.title) === conv.allowDup),
      self_improve: $("rq-self").checked,
      shift: pillValue($("rq-shift")), monthly_name: conv.monthlyName || ""
    };
    var missing = false;
    if (!body.name) { fieldError("name", "業務名を入れてください"); missing = true; }
    $("rq-shift-field").classList.toggle("d-none", !shiftWork());  // 欄を出したあとで交代勤務に変えた人にも、隠れた欄にエラーを付けないよう見せる
    if (shiftWork() && !body.shift) { fieldError("shift", "選んでください"); missing = true; }
    ["frequency", "duration", "wish"].forEach(function (k) { if (!body[k]) { fieldError(k, "選んでください"); missing = true; } });
    if (missing) return;
    await registerTask(body, this);
  });
  var registering = false;
  async function registerTask(body, btn) {
    if (registering) return;  // 確認の「別の業務として登録」を続けて押しても、1件だけ登録する
    registering = true;
    var box = $("rq-dup"), c = conv;
    box.classList.add("d-none");
    btn.disabled = true;
    btn.textContent = "登録中…";
    var j = await api("POST", CFG.api.tasks, Object.assign({}, body, { emp_id: empNow() }));
    registering = false;
    btn.disabled = false;
    btn.innerHTML = '<i class="bi bi-plus-lg"></i> この業務を登録';
    var same = conv === c;  // 登録を待つ間に会話が変わったら、結果の画面は出さない
    if (!j._ok && !same) { respondentLost(j); return; }
    if (!j._ok && j.duplicate) {
      box.innerHTML = "";
      box.appendChild(el("div", null, "同じ名前の業務「" + j.duplicate.name + "」を " + j.duplicate.created_at + " に登録済みです（月 " + j.duplicate.hours + " h）。別の業務として登録しますか？前の登録を取り消したいときは、改善チームに連絡してください。"));
      box.appendChild(button("btn btn-sm btn-outline-dark", "別の業務として登録", function () { registerTask(Object.assign({}, body, { force: true }), btn); }));
      box.appendChild(button("btn btn-sm btn-outline-secondary", "やめる", function () { box.classList.add("d-none"); }));
      box.classList.remove("d-none");
      box.scrollIntoView({ behavior: "smooth", block: "center" });
      return;
    }
    if (!j._ok) {
      if (respondentLost(j)) return;
      Object.keys(j.errors || {}).forEach(function (k) { fieldError(k, j.errors[k]); });
      toast(j.message || "登録できませんでした");
      return;
    }
    if (j.respondent) S.respondent = j.respondent;
    S.stance = j.stance || null;
    S.tasks = j.tasks || S.tasks;
    if (j.task && j.task.id && addedIds.indexOf(j.task.id) < 0) addedIds.push(j.task.id);
    S.suggested = j.suggested || []; S.suggested_wants = j.suggested_wants || [];
    renderRegistered();
    if (!same) { renderSuggest(); updateActions(); toast("「" + j.task.name + "」を登録しました"); return; }  // 登録はできたので、一覧と下のボタンだけ新しくする
    intakeBox.classList.add("d-none");
    finalBox.classList.add("d-none");
    $("rq-result-title").textContent = "「" + j.task.name + "」を登録しました（月 約 " + j.task.hours + " 時間）";
    $("rq-impression").textContent = j.first_impression || "";
    var plan = j.plan || null;  // 着手順番と予定時期（順番待ちの中での位置）
    $("rq-plan").classList.toggle("d-none", !plan);
    if (plan) {
      $("rq-plan-priority").textContent = plan.priority || "－";
      $("rq-plan-rank").textContent = plan.rank + " 番目";
      $("rq-plan-total").textContent = "順番待ち " + plan.total + " 件中";
      $("rq-plan-month").textContent = plan.month;
    }
    resultBox.classList.remove("d-none");
    resultBox.scrollIntoView({ behavior: "smooth", block: "center" });
    conv = null;
    renderMonthlyBanner();
    var nextTask = nextMonthlyTask(), nb = $("rq-next-monthly");
    nb.classList.toggle("d-none", !nextTask);
    nb.innerHTML = "";
    if (nextTask) {
      nb.appendChild(el("i", "bi bi-arrow-right-circle"));
      nb.appendChild(document.createTextNode(" 次の業務「" + nextTask + "」を登録する"));
      nb.dataset.task = nextTask;
    }
  }
  $("rq-another").addEventListener("click", function () { backToPick(); });
  $("rq-next-monthly").addEventListener("click", function () { titleInput.value = this.dataset.task; startIntake(false, "monthly", this.dataset.task); });
  $("rq-undo").addEventListener("click", function () {
    if (!conv || busy || !(conv.undo || []).length) return;
    applySteps(JSON.parse(conv.undo.pop()), "ひとつ前の流れに戻しました", null, true);
  });
  $("rq-replay").addEventListener("click", async function () {
    if (!conv || busy || !FE || !(conv.view.steps || []).length) return;
    var btn = this, c = conv;
    btn.disabled = true;
    setBusy(true);  // 再生の間は、送る・手で直すを止める（図と手順の一覧が混ざらないように）
    var j = await api("POST", CFG.api.flow, { emp_id: empNow(), state: c.state });  // 箱・線が出てくる順番を、最初から数え直してもらう
    if (conv === c && j._ok && j.graph) {
      closePop();
      await playFlow(j.graph, c.view, 0, { replay: true });
    }
    btn.disabled = false;
    if (conv === c) setBusy(false);
  });

  // ---------- これで終わる（登録は済んでいる。回答者をリセットして、お礼を出し、画面を次の人のために空に戻す） ----------
  $("rq-finish").addEventListener("click", async function () {
    var added = S.tasks.filter(function (t) { return addedIds.indexOf(t.id) >= 0; });
    if (!added.length) { updateActions(); return; }
    var total = added.reduce(function (a, t) { return a + (t.monthly_minutes || 0); }, 0);
    var sum = "ありがとうございました。今回登録した業務 " + added.length + " 件（月 約 " + (total / 60).toFixed(1) + " 時間）は改善案件として確認し、案件進捗に載せます。";
    await api("POST", CFG.api.reset);
    resetPage();
    $("rq-done-sum").textContent = sum;
    var done = $("rq-done");
    done.classList.remove("d-none");
    done.scrollIntoView({ behavior: "smooth", block: "center" });
    if (window.uiCelebrate) window.uiCelebrate();
  });
  function resetPage() {
    S.respondent = null;
    addedIds = [];
    takeTasks({});
    found = null; idProblem = ""; confirmedId = "";
    empInput.value = "";
    clearSelects();
    prefillNote.textContent = "";
    personBox.querySelectorAll(".rq-field").forEach(clearError);
    setIdentity("");
    CFG.monthly = null;
    var from = $("rq-from-monthly");
    from.innerHTML = "";
    from.classList.add("d-none");
    $("rq-dup-note").classList.add("d-none");
    $("rq-dup").classList.add("d-none");
    backToPick(true);
    updateActions();
    if (window.history && history.replaceState) history.replaceState(null, "", location.pathname);
  }

  // ---------- 初期表示 ----------
  renderRegistered();
  renderSuggest();
  updateActions();
  if (CFG.prefill) titleInput.value = CFG.prefill;
  if (CFG.monthly) startFromMonthly();
})();
''',
}


# ===== アプリ生成 =====
def _persistent_secret(instance_path):
    path = os.path.join(instance_path, "secret_key.txt")
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            value = f.read().strip()
            if value:
                return value
    value = secrets.token_hex(32)
    with open(path, "w", encoding="utf-8") as f:
        f.write(value)
    return value

class MemoryRequest(Request):
    """受け取ったファイルはメモリーの中だけで扱う（手順書をサーバーのディスクに書かないため）。
    Werkzeug は 500KB を超えると OS の一時フォルダーに書くので、それをしない。大きさは MAX_CONTENT_LENGTH と手順書の上限で抑えている"""

    def _get_file_stream(self, total_content_length, content_type, filename=None, content_length=None):
        return io.BytesIO()


def create_app(test_config=None):
    app = Flask(__name__, static_folder=None, instance_path=os.path.join(BASE_DIR, "instance"))
    app.request_class = MemoryRequest
    os.makedirs(app.instance_path, exist_ok=True)
    app.jinja_loader = DictLoader(TEMPLATES)

    db_path = os.path.join(app.instance_path, "portal.sqlite3").replace("\\", "/")
    app.config.update(
        SECRET_KEY=str(conf.get("SECRET_KEY", "") or "") or _persistent_secret(app.instance_path),
        SQLALCHEMY_DATABASE_URI="sqlite:///" + db_path,
        SQLALCHEMY_TRACK_MODIFICATIONS=False,
        MAX_CONTENT_LENGTH=2 * 1024 * 1024,
        MAIL_OUTBOX_DIR=os.path.join(app.instance_path, "mail_outbox"),
    )
    app.json.ensure_ascii = False
    if test_config:
        app.config.update(test_config)

    db.init_app(app)
    for blueprint in (bp_main, bp_survey, bp_cases, bp_bizmap, bp_admin, bp_monthly, bp_export, bp_board, bp_auth):
        app.register_blueprint(blueprint)

    @app.route("/static/<path:filename>", endpoint="static")
    def static_file(filename):
        body = STATIC.get(filename)
        if body is None:
            abort(404)
        mimetype = mimetypes.guess_type(filename)[0] or "application/octet-stream"
        response = Response(body, content_type=f"{mimetype}; charset=utf-8")
        response.headers["Cache-Control"] = "no-cache"
        return response

    public_blueprints = {"board", "survey", "auth"}
    public_endpoints = {"static", "main.index", "main.purpose", "main.public_dashboard", "bizmap.task_panel", "bizmap.mine", "monthly.form", "monthly.submit", "monthly.done", "monthly.api_employee", "bizmap.index"}

    @app.before_request
    def require_login():
        if request.endpoint is None:
            return None
        if request.endpoint in public_endpoints or request.blueprint in public_blueprints:
            return None
        if session.get("user"):
            return None
        nxt = request.full_path.rstrip("?") if request.method == "GET" else url_for("main.index")
        return redirect(url_for("auth.login", next=nxt))

    @app.errorhandler(404)
    def not_found(_error):
        return render_template("errors/error.html", icon="bi-signpost-split", heading="ページが見つかりません", detail="URLが変わったか、削除された可能性があります。"), 404

    @app.errorhandler(413)
    def too_large(_error):
        if request.path.endswith("/api/intake"):
            message = "画像が大きすぎます。もう少し小さい画像にしてください"
        elif request.path.endswith("/api/procedure"):
            message = f"手順書が大きすぎます（合計 {mail_settings().max_mb} MB まで）"
        else:
            message = f"送った内容が大きすぎます（{app.config['MAX_CONTENT_LENGTH'] // (1024 * 1024)}MB まで）"
        if _wants_json():
            return _json_error(message, 413)
        return message, 413

    @app.errorhandler(500)
    def server_error(_error):
        db.session.rollback()
        try:
            return render_template("errors/error.html", icon="bi-exclamation-triangle", heading="エラーが発生しました",
                                   detail="しばらくしてからもう一度お試しください。続くときは推進メンバーに知らせてください。"), 500
        except Exception:
            return "<h1>エラーが発生しました</h1><p>しばらくしてからもう一度お試しください。</p>", 500

    @app.context_processor
    def inject_globals():
        return {
            "settings": Setting.as_dict(),
            "C": C,
            "current_user": session.get("user"),
            "ai_enabled": ai_enabled(),
            "demo_active": demo_loaded(),
        }

    @app.template_filter("jpdate")
    def jpdate(value, fmt="%Y/%m/%d"):
        if not value:
            return ""
        return value.strftime(fmt)

    @app.template_filter("hours")
    def hours(minutes):
        try:
            return "{:,.1f}".format((minutes or 0) / 60.0)
        except (TypeError, ValueError):
            return "0.0"

    with app.app_context():
        db.create_all()
        ensure_schema()
        init_id_seq()
        seed_masters()

    return app

# ===== 起動 =====
if __name__ == "__main__":
    port = int(conf.get("PORT", 5000) or 5000)
    if len(sys.argv) > 1 and sys.argv[1] == "serve":
        from waitress import serve

        threads = int(conf.get("THREADS", 8) or 8)
        print(f"PC定型業務ゼロ化プロジェクト: http://0.0.0.0:{port}  (waitress, threads={threads})")
        serve(create_app(), host="0.0.0.0", port=port, threads=threads)
    else:
        create_app().run(host="0.0.0.0", port=port, debug=bool(conf.get("DEBUG", False)))
