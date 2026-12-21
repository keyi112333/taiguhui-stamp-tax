"""按「登录配置」逐行运行：每行一个账号 + 共享盘目录，完整跑一遍印花税流程。"""

from datetime import datetime
from pathlib import Path

from config.config_loader import ConfigError
from core.context import TaskContext
from core.task_base import TaskBase
from log.loggingConfig import logger
from utils.credentials import CredentialNotFoundError, read_windows_credential
from utils.helpers import get_timestamp
from utils.period_dialog import (
    MODE_FULL_RUN,
    MODE_GENERATE_ONLY,
    MODE_JOURNAL_ONLY,
    RUN_MODES,
)
from web.browser import BrowserManager
from workflows.jde_flow.login_task import JDELoginTask
from workflows.jde_flow.pmp_task import download_pmp_report
from workflows.jde_flow.stamp_tax import StampTaxFlow, configured_period, month_bounds
from workflows.jde_flow.run_report import (
    RESULT_FILE_TEMPLATE,
    append_run_result,
    build_notification_message,
    notify_wechat_robots,
)


RUN_SHEET = "登录配置"
REQUIRED_COLUMNS = ("window凭据", "凭据账号", "共享盘路径")
TEMPLATE_NAME = "印花税计税表 {company} 模板"
TEMPLATE_SUFFIXES = (".xlsx", ".xlsm")


def find_existing(base, suffixes=TEMPLATE_SUFFIXES):
    """按后缀顺序查找已存在的文件（兼容 xlsx / xlsm 模板）。"""
    for suffix in suffixes:
        candidate = base.with_name(base.name + suffix)
        if candidate.is_file():
            return candidate
    return None


class SkipRun(Exception):
    """当前行凭据未配置，跳过该行且不计入失败。"""


def parse_shared_path(value):
    """从共享盘路径末段目录（如“太古汇 2501”）解析公司简称与公司代码。"""
    path = Path(str(value).strip())
    tokens = path.name.split()
    if len(tokens) != 2 or not tokens[1].isdigit():
        raise ConfigError(
            f"共享盘路径末段需为“公司简称 公司代码”（如 太古汇 2501），当前：{path.name}"
        )
    return path, tokens[0], tokens[1]


def read_headless(value):
    if isinstance(value, str):
        text = value.strip().lower()
        if text not in ("true", "false", "1", "0", "yes", "no"):
            raise ConfigError("JDE配置.headless 必须为 true 或 false")
        return text in ("true", "1", "yes")
    return bool(value)


def read_switch(value, name):
    """读取开关配置；空值按开启，字符串兼容 true/false。"""
    if isinstance(value, str):
        text = value.strip().lower()
        if not text:
            return True
        if text not in ("true", "false", "1", "0", "yes", "no"):
            raise ConfigError(f"{name} 必须为 true 或 false")
        return text in ("true", "1", "yes")
    if value is None:
        return True
    return bool(value)


def read_journal_switch(value):
    """读取「分录录入开关」；空值默认开启，字符串兼容 true/false。"""
    if isinstance(value, str):
        text = value.strip().lower()
        if not text:
            return True
        if text not in ("true", "false", "1", "0", "yes", "no"):
            raise ConfigError("印花税配置.分录录入开关 必须为 true 或 false")
        return text in ("true", "1", "yes")
    if value is None:
        return True
    return bool(value)


class JDEMainTask(TaskBase):
    def __init__(self, config):
        context = TaskContext()
        context.config = config
        super().__init__("JDE印花税流程", context)

    def execute(self) -> bool:
        config = self.context.config
        if not config.get("JDE配置.jde_url", ""):
            raise ConfigError("请配置 JDE配置.jde_url")
        runs = config.get_rows(RUN_SHEET)
        if not runs:
            raise ConfigError(
                f"{RUN_SHEET} 页没有数据行，请填写 "
                f"{'、'.join(REQUIRED_COLUMNS)}；每行会完整跑一遍流程"
            )
        period = self.period_label()
        mode, generate, journal = self.run_flags()
        logger.info(
            f"运行模式：{mode}（生成运行表：{'是' if generate else '否'}，"
            f"分录录入：{'是' if journal else '否'}）"
        )
        failures = []
        records = []
        result_file = None
        for index, run in enumerate(runs, 1):
            label = f"[{index}/{len(runs)}] {run.get('共享盘路径')}"
            logger.info(f"开始执行 {label}")
            started = datetime.now()
            info = {}
            batch = ""
            result, error = "成功", ""
            self.context.set("stamp_tax_status", None)
            self.context.set("jde_journal_batch", None)
            self.context.set("pmp_report_path", None)
            try:
                info = self.prepare(run, generate=generate)
                self.run_one(run, info, generate=generate, journal=journal)
                status = self.context.get("stamp_tax_status")
                if status not in (None, "completed"):
                    result = "失败"
                    error = "印花税流程未完成"
                    failures.append(f"{label}：{error}")
                    logger.error(f"{label} 执行失败：{error}")
                else:
                    logger.info(f"{label} 执行完成")
                batch = self.context.get("jde_journal_batch") or ""
            except SkipRun as exc:
                result, error = "跳过", str(exc)
                logger.warning(f"{label} 跳过：{exc}")
            except Exception as exc:
                result, error = "失败", str(exc)
                logger.exception(f"{label} 执行失败：{exc}")
                failures.append(f"{label}：{exc}")
            finally:
                short_name, company = self._run_identity(run)
                record = {
                    "会计期间": period,
                    "公司": info.get("short_name") or short_name,
                    "公司代码": info.get("company") or company,
                    "分录批号": batch,
                    "运行结果": result,
                    "异常情况": error,
                    "运行开始时间": started,
                    "运行结束时间": datetime.now(),
                }
                records.append(record)
                try:
                    result_file = append_run_result(config, record) or result_file
                except Exception as exc:
                    logger.warning(f"运行结果表写入失败：{exc}")
        self._notify(config, period, records, result_file)
        if failures:
            raise ConfigError("以下账号执行失败：" + "；".join(failures))
        return True

    def period_label(self):
        """本次运行的会计期间（YYYYMM），未配置时按自然月。"""
        first, _ = month_bounds(
            configured_period(self.context.config.get("印花税配置.会计期间"))
        )
        return f"{first:%Y%m}"

    def run_flags(self):
        """弹窗运行模式优先：完整运行时再参考配置的分录录入开关。"""
        config = self.context.config
        mode = str(config.get("印花税配置.运行模式", "") or "").strip()
        if mode not in RUN_MODES:
            mode = MODE_FULL_RUN
        if mode == MODE_GENERATE_ONLY:
            return mode, True, False
        if mode == MODE_JOURNAL_ONLY:
            return mode, False, True
        return mode, True, read_journal_switch(config.get("印花税配置.分录录入开关", True))

    @staticmethod
    def _run_identity(run):
        """从共享盘路径解析公司简称与代码；解析失败时保留原始路径便于排查。"""
        try:
            _, short_name, code = parse_shared_path(str(run.get("共享盘路径") or ""))
            return short_name, code.zfill(5)
        except Exception:
            return str(run.get("共享盘路径") or ""), ""

    def _notify(self, config, period, records, result_file):
        skipped = sum(1 for record in records if record.get("运行结果") == "跳过")
        total = len(records) - skipped
        success = sum(1 for record in records if record.get("运行结果") == "成功")
        failed = total - success
        companies = []
        for record in records:
            name = str(record.get("公司") or "").strip()
            if name and name not in companies:
                companies.append(name)
        company = "、".join(companies) or str(
            config.get("印花税配置.公司", "") or "太古汇"
        )
        filename = (
            Path(result_file).name if result_file
            else RESULT_FILE_TEMPLATE.format(year=datetime.now().year)
        )
        message = build_notification_message(
            company, period, total, success, failed, filename
        )
        try:
            notify_wechat_robots(config, message, result_file)
        except Exception as exc:
            logger.warning(f"企业微信通知失败：{exc}")

    def prepare(self, run, generate=True):
        """校验本行配置并把公司代码、路径写入印花税配置，返回本次运行信息。"""
        config = self.context.config
        values = {name: str(run.get(name) or "").strip() for name in REQUIRED_COLUMNS}
        missing = [name for name, value in values.items() if not value]
        if missing:
            raise ConfigError(f"{RUN_SHEET} 缺少：{', '.join(missing)}")

        shared_path, short_name, code = parse_shared_path(values["共享盘路径"])
        if not shared_path.is_dir():
            raise ConfigError(f"共享盘路径不存在：{shared_path}")
        template = None
        if generate:
            template = find_existing(shared_path / TEMPLATE_NAME.format(company=short_name))
            if template is None:
                base = shared_path / TEMPLATE_NAME.format(company=short_name)
                raise ConfigError(
                    f"共享盘缺少模板：{base}.xlsx 或 {base}.xlsm"
                )

        try:
            username, _ = read_windows_credential(values["window凭据"])
        except CredentialNotFoundError:
            raise SkipRun(f"Windows 凭据 {values['window凭据']} 不存在，已跳过") from None
        if username.split("\\")[-1].strip().lower() != values["凭据账号"].lower():
            logger.warning(
                f"Windows 凭据 {values['window凭据']} 的用户名 {username} "
                f"与「凭据账号」{values['凭据账号']} 不一致，请确认数据归属"
            )

        period_value = config.get("印花税配置.会计期间")
        first_day, _ = month_bounds(configured_period(period_value))
        period = f"{first_day:%Y%m}"
        company = code.zfill(5)
        stamp = get_timestamp()
        data_dir = None
        report_base = shared_path / f"印花税计税表 {short_name} {period}"
        if template is not None:
            # 输出表沿用模板后缀：xlsm 模板生成 xlsm 运行表，保留宏。
            report_path = report_base.with_name(report_base.name + template.suffix.lower())
        else:
            report_path = find_existing(report_base) or report_base.with_name(report_base.name + ".xlsx")
        if generate:
            data_dir = config.get_path("output") / f"{short_name} {code} {period}"
            data_dir.mkdir(parents=True, exist_ok=True)
        elif not report_path.is_file():
            raise ConfigError(
                f"共享文件夹未找到会计期间 {period} 的运行表："
                f"{report_base}.xlsx 或 {report_base}.xlsm"
            )

        overrides = {
            "JDE配置.jde_credential_name": values["window凭据"],
            "印花税配置.公司": short_name,
            "印花税配置.输出目录": str(shared_path),
            "印花税配置.明细账自公司": company,
            "印花税配置.明细账至公司": company,
            "印花税配置.分录公司": company,
        }
        if template is not None:
            overrides["印花税配置.模板文件"] = str(template)
        if data_dir is not None:
            # 明细账不写后缀：下载时按 JDE 实际文件名补 .xlsx。
            overrides["印花税配置.明细账文件"] = str(data_dir / f"JDE明细账 {stamp}")
        for key, value in overrides.items():
            config.set(key, value)
        source = data_dir if data_dir is not None else report_path
        logger.info(
            f"运行参数：凭据={values['window凭据']} 账号={values['凭据账号']} "
            f"公司={company} 共享盘={shared_path} 数据源={source}"
        )
        return {
            "credential": values["window凭据"],
            "company": company,
            "short_name": short_name,
            "period": period,
            "shared_path": shared_path,
            "template": template,
            "data_dir": data_dir,
            "report_path": report_path,
        }

    def run_one(self, run, info=None, generate=True, journal=True):
        info = info or self.prepare(run, generate=generate)
        config = self.context.config
        if generate and read_switch(
                config.get("印花税配置.PMP下载开关", True), "印花税配置.PMP下载开关"):
            path = download_pmp_report(
                self.context, info["template"], info["short_name"], info["data_dir"])
            self.context.set("pmp_report_path", path)
            logger.info(f"PMP 报表已下载：{path}")
        browser = BrowserManager(headless=read_headless(config.get("JDE配置.headless", False)))
        self.context.set_browser("JDE", browser)
        try:
            browser.start()
            if not JDELoginTask(self.context).run():
                raise RuntimeError("JDE 登录失败")
            StampTaxFlow(self.context).run(generate=generate, journal=journal)
        except Exception:
            page = browser.get_page()
            if page is not None:
                suffix = "_".join(filter(None, (info.get("short_name"), info.get("company"))))
                try:
                    page.screenshot(
                        path=str(config.get_path(
                            "screenshot", f"jde_failure_{suffix}.png" if suffix else "jde_failure.png"
                        ))
                    )
                except Exception:
                    logger.warning("JDE错误截图保存失败")
            raise
        finally:
            self.context.close_all_browsers()
