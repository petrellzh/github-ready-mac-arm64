from __future__ import annotations

import argparse
import concurrent.futures
import html as html_lib
import json
import logging
import os
import random
import re
import shutil
import subprocess
import sys
import time
from collections import Counter, OrderedDict, deque
from dataclasses import asdict, dataclass, field
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterable, Sequence
from urllib.parse import parse_qs, urldefrag, urljoin, urlparse
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from requests import Response, Session
from requests.adapters import HTTPAdapter


LOGGER = logging.getLogger("gov-policy-agent")
try:
    LOCAL_TZ = ZoneInfo("Asia/Shanghai")
except ZoneInfoNotFoundError:
    LOCAL_TZ = timezone(timedelta(hours=8), name="Asia/Shanghai")

DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/125.0 Safari/537.36"
)
CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b-\x0c\x0e-\x1f\x7f]+")
RAW_HTML_ANCHOR_RE = re.compile(
    r"<a\b[^>]*href\s*=\s*(['\"])(?P<href>.+?)\1[^>]*>(?P<inner>.*?)</a>",
    re.IGNORECASE | re.DOTALL,
)

DEFAULT_SITE_STRATEGY_CONFIG = Path("config/site_strategies.json")
DEFAULT_COMPETITOR_ALIAS_CONFIG = Path("config/competitor_aliases.json")
DEFAULT_QUERY_TEMPLATE_CONFIG = Path("config/query_templates.json")
DEFAULT_REPORT_OPTIONS_CONFIG = Path("config/report_options.json")
DEFAULT_WECHAT_CONFIG = Path("config/wechat_accounts.json")
DEFAULT_REPORT_TEMPLATE_PATH = Path("科研信息简报模板.docx")
INTERNAL_RUNTIME_DIRNAME = ".runtime"
INTERNAL_CACHE_FILENAME = "intelligence_items_latest.json"

DEFAULT_REPORT_BUNDLES = (
    "summary",
)
REPORT_BUNDLE_FILENAME_STEMS = {
    "summary": "科研信息简报",
}
DEFAULT_REPORT_TITLES = {
    "summary": "科研信息简报",
}
DEFAULT_REPORT_SUBTITLE = "聚焦行业热点、政策信息与案例信息，覆盖科研项目全流程管理、资质平台申报及维护、奖励申报等。——科研AI智能体"

DEFAULT_REPORT_TITLES = {
    "summary": "科研信息简报",
}
DEFAULT_REPORT_SUBTITLE = "聚焦行业热点、政策信息与案例信息，覆盖科研项目全流程管理、资质平台申报及维护、奖励申报等。——科研AI智能体"

REPORT_PERIODS: tuple[tuple[str, int], ...] = (
    ("今天", 1),
)
REPORT_WINDOW_END_HOUR = 16
REPORT_WINDOW_END_MINUTE = 0

# 2026 holiday/workday arrangement from State Council notice 国办发明电〔2025〕7号.
CHINA_2026_PUBLIC_HOLIDAYS: set[date] = {
    date(2026, 1, day) for day in range(1, 4)
} | {
    date(2026, 2, day) for day in range(15, 24)
} | {
    date(2026, 4, day) for day in range(4, 7)
} | {
    date(2026, 5, day) for day in range(1, 6)
} | {
    date(2026, 6, day) for day in range(19, 22)
} | {
    date(2026, 9, day) for day in range(25, 28)
} | {
    date(2026, 10, day) for day in range(1, 8)
}
CHINA_2026_ADJUSTED_WORKDAYS: set[date] = {
    date(2026, 1, 4),
    date(2026, 2, 14),
    date(2026, 2, 28),
    date(2026, 5, 9),
    date(2026, 9, 20),
    date(2026, 10, 10),
}

SUMMARY_TOP_N = 3
DETAIL_TOP_N = 80
MAX_AUTO_PARALLEL_WORKERS = 8
MAX_WECHAT_PARALLEL_TASKS = 3
WECHAT_SEARCH_PAGE_SIZE = 5
WECHAT_MAX_HISTORY_PAGES = 3
WECHAT_ALLOWED_PRIORITIES = {"official_mp", "trusted_repost_mp"}
WECHAT_ALLOWED_SCOPES = {"industry_hotspot", "case_repost"}
SEARCH_QUERY_ENGINES: tuple[str, ...] = ("bing",)

INDUSTRY_HOTSPOT_QUERIES: tuple[dict[str, str], ...] = (
    {
        "scope": "行业热点",
        "engine": "bing",
        "channel": "Bing+OfficialMedia",
        "query": "site:nvidianews.nvidia.com OR site:news.microsoft.com OR site:newsroom.intel.com OR site:www.amd.com/en/newsroom OR site:www.hpe.com/us/en/newsroom OR site:www.delltechnologies.com/en-us/blog NVIDIA OR Microsoft OR Intel OR AMD OR HPE OR Dell 服务器 OR GPU OR AI OR 数据中心 OR 战略",
    },
    {
        "scope": "行业热点",
        "engine": "google_web",
        "channel": "Google+OfficialMedia",
        "query": "site:nvidianews.nvidia.com OR site:news.microsoft.com OR site:newsroom.intel.com OR site:www.amd.com/en/newsroom OR site:www.hpe.com/us/en/newsroom OR site:www.delltechnologies.com/en-us/blog server OR GPU OR AI OR data center OR strategy",
    },
    {
        "scope": "行业热点",
        "engine": "bing",
        "channel": "Bing+ChinaCompanyMedia",
        "query": "site:huawei.com OR site:alibabagroup.com OR site:baidu.com OR site:tencent.com OR site:bytedance.com OR site:sensetime.com OR site:www.zhipuai.cn 人工智能 OR 大模型 OR 算力 OR 芯片 OR 服务器 OR 汽车自动驾驶 OR 汽车芯片 OR 机器人散热 OR 战略",
    },
    {
        "scope": "行业热点",
        "engine": "google_web",
        "channel": "Google+ChinaCompanyMedia",
        "query": "site:huawei.com OR site:alibabagroup.com OR site:baidu.com OR site:tencent.com OR site:bytedance.com OR site:sensetime.com OR site:www.zhipuai.cn AI OR 大模型 OR 算力 OR 芯片 OR 服务器 OR 自动驾驶 OR 汽车芯片 OR 机器人散热",
    },
    {
        "scope": "行业热点",
        "engine": "bing",
        "channel": "Bing+GlobalMedia",
        "query": "site:reuters.com/technology OR site:bloomberg.com/technology OR site:cnbc.com/technology OR site:apnews.com/hub/technology OR site:techcrunch.com OR site:theverge.com OR site:wired.com NVIDIA OR Microsoft OR Intel OR AMD OR AI OR server OR data center OR chip OR autonomous driving OR automotive chip OR robotics cooling OR storage OR cooling OR cloud OR telecom",
    },
    {
        "scope": "行业热点",
        "engine": "google_web",
        "channel": "Google+GlobalMedia",
        "query": "site:reuters.com/technology OR site:bloomberg.com/technology OR site:cnbc.com/technology OR site:apnews.com/hub/technology OR site:techcrunch.com OR site:theverge.com OR site:wired.com AI OR server OR GPU OR chip OR autonomous driving OR automotive chip OR robotics cooling OR storage OR cooling OR cloud OR telecom",
    },
    {
        "scope": "行业热点",
        "engine": "bing",
        "channel": "Bing+ChinaMedia",
        "query": "site:cls.cn OR site:yicai.com/news/kechuang OR site:thepaper.cn OR site:36kr.com OR site:ithome.com OR site:tech.sina.com.cn OR site:jiemian.com 人工智能 OR 大模型 OR 算力 OR 服务器 OR 芯片 OR 汽车自动驾驶 OR 汽车芯片 OR 机器人散热 OR 存储 OR 散热 OR 云计算 OR 通信",
    },
    {
        "scope": "行业热点",
        "engine": "google_web",
        "channel": "Google+ChinaMedia",
        "query": "site:cls.cn OR site:yicai.com/news/kechuang OR site:thepaper.cn OR site:36kr.com OR site:ithome.com OR site:tech.sina.com.cn OR site:jiemian.com AI OR 大模型 OR 算力 OR 服务器 OR 芯片 OR 自动驾驶 OR 汽车芯片 OR 机器人散热 OR 存储 OR 散热 OR 云计算 OR 通信",
    },
    {
        "scope": "行业热点",
        "engine": "bing",
        "channel": "Bing+UniversityResearch",
        "query": "site:tsinghua.edu.cn OR site:pku.edu.cn OR site:zju.edu.cn OR site:sjtu.edu.cn OR site:ustc.edu.cn OR site:fudan.edu.cn 人工智能 OR 芯片 OR 集成电路 OR 自动驾驶 OR 汽车芯片 OR 机器人散热 OR 服务器 OR 研究成果",
    },
    {
        "scope": "行业热点",
        "engine": "google_web",
        "channel": "Google+UniversityResearch",
        "query": "site:tsinghua.edu.cn OR site:pku.edu.cn OR site:zju.edu.cn OR site:sjtu.edu.cn OR site:ustc.edu.cn OR site:fudan.edu.cn AI OR chip OR integrated circuit OR autonomous driving OR automotive chip OR robotics cooling OR server OR research breakthrough",
    },
)

INDUSTRY_OFFICIAL_MEDIA_SITES: tuple[tuple[str, str], ...] = (
    ("NVIDIA Newsroom", "https://nvidianews.nvidia.com/"),
    ("Microsoft News", "https://news.microsoft.com/"),
    ("Intel Newsroom", "https://newsroom.intel.com/"),
    ("AMD Newsroom", "https://www.amd.com/en/newsroom"),
    ("HPE Newsroom", "https://www.hpe.com/us/en/newsroom.html"),
    ("Dell Technologies Blog", "https://www.delltechnologies.com/en-us/blog/"),
    ("Huawei News", "https://www.huawei.com/cn/news"),
    ("Alibaba Group News", "https://www.alibabagroup.com/zh-CN/news-media"),
    ("Baidu News", "https://home.baidu.com/home/index/news"),
    ("Tencent News", "https://www.tencent.com/zh-cn/articles.html"),
    ("SenseTime News", "https://www.sensetime.com/cn/news"),
    ("Zhipu AI News", "https://www.zhipuai.cn/news"),
    ("Reuters Technology", "https://www.reuters.com/technology/"),
    ("Bloomberg Technology", "https://www.bloomberg.com/technology"),
    ("CNBC Technology", "https://www.cnbc.com/technology/"),
    ("AP News Tech", "https://apnews.com/hub/technology"),
    ("TechCrunch", "https://techcrunch.com/"),
    ("The Verge", "https://www.theverge.com/tech"),
    ("WIRED", "https://www.wired.com/"),
    ("财联社", "https://www.cls.cn/"),
    ("第一财经", "https://www.yicai.com/news/kechuang/"),
    ("澎湃新闻", "https://www.thepaper.cn/"),
    ("36氪", "https://www.36kr.com/"),
    ("IT之家", "https://www.ithome.com/"),
    ("新浪科技", "https://tech.sina.com.cn/"),
    ("界面新闻", "https://www.jiemian.com/"),
)

KNOWN_STALE_INDUSTRY_HOME_URLS = {
    "https://www.amd.com/en/newsroom",
    "https://www.sensetime.com/cn/news",
}

RESTRICTED_INDUSTRY_HOME_SOURCES = {
    "Reuters Technology",
    "Bloomberg Technology",
    "澎湃新闻",
    "Dell Technologies Blog",
}

CASE_OFFICIAL_SOURCE_SITES: tuple[tuple[str, str], ...] = (
    ("中国科研诚信网", "https://www.orichina.cn/"),
    ("中国科研诚信网-案件通报", "https://www.orichina.cn/channels/6.html"),
    ("国家自然科学基金委监督委员会", "https://jdwyh.nsfc.gov.cn/"),
    ("国家自然科学基金委-案件通报", "https://www.nsfc.gov.cn/p1/2812/2816/index.html"),
    ("国家卫生健康委医学科研诚信专栏", "https://www.nhc.gov.cn/qjjys/yxkycx/new_list.shtml"),
    ("科技部科研诚信建设", "https://www.most.gov.cn/zxgz/kycxjs/"),
    ("教育部学术不端规范", "https://www.moe.gov.cn/jyb_xxgk/moe_1777/moe_1779/201512/t20151214_224910.html"),
    ("哲学社会科学科研诚信网", "https://index.cassrio.cn/"),
    ("中国科学基金", "https://www.nsfc.gov.cn/csc/20345/20348/index.html"),
)

CASE_OFFICIAL_QUERIES: tuple[dict[str, str], ...] = (
    {
        "engine": "bing",
        "channel": "Bing+OfficialCaseSources",
        "query": "site:orichina.cn OR site:jdwyh.nsfc.gov.cn OR site:nsfc.gov.cn OR site:nhc.gov.cn OR site:most.gov.cn OR site:moe.gov.cn OR site:index.cassrio.cn OR site:nsfc.gov.cn/csc 科研诚信 OR 案件通报 OR 学术不端 OR 红线清单 OR 负面操作清单 OR 处理决定 OR 违规 OR 问责",
    },
    {
        "engine": "google_web",
        "channel": "Google+OfficialCaseSources",
        "query": "site:orichina.cn OR site:jdwyh.nsfc.gov.cn OR site:nsfc.gov.cn OR site:nhc.gov.cn OR site:most.gov.cn OR site:moe.gov.cn OR site:index.cassrio.cn research integrity OR 科研诚信 OR 案件通报 OR 学术不端 OR 处理决定 OR 问责",
    },
)

EXTERNAL_MEDIA_GROUP_SITE_CLAUSES: dict[str, tuple[str, ...]] = {
    "官方企业媒体": (
        "site:nvidianews.nvidia.com",
        "site:news.microsoft.com",
        "site:newsroom.intel.com",
        "site:www.amd.com/en/newsroom",
        "site:www.hpe.com/us/en/newsroom",
        "site:www.delltechnologies.com/en-us/blog",
        "site:huawei.com",
        "site:alibabagroup.com",
        "site:baidu.com",
        "site:tencent.com",
        "site:bytedance.com",
        "site:sensetime.com",
        "site:www.zhipuai.cn",
    ),
    "国际科技媒体": (
        "site:reuters.com/technology",
        "site:bloomberg.com/technology",
        "site:cnbc.com/technology",
        "site:apnews.com/hub/technology",
        "site:techcrunch.com",
        "site:theverge.com",
        "site:wired.com",
    ),
    "国内科技媒体": (
        "site:cls.cn",
        "site:yicai.com/news/kechuang",
        "site:thepaper.cn",
        "site:36kr.com",
        "site:ithome.com",
        "site:tech.sina.com.cn",
        "site:jiemian.com",
    ),
    "高校/研究机构资讯": (
        "site:tsinghua.edu.cn",
        "site:pku.edu.cn",
        "site:zju.edu.cn",
        "site:sjtu.edu.cn",
        "site:ustc.edu.cn",
        "site:fudan.edu.cn",
    ),
}

COMPETITOR_SCOPE_KEYWORD_GROUP_ORDER: dict[str, tuple[str, ...]] = {
    "专利": ("技术产业组", "机构/区域/公众号补充组", "政策管理组", "科研经费/案例组"),
    "标准": ("政策管理组", "技术产业组", "机构/区域/公众号补充组", "科研经费/案例组"),
    "论文": ("技术产业组", "科研经费/案例组", "机构/区域/公众号补充组", "政策管理组"),
    "技术实时资讯": ("技术产业组", "政策管理组", "科研经费/案例组", "机构/区域/公众号补充组"),
}

COMPETITOR_SCOPE_KEYWORD_GROUP_LIMITS: dict[str, int] = {
    "专利": 2,
    "标准": 2,
    "论文": 2,
    "技术实时资讯": 3,
}

PUBLISHER_HOST_MAP: dict[str, str] = {
    "nvidianews.nvidia.com": "NVIDIA Newsroom",
    "news.microsoft.com": "Microsoft News",
    "newsroom.intel.com": "Intel Newsroom",
    "amd.com": "AMD Newsroom",
    "hpe.com": "HPE Newsroom",
    "delltechnologies.com": "Dell Technologies",
    "supermicro.com": "Supermicro",
    "huawei.com": "华为",
    "alibabagroup.com": "阿里巴巴集团",
    "baidu.com": "百度",
    "tencent.com": "腾讯",
    "bytedance.com": "字节跳动",
    "sensetime.com": "商汤科技",
    "zhipuai.cn": "智谱AI",
    "tsinghua.edu.cn": "清华大学",
    "pku.edu.cn": "北京大学",
    "zju.edu.cn": "浙江大学",
    "sjtu.edu.cn": "上海交通大学",
    "ustc.edu.cn": "中国科学技术大学",
    "fudan.edu.cn": "复旦大学",
    "reuters.com": "Reuters Technology",
    "bloomberg.com": "Bloomberg Technology",
    "cnbc.com": "CNBC Technology",
    "apnews.com": "AP News Tech",
    "techcrunch.com": "TechCrunch",
    "theverge.com": "The Verge",
    "wired.com": "WIRED",
    "cls.cn": "财联社",
    "yicai.com": "第一财经",
    "thepaper.cn": "澎湃新闻",
    "36kr.com": "36Kr",
    "ithome.com": "IT之家",
    "tech.sina.com.cn": "新浪科技",
    "sina.com.cn": "新浪",
    "jiemian.com": "界面新闻",
    "toutiao.com": "今日头条",
    "weixin.qq.com": "微信公众号",
    "qq.com": "腾讯新闻",
}

CATEGORY_RULES: dict[str, list[str]] = {
    "项目": [
        "项目申报",
        "项目验收",
        "申报指南",
        "征集",
        "课题",
        "专项",
        "揭榜挂帅",
        "重点研发",
        "申报",
        "验收",
    ],
    "资质": [
        "资质",
        "认定",
        "资格",
        "备案",
        "入库",
        "复核",
        "年报",
        "高新技术企业",
        "专精特新",
        "小巨人",
        "单项冠军",
        "瞪羚",
        "羚羊",
        "科技型中小企业",
    ],
    "平台": [
        "平台",
        "实验室",
        "技术中心",
        "创新中心",
        "中试",
        "工程中心",
        "公共服务",
        "算力平台",
        "开放平台",
        "技术创新平台",
        "重点实验室",
        "新型研发机构",
    ],
    "奖励": [
        "奖励",
        "奖补",
        "补贴",
        "资助",
        "补助",
        "表彰",
        "后补助",
        "奖金",
        "自然科学奖",
        "技术发明奖",
        "科学技术进步奖",
        "公示",
        "提名",
    ],
    "项目管理政策": [
        "管理办法",
        "项目管理",
        "资金管理",
        "经费管理",
        "财政资金",
        "资金使用",
        "监督管理",
        "绩效评价",
        "审计",
        "实施细则",
        "规范",
    ],
}

TOPIC_RULES: dict[str, list[str]] = {
    "服务器": ["服务器", "算力", "云计算", "数据中心", "高性能计算", "边缘计算"],
    "人工智能": ["人工智能", "ai", "大模型", "机器学习", "深度学习", "aigc", "生成式"],
    "云计算": ["云计算", "云平台", "云服务", "云资源", "云原生", "云网协同"],
    "通信": ["通信", "5g", "6g", "宽带", "光通信", "网络设备", "通信网络", "工业互联网"],
    "存储": ["存储", "存算", "数据库", "ssd", "闪存", "内存", "数据存储"],
    "散热": ["散热", "液冷", "风冷", "热管理", "温控", "浸没"],
    "芯片": ["芯片", "soc", "gpu", "cpu", "fpga", "asic", "处理器"],
    "集成电路": ["集成电路", "ic", "半导体", "封装", "晶圆", "eda"],
    "自动驾驶": ["汽车自动驾驶", "自动驾驶", "智能驾驶", "智驾", "无人驾驶", "车路协同", "自动驾驶汽车"],
    "汽车芯片": ["汽车芯片", "车规芯片", "车载芯片", "座舱芯片", "智能座舱", "域控制器"],
    "机器人": ["机器人", "具身智能", "人形机器人", "机器人散热", "机器人热管理"],
}

ACTION_RULES: list[tuple[str, list[str]]] = [
    ("项目管理政策", ["管理办法", "项目管理", "经费管理", "资金管理", "资金使用", "实施细则"]),
    ("验收", ["验收", "结题", "终验"]),
    ("申报", ["申报", "征集", "申报指南", "指南", "受理"]),
    ("公示", ["公示", "名单", "提名", "公示名单"]),
    ("维护", ["维护", "复核", "更新", "年报", "动态调整"]),
    ("奖励发布", ["奖励", "奖补", "自然科学奖", "技术发明奖", "科学技术进步奖"]),
]

POLICY_INTENT_KEYWORDS = [
    "申报",
    "验收",
    "征集",
    "认定",
    "评审",
    "公示",
    "提名",
    "资助",
    "奖励",
    "奖补",
    "补贴",
    "备案",
    "复核",
    "指南",
    "管理办法",
    "项目管理",
    "资金管理",
    "经费管理",
    "资金使用",
]

CANDIDATE_LINK_HINTS = [
    "通知",
    "公告",
    "公示",
    "申报",
    "验收",
    "征集",
    "项目",
    "奖励",
    "资助",
    "补贴",
    "认定",
    "指南",
    "平台",
    "资质",
    "政策",
]

LIST_PAGE_HINTS = [
    "更多",
    "下一页",
    "下页",
    "后一页",
    "前一页",
    "尾页",
]

LIST_URL_HINTS = [
    "/col/col",
    "/tzgg/",
    "/zcfg/",
    "/xxgk/",
    "/zwgk/",
    "/dczj/",
    "/zmhd/",
    "tongzhigonggao",
    "gonggaotongbao",
    "/index",
    "index.html",
    "index.shtml",
    "list",
    "page=",
    "node_",
    "/portal/",
    "/gg/",
    "/tz/",
    "/myzj/",
    "/front/zwfw",
    "integratedlogin",
    "mainframe",
    "/efp/",
]

ARTICLE_URL_HINT_RE = re.compile(
    r"/20\d{2}/\d{1,2}/\d{1,2}/|/20\d{4}/t20\d+|art[_\-]\d+|[?&](id|articleid|contentid|docid)=\d+|/detail/|/article/"
)

DATE_RE = re.compile(r"(20\d{2})[年./\-](\d{1,2})[月./\-](\d{1,2})")
DATETIME_RE = re.compile(
    r"(20\d{2})[年./\-](\d{1,2})[月./\-](\d{1,2})(?:日)?(?:\s+|T)?(\d{1,2}):(\d{2})(?::(\d{2}))?"
)
DEADLINE_RE = re.compile(
    r"(?:截至|截止|受理至|申报截止|截止时间)[^0-9]{0,5}(20\d{2}[年./\-]\d{1,2}[月./\-]\d{1,2}日?)"
)
DATE_RANGE_RE = re.compile(
    r"(20\d{2}[年./\-]\d{1,2}[月./\-]\d{1,2}日?\s*(?:至|到|—|–|-|~|～)\s*(?:20\d{2}[年./\-])?\d{1,2}[月./\-]\d{1,2}日?)"
)
APPLY_TIME_RE = re.compile(
    r"(?:申报时间|受理时间|申报期限|受理期限|申报周期|申报日期|申报时段)[：:\s]{0,3}([^\n。；]{4,80})"
)

REQUIREMENT_HINTS = [
    "申报条件",
    "申报对象",
    "申报要求",
    "基本条件",
    "申报主体",
    "支持对象",
    "申报材料",
    "推荐要求",
    "资格条件",
]

GENERIC_PAGE_TITLES = {
    "通知公告",
    "政策法规",
    "政策解读",
    "信息公开目录",
    "政策文件",
    "公告公示",
}

NON_ARTICLE_TITLE_HINTS = {
    "404",
    "404notfound",
    "notfound",
    "\u6ca1\u6709\u627e\u5230\u76f8\u5173\u5185\u5bb9",
    "\u9875\u9762\u4e0d\u5b58\u5728",
    "\u8bbf\u95ee\u7684\u9875\u9762\u4e0d\u5b58\u5728",
}

POLICY_TITLE_STRONG_HINTS = [
    "通知",
    "公告",
    "公示",
    "印发",
    "申报",
    "征集",
    "认定",
    "验收",
    "推荐",
    "指南",
]

POLICY_TITLE_DOCUMENT_HINTS = POLICY_TITLE_STRONG_HINTS + [
    "办法",
    "细则",
    "方案",
    "意见",
    "规定",
    "规则",
    "措施",
    "决定",
    "备案",
    "工作指引",
    "实施方案",
]

GENERIC_POLICY_NAVIGATION_TITLE_HINTS = {
    "首页",
    "局首页",
    "通知公告",
    "公告公示",
    "公示公告",
    "工作通知",
    "工作动态",
    "政策文件",
    "政策解读",
    "政府信息公开指南",
    "政府信息公开目录",
    "政府信息公开年报",
    "法定主动公开内容",
    "技术合同认定",
    "科技政策",
    "工作要闻",
    "区县动态",
    "政声传递",
}

GENERIC_POLICY_NEGATIVE_TITLE_HINTS = [
    "工作动态",
    "工作要闻",
    "区县动态",
    "政声传递",
    "党建",
    "会议",
    "培训",
    "警示教育",
    "专题教育",
]

NON_POLICY_EVENT_TITLE_HINTS = [
    "会议",
    "召开",
    "培训",
    "读书班",
    "学习班",
    "警示教育",
    "党建",
    "调研",
    "签约",
    "启动仪式",
    "交流会",
    "谈心谈话",
    "述职评议",
    "课堂",
    "工作动态",
    "汇编",
]

STRICT_POLICY_TITLE_SIGNAL_HOSTS = {
    "gxt.shaanxi.gov.cn",
    "jnjxw.jinan.gov.cn",
    "jnsti.jinan.gov.cn",
}

HOST_POLICY_CANDIDATE_BLOCK_RULES: dict[str, dict[str, list[str]]] = {
    "kjj.suzhou.gov.cn": {
        "title_contains": ["政府信息公开指南", "政策解读", "技术合同认定", "科技政策"],
        "url_contains": ["/gkzn/", "/jshtrd/", "/kjzc/kjzc.shtml"],
    },
    "jnjxw.jinan.gov.cn": {
        "title_contains": ["警示教育", "学习教育", "读书班", "党建", "机关党委", "机关纪委", "谈心谈话", "述职评议"],
        "url_contains": ["/col12907/", "/col/col12907/"],
    },
}

COMPETITOR_ALIASES: dict[str, list[str]] = {
    "Dell": ["Dell", "Dell Inc.", "Dell Technologies"],
    "HPE": ["HP", "Hewlett-Packard", "HP Inc.", "惠普"],
    "Supermicro": ["Super Micro Computer, Inc.", "Supermicro"],
    "Microsoft": ["Microsoft", "Microsoft Corp.", "微软"],
    "Intel": ["Intel", "Intel Corporation"],
    "AMD": ["AMD", "Advanced Micro Devices"],
    "H3C": ["H3C", "New H3C", "新华三"],
    "xFusion": ["xFusion", "超聚变"],
    "Dawning": ["Sugon", "Dawning", "曙光"],
}

COMPETITOR_SCOPE_QUERIES: dict[str, dict[str, str]] = {
    "专利": {
        "engine": "google_patents",
        "query": "{company} server OR storage OR chip OR AI OR liquid cooling",
        "channel": "Playwright+GooglePatents",
    },
    "标准": {
        "engine": "bing",
        "query": "site:std.samr.gov.cn OR site:openstd.samr.gov.cn {company} 标准 服务器 OR 存储 OR 芯片 OR AI",
        "channel": "Playwright+BingStandards",
    },
    "论文": {
        "engine": "bing",
        "query": "site:webofscience.com OR site:ei.compendex.com OR site:cnki.net OR site:ieeexplore.ieee.org {company} 论文 服务器 OR 存储 OR 芯片 OR AI",
        "channel": "Playwright+BingPapers",
    },
    "技术实时资讯": {
        "engine": "bing",
        "query": "site:sina.com.cn OR site:toutiao.com OR site:36kr.com OR site:ithome.com {company} 服务器 OR 存储 OR 芯片 OR AI",
        "channel": "Playwright+BingTechNews",
    },
}

CATEGORY_ROW_FILL = {
    "项目": PatternFill(fill_type="solid", start_color="DDEBF7", end_color="DDEBF7"),
    "项目管理政策": PatternFill(fill_type="solid", start_color="DDEBF7", end_color="DDEBF7"),
    "奖励": PatternFill(fill_type="solid", start_color="FCE4D6", end_color="FCE4D6"),
    "平台": PatternFill(fill_type="solid", start_color="E2F0D9", end_color="E2F0D9"),
    "资质": PatternFill(fill_type="solid", start_color="E2F0D9", end_color="E2F0D9"),
    "热点资讯": PatternFill(fill_type="solid", start_color="FFF2CC", end_color="FFF2CC"),
}


@dataclass
class SourceConfig:
    id: str
    name: str
    level: str
    base_url: str
    allow_subdomains: bool
    seed_urls: list[str]
    enabled: bool = True


@dataclass
class SiteStrategy:
    extra_seed_urls: list[str] = field(default_factory=list)
    list_link_selectors: list[str] = field(default_factory=list)
    title_selectors: list[str] = field(default_factory=list)
    article_selectors: list[str] = field(default_factory=list)
    playwright_wait_for: str = ""
    prefer_playwright: bool = False
    url_variants: list[str] = field(default_factory=list)
    request_headers: dict[str, str] = field(default_factory=dict)
    allow_insecure_ssl: bool = False
    min_delay_sec: float = 0.0
    notes: str = ""


PLAYWRIGHT_DIRECT_NETWORK_ARGS = [
    "--no-proxy-server",
    "--disable-blink-features=AutomationControlled",
]

PLAYWRIGHT_STEALTH_INIT_SCRIPT = """
Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
Object.defineProperty(navigator, 'plugins', {get: () => [1, 2, 3, 4, 5]});
Object.defineProperty(navigator, 'languages', {get: () => ['zh-CN', 'zh', 'en-US', 'en']});
window.chrome = window.chrome || { runtime: {} };
"""

OFFICIAL_SOURCE_RETRY_STEPS = [
    "requests direct HTML",
    "browser headers + referer + redirect/encoding handling",
    "HTTPS certificate fallback + HTTP fallback",
    "pagination/list-rule expansion",
    "attachment download/parse when article points to files",
    "Sitemap/RSS discovery when columns fail",
    "site-specific API discovery before browser rendering",
    "site search/search-engine supplement for hidden or stale pages",
    "host-specific rules for long-term sources",
    "Playwright rendered extraction as the final runtime fallback",
]

OFFICIAL_SOURCE_DIRECT_NETWORK_RULE = (
    "Chinese government, laboratory, society, association, and similar institutional "
    "sources must use this machine's direct local network. Do not inherit HTTP(S)_PROXY "
    "from the environment and do not configure a browser proxy/VPN for these crawls."
)

DISABLED_SOURCE_HOSTS = frozenset(
    {
        "ccf.org.cn",
        "rsj.beijing.gov.cn",
    }
)


@dataclass
class ReportOptions:
    titles: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_REPORT_TITLES))
    subtitle: str = DEFAULT_REPORT_SUBTITLE
    template_path: str = str(DEFAULT_REPORT_TEMPLATE_PATH)


@dataclass
class WeChatAccountConfig:
    name: str
    scope: str
    priority: str
    enabled: bool = True
    keywords: list[str] = field(default_factory=list)

    def normalized_keywords(self) -> list[str]:
        return [keyword for keyword in (normalize_text(item) for item in self.keywords) if keyword]


@dataclass
class SourceRunStat:
    source_name: str
    source_type: str
    list_pages_scanned: int = 0
    candidate_links: int = 0
    successful_articles: int = 0
    success_strategies: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def estimate_source_workload(source: SourceConfig, site_strategies: dict[str, SiteStrategy] | None = None) -> int:
    strategy = resolve_site_strategy(source.base_url, site_strategies or {})
    extra_seed_count = len(strategy.extra_seed_urls) if strategy else 0
    workload = max(1, len(source.seed_urls) + extra_seed_count)
    if source.allow_subdomains:
        workload += 1
    if strategy and strategy.prefer_playwright:
        workload += 2
    return workload


def resolve_parallel_workers(requested_workers: int, source_count: int) -> int:
    if source_count <= 1:
        return 1
    if requested_workers and requested_workers > 0:
        return max(1, min(requested_workers, source_count))
    cpu_count = os.cpu_count() or 2
    auto_workers = max(1, min(cpu_count - 1, MAX_AUTO_PARALLEL_WORKERS))
    return max(1, min(auto_workers, source_count))


def partition_wechat_accounts(accounts: list[WeChatAccountConfig], bucket_count: int) -> list[list[WeChatAccountConfig]]:
    if bucket_count <= 1 or len(accounts) <= 1:
        return [list(accounts)] if accounts else []
    buckets: list[list[WeChatAccountConfig]] = [[] for _ in range(bucket_count)]
    for index, account in enumerate(accounts):
        buckets[index % bucket_count].append(account)
    return [bucket for bucket in buckets if bucket]


def partition_sequence_round_robin(items: Sequence[Any], bucket_count: int) -> list[list[Any]]:
    values = list(items)
    if bucket_count <= 1 or len(values) <= 1:
        return [values] if values else []
    buckets: list[list[Any]] = [[] for _ in range(min(bucket_count, len(values)))]
    for index, item in enumerate(values):
        buckets[index % len(buckets)].append(item)
    return [bucket for bucket in buckets if bucket]


def partition_sources_by_workload(
    sources: list[SourceConfig],
    worker_count: int,
    site_strategies: dict[str, SiteStrategy] | None = None,
) -> list[list[SourceConfig]]:
    if worker_count <= 1 or len(sources) <= 1:
        return [list(sources)] if sources else []

    buckets: list[tuple[list[SourceConfig], int]] = [([], 0) for _ in range(worker_count)]
    weighted_sources = sorted(
        sources,
        key=lambda source: (estimate_source_workload(source, site_strategies), source.name),
        reverse=True,
    )
    for source in weighted_sources:
        min_index = min(range(len(buckets)), key=lambda idx: (buckets[idx][1], len(buckets[idx][0]), idx))
        bucket_sources, bucket_weight = buckets[min_index]
        bucket_sources.append(source)
        buckets[min_index] = (
            bucket_sources,
            bucket_weight + estimate_source_workload(source, site_strategies),
        )
    return [bucket_sources for bucket_sources, _ in buckets if bucket_sources]


def merge_source_run_stats(source_run_stat_chunks: Iterable[dict[str, SourceRunStat]]) -> dict[str, SourceRunStat]:
    merged: dict[str, SourceRunStat] = {}
    for chunk in source_run_stat_chunks:
        for name, stat in chunk.items():
            current = merged.setdefault(
                name,
                SourceRunStat(source_name=stat.source_name, source_type=stat.source_type),
            )
            current.list_pages_scanned += stat.list_pages_scanned
            current.candidate_links += stat.candidate_links
            current.successful_articles += stat.successful_articles
            current.success_strategies = list(
                OrderedDict.fromkeys(current.success_strategies + stat.success_strategies)
            )
    return merged


def build_parallel_collection_plan(
    sources: list[SourceConfig],
    site_strategies: dict[str, SiteStrategy],
    requested_workers: int,
    wechat_accounts: list[WeChatAccountConfig] | None = None,
    include_external: bool = True,
    include_cases: bool = True,
) -> dict[str, Any]:
    enabled_accounts = [account for account in (wechat_accounts or []) if account.enabled]
    rough_task_bucket_count = max(1, len(sources) * 2 if sources else 1)
    if include_external:
        rough_task_bucket_count += 1
    if include_cases:
        rough_task_bucket_count += 1
    if enabled_accounts:
        rough_task_bucket_count += min(MAX_WECHAT_PARALLEL_TASKS, len(enabled_accounts))

    effective_workers = resolve_parallel_workers(requested_workers, rough_task_bucket_count)
    non_policy_slots = int(include_external) + int(include_cases) + min(MAX_WECHAT_PARALLEL_TASKS, len(enabled_accounts))
    policy_worker_budget = max(1, effective_workers - min(non_policy_slots, max(effective_workers - 1, 0)))
    policy_chunk_count = min(len(sources), policy_worker_budget) if sources else 0
    policy_chunks = partition_sources_by_workload(sources, policy_chunk_count or 1, site_strategies) if sources else []
    wechat_chunk_count = min(MAX_WECHAT_PARALLEL_TASKS, len(enabled_accounts), effective_workers) if enabled_accounts else 0
    wechat_chunks = partition_wechat_accounts(enabled_accounts, wechat_chunk_count or 1) if enabled_accounts else []

    task_kinds: list[str] = []
    task_kinds.extend(["policy_source_chunk"] * len(policy_chunks))
    task_kinds.extend(["policy_site_search_chunk"] * len(policy_chunks))
    if include_external:
        task_kinds.append("external_records")
    if include_cases:
        task_kinds.append("case_records")
    task_kinds.extend(["wechat_account_chunk"] * len(wechat_chunks))
    return {
        "effective_workers": effective_workers,
        "policy_chunks": policy_chunks,
        "wechat_chunks": wechat_chunks,
        "task_kinds": task_kinds,
        "include_external": include_external,
        "include_cases": include_cases,
    }


def dedupe_keyword_values(keywords: Iterable[str]) -> list[str]:
    deduped: list[str] = []
    seen: set[str] = set()
    for item in keywords:
        keyword = normalize_text(item)
        if not keyword or keyword in seen:
            continue
        seen.add(keyword)
        deduped.append(keyword)
    return deduped


def flatten_topic_rule_keywords() -> list[str]:
    return dedupe_keyword_values(keyword for keywords in TOPIC_RULES.values() for keyword in keywords)


def build_global_keyword_pool(wechat_accounts: list[WeChatAccountConfig] | None = None) -> list[str]:
    account_keywords = [
        keyword
        for account in (wechat_accounts or [])
        for keyword in account.normalized_keywords()
    ]
    return dedupe_keyword_values(
        list(POLICY_INTENT_KEYWORDS)
        + flatten_topic_rule_keywords()
        + list(FUNDING_CASE_KEYWORDS)
        + list(CASE_NEGATIVE_HINTS)
        + account_keywords
    )


def build_keyword_topic_groups(wechat_accounts: list[WeChatAccountConfig] | None = None) -> dict[str, list[str]]:
    policy_keywords = dedupe_keyword_values(list(POLICY_INTENT_KEYWORDS) + CATEGORY_RULES.get("项目管理政策", []))
    tech_keywords = flatten_topic_rule_keywords()
    case_keywords = dedupe_keyword_values(list(FUNDING_CASE_KEYWORDS) + list(CASE_NEGATIVE_HINTS))
    policy_tech_case_seen = set(policy_keywords + tech_keywords + case_keywords)
    supplemental_keywords = dedupe_keyword_values(
        keyword
        for account in (wechat_accounts or [])
        for keyword in account.normalized_keywords()
        if normalize_text(keyword) not in policy_tech_case_seen
    )
    return {
        "政策管理组": policy_keywords,
        "技术产业组": tech_keywords,
        "科研经费/案例组": case_keywords,
        "机构/区域/公众号补充组": supplemental_keywords,
    }


def quote_search_keyword(keyword: str) -> str:
    normalized = normalize_text(keyword)
    if not normalized:
        return ""
    if re.search(r"\s", normalized):
        return f"\"{normalized}\""
    return normalized


def build_keyword_clause(keywords: Iterable[str]) -> str:
    return " OR ".join(
        quoted for quoted in (quote_search_keyword(keyword) for keyword in dedupe_keyword_values(keywords)) if quoted
    )


def build_grouped_site_search_queries(
    source: SourceConfig,
    keyword_groups: dict[str, list[str]],
    engines: Sequence[str] = SEARCH_QUERY_ENGINES,
) -> list[dict[str, str]]:
    hostname = (urlparse(source.base_url).hostname or "").lower()
    if not hostname:
        return []
    queries: list[dict[str, str]] = []
    for group_name, keywords in keyword_groups.items():
        keyword_clause = build_keyword_clause(keywords)
        if not keyword_clause:
            continue
        for engine in engines:
            queries.append(
                {
                    "scope": "官网分组检索",
                    "source_name": source.name,
                    "keyword_group": group_name,
                    "engine": engine,
                    "channel": f"{engine}+OfficialWebsite+{group_name}",
                    "query": f"site:{hostname} ({keyword_clause})",
                }
            )
    return queries


def build_site_clause_from_urls(site_urls: Iterable[str]) -> str:
    clauses: list[str] = []
    for site_url in site_urls:
        hostname = (urlparse(normalize_text(site_url)).hostname or "").lower().strip()
        if not hostname:
            continue
        clauses.append(f"site:{hostname}")
    return " OR ".join(dedupe_keyword_values(clauses))


def iter_keyword_groups_in_order(
    keyword_groups: dict[str, list[str]],
    preferred_order: Sequence[str] | None = None,
) -> list[tuple[str, list[str]]]:
    ordered_names = list(preferred_order or [])
    ordered_names.extend(name for name in keyword_groups.keys() if name not in ordered_names)
    result: list[tuple[str, list[str]]] = []
    for group_name in ordered_names:
        keywords = dedupe_keyword_values(keyword_groups.get(group_name, []))
        if keywords:
            result.append((group_name, keywords))
    return result


def build_external_media_grouped_queries(
    keyword_groups: dict[str, list[str]],
    engines: Sequence[str] = SEARCH_QUERY_ENGINES,
) -> list[dict[str, str]]:
    queries: list[dict[str, str]] = []
    for media_group, site_clauses in EXTERNAL_MEDIA_GROUP_SITE_CLAUSES.items():
        site_clause = " OR ".join(dedupe_keyword_values(site_clauses))
        if not site_clause:
            continue
        for keyword_group, keywords in iter_keyword_groups_in_order(keyword_groups):
            keyword_clause = build_keyword_clause(keywords)
            if not keyword_clause:
                continue
            for engine in engines:
                queries.append(
                    {
                        "scope": "行业热点",
                        "media_group": media_group,
                        "keyword_group": keyword_group,
                        "engine": engine,
                        "channel": f"{engine}+{media_group}+{keyword_group}",
                        "query": f"{site_clause} ({keyword_clause})",
                    }
                )
    return queries


def build_case_official_grouped_queries(
    keyword_groups: dict[str, list[str]],
    engines: Sequence[str] = SEARCH_QUERY_ENGINES,
) -> list[dict[str, str]]:
    site_clause = build_site_clause_from_urls(site_url for _, site_url in CASE_OFFICIAL_SOURCE_SITES)
    if not site_clause:
        return []
    ordered_groups = iter_keyword_groups_in_order(
        keyword_groups,
        preferred_order=("科研经费/案例组", "政策管理组", "技术产业组", "机构/区域/公众号补充组"),
    )
    queries: list[dict[str, str]] = []
    for keyword_group, keywords in ordered_groups:
        keyword_clause = build_keyword_clause(keywords)
        if not keyword_clause:
            continue
        for engine in engines:
            queries.append(
                {
                    "scope": "案例信息",
                    "keyword_group": keyword_group,
                    "engine": engine,
                    "channel": f"{engine}+OfficialCaseSources+{keyword_group}",
                    "query": f"{site_clause} ({keyword_clause})",
                }
            )
    return queries


def build_competitor_grouped_query_tasks(
    keyword_groups: dict[str, list[str]],
    competitor_aliases: dict[str, list[str]] | None = None,
) -> list[dict[str, Any]]:
    aliases_map = competitor_aliases or COMPETITOR_ALIASES
    tasks: list[dict[str, Any]] = []
    for competitor, aliases in aliases_map.items():
        deduped_aliases = dedupe_keyword_values(aliases)
        if not deduped_aliases:
            continue
        for scope, scope_config in COMPETITOR_SCOPE_QUERIES.items():
            ordered_groups = iter_keyword_groups_in_order(
                keyword_groups,
                preferred_order=COMPETITOR_SCOPE_KEYWORD_GROUP_ORDER.get(scope, tuple(keyword_groups.keys())),
            )
            group_limit = max(1, COMPETITOR_SCOPE_KEYWORD_GROUP_LIMITS.get(scope, len(ordered_groups)))
            ordered_groups = ordered_groups[:group_limit]
            for keyword_group, keywords in ordered_groups:
                keyword_clause = build_keyword_clause(keywords)
                if not keyword_clause:
                    continue
                query_url, engine = build_scope_search_url(deduped_aliases, scope, keyword_clause=keyword_clause)
                tasks.append(
                    {
                        "competitor": competitor,
                        "aliases": deduped_aliases,
                        "scope": scope,
                        "keyword_group": keyword_group,
                        "keyword_clause": keyword_clause,
                        "engine": engine,
                        "channel": normalize_text(scope_config.get("channel", "")) or f"Playwright+{scope}",
                        "query_url": query_url,
                    }
                )
    return tasks


def filter_query_configs_by_enabled_engines(
    query_configs: Sequence[dict[str, str]],
    allowed_engines: Sequence[str] = SEARCH_QUERY_ENGINES,
) -> list[dict[str, str]]:
    allowed = {normalize_text(engine) for engine in allowed_engines if normalize_text(engine)}
    filtered: list[dict[str, str]] = []
    for config in query_configs:
        engine = normalize_text(config.get("engine", ""))
        if allowed and engine and engine not in allowed:
            continue
        filtered.append(dict(config))
    return filtered


INDUSTRY_HOTSPOT_HINTS = [
    "英伟达",
    "NVIDIA",
    "Microsoft",
    "微软",
    "Intel",
    "英特尔",
    "AMD",
    "HPE",
    "惠普",
    "Dell",
    "戴尔",
    "Supermicro",
    "超微",
    "华为",
    "阿里云",
    "百度",
    "腾讯",
    "字节跳动",
    "商汤",
    "智谱",
    "百川智能",
    "MiniMax",
    "OpenAI",
    "高校",
    "研究团队",
    "发布",
    "推出",
    "战略",
    "大模型",
    "算力",
    "服务器",
    "芯片",
    "自动驾驶",
    "智能驾驶",
    "汽车芯片",
    "车规芯片",
    "具身智能",
    "机器人散热",
]

INDUSTRY_HOTSPOT_CORE_KEYWORDS = [
    "server",
    "服务器",
    "data center",
    "数据中心",
    "gpu",
    "cpu",
    "芯片",
    "半导体",
    "集成电路",
    "storage",
    "存储",
    "cooling",
    "散热",
    "cloud",
    "云计算",
    "telecom",
    "通信",
    "5.5g",
    "cpo",
    "大模型",
    "ai",
    "人工智能",
    "robot",
    "机器人",
    "具身智能",
    "人形机器人",
    "robotics",
    "autonomous driving",
    "自动驾驶",
    "智能驾驶",
    "汽车芯片",
    "车规芯片",
    "机器人散热",
    "机器人热管理",
    "mlperf",
    "inference",
    "harmonyos",
]

INDUSTRY_HOTSPOT_ACTION_HINTS = [
    "发布",
    "推出",
    "上线",
    "开源",
    "launch",
    "launches",
    "launching",
    "release",
    "released",
    "unveil",
    "unveils",
    "announce",
    "announced",
    "roadmap",
    "strategy",
    "合作",
    "invest",
    "投资",
    "breakthrough",
    "research",
    "成果",
]

INDUSTRY_HOTSPOT_PAGE_BLOCKLIST = [
    "facts about",
    "privacy choices",
    "opt-out",
    "your cart",
    "your carts",
    "/cart",
    "shopping cart",
]

INDUSTRY_HOTSPOT_OFFTOPIC_BLOCKLIST = [
    "gunman",
    "shooting",
    "crime",
    "murder",
    "attorney general",
    "lawsuit",
    "起诉",
    "枪击",
    "犯罪",
    "刑事",
    "午评",
    "收评",
    "a股",
    "港股",
    "创业板",
    "涨停",
    "跌停",
    "股价",
    "股市",
    "行情",
    "主线",
]

INDUSTRY_HOTSPOT_LOW_VALUE_PUBLIC_EVENT_STRONG_HINTS = [
    "免费报名",
    "带孩子",
    "亲子",
    "六一",
    "儿童节",
    "魔法世界",
    "科学实验秀",
    "科学秀",
    "科普体验",
    "公众科普",
    "科普活动",
    "活动报名",
    "预约报名",
    "报名参观",
    "文化节",
    "樱桃文化节",
    "高考期间",
    "考试禁用",
]

INDUSTRY_HOTSPOT_LOW_VALUE_PUBLIC_EVENT_AUDIENCE_HINTS = [
    "孩子",
    "儿童",
    "亲子",
    "家庭",
    "市民",
    "公众",
    "游客",
    "考生",
]

INDUSTRY_HOTSPOT_LOW_VALUE_PUBLIC_EVENT_ACTIVITY_HINTS = [
    "报名",
    "预约",
    "参观",
    "体验",
    "科普",
    "游园",
    "打卡",
    "展览",
    "讲解",
    "研学",
    "文化节",
    "考试",
]

RELATED_CONTENT_MARKERS = [
    "相关阅读",
    "相关文章",
    "相关报道",
    "推荐阅读",
    "延伸阅读",
    "热门文章",
    "一财最热",
    "猜你喜欢",
]

CASE_NEGATIVE_HINTS = [
    "处罚",
    "通报",
    "违规",
    "问责",
    "失信",
    "骗补",
    "套取",
    "追回",
    "撤销",
    "取消资格",
    "负面清单",
    "警示",
    "科研经费",
    "经费管理",
    "资金使用",
    "处理决定",
    "案件通报",
    "问责",
    "追回",
]

CASE_POSITIVE_HINTS = [
    "案例",
    "示范",
    "典型",
    "优秀",
    "标杆",
    "最佳实践",
    "经验做法",
    "先进经验",
]

POSITIVE_CASE_LIST_PUBLICITY_HINTS = [
    "名单公布",
    "名单公示",
    "名单发布",
    "企业名单",
    "入选名单",
    "入围名单",
    "案例名单",
    "上榜",
]

POSITIVE_CASE_PUBLICITY_CONTEXT_HINTS = [
    "示范园区",
    "示范基地",
    "示范企业",
    "试点示范",
    "示范应用",
    "优秀案例",
    "典型案例",
    "最佳实践",
    "标杆",
    "经验做法",
    "先进经验",
]

FUNDING_CASE_KEYWORDS = [
    "套取科研经费",
    "违规使用科研经费",
    "科研经费",
    "经费管理",
    "资金使用",
    "处理决定",
    "案件通报",
    "问责",
    "追回",
]

RESEARCH_INTEGRITY_THEME_HINTS = [
    "科研诚信",
    "学术不端",
    "科研不端",
    "作风学风",
]

RESEARCH_INTEGRITY_CASE_CONTEXT_HINTS = [
    "警示教育",
    "案例解读",
    "典型问题",
    "以案为戒",
    "警示视频",
    "惩戒后果",
    "底线",
    "红线",
]

RESEARCH_INTEGRITY_MISCONDUCT_HINTS = [
    "抄袭剽窃",
    "重复申请",
    "伪造篡改",
    "违规使用第三方服务",
    "申报虚假信息",
    "代写代投",
    "数据造假",
    "盗用实验数据",
    "拼凑科研成果",
]


@dataclass
class PolicyItem:
    source_id: str
    source_name: str
    source_level: str
    title: str
    url: str
    publish_date: date | None
    category: str
    action: str
    topics: list[str]
    deadline: date | None
    deadline_text: str
    apply_time: str
    department: str
    program_name: str
    requirement_summary: str
    analysis_summary: str
    body_excerpt: str
    policy_signal: int
    relevance_score: int
    body_text: str = ""
    publish_at: datetime | None = None
    review_status: str = "待审核"
    review_confidence: float | None = None
    review_reason: str = ""
    strategy_used: list[str] = field(default_factory=list)
    repair_attempts: int = 0
    repair_result: str = ""
    report_key_point: str = ""
    report_summary: str = ""
    report_link_verified: bool = False

    def to_dict(self) -> dict:
        row = asdict(self)
        row["publish_date"] = self.publish_date.isoformat() if self.publish_date else None
        row["deadline"] = self.deadline.isoformat() if self.deadline else None
        row["publish_at"] = self.publish_at.isoformat() if self.publish_at else None
        return row


@dataclass
class CrawlFailure:
    source_type: str
    source_name: str
    stage: str
    url: str
    error: str
    retry_count: int
    occurred_at: str
    before_strategy: str = ""
    adjustment_strategy: str = ""
    adjustment_success: str = "未处理"
    adjustment_detail: str = ""
    adjustment_title: str = ""
    adjustment_url: str = ""
    adjustment_excerpt: str = ""
    failure_attribution: str = ""
    repair_attempts: int = 0
    from_previous_failure_replay: str = "否"

    def to_dict(self) -> dict:
        return asdict(self)


@dataclass
class ExternalRecord:
    record_type: str  # 热点资讯 / 竞对技术进展
    category: str
    action: str
    source_name: str
    title: str
    url: str
    publish_date: date | None
    summary: str
    topics: list[str]
    competitor: str
    channel: str
    source_scope: str
    publish_at: datetime | None = None
    review_status: str = "待审核"
    review_confidence: float | None = None
    review_reason: str = ""
    strategy_used: list[str] = field(default_factory=list)
    repair_attempts: int = 0
    repair_result: str = ""
    content_excerpt: str = ""
    content_text: str = ""
    source_priority: str = "other_media"
    report_key_point: str = ""
    report_summary: str = ""
    report_link_verified: bool = False

    def to_dict(self) -> dict:
        row = asdict(self)
        row["publish_date"] = self.publish_date.isoformat() if self.publish_date else None
        row["publish_at"] = self.publish_at.isoformat() if self.publish_at else None
        return row


class PolicyCrawlerAgent:
    def __init__(
        self,
        sources: list[SourceConfig],
        max_list_pages_per_source: int = 8,
        max_articles_per_source: int = 80,
        timeout_sec: int = 15,
        max_retries: int = 2,
        sleep_sec: float = 0.2,
        site_strategies: dict[str, SiteStrategy] | None = None,
        cookie_dir: Path | None = None,
        disable_playwright: bool = False,
    ) -> None:
        self.sources = sources
        self.max_list_pages_per_source = max_list_pages_per_source
        self.max_articles_per_source = max_articles_per_source
        self.timeout_sec = timeout_sec
        self.max_retries = max_retries
        self.sleep_sec = sleep_sec
        self.site_strategies = site_strategies or {}
        self.cookie_dir = cookie_dir
        self.disable_playwright = disable_playwright
        self.session = self._build_session()
        self.stats = Counter()
        self.failures: list[CrawlFailure] = []
        self.source_run_stats: dict[str, SourceRunStat] = {}

    def _build_session(self) -> Session:
        return build_direct_requests_session()

    def _get_source_run_stat(self, source: SourceConfig) -> SourceRunStat:
        return self.source_run_stats.setdefault(
            source.name,
            SourceRunStat(source_name=source.name, source_type=source.level or "政策来源"),
        )

    def _extract_list_page_links(
        self,
        source: SourceConfig,
        page_url: str,
        html: str,
        source_strategy: SiteStrategy | None,
    ) -> tuple[list[tuple[str, str]], list[tuple[str, str]], set[str]]:
        candidate_source_links = extract_links(
            html,
            page_url,
            extra_selectors=source_strategy.list_link_selectors if source_strategy else None,
        )
        links = extract_links(html, page_url)
        curated_candidate_urls = {
            normalize_url(link)
            for link, _ in candidate_source_links
        } if source_strategy and source_strategy.list_link_selectors else set()
        return candidate_source_links, links, curated_candidate_urls

    def _has_accepted_candidate_link(
        self,
        source: SourceConfig,
        page_url: str,
        candidate_source_links: list[tuple[str, str]],
        links: list[tuple[str, str]],
        curated_candidate_urls: set[str],
    ) -> bool:
        normalized_page = normalize_url(page_url)
        for link, anchor_text in candidate_source_links or links:
            if not is_same_site(link, source.base_url, source.allow_subdomains):
                continue
            if link == normalized_page:
                continue
            if not is_candidate_policy_link(link, anchor_text):
                continue
            if is_blocked_policy_candidate(link, anchor_text):
                continue
            if is_probable_list_url(link) and normalize_url(link) not in curated_candidate_urls:
                continue
            return True
        return False

    def crawl(self) -> list[PolicyItem]:
        collected: list[PolicyItem] = []
        for source in self.sources:
            LOGGER.info("开始抓取：%s", source.name)
            source_items = self._crawl_source(source)
            collected.extend(source_items)
            LOGGER.info("完成：%s，提取 %d 条", source.name, len(source_items))
        deduped = dedupe_items(collected)
        self.stats["kept_after_dedup"] = len(deduped)
        return deduped

    def _crawl_source(self, source: SourceConfig) -> list[PolicyItem]:
        source_run_stat = self._get_source_run_stat(source)
        api_items = self._crawl_source_via_site_api(source, source_run_stat)
        if api_items is not None:
            return api_items
        source_strategy = resolve_site_strategy(source.base_url, self.site_strategies)
        strategy_seed_urls = source_strategy.extra_seed_urls if source_strategy else []
        seed_urls = list(OrderedDict.fromkeys(strategy_seed_urls + source.seed_urls))
        queue = deque((seed, 0) for seed in seed_urls)
        seen_list_pages: set[str] = set()
        candidate_links: OrderedDict[str, str] = OrderedDict()

        while queue and len(seen_list_pages) < self.max_list_pages_per_source:
            page_url, depth = queue.popleft()
            normalized_page = normalize_url(page_url)
            if normalized_page in seen_list_pages:
                continue
            seen_list_pages.add(normalized_page)

            html = self._fetch_html(page_url, source.name, "list_page")
            if not html:
                last_failure = self.failures[-1] if self.failures else None
                if (
                    last_failure
                    and last_failure.source_name == source.name
                    and last_failure.stage == "list_page"
                    and normalize_url(last_failure.url) == normalized_page
                    and determine_failure_repair_policy(last_failure)["action"] == "cooldown"
                ):
                    self.stats["source_cooldowns"] += 1
                    break
                continue
            source_run_stat.list_pages_scanned += 1

            candidate_source_links, links, curated_candidate_urls = self._extract_list_page_links(
                source,
                page_url,
                html,
                source_strategy,
            )
            if (
                not self.disable_playwright
                and not self._has_accepted_candidate_link(
                    source,
                    page_url,
                    candidate_source_links,
                    links,
                    curated_candidate_urls,
                )
            ):
                playwright_html = self._fetch_html_with_playwright(
                    page_url,
                    source_strategy,
                    stage="list_page_empty_candidates",
                )
                if playwright_html:
                    (
                        playwright_candidate_source_links,
                        playwright_links,
                        playwright_curated_candidate_urls,
                    ) = self._extract_list_page_links(source, page_url, playwright_html, source_strategy)
                    if (
                        self._has_accepted_candidate_link(
                            source,
                            page_url,
                            playwright_candidate_source_links,
                            playwright_links,
                            playwright_curated_candidate_urls,
                        )
                        or len(playwright_links) > len(links)
                    ):
                        candidate_source_links = playwright_candidate_source_links
                        links = playwright_links
                        curated_candidate_urls = playwright_curated_candidate_urls
                        self.stats["list_page_playwright_empty_candidate_fallback_ok"] += 1
            self.stats["list_links_seen"] += len(links)

            for link, anchor_text in candidate_source_links or links:
                if not is_same_site(link, source.base_url, source.allow_subdomains):
                    continue
                if link == normalized_page:
                    continue

                if is_candidate_policy_link(link, anchor_text):
                    if is_blocked_policy_candidate(link, anchor_text):
                        self.stats["candidate_links_skipped_blocked"] += 1
                        continue
                    if is_probable_list_url(link) and normalize_url(link) not in curated_candidate_urls:
                        self.stats["candidate_links_skipped_listing"] += 1
                    else:
                        candidate_links.setdefault(link, anchor_text)

            for link, anchor_text in links:
                if not is_same_site(link, source.base_url, source.allow_subdomains):
                    continue
                if link == normalized_page:
                    continue
                if depth < 1 and is_list_page_link(link, anchor_text):
                    queue.append((link, depth + 1))

            time.sleep(max(self.sleep_sec, source_strategy.min_delay_sec if source_strategy else 0.0))

        self.stats["candidate_links"] += len(candidate_links)
        selected_links = list(candidate_links.items())[: self.max_articles_per_source]
        self.stats["candidate_links_selected"] += len(selected_links)
        source_run_stat.candidate_links += len(selected_links)

        items: list[PolicyItem] = []
        for article_url, anchor_text in selected_links:
            if is_medical_health_policy_text(anchor_text, article_url):
                continue
            item = self._parse_article(source, article_url, anchor_text)
            if item:
                items.append(item)
            time.sleep(max(self.sleep_sec, source_strategy.min_delay_sec if source_strategy else 0.0))

        self.stats["parsed_items"] += len(items)
        source_run_stat.successful_articles += len(items)
        source_run_stat.success_strategies = list(
            OrderedDict.fromkeys(
                source_run_stat.success_strategies + [step for item in items for step in item.strategy_used]
            )
        )
        return items

    def _crawl_source_via_site_api(
        self,
        source: SourceConfig,
        source_run_stat: SourceRunStat,
    ) -> list[PolicyItem] | None:
        if source.id != "js_gxt":
            return None

        api_url = "https://szgx.gxt.jiangsu.gov.cn/espPortalApi/espPortal/policy/pageList"
        headers = build_browser_headers("https://szgx.gxt.jiangsu.gov.cn/esp/")
        headers.update(
            {
                "Accept": "application/json",
                "Content-Type": "application/json;charset=UTF-8",
                "Referer": "https://szgx.gxt.jiangsu.gov.cn/esp/",
                "X-Requested-With": "XMLHttpRequest",
            }
        )
        payload = {
            "pageNum": 1,
            "pageSize": max(20, min(self.max_articles_per_source * 3, 100)),
            "msgType": 1,
            "state": 2,
            "sortFeild": "2",
            "policyKey": "工业和信息化",
        }
        try:
            response = self.session.post(
                api_url,
                timeout=self.timeout_sec,
                headers=headers,
                json=payload,
            )
            response.raise_for_status()
            response_payload = response.json()
        except (requests.RequestException, ValueError):
            return None

        if response_payload.get("code") != 200:
            return None
        rows = (((response_payload.get("data") or {}).get("records")) or []) if isinstance(response_payload.get("data"), dict) else []
        filtered_rows = [row for row in rows if self._is_js_gxt_policy_row(row)]
        if not filtered_rows:
            return None

        source_run_stat.list_pages_scanned += 1
        self.stats["candidate_links"] += len(filtered_rows)
        selected_rows = filtered_rows[: self.max_articles_per_source]
        self.stats["candidate_links_selected"] += len(selected_rows)
        source_run_stat.candidate_links += len(selected_rows)

        items: list[PolicyItem] = []
        for row in selected_rows:
            item = self._build_policy_item_from_js_gxt_row(source, row)
            if item:
                items.append(item)

        if not items:
            return None

        self.stats["parsed_items"] += len(items)
        source_run_stat.successful_articles += len(items)
        source_run_stat.success_strategies = list(
            OrderedDict.fromkeys(source_run_stat.success_strategies + ["站点专用政策API"])
        )
        return items

    def _is_js_gxt_policy_row(self, row: dict[str, Any]) -> bool:
        title = normalize_text(str(row.get("msgTitle") or ""))
        publish_unit = normalize_text(str(row.get("publishUnit") or ""))
        if not title:
            return False
        if any(keyword in title for keyword in ["图解", "摘要", "招聘", "面试", "入围", "事业单位"]):
            return False
        if not any(keyword in title for keyword in ["通知", "公告", "公示", "意见", "办法", "方案", "要点", "申报", "认定"]):
            return False
        return publish_unit == "江苏省工业和信息化厅" or "省工业和信息化厅" in title

    def _build_policy_item_from_js_gxt_row(
        self,
        source: SourceConfig,
        row: dict[str, Any],
    ) -> PolicyItem | None:
        title = normalize_text(str(row.get("msgTitle") or ""))
        if not title:
            return None

        raw_html = html_lib.unescape(str(row.get("msgContent") or ""))
        soup = BeautifulSoup(raw_html or f"<div>{title}</div>", "html.parser")
        body = extract_main_text(soup)
        if len(body) < 60:
            body = normalize_text(soup.get_text(" ", strip=True))
        if len(body) < 60 or is_medical_health_policy_text(title, body):
            return None

        publish_text = normalize_text(str(row.get("publishTime") or row.get("msgPublishTime") or ""))
        publish_date = extract_date_from_text(publish_text) or extract_date_from_text(body)
        publish_unit = normalize_text(str(row.get("publishUnit") or "")) or source.name
        info_id = normalize_text(str(row.get("id") or ""))
        resolved_url = (
            f"https://szgx.gxt.jiangsu.gov.cn/espPortalApi/espPortal/policy/info/{info_id}"
            if info_id
            else source.base_url
        )
        if is_blocked_policy_article(resolved_url, title, body):
            self.stats["article_skipped_blocked"] += 1
            return None

        category = classify_category(title, body)
        action = classify_action(title, body)
        topics = classify_topics(title, body)
        deadline, deadline_text = extract_deadline_info(title, body)
        apply_time = extract_apply_time(title, body, publish_date)
        program_name = extract_program_name(title, body)
        requirement_summary = extract_requirement_summary(body)
        policy_signal = count_hits(f"{title}\n{body}", POLICY_INTENT_KEYWORDS)
        relevance_score = compute_relevance_score(policy_signal, topics)
        analysis_summary = build_analysis_summary(
            source_name=source.name,
            category=category,
            action=action,
            topics=topics,
            program_name=program_name,
            apply_time=apply_time,
            deadline_text=deadline_text,
            requirement_summary=requirement_summary,
        )

        return PolicyItem(
            source_id=source.id,
            source_name=source.name,
            source_level=source.level,
            title=title,
            url=resolved_url,
            publish_date=publish_date,
            category=category,
            action=action,
            topics=topics,
            deadline=deadline,
            deadline_text=deadline_text,
            apply_time=apply_time,
            department=publish_unit,
            program_name=program_name,
            requirement_summary=requirement_summary,
            analysis_summary=analysis_summary,
            body_excerpt=body[:220],
            policy_signal=policy_signal,
            relevance_score=relevance_score,
            body_text=body[:4000],
            publish_at=None,
            strategy_used=["Requests直连", "站点专用政策API"],
            repair_result="未修复",
            report_link_verified=False,
        )

    def _record_failure(
        self,
        source_name: str,
        stage: str,
        url: str,
        error: str,
        retry_count: int,
        source_type: str = "政策抓取",
        before_strategy: str | None = None,
    ) -> None:
        self.failures.append(
            CrawlFailure(
                source_type=source_type,
                source_name=source_name,
                stage=stage,
                url=url,
                error=error[:300],
                retry_count=retry_count,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy=before_strategy or default_before_strategy(stage),
                failure_attribution=infer_failure_attribution(stage, error),
                from_previous_failure_replay="否",
            )
        )

    def _fetch_html_with_playwright(
        self,
        url: str,
        strategy: SiteStrategy | None,
        stage: str,
    ) -> str | None:
        del stage
        html = fetch_html_with_playwright_once(
            url,
            wait_for=strategy.playwright_wait_for if strategy else "",
            cookie_dir=self.cookie_dir,
            timeout_ms=max(15000, self.timeout_sec * 1000 * 2),
        )
        if html:
            self.stats["fetch_playwright_ok"] += 1
        return html

    def _fetch_html(self, url: str, source_name: str, stage: str) -> str | None:
        strategy = resolve_site_strategy(url, self.site_strategies)
        attempt_urls = [url]
        if url.lower().startswith("https://"):
            attempt_urls.append(f"http://{url[8:]}")
        if strategy:
            for variant in strategy.url_variants:
                resolved_variant = normalize_text(variant.format(url=url))
                if resolved_variant and resolved_variant not in attempt_urls:
                    attempt_urls.append(resolved_variant)

        last_error = "unknown error"
        for candidate_url in attempt_urls:
            verify_options = [True, False]
            for verify_ssl in list(OrderedDict.fromkeys(verify_options)):
                for attempt in range(1, self.max_retries + 2):
                    try:
                        extra_headers = build_browser_headers(candidate_url)
                        if strategy:
                            extra_headers.update(strategy.request_headers)
                        if "Referer" not in extra_headers or not normalize_text(extra_headers.get("Referer", "")):
                            extra_headers["Referer"] = f"{urlparse(candidate_url).scheme}://{urlparse(candidate_url).netloc}/"
                        response = self.session.get(
                            candidate_url,
                            timeout=self.timeout_sec,
                            headers=extra_headers or None,
                            verify=verify_ssl,
                        )
                        if response.status_code >= 400:
                            last_error = f"http status {response.status_code}"
                            self.stats["fetch_http_error"] += 1
                            if attempt < self.max_retries + 1:
                                LOGGER.debug("抓取失败(%s) 第 %d 次: %s", candidate_url, attempt, last_error)
                                time.sleep(max(self.sleep_sec, strategy.min_delay_sec if strategy else 0.0) + 0.4 * attempt)
                                continue
                            break
                        if not is_html_response(response):
                            self.stats["fetch_skipped_non_html"] += 1
                            last_error = f"non-html response: {(response.headers.get('Content-Type') or 'unknown')}"
                            break

                        if response.encoding in (None, "ISO-8859-1"):
                            response.encoding = response.apparent_encoding or "utf-8"

                        self.stats["fetch_ok"] += 1
                        if candidate_url != url and candidate_url.startswith("http://"):
                            self.stats["fetch_http_fallback_ok"] += 1
                        if not verify_ssl:
                            self.stats["fetch_insecure_ssl_ok"] += 1
                        return response.text
                    except requests.RequestException as exc:
                        self.stats["fetch_failed"] += 1
                        last_error = str(exc)
                        LOGGER.debug("抓取失败(%s) 第 %d 次: %s", candidate_url, attempt, exc)
                        if attempt <= self.max_retries:
                            time.sleep(max(self.sleep_sec, strategy.min_delay_sec if strategy else 0.0) + 0.6 * attempt)

        if not self.disable_playwright:
            for candidate_url in attempt_urls:
                html = self._fetch_html_with_playwright(candidate_url, strategy, stage)
                if html:
                    return html

        self._record_failure(
            source_name=source_name,
            stage=stage,
            url=url,
            error=last_error,
            retry_count=self.max_retries,
        )
        return None

    def _search_article_fallback(
        self,
        source: SourceConfig,
        anchor_text: str,
    ) -> tuple[str, str, list[str]] | None:
        hostname = urlparse(source.base_url).hostname or ""
        normalized_anchor = normalize_text(anchor_text)
        if not hostname or not normalized_anchor:
            return None

        queries = list(
            OrderedDict.fromkeys(
                [
                    f'site:{hostname} "{normalized_anchor}"',
                    f'site:{hostname} "{normalized_anchor}" "{source.name}"',
                    f'site:{hostname} {normalized_anchor}',
                    f'site:{hostname} "{normalized_anchor}" 申报 OR 通知 OR 公示',
                    f'site:{hostname} "{normalized_anchor}" 项目 OR 奖励 OR 平台 OR 资质',
                ]
            )
        )
        for query_text in queries:
            query_url = f"https://www.bing.com/search?q={requests.utils.quote(query_text)}"
            results = fetch_search_results_with_requests(query_url, 5)
            if not results and not self.disable_playwright:
                html = fetch_html_with_playwright_once(query_url, cookie_dir=self.cookie_dir)
                if html:
                    results = parse_search_results_from_html(query_url, html, 5)
            for _, link, _, _ in results:
                if not is_same_site(link, source.base_url, source.allow_subdomains):
                    continue
                if is_probable_list_url(link):
                    continue
                html = self._fetch_html(link, source.name, "article_page_fallback")
                if html:
                    return link, html, ["搜索引擎兜底详情页"]
        return None

    def _parse_article(self, source: SourceConfig, url: str, anchor_text: str = "") -> PolicyItem | None:
        strategy = resolve_site_strategy(url, self.site_strategies) or resolve_site_strategy(source.base_url, self.site_strategies)
        strategy_used: list[str] = [
            "requests直连HTML",
            "浏览器请求头/Referer/跳转编码处理",
            "HTTPS证书兜底/HTTP回退",
            "Playwright最终渲染兜底",
        ]
        html = self._fetch_html(url, source.name, "article_page")
        resolved_url = url
        if not html:
            fallback_result = self._search_article_fallback(source, anchor_text)
            if not fallback_result:
                return None
            resolved_url, html, extra_steps = fallback_result
            strategy_used.extend(extra_steps)

        soup = BeautifulSoup(html, "html.parser")
        title = extract_title(soup, extra_selectors=strategy.title_selectors if strategy else None)
        if not title:
            if is_probable_list_url(resolved_url):
                self.stats["article_skipped_missing_title_listing"] += 1
                return None
            self._record_failure(source.name, "parse_title", resolved_url, "missing title", 0)
            return None
        if is_probable_listing_page(resolved_url, title):
            self.stats["article_skipped_listing"] += 1
            return None

        publish_at = extract_publish_datetime(soup, resolved_url, html)
        publish_date = publish_at.date() if publish_at else extract_publish_date(soup, resolved_url, html)
        body = extract_main_text(soup, extra_selectors=strategy.article_selectors if strategy else None)
        if len(body) < 60:
            body = normalize_text(soup.get_text(" ", strip=True))

        if len(body) < 60 and not self.disable_playwright:
            playwright_html = fetch_html_with_playwright_once(
                resolved_url,
                wait_for=strategy.playwright_wait_for if strategy else "",
                cookie_dir=self.cookie_dir,
                timeout_ms=max(15000, self.timeout_sec * 1000 * 2),
            )
            if playwright_html:
                strategy_used.append("Playwright正文重抓")
                soup = BeautifulSoup(playwright_html, "html.parser")
                title = extract_title(soup, extra_selectors=strategy.title_selectors if strategy else None) or title
                body = extract_main_text(soup, extra_selectors=strategy.article_selectors if strategy else None)
                if len(body) < 60:
                    body = normalize_text(soup.get_text(" ", strip=True))
            if len(body) < 60:
                self._record_failure(source.name, "parse_body", resolved_url, "body too short", 0)
                return None

        if is_blocked_policy_article(resolved_url, title, body):
            self.stats["article_skipped_blocked"] += 1
            return None
        if is_medical_health_policy_text(title, body):
            return None

        category = classify_category(title, body)
        action = classify_action(title, body)
        topics = classify_topics(title, body)
        deadline, deadline_text = extract_deadline_info(title, body)
        apply_time = extract_apply_time(title, body, publish_date)
        program_name = extract_program_name(title, body)
        requirement_summary = extract_requirement_summary(body)
        policy_signal = count_hits(f"{title}\n{body}", POLICY_INTENT_KEYWORDS)
        relevance_score = compute_relevance_score(policy_signal, topics)
        analysis_summary = build_analysis_summary(
            source_name=source.name,
            category=category,
            action=action,
            topics=topics,
            program_name=program_name,
            apply_time=apply_time,
            deadline_text=deadline_text,
            requirement_summary=requirement_summary,
        )

        return PolicyItem(
            source_id=source.id,
            source_name=source.name,
            source_level=source.level,
            title=title,
            url=resolved_url,
            publish_date=publish_date,
            category=category,
            action=action,
            topics=topics,
            deadline=deadline,
            deadline_text=deadline_text,
            apply_time=apply_time,
            department=source.name,
            program_name=program_name,
            requirement_summary=requirement_summary,
            analysis_summary=analysis_summary,
            body_excerpt=body[:220],
            policy_signal=policy_signal,
            relevance_score=relevance_score,
            body_text=body[:4000],
            publish_at=publish_at,
            strategy_used=list(OrderedDict.fromkeys(strategy_used + (["站点专用选择器"] if strategy and strategy.article_selectors else []))),
            repair_result="未修复",
            report_link_verified=is_specific_report_url(resolved_url, title),
        )


def is_html_response(response: Response) -> bool:
    content_type = (response.headers.get("Content-Type") or "").lower()
    if not content_type:
        return True
    return "text/html" in content_type or "application/xhtml+xml" in content_type


def load_sources(path: Path) -> list[SourceConfig]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    sources: list[SourceConfig] = []
    for entry in payload if isinstance(payload, list) else []:
        source_id = normalize_text(entry.get("id", ""))
        name = normalize_text(entry.get("name", ""))
        level = normalize_text(entry.get("level", ""))
        base_url = normalize_text(entry.get("base_url", ""))
        seed_urls = [normalize_text(item) for item in entry.get("seed_urls", []) if normalize_text(item)]
        allow_subdomains = bool(entry.get("allow_subdomains", False))
        enabled = bool(entry.get("enabled", True))
        if not enabled:
            continue
        if is_disabled_source_url(base_url):
            continue
        if not source_id or not name or not level or not base_url:
            continue
        sources.append(
            SourceConfig(
                id=source_id,
                name=name,
                level=level,
                base_url=base_url,
                allow_subdomains=allow_subdomains,
                seed_urls=seed_urls or [base_url],
                enabled=True,
            )
        )
    return sources


def load_wechat_accounts(path: Path | None) -> list[WeChatAccountConfig]:
    if not path or not path.exists():
        return []
    payload = json.loads(path.read_text(encoding="utf-8"))
    accounts: list[WeChatAccountConfig] = []
    for entry in payload if isinstance(payload, list) else []:
        name = normalize_text(entry.get("name", ""))
        scope = normalize_text(entry.get("scope", ""))
        priority = normalize_text(entry.get("priority", ""))
        enabled = bool(entry.get("enabled", True))
        keywords = [normalize_text(item) for item in entry.get("keywords", []) if normalize_text(item)]
        if not name or scope not in WECHAT_ALLOWED_SCOPES or priority not in WECHAT_ALLOWED_PRIORITIES:
            continue
        if not enabled:
            continue
        accounts.append(
            WeChatAccountConfig(
                name=name,
                scope=scope,
                priority=priority,
                enabled=True,
                keywords=keywords,
            )
        )
    return accounts


def crawl_policy_sources_worker(
    sources: list[SourceConfig],
    max_list_pages_per_source: int,
    max_articles_per_source: int,
    timeout_sec: int,
    site_strategies: dict[str, SiteStrategy],
    cookie_dir_str: str | None,
    disable_playwright: bool,
) -> dict[str, Any]:
    crawler = PolicyCrawlerAgent(
        sources=sources,
        max_list_pages_per_source=max_list_pages_per_source,
        max_articles_per_source=max_articles_per_source,
        timeout_sec=timeout_sec,
        site_strategies=site_strategies,
        cookie_dir=Path(cookie_dir_str) if cookie_dir_str else None,
        disable_playwright=disable_playwright,
    )
    items = crawler.crawl()
    return {
        "items": [item.to_dict() for item in items],
        "failures": [failure.to_dict() for failure in crawler.failures],
        "stats": dict(crawler.stats),
        "source_run_stats": {name: stat.to_dict() for name, stat in crawler.source_run_stats.items()},
        "source_names": [source.name for source in sources],
    }


def collect_policy_site_search_records(
    sources: list[SourceConfig],
    keyword_groups: dict[str, list[str]],
    max_articles_per_source: int,
    max_results_per_query: int,
    timeout_sec: int,
    site_strategies: dict[str, SiteStrategy],
    cookie_dir: Path | None,
    disable_playwright: bool,
) -> tuple[list[PolicyItem], list[CrawlFailure], Counter, dict[str, SourceRunStat]]:
    search_agent = PolicyCrawlerAgent(
        sources=[],
        max_list_pages_per_source=1,
        max_articles_per_source=max_articles_per_source,
        timeout_sec=timeout_sec,
        site_strategies=site_strategies,
        cookie_dir=cookie_dir,
        disable_playwright=disable_playwright,
    )
    items: list[PolicyItem] = []
    seen_urls: set[str] = set()

    for source in sources:
        source_run_stat = search_agent._get_source_run_stat(source)
        query_hits = 0
        for query_meta in build_grouped_site_search_queries(source, keyword_groups):
            if query_hits >= max_articles_per_source:
                break
            query_url = build_public_search_url(query_meta["query"], query_meta["engine"])
            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
            if not parsed_results and not disable_playwright:
                html_text = fetch_html_with_playwright_once(
                    query_url,
                    cookie_dir=cookie_dir,
                    timeout_ms=max(18000, timeout_sec * 1000 * 2),
                )
                if html_text:
                    parsed_results = parse_results_by_engine(
                        query_meta["engine"],
                        query_url,
                        html_text,
                        max_results_per_query,
                    )
            if not parsed_results:
                continue
            source_run_stat.list_pages_scanned += 1
            search_agent.stats["policy_site_search_queries_hit"] += 1
            for title, link, _snippet, _pub_date in parsed_results[:max_results_per_query]:
                normalized_link = normalize_url(link)
                if not normalized_link or normalized_link in seen_urls:
                    continue
                if is_medical_health_policy_text(title, normalized_link):
                    continue
                if not is_same_site(normalized_link, source.base_url, source.allow_subdomains):
                    continue
                if not is_specific_report_url(normalized_link, title):
                    continue
                source_run_stat.candidate_links += 1
                item = search_agent._parse_article(source, normalized_link, title)
                if not item:
                    continue
                normalized_item_url = normalize_url(item.url)
                if normalized_item_url in seen_urls:
                    continue
                seen_urls.add(normalized_item_url)
                item.strategy_used = list(
                    OrderedDict.fromkeys(
                        item.strategy_used
                        + [
                            "官网site检索",
                            query_meta["keyword_group"],
                            query_meta["channel"],
                        ]
                    )
                )
                items.append(item)
                query_hits += 1
                if query_hits >= max_articles_per_source:
                    break
        if query_hits:
            source_run_stat.successful_articles += query_hits
            source_run_stat.success_strategies = list(
                OrderedDict.fromkeys(source_run_stat.success_strategies + ["官网site检索"])
            )

    search_agent.stats["policy_site_search_items"] = len(items)
    return dedupe_items(items), search_agent.failures, search_agent.stats, search_agent.source_run_stats


def crawl_policy_sources(
    sources: list[SourceConfig],
    max_list_pages_per_source: int,
    max_articles_per_source: int,
    timeout_sec: int,
    site_strategies: dict[str, SiteStrategy],
    cookie_dir: Path | None,
    disable_playwright: bool,
    parallel_workers: int,
) -> tuple[list[PolicyItem], list[CrawlFailure], Counter, dict[str, SourceRunStat]]:
    effective_workers = resolve_parallel_workers(parallel_workers, len(sources))
    if effective_workers <= 1:
        crawler = PolicyCrawlerAgent(
            sources=sources,
            max_list_pages_per_source=max_list_pages_per_source,
            max_articles_per_source=max_articles_per_source,
            timeout_sec=timeout_sec,
            site_strategies=site_strategies,
            cookie_dir=cookie_dir,
            disable_playwright=disable_playwright,
        )
        return crawler.crawl(), crawler.failures, crawler.stats, crawler.source_run_stats

    source_chunks = partition_sources_by_workload(sources, effective_workers, site_strategies)
    LOGGER.info(
        "并行抓取已启用：%d 个 worker，%d 个来源分片，分片规模=%s",
        effective_workers,
        len(source_chunks),
        [len(chunk) for chunk in source_chunks],
    )

    all_items: list[PolicyItem] = []
    all_failures: list[CrawlFailure] = []
    stats = Counter()
    source_run_stat_chunks: list[dict[str, SourceRunStat]] = []

    def run_chunk_fallback(chunk: list[SourceConfig]) -> dict[str, Any]:
        return crawl_policy_sources_worker(
            sources=chunk,
            max_list_pages_per_source=max_list_pages_per_source,
            max_articles_per_source=max_articles_per_source,
            timeout_sec=timeout_sec,
            site_strategies=site_strategies,
            cookie_dir_str=str(cookie_dir) if cookie_dir else None,
            disable_playwright=disable_playwright,
        )

    with concurrent.futures.ProcessPoolExecutor(max_workers=len(source_chunks)) as executor:
        future_to_chunk = {
            executor.submit(
                crawl_policy_sources_worker,
                chunk,
                max_list_pages_per_source,
                max_articles_per_source,
                timeout_sec,
                site_strategies,
                str(cookie_dir) if cookie_dir else None,
                disable_playwright,
            ): chunk
            for chunk in source_chunks
        }
        for future in concurrent.futures.as_completed(future_to_chunk):
            chunk = future_to_chunk[future]
            try:
                payload = future.result()
            except Exception as exc:
                LOGGER.warning(
                    "并行 worker 失败，已回退为串行重跑：来源=%s，错误=%s",
                    "、".join(source.name for source in chunk),
                    exc,
                )
                payload = run_chunk_fallback(chunk)
            stats.update(payload.get("stats", {}))
            all_items.extend(policy_item_from_dict(item) for item in payload.get("items", []))
            all_failures.extend(failure_from_dict(item) for item in payload.get("failures", []))
            source_run_stat_chunks.append(
                {
                    name: SourceRunStat(**stat)
                    for name, stat in dict(payload.get("source_run_stats", {})).items()
                    if isinstance(stat, dict)
                }
            )

    deduped_items = dedupe_items(all_items)
    stats["kept_after_dedup"] = len(deduped_items)
    return deduped_items, all_failures, stats, merge_source_run_stats(source_run_stat_chunks)


def run_collection_task(task: dict[str, Any]) -> dict[str, Any]:
    global COMPETITOR_ALIASES, COMPETITOR_SCOPE_QUERIES
    kind = normalize_text(task.get("kind", ""))
    cookie_dir_str = normalize_text(task.get("cookie_dir_str", "")) or None
    cookie_dir = Path(cookie_dir_str) if cookie_dir_str else None
    if kind == "policy_source_chunk":
        payload = crawl_policy_sources_worker(
            sources=task.get("sources", []),
            max_list_pages_per_source=int(task.get("max_list_pages_per_source", 8)),
            max_articles_per_source=int(task.get("max_articles_per_source", 80)),
            timeout_sec=int(task.get("timeout_sec", 15)),
            site_strategies=task.get("site_strategies", {}),
            cookie_dir_str=cookie_dir_str,
            disable_playwright=bool(task.get("disable_playwright", False)),
        )
        return {
            "kind": kind,
            "policy_items": payload.get("items", []),
            "external_records": [],
            "case_records": [],
            "failures": payload.get("failures", []),
            "stats": payload.get("stats", {}),
            "source_run_stats": payload.get("source_run_stats", {}),
        }

    if kind == "policy_site_search_chunk":
        items, failures, stats, source_run_stats = collect_policy_site_search_records(
            sources=task.get("sources", []),
            keyword_groups=task.get("keyword_groups", {}),
            max_articles_per_source=int(task.get("max_articles_per_source", 80)),
            max_results_per_query=int(task.get("max_results_per_query", 5)),
            timeout_sec=int(task.get("timeout_sec", 15)),
            site_strategies=task.get("site_strategies", {}),
            cookie_dir=cookie_dir,
            disable_playwright=bool(task.get("disable_playwright", False)),
        )
        return {
            "kind": kind,
            "policy_items": [item.to_dict() for item in items],
            "external_records": [],
            "case_records": [],
            "failures": [failure.to_dict() for failure in failures],
            "stats": dict(stats),
            "source_run_stats": {name: stat.to_dict() for name, stat in source_run_stats.items()},
        }

    if kind == "external_records":
        COMPETITOR_ALIASES = task.get("competitor_aliases", COMPETITOR_ALIASES)
        COMPETITOR_SCOPE_QUERIES = task.get("competitor_scope_queries", COMPETITOR_SCOPE_QUERIES)
        records, failures = collect_external_records_with_playwright(
            as_of=extract_date_from_text(str(task.get("as_of"))) or datetime.now(LOCAL_TZ).date(),
            max_results_per_query=int(task.get("max_results_per_query", 5)),
            cookie_dir=cookie_dir,
            allow_playwright=bool(task.get("allow_playwright", True)),
            keyword_groups=task.get("keyword_groups", {}),
            include_grouped_expansion=bool(task.get("include_grouped_expansion", True)),
            include_direct_site_fetch=bool(task.get("include_direct_site_fetch", True)),
        )
        return {
            "kind": kind,
            "policy_items": [],
            "external_records": [record.to_dict() for record in records],
            "case_records": [],
            "failures": [failure.to_dict() for failure in failures],
            "stats": {},
            "source_run_stats": {},
        }

    if kind == "external_grouped_media_chunk":
        records, failures = collect_external_records_with_playwright(
            as_of=extract_date_from_text(str(task.get("as_of"))) or datetime.now(LOCAL_TZ).date(),
            max_results_per_query=int(task.get("max_results_per_query", 5)),
            cookie_dir=cookie_dir,
            allow_playwright=bool(task.get("allow_playwright", True)),
            keyword_groups=task.get("keyword_groups", {}),
            grouped_media_queries=task.get("grouped_media_queries", []),
            grouped_competitor_tasks=[],
            include_grouped_expansion=False,
            include_direct_site_fetch=False,
        )
        return {
            "kind": kind,
            "policy_items": [],
            "external_records": [record.to_dict() for record in records],
            "case_records": [],
            "failures": [failure.to_dict() for failure in failures],
            "stats": {},
            "source_run_stats": {},
        }

    if kind == "competitor_grouped_chunk":
        COMPETITOR_ALIASES = task.get("competitor_aliases", COMPETITOR_ALIASES)
        COMPETITOR_SCOPE_QUERIES = task.get("competitor_scope_queries", COMPETITOR_SCOPE_QUERIES)
        records, failures = collect_external_records_with_playwright(
            as_of=extract_date_from_text(str(task.get("as_of"))) or datetime.now(LOCAL_TZ).date(),
            max_results_per_query=int(task.get("max_results_per_query", 5)),
            cookie_dir=cookie_dir,
            allow_playwright=bool(task.get("allow_playwright", True)),
            keyword_groups=task.get("keyword_groups", {}),
            grouped_media_queries=[],
            grouped_competitor_tasks=task.get("grouped_competitor_tasks", []),
            include_grouped_expansion=False,
            include_direct_site_fetch=False,
        )
        return {
            "kind": kind,
            "policy_items": [],
            "external_records": [record.to_dict() for record in records],
            "case_records": [],
            "failures": [failure.to_dict() for failure in failures],
            "stats": {},
            "source_run_stats": {},
        }

    if kind == "case_records":
        records, failures = collect_case_records_with_playwright(
            as_of=extract_date_from_text(str(task.get("as_of"))) or datetime.now(LOCAL_TZ).date(),
            max_results_per_query=int(task.get("max_results_per_query", 5)),
            cookie_dir=cookie_dir,
            allow_playwright=bool(task.get("allow_playwright", True)),
            keyword_groups=task.get("keyword_groups", {}),
            include_grouped_expansion=bool(task.get("include_grouped_expansion", True)),
        )
        return {
            "kind": kind,
            "policy_items": [],
            "external_records": [],
            "case_records": [record.to_dict() for record in records],
            "failures": [failure.to_dict() for failure in failures],
            "stats": {},
            "source_run_stats": {},
        }

    if kind == "case_grouped_chunk":
        records, failures = collect_case_records_with_playwright(
            as_of=extract_date_from_text(str(task.get("as_of"))) or datetime.now(LOCAL_TZ).date(),
            max_results_per_query=int(task.get("max_results_per_query", 5)),
            cookie_dir=cookie_dir,
            allow_playwright=bool(task.get("allow_playwright", True)),
            keyword_groups=task.get("keyword_groups", {}),
            grouped_case_queries=task.get("grouped_case_queries", []),
            include_grouped_expansion=False,
        )
        return {
            "kind": kind,
            "policy_items": [],
            "external_records": [],
            "case_records": [record.to_dict() for record in records],
            "failures": [failure.to_dict() for failure in failures],
            "stats": {},
            "source_run_stats": {},
        }

    if kind == "wechat_account_chunk":
        report_start = datetime.fromisoformat(str(task.get("report_start")))
        report_end = datetime.fromisoformat(str(task.get("report_end")))
        policy_items, industry_records, case_records, failures = collect_wechat_records_with_playwright(
            report_start=report_start,
            report_end=report_end,
            accounts=task.get("accounts", []),
            cookie_dir=cookie_dir,
            allow_playwright=bool(task.get("allow_playwright", True)),
            global_keywords=task.get("global_keywords", []),
        )
        return {
            "kind": kind,
            "policy_items": [item.to_dict() for item in policy_items],
            "external_records": [record.to_dict() for record in industry_records],
            "case_records": [record.to_dict() for record in case_records],
            "failures": [failure.to_dict() for failure in failures],
            "stats": {},
            "source_run_stats": {},
        }

    raise ValueError(f"未知采集任务类型: {kind}")


def collect_pipeline_inputs(
    sources: list[SourceConfig],
    site_strategies: dict[str, SiteStrategy],
    parallel_workers: int,
    max_list_pages_per_source: int,
    max_articles_per_source: int,
    timeout_sec: int,
    cookie_dir: Path | None,
    disable_playwright: bool,
    max_results_per_query: int,
    report_start: datetime,
    report_end: datetime,
    wechat_accounts: list[WeChatAccountConfig] | None,
    output_dir: Path | None = None,
) -> tuple[list[PolicyItem], list[ExternalRecord], list[ExternalRecord], list[CrawlFailure], Counter, dict[str, SourceRunStat]]:
    plan = build_parallel_collection_plan(
        sources=sources,
        site_strategies=site_strategies,
        requested_workers=parallel_workers,
        wechat_accounts=wechat_accounts,
        include_external=True,
        include_cases=True,
    )
    keyword_groups = build_keyword_topic_groups(wechat_accounts)
    global_keywords = build_global_keyword_pool(wechat_accounts)
    grouped_media_queries = build_external_media_grouped_queries(keyword_groups)
    grouped_competitor_tasks = build_competitor_grouped_query_tasks(keyword_groups)
    grouped_case_queries = build_case_official_grouped_queries(keyword_groups)
    shared_chunk_budget = max(1, plan["effective_workers"])
    media_query_chunks = partition_sequence_round_robin(
        grouped_media_queries,
        min(shared_chunk_budget, len(grouped_media_queries)) or 1,
    )
    competitor_task_chunks = partition_sequence_round_robin(
        grouped_competitor_tasks,
        min(shared_chunk_budget, len(grouped_competitor_tasks)) or 1,
    )
    case_query_chunks = partition_sequence_round_robin(
        grouped_case_queries,
        min(shared_chunk_budget, len(grouped_case_queries)) or 1,
    )
    tasks: list[dict[str, Any]] = []
    tasks.append(
        {
            "kind": "external_records",
            "as_of": report_end.date().isoformat(),
            "max_results_per_query": max_results_per_query,
            "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
            "allow_playwright": not disable_playwright,
            "competitor_aliases": COMPETITOR_ALIASES,
            "competitor_scope_queries": COMPETITOR_SCOPE_QUERIES,
            "keyword_groups": keyword_groups,
            "include_grouped_expansion": False,
        }
    )
    for chunk in media_query_chunks:
        tasks.append(
            {
                "kind": "external_grouped_media_chunk",
                "as_of": report_end.date().isoformat(),
                "max_results_per_query": max_results_per_query,
                "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
                "allow_playwright": not disable_playwright,
                "keyword_groups": keyword_groups,
                "grouped_media_queries": chunk,
            }
        )
    for chunk in competitor_task_chunks:
        tasks.append(
            {
                "kind": "competitor_grouped_chunk",
                "as_of": report_end.date().isoformat(),
                "max_results_per_query": max_results_per_query,
                "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
                "allow_playwright": not disable_playwright,
                "keyword_groups": keyword_groups,
                "grouped_competitor_tasks": chunk,
                "competitor_aliases": COMPETITOR_ALIASES,
                "competitor_scope_queries": COMPETITOR_SCOPE_QUERIES,
            }
        )
    tasks.append(
        {
            "kind": "case_records",
            "as_of": report_end.date().isoformat(),
            "max_results_per_query": max_results_per_query,
            "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
            "allow_playwright": not disable_playwright,
            "keyword_groups": keyword_groups,
            "include_grouped_expansion": False,
        }
    )
    for chunk in case_query_chunks:
        tasks.append(
            {
                "kind": "case_grouped_chunk",
                "as_of": report_end.date().isoformat(),
                "max_results_per_query": max_results_per_query,
                "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
                "allow_playwright": not disable_playwright,
                "keyword_groups": keyword_groups,
                "grouped_case_queries": chunk,
            }
        )
    for chunk in plan["wechat_chunks"]:
        tasks.append(
            {
                "kind": "wechat_account_chunk",
                "accounts": chunk,
                "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
                "allow_playwright": not disable_playwright,
                "report_start": report_start.isoformat(),
                "report_end": report_end.isoformat(),
                "global_keywords": global_keywords,
            }
        )
    for chunk in plan["policy_chunks"]:
        tasks.append(
            {
                "kind": "policy_site_search_chunk",
                "sources": chunk,
                "keyword_groups": keyword_groups,
                "max_articles_per_source": max_articles_per_source,
                "max_results_per_query": max_results_per_query,
                "timeout_sec": timeout_sec,
                "site_strategies": site_strategies,
                "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
                "disable_playwright": disable_playwright,
            }
        )
        tasks.append(
            {
                "kind": "policy_source_chunk",
                "sources": chunk,
                "max_list_pages_per_source": max_list_pages_per_source,
                "max_articles_per_source": max_articles_per_source,
                "timeout_sec": timeout_sec,
                "site_strategies": site_strategies,
                "cookie_dir_str": str(cookie_dir) if cookie_dir else "",
                "disable_playwright": disable_playwright,
            }
        )

    if plan["effective_workers"] > 1:
        LOGGER.info(
            "全链路并行抓取已启用：%d 个 worker，任务类型=%s",
            plan["effective_workers"],
            tasks and [task["kind"] for task in tasks],
        )

    all_policy_items: list[PolicyItem] = []
    all_external_records: list[ExternalRecord] = []
    all_case_records: list[ExternalRecord] = []
    all_failures: list[CrawlFailure] = []
    stats = Counter()
    source_run_stat_chunks: list[dict[str, SourceRunStat]] = []

    def merge_payload(payload: dict[str, Any]) -> None:
        stats.update(payload.get("stats", {}))
        all_policy_items.extend(policy_item_from_dict(item) for item in payload.get("policy_items", []))
        all_external_records.extend(external_record_from_dict(item) for item in payload.get("external_records", []))
        all_case_records.extend(external_record_from_dict(item) for item in payload.get("case_records", []))
        all_failures.extend(failure_from_dict(item) for item in payload.get("failures", []))
        source_run_stat_chunks.append(
            {
                name: SourceRunStat(**stat)
                for name, stat in dict(payload.get("source_run_stats", {})).items()
                if isinstance(stat, dict)
            }
        )
        if output_dir is not None:
            try:
                write_live_intelligence_cache(
                    output_dir=output_dir,
                    as_of=report_end.date(),
                    policy_items=dedupe_items(all_policy_items),
                    external_records=dedupe_external_records(all_external_records),
                    case_records=dedupe_external_records(all_case_records),
                    failures=all_failures,
                    stats=stats,
                    partial=True,
                )
            except Exception as exc:
                LOGGER.debug("实时缓存写入失败：%s", exc)

    if plan["effective_workers"] <= 1 or len(tasks) <= 1:
        for task in tasks:
            merge_payload(run_collection_task(task))
    else:
        with concurrent.futures.ProcessPoolExecutor(max_workers=plan["effective_workers"]) as executor:
            future_to_task = {executor.submit(run_collection_task, task): task for task in tasks}
            for future in concurrent.futures.as_completed(future_to_task):
                task = future_to_task[future]
                try:
                    merge_payload(future.result())
                except Exception as exc:
                    LOGGER.warning("并行采集任务失败，已回退为当前进程重跑：任务=%s，错误=%s", task.get("kind"), exc)
                    merge_payload(run_collection_task(task))

    deduped_policy_items = dedupe_items(all_policy_items)
    stats["kept_after_dedup"] = len(deduped_policy_items)
    deduped_external_records = dedupe_external_records(all_external_records)
    deduped_case_records = dedupe_external_records(all_case_records)
    return (
        deduped_policy_items,
        deduped_external_records,
        deduped_case_records,
        all_failures,
        stats,
        merge_source_run_stats(source_run_stat_chunks),
    )


def load_site_strategies(path: Path | None) -> dict[str, SiteStrategy]:
    if not path or not path.exists():
        return {}
    payload = json.loads(path.read_text(encoding="utf-8"))
    strategies: dict[str, SiteStrategy] = {}
    if not isinstance(payload, dict):
        return strategies
    for domain, config in payload.items():
        if not isinstance(config, dict):
            continue
        strategies[str(domain).lower()] = SiteStrategy(
            extra_seed_urls=list(config.get("extra_seed_urls", [])),
            list_link_selectors=list(config.get("list_link_selectors", [])),
            title_selectors=list(config.get("title_selectors", [])),
            article_selectors=list(config.get("article_selectors", [])),
            playwright_wait_for=normalize_text(config.get("playwright_wait_for", "")),
            prefer_playwright=bool(config.get("prefer_playwright", False)),
            url_variants=list(config.get("url_variants", [])),
            request_headers={
                normalize_text(str(key)): normalize_text(str(value))
                for key, value in dict(config.get("request_headers", {})).items()
                if normalize_text(str(key)) and normalize_text(str(value))
            },
            allow_insecure_ssl=bool(config.get("allow_insecure_ssl", False)),
            min_delay_sec=float(config.get("min_delay_sec", 0.0) or 0.0),
            notes=normalize_text(config.get("notes", "")),
        )
    return strategies


def load_competitor_aliases(path: Path | None) -> dict[str, list[str]]:
    if not path or not path.exists():
        return COMPETITOR_ALIASES
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return COMPETITOR_ALIASES
    aliases: dict[str, list[str]] = {}
    if not isinstance(payload, dict):
        return COMPETITOR_ALIASES
    for name, variants in payload.items():
        if isinstance(variants, list):
            aliases[str(name)] = [normalize_text(str(item)) for item in variants if normalize_text(str(item))]
    return aliases or COMPETITOR_ALIASES


def load_query_templates(path: Path | None) -> dict[str, dict[str, str]]:
    if not path or not path.exists():
        return COMPETITOR_SCOPE_QUERIES
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return COMPETITOR_SCOPE_QUERIES
    templates: dict[str, dict[str, str]] = {}
    if not isinstance(payload, dict):
        return COMPETITOR_SCOPE_QUERIES
    for scope, config in payload.items():
        if not isinstance(config, dict):
            continue
        templates[str(scope)] = {
            "engine": normalize_text(config.get("engine", "")) or COMPETITOR_SCOPE_QUERIES.get(str(scope), {}).get("engine", "bing"),
            "query": normalize_text(config.get("query", "")) or COMPETITOR_SCOPE_QUERIES.get(str(scope), {}).get("query", "{company}"),
            "channel": normalize_text(config.get("channel", "")) or COMPETITOR_SCOPE_QUERIES.get(str(scope), {}).get("channel", "Playwright"),
        }
    return templates or COMPETITOR_SCOPE_QUERIES


def enrich_query_templates(templates: dict[str, dict[str, str]]) -> dict[str, dict[str, str]]:
    enriched = {scope: dict(config) for scope, config in templates.items()}
    common_terms = (
        "server OR AI server OR GPU server OR data center OR cloud OR communication "
        "OR storage OR liquid cooling OR chip OR integrated circuit OR semiconductor"
    )
    industry_sites = (
        "site:nvidia.com OR site:huawei.com OR site:baidu.com OR site:alibabagroup.com "
        "OR site:tencent.com OR site:sina.com.cn OR site:36kr.com OR site:ithome.com"
    )

    for scope, config in enriched.items():
        query = normalize_text(config.get("query", ""))
        if not query:
            continue
        if "专利" in scope or "patent" in query.lower():
            suffix = " AND (" + common_terms + ")"
        elif "论文" in scope or "paper" in query.lower():
            suffix = " AND (" + common_terms + " OR university OR research)"
        elif "标准" in scope or "standard" in query.lower():
            suffix = " AND (" + common_terms + " OR standard)"
        else:
            suffix = " AND (" + common_terms + ") " + industry_sites
        if common_terms.lower() not in query.lower():
            config["query"] = f"{query} {suffix}".strip()
    return enriched


def load_report_options(path: Path | None) -> ReportOptions:
    if not path or not path.exists():
        return ReportOptions()
    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return ReportOptions()
    if not isinstance(payload, dict):
        return ReportOptions()
    titles = dict(DEFAULT_REPORT_TITLES)
    raw_titles = payload.get("titles", {})
    if isinstance(raw_titles, dict):
        for bundle_name, title in raw_titles.items():
            normalized = normalize_text(str(title))
            if normalized:
                titles[str(bundle_name)] = normalized
    subtitle = normalize_text(str(payload.get("subtitle", DEFAULT_REPORT_SUBTITLE))) or DEFAULT_REPORT_SUBTITLE
    template_path = normalize_text(str(payload.get("template_path", str(DEFAULT_REPORT_TEMPLATE_PATH))))
    if not template_path:
        template_path = str(DEFAULT_REPORT_TEMPLATE_PATH)
    return ReportOptions(titles=titles, subtitle=subtitle, template_path=template_path)


def resolve_site_strategy(url_or_base: str, strategies: dict[str, SiteStrategy]) -> SiteStrategy | None:
    hostname = (urlparse(url_or_base).hostname or url_or_base or "").lower().strip()
    if not hostname:
        return None
    if hostname in strategies:
        return strategies[hostname]
    for domain, strategy in strategies.items():
        if hostname.endswith(f".{domain}"):
            return strategy
    return None


def official_source_retry_strategy_summary() -> str:
    return " -> ".join(OFFICIAL_SOURCE_RETRY_STEPS)


def default_before_strategy(stage: str) -> str:
    if stage.startswith("competitor_"):
        return "公开直连 -> Playwright检索 -> Requests解析 -> 搜索引擎回退"
    if stage in {"list_page", "article_page"}:
        return official_source_retry_strategy_summary()
    if stage in {"parse_title", "parse_body"}:
        return "正文解析 -> 站点选择器回退"
    return "默认抓取链路"


def infer_failure_attribution(stage: str, error: str) -> str:
    lowered = error.lower()
    if any(token in lowered for token in ["ssl", "certificate_verify_failed", "tlsv", "wrong version number"]):
        return "SSL/TLS 握手异常"
    if "name resolution" in lowered or "getaddrinfo" in lowered or "failed to resolve" in lowered:
        return "域名不可达/网络失败"
    if "502" in lowered or "503" in lowered or "bad gateway" in lowered or "gateway" in lowered:
        return "502/503/网关错误"
    if "timeout" in lowered or "timed out" in lowered:
        return "超时/等待不足"
    if "401" in lowered or "403" in lowered or "forbidden" in lowered or "unauthorized" in lowered:
        return "403/401 权限拦截"
    if "login" in lowered or "sign in" in lowered or "authentication" in lowered:
        return "站点登录受限"
    if "non-html" in lowered:
        return "动态渲染缺失"
    if stage == "list_page" and ("missing title" in lowered or "listing" in lowered):
        return "列表页解析失配"
    if stage == "parse_title":
        return "正文选择器失配"
    if stage == "parse_body":
        return "正文选择器失配"
    if stage.startswith("competitor_"):
        return "搜索引擎无结果"
    return "需补充站点专用策略"


def is_probable_attachment_url(url: str) -> bool:
    lowered = normalize_text(url).lower()
    if not lowered:
        return False
    return lowered.endswith(".pdf") or "file_ext=.pdf" in lowered or "/download" in lowered


def determine_failure_repair_policy(failure: CrawlFailure) -> dict[str, str]:
    stage = normalize_text(failure.stage)
    error = normalize_text(failure.error)
    lowered_error = error.lower()
    attribution = failure.failure_attribution or infer_failure_attribution(stage, error)
    normalized_url = normalize_url(failure.url).lower()

    if stage == "external_article_enrich" and "non-specific article url" in lowered_error:
        return {
            "action": "skip",
            "strategy": "规则修正后再处理",
            "detail": "命中的是专题页或栏目页，不是具体文章页；本轮跳过 repair，交给链接过滤规则修正。",
        }

    if is_probable_attachment_url(normalized_url):
        return {
            "action": "skip",
            "strategy": "附件链接跳过 HTML repair",
            "detail": "当前链接是 PDF 或附件下载地址，HTML repair 无法带来增益；应改为附件/PDF 专用处理。",
        }

    if stage.startswith("competitor_") and "no results were parsed" in lowered_error:
        return {
            "action": "skip",
            "strategy": "空结果不重试",
            "detail": "查询已执行但没有解析到结果；同一日报内继续重复查询通常没有增益，保留到下一轮再看。",
        }

    if stage == "list_page" and attribution == "502/503/网关错误":
        return {
            "action": "cooldown",
            "strategy": "源站网关冷却到下一轮",
            "detail": "源站或网关返回 502/503；同一轮进入冷却，避免反复请求同站 seed/list 页面。",
        }

    if stage == "industry_site_home":
        if "404" in lowered_error or normalized_url in KNOWN_STALE_INDUSTRY_HOME_URLS:
            return {
                "action": "skip",
                "strategy": "坏入口转搜索链路",
                "detail": "行业站固定入口返回 404，判定为入口失效；本轮不再 repair，改走搜索链路补候选。",
            }
        if attribution == "403/401 权限拦截" or failure.source_name in RESTRICTED_INDUSTRY_HOME_SOURCES:
            return {
                "action": "skip",
                "strategy": "主页直抓降级为搜索优先",
                "detail": "行业站主页受权限或反爬限制；本轮不再反复 repair 主页，保留搜索结果链路作为主入口。",
            }

    return {
        "action": "repair",
        "strategy": "",
        "detail": "",
    }


def apply_repair_policy_result(failure: CrawlFailure, policy: dict[str, str]) -> None:
    failure.adjustment_strategy = policy.get("strategy", "") or "仅记录"
    failure.adjustment_success = "未处理"
    failure.adjustment_detail = policy.get("detail", "") or "当前阶段未定义专项修复策略。"


def should_skip_direct_industry_home_fetch(source_name: str, site_url: str) -> bool:
    normalized_url = normalize_url(site_url).lower()
    return normalized_url in KNOWN_STALE_INDUSTRY_HOME_URLS or source_name in RESTRICTED_INDUSTRY_HOME_SOURCES


def normalize_url(url: str) -> str:
    cleaned, _ = urldefrag(url.strip())
    return cleaned


def build_browser_headers(target_url: str = "", referer: str = "") -> dict[str, str]:
    parsed = urlparse(target_url) if target_url else None
    origin = f"{parsed.scheme}://{parsed.netloc}/" if parsed and parsed.scheme and parsed.netloc else ""
    final_referer = referer or origin
    headers = {
        "User-Agent": DEFAULT_USER_AGENT,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.7",
        "Cache-Control": "no-cache",
        "Pragma": "no-cache",
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "none",
        "Sec-Fetch-User": "?1",
        "sec-ch-ua": '"Chromium";v="135", "Not.A/Brand";v="24", "Google Chrome";v="135"',
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": '"Windows"',
    }
    if final_referer:
        headers["Referer"] = final_referer
    return headers


def build_direct_requests_session(target_url: str = "", referer: str = "") -> Session:
    """Build the direct-network session used for official institutional sources."""
    session = requests.Session()
    # See OFFICIAL_SOURCE_DIRECT_NETWORK_RULE: do not inherit VPN/proxy env vars.
    session.trust_env = False
    session.proxies.clear()
    session.headers.update(build_browser_headers(target_url, referer))
    adapter = HTTPAdapter(pool_connections=20, pool_maxsize=20, max_retries=0)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def normalize_text(text: str | None) -> str:
    if not text:
        return ""
    normalized = str(text).replace("\ufeff", " ")
    normalized = CONTROL_CHAR_RE.sub(" ", normalized)
    return re.sub(r"\s+", " ", normalized).strip()


def safe_excel_value(value: Any) -> Any:
    if isinstance(value, str):
        return normalize_text(value)
    return value


def safe_console_text(text: str) -> str:
    encoding = getattr(sys.stdout, "encoding", None) or "utf-8"
    try:
        return text.encode(encoding, errors="replace").decode(encoding, errors="replace")
    except Exception:
        return text.encode("utf-8", errors="replace").decode("utf-8", errors="replace")


def is_official_case_source_url(url: str) -> bool:
    hostname = (urlparse(normalize_url(url)).hostname or "").lower().strip()
    if not hostname:
        return False
    official_hosts = {(urlparse(site_url).hostname or "").lower().strip() for _, site_url in CASE_OFFICIAL_SOURCE_SITES}
    return hostname in official_hosts or any(hostname.endswith(f".{host}") for host in official_hosts if host)


def is_search_engine_landing_url(url: str) -> bool:
    parsed = urlparse(normalize_url(url))
    hostname = (parsed.hostname or "").lower()
    path = (parsed.path or "").lower()
    if "bing.com" in hostname and path in {"/search", "/images/search", "/news/search"}:
        return True
    if "google." in hostname and path in {"/search", "/url", "/imgres"}:
        return True
    if "baidu.com" in hostname and path in {"/s", "/from", "/link"}:
        return True
    return False


def is_specific_report_url(url: str, title: str) -> bool:
    normalized_url = normalize_url(url)
    normalized_title = normalize_text(title)
    if not normalized_url.startswith(("http://", "https://")):
        return False
    if is_search_engine_landing_url(normalized_url) or is_generic_navigation_title(normalized_title):
        return False
    parsed = urlparse(normalized_url)
    path = (parsed.path or "").strip()
    if not path or path == "/":
        return False
    if parsed.netloc.endswith("mp.weixin.qq.com") and path == "/s":
        query_params = parse_qs(parsed.query, keep_blank_values=True)
        if query_params.get("__biz") and query_params.get("mid"):
            return True
    if is_probable_listing_page(normalized_url, normalized_title):
        return False
    segments = [segment for segment in path.strip("/").split("/") if segment]
    last_segment = segments[-1].lower() if segments else ""
    blocked_path_tokens = {
        "dczj",
        "tongzhigonggao",
        "gonggaotongbao",
        "zmhd",
    }
    if any(token in segment.lower() for segment in segments for token in blocked_path_tokens):
        if not ARTICLE_URL_HINT_RE.search(normalized_url.lower()):
            return False
    blocked_single_segments = {
        "technology",
        "source",
        "news",
        "blog",
        "press",
        "products",
        "intel-products",
        "intel-foundry",
        "artificial-intelligence",
        "facts-about-microsoft",
    }
    if len(segments) == 1 and last_segment in blocked_single_segments:
        return False
    if len(segments) == 1 and not re.search(r"\d", last_segment):
        hyphen_parts = [part for part in last_segment.split("-") if part]
        if len(hyphen_parts) <= 3 and not any(
            token in last_segment
            for token in ["article", "story", "stories", "feature", "features", "press-release", "release"]
        ):
            return False
    if last_segment.lower() in {"index", "news", "press", "technology", "article", "articles"} and not parsed.query:
        return False
    return True


def normalize_title_for_match(title: str) -> str:
    cleaned = normalize_text(title).lower()
    cleaned = re.sub(r"[^\w\u4e00-\u9fff]+", "", cleaned)
    return cleaned


def titles_strongly_match(source_title: str, page_title: str) -> bool:
    left = normalize_title_for_match(source_title)
    right = normalize_title_for_match(page_title)
    if not left or not right:
        return False
    return left == right or left in right or right in left


def title_matches_source_text(title: str, source_text: str) -> bool:
    normalized_text = normalize_title_for_match(source_text)
    if not normalized_text:
        return False

    raw_title = normalize_text(title)
    candidate_texts = [raw_title]
    candidate_texts.extend(
        part.strip()
        for part in re.split(r"[_|丨｜\-—:：]+", raw_title)
        if normalize_text(part)
    )

    candidates: list[str] = []
    for candidate in candidate_texts:
        normalized_candidate = normalize_title_for_match(candidate)
        if normalized_candidate and normalized_candidate not in candidates:
            candidates.append(normalized_candidate)

    if not candidates:
        return False
    if any(candidate in normalized_text for candidate in candidates):
        return True

    meaningful_parts = [candidate for candidate in candidates if len(candidate) >= 6]
    if not meaningful_parts:
        return False
    matched_parts = sum(1 for candidate in meaningful_parts if candidate in normalized_text)
    return matched_parts >= min(2, len(meaningful_parts))


def primary_source_text_for_title_match(source_text: str) -> str:
    text = normalize_text(source_text)
    if not text:
        return ""
    cutoff = len(text)
    for marker in RELATED_CONTENT_MARKERS:
        index = text.find(marker)
        if index > 0:
            cutoff = min(cutoff, index)
    return text[: min(cutoff, 900)]


def title_matches_primary_source_text(title: str, source_text: str) -> bool:
    primary_text = primary_source_text_for_title_match(source_text)
    return title_matches_source_text(title, primary_text)


def is_probable_section_heading_title(title: str) -> bool:
    cleaned = normalize_text(title).strip()
    if not cleaned:
        return False
    return bool(re.match(r"^[一二三四五六七八九十]{1,3}[、.．]\s*", cleaned) or re.match(r"^\d{1,2}[、.．]\s+", cleaned))


def has_industry_hotspot_core_signal(text: str) -> bool:
    lowered = normalize_text(text).lower()
    if not lowered:
        return False
    if any(keyword in lowered for keyword in INDUSTRY_HOTSPOT_CORE_KEYWORDS):
        return True
    return any(hint.lower() in lowered for hint in INDUSTRY_HOTSPOT_HINTS) and any(
        hint in lowered for hint in INDUSTRY_HOTSPOT_ACTION_HINTS
    )


def is_low_value_public_event_text(title: str, text: str = "") -> bool:
    normalized = normalize_text(f"{title}\n{text}")
    lowered = normalized.lower()
    if not lowered:
        return False
    if any(hint.lower() in lowered for hint in INDUSTRY_HOTSPOT_LOW_VALUE_PUBLIC_EVENT_STRONG_HINTS):
        return True
    has_public_audience = any(hint.lower() in lowered for hint in INDUSTRY_HOTSPOT_LOW_VALUE_PUBLIC_EVENT_AUDIENCE_HINTS)
    has_activity_marker = any(hint.lower() in lowered for hint in INDUSTRY_HOTSPOT_LOW_VALUE_PUBLIC_EVENT_ACTIVITY_HINTS)
    return has_public_audience and has_activity_marker


def is_low_value_public_event_record(record: ExternalRecord) -> bool:
    if record.action != "行业热点" and record.source_scope != "行业热点":
        return False
    text = "\n".join(
        [
            record.summary,
            record.content_excerpt,
            record.content_text[:1200] if record.content_text else "",
        ]
    )
    return is_low_value_public_event_text(record.title, text)


def is_generic_navigation_title(title: str) -> bool:
    cleaned = normalize_text(title).strip().lower()
    if not cleaned:
        return True
    generic_titles = {
        "français",
        "english",
        "deutsch",
        "español",
        "português",
        "italiano",
        "images",
        "videos",
        "shopping",
        "maps",
        "search",
        "news",
        "more",
    }
    return cleaned in generic_titles


def extract_links(
    html: str,
    page_url: str,
    extra_selectors: Sequence[str] | None = None,
) -> list[tuple[str, str]]:
    soup = BeautifulSoup(html, "html.parser")
    links: OrderedDict[str, str] = OrderedDict()

    def add_link(raw_href: str, raw_text: str) -> None:
        href = normalize_url(urljoin(page_url, html_lib.unescape(raw_href)))
        if not href.startswith(("http://", "https://")):
            return
        text = normalize_text(raw_text)
        existing_text = links.get(href, "")
        if href not in links or (text and not existing_text):
            links[href] = text

    if extra_selectors:
        for selector in list(dict.fromkeys(extra_selectors)):
            for node in soup.select(selector):
                if node.name == "a" and node.get("href"):
                    add_link(node["href"], node.get_text(" ", strip=True))
                for anchor in node.select("a[href]"):
                    add_link(anchor["href"], anchor.get_text(" ", strip=True))
        if links:
            return list(links.items())

    for anchor in soup.find_all("a", href=True):
        add_link(anchor["href"], anchor.get_text(" ", strip=True))

    raw_markup = html_lib.unescape(html)
    for match in RAW_HTML_ANCHOR_RE.finditer(raw_markup):
        inner_html = match.group("inner")
        inner_text = BeautifulSoup(inner_html, "html.parser").get_text(" ", strip=True)
        add_link(match.group("href"), inner_text)

    return list(links.items())


def is_same_site(url: str, base_url: str, allow_subdomains: bool) -> bool:
    url_host = (urlparse(url).hostname or "").lower()
    base_host = (urlparse(base_url).hostname or "").lower()
    if not url_host or not base_host:
        return False
    if url_host == base_host:
        return True
    if not allow_subdomains:
        return False

    normalized_url_host = url_host[4:] if url_host.startswith("www.") else url_host
    normalized_base_host = base_host[4:] if base_host.startswith("www.") else base_host
    if normalized_url_host == normalized_base_host:
        return True
    return normalized_url_host.endswith(f".{normalized_base_host}")


def is_probable_list_url(url: str) -> bool:
    lower_url = url.lower()
    if ARTICLE_URL_HINT_RE.search(lower_url):
        return False
    hostname = (urlparse(url).hostname or "").lower()
    service_prefixes = {"services", "kjjh", "dxm", "tzxm", "zhpt"}
    if hostname and hostname.split(".", 1)[0] in service_prefixes:
        return True
    return any(token in lower_url for token in LIST_URL_HINTS)


def is_candidate_policy_link(url: str, anchor_text: str) -> bool:
    subject = f"{url} {anchor_text}".lower()
    if is_probable_list_url(url):
        anchor_low = anchor_text.lower()
        strong_anchor_signal = any(
            signal in anchor_low
            for signal in ["关于", "通知", "公告", "公示", "申报", "验收", "指南", "提名", "名单"]
        )
        if not strong_anchor_signal:
            return False
    if any(keyword in subject for keyword in CANDIDATE_LINK_HINTS):
        return True
    if re.search(r"/20\d{2}/\d{1,2}/\d{1,2}/", url):
        return True
    if re.search(r"art_\d+_", url):
        return True
    if ARTICLE_URL_HINT_RE.search(url.lower()):
        return True
    return False


def is_list_page_link(url: str, anchor_text: str) -> bool:
    lower_text = anchor_text.lower()
    lower_url = url.lower()
    if any(hint in anchor_text for hint in LIST_PAGE_HINTS):
        return True
    if "index_" in lower_url or "list" in lower_url or "page=" in lower_url:
        return True
    if lower_text in {">", ">>", "更多"}:
        return True
    return False


def is_probable_listing_page(url: str, title: str) -> bool:
    normalized_title = re.sub(r"[\s_｜|]+", "", title)
    normalized_title_lower = normalized_title.lower()
    if normalized_title_lower in NON_ARTICLE_TITLE_HINTS:
        return True
    if normalized_title in GENERIC_PAGE_TITLES:
        if ARTICLE_URL_HINT_RE.search(url.lower()):
            return False
        return True

    if is_probable_list_url(url):
        lower_url = url.lower()
        if lower_url.endswith("/") or "index" in lower_url or "list" in lower_url:
            return True
    return False


def normalized_hostname(url: str) -> str:
    host = (urlparse(url).hostname or "").lower()
    return host[4:] if host.startswith("www.") else host


def is_disabled_source_url(url: str) -> bool:
    host = normalized_hostname(url)
    if not host:
        return False
    return host in DISABLED_SOURCE_HOSTS or any(host.endswith(f".{blocked_host}") for blocked_host in DISABLED_SOURCE_HOSTS)


def has_strong_policy_title_signal(title: str) -> bool:
    normalized_title = normalize_text(title)
    return any(keyword in normalized_title for keyword in POLICY_TITLE_STRONG_HINTS)


def has_policy_document_title_signal(title: str) -> bool:
    normalized_title = normalize_text(title)
    return any(keyword in normalized_title for keyword in POLICY_TITLE_DOCUMENT_HINTS)


def has_non_policy_title_hint(title: str) -> bool:
    normalized_title = normalize_text(title)
    return any(keyword in normalized_title for keyword in GENERIC_POLICY_NEGATIVE_TITLE_HINTS + NON_POLICY_EVENT_TITLE_HINTS)


def is_blocked_policy_candidate(url: str, anchor_text: str) -> bool:
    title = normalize_text(anchor_text)
    if not title:
        return False
    if is_generic_navigation_title(title):
        return True
    if title in GENERIC_POLICY_NAVIGATION_TITLE_HINTS:
        return True
    host = normalized_hostname(url)
    lower_url = normalize_text(url).lower()
    if not has_policy_document_title_signal(title):
        if has_non_policy_title_hint(title):
            return True
        host_rules = HOST_POLICY_CANDIDATE_BLOCK_RULES.get(host, {})
        if any(keyword in title for keyword in host_rules.get("title_contains", [])):
            return True
        if any(keyword in lower_url for keyword in host_rules.get("url_contains", [])):
            return True
    return False


def is_blocked_policy_article(url: str, title: str, body: str) -> bool:
    normalized_title = normalize_text(title)
    if not normalized_title:
        return False
    host = normalized_hostname(url)
    normalized_body = normalize_text(body)
    text = f"{normalized_title}\n{normalized_body[:1200]}"
    if normalized_title in GENERIC_POLICY_NAVIGATION_TITLE_HINTS and not has_policy_document_title_signal(normalized_title):
        return True
    if has_non_policy_title_hint(normalized_title) and not has_policy_document_title_signal(normalized_title):
        return True
    if host == "jnsti.jinan.gov.cn":
        if any(keyword in text for keyword in ["汇编", "警示教育"]):
            return True
        if any(keyword in normalized_title for keyword in ["会议", "召开", "培训"]) and not has_policy_document_title_signal(normalized_title):
            return True
    if any(keyword in normalized_title for keyword in NON_POLICY_EVENT_TITLE_HINTS) and not has_policy_document_title_signal(normalized_title):
        return True
    return False


def extract_title(soup: BeautifulSoup, extra_selectors: Sequence[str] | None = None) -> str:
    selector_groups: list[list[str]] = []
    if extra_selectors:
        selector_groups.append(list(dict.fromkeys(extra_selectors)))
    selector_groups.append(["h1", "h2", "title", ".article-title", ".bt", "#title"])

    for selectors in selector_groups:
        title_candidates: list[str] = []
        for selector in selectors:
            for node in soup.select(selector):
                text = normalize_text(node.get_text(" ", strip=True))
                if text and len(text) <= 160:
                    title_candidates.append(text)
        if title_candidates:
            return max(title_candidates, key=len)[:150]

    title_candidates = []
    for meta in soup.find_all("meta"):
        keys = " ".join([str(meta.get("name", "")), str(meta.get("property", ""))]).lower()
        if any(key in keys for key in ["title", "og:title", "weibo:article:title"]):
            meta_title = normalize_text(str(meta.get("content", "")))
            if meta_title:
                title_candidates.append(meta_title)
    if not title_candidates:
        return ""
    return max(title_candidates, key=len)[:150]


def extract_main_text(soup: BeautifulSoup, extra_selectors: Sequence[str] | None = None) -> str:
    soup = BeautifulSoup(str(soup), "html.parser")
    for bad_tag in soup(["script", "style", "noscript"]):
        bad_tag.extract()

    candidates: list[str] = []
    selectors = [
        "article",
        "#article",
        "#content",
        "#zoom",
        ".article",
        ".content",
        ".article-content",
        ".detail-content",
        ".news-content",
        ".main-content",
        ".TRS_Editor",
    ]
    if extra_selectors:
        selectors = list(dict.fromkeys(list(extra_selectors) + selectors))

    for selector in selectors:
        for node in soup.select(selector):
            text = normalize_text(node.get_text(" ", strip=True))
            if len(text) >= 60:
                candidates.append(text)

    if not candidates:
        body = soup.body.get_text(" ", strip=True) if soup.body else soup.get_text(" ", strip=True)
        return normalize_text(body)

    return max(candidates, key=len)


def iter_publish_meta_contents(soup: BeautifulSoup) -> list[str]:
    preferred: list[str] = []
    regular: list[str] = []
    fallback: list[str] = []

    for meta in soup.find_all("meta"):
        keys = " ".join(
            [
                str(meta.get("name", "")),
                str(meta.get("property", "")),
                str(meta.get("itemprop", "")),
                str(meta.get("http-equiv", "")),
            ]
        ).lower()
        content = str(meta.get("content", ""))
        if not content:
            continue
        if not any(key in keys for key in ["publish", "pub", "date", "time", "created", "issued"]):
            continue

        if "pubdate" in keys:
            preferred.append(content)
        elif any(key in keys for key in ["maketime", "effectivetime", "created", "create", "modified", "update"]):
            fallback.append(content)
        elif any(key in keys for key in ["published", "publish", "pub", "issued"]):
            regular.append(content)
        else:
            fallback.append(content)

    return preferred + regular + fallback


def extract_publish_date(soup: BeautifulSoup, url: str, html: str) -> date | None:
    candidates: list[str] = []

    for content in iter_publish_meta_contents(soup):
        candidates.append(content)

    for node in soup.find_all(["time", "span", "div", "p"]):
        text = normalize_text(node.get_text(" ", strip=True))
        if len(text) > 90 or len(text) < 4:
            continue
        if any(tag in text for tag in ["发布时间", "发布日期", "发布", "日期", "时间", "成文日期"]):
            candidates.append(text)

    candidates.extend([url, html[:12000]])

    for text in candidates:
        parsed = extract_date_from_text(text)
        if parsed:
            return parsed
    return None


def extract_datetime_from_text(text: str) -> datetime | None:
    match = DATETIME_RE.search(text)
    if not match:
        return None
    year, month, day, hour, minute, second = match.groups()
    try:
        return datetime(
            int(year),
            int(month),
            int(day),
            int(hour),
            int(minute),
            int(second or 0),
            tzinfo=LOCAL_TZ,
        )
    except ValueError:
        return None


def extract_publish_datetime(soup: BeautifulSoup, url: str, html: str) -> datetime | None:
    candidates: list[str] = []

    for content in iter_publish_meta_contents(soup):
        candidates.append(content)

    for node in soup.find_all(["time", "span", "div", "p"]):
        text = normalize_text(node.get_text(" ", strip=True))
        if len(text) > 120 or len(text) < 8:
            continue
        if any(tag in text for tag in ["发布时间", "发布日期", "发布", "日期", "时间", "成文日期"]):
            candidates.append(text)

    candidates.extend([url, html[:12000]])

    for text in candidates:
        parsed = extract_datetime_from_text(text)
        if parsed:
            return parsed
    return None


def extract_date_from_text(text: str) -> date | None:
    match = DATE_RE.search(text)
    if not match:
        return None

    year, month, day = match.groups()
    try:
        return date(int(year), int(month), int(day))
    except ValueError:
        return None


def extract_deadline_info(title: str, body: str) -> tuple[date | None, str]:
    text = f"{title}\n{body}"
    match = DEADLINE_RE.search(text)
    if match:
        raw_text = normalize_text(match.group(0))
        return extract_date_from_text(match.group(1)), raw_text

    sentences = split_sentences(text)
    for sentence in sentences:
        if any(word in sentence for word in ["截止", "截至", "受理至", "截止时间"]):
            deadline_date = extract_date_from_text(sentence)
            return deadline_date, sentence[:80]
    return None, "未明确"


def extract_apply_time(title: str, body: str, publish_date: date | None) -> str:
    text = f"{title}\n{body}"
    match = APPLY_TIME_RE.search(text)
    if match:
        return normalize_text(match.group(1))

    range_match = DATE_RANGE_RE.search(text)
    if range_match:
        return normalize_text(range_match.group(1))

    if publish_date:
        return f"未明确（参考发布时间：{publish_date.isoformat()}）"
    return "未明确"


def extract_program_name(title: str, body: str) -> str:
    samples = [title, body[:800]]
    patterns = [
        r"关于(?:组织)?开展(.{4,70}?)(?:申报|征集|认定|验收|推荐|遴选|有关事项|工作的通知)",
        r"(.{4,70}?专项)(?:申报|征集|认定|验收|推荐|遴选)",
        r"(.{4,70}?项目)(?:申报|征集|认定|验收|推荐|遴选)",
        r"(.{4,70}?计划)(?:申报|征集|认定|验收|推荐|遴选)",
    ]
    for sample in samples:
        for pattern in patterns:
            match = re.search(pattern, sample)
            if match:
                return clean_program_name(match.group(1))

    fallback = clean_program_name(
        re.sub(r"^(关于|通知|公告|公示|转发|印发|发布)+", "", title).strip("：:，,。")
    )
    return fallback if fallback else "未明确专项"


def clean_program_name(text: str) -> str:
    cleaned = normalize_text(text)
    cleaned = re.sub(r"^(组织|开展|做好|申报|验收|实施)", "", cleaned)
    cleaned = cleaned.strip("：:，,。")
    return cleaned[:80] if cleaned else "未明确专项"


def split_sentences(text: str) -> list[str]:
    parts = re.split(r"[。！？；;\n]+", text)
    return [normalize_text(part) for part in parts if normalize_text(part)]


def extract_requirement_summary(body: str) -> str:
    sentences = split_sentences(body)
    selected: list[str] = []

    for sentence in sentences:
        if any(keyword in sentence for keyword in REQUIREMENT_HINTS):
            selected.append(sentence[:90])
        if len(selected) >= 3:
            break

    if not selected:
        backup_hints = ["申报材料", "网上填报", "推荐程序", "提交", "申报单位"]
        for sentence in sentences:
            if any(keyword in sentence for keyword in backup_hints):
                selected.append(sentence[:90])
            if len(selected) >= 2:
                break

    if not selected:
        return "原文未提炼到明确申报条件，请查看通知正文要求。"
    return "；".join(selected)


def build_analysis_summary(
    source_name: str,
    category: str,
    action: str,
    topics: list[str],
    program_name: str,
    apply_time: str,
    deadline_text: str,
    requirement_summary: str,
) -> str:
    topic_text = "、".join(topics) if topics else "相关技术主题未显式命中"
    parts = [
        f"主管部门为{source_name}",
        f"属于{category}类{action}事项",
        f"重点关联主题：{topic_text}",
        f"专项方向：{program_name}",
        f"申报时间：{apply_time}",
        f"截止信息：{deadline_text}",
        f"申报要求摘要：{requirement_summary}",
    ]
    summary = "；".join(parts)
    return summary[:280] + ("..." if len(summary) > 280 else "")


def count_hits(text: str, keywords: Iterable[str]) -> int:
    text_lower = text.lower()
    score = 0
    for keyword in keywords:
        if keyword.isascii():
            lowered_keyword = keyword.lower()
            if len(lowered_keyword) <= 3:
                pattern = rf"(?<![a-z0-9]){re.escape(lowered_keyword)}(?![a-z0-9])"
                score += len(re.findall(pattern, text_lower))
            else:
                score += text_lower.count(lowered_keyword)
        else:
            score += text.count(keyword)
    return score


def classify_category(title: str, body: str) -> str:
    text = f"{title}\n{body}"
    scores: dict[str, int] = {
        category: count_hits(text, keywords) for category, keywords in CATEGORY_RULES.items()
    }
    best_category, best_score = max(scores.items(), key=lambda entry: entry[1])
    if best_score == 0:
        if "管理办法" in text or "资金管理" in text or "经费管理" in text:
            return "项目管理政策"
        if "验收" in text:
            return "项目"
        if "资质" in text or "认定" in text:
            return "资质"
        if "平台" in text or "实验室" in text:
            return "平台"
        if "奖励" in text or "补贴" in text:
            return "奖励"
        return "项目"
    return best_category


def classify_action(title: str, body: str) -> str:
    text = f"{title}\n{body}"
    for action, keywords in ACTION_RULES:
        if any(keyword in text for keyword in keywords):
            return action
    return "其他"


EXTRA_TOPIC_RULES: dict[str, list[str]] = {
    "服务器": ["服务器", "AI服务器", "GPU服务器", "机架服务器", "刀片服务器", "智算中心", "算力中心", "data center server"],
    "人工智能": ["人工智能", "大模型", "大语言模型", "多模态", "AIGC", "Agent", "RAG", "推理模型", "训练模型"],
    "云计算": ["云计算", "云原生", "容器", "Kubernetes", "私有云", "公有云", "混合云", "cloud native"],
    "通信": ["通信", "5G", "6G", "数据中心网络", "交换机", "光模块", "InfiniBand", "RoCE", "以太网"],
    "存储": ["存储", "分布式存储", "对象存储", "块存储", "文件存储", "NVMe", "NVMe-oF", "Ceph"],
    "散热": ["散热", "液冷", "浸没式液冷", "冷板", "风液混合", "热管理", "PUE"],
    "芯片": ["芯片", "GPU", "CPU", "NPU", "DPU", "HBM", "chiplet", "RISC-V", "ARM", "x86"],
    "集成电路": ["集成电路", "IC", "半导体", "先进封装", "晶圆", "EDA", "IP核"],
    "自动驾驶": ["汽车自动驾驶", "自动驾驶", "智能驾驶", "高阶智驾", "无人驾驶", "车路协同", "辅助驾驶"],
    "汽车芯片": ["汽车芯片", "车规芯片", "车载芯片", "座舱芯片", "智驾芯片", "域控制器", "车规级"],
    "机器人": ["机器人", "具身智能", "人形机器人", "机器人散热", "机器人热管理", "运动控制", "灵巧手"],
    "高校科研成果": ["高校", "大学", "实验室", "研究团队", "研究成果", "论文发表", "成果转化"],
}


MEDICAL_HEALTH_POLICY_EXCLUDE_KEYWORDS = [
    "医疗卫生",
    "医疗健康",
    "卫生健康",
    "医药卫生",
    "医学科研",
    "医疗机构",
    "医疗器械",
    "医疗服务",
    "临床研究",
    "临床医学",
    "公共卫生",
    "疾病预防",
    "疾控",
    "医院",
    "护理",
    "中医药",
    "药品",
    "医保",
    "医务",
]


def is_medical_health_policy_text(*parts: str) -> bool:
    normalized_parts = [normalize_text(part) for part in parts if normalize_text(part)]
    if not normalized_parts:
        return False
    lead_text = " ".join(part[:240] for part in normalized_parts[:2])
    if any(keyword in lead_text for keyword in MEDICAL_HEALTH_POLICY_EXCLUDE_KEYWORDS):
        return True
    if len(normalized_parts) <= 2:
        return False
    trailing_text = " ".join(part[:800] for part in normalized_parts[2:])
    return count_hits(trailing_text, MEDICAL_HEALTH_POLICY_EXCLUDE_KEYWORDS) >= 4


def is_excluded_policy_item(item: PolicyItem) -> bool:
    if is_medical_health_policy_text(
        item.title,
        item.category,
        item.action,
        item.department,
        item.program_name,
        item.requirement_summary,
        item.analysis_summary,
        item.body_excerpt,
        item.body_text,
        " ".join(item.topics),
    ):
        return True
    return is_positive_case_list_publicity_text(
        item.title,
        item.program_name,
        item.requirement_summary,
        item.analysis_summary,
        item.body_excerpt,
        item.body_text,
    )


def classify_topics(title: str, body: str) -> list[str]:
    text = f"{title}\n{body}"
    topics: list[str] = []
    for topic, keywords in TOPIC_RULES.items():
        if count_hits(text, keywords) > 0:
            topics.append(topic)
    for topic, keywords in EXTRA_TOPIC_RULES.items():
        if topic in topics:
            continue
        if count_hits(text, keywords) > 0:
            topics.append(topic)
    return topics


def compute_relevance_score(policy_signal: int, topics: list[str]) -> int:
    topic_signal = len(topics) * 3
    return policy_signal + topic_signal


def dedupe_items(items: list[PolicyItem]) -> list[PolicyItem]:
    seen: set[str] = set()
    result: list[PolicyItem] = []
    for item in sorted(items, key=lambda i: (i.publish_date or date.min), reverse=True):
        if is_excluded_policy_item(item):
            continue
        title_key = re.sub(r"\s+", "", item.title.lower())
        key = f"{title_key}|{item.url}"
        if key in seen:
            continue
        seen.add(key)
        result.append(item)
    return result


def filter_items(
    items: list[PolicyItem],
    as_of: date,
    topic_filter: bool = True,
    require_publish_date: bool = True,
) -> list[PolicyItem]:
    filtered: list[PolicyItem] = []
    for item in items:
        if is_excluded_policy_item(item):
            continue
        if is_excluded_wechat_policy_item(item):
            continue
        if require_publish_date and item.publish_date is None:
            continue
        if item.publish_date and item.publish_date > as_of:
            continue
        if topic_filter and not item.topics:
            continue
        if item.policy_signal <= 0:
            continue
        filtered.append(item)
    return filtered


def get_time_windows(as_of: date) -> list[tuple[str, date, date]]:
    return [
        ("今天", as_of - timedelta(days=1), as_of),
    ]


def in_window(item_date: date | None, start: date, end: date) -> bool:
    if not item_date:
        return False
    return start <= item_date < end


def summarize_counter(counter: Counter, top_n: int = 5) -> str:
    if not counter:
        return "无"
    return "，".join(f"{name}({count})" for name, count in counter.most_common(top_n))


def get_report_date(as_of: date) -> date:
    return as_of


def build_period_report_filename_stem(label: str, date_tag: str) -> str:
    if label == "今天":
        return f"科研信息简报_{date_tag}"
    return f"科研信息简报_{label}_{date_tag}"


def is_china_workday(day: date) -> bool:
    if day in CHINA_2026_ADJUSTED_WORKDAYS:
        return True
    if day in CHINA_2026_PUBLIC_HOLIDAYS:
        return False
    return day.weekday() < 5


def previous_china_workday(day_before_end: date) -> date:
    candidate = day_before_end
    while not is_china_workday(candidate):
        candidate -= timedelta(days=1)
    return candidate


def get_report_window(as_of: date) -> tuple[datetime, datetime]:
    end = datetime(
        as_of.year,
        as_of.month,
        as_of.day,
        REPORT_WINDOW_END_HOUR,
        REPORT_WINDOW_END_MINUTE,
        0,
        tzinfo=LOCAL_TZ,
    )
    start_day = previous_china_workday(as_of - timedelta(days=1))
    start = datetime(
        start_day.year,
        start_day.month,
        start_day.day,
        REPORT_WINDOW_END_HOUR,
        REPORT_WINDOW_END_MINUTE,
        0,
        tzinfo=LOCAL_TZ,
    )
    return start, end


def parse_beijing_datetime(datetime_str: str) -> datetime:
    normalized = normalize_text(datetime_str)
    if not normalized:
        raise ValueError("缺少北京时间窗口参数。")
    parsed = datetime.strptime(normalized, "%Y-%m-%d %H:%M:%S")
    return parsed.replace(tzinfo=LOCAL_TZ)


def latest_complete_report_window(now: datetime | None = None) -> tuple[datetime, datetime]:
    current = now.astimezone(LOCAL_TZ) if now else datetime.now(LOCAL_TZ)
    today_anchor = current.replace(
        hour=REPORT_WINDOW_END_HOUR,
        minute=REPORT_WINDOW_END_MINUTE,
        second=0,
        microsecond=0,
    )
    end = today_anchor if current >= today_anchor else today_anchor - timedelta(days=1)
    return get_report_window(end.date())


def resolve_report_window(
    as_of_str: str | None,
    window_start_str: str | None,
    window_end_str: str | None,
    now: datetime | None = None,
) -> tuple[datetime, datetime, date]:
    if bool(window_start_str) != bool(window_end_str):
        raise ValueError("必须同时提供 --window-start 与 --window-end。")
    if window_start_str and window_end_str:
        start = parse_beijing_datetime(window_start_str)
        end = parse_beijing_datetime(window_end_str)
        if end <= start:
            raise ValueError("报告窗口结束时间必须晚于开始时间。")
        return start, end, end.date()
    if as_of_str:
        as_of = resolve_as_of(as_of_str)
        start, end = get_report_window(as_of)
        return start, end, get_report_date(as_of)
    start, end = latest_complete_report_window(now=now)
    return start, end, end.date()


def get_report_period_windows(as_of: date) -> list[tuple[str, datetime, datetime]]:
    windows: list[tuple[str, datetime, datetime]] = []
    start, end = get_report_window(as_of)
    for label, _days in REPORT_PERIODS:
        windows.append((label, start, end))
    return windows


def format_window_label(start: datetime, end: datetime) -> str:
    return f"{start.strftime('%Y-%m-%d %H:%M')} 至 {end.strftime('%Y-%m-%d %H:%M')}"


def build_public_search_url(query_text: str, engine: str) -> str:
    if engine == "google_web":
        return f"https://www.google.com/search?q={requests.utils.quote(query_text)}&hl=zh-CN"
    return f"https://www.bing.com/search?q={requests.utils.quote(query_text)}"


def decode_search_result_url(base_url: str, href: str) -> str:
    if not href:
        return ""
    absolute = urljoin(base_url, href)
    base_host = (urlparse(base_url).hostname or "").lower()
    parsed = urlparse(absolute)
    if "google." in base_host and parsed.path == "/url":
        real_url = parse_qs(parsed.query).get("q", [""])[0]
        if real_url:
            return normalize_url(real_url)
    return normalize_url(absolute)


def infer_publisher_from_url(url: str, fallback: str = "") -> str:
    hostname = (urlparse(url).hostname or "").lower()
    for host_hint, publisher in PUBLISHER_HOST_MAP.items():
        if host_hint in hostname:
            return publisher
    return fallback or hostname or "-"


def parse_search_results_from_html(base_url: str, html_text: str, max_results: int) -> list[tuple[str, str, str, date | None]]:
    soup = BeautifulSoup(html_text, "html.parser")
    results: list[tuple[str, str, str, date | None]] = []
    base_host = (urlparse(base_url).hostname or "").lower()

    if "bing.com" in base_url:
        for node in soup.select("li.b_algo"):
            anchor = node.select_one("h2 a")
            if not anchor:
                continue
            href = decode_search_result_url(base_url, anchor.get("href", ""))
            title = normalize_text(anchor.get_text(" ", strip=True))
            if is_generic_navigation_title(title) or is_search_engine_landing_url(href):
                continue
            if is_disabled_source_url(href):
                continue
            snippet = normalize_text(node.get_text(" ", strip=True))
            pub_date = extract_date_from_text(snippet) or extract_date_from_text(href)
            if title and href.startswith(("http://", "https://")):
                results.append((title, href, snippet[:220], pub_date))
            if len(results) >= max_results:
                return results

    if "google." in base_url:
        for node in soup.select("div#search a"):
            href = decode_search_result_url(base_url, node.get("href", ""))
            title = normalize_text(node.get_text(" ", strip=True))
            if not href.startswith(("http://", "https://")):
                continue
            if is_generic_navigation_title(title) or is_search_engine_landing_url(href):
                continue
            if is_disabled_source_url(href):
                continue
            if any(skip in href.lower() for skip in ["google.com", "accounts.google", "/settings/"]):
                continue
            if len(title) < 8:
                continue
            snippet = normalize_text(node.parent.get_text(" ", strip=True))[:220] if node.parent else title[:220]
            pub_date = extract_date_from_text(snippet) or extract_date_from_text(href)
            results.append((title, href, snippet, pub_date))
            if len(results) >= max_results:
                return results

    for anchor in soup.find_all("a", href=True):
        href = decode_search_result_url(base_url, anchor["href"])
        title = normalize_text(anchor.get_text(" ", strip=True))
        if len(title) < 8:
            continue
        if not href.startswith(("http://", "https://")):
            continue
        if is_generic_navigation_title(title) or is_search_engine_landing_url(href):
            continue
        if is_disabled_source_url(href):
            continue
        href_host = (urlparse(href).hostname or "").lower()
        if href_host == base_host:
            continue
        if any(skip in href.lower() for skip in ["javascript:", "login", "passport", "#"]):
            continue
        snippet = normalize_text(anchor.parent.get_text(" ", strip=True))[:220]
        pub_date = extract_date_from_text(snippet) or extract_date_from_text(href)
        results.append((title, href, snippet, pub_date))
        if len(results) >= max_results:
            break
    return results


def fetch_search_results_with_requests(
    query_url: str,
    max_results: int,
) -> list[tuple[str, str, str, date | None]]:
    session = build_direct_requests_session(query_url)
    try:
        response = session.get(query_url, timeout=20)
        if response.status_code >= 400:
            return []
        if response.encoding in (None, "ISO-8859-1"):
            response.encoding = response.apparent_encoding or "utf-8"
        if "patents.google.com" in query_url:
            return parse_google_patents_results_from_html(response.text, max_results)
        return parse_search_results_from_html(query_url, response.text, max_results)
    except Exception:
        return []
    finally:
        session.close()


def extract_meta_description(soup: BeautifulSoup) -> str:
    for meta in soup.find_all("meta"):
        keys = " ".join([str(meta.get("name", "")), str(meta.get("property", ""))]).lower()
        if any(key in keys for key in ["description", "og:description", "twitter:description"]):
            content = normalize_text(str(meta.get("content", "")))
            if len(content) >= 30:
                return content[:240]
    return ""


def extract_canonical_url(soup: BeautifulSoup, fallback_url: str) -> str:
    candidates: list[str] = []
    for link in soup.find_all("link", href=True):
        rel = " ".join(str(item).lower() for item in link.get("rel", []))
        if "canonical" in rel:
            candidates.append(urljoin(fallback_url, str(link.get("href", ""))))
    for meta in soup.find_all("meta"):
        keys = " ".join([str(meta.get("name", "")), str(meta.get("property", ""))]).lower()
        if any(key in keys for key in ["og:url", "twitter:url"]):
            candidates.append(urljoin(fallback_url, str(meta.get("content", ""))))
    for candidate in candidates:
        normalized = normalize_url(candidate)
        if normalized.startswith(("http://", "https://")):
            return normalized
    return normalize_url(fallback_url)


def is_candidate_industry_media_link(url: str, anchor_text: str) -> bool:
    normalized_url = normalize_url(url)
    normalized_text = normalize_text(anchor_text)
    lower_text = normalized_text.lower()
    lower_url = normalized_url.lower()
    if not normalized_url.startswith(("http://", "https://")):
        return False
    if is_search_engine_landing_url(normalized_url) or is_generic_navigation_title(normalized_text):
        return False
    if is_probable_list_url(normalized_url) and not ARTICLE_URL_HINT_RE.search(lower_url):
        return False
    if len(normalized_text) < 12:
        return False
    article_path_hints = [
        "/news/",
        "/story/",
        "/stories/",
        "/article/",
        "/articles/",
        "/blog/",
        "/press-release",
        "/press/",
        "/research/",
    ]
    if ARTICLE_URL_HINT_RE.search(lower_url):
        return True
    if re.search(r"/20\d{2}/\d{2}/\d{2}/", lower_url):
        return True
    if any(hint in lower_url for hint in article_path_hints):
        return True
    if any(hint.lower() in lower_text for hint in INDUSTRY_HOTSPOT_HINTS):
        return True
    return False


def collect_industry_records_from_source_pages(
    max_records_per_site: int = 2,
    timeout_sec: int = 20,
) -> tuple[list[ExternalRecord], list[CrawlFailure]]:
    session = build_direct_requests_session()
    records: list[ExternalRecord] = []
    failures: list[CrawlFailure] = []
    seen_links: set[str] = set()

    def push_failure(source_name: str, stage: str, url: str, error: str) -> None:
        failures.append(
            CrawlFailure(
                source_type="外部扩展采集",
                source_name=source_name,
                stage=stage,
                url=url,
                error=error[:300],
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy=default_before_strategy(stage),
                failure_attribution=infer_failure_attribution(stage, error),
            )
        )

    for site_name, site_url in INDUSTRY_OFFICIAL_MEDIA_SITES:
        if should_skip_direct_industry_home_fetch(site_name, site_url):
            continue
        try:
            response = session.get(site_url, timeout=timeout_sec)
            if response.status_code >= 400:
                push_failure(site_name, "industry_site_home", site_url, f"http status {response.status_code}")
                continue
            if response.encoding in (None, "ISO-8859-1"):
                response.encoding = response.apparent_encoding or "utf-8"
            html_text = response.text
        except Exception as exc:
            push_failure(site_name, "industry_site_home", site_url, str(exc))
            continue

        candidates: list[tuple[str, str]] = []
        for href, text in extract_links(html_text, site_url):
            if href in seen_links:
                continue
            if not is_same_site(href, site_url, True):
                continue
            if not is_candidate_industry_media_link(href, text):
                continue
            candidates.append((href, text))

        site_hits = 0
        for href, text in candidates:
            if site_hits >= max_records_per_site:
                break
            try:
                article_response = session.get(href, timeout=timeout_sec)
                if article_response.status_code >= 400:
                    push_failure(site_name, "industry_site_article", href, f"http status {article_response.status_code}")
                    continue
                if article_response.encoding in (None, "ISO-8859-1"):
                    article_response.encoding = article_response.apparent_encoding or "utf-8"
                article_html = article_response.text
                soup = BeautifulSoup(article_html, "html.parser")
                final_url = extract_canonical_url(soup, article_response.url or href)
                title = extract_title(soup) or text
                if is_generic_navigation_title(title) or is_probable_listing_page(final_url, title):
                    continue
                summary = extract_meta_description(soup)
                main_text = extract_main_text(soup)
                if not summary:
                    summary = first_sentence(main_text, 220)
                if len(normalize_text(summary)) < 30:
                    continue
                publish_date = extract_publish_date(soup, final_url, article_html)
                publish_at = extract_publish_datetime(soup, final_url, article_html)
                record = make_industry_external_record(
                    title=title,
                    url=final_url,
                    summary=summary,
                    publish_date=publish_date,
                    channel=f"DirectSite+{site_name}",
                )
                record.publish_at = publish_at or record.publish_at
                record.content_excerpt = normalize_text(main_text)[:900]
                record.report_link_verified = is_specific_report_url(final_url, title)
                record.strategy_used = ["官方网站直抓", "列表页链接抽取", "正文页回访", site_name]
                if not record.topics:
                    continue
                records.append(record)
                seen_links.add(final_url)
                site_hits += 1
            except Exception as exc:
                push_failure(site_name, "industry_site_article", href, str(exc))

    return records, failures


def build_playwright_context(browser: Any, cookie_dir: Path | None):
    context_kwargs = {
        "ignore_https_errors": True,
        "locale": "zh-CN",
        "user_agent": DEFAULT_USER_AGENT,
        "viewport": {"width": 1440, "height": 900},
    }
    storage_state_path = cookie_dir / "storage_state.json" if cookie_dir else None
    if storage_state_path and storage_state_path.exists():
        context_kwargs["storage_state"] = str(storage_state_path)
    context = browser.new_context(**context_kwargs)
    context.add_init_script(PLAYWRIGHT_STEALTH_INIT_SCRIPT)
    if cookie_dir and cookie_dir.exists():
        for cookie_file in cookie_dir.glob("*.cookies.json"):
            try:
                payload = json.loads(cookie_file.read_text(encoding="utf-8"))
            except Exception:
                continue
            cookies = payload if isinstance(payload, list) else payload.get("cookies", [])
            if isinstance(cookies, list):
                try:
                    context.add_cookies(cookies)
                except Exception:
                    continue
    return context


def build_playwright_launch_kwargs(headless: bool) -> dict[str, Any]:
    return {
        "headless": headless,
        "args": list(PLAYWRIGHT_DIRECT_NETWORK_ARGS),
    }


def resolve_wechat_token(url: str, html_text: str = "") -> str:
    sources = [normalize_text(url), normalize_text(html_text)]
    for source in sources:
        if not source:
            continue
        match = re.search(r"(?:[?&]|\\b)token=(\d+)", source)
        if match:
            return match.group(1)
    return ""


def build_requests_session_from_storage_state(storage_state: dict[str, Any]) -> Session:
    session = build_direct_requests_session("https://mp.weixin.qq.com/")
    for cookie in storage_state.get("cookies", []) if isinstance(storage_state, dict) else []:
        if not isinstance(cookie, dict):
            continue
        name = normalize_text(cookie.get("name", ""))
        value = normalize_text(cookie.get("value", ""))
        domain = normalize_text(cookie.get("domain", ""))
        path = normalize_text(cookie.get("path", "/")) or "/"
        if not name:
            continue
        session.cookies.set(name, value, domain=domain or None, path=path)
    return session


def is_js_cookie_challenge_html(html_text: str) -> bool:
    lowered = (html_text or "").lower()
    if not lowered:
        return False
    return "document.cookie" in lowered and (
        "__jsl_clearance_s" in lowered or "__jsluid_s" in lowered
    )


def filter_host_cookies_for_url(cookies: Sequence[dict[str, Any]], target_url: str) -> list[dict[str, Any]]:
    hostname = (urlparse(normalize_url(target_url)).hostname or "").lower().strip()
    if not hostname:
        return []
    matched: list[dict[str, Any]] = []
    for cookie in cookies:
        if not isinstance(cookie, dict):
            continue
        domain = normalize_text(cookie.get("domain", "")).lstrip(".").lower()
        if not domain:
            continue
        if hostname == domain or hostname.endswith(f".{domain}"):
            matched.append(cookie)
    return matched


def persist_host_cookies_for_url(cookie_dir: Path | None, target_url: str, cookies: Sequence[dict[str, Any]]) -> None:
    if not cookie_dir:
        return
    hostname = (urlparse(normalize_url(target_url)).hostname or "").lower().strip()
    if not hostname:
        return
    matched = filter_host_cookies_for_url(cookies, target_url)
    if not matched:
        return
    cookie_dir.mkdir(parents=True, exist_ok=True)
    cookie_path = cookie_dir / f"{hostname}.cookies.json"
    cookie_path.write_text(json.dumps(matched, ensure_ascii=False, indent=2), encoding="utf-8")


def run_wechat_login(cookie_dir: Path, timeout_sec: int = 180) -> Path:
    from playwright.sync_api import sync_playwright

    cookie_dir.mkdir(parents=True, exist_ok=True)
    storage_state_path = cookie_dir / "storage_state.json"
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=False))
        context = browser.new_context(locale="zh-CN", user_agent=DEFAULT_USER_AGENT, viewport={"width": 1440, "height": 900})
        page = context.new_page()
        page.goto("https://mp.weixin.qq.com/", wait_until="domcontentloaded", timeout=30000)
        deadline = time.time() + max(30, timeout_sec)
        logged_in = False
        while time.time() < deadline:
            current_url = page.url or ""
            if "/cgi-bin/" in current_url and resolve_wechat_token(current_url):
                logged_in = True
                break
            page.wait_for_timeout(1500)
        if not logged_in:
            context.close()
            browser.close()
            raise TimeoutError("等待微信公众平台扫码登录超时，未检测到后台首页 token。")
        context.storage_state(path=str(storage_state_path))
        context.close()
        browser.close()
    return storage_state_path


def check_wechat_login_state(cookie_dir: Path, timeout_sec: int = 20) -> bool:
    storage_state_path = cookie_dir / "storage_state.json"
    if not storage_state_path.exists():
        return False
    try:
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        LOGGER.warning("Playwright 不可用，无法检查微信公众号登录态：%s", exc)
        return False

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)
            page = context.new_page()
            page.goto("https://mp.weixin.qq.com/", wait_until="domcontentloaded", timeout=30000)
            deadline = time.time() + max(5, timeout_sec)
            token = ""
            while time.time() < deadline:
                html_text = ""
                try:
                    html_text = page.content()
                except Exception:
                    html_text = ""
                token = resolve_wechat_token(page.url or "", html_text)
                if token:
                    break
                page.wait_for_timeout(1000)
            context.close()
            browser.close()
            return bool(token)
    except Exception as exc:
        LOGGER.warning("微信公众号登录态检查失败：%s", exc)
        return False


def normalize_wechat_article_url(url: str) -> str:
    normalized = normalize_url(url)
    if normalized.startswith("http://mp.weixin.qq.com/"):
        return "https://" + normalized[len("http://") :]
    return normalized


def choose_wechat_search_match(accounts: list[dict[str, Any]], target_name: str) -> dict[str, Any] | None:
    normalized_target = normalize_text(target_name).lower()
    best_match: dict[str, Any] | None = None
    best_score = -1
    for account in accounts:
        nickname = normalize_text(account.get("nickname") or account.get("nick_name") or account.get("name"))
        alias = normalize_text(account.get("alias", ""))
        score = 0
        for value in [nickname, alias]:
            lowered = value.lower()
            if not lowered:
                continue
            if lowered == normalized_target:
                score = max(score, 4)
            elif normalized_target in lowered or lowered in normalized_target:
                score = max(score, 3)
        if account.get("fakeid"):
            score += 1
        if score > best_score:
            best_score = score
            best_match = account
    return best_match if best_score > 0 else None


def fetch_wechat_backend_json(session: Session, path: str, params: dict[str, Any]) -> dict[str, Any]:
    response = session.get(
        f"https://mp.weixin.qq.com/{path.lstrip('/')}",
        params=params,
        timeout=30,
        headers=build_browser_headers("https://mp.weixin.qq.com/"),
    )
    response.raise_for_status()
    payload = response.json()
    if not isinstance(payload, dict):
        raise ValueError("微信公众号后台接口未返回 JSON 对象")
    base_resp = payload.get("base_resp") if isinstance(payload.get("base_resp"), dict) else {}
    if int(base_resp.get("ret", 0) or 0) not in {0, -6}:
        raise ValueError(f"微信公众号后台返回错误: {payload}")
    return payload


def parse_wechat_article_timestamp(article: dict[str, Any]) -> datetime | None:
    for key in ["update_time", "updateTime", "create_time", "createTime"]:
        value = article.get(key)
        if value in (None, ""):
            continue
        try:
            timestamp = int(value)
        except Exception:
            continue
        if timestamp > 0:
            return datetime.fromtimestamp(timestamp, tz=LOCAL_TZ)
    return None


def wechat_article_matches_account(
    account: WeChatAccountConfig,
    title: str,
    summary: str,
    global_keywords: Sequence[str] | None = None,
) -> bool:
    text = normalize_text(f"{title} {summary}")
    if not text:
        return False
    keywords = account.normalized_keywords()
    if keywords and any(keyword in text for keyword in keywords):
        return True
    if global_keywords:
        normalized_global = dedupe_keyword_values(global_keywords)
        if any(keyword in text for keyword in normalized_global):
            return True
    if account.scope == "case_repost":
        return any(keyword in text for keyword in FUNDING_CASE_KEYWORDS + CASE_NEGATIVE_HINTS)
    return bool(classify_topics(title, summary))


def has_negative_case_signal_text(text: str) -> bool:
    normalized = normalize_text(text)
    if not normalized:
        return False
    negative_case_keywords = (
        list(FUNDING_CASE_KEYWORDS)
        + list(CASE_NEGATIVE_HINTS)
        + ["科研诚信", "学术不端", "红线", "处理决定", "负面清单"]
    )
    return any(keyword in normalized for keyword in negative_case_keywords)


def has_case_signal_text(text: str) -> bool:
    return has_negative_case_signal_text(text)


def is_research_integrity_case_text(*parts: str) -> bool:
    text = normalize_text(" ".join(part for part in parts if part))
    if not text:
        return False
    if not any(keyword in text for keyword in RESEARCH_INTEGRITY_THEME_HINTS):
        return False
    misconduct_hits = sum(1 for keyword in RESEARCH_INTEGRITY_MISCONDUCT_HINTS if keyword in text)
    has_case_context = any(keyword in text for keyword in RESEARCH_INTEGRITY_CASE_CONTEXT_HINTS)
    has_negative_case_signal = any(
        keyword in text
        for keyword in CASE_NEGATIVE_HINTS + ["案例解读", "典型问题", "以案为戒", "惩戒后果", "警示视频"]
    )
    return has_case_context or misconduct_hits >= 2 or has_negative_case_signal


def is_negative_case_record_text(*parts: str) -> bool:
    text = normalize_text(" ".join(part for part in parts if part))
    if not text:
        return False
    return has_negative_case_signal_text(text) or is_research_integrity_case_text(text)


def is_positive_case_list_publicity_text(*parts: str) -> bool:
    text = normalize_text(" ".join(part for part in parts if part))
    if not text:
        return False
    if is_negative_case_record_text(text):
        return False
    has_list_publicity = any(keyword in text for keyword in POSITIVE_CASE_LIST_PUBLICITY_HINTS)
    if not has_list_publicity:
        return False
    has_positive_context = any(keyword in text for keyword in CASE_POSITIVE_HINTS + POSITIVE_CASE_PUBLICITY_CONTEXT_HINTS)
    return has_positive_context


DECLARATION_STYLE_POLICY_KEYWORDS = (
    "申报指南",
    "申报",
    "征集",
    "认定",
    "推荐",
    "遴选",
    "验收",
    "提名",
)

WECHAT_DECLARATION_ALLOWED_LOCAL_REGIONS = {"北京", "山东", "江苏", "陕西"}
CHINA_REGION_HINTS = (
    "北京",
    "天津",
    "上海",
    "重庆",
    "河北",
    "山西",
    "辽宁",
    "吉林",
    "黑龙江",
    "江苏",
    "浙江",
    "安徽",
    "福建",
    "江西",
    "山东",
    "河南",
    "湖北",
    "湖南",
    "广东",
    "海南",
    "四川",
    "贵州",
    "云南",
    "陕西",
    "甘肃",
    "青海",
    "台湾",
    "内蒙古",
    "广西",
    "西藏",
    "宁夏",
    "新疆",
)
WECHAT_DECLARATION_CENTRAL_HINTS = (
    "国务院",
    "国家发展改革委",
    "国家自然科学基金委",
    "国家卫生健康委",
    "国家知识产权局",
    "国家数据局",
    "国家能源局",
    "工业和信息化部",
    "工信部",
    "科技部",
    "财政部",
    "教育部",
    "农业农村部",
    "国家部委",
    "中央部委",
)


def is_declaration_style_policy_text(title: str, summary: str = "", body_text: str = "") -> bool:
    title_text = normalize_text(title)
    summary_text = normalize_text(summary)
    if not title_text and not summary_text:
        return False
    if any(keyword in title_text for keyword in DECLARATION_STYLE_POLICY_KEYWORDS):
        return True
    has_policy_doc_title = any(keyword in title_text for keyword in ("通知", "公告", "公示", "办法", "细则", "指南"))
    return has_policy_doc_title and any(keyword in summary_text for keyword in DECLARATION_STYLE_POLICY_KEYWORDS)


def has_central_ministry_policy_context(text: str) -> bool:
    normalized = normalize_text(text)
    if not normalized:
        return False
    return any(keyword in normalized for keyword in WECHAT_DECLARATION_CENTRAL_HINTS)


def should_keep_wechat_policy_item(title: str, summary: str, body_text: str, source_name: str = "") -> bool:
    text = normalize_text("\n".join([source_name, title, summary, body_text]))
    if not text:
        return True
    if has_central_ministry_policy_context(text):
        return True
    matched_regions = {region for region in CHINA_REGION_HINTS if region in text}
    if not matched_regions:
        return True
    return matched_regions.issubset(WECHAT_DECLARATION_ALLOWED_LOCAL_REGIONS)


def is_excluded_wechat_policy_item(item: PolicyItem) -> bool:
    normalized_url = normalize_url(item.url)
    if not (
        normalize_text(item.source_id).startswith("wechat:")
        or normalize_text(item.source_level) == "微信公众号"
        or "mp.weixin.qq.com/" in normalized_url
    ):
        return False
    return not should_keep_wechat_policy_item(
        item.title,
        item.body_excerpt,
        item.body_text or item.body_excerpt,
        source_name=item.source_name or item.department,
    )


def is_excluded_wechat_declaration_policy_item(item: PolicyItem) -> bool:
    return is_excluded_wechat_policy_item(item)


def is_primary_policy_notice_without_case_framing(item: PolicyItem) -> bool:
    short_text = normalize_text(
        "\n".join(
            [
                item.title,
                item.program_name,
                item.requirement_summary,
                item.analysis_summary,
                item.body_excerpt,
            ]
        )
    )
    if not short_text:
        return False

    title_text = normalize_text(item.title)
    has_policy_notice_title = any(
        keyword in title_text for keyword in ["通知", "公告", "公示", "印发", "申报", "提名", "征集", "公布", "指南", "细则"]
    )
    if not has_policy_notice_title:
        return False
    if item.policy_signal <= 0:
        return False
    if item.action == "其他":
        return False
    if item.category not in {"项目", "资质", "平台", "奖励", "项目管理政策"}:
        return False

    return not is_research_integrity_case_text(short_text)


def should_route_policy_item_to_case(item: PolicyItem) -> bool:
    full_text_has_case_signal = is_research_integrity_case_text(
        item.title,
        item.program_name,
        item.requirement_summary,
        item.analysis_summary,
        item.body_excerpt,
        item.body_text,
    )
    if not full_text_has_case_signal:
        return False
    if is_primary_policy_notice_without_case_framing(item):
        return False
    return True


def classify_wechat_article_bucket(
    account: WeChatAccountConfig,
    title: str,
    summary: str,
    body_text: str = "",
) -> str:
    text = normalize_text("\n".join([title, summary, body_text]))
    if not text:
        return "skip"
    if is_low_value_public_event_text(title, text):
        return "skip"
    if is_positive_case_list_publicity_text(title, summary, body_text):
        return "skip"
    if has_case_signal_text(text):
        return "case"
    topics = classify_topics(title, text)
    policy_signal = count_hits(text, POLICY_INTENT_KEYWORDS)
    category = classify_category(title, text)
    action = classify_action(title, text)
    if policy_signal > 0 and (topics or category in CATEGORY_RULES or action != "其他"):
        return "policy"
    if account.scope == "case_repost":
        return "skip"
    if topics:
        return "industry"
    return "skip"


def fetch_wechat_article_detail(
    session: Session,
    context: Any,
    url: str,
    fallback_title: str,
    fallback_summary: str,
    fallback_publish_at: datetime | None,
) -> dict[str, Any]:
    normalized_url = normalize_wechat_article_url(url)
    html_text: str | None = None
    final_url = normalized_url
    request_error = ""
    try:
        response = session.get(normalized_url, timeout=20, headers=build_browser_headers(normalized_url))
        if response.status_code < 400 and is_html_response(response):
            if response.encoding in (None, "ISO-8859-1"):
                response.encoding = response.apparent_encoding or "utf-8"
            html_text = response.text
            final_url = normalize_wechat_article_url(response.url or normalized_url)
        else:
            request_error = f"http status {response.status_code}"
    except Exception as exc:
        request_error = str(exc)

    if not html_text:
        page = context.new_page()
        try:
            page.goto(normalized_url, wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(1200)
            html_text = page.content()
            final_url = normalize_wechat_article_url(page.url or normalized_url)
        finally:
            page.close()

    if not html_text:
        raise RuntimeError(request_error or "未获取到公众号文章正文 HTML")

    soup = BeautifulSoup(html_text, "html.parser")
    title = extract_title(soup) or fallback_title
    canonical_url = extract_canonical_url(soup, final_url)
    final_url = normalize_wechat_article_url(canonical_url or final_url)
    body_text = extract_main_text(soup)
    if len(body_text) < 80:
        body_text = normalize_text(soup.get_text(" ", strip=True))
    if len(body_text) < 80:
        raise ValueError("公众号文章正文长度不足，无法确认具体内容")
    meta_summary = extract_meta_description(soup)
    publish_at = extract_publish_datetime(soup, final_url, html_text) or fallback_publish_at
    content_excerpt = normalize_text(body_text)[:900]
    page_summary = normalize_text(meta_summary or fallback_summary or content_excerpt[:240])
    title_matches = titles_strongly_match(fallback_title, title)
    report_link_verified = is_specific_report_url(final_url, title) and title_matches and len(content_excerpt) >= 80
    return {
        "title": title,
        "url": final_url,
        "summary": page_summary,
        "body_text": normalize_text(body_text)[:4000],
        "content_excerpt": content_excerpt,
        "publish_at": publish_at,
        "report_link_verified": report_link_verified,
    }


def make_wechat_policy_item(
    account: WeChatAccountConfig,
    title: str,
    url: str,
    summary: str,
    publish_at: datetime | None,
    body_text: str,
    report_link_verified: bool,
) -> PolicyItem:
    normalized_url = normalize_wechat_article_url(url)
    publish_date = publish_at.date() if publish_at else None
    text = normalize_text(body_text or summary)
    category = classify_category(title, text)
    action = classify_action(title, text)
    topics = classify_topics(title, text)
    deadline, deadline_text = extract_deadline_info(title, text)
    apply_time = extract_apply_time(title, text, publish_date)
    program_name = extract_program_name(title, text)
    requirement_summary = extract_requirement_summary(text)
    policy_signal = count_hits(f"{title}\n{text}", POLICY_INTENT_KEYWORDS)
    relevance_score = compute_relevance_score(policy_signal, topics)
    analysis_summary = build_analysis_summary(
        source_name=account.name,
        category=category,
        action=action,
        topics=topics,
        program_name=program_name,
        apply_time=apply_time,
        deadline_text=deadline_text,
        requirement_summary=requirement_summary,
    )
    return PolicyItem(
        source_id=f"wechat:{account.name}",
        source_name=account.name,
        source_level="微信公众号",
        title=title,
        url=normalized_url,
        publish_date=publish_date,
        category=category,
        action=action,
        topics=topics,
        deadline=deadline,
        deadline_text=deadline_text,
        apply_time=apply_time,
        department=account.name,
        program_name=program_name,
        requirement_summary=requirement_summary,
        analysis_summary=analysis_summary,
        body_excerpt=text[:220],
        policy_signal=policy_signal,
        relevance_score=relevance_score,
        body_text=text[:4000],
        publish_at=publish_at,
        strategy_used=["微信公众号后台搜索", "公众号历史文章分页", "公众号正文页回访", account.name],
        repair_result="未修复",
        report_link_verified=report_link_verified,
    )


def make_wechat_external_record(
    account: WeChatAccountConfig,
    title: str,
    url: str,
    summary: str,
    publish_at: datetime | None,
) -> ExternalRecord:
    normalized_url = normalize_wechat_article_url(url)
    publish_date = publish_at.date() if publish_at else None
    text = normalize_text(summary)
    if account.scope == "case_repost":
        return ExternalRecord(
            record_type="案例信息",
            category="案例信息",
            action="案例信息",
            source_name=account.name,
            title=title,
            url=normalized_url,
            publish_date=publish_date,
            summary=text or "请查看原文",
            topics=classify_topics(title, text),
            competitor="",
            channel="微信公众号后台",
            source_scope="案例信息",
            publish_at=publish_at,
            strategy_used=["微信公众号后台搜索", "公众号历史文章分页", account.name],
            repair_result="未修复",
            content_excerpt=text[:900] if text else "",
            content_text=text[:4000] if text else "",
            source_priority=account.priority,
            report_link_verified=is_specific_report_url(normalized_url, title),
        )
    return ExternalRecord(
        record_type="热点资讯",
        category="热点资讯",
        action="行业热点",
        source_name=account.name,
        title=title,
        url=normalized_url,
        publish_date=publish_date,
        summary=text or "请查看原文",
        topics=classify_topics(title, text),
        competitor="",
        channel="微信公众号后台",
        source_scope="行业热点",
        publish_at=publish_at,
        strategy_used=["微信公众号后台搜索", "公众号历史文章分页", account.name],
        repair_result="未修复",
        content_excerpt=text[:900] if text else "",
        content_text=text[:4000] if text else "",
        source_priority=account.priority,
        report_link_verified=is_specific_report_url(normalized_url, title),
    )


def collect_wechat_records_with_playwright(
    report_start: datetime,
    report_end: datetime,
    accounts: list[WeChatAccountConfig],
    cookie_dir: Path | None,
    allow_playwright: bool,
    global_keywords: Sequence[str] | None = None,
) -> tuple[list[ExternalRecord], list[ExternalRecord], list[CrawlFailure]]:
    industry_records: list[ExternalRecord] = []
    case_records: list[ExternalRecord] = []
    failures: list[CrawlFailure] = []
    if not accounts:
        return industry_records, case_records, failures
    if not allow_playwright:
        failures.append(
            CrawlFailure(
                source_type="公众号采集",
                source_name="微信公众号后台",
                stage="wechat_disabled",
                url="https://mp.weixin.qq.com/",
                error="公众号采集依赖 Playwright，可见/无头浏览器已被关闭",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="微信公众号后台搜索",
                adjustment_strategy="启用 Playwright 并提供登录态",
                adjustment_success="失败",
                adjustment_detail="未启用 Playwright，无法访问公众号后台接口。",
                failure_attribution="本机环境权限或浏览器子进程启动受限",
            )
        )
        return industry_records, case_records, failures
    if not cookie_dir:
        raise RuntimeError("启用微信公众号搜索时必须提供 --cookie-dir。")
    storage_state_path = cookie_dir / "storage_state.json"
    if not storage_state_path.exists():
        raise RuntimeError("未找到微信公众号登录态，请先执行 --wechat-login --cookie-dir <目录>。")

    try:
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="公众号采集",
                source_name="Playwright",
                stage="import",
                url="https://mp.weixin.qq.com/",
                error=f"Playwright未安装或不可用: {exc}",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
            )
        )
        return industry_records, case_records, failures

    seen_urls: set[str] = set()
    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)
            page = context.new_page()
            page.goto("https://mp.weixin.qq.com/", wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(1200)
            current_url = page.url or ""
            html_text = page.content()
            token = resolve_wechat_token(current_url, html_text)
            if not token:
                raise RuntimeError("当前登录态未进入公众号后台首页，无法获取 token。")
            session = build_requests_session_from_storage_state(context.storage_state())
            session.headers.update(
                {
                    "Referer": "https://mp.weixin.qq.com/cgi-bin/appmsg?t=media/appmsg_edit_v2&action=edit&type=10&lang=zh_CN",
                    "Origin": "https://mp.weixin.qq.com",
                }
            )

            for account in accounts:
                try:
                    search_payload = fetch_wechat_backend_json(
                        session,
                        "cgi-bin/searchbiz",
                        {
                            "action": "search_biz",
                            "token": token,
                            "lang": "zh_CN",
                            "f": "json",
                            "ajax": "1",
                            "random": f"{random.random():.16f}",
                            "query": account.name,
                            "begin": 0,
                            "count": WECHAT_SEARCH_PAGE_SIZE,
                        },
                    )
                    account_candidates = search_payload.get("list") or search_payload.get("user_list") or []
                    if not isinstance(account_candidates, list):
                        account_candidates = []
                    matched_account = choose_wechat_search_match(account_candidates, account.name)
                    if not matched_account or not normalize_text(matched_account.get("fakeid", "")):
                        failures.append(
                            CrawlFailure(
                                source_type="公众号采集",
                                source_name=account.name,
                                stage="wechat_search_account",
                                url="https://mp.weixin.qq.com/cgi-bin/searchbiz",
                                error="未在公众号后台搜索结果中匹配到目标账号",
                                retry_count=0,
                                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                                before_strategy="公众号后台账号搜索",
                                adjustment_strategy="调整公众号名称匹配与关键词",
                                adjustment_success="失败",
                                adjustment_detail="未获得 fakeid，无法继续分页拉取历史文章。",
                                failure_attribution="搜索结果不足",
                            )
                        )
                        continue
                    fakeid = normalize_text(matched_account.get("fakeid", ""))
                    begin = 0
                    for _ in range(WECHAT_MAX_HISTORY_PAGES):
                        appmsg_payload = fetch_wechat_backend_json(
                            session,
                            "cgi-bin/appmsg",
                            {
                                "action": "list_ex",
                                "token": token,
                                "lang": "zh_CN",
                                "f": "json",
                                "ajax": "1",
                                "random": f"{random.random():.16f}",
                                "begin": begin,
                                "count": WECHAT_SEARCH_PAGE_SIZE,
                                "query": "",
                                "fakeid": fakeid,
                                "type": 9,
                            },
                        )
                        article_list = appmsg_payload.get("app_msg_list") or appmsg_payload.get("appmsg_list") or appmsg_payload.get("list") or []
                        if not isinstance(article_list, list) or not article_list:
                            break
                        page_oldest: datetime | None = None
                        for article in article_list:
                            if not isinstance(article, dict):
                                continue
                            title = normalize_text(article.get("title", ""))
                            link = normalize_wechat_article_url(article.get("link", ""))
                            digest = normalize_text(article.get("digest", "") or article.get("summary", ""))
                            publish_at = parse_wechat_article_timestamp(article)
                            if publish_at:
                                if page_oldest is None or publish_at < page_oldest:
                                    page_oldest = publish_at
                                if publish_at >= report_end or publish_at < report_start - timedelta(days=2):
                                    continue
                            if not title or not link or link in seen_urls:
                                continue
                            if not wechat_article_matches_account(account, title, digest, global_keywords=global_keywords):
                                continue
                            seen_urls.add(link)
                            record = make_wechat_external_record(account, title, link, digest, publish_at)
                            if account.scope == "case_repost":
                                case_records.append(record)
                            else:
                                industry_records.append(record)
                        begin += WECHAT_SEARCH_PAGE_SIZE
                        time.sleep(random.uniform(1.0, 3.0))
                        if page_oldest and page_oldest < report_start - timedelta(days=2):
                            break
                    time.sleep(random.uniform(1.0, 3.0))
                except Exception as exc:
                    failures.append(
                        CrawlFailure(
                            source_type="公众号采集",
                            source_name=account.name,
                            stage="wechat_history_articles",
                            url="https://mp.weixin.qq.com/",
                            error=str(exc)[:300],
                            retry_count=0,
                            occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                            before_strategy="微信公众号后台搜索 -> 历史文章分页",
                            adjustment_strategy="复用登录态并限频重试",
                            adjustment_success="失败",
                            adjustment_detail="公众号后台历史文章拉取失败。",
                            failure_attribution=infer_failure_attribution("article_page", str(exc)),
                        )
                    )
            context.close()
            browser.close()
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="公众号采集",
                source_name="微信公众号后台",
                stage="wechat_launch",
                url="https://mp.weixin.qq.com/",
                error=str(exc)[:300],
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="公众号后台登录态复用",
                adjustment_strategy="校验 storage_state 与 Playwright 启动环境",
                adjustment_success="失败",
                adjustment_detail="公众号后台初始化失败，未能进入账号搜索阶段。",
                failure_attribution=infer_failure_attribution("article_page", str(exc)),
            )
        )
    return industry_records, case_records, failures


def make_wechat_external_record(
    account: WeChatAccountConfig,
    title: str,
    url: str,
    summary: str,
    publish_at: datetime | None,
    body_text: str = "",
    source_scope: str = "行业热点",
    report_link_verified: bool = False,
) -> ExternalRecord:
    normalized_url = normalize_wechat_article_url(url)
    publish_date = publish_at.date() if publish_at else None
    text = normalize_text(summary)
    full_text = normalize_text(body_text or text)
    if source_scope == "案例信息":
        return ExternalRecord(
            record_type="案例信息",
            category="案例信息",
            action="案例信息",
            source_name=account.name,
            title=title,
            url=normalized_url,
            publish_date=publish_date,
            summary=text or "请查看原文",
            topics=classify_topics(title, full_text),
            competitor="",
            channel="微信公众号后台",
            source_scope="案例信息",
            publish_at=publish_at,
            strategy_used=["微信公众号后台搜索", "公众号历史文章分页", "公众号正文页回访", account.name],
            repair_result="未修复",
            content_excerpt=full_text[:900] if full_text else "",
            content_text=full_text[:4000] if full_text else "",
            source_priority=account.priority,
            report_link_verified=report_link_verified,
        )
    return ExternalRecord(
        record_type="热点资讯",
        category="热点资讯",
        action="行业热点",
        source_name=account.name,
        title=title,
        url=normalized_url,
        publish_date=publish_date,
        summary=text or "请查看原文",
        topics=classify_topics(title, full_text),
        competitor="",
        channel="微信公众号后台",
        source_scope="行业热点",
        publish_at=publish_at,
        strategy_used=["微信公众号后台搜索", "公众号历史文章分页", "公众号正文页回访", account.name],
        repair_result="未修复",
        content_excerpt=full_text[:900] if full_text else "",
        content_text=full_text[:4000] if full_text else "",
        source_priority=account.priority,
        report_link_verified=report_link_verified,
    )


def collect_wechat_records_with_playwright(
    report_start: datetime,
    report_end: datetime,
    accounts: list[WeChatAccountConfig],
    cookie_dir: Path | None,
    allow_playwright: bool,
    global_keywords: Sequence[str] | None = None,
) -> tuple[list[PolicyItem], list[ExternalRecord], list[ExternalRecord], list[CrawlFailure]]:
    policy_items: list[PolicyItem] = []
    industry_records: list[ExternalRecord] = []
    case_records: list[ExternalRecord] = []
    failures: list[CrawlFailure] = []
    if not accounts:
        return policy_items, industry_records, case_records, failures
    if not allow_playwright:
        failures.append(
            CrawlFailure(
                source_type="公众号采集",
                source_name="微信公众号后台",
                stage="wechat_disabled",
                url="https://mp.weixin.qq.com/",
                error="公众号采集依赖 Playwright，可见/无头浏览器已被关闭",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="微信公众号后台搜索",
                adjustment_strategy="启用 Playwright 并提供登录态",
                adjustment_success="失败",
                adjustment_detail="未启用 Playwright，无法访问公众号后台接口。",
                failure_attribution="本机环境权限或浏览器子进程启动受限",
            )
        )
        return policy_items, industry_records, case_records, failures
    if not cookie_dir:
        raise RuntimeError("启用微信公众号搜索时必须提供 --cookie-dir。")
    storage_state_path = cookie_dir / "storage_state.json"
    if not storage_state_path.exists():
        raise RuntimeError("未找到微信公众号登录态，请先执行 --wechat-login --cookie-dir <目录>。")

    try:
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="公众号采集",
                source_name="Playwright",
                stage="import",
                url="https://mp.weixin.qq.com/",
                error=f"Playwright未安装或不可用: {exc}",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
            )
        )
        return policy_items, industry_records, case_records, failures

    seen_urls: set[str] = set()
    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)
            page = context.new_page()
            page.goto("https://mp.weixin.qq.com/", wait_until="domcontentloaded", timeout=30000)
            page.wait_for_timeout(1200)
            current_url = page.url or ""
            html_text = page.content()
            token = resolve_wechat_token(current_url, html_text)
            page.close()
            if not token:
                raise RuntimeError("当前登录态未进入公众号后台首页，无法获取 token。")

            session = build_requests_session_from_storage_state(context.storage_state())
            session.headers.update(
                {
                    "Referer": "https://mp.weixin.qq.com/cgi-bin/appmsg?t=media/appmsg_edit_v2&action=edit&type=10&lang=zh_CN",
                    "Origin": "https://mp.weixin.qq.com",
                }
            )

            for account in accounts:
                try:
                    search_payload = fetch_wechat_backend_json(
                        session,
                        "cgi-bin/searchbiz",
                        {
                            "action": "search_biz",
                            "token": token,
                            "lang": "zh_CN",
                            "f": "json",
                            "ajax": "1",
                            "random": f"{random.random():.16f}",
                            "query": account.name,
                            "begin": 0,
                            "count": WECHAT_SEARCH_PAGE_SIZE,
                        },
                    )
                    account_candidates = search_payload.get("list") or search_payload.get("user_list") or []
                    if not isinstance(account_candidates, list):
                        account_candidates = []
                    matched_account = choose_wechat_search_match(account_candidates, account.name)
                    if not matched_account or not normalize_text(matched_account.get("fakeid", "")):
                        failures.append(
                            CrawlFailure(
                                source_type="公众号采集",
                                source_name=account.name,
                                stage="wechat_search_account",
                                url="https://mp.weixin.qq.com/cgi-bin/searchbiz",
                                error="未在公众号后台搜索结果中匹配到目标账号",
                                retry_count=0,
                                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                                before_strategy="公众号后台账号搜索",
                                adjustment_strategy="调整公众号名称匹配与关键词",
                                adjustment_success="失败",
                                adjustment_detail="未获得 fakeid，无法继续分页拉取历史文章。",
                                failure_attribution="搜索结果不足",
                            )
                        )
                        continue
                    fakeid = normalize_text(matched_account.get("fakeid", ""))
                    begin = 0
                    for _ in range(WECHAT_MAX_HISTORY_PAGES):
                        appmsg_payload = fetch_wechat_backend_json(
                            session,
                            "cgi-bin/appmsg",
                            {
                                "action": "list_ex",
                                "token": token,
                                "lang": "zh_CN",
                                "f": "json",
                                "ajax": "1",
                                "random": f"{random.random():.16f}",
                                "begin": begin,
                                "count": WECHAT_SEARCH_PAGE_SIZE,
                                "query": "",
                                "fakeid": fakeid,
                                "type": 9,
                            },
                        )
                        article_list = appmsg_payload.get("app_msg_list") or appmsg_payload.get("appmsg_list") or appmsg_payload.get("list") or []
                        if not isinstance(article_list, list) or not article_list:
                            break
                        page_oldest: datetime | None = None
                        for article in article_list:
                            if not isinstance(article, dict):
                                continue
                            title = normalize_text(article.get("title", ""))
                            link = normalize_wechat_article_url(article.get("link", ""))
                            digest = normalize_text(article.get("digest", "") or article.get("summary", ""))
                            publish_at = parse_wechat_article_timestamp(article)
                            if publish_at:
                                if page_oldest is None or publish_at < page_oldest:
                                    page_oldest = publish_at
                                if publish_at >= report_end or publish_at < report_start - timedelta(days=2):
                                    continue
                            if not title or not link or link in seen_urls:
                                continue
                            if not wechat_article_matches_account(account, title, digest, global_keywords=global_keywords):
                                continue
                            try:
                                detail = fetch_wechat_article_detail(
                                    session=session,
                                    context=context,
                                    url=link,
                                    fallback_title=title,
                                    fallback_summary=digest,
                                    fallback_publish_at=publish_at,
                                )
                            except Exception as exc:
                                failures.append(
                                    CrawlFailure(
                                        source_type="公众号采集",
                                        source_name=account.name,
                                        stage="wechat_article_detail",
                                        url=link,
                                        error=str(exc)[:300],
                                        retry_count=0,
                                        occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                                        before_strategy="微信公众号后台搜索 -> 历史文章分页 -> 正文页回访",
                                        adjustment_strategy="Requests直连 -> Playwright正文回访",
                                        adjustment_success="失败",
                                        adjustment_detail="公众号文章命中后未能获取足够正文内容。",
                                        failure_attribution=infer_failure_attribution("article_page", str(exc)),
                                    )
                                )
                                continue
                            seen_urls.add(link)
                            bucket = classify_wechat_article_bucket(
                                account,
                                detail["title"],
                                detail["summary"],
                                detail["body_text"],
                            )
                            if bucket == "policy":
                                if is_medical_health_policy_text(detail["title"], detail["summary"], detail["body_text"]):
                                    continue
                                if not should_keep_wechat_policy_item(
                                    detail["title"],
                                    detail["summary"],
                                    detail["body_text"],
                                    source_name=account.name,
                                ):
                                    continue
                                policy_items.append(
                                    make_wechat_policy_item(
                                        account=account,
                                        title=detail["title"],
                                        url=detail["url"],
                                        summary=detail["summary"],
                                        publish_at=detail["publish_at"],
                                        body_text=detail["body_text"],
                                        report_link_verified=bool(detail["report_link_verified"]),
                                    )
                                )
                            elif bucket == "case":
                                case_records.append(
                                    make_wechat_external_record(
                                        account=account,
                                        title=detail["title"],
                                        url=detail["url"],
                                        summary=detail["summary"],
                                        publish_at=detail["publish_at"],
                                        body_text=detail["body_text"],
                                        source_scope="案例信息",
                                        report_link_verified=bool(detail["report_link_verified"]),
                                    )
                                )
                            elif bucket == "industry":
                                industry_records.append(
                                    make_wechat_external_record(
                                        account=account,
                                        title=detail["title"],
                                        url=detail["url"],
                                        summary=detail["summary"],
                                        publish_at=detail["publish_at"],
                                        body_text=detail["body_text"],
                                        source_scope="行业热点",
                                        report_link_verified=bool(detail["report_link_verified"]),
                                    )
                                )
                        begin += WECHAT_SEARCH_PAGE_SIZE
                        time.sleep(random.uniform(0.6, 1.5))
                        if page_oldest and page_oldest < report_start - timedelta(days=2):
                            break
                    time.sleep(random.uniform(0.6, 1.5))
                except Exception as exc:
                    failures.append(
                        CrawlFailure(
                            source_type="公众号采集",
                            source_name=account.name,
                            stage="wechat_history_articles",
                            url="https://mp.weixin.qq.com/",
                            error=str(exc)[:300],
                            retry_count=0,
                            occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                            before_strategy="微信公众号后台搜索 -> 历史文章分页",
                            adjustment_strategy="复用登录态并限频重试",
                            adjustment_success="失败",
                            adjustment_detail="公众号后台历史文章拉取失败。",
                            failure_attribution=infer_failure_attribution("article_page", str(exc)),
                        )
                    )
            context.close()
            browser.close()
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="公众号采集",
                source_name="微信公众号后台",
                stage="wechat_launch",
                url="https://mp.weixin.qq.com/",
                error=str(exc)[:300],
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="公众号后台登录态复用",
                adjustment_strategy="校验 storage_state 与 Playwright 启动环境",
                adjustment_success="失败",
                adjustment_detail="公众号后台初始化失败，未能进入账号搜索阶段。",
                failure_attribution=infer_failure_attribution("article_page", str(exc)),
            )
        )
    return policy_items, industry_records, case_records, failures


def fetch_html_with_playwright_once(
    target_url: str,
    wait_for: str = "",
    cookie_dir: Path | None = None,
    timeout_ms: int = 30000,
) -> str | None:
    try:
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except Exception:
        return None

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)
            page = context.new_page()
            try:
                page.goto(target_url, wait_until="domcontentloaded", timeout=timeout_ms)
                html_text = ""
                for attempt in range(3):
                    if wait_for:
                        try:
                            page.wait_for_selector(wait_for, timeout=min(timeout_ms, 20000))
                        except PlaywrightTimeoutError:
                            pass
                    page.wait_for_timeout(1500 if attempt == 0 else 2500)
                    html_text = page.content()
                    if not is_js_cookie_challenge_html(html_text):
                        persist_host_cookies_for_url(cookie_dir, target_url, context.cookies([target_url]))
                        return html_text
                    if attempt < 2:
                        page.goto(target_url, wait_until="domcontentloaded", timeout=timeout_ms)
                persist_host_cookies_for_url(cookie_dir, target_url, context.cookies([target_url]))
                return None
            except PlaywrightTimeoutError:
                return None
            except Exception:
                return None
            finally:
                page.close()
                context.close()
                browser.close()
    except Exception:
        return None


def parse_google_patents_results_from_html(html_text: str, max_results: int) -> list[tuple[str, str, str, date | None]]:
    soup = BeautifulSoup(html_text, "html.parser")
    results: list[tuple[str, str, str, date | None]] = []
    seen: set[str] = set()

    for anchor in soup.find_all("a", href=True):
        href = normalize_url(urljoin("https://patents.google.com", anchor["href"]))
        if "/patent/" not in href:
            continue
        if href in seen:
            continue
        seen.add(href)

        title = normalize_text(anchor.get_text(" ", strip=True))
        parent_text = normalize_text(anchor.parent.get_text(" ", strip=True)) if anchor.parent else title
        if len(title) < 6:
            title = parent_text[:120] if parent_text else href.rsplit("/", 1)[-1]
        snippet = parent_text[:220] if parent_text else title
        pub_date = extract_date_from_text(snippet) or extract_date_from_text(href)
        results.append((title[:150], href, snippet, pub_date))
        if len(results) >= max_results:
            break

    return results


def build_competitor_query(aliases: list[str], engine: str) -> str:
    if engine == "google_patents":
        primary = aliases[0]
        return f"\"{primary}\"" if (" " in primary or not primary.isascii()) else primary
    normalized = [name.strip('"') for name in aliases]
    return " OR ".join(f"\"{name}\"" for name in normalized)


def build_scope_search_url(aliases: list[str], scope: str, keyword_clause: str = "") -> tuple[str, str]:
    scope_config = COMPETITOR_SCOPE_QUERIES[scope]
    engine = scope_config["engine"]
    company_query = build_competitor_query(aliases, engine)
    query_text = scope_config["query"].format(company=company_query)
    if normalize_text(keyword_clause):
        if engine == "google_patents":
            query_text = f"{query_text} {keyword_clause}"
        else:
            query_text = f"{query_text} AND ({keyword_clause})"
    if engine == "google_patents":
        return f"https://patents.google.com/?q={requests.utils.quote(query_text)}", engine
    return f"https://www.bing.com/search?q={requests.utils.quote(query_text)}", engine


def build_patent_fallback_bing_url(aliases: list[str]) -> str:
    company_query = build_competitor_query(aliases, "bing")
    query_text = f"site:patents.google.com {company_query} server OR storage OR chip OR AI OR liquid cooling"
    return f"https://www.bing.com/search?q={requests.utils.quote(query_text)}"


def parse_results_by_engine(
    engine: str,
    query_url: str,
    html_text: str,
    max_results: int,
) -> list[tuple[str, str, str, date | None]]:
    if engine == "google_patents":
        return parse_google_patents_results_from_html(html_text, max_results)
    return parse_search_results_from_html(query_url, html_text, max_results)


def extract_results_from_playwright_page(
    page: Any,
    engine: str,
    max_results: int,
) -> list[tuple[str, str, str, date | None]]:
    results: list[tuple[str, str, str, date | None]] = []

    if engine == "bing":
        try:
            page.wait_for_selector("li.b_algo", timeout=12000)
        except Exception:
            return results
        items = page.locator("li.b_algo")
        count = min(items.count(), max_results)
        for idx in range(count):
            node = items.nth(idx)
            anchor = node.locator("h2 a").first
            href = normalize_url(anchor.get_attribute("href") or "")
            title = normalize_text(anchor.inner_text())
            snippet = normalize_text(node.inner_text())[:220]
            if title and href.startswith(("http://", "https://")):
                pub_date = extract_date_from_text(snippet) or extract_date_from_text(href)
                results.append((title, href, snippet, pub_date))
        return results

    if engine == "google_patents":
        try:
            page.wait_for_selector("search-result-item", timeout=15000)
        except Exception:
            return results
        items = page.locator("search-result-item")
        seen: set[str] = set()
        count = min(items.count(), max_results * 6)
        for idx in range(count):
            item = items.nth(idx)
            href = normalize_url(urljoin("https://patents.google.com", item.get_attribute("href") or ""))
            if "/patent/" not in href:
                nested_link = item.locator('a[href*="/patent/"]').first
                if nested_link.count() > 0:
                    href = normalize_url(urljoin("https://patents.google.com", nested_link.get_attribute("href") or ""))
            if "/patent/" not in href or href in seen:
                continue
            seen.add(href)
            title = normalize_text(item.inner_text())
            try:
                parent_text = normalize_text(
                    item.evaluate("(el) => el.innerText || ''")
                )
            except Exception:
                parent_text = title
            if len(title) < 6:
                title = parent_text[:120] if parent_text else href.rsplit("/", 1)[-1]
            snippet = parent_text[:220] if parent_text else title
            pub_date = extract_date_from_text(snippet) or extract_date_from_text(href)
            results.append((title[:150], href, snippet, pub_date))
            if len(results) >= max_results:
                break
        return results

    if engine == "google_web":
        try:
            page.wait_for_selector("div#search", timeout=12000)
            html_text = page.content()
        except Exception:
            return results
        return parse_search_results_from_html(page.url, html_text, max_results)
    return results


def make_external_record(
    competitor: str,
    scope: str,
    title: str,
    url: str,
    summary: str,
    publish_date: date | None,
    channel: str,
) -> ExternalRecord:
    publish_at = extract_datetime_from_text(summary) or extract_datetime_from_text(title)
    return ExternalRecord(
        record_type="热点资讯",
        category="热点资讯",
        action=scope,
        source_name=competitor,
        title=title,
        url=url,
        publish_date=publish_date,
        summary=summary if summary else "请查看原文",
        topics=classify_topics(title, summary),
        competitor=competitor,
        channel=channel,
        source_scope=scope,
        publish_at=publish_at,
        strategy_used=[channel],
        repair_result="未修复",
        content_excerpt=summary[:900] if summary else "",
        content_text=summary[:4000] if summary else "",
        source_priority="other_media",
        report_link_verified=is_specific_report_url(url, title),
    )


def make_industry_external_record(
    title: str,
    url: str,
    summary: str,
    publish_date: date | None,
    channel: str,
) -> ExternalRecord:
    publisher = infer_publisher_from_url(url, channel)
    publish_at = extract_datetime_from_text(summary) or extract_datetime_from_text(title)
    return ExternalRecord(
        record_type="热点资讯",
        category="热点资讯",
        action="行业热点",
        source_name=publisher,
        title=title,
        url=url,
        publish_date=publish_date,
        summary=summary if summary else "请查看原文",
        topics=classify_topics(title, summary),
        competitor="",
        channel=channel,
        source_scope="行业热点",
        publish_at=publish_at,
        strategy_used=[channel],
        repair_result="未修复",
        content_excerpt=summary[:900] if summary else "",
        content_text=summary[:4000] if summary else "",
        source_priority="other_media",
        report_link_verified=is_specific_report_url(url, title),
    )


def make_case_external_record(
    title: str,
    url: str,
    summary: str,
    publish_date: date | None,
    channel: str,
) -> ExternalRecord:
    publisher = infer_publisher_from_url(url, channel)
    publish_at = extract_datetime_from_text(summary) or extract_datetime_from_text(title)
    return ExternalRecord(
        record_type="案例信息",
        category="案例信息",
        action="案例信息",
        source_name=publisher,
        title=title,
        url=url,
        publish_date=publish_date,
        summary=summary if summary else "请查看原文",
        topics=classify_topics(title, summary),
        competitor="",
        channel=channel,
        source_scope="案例信息",
        publish_at=publish_at,
        strategy_used=[channel],
        repair_result="未修复",
        content_excerpt=summary[:900] if summary else "",
        content_text=summary[:4000] if summary else "",
        source_priority="official_site",
        report_link_verified=is_specific_report_url(url, title),
    )


def extract_json_payload(text: str) -> dict[str, Any]:
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start == -1 or end == -1 or end <= start:
        raise ValueError("No JSON object found in model output")
    return json.loads(cleaned[start : end + 1])


def normalize_api_base(api_base: str) -> str:
    base = api_base.rstrip("/")
    if base.endswith("/v1"):
        return base
    return f"{base}/v1"


def call_openai_review(
    system_prompt: str,
    user_prompt: str,
    model: str,
    api_base: str,
    api_key: str,
) -> dict[str, Any]:
    response = requests.post(
        f"{normalize_api_base(api_base)}/responses",
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        json={
            "model": model,
            "input": [
                {
                    "role": "system",
                    "content": [{"type": "input_text", "text": system_prompt}],
                },
                {
                    "role": "user",
                    "content": [{"type": "input_text", "text": user_prompt}],
                },
            ],
            "text": {"format": {"type": "json_object"}},
        },
        timeout=120,
    )
    response.raise_for_status()
    payload = response.json()
    output_text = payload.get("output_text", "")
    if not output_text:
        chunks: list[str] = []
        for output in payload.get("output", []):
            for content in output.get("content", []):
                text = content.get("text")
                if text:
                    chunks.append(text)
        output_text = "\n".join(chunks)
    return extract_json_payload(output_text)


def heuristic_review_policy_item(item: PolicyItem) -> tuple[bool, str, float]:
    normalized_body = item.body_text or item.body_excerpt or ""
    host = normalized_hostname(item.url)
    if is_excluded_wechat_policy_item(item):
        return False, "规则判定为非白名单地区公众号申报类通知公告", 0.18
    if is_positive_case_list_publicity_text(
        item.title,
        item.program_name,
        item.requirement_summary,
        item.analysis_summary,
        item.body_excerpt,
        normalized_body,
    ):
        return False, "规则判定为示范/案例/入选名单公布类正面宣传信息，不纳入政策信息", 0.16
    if is_blocked_policy_article(item.url, item.title, normalized_body):
        if host in STRICT_POLICY_TITLE_SIGNAL_HOSTS:
            return False, "规则判定标题更像会议动态、汇编或导航内容，缺少政策动作词", 0.18
        return False, "规则判定为栏目导航页或非目标动态", 0.18

    text = f"{item.title}\n{item.program_name}\n{item.body_excerpt}\n{item.analysis_summary}"
    if host in STRICT_POLICY_TITLE_SIGNAL_HOSTS and not has_policy_document_title_signal(item.title):
        if item.policy_signal <= 1 or has_non_policy_title_hint(item.title):
            return False, "规则判定标题缺少政策动作词，且正文未提供足够政策信号", 0.22
    blocked_keywords = ["培训", "讲座", "会议", "党建", "招标", "采购", "成交公告", "废标", "干部任免"]
    if any(keyword in text for keyword in blocked_keywords):
        return False, "规则判定为非目标政策类型", 0.2
    if should_route_policy_item_to_case(item):
        return False, "规则判定为科研诚信/学风警示案例，应归入案例信息", 0.18
    if is_probable_listing_page(item.url, item.title):
        return False, "规则判定为栏目页或列表页", 0.1
    if item.policy_signal <= 0:
        return False, "规则判定缺少政策信号", 0.25
    if not item.topics and item.category not in {"奖励", "资质", "平台", "项目管理政策"}:
        return False, "规则判定未命中目标技术主题", 0.3
    return True, "规则初筛通过", 0.62


def heuristic_review_external_record(record: ExternalRecord) -> tuple[bool, str, float]:
    text = "\n".join(
        [
            record.title,
            record.summary,
            record.content_excerpt,
            record.content_text[:1200] if record.content_text else "",
        ]
    )
    lowered = normalize_text(text).lower()
    lowered_url = normalize_url(record.url).lower()
    if is_search_engine_landing_url(record.url) or is_generic_navigation_title(record.title):
        return False, "规则判定为搜索引擎落地页或导航页", 0.1
    if is_probable_section_heading_title(record.title):
        return False, "规则判定为正文小标题而非独立新闻标题", 0.12
    if record.action == "案例信息" or record.source_scope == "案例信息":
        source_priority = normalize_text(getattr(record, "source_priority", "other_media")) or "other_media"
        is_allowed_case_source = (
            is_official_case_source_url(record.url)
            or source_priority in WECHAT_ALLOWED_PRIORITIES
            or (source_priority == "official_site" and is_research_integrity_case_text(text))
        )
        if not is_allowed_case_source:
            return False, "规则判定不在官方案例来源范围", 0.15
        if is_positive_case_list_publicity_text(text):
            return False, "规则判定为优秀案例/示范名单公布类正面宣传信息，不纳入案例信息", 0.14
        if not is_specific_report_url(record.url, record.title):
            return False, "规则判定案例链接不是具体正文页", 0.15
        if len(normalize_text(record.title)) < 6:
            return False, "规则判定案例标题信息不足", 0.2
        if not is_negative_case_record_text(text):
            return False, "规则判定案例信息仅保留负面科研管理/诚信案例", 0.18
        return True, "规则初筛通过", 0.6
    if record.action == "行业热点":
        if not record.url or len(normalize_text(record.title)) < 6:
            return False, "规则判定行业热点信息不足", 0.2
        if any(token in lowered or token in lowered_url for token in INDUSTRY_HOTSPOT_PAGE_BLOCKLIST):
            return False, "规则判定为栏目页、事实页或购物页", 0.12
        if any(token in lowered for token in INDUSTRY_HOTSPOT_OFFTOPIC_BLOCKLIST):
            return False, "规则判定为泛社会或行情类资讯", 0.16
        if is_low_value_public_event_record(record):
            return False, "规则判定为公众科普、亲子报名或生活服务类活动", 0.14
        if not any(hint.lower() in lowered for hint in INDUSTRY_HOTSPOT_HINTS):
            return False, "规则判定未命中行业热点主题", 0.25
        if not has_industry_hotspot_core_signal(text):
            return False, "规则判定缺少行业热点核心技术信号", 0.22
        return True, "规则初筛通过", 0.58
    if not record.competitor:
        return False, "规则判定缺少竞对主体", 0.1
    if record.action not in COMPETITOR_SCOPE_QUERIES:
        return False, "规则判定不在竞对情报范围", 0.1
    if "检索结果不足" in text or not record.url:
        return False, "规则判定为占位记录或空结果", 0.15
    if len(normalize_text(record.title)) < 6:
        return False, "规则判定标题信息不足", 0.2
    return True, "规则初筛通过", 0.58


def review_policy_items(
    items: list[PolicyItem],
    api_key: str | None,
    api_base: str,
    model: str,
    batch_size: int,
) -> list[PolicyItem]:
    approved: list[PolicyItem] = []
    candidates: list[PolicyItem] = []

    for item in items:
        keep, reason, confidence = heuristic_review_policy_item(item)
        item.review_status = "规则通过" if keep else "规则剔除"
        item.review_reason = reason
        item.review_confidence = confidence
        if keep:
            candidates.append(item)

    if not api_key:
        for item in candidates:
            item.review_status = "规则通过(未启用模型复核)"
            item.review_reason = f"{item.review_reason}；未启用模型复核"
        return candidates

    system_prompt = (
        "你是一名严格的政府政策情报审核员。"
        "你要审核中国政府/学会/实验室公开信息是否真正属于以下范围：项目、奖励、资质、平台、项目管理政策；"
        "并且与服务器、人工智能、云计算、通信、存储、散热、芯片、集成电路、汽车自动驾驶、汽车芯片、机器人散热等科技前沿方向相关。"
        "医疗卫生、医疗健康、医院、临床、医药卫生等领域政策全部剔除。"
        "剔除栏目页、机构介绍、会议培训、采购招标、党建、普通新闻、无关公示。"
        "返回JSON对象，格式为 {\"decisions\":[{\"id\":\"...\",\"keep\":true,\"category\":\"项目\",\"program_name\":\"...\",\"topics\":[...],\"reason\":\"...\",\"confidence\":0.88}]}"
    )

    for batch_start in range(0, len(candidates), max(1, batch_size)):
        batch = candidates[batch_start : batch_start + max(1, batch_size)]
        user_prompt = json.dumps(
            {
                "items": [
                    {
                        "id": str(index),
                        "title": item.title,
                        "source": item.source_name,
                        "url": item.url,
                        "publish_date": item.publish_date.isoformat() if item.publish_date else None,
                        "category": item.category,
                        "action": item.action,
                        "program_name": item.program_name,
                        "topics": item.topics,
                        "requirement_summary": item.requirement_summary,
                        "analysis_summary": item.analysis_summary,
                        "excerpt": item.body_excerpt,
                    }
                    for index, item in enumerate(batch, start=batch_start)
                ]
            },
            ensure_ascii=False,
        )
        try:
            result = call_openai_review(system_prompt, user_prompt, model, api_base, api_key)
            decisions = {
                decision["id"]: decision
                for decision in result.get("decisions", [])
                if isinstance(decision, dict) and "id" in decision
            }
        except Exception as exc:
            LOGGER.warning("大模型复核失败，回退规则筛选：%s", exc)
            approved.extend(batch)
            for item in batch:
                item.review_status = "规则通过(模型失败)"
                item.review_reason = f"{item.review_reason}；模型调用失败，保留规则结果"
            continue

        for index, item in enumerate(batch, start=batch_start):
            decision = decisions.get(str(index))
            if not decision:
                approved.append(item)
                item.review_status = "规则通过(模型缺失)"
                item.review_reason = f"{item.review_reason}；模型未返回该条决策"
                continue
            keep = bool(decision.get("keep", True))
            item.review_confidence = float(decision.get("confidence", item.review_confidence or 0.5))
            item.review_reason = normalize_text(str(decision.get("reason", item.review_reason)))
            if keep:
                category = str(decision.get("category", item.category))
                if category in CATEGORY_RULES:
                    item.category = category
                program_name = normalize_text(str(decision.get("program_name", item.program_name)))
                if program_name:
                    item.program_name = program_name[:120]
                topics = decision.get("topics", item.topics)
                if isinstance(topics, list):
                    item.topics = [topic for topic in topics if topic in TOPIC_RULES][:6] or item.topics
                item.review_status = "模型通过"
                approved.append(item)
            else:
                item.review_status = "模型剔除"

    return approved


def review_external_records(
    records: list[ExternalRecord],
    api_key: str | None,
    api_base: str,
    model: str,
    batch_size: int,
) -> list[ExternalRecord]:
    approved: list[ExternalRecord] = []
    candidates: list[ExternalRecord] = []

    for record in records:
        keep, reason, confidence = heuristic_review_external_record(record)
        record.review_status = "规则通过" if keep else "规则剔除"
        record.review_reason = reason
        record.review_confidence = confidence
        if keep:
            candidates.append(record)

    if not api_key:
        for record in candidates:
            record.review_status = "规则通过(未启用模型复核)"
            record.review_reason = f"{record.review_reason}；未启用模型复核"
        return candidates

    system_prompt = (
        "你是一名严格的科技情报审核员。"
        "你要同时审核两类外部信息：1）行业热点；2）竞对技术进展。"
        "行业热点应保留与服务器、人工智能、大模型、云计算、通信、存储、散热、芯片、集成电路、高校科研成果相关的最新动态。"
        "竞对技术进展只保留与指定竞对厂商相关的专利、标准、论文、技术资讯结果。"
        "剔除搜索入口页、无关新闻、重复标题、占位结果。"
        "返回JSON对象，格式为 {\"decisions\":[{\"id\":\"...\",\"keep\":true,\"scope\":\"专利或行业热点\",\"topics\":[...],\"reason\":\"...\",\"confidence\":0.85}]}"
    )

    for batch_start in range(0, len(candidates), max(1, batch_size)):
        batch = candidates[batch_start : batch_start + max(1, batch_size)]
        user_prompt = json.dumps(
            {
                "items": [
                    {
                        "id": str(index),
                        "competitor": record.competitor,
                        "scope": record.action,
                        "title": record.title,
                        "url": record.url,
                        "publish_date": record.publish_date.isoformat() if record.publish_date else None,
                        "summary": record.summary,
                        "topics": record.topics,
                        "channel": record.channel,
                    }
                    for index, record in enumerate(batch, start=batch_start)
                ]
            },
            ensure_ascii=False,
        )
        try:
            result = call_openai_review(system_prompt, user_prompt, model, api_base, api_key)
            decisions = {
                decision["id"]: decision
                for decision in result.get("decisions", [])
                if isinstance(decision, dict) and "id" in decision
            }
        except Exception as exc:
            LOGGER.warning("竞对热点大模型复核失败，回退规则筛选：%s", exc)
            approved.extend(batch)
            for record in batch:
                record.review_status = "规则通过(模型失败)"
                record.review_reason = f"{record.review_reason}；模型调用失败，保留规则结果"
            continue

        for index, record in enumerate(batch, start=batch_start):
            decision = decisions.get(str(index))
            if not decision:
                approved.append(record)
                record.review_status = "规则通过(模型缺失)"
                record.review_reason = f"{record.review_reason}；模型未返回该条决策"
                continue
            keep = bool(decision.get("keep", True))
            record.review_confidence = float(decision.get("confidence", record.review_confidence or 0.5))
            record.review_reason = normalize_text(str(decision.get("reason", record.review_reason)))
            if keep:
                scope = str(decision.get("scope", record.action))
                if scope in COMPETITOR_SCOPE_QUERIES or scope == "行业热点":
                    record.action = scope
                    record.source_scope = scope
                topics = decision.get("topics", record.topics)
                if isinstance(topics, list):
                    record.topics = [topic for topic in topics if topic in TOPIC_RULES][:6] or record.topics
                record.review_status = "模型通过"
                approved.append(record)
            else:
                record.review_status = "模型剔除"

    return approved


def hydrate_external_records_for_report(
    records: list[ExternalRecord],
    cookie_dir: Path | None,
    allow_playwright: bool,
) -> tuple[list[ExternalRecord], list[CrawlFailure]]:
    failures: list[CrawlFailure] = []
    session = build_direct_requests_session()

    def push_failure(record: ExternalRecord, error: str, detail: str) -> None:
        failures.append(
            CrawlFailure(
                source_type="外部扩展采集",
                source_name=record.source_name or record.channel or "外部来源",
                stage="external_article_enrich",
                url=record.url,
                error=error[:300],
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="新闻链接回访",
                adjustment_strategy="Requests直连 -> Playwright详情页回访",
                adjustment_success="失败",
                adjustment_detail=detail[:300],
                failure_attribution=infer_failure_attribution("article_page", error),
            )
        )

    for record in records:
        record.report_link_verified = bool(record.report_link_verified or is_specific_report_url(record.url, record.title))
        if is_search_engine_landing_url(record.url):
            record.report_link_verified = False
            push_failure(record, "search engine landing page", "记录链接为搜索引擎落地页，不能作为正式简报链接。")
            continue
        if (
            record.report_link_verified
            and len(normalize_text(record.content_excerpt or record.content_text)) >= 120
            and "公众号正文页回访" in record.strategy_used
        ):
            continue

        html_text: str | None = None
        final_url = normalize_url(record.url)
        original_title = record.title
        request_error = ""
        try:
            response = session.get(record.url, timeout=25, headers=build_browser_headers(record.url))
            if response.status_code < 400 and is_html_response(response):
                if response.encoding in (None, "ISO-8859-1"):
                    response.encoding = response.apparent_encoding or "utf-8"
                html_text = response.text
                final_url = normalize_url(response.url or record.url)
                record.strategy_used = list(OrderedDict.fromkeys(record.strategy_used + ["新闻详情页回访"]))
            else:
                request_error = f"http status {response.status_code}"
        except Exception as exc:
            request_error = str(exc)

        if not html_text and allow_playwright:
            html_text = fetch_html_with_playwright_once(record.url, cookie_dir=cookie_dir, timeout_ms=35000)
            if html_text:
                record.strategy_used = list(OrderedDict.fromkeys(record.strategy_used + ["Playwright详情页回访"]))

        if not html_text:
            if request_error:
                push_failure(record, request_error, "无法回访具体新闻页面，未能提取正文。")
            continue

        soup = BeautifulSoup(html_text, "html.parser")
        canonical_url = extract_canonical_url(soup, final_url)
        title = extract_title(soup)
        if title and not is_generic_navigation_title(title):
            record.title = title
        record.url = canonical_url or final_url
        description = extract_meta_description(soup)
        main_text = extract_main_text(soup)
        content_excerpt = normalize_text(main_text)[:900] if main_text else ""
        if not content_excerpt:
            content_excerpt = normalize_text(description)[:900]
        if content_excerpt:
            record.content_excerpt = content_excerpt
            record.content_text = content_excerpt[:4000]
        if description and len(normalize_text(record.summary)) < 60:
            record.summary = description[:240]

        publish_at = extract_publish_datetime(soup, record.url, html_text)
        publish_date = publish_at.date() if publish_at else extract_publish_date(soup, record.url, html_text)
        if publish_at:
            record.publish_at = publish_at
        if publish_date:
            record.publish_date = publish_date
        title_matches = titles_strongly_match(original_title, record.title)
        has_sufficient_body = len(normalize_text(record.content_excerpt or record.content_text)) >= 80
        record.report_link_verified = is_specific_report_url(record.url, record.title) and title_matches and has_sufficient_body
        if not record.report_link_verified:
            detail_parts = []
            if not is_specific_report_url(record.url, record.title):
                detail_parts.append("详情页回访后仍未获得可直接点击的具体新闻链接")
            if not title_matches:
                detail_parts.append("正文页标题与原始命中标题不一致")
            if not has_sufficient_body:
                detail_parts.append("正文长度不足，无法确认是完整新闻正文")
            push_failure(record, "non-specific article url", "；".join(detail_parts) or "详情页校验失败。")

    return records, failures


def generate_policy_report_narratives(
    items: list[PolicyItem],
    api_key: str | None,
    api_base: str,
    model: str,
    batch_size: int,
) -> list[PolicyItem]:
    for item in items:
        item.report_key_point = normalize_text(item.report_key_point)
        item.report_summary = normalize_text(item.report_summary)
        item.report_link_verified = bool(item.report_link_verified or is_specific_report_url(item.url, item.title))

    if not api_key:
        return items

    system_prompt = (
        "你是一名中文科研信息简报编辑。"
        "请根据已抓取的政策正文信息，为每条记录生成JSON。"
        "返回格式必须是 {\"items\":[{\"id\":\"0\",\"key_point\":\"...\",\"summary\":\"...\"}]}。"
        "其中 key_point 必须是 1-2 句话，概括发布时间、发布单位、政策名称、支持方向/管理动作、截止时间或提交渠道；"
        "summary 必须是 1 段话，2-4 句，概括适用对象、支持内容或管理要求、关键门槛、时间要求或办理方式。"
        "禁止照抄原文，禁止输出项目符号。"
    )

    for batch_start in range(0, len(items), max(1, batch_size)):
        batch = items[batch_start : batch_start + max(1, batch_size)]
        user_prompt = json.dumps(
            {
                "items": [
                    {
                        "id": str(index),
                        "title": item.title,
                        "source": item.source_name,
                        "department": item.department,
                        "publish_time": format_publish_stamp(item.publish_date, item.publish_at),
                        "program_name": item.program_name,
                        "category": item.category,
                        "action": item.action,
                        "topics": item.topics,
                        "apply_time": item.apply_time,
                        "deadline_text": item.deadline_text,
                        "requirement_summary": item.requirement_summary,
                        "analysis_summary": item.analysis_summary,
                        "body_excerpt": item.body_excerpt,
                    }
                    for index, item in enumerate(batch, start=batch_start)
                ]
            },
            ensure_ascii=False,
        )
        try:
            result = call_openai_review(system_prompt, user_prompt, model, api_base, api_key)
        except Exception as exc:
            LOGGER.warning("政策简报摘要生成失败，回退规则摘要：%s", exc)
            continue

        decisions = {
            decision["id"]: decision
            for decision in result.get("items", [])
            if isinstance(decision, dict) and "id" in decision
        }
        for index, item in enumerate(batch, start=batch_start):
            decision = decisions.get(str(index))
            if not decision:
                continue
            key_point = normalize_text(str(decision.get("key_point", "")))
            summary = normalize_text(str(decision.get("summary", "")))
            if key_point:
                item.report_key_point = key_point
            if summary:
                item.report_summary = summary

    return items


def generate_external_report_narratives(
    records: list[ExternalRecord],
    api_key: str | None,
    api_base: str,
    model: str,
    batch_size: int,
) -> list[ExternalRecord]:
    for record in records:
        record.report_key_point = normalize_text(record.report_key_point)
        record.report_summary = normalize_text(record.report_summary)
        record.report_link_verified = bool(record.report_link_verified or is_specific_report_url(record.url, record.title))

    if not api_key:
        return records

    system_prompt = (
        "你是一名中文科研信息简报编辑。"
        "请根据已抓取的行业热点或案例正文，返回JSON对象 {\"items\":[{\"id\":\"0\",\"key_point\":\"...\",\"summary\":\"...\"}]}。"
        "key_point 必须是 1-2 句话，突出谁在何时发布了什么产品、技术、战略、成果或案例，以及对服务器、AI、云计算、通信、存储、散热、芯片等方向的影响。"
        "summary 必须是一段话，2-4 句，概括事件主体、关键技术/业务信息、影响和结论。"
        "禁止照抄原文，禁止输出项目符号。"
    )

    for batch_start in range(0, len(records), max(1, batch_size)):
        batch = records[batch_start : batch_start + max(1, batch_size)]
        user_prompt = json.dumps(
            {
                "items": [
                    {
                        "id": str(index),
                        "title": record.title,
                        "source_name": record.source_name,
                        "publish_time": format_publish_stamp(record.publish_date, record.publish_at),
                        "scope": record.source_scope or record.action,
                        "channel": record.channel,
                        "competitor": record.competitor,
                        "topics": record.topics,
                        "summary_seed": record.summary,
                        "content_excerpt": record.content_excerpt,
                    }
                    for index, record in enumerate(batch, start=batch_start)
                ]
            },
            ensure_ascii=False,
        )
        try:
            result = call_openai_review(system_prompt, user_prompt, model, api_base, api_key)
        except Exception as exc:
            LOGGER.warning("热点/案例简报摘要生成失败，回退规则摘要：%s", exc)
            continue

        decisions = {
            decision["id"]: decision
            for decision in result.get("items", [])
            if isinstance(decision, dict) and "id" in decision
        }
        for index, record in enumerate(batch, start=batch_start):
            decision = decisions.get(str(index))
            if not decision:
                continue
            key_point = normalize_text(str(decision.get("key_point", "")))
            summary = normalize_text(str(decision.get("summary", "")))
            if key_point:
                record.report_key_point = key_point
            if summary:
                record.report_summary = summary

    return records


def collect_missing_report_narrative_failures(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord],
    start: datetime | None = None,
    end: datetime | None = None,
) -> list[CrawlFailure]:
    failures: list[CrawlFailure] = []
    eligible_policy_items = (
        [item for item in filter_policy_items_for_window(policy_items, start, end) if get_policy_report_link(item) != "-"]
        if start and end
        else [item for item in policy_items if get_policy_report_link(item) != "-"]
    )
    eligible_external_records = (
        [record for record in filter_external_records_for_window(external_records, start, end) if get_external_report_link(record) != "-"]
        if start and end
        else [record for record in external_records if get_external_report_link(record) != "-"]
    )
    eligible_case_records = (
        [record for record in filter_external_records_for_window(case_records, start, end) if get_external_report_link(record) != "-"]
        if start and end
        else [record for record in case_records if get_external_report_link(record) != "-"]
    )

    for item in eligible_policy_items:
        if has_policy_report_narratives(item):
            continue
        failures.append(
            CrawlFailure(
                source_type="简报生成",
                source_name=item.source_name or item.department or "政策来源",
                stage="policy_report_narrative",
                url=item.url,
                error="大模型未生成政策要点或摘要",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="正文抓取 -> 政策复核 -> 大模型摘要生成",
                adjustment_strategy="检查模型返回并重新生成摘要",
                adjustment_success="失败",
                adjustment_detail="该政策记录缺少 1-2 句话要点或摘要内容，已从正式简报中剔除。",
                failure_attribution="模型摘要缺失",
            )
        )
    for record in eligible_external_records + eligible_case_records:
        if has_external_report_narratives(record):
            continue
        failures.append(
            CrawlFailure(
                source_type="简报生成",
                source_name=record.source_name or record.channel or "外部来源",
                stage="external_report_narrative",
                url=record.url,
                error="大模型未生成热点/案例要点或摘要",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="正文抓取 -> 记录复核 -> 大模型摘要生成",
                adjustment_strategy="检查模型返回并重新生成摘要",
                adjustment_success="失败",
                adjustment_detail="该热点/案例记录缺少 1-2 句话要点或摘要内容，已从正式简报中剔除。",
                failure_attribution="模型摘要缺失",
            )
        )
    return failures


def collect_external_records_with_playwright(
    as_of: date,
    max_results_per_query: int = 5,
    cookie_dir: Path | None = None,
    allow_playwright: bool = True,
    keyword_groups: dict[str, list[str]] | None = None,
    grouped_media_queries: list[dict[str, str]] | None = None,
    grouped_competitor_tasks: list[dict[str, Any]] | None = None,
    include_grouped_expansion: bool = True,
    include_direct_site_fetch: bool = True,
) -> tuple[list[ExternalRecord], list[CrawlFailure]]:
    records: list[ExternalRecord] = []
    failures: list[CrawlFailure] = []
    effective_keyword_groups = keyword_groups or build_keyword_topic_groups()
    effective_grouped_media_queries = (
        list(grouped_media_queries)
        if grouped_media_queries is not None
        else (build_external_media_grouped_queries(effective_keyword_groups) if include_grouped_expansion else [])
    )
    effective_grouped_competitor_tasks = (
        list(grouped_competitor_tasks)
        if grouped_competitor_tasks is not None
        else (build_competitor_grouped_query_tasks(effective_keyword_groups) if include_grouped_expansion else [])
    )

    try:
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="外部扩展采集",
                source_name="Playwright",
                stage="import",
                url="",
                error=f"Playwright未安装或不可用: {exc}",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
            )
        )
        return records, failures

    def push_failure(source_name: str, stage: str, url: str, error: str) -> None:
        failures.append(
            CrawlFailure(
                source_type="外部扩展采集",
                source_name=source_name,
                stage=stage,
                url=url,
                error=error[:300],
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy=default_before_strategy(stage),
                failure_attribution=infer_failure_attribution(stage, error),
            )
        )

    def collect_external_records_with_requests_only() -> None:
        if include_direct_site_fetch:
            direct_records, direct_failures = collect_industry_records_from_source_pages(
                max_records_per_site=max(1, min(2, max_results_per_query)),
                timeout_sec=20,
            )
            failures.extend(direct_failures)
            for record in direct_records:
                if record.url in seen_links:
                    continue
                seen_links.add(record.url)
                records.append(record)

        for query_config in filter_query_configs_by_enabled_engines(INDUSTRY_HOTSPOT_QUERIES):
            query_scope = query_config.get("scope", "行业热点")
            query_text = query_config.get("query", "")
            engine = query_config.get("engine", "bing")
            channel = query_config.get("channel", f"{engine}+行业热点")
            query_url = build_public_search_url(query_text, engine)
            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
            if not parsed_results:
                push_failure(channel, f"industry_{engine}_requests_no_results", query_url, "requests fallback returned no results")
                continue
            for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                if link in seen_links:
                    continue
                seen_links.add(link)
                record = make_industry_external_record(
                    title=title,
                    url=link,
                    summary=snippet,
                    publish_date=pub_date,
                    channel=channel,
                )
                record.strategy_used = ["Requests结果回退", "搜索引擎兜底", query_scope, channel]
                records.append(record)

        if include_grouped_expansion:
            for competitor, aliases in COMPETITOR_ALIASES.items():
                for scope, scope_config in COMPETITOR_SCOPE_QUERIES.items():
                    scope_records_before = len(records)
                    for alias in aliases:
                        query_url, engine = build_scope_search_url([alias], scope)
                        parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                        if not parsed_results and engine == "google_patents":
                            parsed_results = fetch_search_results_with_requests(
                                build_patent_fallback_bing_url([alias]),
                                max_results_per_query,
                            )
                        for title, link, snippet, pub_date in parsed_results:
                            if link in seen_links:
                                continue
                            seen_links.add(link)
                            records.append(
                                make_external_record(
                                    competitor=competitor,
                                    scope=scope,
                                    title=title,
                                    url=link,
                                    summary=snippet,
                                    publish_date=pub_date,
                                    channel=scope_config["channel"],
                                )
                            )
                            records[-1].strategy_used = ["Requests结果回退", "搜索引擎兜底", scope_config["channel"]]
                            if len(records) - scope_records_before >= max_results_per_query:
                                break
                        if len(records) - scope_records_before >= max_results_per_query:
                            break
                    if len(records) == scope_records_before:
                        push_failure(
                            competitor,
                            f"competitor_{scope}_requests_no_results",
                            build_scope_search_url([aliases[0]], scope)[0],
                            "requests fallback returned no results",
                        )

        for query_meta in effective_grouped_media_queries:
            query_url = build_public_search_url(query_meta["query"], query_meta["engine"])
            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
            for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                if link in seen_links:
                    continue
                seen_links.add(link)
                record = make_industry_external_record(
                    title=title,
                    url=link,
                    summary=snippet,
                    publish_date=pub_date,
                    channel=query_meta["channel"],
                )
                record.strategy_used = [
                    "Requests结果回退",
                    "统一关键词池",
                    query_meta["media_group"],
                    query_meta["keyword_group"],
                    query_meta["channel"],
                ]
                records.append(record)

        for task_meta in effective_grouped_competitor_tasks:
            scope_records_before = len(records)
            query_url = task_meta["query_url"]
            engine = task_meta["engine"]
            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
            if not parsed_results and engine == "google_patents":
                parsed_results = fetch_search_results_with_requests(
                    build_patent_fallback_bing_url(task_meta["aliases"]),
                    max_results_per_query,
                )
            for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                if link in seen_links:
                    continue
                seen_links.add(link)
                record = make_external_record(
                    competitor=task_meta["competitor"],
                    scope=task_meta["scope"],
                    title=title,
                    url=link,
                    summary=snippet,
                    publish_date=pub_date,
                    channel=f"{task_meta['channel']}+{task_meta['keyword_group']}",
                )
                record.strategy_used = [
                    "Requests结果回退",
                    "统一关键词池",
                    task_meta["scope"],
                    task_meta["keyword_group"],
                    task_meta["channel"],
                ]
                records.append(record)
                if len(records) - scope_records_before >= max_results_per_query:
                    break

    seen_links: set[str] = set()

    if not allow_playwright:
        collect_external_records_with_requests_only()
        year_start = date(as_of.year, 1, 1)
        filtered = []
        for record in records:
            if record.publish_date is None:
                filtered.append(record)
                continue
            if year_start <= record.publish_date <= as_of:
                filtered.append(record)
        return filtered, failures

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)

            if include_direct_site_fetch:
                direct_records, direct_failures = collect_industry_records_from_source_pages(
                    max_records_per_site=max(1, min(2, max_results_per_query)),
                    timeout_sec=20,
                )
                failures.extend(direct_failures)
                for record in direct_records:
                    if record.url in seen_links:
                        continue
                    seen_links.add(record.url)
                    records.append(record)

            def fetch_page_html(target_url: str) -> tuple[str | None, str | None, str]:
                page = context.new_page()
                try:
                    page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(1200)
                    return page.content(), None, ""
                except PlaywrightTimeoutError as exc:
                    return None, str(exc), "timeout"
                except Exception as exc:
                    return None, str(exc), "error"
                finally:
                    page.close()

            def fetch_search_results_with_playwright(target_url: str, engine: str) -> tuple[list[tuple[str, str, str, date | None]], str | None, str]:
                page = context.new_page()
                try:
                    page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(1200)
                    results = extract_results_from_playwright_page(page, engine, max_results_per_query)
                    return results, None, ""
                except PlaywrightTimeoutError as exc:
                    return [], str(exc), "timeout"
                except Exception as exc:
                    return [], str(exc), "error"
                finally:
                    page.close()

            for query_config in filter_query_configs_by_enabled_engines(INDUSTRY_HOTSPOT_QUERIES):
                query_scope = query_config.get("scope", "行业热点")
                query_text = query_config.get("query", "")
                engine = query_config.get("engine", "bing")
                channel = query_config.get("channel", f"{engine}+行业热点")
                query_url = build_public_search_url(query_text, engine)
                parsed_results, fetch_error, fetch_stage = fetch_search_results_with_playwright(query_url, engine)
                if fetch_error:
                    fallback_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                    if not fallback_results:
                        push_failure(
                            channel,
                            f"industry_{engine}_{fetch_stage}",
                            query_url,
                            fetch_error or "unknown error",
                        )
                    parsed_results = fallback_results

                if not parsed_results:
                    html_text, _, _ = fetch_page_html(query_url)
                    if html_text:
                        parsed_results = parse_results_by_engine(engine, query_url, html_text, max_results_per_query)
                if not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)

                for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                    if link in seen_links:
                        continue
                    seen_links.add(link)
                    record = make_industry_external_record(
                        title=title,
                        url=link,
                        summary=snippet,
                        publish_date=pub_date,
                        channel=channel,
                    )
                    record.strategy_used = list(
                        OrderedDict.fromkeys(
                            [
                                "Playwright查询页",
                                "Requests结果回退",
                                "搜索引擎兜底",
                                query_scope,
                                channel,
                            ]
                        )
                    )
                    records.append(record)

            if include_grouped_expansion:
                for competitor, aliases in COMPETITOR_ALIASES.items():
                    for scope, scope_config in COMPETITOR_SCOPE_QUERIES.items():
                        scope_records_before = len(records)
                        scope_failure_logged = False
                        for alias in aliases:
                            query_url, engine = build_scope_search_url([alias], scope)
                            parsed_results, fetch_error, fetch_stage = fetch_search_results_with_playwright(query_url, engine)
                            if fetch_error:
                                fallback_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                                if not fallback_results and not scope_failure_logged:
                                    push_failure(
                                        competitor,
                                        f"competitor_{scope}_{fetch_stage}",
                                        query_url,
                                        fetch_error or "unknown error",
                                    )
                                    scope_failure_logged = True
                                parsed_results = fallback_results

                            if not parsed_results:
                                html_text, _, _ = fetch_page_html(query_url)
                                if html_text:
                                    parsed_results = parse_results_by_engine(
                                        engine,
                                        query_url,
                                        html_text,
                                        max_results_per_query,
                                    )
                            if not parsed_results:
                                parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                            if not parsed_results and engine == "google_patents":
                                fallback_bing_url = build_patent_fallback_bing_url([alias])
                                parsed_results, _, _ = fetch_search_results_with_playwright(fallback_bing_url, "bing")
                                if not parsed_results:
                                    parsed_results = fetch_search_results_with_requests(
                                        fallback_bing_url,
                                        max_results_per_query,
                                    )

                            for title, link, snippet, pub_date in parsed_results:
                                if link in seen_links:
                                    continue
                                seen_links.add(link)
                                records.append(
                                    make_external_record(
                                        competitor=competitor,
                                        scope=scope,
                                        title=title,
                                        url=link,
                                        summary=snippet,
                                        publish_date=pub_date,
                                        channel=scope_config["channel"],
                                    )
                                )
                                records[-1].strategy_used = list(
                                    OrderedDict.fromkeys(
                                        [
                                            "Playwright查询页",
                                            "Requests结果回退",
                                            "搜索引擎兜底",
                                            scope_config["channel"],
                                        ]
                                    )
                                )
                                if len(records) - scope_records_before >= max_results_per_query:
                                    break

                            if len(records) - scope_records_before >= max_results_per_query:
                                break

                        if len(records) == scope_records_before:
                            push_failure(
                                competitor,
                                f"competitor_{scope}_no_results",
                                build_scope_search_url([aliases[0]], scope)[0],
                                "query completed but no results were parsed",
                            )

            for query_meta in effective_grouped_media_queries:
                query_url = build_public_search_url(query_meta["query"], query_meta["engine"])
                parsed_results, fetch_error, fetch_stage = fetch_search_results_with_playwright(query_url, query_meta["engine"])
                if fetch_error and not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                if not parsed_results:
                    html_text, _, _ = fetch_page_html(query_url)
                    if html_text:
                        parsed_results = parse_results_by_engine(
                            query_meta["engine"],
                            query_url,
                            html_text,
                            max_results_per_query,
                        )
                if not parsed_results:
                    continue
                for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                    if link in seen_links:
                        continue
                    seen_links.add(link)
                    record = make_industry_external_record(
                        title=title,
                        url=link,
                        summary=snippet,
                        publish_date=pub_date,
                        channel=query_meta["channel"],
                    )
                    record.strategy_used = list(
                        OrderedDict.fromkeys(
                            [
                                "Playwright查询页",
                                "Requests结果回退",
                                "统一关键词池",
                                query_meta["media_group"],
                                query_meta["keyword_group"],
                                query_meta["channel"],
                            ]
                        )
                    )
                    records.append(record)

            for task_meta in effective_grouped_competitor_tasks:
                scope_records_before = len(records)
                query_url = task_meta["query_url"]
                engine = task_meta["engine"]
                parsed_results, fetch_error, _fetch_stage = fetch_search_results_with_playwright(query_url, engine)
                if fetch_error and not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                if not parsed_results:
                    html_text, _, _ = fetch_page_html(query_url)
                    if html_text:
                        parsed_results = parse_results_by_engine(engine, query_url, html_text, max_results_per_query)
                if not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                if not parsed_results and engine == "google_patents":
                    fallback_bing_url = build_patent_fallback_bing_url(task_meta["aliases"])
                    parsed_results, _, _ = fetch_search_results_with_playwright(fallback_bing_url, "bing")
                    if not parsed_results:
                        parsed_results = fetch_search_results_with_requests(fallback_bing_url, max_results_per_query)
                for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                    if link in seen_links:
                        continue
                    seen_links.add(link)
                    record = make_external_record(
                        competitor=task_meta["competitor"],
                        scope=task_meta["scope"],
                        title=title,
                        url=link,
                        summary=snippet,
                        publish_date=pub_date,
                        channel=f"{task_meta['channel']}+{task_meta['keyword_group']}",
                    )
                    record.strategy_used = list(
                        OrderedDict.fromkeys(
                            [
                                "Playwright查询页",
                                "Requests结果回退",
                                "统一关键词池",
                                task_meta["scope"],
                                task_meta["keyword_group"],
                                task_meta["channel"],
                            ]
                        )
                    )
                    records.append(record)
                    if len(records) - scope_records_before >= max_results_per_query:
                        break

            context.close()
            browser.close()
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="外部扩展采集",
                source_name="Playwright",
                stage="launch",
                url="",
                error=f"Playwright启动失败: {exc}",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="Playwright启动",
                adjustment_strategy="自动回退为失败记录",
                adjustment_success="失败",
                adjustment_detail="Playwright子进程启动失败，已降级为失败记录。",
                failure_attribution="本机环境权限或浏览器子进程启动受限",
            )
        )
        collect_external_records_with_requests_only()
        return records, failures

    year_start = date(as_of.year, 1, 1)
    filtered: list[ExternalRecord] = []
    for record in records:
        if record.publish_date is None:
            filtered.append(record)
            continue
        if year_start <= record.publish_date <= as_of:
            filtered.append(record)
    return filtered, failures


def collect_case_records_with_playwright(
    as_of: date,
    max_results_per_query: int = 5,
    cookie_dir: Path | None = None,
    allow_playwright: bool = True,
    keyword_groups: dict[str, list[str]] | None = None,
    grouped_case_queries: list[dict[str, str]] | None = None,
    include_grouped_expansion: bool = True,
) -> tuple[list[ExternalRecord], list[CrawlFailure]]:
    records: list[ExternalRecord] = []
    failures: list[CrawlFailure] = []
    seen_links: set[str] = set()
    effective_keyword_groups = keyword_groups or build_keyword_topic_groups()
    effective_grouped_case_queries = (
        list(grouped_case_queries)
        if grouped_case_queries is not None
        else (build_case_official_grouped_queries(effective_keyword_groups) if include_grouped_expansion else [])
    )

    def push_failure(source_name: str, stage: str, url: str, error: str) -> None:
        failures.append(
            CrawlFailure(
                source_type="案例采集",
                source_name=source_name,
                stage=stage,
                url=url,
                error=error[:300],
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy=default_before_strategy(stage),
                failure_attribution=infer_failure_attribution(stage, error),
            )
        )

    def append_records(parsed_results: list[tuple[str, str, str, date | None]], channel: str) -> None:
        for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
            if not is_official_case_source_url(link):
                continue
            if not is_specific_report_url(link, title):
                continue
            if is_positive_case_list_publicity_text(title, snippet):
                continue
            if not is_negative_case_record_text(title, snippet):
                continue
            if link in seen_links:
                continue
            seen_links.add(link)
            records.append(
                make_case_external_record(
                    title=title,
                    url=link,
                    summary=snippet,
                    publish_date=pub_date,
                    channel=channel,
                )
            )

    def collect_with_requests_only() -> None:
        for query_config in filter_query_configs_by_enabled_engines(CASE_OFFICIAL_QUERIES):
            engine = query_config.get("engine", "bing")
            channel = query_config.get("channel", f"{engine}+OfficialCaseSources")
            query_url = build_public_search_url(query_config.get("query", ""), engine)
            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
            if not parsed_results:
                push_failure(channel, f"case_{engine}_requests_no_results", query_url, "requests fallback returned no results")
                continue
            append_records(parsed_results, channel)
        for query_meta in effective_grouped_case_queries:
            query_url = build_public_search_url(query_meta["query"], query_meta["engine"])
            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
            if not parsed_results:
                continue
            append_records(parsed_results, f"{query_meta['channel']}+{query_meta['keyword_group']}")

    if not allow_playwright:
        collect_with_requests_only()
        return records, failures

    try:
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        push_failure("Playwright", "import", "", f"Playwright未安装或不可用: {exc}")
        collect_with_requests_only()
        return records, failures

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)

            def fetch_search_results(target_url: str, engine: str) -> tuple[list[tuple[str, str, str, date | None]], str | None, str]:
                page = context.new_page()
                try:
                    page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(1200)
                    return extract_results_from_playwright_page(page, engine, max_results_per_query), None, ""
                except PlaywrightTimeoutError as exc:
                    return [], str(exc), "timeout"
                except Exception as exc:
                    return [], str(exc), "error"
                finally:
                    page.close()

            for query_config in filter_query_configs_by_enabled_engines(CASE_OFFICIAL_QUERIES):
                engine = query_config.get("engine", "bing")
                channel = query_config.get("channel", f"{engine}+OfficialCaseSources")
                query_url = build_public_search_url(query_config.get("query", ""), engine)
                parsed_results, fetch_error, fetch_stage = fetch_search_results(query_url, engine)
                if fetch_error and not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                    if not parsed_results:
                        push_failure(channel, f"case_{engine}_{fetch_stage}", query_url, fetch_error)
                        continue
                if not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                if not parsed_results:
                    push_failure(channel, f"case_{engine}_no_results", query_url, "query completed but no results were parsed")
                    continue
                append_records(parsed_results, channel)

            for query_meta in effective_grouped_case_queries:
                query_url = build_public_search_url(query_meta["query"], query_meta["engine"])
                parsed_results, fetch_error, _fetch_stage = fetch_search_results(query_url, query_meta["engine"])
                if fetch_error and not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                if not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                if not parsed_results:
                    continue
                append_records(parsed_results, f"{query_meta['channel']}+{query_meta['keyword_group']}")

            context.close()
            browser.close()
    except Exception as exc:
        push_failure("Playwright", "launch", "", f"Playwright启动失败: {exc}")
        collect_with_requests_only()

    return records, failures

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)

            direct_records, direct_failures = collect_industry_records_from_source_pages(
                max_records_per_site=max(1, min(2, max_results_per_query)),
                timeout_sec=20,
            )
            failures.extend(direct_failures)
            for record in direct_records:
                if record.url in seen_links:
                    continue
                seen_links.add(record.url)
                records.append(record)

            def fetch_page_html(target_url: str) -> tuple[str | None, str | None, str]:
                page = context.new_page()
                try:
                    page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(1200)
                    return page.content(), None, ""
                except PlaywrightTimeoutError as exc:
                    return None, str(exc), "timeout"
                except Exception as exc:
                    return None, str(exc), "error"
                finally:
                    page.close()

            def fetch_search_results_with_playwright(target_url: str, engine: str) -> tuple[list[tuple[str, str, str, date | None]], str | None, str]:
                page = context.new_page()
                try:
                    page.goto(target_url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(1200)
                    results = extract_results_from_playwright_page(page, engine, max_results_per_query)
                    return results, None, ""
                except PlaywrightTimeoutError as exc:
                    return [], str(exc), "timeout"
                except Exception as exc:
                    return [], str(exc), "error"
                finally:
                    page.close()

            for query_config in INDUSTRY_HOTSPOT_QUERIES:
                query_scope = query_config.get("scope", "行业热点")
                query_text = query_config.get("query", "")
                engine = query_config.get("engine", "bing")
                channel = query_config.get("channel", f"{engine}+行业热点")
                query_url = build_public_search_url(query_text, engine)
                parsed_results, fetch_error, fetch_stage = fetch_search_results_with_playwright(query_url, engine)
                if fetch_error:
                    fallback_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                    if not fallback_results:
                        push_failure(
                            channel,
                            f"industry_{engine}_{fetch_stage}",
                            query_url,
                            fetch_error or "unknown error",
                        )
                    parsed_results = fallback_results

                if not parsed_results:
                    html_text, _, _ = fetch_page_html(query_url)
                    if html_text:
                        parsed_results = parse_results_by_engine(engine, query_url, html_text, max_results_per_query)
                if not parsed_results:
                    parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)

                for title, link, snippet, pub_date in parsed_results[:max_results_per_query]:
                    if link in seen_links:
                        continue
                    seen_links.add(link)
                    record = make_industry_external_record(
                        title=title,
                        url=link,
                        summary=snippet,
                        publish_date=pub_date,
                        channel=channel,
                    )
                    record.strategy_used = list(
                        OrderedDict.fromkeys(
                            [
                                "Playwright查询页",
                                "Requests结果回退",
                                "搜索引擎兜底",
                                query_scope,
                                channel,
                            ]
                        )
                    )
                    records.append(record)

            for competitor, aliases in COMPETITOR_ALIASES.items():
                for scope, scope_config in COMPETITOR_SCOPE_QUERIES.items():
                    scope_records_before = len(records)
                    scope_failure_logged = False
                    for alias in aliases:
                        query_url, engine = build_scope_search_url([alias], scope)
                        parsed_results, fetch_error, fetch_stage = fetch_search_results_with_playwright(query_url, engine)
                        if fetch_error:
                            fallback_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                            if not fallback_results and not scope_failure_logged:
                                push_failure(
                                    competitor,
                                    f"competitor_{scope}_{fetch_stage}",
                                    query_url,
                                    fetch_error or "unknown error",
                                )
                                scope_failure_logged = True
                            parsed_results = fallback_results

                        if not parsed_results:
                            html_text, _, _ = fetch_page_html(query_url)
                            if html_text:
                                parsed_results = parse_results_by_engine(
                                    engine,
                                    query_url,
                                    html_text,
                                    max_results_per_query,
                                )
                        if not parsed_results:
                            parsed_results = fetch_search_results_with_requests(query_url, max_results_per_query)
                        if not parsed_results and engine == "google_patents":
                            fallback_bing_url = build_patent_fallback_bing_url([alias])
                            parsed_results, _, _ = fetch_search_results_with_playwright(fallback_bing_url, "bing")
                            if not parsed_results:
                                parsed_results = fetch_search_results_with_requests(
                                    fallback_bing_url,
                                    max_results_per_query,
                                )

                        for title, link, snippet, pub_date in parsed_results:
                            if link in seen_links:
                                continue
                            seen_links.add(link)
                            records.append(
                                make_external_record(
                                    competitor=competitor,
                                    scope=scope,
                                    title=title,
                                    url=link,
                                    summary=snippet,
                                    publish_date=pub_date,
                                    channel=scope_config["channel"],
                                )
                            )
                            records[-1].strategy_used = list(
                                OrderedDict.fromkeys(
                                    [
                                        "Playwright查询页",
                                        "Requests结果回退",
                                        "搜索引擎兜底",
                                        scope_config["channel"],
                                    ]
                                )
                            )
                            if len(records) - scope_records_before >= max_results_per_query:
                                break

                        if len(records) - scope_records_before >= max_results_per_query:
                            break

                    if len(records) == scope_records_before:
                        push_failure(
                            competitor,
                            f"competitor_{scope}_no_results",
                            build_scope_search_url([aliases[0]], scope)[0],
                            "query completed but no results were parsed",
                        )

            context.close()
            browser.close()
    except Exception as exc:
        failures.append(
            CrawlFailure(
                source_type="外部扩展采集",
                source_name="Playwright",
                stage="launch",
                url="",
                error=f"Playwright启动失败: {exc}",
                retry_count=0,
                occurred_at=datetime.now(LOCAL_TZ).isoformat(timespec="seconds"),
                before_strategy="Playwright启动",
                adjustment_strategy="自动回退为失败记录",
                adjustment_success="失败",
                adjustment_detail="Playwright子进程启动失败，已降级为失败记录。",
                failure_attribution="本机环境权限或浏览器子进程启动受限",
            )
        )
        collect_external_records_with_requests_only()
        return records, failures

    # 限制为指定时限内（默认保留一年内，未知日期保留）
    year_start = date(as_of.year, 1, 1)
    filtered = []
    for record in records:
        if record.publish_date is None:
            filtered.append(record)
            continue
        if year_start <= record.publish_date < as_of:
            filtered.append(record)
    return filtered, failures


def render_report(
    items: list[PolicyItem],
    all_items: list[PolicyItem],
    sources: list[SourceConfig],
    as_of: date,
    stats: Counter,
) -> str:
    lines: list[str] = []
    now_str = datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S")

    lines.append("# 政府科技政策情报分析报告")
    lines.append("")
    lines.append(f"- 生成时间：{now_str}（Asia/Shanghai）")
    lines.append(f"- 统计基准日：{as_of.isoformat()}（不含当天）")
    lines.append(f"- 机构数量：{len(sources)}")
    lines.append(f"- 抓取原始条目：{len(all_items)}")
    lines.append(f"- 过滤后有效条目：{len(items)}")
    lines.append("")
    lines.append("## 抓取执行概览")
    lines.append("")
    lines.append(f"- 列表链接扫描数：{stats.get('list_links_seen', 0)}")
    lines.append(f"- 候选正文链接数：{stats.get('candidate_links', 0)}")
    lines.append(f"- 正文解析成功数：{stats.get('parsed_items', 0)}")
    lines.append(f"- 请求成功次数：{stats.get('fetch_ok', 0)}")
    lines.append(f"- 请求失败次数：{stats.get('fetch_failed', 0)}")
    lines.append("")

    windows = get_time_windows(as_of)
    category_order = ["项目", "资质", "平台", "奖励", "项目管理政策"]

    for window_name, start, end in windows:
        window_items = [item for item in items if in_window(item.publish_date, start, end)]
        lines.append(f"## {window_name}（{start.isoformat()} ~ {(end - timedelta(days=1)).isoformat()}）")
        lines.append("")
        lines.append(f"- 匹配政策数：{len(window_items)}")

        category_counter = Counter(item.category for item in window_items)
        topic_counter = Counter(topic for item in window_items for topic in item.topics)
        action_counter = Counter(item.action for item in window_items)
        agency_counter = Counter(item.source_name for item in window_items)

        lines.append(f"- 分类分布：{summarize_counter(category_counter)}")
        lines.append(f"- 主题热度：{summarize_counter(topic_counter)}")
        lines.append(f"- 动作类型：{summarize_counter(action_counter)}")
        lines.append(f"- 活跃机构：{summarize_counter(agency_counter)}")
        lines.append("")

        if not window_items:
            lines.append("本时间窗口暂无符合主题与申报/验收/资质/奖励条件的政策。")
            lines.append("")
            continue

        for category in category_order:
            category_items = [item for item in window_items if item.category == category]
            lines.append(f"### {category}（{len(category_items)}）")
            lines.append("")
            if not category_items:
                lines.append("- 暂无")
                lines.append("")
                continue

            ordered = sorted(
                category_items,
                key=lambda x: (x.publish_date or date.min, x.relevance_score),
                reverse=True,
            )
            for item in ordered[:30]:
                pub_date = item.publish_date.isoformat() if item.publish_date else "未知日期"
                topics = "、".join(item.topics) if item.topics else "无"
                deadline_text = item.deadline_text
                if deadline_text == "未明确" and item.deadline:
                    deadline_text = item.deadline.isoformat()
                lines.append(f"- [{pub_date}] [{item.title}]({item.url})")
                lines.append(f"  主管部门：{item.department}")
                lines.append(f"  分类/动作：{item.category} / {item.action}")
                lines.append(f"  专项：{item.program_name}")
                lines.append(f"  主题：{topics}")
                lines.append(f"  申报时间：{item.apply_time}")
                lines.append(f"  截止时间：{deadline_text}")
                lines.append(f"  申报要求：{item.requirement_summary}")
                lines.append(f"  简要分析：{item.analysis_summary}")
                lines.append(f"  网址：{item.url}")
            lines.append("")

    lines.append("## 机构清单")
    lines.append("")
    for source in sources:
        lines.append(f"- {source.level} | {source.name} | {source.base_url}")
    lines.append("")

    return "\n".join(lines).strip() + "\n"


def policy_item_to_row(item: PolicyItem) -> dict:
    topics = "、".join(item.topics) if item.topics else ""
    deadline_text = item.deadline_text
    if deadline_text == "未明确" and item.deadline:
        deadline_text = item.deadline.isoformat()
    if not deadline_text or deadline_text == "未明确":
        deadline_text = "-"

    apply_time = normalize_text(item.apply_time)
    if (not apply_time) or apply_time.startswith("未明确"):
        if item.publish_date:
            apply_time = f"发布时间：{item.publish_date.isoformat()}（无申报时间，按发布时间填充）"
        else:
            apply_time = "-"

    url = item.url if item.url else "-"
    return {
        "网址": url,
        "命中主题": topics,
        "专项/主题": item.program_name,
        "分类": item.category,
        "动作": item.action,
        "主管部门/机构": item.department,
        "发布日期": item.publish_date,
        "申报时间": apply_time,
        "截止时间": deadline_text,
        "申报要求": item.requirement_summary,
        "简要分析": item.analysis_summary,
        "竞争对手": "",
        "来源渠道": item.source_name,
        "来源范围": "政府/机构官网",
        "标题": item.title,
        "审核状态": item.review_status,
        "审核置信度": item.review_confidence,
        "审核说明": item.review_reason,
    }


def external_record_to_row(record: ExternalRecord) -> dict:
    topics = "、".join(record.topics) if record.topics else ""
    apply_time = f"发布时间：{record.publish_date.isoformat()}（资讯发布时间）" if record.publish_date else "-"
    url = record.url if record.url else "-"
    return {
        "网址": url,
        "命中主题": topics,
        "专项/主题": f"{record.competitor} {record.source_scope}".strip(),
        "分类": record.category,
        "动作": record.action,
        "主管部门/机构": record.source_name,
        "发布日期": record.publish_date,
        "申报时间": apply_time,
        "截止时间": "-",
        "申报要求": record.summary,
        "简要分析": f"来源：{record.channel}；范围：{record.source_scope}；摘要：{record.summary}",
        "竞争对手": record.competitor,
        "来源渠道": record.channel,
        "来源范围": record.source_scope,
        "标题": record.title,
        "审核状态": record.review_status,
        "审核置信度": record.review_confidence,
        "审核说明": record.review_reason,
    }


def row_in_window(record_date: date | None, start: date, end: date, include_unknown: bool) -> bool:
    if record_date is None:
        return include_unknown
    return start <= record_date < end


def autosize_columns(worksheet) -> None:
    widths = [58, 20, 28, 14, 14, 24, 14, 34, 22, 18, 46, 58, 18, 22, 20, 22, 26, 42, 18, 24, 22, 24]
    for idx, width in enumerate(widths, start=1):
        worksheet.column_dimensions[get_column_letter(idx)].width = width


def write_main_excel(rows: list[dict], as_of: date, output_path: Path) -> None:
    workbook = Workbook()
    workbook.remove(workbook.active)

    headers = [
        "网址",
        "命中主题",
        "专项/主题",
        "分类",
        "动作",
        "主管部门/机构",
        "发布日期",
        "申报时间",
        "截止时间",
        "申报要求",
        "简要分析",
        "竞争对手",
        "来源渠道",
        "来源范围",
        "标题",
        "审核状态",
        "审核置信度",
        "审核说明",
    ]

    windows = [
        ("今天", as_of - timedelta(days=1), as_of, False),
        ("前一周", as_of - timedelta(days=7), as_of, False),
        ("前一月", as_of - timedelta(days=30), as_of, False),
        ("当年", date(as_of.year, 1, 1), as_of, True),
    ]

    for sheet_name, start, end, include_unknown in windows:
        ws = workbook.create_sheet(sheet_name)
        ws.append(headers)
        ws.freeze_panes = "A2"
        header_fill = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")

        selected_rows = [
            row
            for row in rows
            if row_in_window(row.get("发布日期"), start, end, include_unknown=include_unknown)
        ]
        selected_rows.sort(
            key=lambda item: item.get("发布日期") or date.min,
            reverse=True,
        )

        for row in selected_rows:
            ws.append(
                [
                    safe_excel_value(row["网址"]),
                    safe_excel_value(row["命中主题"]),
                    safe_excel_value(row["专项/主题"]),
                    safe_excel_value(row["分类"]),
                    safe_excel_value(row["动作"]),
                    safe_excel_value(row["主管部门/机构"]),
                    row["发布日期"].isoformat() if row["发布日期"] else "未知",
                    safe_excel_value(row["申报时间"]),
                    safe_excel_value(row["截止时间"]),
                    safe_excel_value(row["申报要求"]),
                    safe_excel_value(row["简要分析"]),
                    safe_excel_value(row["竞争对手"]),
                    safe_excel_value(row["来源渠道"]),
                    safe_excel_value(row["来源范围"]),
                    safe_excel_value(row["标题"]),
                    safe_excel_value(row["审核状态"]),
                    f"{row['审核置信度']:.2f}" if isinstance(row["审核置信度"], (float, int)) else "",
                    safe_excel_value(row["审核说明"]),
                ]
            )
            row_idx = ws.max_row
            url_cell = ws.cell(row=row_idx, column=1)
            if isinstance(url_cell.value, str) and url_cell.value.startswith(("http://", "https://")):
                url_cell.hyperlink = url_cell.value
                url_cell.font = Font(color="0563C1", underline="single")

            row_fill = CATEGORY_ROW_FILL.get(str(row.get("分类", "")))
            if row_fill:
                for col_idx in range(1, len(headers) + 1):
                    ws.cell(row=row_idx, column=col_idx).fill = row_fill

            for col_idx in [1, 2, 3, 6, 8, 9, 10, 11, 14, 15, 18]:
                ws.cell(row=row_idx, column=col_idx).alignment = Alignment(
                    wrap_text=True,
                    vertical="top",
                )
        autosize_columns(ws)

    workbook.save(output_path)


def split_export_rows(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
) -> dict[str, list[dict]]:
    return {
        "projects": [
            policy_item_to_row(item)
            for item in policy_items
            if item.category in {"项目", "项目管理政策"}
        ],
        "awards": [
            policy_item_to_row(item)
            for item in policy_items
            if item.category == "奖励"
        ],
        "qual_platform": [
            policy_item_to_row(item)
            for item in policy_items
            if item.category in {"资质", "平台"}
        ],
        "hotspots": [external_record_to_row(record) for record in external_records],
    }


def failure_stage_suggestion(stage: str) -> str:
    if stage == "parse_listing_page":
        return "候选链接命中列表页。已优化为在候选阶段过滤列表URL并把列表页过滤改为跳过不记失败。"
    if stage in {"list_page", "article_page"}:
        return "网络波动或反爬导致请求失败。建议保留重试并增加备用URL/抓取时段轮换。"
    if stage.startswith("competitor_"):
        return "竞对检索可能受到反爬、结果页结构变化或空结果影响。已加入备用检索与二次修复。"
    if stage == "parse_title":
        return "页面标题结构不规范。已增加meta标题兜底。"
    if stage == "parse_body":
        return "正文提取过短。建议增加站点定制选择器。"
    return "建议检查URL有效性与页面结构，并按站点添加特定解析规则。"


def build_failure_recommendations(failures: list[CrawlFailure]) -> list[tuple[str, int, str]]:
    stage_counter = Counter(item.stage for item in failures)
    recommendations: list[tuple[str, int, str]] = []
    if stage_counter.get("parse_listing_page", 0):
        recommendations.append(
            (
                "列表页误识别",
                stage_counter["parse_listing_page"],
                "已优化候选链接筛选与列表页过滤逻辑，避免把列表页计入失败。",
            )
        )
    list_failures = stage_counter.get("list_page", 0) + stage_counter.get("article_page", 0)
    if list_failures:
        recommendations.append(
            (
                "站点访问失败",
                list_failures,
                "保留多次重试并新增HTTPS->HTTP兜底，建议后续按站点启用Playwright正文抓取。",
            )
        )
    competitor_failures = sum(count for stage, count in stage_counter.items() if stage.startswith("competitor_"))
    if competitor_failures:
        recommendations.append(
            (
                "竞对检索导航冲突/反爬",
                competitor_failures,
                "改为每个查询单独新建Playwright页面，且fallback成功时不记录失败。",
            )
        )
    if stage_counter.get("parse_title", 0):
        recommendations.append(
            (
                "标题提取失败",
                stage_counter["parse_title"],
                "新增meta标题兜底，降低结构不规范页面的标题缺失问题。",
            )
        )
    if stage_counter.get("parse_body", 0):
        recommendations.append(
            (
                "正文提取失败",
                stage_counter["parse_body"],
                "建议针对高频失败站点增加专属正文选择器与附件文本抽取。",
            )
        )
    if not recommendations:
        recommendations.append(("无高频失败", 0, "当前失败分布较分散，建议持续观察并按站点小步优化。"))
    return recommendations


def mark_failures_without_repair(failures: list[CrawlFailure], detail: str, strategy: str) -> list[CrawlFailure]:
    for failure in failures:
        failure.before_strategy = failure.before_strategy or default_before_strategy(failure.stage)
        failure.adjustment_strategy = failure.adjustment_strategy or strategy
        failure.adjustment_success = failure.adjustment_success or "未处理"
        failure.adjustment_detail = failure.adjustment_detail or detail
        failure.failure_attribution = failure.failure_attribution or infer_failure_attribution(failure.stage, failure.error)
    return failures


def repair_failures_with_playwright(
    failures: list[CrawlFailure],
    max_results_per_query: int = 3,
    cookie_dir: Path | None = None,
) -> list[CrawlFailure]:
    repairable_failures: list[CrawlFailure] = []
    for failure in failures:
        failure.before_strategy = failure.before_strategy or default_before_strategy(failure.stage)
        failure.failure_attribution = failure.failure_attribution or infer_failure_attribution(failure.stage, failure.error)
        policy = determine_failure_repair_policy(failure)
        if policy["action"] == "repair":
            repairable_failures.append(failure)
            continue
        apply_repair_policy_result(failure, policy)

    if not repairable_failures:
        return failures

    try:
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except Exception as exc:
        for failure in repairable_failures:
            failure.adjustment_strategy = "未执行"
            failure.adjustment_success = "失败"
            failure.adjustment_detail = f"Playwright不可用：{exc}"
        return failures

    def fetch_with_requests(url: str) -> str | None:
        session = build_direct_requests_session(url)
        try:
            for verify_ssl in (True, False):
                try:
                    response = session.get(url, timeout=20, verify=verify_ssl)
                except requests.RequestException:
                    continue
                if response.status_code >= 400 or not is_html_response(response):
                    continue
                if response.encoding in (None, "ISO-8859-1"):
                    response.encoding = response.apparent_encoding or "utf-8"
                return response.text
            return None
        except Exception:
            return None
        finally:
            session.close()

    try:
        with sync_playwright() as playwright:
            browser = playwright.chromium.launch(**build_playwright_launch_kwargs(headless=True))
            context = build_playwright_context(browser, cookie_dir)

            def fetch_with_playwright(url: str) -> str | None:
                page = context.new_page()
                try:
                    page.goto(url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(800)
                    return page.content()
                except PlaywrightTimeoutError:
                    return None
                except Exception:
                    return None
                finally:
                    page.close()

            def search_with_playwright(url: str, engine: str) -> list[tuple[str, str, str, date | None]]:
                page = context.new_page()
                try:
                    page.goto(url, wait_until="domcontentloaded", timeout=30000)
                    page.wait_for_timeout(1200)
                    return extract_results_from_playwright_page(page, engine, max_results_per_query)
                except Exception:
                    return []
                finally:
                    page.close()

            for failure in repairable_failures:
                stage = failure.stage
                failure.adjustment_title = ""
                failure.adjustment_url = ""
                failure.repair_attempts += 1

                if stage in {"list_page", "article_page"}:
                    failure.adjustment_strategy = "Requests会话复用重试 -> Playwright详情页重试"
                    html = fetch_with_requests(failure.url) or fetch_with_playwright(failure.url)
                    if html and len(normalize_text(html)) > 100:
                        soup = BeautifulSoup(html, "html.parser")
                        title = extract_title(soup)
                        excerpt = first_sentence(extract_main_text(soup), 140) or first_sentence(soup.get_text(" ", strip=True), 140)
                        failure.adjustment_success = "成功"
                        failure.adjustment_detail = "重试后页面可正常获取HTML，并提取到有效标题/正文。"
                        failure.adjustment_title = title
                        failure.adjustment_url = failure.url
                        failure.adjustment_excerpt = excerpt
                    else:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "Requests与Playwright重试后仍无法获取有效HTML。"
                    continue

                if stage == "parse_title":
                    failure.adjustment_strategy = "Playwright重抓 + meta/h1标题兜底"
                    html = fetch_with_playwright(failure.url) or fetch_with_requests(failure.url)
                    if not html:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "无法重新抓取页面。"
                        continue
                    title = extract_title(BeautifulSoup(html, "html.parser"))
                    if title:
                        failure.adjustment_success = "成功"
                        failure.adjustment_detail = "调整后可提取标题。"
                        failure.adjustment_title = title
                        failure.adjustment_url = failure.url
                        failure.adjustment_excerpt = title
                    else:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "重抓后仍无法识别标题。"
                    continue

                if stage == "parse_body":
                    failure.adjustment_strategy = "Playwright重抓 + 正文选择器重试"
                    html = fetch_with_playwright(failure.url) or fetch_with_requests(failure.url)
                    if not html:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "无法重新抓取页面。"
                        continue
                    body = extract_main_text(BeautifulSoup(html, "html.parser"))
                    if len(body) >= 60:
                        failure.adjustment_success = "成功"
                        failure.adjustment_detail = f"调整后正文长度 {len(body)}。"
                        failure.adjustment_url = failure.url
                        failure.adjustment_excerpt = truncate_text(body, 220)
                    else:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "重抓后正文仍过短。"
                    continue

                if stage.startswith("competitor_"):
                    match = re.match(r"competitor_(.+)_(?:error|timeout|no_results)", stage)
                    scope = match.group(1) if match else ""
                    failure.adjustment_strategy = "按竞对scope重建查询 + Playwright重试"
                    if scope not in COMPETITOR_SCOPE_QUERIES:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "无法识别竞对检索scope。"
                        continue
                    aliases = COMPETITOR_ALIASES.get(failure.source_name, [failure.source_name])
                    results: list[tuple[str, str, str, date | None]] = []
                    query_url = ""
                    for alias in aliases:
                        query_url, engine = build_scope_search_url([alias], scope)
                        results = search_with_playwright(query_url, engine)
                        if not results:
                            html = fetch_with_playwright(query_url) or fetch_with_requests(query_url)
                            if html:
                                results = parse_results_by_engine(engine, query_url, html, max_results_per_query)
                        if not results and engine == "google_patents":
                            fallback_bing_url = build_patent_fallback_bing_url([alias])
                            results = search_with_playwright(fallback_bing_url, "bing")
                            if not results:
                                results = fetch_search_results_with_requests(fallback_bing_url, max_results_per_query)
                        if results:
                            break
                    if results:
                        title, link, snippet, _ = results[0]
                        failure.adjustment_success = "成功"
                        failure.adjustment_detail = f"修复后获得 {len(results)} 条结果。"
                        failure.adjustment_title = title
                        failure.adjustment_url = link
                        failure.adjustment_excerpt = truncate_text(snippet, 220)
                    else:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "修复查询后仍未解析到结果。"
                    continue

                if stage.startswith("industry_"):
                    failure.adjustment_strategy = "行业热点搜索重试 + Requests/Playwright回退"
                    html = fetch_with_playwright(failure.url) or fetch_with_requests(failure.url)
                    if html and len(normalize_text(html)) > 100:
                        soup = BeautifulSoup(html, "html.parser")
                        failure.adjustment_success = "成功"
                        failure.adjustment_detail = "行业热点搜索页重试后可获取内容。"
                        failure.adjustment_url = failure.url
                        failure.adjustment_title = extract_title(soup)
                        failure.adjustment_excerpt = first_sentence(extract_main_text(soup), 160)
                    else:
                        failure.adjustment_success = "失败"
                        failure.adjustment_detail = "行业热点搜索页重试后仍无法获取有效内容。"
                    continue

                failure.adjustment_strategy = "仅记录"
                failure.adjustment_success = "未处理"
                failure.adjustment_detail = "当前阶段未定义专项修复策略。"

            context.close()
            browser.close()
    except Exception as exc:
        for failure in repairable_failures:
            failure.adjustment_strategy = failure.adjustment_strategy or "未执行"
            failure.adjustment_success = "失败"
            failure.adjustment_detail = f"Playwright启动失败：{exc}"

    return failures


def load_latest_failures_from_excel(output_dir: Path) -> list[CrawlFailure]:
    candidates: list[Path] = []
    search_dirs: list[Path] = [output_dir]
    parent_dir = output_dir.parent
    if parent_dir and parent_dir.exists():
        sibling_dirs = sorted(
            [item for item in parent_dir.iterdir() if item.is_dir() and item != output_dir],
            key=lambda path: path.name,
            reverse=True,
        )
        search_dirs.extend(sibling_dirs)

    for search_dir in search_dirs:
        candidates.extend(sorted(search_dir.glob("爬取记录和总结_*.xlsx"), reverse=True))
        candidates.extend(sorted(search_dir.glob("失败记录_*.xlsx"), reverse=True))
        if candidates:
            break
    if not candidates:
        return []

    try:
        from openpyxl import load_workbook
    except Exception:
        return []

    workbook = load_workbook(candidates[0])
    if "失败记录" not in workbook.sheetnames:
        return []
    worksheet = workbook["失败记录"]
    rows = list(worksheet.iter_rows(values_only=True))
    if len(rows) < 2:
        return []

    headers = [normalize_text(str(item or "")) for item in rows[0]]
    header_map = {name: idx for idx, name in enumerate(headers)}

    def cell(row: tuple[Any, ...], name: str, default: Any = "") -> Any:
        alias_map = {
            "错误": ["错误", "原始错误"],
            "调整后策略": ["调整后策略", "采取的措施"],
            "是否修复成功": ["是否修复成功", "最终结果"],
            "失败归因": ["失败归因", "失败具体原因"],
            "最终爬取内容": ["最终爬取内容"],
        }
        idx = None
        for candidate_name in alias_map.get(name, [name]):
            idx = header_map.get(candidate_name)
            if idx is not None:
                break
        if idx is None or idx >= len(row):
            return default
        value = row[idx]
        return default if value is None else value

    failures: list[CrawlFailure] = []
    for row in rows[1:]:
        url = normalize_text(str(cell(row, "URL", "")))
        if not url:
            continue
        failures.append(
            CrawlFailure(
                source_type=normalize_text(str(cell(row, "来源类型", ""))),
                source_name=normalize_text(str(cell(row, "来源机构", ""))),
                stage=normalize_text(str(cell(row, "阶段", ""))),
                url=url,
                error=normalize_text(str(cell(row, "错误", ""))),
                retry_count=int(cell(row, "重试次数", 0) or 0),
                occurred_at=normalize_text(str(cell(row, "时间", ""))),
                before_strategy=normalize_text(str(cell(row, "调整前策略", ""))),
                adjustment_strategy=normalize_text(str(cell(row, "调整后策略", ""))),
                adjustment_success=normalize_text(str(cell(row, "是否修复成功", "未处理"))) or "未处理",
                adjustment_detail=normalize_text(str(cell(row, "修复详情", ""))),
                adjustment_title=normalize_text(str(cell(row, "修复后命中标题", ""))),
                adjustment_url=normalize_text(str(cell(row, "修复后命中链接", ""))),
                adjustment_excerpt=normalize_text(str(cell(row, "最终爬取内容", ""))),
                failure_attribution=normalize_text(str(cell(row, "失败归因", ""))),
                repair_attempts=int(cell(row, "修复尝试次数", 0) or 0),
                from_previous_failure_replay=normalize_text(
                    str(cell(row, "是否来自上次失败复盘", "是"))
                )
                or "是",
            )
        )
    return failures


def clone_site_strategies(site_strategies: dict[str, SiteStrategy]) -> dict[str, SiteStrategy]:
    return {
        host: SiteStrategy(
            extra_seed_urls=list(strategy.extra_seed_urls),
            list_link_selectors=list(strategy.list_link_selectors),
            title_selectors=list(strategy.title_selectors),
            article_selectors=list(strategy.article_selectors),
            playwright_wait_for=strategy.playwright_wait_for,
            prefer_playwright=strategy.prefer_playwright,
            url_variants=list(strategy.url_variants),
            request_headers=dict(strategy.request_headers),
            allow_insecure_ssl=strategy.allow_insecure_ssl,
            min_delay_sec=strategy.min_delay_sec,
            notes=strategy.notes,
        )
        for host, strategy in site_strategies.items()
    }


def apply_previous_failure_optimizations(
    output_dir: Path,
    site_strategies: dict[str, SiteStrategy],
    query_templates: dict[str, dict[str, str]],
    max_results_per_query: int,
    cookie_dir: Path | None = None,
    allow_playwright_repair: bool = True,
) -> tuple[dict[str, SiteStrategy], dict[str, dict[str, str]], list[CrawlFailure], list[str]]:
    previous_failures = load_latest_failures_from_excel(output_dir)
    optimized_strategies = clone_site_strategies(site_strategies)
    optimized_queries = {scope: dict(config) for scope, config in query_templates.items()}
    if not previous_failures:
        return optimized_strategies, optimized_queries, [], []

    repaired_failures = (
        repair_failures_with_playwright(
            previous_failures,
            max_results_per_query=max_results_per_query,
            cookie_dir=cookie_dir,
        )
        if allow_playwright_repair
        else mark_failures_without_repair(
            previous_failures,
            detail="本次运行已关闭 Playwright 修复，沿用上次失败记录做规则级策略优化。",
            strategy="未执行（本次关闭Playwright修复）",
        )
    )
    notes: list[str] = []

    for failure in repaired_failures:
        failure.from_previous_failure_replay = "是"
        if failure.stage.startswith("competitor_"):
            match = re.match(r"competitor_(.+)_(?:error|timeout|no_results)", failure.stage)
            scope = match.group(1) if match else ""
            if scope in optimized_queries and failure.adjustment_success == "失败":
                query = optimized_queries[scope].get("query", "")
                if "site:36kr.com" not in query:
                    optimized_queries[scope]["query"] = (
                        f"{query} OR site:news.qq.com OR site:weixin.qq.com OR site:36kr.com OR site:ithome.com"
                    ).strip()
                    notes.append(f"竞对 scope {scope} 根据上次失败记录扩充媒体兜底关键词。")
            continue

        hostname = (urlparse(failure.url).hostname or "").lower().strip()
        if not hostname:
            continue

        strategy = optimized_strategies.setdefault(hostname, SiteStrategy())
        if failure.failure_attribution in {"403/401 权限拦截", "超时/等待不足", "动态渲染缺失"}:
            if not strategy.prefer_playwright:
                strategy.prefer_playwright = True
                notes.append(f"{hostname} 根据上次失败记录启用 Playwright 最终兜底。")
            if not strategy.playwright_wait_for:
                strategy.playwright_wait_for = "body"
            strategy.min_delay_sec = max(strategy.min_delay_sec, 1.0)
            strategy.request_headers.update(
                {
                    "Referer": f"https://{hostname}/",
                    "Sec-Fetch-Mode": "navigate",
                    "Sec-Fetch-Site": "same-origin",
                }
            )

        if failure.failure_attribution == "SSL/TLS 握手异常":
            strategy.allow_insecure_ssl = True
            if "http://{url[8:]}" not in strategy.url_variants:
                strategy.url_variants.append("http://{url[8:]}")
            notes.append(f"{hostname} 根据上次失败记录启用 SSL/TLS 白名单兜底与 HTTP 变体。")

        if failure.failure_attribution == "502/503/网关错误":
            strategy.min_delay_sec = max(strategy.min_delay_sec, 1.2)
            notes.append(f"{hostname} 根据上次失败记录增加节流与退避等待。")

        if failure.failure_attribution == "列表页解析失配":
            for seed_url in [failure.url, failure.adjustment_url]:
                if seed_url and seed_url.startswith(("http://", "https://")) and seed_url not in strategy.extra_seed_urls:
                    strategy.extra_seed_urls.append(seed_url)
            notes.append(f"{hostname} 根据上次失败记录补充列表页 seed 与回退入口。")

        if failure.stage in {"parse_body", "parse_title"} or failure.failure_attribution == "正文选择器失配":
            for selector in [".TRS_Editor", ".content", ".article", "article", ".news-content"]:
                if selector not in strategy.article_selectors:
                    strategy.article_selectors.append(selector)
            notes.append(f"{hostname} 根据上次解析失败补充正文/标题选择器。")

        recovered_url = failure.adjustment_url or failure.url
        if recovered_url.startswith(("http://", "https://")) and recovered_url not in strategy.extra_seed_urls:
            strategy.extra_seed_urls.append(recovered_url)
            notes.append(f"{hostname} 根据上次失败修复结果补充 seed：{recovered_url}")

    return optimized_strategies, optimized_queries, repaired_failures, list(OrderedDict.fromkeys(notes))


def collect_optimized_hostnames(previous_repaired_failures: list[CrawlFailure], optimization_notes: list[str]) -> set[str]:
    hostnames: set[str] = set()
    for failure in previous_repaired_failures:
        hostname = (urlparse(failure.adjustment_url or failure.url).hostname or "").lower().strip()
        if hostname:
            hostnames.add(hostname)
    for note in optimization_notes:
        match = re.search(r"([a-z0-9.-]+\.[a-z]{2,})", note.lower())
        if match:
            hostnames.add(match.group(1))
    return hostnames


def build_success_strategy_summary(policy_items: list[PolicyItem], external_records: list[ExternalRecord]) -> list[str]:
    counter = Counter(
        step
        for item in list(policy_items) + list(external_records)
        for step in item.strategy_used
        if normalize_text(step)
    )
    return [f"{name}({count})" for name, count in counter.most_common(10)]


def collect_source_site_rows(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    sources: list[SourceConfig],
    source_run_stats: dict[str, SourceRunStat],
    optimized_hostnames: set[str],
    report_start: datetime | None,
    report_end: datetime | None,
) -> list[list[Any]]:
    policy_by_source: dict[str, list[PolicyItem]] = {}
    for item in policy_items:
        policy_by_source.setdefault(item.source_name or item.department or "未知来源", []).append(item)

    external_by_source: dict[str, list[ExternalRecord]] = {}
    for record in external_records:
        external_by_source.setdefault(record.source_name or record.channel or "未知来源", []).append(record)

    source_lookup = {source.name: source for source in sources}
    all_source_names = list(
        OrderedDict.fromkeys(
            list(source_run_stats.keys()) + list(policy_by_source.keys()) + list(external_by_source.keys())
        )
    )
    window_label = format_window_label(report_start, report_end) if report_start and report_end else "-"

    rows: list[list[Any]] = []
    for source_name in all_source_names:
        source_items = policy_by_source.get(source_name, [])
        source_records = external_by_source.get(source_name, [])
        source_stat = source_run_stats.get(source_name)
        source = source_lookup.get(source_name)
        urls = [item.url for item in source_items] + [record.url for record in source_records]
        optimized = any((urlparse(url).hostname or "").lower().strip() in optimized_hostnames for url in urls)
        strategy_steps = source_stat.success_strategies if source_stat else []
        if not strategy_steps:
            strategy_steps = list(
                OrderedDict.fromkeys(
                    [step for item in source_items for step in item.strategy_used]
                    + [step for record in source_records for step in record.strategy_used]
                )
            )
        title_samples = [item.title for item in source_items[:3]] + [record.title for record in source_records[:3]]
        overview = (
            f"站点级成功：政策 {len(source_items)} 条，热点/案例 {len(source_records)} 条。"
            if (source_items or source_records)
            else "本轮未命中有效内容。"
        )
        rows.append(
            [
                "站点级",
                source_name,
                source_stat.source_type if source_stat else (source.level if source else ("外部热点/竞对" if source_records else "政策来源")),
                window_label,
                source_stat.list_pages_scanned if source_stat else 0,
                source_stat.candidate_links if source_stat else 0,
                source_stat.successful_articles if source_stat else len(source_items) + len(source_records),
                len(source_items) + len(source_records),
                " -> ".join(strategy_steps[:6]) if strategy_steps else "-",
                "是" if optimized else "否",
                overview,
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "；".join(title_samples) if title_samples else "-",
                "",
                "",
            ]
        )
    return rows


def collect_article_success_rows(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord] | None,
    optimized_hostnames: set[str],
) -> list[list[Any]]:
    rows: list[list[Any]] = []
    case_records = case_records or []
    for item in policy_items:
        optimized = (urlparse(item.url).hostname or "").lower().strip() in optimized_hostnames
        rows.append(
            [
                "文章级",
                item.source_name or item.department or "-",
                item.source_level or "政策来源",
                "",
                "",
                "",
                "",
                "",
                "",
                "是" if optimized else "否",
                "已抓取政策正文并完成筛选。",
                item.title,
                format_publish_stamp(item.publish_date, item.publish_at),
                item.source_name or item.department or "-",
                get_policy_report_link(item),
                item.category,
                "、".join(item.topics) or "-",
                " -> ".join(item.strategy_used) if item.strategy_used else "-",
                normalize_text(item.body_excerpt) or normalize_text(item.body_text[:220]) or item.report_summary or build_policy_summary(item),
                "是" if "模型" in item.review_status else "否",
                item.review_status or "-",
            ]
        )
    for record in external_records:
        optimized = (urlparse(record.url).hostname or "").lower().strip() in optimized_hostnames
        rows.append(
            [
                "文章级",
                record.source_name or record.channel or "-",
                "外部热点/竞对",
                "",
                "",
                "",
                "",
                "",
                "",
                "是" if optimized else "否",
                "已抓取新闻正文并完成筛选。",
                record.title,
                format_publish_stamp(record.publish_date, record.publish_at),
                record.source_name or record.channel or "-",
                get_external_report_link(record),
                record.source_scope or record.action or "行业热点",
                "、".join(record.topics) or "-",
                " -> ".join(record.strategy_used) if record.strategy_used else "-",
                normalize_text(record.content_excerpt) or normalize_text(record.content_text[:220]) or record.report_summary or external_summary_text(record),
                "是" if "模型" in record.review_status else "否",
                record.review_status or "-",
            ]
        )
    for record in case_records:
        optimized = (urlparse(record.url).hostname or "").lower().strip() in optimized_hostnames
        rows.append(
            [
                "文章级",
                record.source_name or record.channel or "-",
                "案例来源",
                "",
                "",
                "",
                "",
                "",
                "",
                "是" if optimized else "否",
                "已抓取案例/红线正文并完成筛选。",
                record.title,
                format_publish_stamp(record.publish_date, record.publish_at),
                record.source_name or record.channel or "-",
                get_external_report_link(record),
                record.source_scope or record.action or "案例信息",
                "、".join(record.topics) or "-",
                " -> ".join(record.strategy_used) if record.strategy_used else "-",
                normalize_text(record.content_excerpt) or normalize_text(record.content_text[:220]) or record.report_summary or external_summary_text(record),
                "是" if "模型" in record.review_status else "否",
                record.review_status or "-",
            ]
        )
    return rows


def write_crawl_records_excel(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    failures: list[CrawlFailure],
    output_path: Path,
    sources: list[SourceConfig],
    source_run_stats: dict[str, SourceRunStat],
    optimized_hostnames: set[str],
    optimization_notes: list[str],
    report_start: datetime | None,
    report_end: datetime | None,
    case_records: list[ExternalRecord] | None = None,
) -> None:
    case_records = case_records or []
    workbook = Workbook()
    success_ws = workbook.active
    success_ws.title = "成功记录"
    success_headers = [
        "记录层级",
        "来源名称",
        "来源类型",
        "抓取窗口",
        "扫描列表页数",
        "候选链接数",
        "成功正文数",
        "命中条数",
        "主要成功策略",
        "是否使用历史失败优化",
        "抓取结果概述",
        "标题",
        "发布时间",
        "来源机构",
        "URL",
        "记录类别",
        "命中主题",
        "采用策略",
        "具体抓取内容",
        "是否经LLM复核",
        "复核结果",
    ]
    success_ws.append(success_headers)
    success_ws.freeze_panes = "A2"
    for col_idx in range(1, len(success_headers) + 1):
        cell = success_ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    success_rows = collect_source_site_rows(
        policy_items,
        external_records + case_records,
        sources,
        source_run_stats,
        optimized_hostnames,
        report_start,
        report_end,
    ) + collect_article_success_rows(policy_items, external_records, case_records, optimized_hostnames)
    for row in success_rows:
        success_ws.append([safe_excel_value(value) for value in row])
        row_idx = success_ws.max_row
        url_cell = success_ws.cell(row=row_idx, column=15)
        if isinstance(url_cell.value, str) and url_cell.value.startswith(("http://", "https://")):
            url_cell.hyperlink = url_cell.value
            url_cell.font = Font(color="0563C1", underline="single")
    for row in success_ws.iter_rows(min_row=2, max_row=success_ws.max_row, min_col=1, max_col=len(success_headers)):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    autosize_columns(success_ws)

    ws = workbook.create_sheet("失败记录")
    failure_headers = [
        "时间",
        "来源类型",
        "来源机构",
        "阶段",
        "URL",
        "原始错误",
        "失败具体原因",
        "重试次数",
        "调整前策略",
        "采取的措施",
        "最终结果",
        "修复详情",
        "修复后命中标题",
        "修复后命中链接",
        "最终爬取内容",
        "失败归因",
        "修复尝试次数",
        "是否来自上次失败复盘",
    ]
    ws.append(failure_headers)
    ws.freeze_panes = "A2"
    for col_idx in range(1, len(failure_headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", start_color="9E2A2B", end_color="9E2A2B")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for failure in failures:
        ws.append(
            [
                safe_excel_value(failure.occurred_at),
                safe_excel_value(failure.source_type),
                safe_excel_value(failure.source_name),
                safe_excel_value(failure.stage),
                safe_excel_value(failure.url),
                safe_excel_value(failure.error),
                safe_excel_value(f"{failure.failure_attribution}；{failure.adjustment_detail or failure.error}".strip("；")),
                failure.retry_count,
                safe_excel_value(failure.before_strategy),
                safe_excel_value(failure.adjustment_strategy),
                safe_excel_value(failure.adjustment_success),
                safe_excel_value(failure.adjustment_detail),
                safe_excel_value(failure.adjustment_title),
                safe_excel_value(failure.adjustment_url),
                safe_excel_value(failure.adjustment_excerpt),
                safe_excel_value(failure.failure_attribution),
                failure.repair_attempts,
                safe_excel_value(failure.from_previous_failure_replay),
            ]
        )
        row_idx = ws.max_row
        for column_index in [5, 14]:
            link_cell = ws.cell(row=row_idx, column=column_index)
            if isinstance(link_cell.value, str) and link_cell.value.startswith(("http://", "https://")):
                link_cell.hyperlink = link_cell.value
                link_cell.font = Font(color="0563C1", underline="single")
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(failure_headers)):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    autosize_columns(ws)

    analysis_ws = workbook.create_sheet("总结分析")
    analysis_ws.append(["分析维度", "指标", "数量/内容", "说明"])
    for col_idx in range(1, 5):
        cell = analysis_ws.cell(row=1, column=col_idx)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(fill_type="solid", start_color="1F4E78", end_color="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    source_rows = collect_source_site_rows(
        policy_items,
        external_records + case_records,
        sources,
        source_run_stats,
        optimized_hostnames,
        report_start,
        report_end,
    )
    total_sources = len(sources) if sources else len(source_rows)
    success_source_names = {row[1] for row in source_rows if row[7]}
    failed_source_names = {failure.source_name for failure in failures if failure.source_name}
    repair_success_count = sum(1 for failure in failures if failure.adjustment_success == "成功")
    case_entries = collect_case_entries(policy_items, external_records, case_records, limit=max(DETAIL_TOP_N // 2, 20))
    analysis_ws.append(["总体", "总来源数", total_sources, "按本轮配置来源与成功来源合并统计。"])
    analysis_ws.append(["总体", "成功来源数", len(success_source_names), "至少产出 1 条有效记录的来源。"])
    analysis_ws.append(["总体", "失败来源数", len(failed_source_names), "本轮仍存在抓取或解析失败的来源。"])
    analysis_ws.append(["总体", "成功率", f"{(len(success_source_names) / total_sources * 100):.1f}%" if total_sources else "0.0%", "来源级成功率。"])
    analysis_ws.append(["总体", "文章级成功数", len(policy_items) + len(external_records) + len(case_records), "成功保留下来的政策、热点与案例记录。"])
    analysis_ws.append(["总体", "政策数", len(policy_items), "已通过规则/模型筛选的政策信息。"])
    analysis_ws.append(["总体", "热点数", len(external_records), "已通过规则/模型筛选的行业热点与竞对信息。"])
    analysis_ws.append(["总体", "案例数", len(case_entries), "由政策与热点派生的案例信息。"])
    analysis_ws.append(["总体", "修复成功数", repair_success_count, "失败记录二次修复成功数。"])
    analysis_ws.append(["总体", "上次失败驱动优化命中数", len(optimized_hostnames), "按历史失败记录触发的来源/域名优化命中数。"])

    stage_counter = Counter(item.stage for item in failures)
    for stage, count in stage_counter.most_common(20):
        analysis_ws.append(["按阶段", stage, count, failure_stage_suggestion(stage)])

    source_counter = Counter(item.source_name for item in failures)
    for source_name, count in source_counter.most_common(15):
        analysis_ws.append(["按来源机构", source_name, count, "优先为该机构补充更精准seed与正文选择器。"])

    for issue, count, suggestion in build_failure_recommendations(failures):
        analysis_ws.append(["重点问题", issue, count, suggestion])

    for note in list(OrderedDict.fromkeys(optimization_notes)):
        analysis_ws.append(["策略优化", "本轮新增策略建议", note, "来自上次失败记录分析与本轮运行总结。"])

    for row in analysis_ws.iter_rows(min_row=2, max_row=analysis_ws.max_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    autosize_columns(analysis_ws)

    workbook.save(output_path)


def write_failures_excel(failures: list[CrawlFailure], output_path: Path) -> None:
    write_crawl_records_excel(
        policy_items=[],
        external_records=[],
        failures=failures,
        output_path=output_path,
        sources=[],
        source_run_stats={},
        optimized_hostnames=set(),
        optimization_notes=[],
        report_start=None,
        report_end=None,
    )


def expand_report_bundles(raw_value: str) -> tuple[str, ...]:
    return DEFAULT_REPORT_BUNDLES


def build_report_header_lines(
    title: str,
    subtitle: str,
    as_of: date,
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    failures: list[CrawlFailure],
    stats: Counter,
) -> list[str]:
    return [
        f"# {title}",
        subtitle,
        "",
        f"- 生成时间：{datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 统计基准日：{as_of.isoformat()}（不含当天）",
        f"- 政策条数：{len(policy_items)}",
        f"- 热点/竞对条数：{len(external_records)}",
        f"- 失败记录：{len(failures)}",
        f"- 列表扫描：{stats.get('list_links_seen', 0)} | 候选链接：{stats.get('candidate_links', 0)} | 正文解析：{stats.get('parsed_items', 0)}",
        "",
    ]


def append_policy_entries(lines: list[str], items: list[PolicyItem]) -> None:
    if not items:
        lines.append("- 暂无")
        lines.append("")
        return
    ordered = sorted(items, key=lambda item: (item.publish_date or date.min, item.relevance_score), reverse=True)
    for item in ordered:
        lines.append(f"- [{item.publish_date.isoformat() if item.publish_date else '未知日期'}] {item.title}")
        lines.append(f"  主管部门：{item.department}")
        lines.append(f"  专项/主题：{item.program_name}")
        lines.append(f"  分类/动作：{item.category} / {item.action}")
        lines.append(f"  命中主题：{'、'.join(item.topics) if item.topics else '-'}")
        lines.append(f"  申报时间：{item.apply_time}")
        lines.append(f"  截止时间：{item.deadline_text if item.deadline_text and item.deadline_text != '未明确' else '-'}")
        lines.append(f"  申报要求：{item.requirement_summary}")
        lines.append(f"  简要分析：{item.analysis_summary}")
        lines.append(f"  网址：{item.url}")
        if item.strategy_used:
            lines.append(f"  抓取策略：{' -> '.join(item.strategy_used)}")
    lines.append("")


def append_external_entries(lines: list[str], records: list[ExternalRecord]) -> None:
    if not records:
        lines.append("- 暂无")
        lines.append("")
        return
    ordered = sorted(records, key=lambda item: (item.publish_date or date.min, item.title), reverse=True)
    for record in ordered:
        lines.append(f"- [{record.publish_date.isoformat() if record.publish_date else '未知日期'}] {record.title}")
        lines.append(f"  竞争对手：{record.competitor}")
        lines.append(f"  范围：{record.source_scope}")
        lines.append(f"  命中主题：{'、'.join(record.topics) if record.topics else '-'}")
        lines.append(f"  来源渠道：{record.channel}")
        lines.append(f"  摘要：{record.summary}")
        lines.append(f"  网址：{record.url}")
        if record.strategy_used:
            lines.append(f"  抓取策略：{' -> '.join(record.strategy_used)}")
    lines.append("")


def append_failure_summary(lines: list[str], failures: list[CrawlFailure]) -> None:
    lines.append("## 失败摘要")
    lines.append("")
    if not failures:
        lines.append("- 本次运行无失败记录。")
        lines.append("")
        return
    stage_counter = Counter(item.stage for item in failures)
    source_counter = Counter(item.source_name for item in failures)
    success_count = sum(1 for failure in failures if failure.adjustment_success == "成功")
    lines.append(f"- 失败总数：{len(failures)}")
    lines.append(f"- 修复成功数：{success_count}")
    lines.append(f"- 高频阶段：{summarize_counter(stage_counter)}")
    lines.append(f"- 高频来源：{summarize_counter(source_counter)}")
    lines.append("")
    for failure in failures[:25]:
        lines.append(f"- [{failure.stage}] {failure.source_name}")
        lines.append(f"  URL：{failure.url}")
        lines.append(f"  错误：{failure.error}")
        lines.append(f"  调整前策略：{failure.before_strategy}")
        lines.append(f"  调整后策略：{failure.adjustment_strategy}")
        lines.append(f"  是否修复成功：{failure.adjustment_success}")
        lines.append(f"  失败归因：{failure.failure_attribution}")
        if failure.adjustment_url:
            lines.append(f"  修复后命中链接：{failure.adjustment_url}")
    lines.append("")


def render_policy_sections(lines: list[str], items: list[PolicyItem], as_of: date, category_filters: set[str] | None = None) -> None:
    windows = [
        ("今天", as_of - timedelta(days=1), as_of),
        ("前一周", as_of - timedelta(days=7), as_of),
        ("前一月", as_of - timedelta(days=30), as_of),
        ("当年", date(as_of.year, 1, 1), as_of),
    ]
    category_order = ["项目", "项目管理政策", "奖励", "资质", "平台"]
    filtered_items = [item for item in items if not category_filters or item.category in category_filters]
    for window_name, start, end in windows:
        lines.append(f"## {window_name}")
        lines.append("")
        window_items = [item for item in filtered_items if row_in_window(item.publish_date, start, end, include_unknown=(window_name == '当年'))]
        lines.append(f"- 命中政策数：{len(window_items)}")
        lines.append("")
        if category_filters and len(category_filters) == 1:
            append_policy_entries(lines, window_items)
            continue
        for category in category_order:
            category_items = [item for item in window_items if item.category == category]
            if category_filters and category not in category_filters:
                continue
            lines.append(f"### {category}（{len(category_items)}）")
            lines.append("")
            append_policy_entries(lines, category_items)


def render_external_sections(lines: list[str], records: list[ExternalRecord], as_of: date) -> None:
    windows = [
        ("今天", as_of - timedelta(days=1), as_of),
        ("前一周", as_of - timedelta(days=7), as_of),
        ("前一月", as_of - timedelta(days=30), as_of),
        ("当年", date(as_of.year, 1, 1), as_of),
    ]
    scope_order = ["专利", "标准", "论文", "技术实时资讯"]
    for window_name, start, end in windows:
        lines.append(f"## {window_name}")
        lines.append("")
        window_records = [item for item in records if row_in_window(item.publish_date, start, end, include_unknown=(window_name == '当年'))]
        lines.append(f"- 命中热点数：{len(window_records)}")
        lines.append("")
        for scope in scope_order:
            scope_records = [item for item in window_records if item.source_scope == scope]
            lines.append(f"### {scope}（{len(scope_records)}）")
            lines.append("")
            append_external_entries(lines, scope_records)


def build_report_text(
    bundle_name: str,
    policy_items: list[PolicyItem],
    all_policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    failures: list[CrawlFailure],
    sources: list[SourceConfig],
    as_of: date,
    stats: Counter,
    report_options: ReportOptions,
) -> str:
    title = report_options.titles.get(bundle_name, DEFAULT_REPORT_TITLES.get(bundle_name, bundle_name))
    lines = build_report_header_lines(
        title=title,
        subtitle=report_options.subtitle,
        as_of=as_of,
        policy_items=policy_items,
        external_records=external_records,
        failures=failures,
        stats=stats,
    )

    if bundle_name == "summary":
        lines.append("## 采集范围")
        lines.append("")
        lines.append(f"- 来源机构数量：{len(sources)}")
        lines.append(f"- 原始政策条目：{len(all_policy_items)}")
        lines.append("")
        render_policy_sections(lines, policy_items, as_of)
        lines.append("## 热点资讯与竞对技术进展")
        lines.append("")
        render_external_sections(lines, external_records, as_of)
        append_failure_summary(lines, failures)
    elif bundle_name == "policy":
        render_policy_sections(lines, policy_items, as_of)
        append_failure_summary(lines, failures)
    elif bundle_name == "hotspot":
        render_external_sections(lines, external_records, as_of)
        append_failure_summary(lines, failures)
    elif bundle_name == "projects":
        render_policy_sections(lines, policy_items, as_of, {"项目", "项目管理政策"})
    elif bundle_name == "awards":
        render_policy_sections(lines, policy_items, as_of, {"奖励"})
    elif bundle_name == "qual_platform":
        render_policy_sections(lines, policy_items, as_of, {"资质", "平台"})
    elif bundle_name == "hotspots":
        render_external_sections(lines, external_records, as_of)
    else:
        render_policy_sections(lines, policy_items, as_of)

    return "\n".join(lines).strip() + "\n"


def truncate_text(text: str, limit: int = 160) -> str:
    cleaned = normalize_text(text)
    if len(cleaned) <= limit:
        return cleaned
    return f"{cleaned[:limit].rstrip()}..."


def format_cn_month_day(publish_date: date | None, publish_at: datetime | None) -> str:
    if publish_at:
        localized = publish_at.astimezone(LOCAL_TZ)
        return f"{localized.month}月{localized.day}日"
    if publish_date:
        return f"{publish_date.month}月{publish_date.day}日"
    return "近日"


def wrap_brief_title(title: str) -> str:
    cleaned = normalize_text(title)
    if not cleaned:
        return "《相关信息》"
    if "《" in cleaned and "》" in cleaned:
        return cleaned
    return f"《{cleaned}》"


def build_topic_phrase(topics: list[str]) -> str:
    normalized = [normalize_text(topic) for topic in topics if normalize_text(topic)]
    if not normalized:
        return "相关方向"
    return "、".join(normalized[:3])


def first_sentence(text: str, limit: int = 90) -> str:
    cleaned = normalize_text(text)
    if not cleaned:
        return ""
    sentence = re.split(r"[。；!?]", cleaned, maxsplit=1)[0]
    return truncate_text(sentence, limit)


def extract_submission_phrase(text: str) -> str:
    cleaned = normalize_text(text).rstrip("。；")
    if not cleaned:
        return ""
    if any(keyword in cleaned for keyword in ["提交至", "报送至", "登录", "通过", "上传至", "发送至"]):
        return cleaned
    return ""


def build_policy_action_phrase(item: PolicyItem) -> str:
    text = " ".join(
        [
            item.title,
            item.requirement_summary,
            item.analysis_summary,
            item.body_excerpt,
        ]
    )
    topic_phrase = build_topic_phrase(item.topics)
    if item.category == "项目管理政策":
        return f"对科研项目管理和资金使用提出要求，重点涉及{topic_phrase}"
    if item.category == "奖励":
        return f"启动奖励申报或公示，重点涉及{topic_phrase}"
    if item.category in {"资质", "平台"}:
        return f"组织开展{item.category}申报或认定，重点涉及{topic_phrase}"
    if any(keyword in text for keyword in ["补贴", "补助", "资助", "奖补", "奖励", "支持"]):
        return f"围绕{topic_phrase}给予补贴或项目支持"
    return f"围绕{topic_phrase}发布{item.category}相关通知"


def build_policy_submission_phrase(item: PolicyItem) -> str:
    apply_phrase = extract_submission_phrase(item.apply_time)
    if apply_phrase:
        return apply_phrase
    if item.deadline_text and item.deadline_text != "未明确":
        normalized_deadline = normalize_text(item.deadline_text).replace("截至", "").replace("截止", "")
        return f"申报材料须于{normalized_deadline}前提交"
    return ""


def build_policy_summary_fallback(item: PolicyItem) -> str:
    topic_phrase = build_topic_phrase(item.topics)
    pieces: list[str] = []
    if item.program_name:
        pieces.append(f"专项/主题为{item.program_name}，重点覆盖{topic_phrase}。")
    elif item.category == "项目管理政策":
        pieces.append(f"该条信息聚焦{topic_phrase}相关科研项目管理与资金使用要求。")
    else:
        pieces.append(f"该条信息重点覆盖{topic_phrase}相关事项。")

    seed_sentences = [
        first_sentence(item.requirement_summary, 120),
        first_sentence(item.analysis_summary, 120),
        first_sentence(item.body_excerpt, 120),
    ]
    for sentence in seed_sentences:
        if sentence and sentence not in "".join(pieces):
            pieces.append(sentence.rstrip("。；") + "。")
    submission_phrase = build_policy_submission_phrase(item)
    if submission_phrase and submission_phrase not in "".join(pieces):
        pieces.append(submission_phrase.rstrip("。；") + "。")
    return truncate_text("".join(pieces), 220) or "请查看原文。"


def build_policy_brief_intro_fallback(item: PolicyItem) -> str:
    publish_label = format_cn_month_day(item.publish_date, item.publish_at)
    publisher = item.source_name or item.department or "相关部门"
    submission_phrase = build_policy_submission_phrase(item)
    key_point = (
        f"{publish_label}，{publisher}发布{wrap_brief_title(item.title)}，"
        f"{build_policy_action_phrase(item)}"
    )
    if submission_phrase:
        key_point = f"{key_point}，{submission_phrase}"
    return truncate_text(key_point.rstrip("，；") + "。", 160) or "请查看原文。"


def build_external_brief_intro_fallback(record: ExternalRecord) -> str:
    publish_label = format_cn_month_day(record.publish_date, record.publish_at)
    publisher = record.source_name or record.channel or "相关来源"
    topic_phrase = build_topic_phrase(record.topics)
    summary_seed = first_sentence(record.summary, 90) or "披露了最新动态"
    text = f"{publish_label}，{publisher}发布《{normalize_text(record.title)}》，{summary_seed}，重点涉及{topic_phrase}。"
    return truncate_text(text, 160) or "请查看原文。"


def build_external_summary_fallback(record: ExternalRecord) -> str:
    topic_phrase = build_topic_phrase(record.topics)
    seed = first_sentence(record.summary, 120)
    pieces = [
        f"该动态重点涉及{topic_phrase}，来源渠道为{record.channel or '公开网络'}。",
    ]
    if seed:
        pieces.append(seed.rstrip("。；") + "。")
    if record.competitor:
        pieces.append(f"涉及主体为{record.competitor}。")
    return truncate_text("".join(OrderedDict.fromkeys(pieces)), 220) or "请查看原文。"


def build_case_brief_intro_fallback(entry: dict[str, str]) -> str:
    publish_time = normalize_text(entry.get("publish_time", "")) or "近日"
    publisher = normalize_text(entry.get("publisher", "")) or "相关来源"
    title = wrap_brief_title(entry.get("title", "相关案例"))
    case_type = normalize_text(entry.get("case_type", "")) or "案例信息"
    intro = first_sentence(entry.get("intro", ""), 90) or first_sentence(entry.get("summary", ""), 90) or "请关注原文。"
    return truncate_text(f"{publish_time}，{publisher}披露{title}，属于{case_type}，{intro}。", 160)


def build_case_summary_fallback(entry: dict[str, str]) -> str:
    summary = first_sentence(entry.get("summary", ""), 140) or "请查看原文。"
    return truncate_text(summary.rstrip("。；") + "。", 220)


def has_policy_report_narratives(item: PolicyItem) -> bool:
    return bool(normalize_text(item.report_key_point) and normalize_text(item.report_summary))


def has_external_report_narratives(record: ExternalRecord) -> bool:
    return bool(normalize_text(record.report_key_point) and normalize_text(record.report_summary))


def external_source_priority_rank(record: ExternalRecord) -> int:
    priority = normalize_text(getattr(record, "source_priority", "other_media")) or "other_media"
    ranks = {
        "official_site": 0,
        "official_mp": 1,
        "trusted_repost_mp": 2,
        "other_media": 3,
    }
    return ranks.get(priority, 9)


def policy_brief_intro(item: PolicyItem) -> str:
    return normalize_text(item.report_key_point) or build_policy_brief_intro_fallback(item)


def build_policy_summary(item: PolicyItem) -> str:
    return normalize_text(item.report_summary) or build_policy_summary_fallback(item)


def external_brief_intro(record: ExternalRecord) -> str:
    return normalize_text(record.report_key_point) or build_external_brief_intro_fallback(record)


def external_summary_text(record: ExternalRecord) -> str:
    return normalize_text(record.report_summary) or build_external_summary_fallback(record)


def case_brief_intro(entry: dict[str, str]) -> str:
    return normalize_text(entry.get("intro", "")) or build_case_brief_intro_fallback(entry)


def case_summary_text(entry: dict[str, str]) -> str:
    return normalize_text(entry.get("summary", "")) or build_case_summary_fallback(entry)


def get_policy_report_link(item: PolicyItem) -> str:
    if is_excluded_policy_item(item):
        return "-"
    source_text = normalize_text(item.body_text) or normalize_text(item.body_excerpt) or normalize_text(item.analysis_summary)
    if not source_text or not title_matches_source_text(item.title, source_text):
        return "-"
    return item.url if item.report_link_verified and is_specific_report_url(item.url, item.title) else "-"


def get_external_report_link(record: ExternalRecord) -> str:
    if is_low_value_public_event_record(record):
        return "-"
    if is_probable_section_heading_title(record.title):
        return "-"
    if record.action == "案例信息" or record.source_scope == "案例信息":
        if is_positive_case_list_publicity_text(
            record.title,
            record.summary,
            record.content_excerpt,
            record.content_text,
        ):
            return "-"
        if not is_negative_case_record_text(
            record.title,
            record.summary,
            record.content_excerpt,
            record.content_text,
        ):
            return "-"
    source_text = normalize_text(record.content_text) or normalize_text(record.content_excerpt) or normalize_text(record.summary)
    if not source_text or not title_matches_primary_source_text(record.title, source_text):
        return "-"
    return record.url if record.report_link_verified and is_specific_report_url(record.url, record.title) else "-"


def get_policy_promotion_candidate_link(record: ExternalRecord) -> str:
    if is_low_value_public_event_record(record):
        return "-"
    if is_probable_section_heading_title(record.title):
        return "-"
    source_text = normalize_text(record.content_text) or normalize_text(record.content_excerpt) or normalize_text(record.summary)
    if not source_text or not title_matches_primary_source_text(record.title, source_text):
        return "-"
    return record.url if record.report_link_verified and is_specific_report_url(record.url, record.title) else "-"


def get_case_report_link(entry: dict[str, str]) -> str:
    link = normalize_text(entry.get("link", ""))
    title = normalize_text(entry.get("title", ""))
    return link if is_specific_report_url(link, title) else "-"


def build_record_identity_keys(title: str, link: str) -> set[str]:
    normalized_title = normalize_text(title)
    normalized_link = normalize_url(link) if link else ""
    keys: set[str] = set()
    if normalized_title:
        keys.add(normalized_title)
    if normalized_title and normalized_link:
        keys.add(f"{normalized_title}|{normalized_link}")
    elif normalized_link:
        keys.add(normalized_link)
    return keys


def dedupe_external_records(records: list[ExternalRecord]) -> list[ExternalRecord]:
    seen: set[str] = set()
    deduped: list[ExternalRecord] = []
    def sort_stamp(record: ExternalRecord) -> int:
        if record.publish_at:
            localized = record.publish_at if record.publish_at.tzinfo else record.publish_at.replace(tzinfo=LOCAL_TZ)
            return int(localized.strftime("%Y%m%d%H%M%S"))
        if record.publish_date:
            return int(record.publish_date.strftime("%Y%m%d"))
        return 0
    sorted_records = sorted(
        records,
        key=lambda record: (
            external_source_priority_rank(record),
            -sort_stamp(record),
            normalize_text(record.title),
        ),
    )
    for record in sorted_records:
        keys = build_record_identity_keys(record.title, record.url)
        if keys & seen:
            continue
        seen.update(keys)
        deduped.append(record)
    return sort_external_records_for_report(deduped)


def classify_case_type(title: str, summary: str) -> str:
    text = f"{normalize_text(title)} {normalize_text(summary)}"
    has_negative = any(keyword in text for keyword in CASE_NEGATIVE_HINTS)
    if has_negative:
        return "负面案例"
    return "案例信息"


def collect_case_entries(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord] | None = None,
    limit: int = 30,
) -> list[dict[str, str]]:
    entries: list[dict[str, str]] = []
    seen: set[str] = set()
    seen.update(
        {
            key
            for item in policy_items
            for key in build_record_identity_keys(item.title, item.url)
        }
    )

    def push_entry(
        publisher: str,
        publish_time: str,
        title: str,
        intro: str,
        summary: str,
        link: str,
        case_type: str,
    ) -> None:
        if not link or link == "-" or not is_specific_report_url(link, title):
            return
        if not normalize_text(intro) or not normalize_text(summary):
            return
        identity_keys = build_record_identity_keys(title, link)
        if identity_keys & seen:
            return
        seen.update(identity_keys)
        entries.append(
            {
                "case_type": case_type,
                "publisher": publisher,
                "publish_time": publish_time,
                "title": title,
                "intro": normalize_text(intro),
                "summary": normalize_text(summary),
                "link": link,
            }
        )

    explicit_case_records = case_records or []
    for record in sorted(
        explicit_case_records,
        key=lambda x: (
            x.publish_at or datetime.combine(x.publish_date or date.min, datetime.min.time(), tzinfo=LOCAL_TZ),
            -external_source_priority_rank(x),
            x.review_confidence or 0.0,
            x.title,
        ),
        reverse=True,
    ):
        if is_positive_case_list_publicity_text(record.title, record.summary, record.content_excerpt, record.content_text):
            continue
        if not is_negative_case_record_text(record.title, record.summary, record.content_excerpt, record.content_text):
            continue
        if not has_external_report_narratives(record):
            continue
        push_entry(
            publisher=record.source_name or record.channel,
            publish_time=format_publish_stamp(record.publish_date, record.publish_at),
            title=record.title,
            intro=external_brief_intro(record),
            summary=external_summary_text(record),
            link=get_external_report_link(record),
            case_type=classify_case_type(record.title, record.summary or record.content_excerpt),
        )
        if len(entries) >= limit:
            return entries

    for record in sorted(external_records, key=lambda x: x.publish_date or date.min, reverse=True):
        text = "\n".join([record.title, record.summary, record.content_excerpt, record.content_text[:1200] if record.content_text else ""])
        if is_positive_case_list_publicity_text(text):
            continue
        if not is_negative_case_record_text(text):
            continue
        if not has_external_report_narratives(record):
            continue
        push_entry(
            publisher=record.source_name,
            publish_time=format_publish_stamp(record.publish_date, record.publish_at),
            title=record.title,
            intro=external_brief_intro(record),
            summary=external_summary_text(record),
            link=get_external_report_link(record),
            case_type="负面案例",
        )
        if len(entries) >= limit:
            break

    return entries


def clear_template_body(document: Any) -> None:
    body = document._element.body
    for child in list(body):
        if child.tag.endswith("}sectPr"):
            continue
        body.remove(child)


def reset_footer_with_page_number(footer: Any, align: Any) -> None:
    footer_element = footer._element
    for child in list(footer_element):
        footer_element.remove(child)
    paragraph = footer.add_paragraph()
    paragraph.alignment = align
    add_page_number_field(paragraph)


def init_report_document(template_path: Path | None) -> Any:
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm
    from docx.shared import Pt

    if template_path and template_path.exists():
        document = Document(str(template_path))
    else:
        document = Document()
    clear_template_body(document)

    style = document.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    for section in document.sections:
        section.top_margin = Cm(2.5)
        section.bottom_margin = Cm(2.2)
        section.left_margin = Cm(2.7)
        section.right_margin = Cm(2.4)
        section.start_type = WD_SECTION.NEW_PAGE
        sect_pr = section._sectPr
        pg_num_type = sect_pr.find(qn("w:pgNumType"))
        if pg_num_type is None:
            pg_num_type = OxmlElement("w:pgNumType")
            sect_pr.append(pg_num_type)
        pg_num_type.set(qn("w:start"), "1")

        reset_footer_with_page_number(section.footer, WD_ALIGN_PARAGRAPH.CENTER)
    return document


def add_page_number_field(paragraph: Any) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    run = paragraph.add_run()
    fld_char_begin = OxmlElement("w:fldChar")
    fld_char_begin.set(qn("w:fldCharType"), "begin")

    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = " PAGE "

    fld_char_separate = OxmlElement("w:fldChar")
    fld_char_separate.set(qn("w:fldCharType"), "separate")

    fld_char_end = OxmlElement("w:fldChar")
    fld_char_end.set(qn("w:fldCharType"), "end")

    run._r.append(fld_char_begin)
    run._r.append(instr_text)
    run._r.append(fld_char_separate)
    run._r.append(fld_char_end)


def set_run_style(run: Any, *, east_asia_font: str = "宋体", latin_font: str = "Times New Roman", size: float = 11, bold: bool = False, color: str | None = None) -> None:
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor

    run.bold = bold
    run.font.name = latin_font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia_font)
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def style_paragraph(paragraph: Any, *, before_pt: float = 0, after_pt: float = 6, line_spacing: float = 1.5, alignment: Any | None = None) -> None:
    from docx.shared import Pt

    paragraph.paragraph_format.space_before = Pt(before_pt)
    paragraph.paragraph_format.space_after = Pt(after_pt)
    paragraph.paragraph_format.line_spacing = line_spacing
    if alignment is not None:
        paragraph.alignment = alignment


def add_heading_safe(document: Any, text: str, level: int) -> None:
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    paragraph = document.add_paragraph()
    if level == 0:
        style_paragraph(paragraph, before_pt=0, after_pt=12, line_spacing=1.0, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        run = paragraph.add_run(normalize_text(text))
        set_run_style(run, east_asia_font="黑体", latin_font="Times New Roman", size=22, bold=True, color="1F1F1F")
        return
    if level == 1:
        style_paragraph(paragraph, before_pt=10, after_pt=6, line_spacing=1.1)
        run = paragraph.add_run(normalize_text(text))
        set_run_style(run, east_asia_font="黑体", latin_font="Times New Roman", size=16, bold=True, color="1F4E78")
        return
    style_paragraph(paragraph, before_pt=8, after_pt=4, line_spacing=1.15)
    run = paragraph.add_run(normalize_text(text))
    set_run_style(run, east_asia_font="黑体", latin_font="Times New Roman", size=14, bold=True, color="1F4E78")


def add_bullet_paragraph(document: Any, text: str) -> None:
    paragraph = document.add_paragraph()
    style_paragraph(paragraph, after_pt=2)
    run = paragraph.add_run(f"• {normalize_text(text)}")
    set_run_style(run, size=10.5)


def add_field_paragraph(document: Any, label: str, value: str) -> None:
    paragraph = document.add_paragraph()
    style_paragraph(paragraph, after_pt=3)
    label_run = paragraph.add_run(f"{label}：")
    set_run_style(label_run, east_asia_font="黑体", size=11, bold=True, color="404040")
    cleaned_value = normalize_text(value) or "-"
    if cleaned_value.startswith(("http://", "https://")):
        add_hyperlink(paragraph, cleaned_value, cleaned_value)
        return
    value_run = paragraph.add_run(cleaned_value)
    set_run_style(value_run, size=11)


def add_subtitle_paragraph(document: Any, text: str) -> None:
    cleaned_text = normalize_text(text)
    if not cleaned_text:
        return
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    subtitle_text = cleaned_text
    signature_text = ""
    if "——" in cleaned_text:
        subtitle_text, signature_text = cleaned_text.rsplit("——", 1)
        subtitle_text = normalize_text(subtitle_text)
        signature_text = f"——{normalize_text(signature_text)}" if normalize_text(signature_text) else ""

    paragraph = document.add_paragraph()
    style_paragraph(paragraph, after_pt=6, line_spacing=1.35)
    if signature_text:
        run = paragraph.add_run(f"{subtitle_text}{signature_text}")
        set_run_style(run, east_asia_font="宋体", size=12, color="404040")
        return

    run = paragraph.add_run(subtitle_text)
    set_run_style(run, east_asia_font="宋体", size=12, color="404040")


def set_cell_fill(cell: Any, color: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    tc_pr.append(shd)


def style_table_grid(table: Any) -> None:
    try:
        style_names = {style.name for style in table.part.document.styles}
        if "Table Grid" in style_names:
            table.style = "Table Grid"
    except Exception:
        return


def add_hyperlink(paragraph: Any, url: str, text: str) -> None:
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), "宋体")
    r_pr.append(r_fonts)

    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "21")
    r_pr.append(size)

    text_node = OxmlElement("w:t")
    text_node.text = normalize_text(text) or normalize_text(url)

    new_run.append(r_pr)
    new_run.append(text_node)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_internal_hyperlink(paragraph: Any, bookmark: str, text: str) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("w:anchor"), bookmark)
    hyperlink.set(qn("w:history"), "1")

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), "宋体")
    r_pr.append(r_fonts)

    size = OxmlElement("w:sz")
    size.set(qn("w:val"), "22")
    r_pr.append(size)

    text_node = OxmlElement("w:t")
    text_node.text = normalize_text(text)

    new_run.append(r_pr)
    new_run.append(text_node)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_bookmark(paragraph: Any, bookmark: str, bookmark_id: int) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    bookmark_start = OxmlElement("w:bookmarkStart")
    bookmark_start.set(qn("w:id"), str(bookmark_id))
    bookmark_start.set(qn("w:name"), bookmark)
    bookmark_end = OxmlElement("w:bookmarkEnd")
    bookmark_end.set(qn("w:id"), str(bookmark_id))
    paragraph._p.insert(0, bookmark_start)
    paragraph._p.append(bookmark_end)


def add_heading_with_bookmark(document: Any, text: str, level: int, bookmark: str, bookmark_id: int) -> None:
    add_heading_safe(document, text, level)
    add_bookmark(document.paragraphs[-1], bookmark, bookmark_id)


def add_directory_entry(document: Any, text: str, bookmark: str) -> None:
    paragraph = document.add_paragraph()
    style_paragraph(paragraph, after_pt=2, line_spacing=1.1)
    add_internal_hyperlink(paragraph, bookmark, text)


def add_meta_runs(paragraph: Any, publisher: str, publish_time: str) -> None:
    label1 = paragraph.add_run("发布时间：")
    set_run_style(label1, east_asia_font="黑体", size=9.5, bold=True, color="666666")
    value1 = paragraph.add_run(publish_time or "-")
    set_run_style(value1, size=9.5, color="666666")
    spacer = paragraph.add_run("    发布单位：")
    set_run_style(spacer, east_asia_font="黑体", size=9.5, bold=True, color="666666")
    value2 = paragraph.add_run(publisher or "-")
    set_run_style(value2, size=9.5, color="666666")


def add_summary_card(
    document: Any,
    title: str,
    publisher: str,
    publish_time: str,
    key_point: str,
    summary_text: str,
    fill_color: str,
) -> None:
    del fill_color, summary_text, publish_time
    title_paragraph = document.add_paragraph()
    style_paragraph(title_paragraph, before_pt=6, after_pt=4, line_spacing=1.15)
    title_run = title_paragraph.add_run(normalize_text(title) or "-")
    set_run_style(title_run, east_asia_font="黑体", size=14, bold=True, color="1F4E78")

    meta_paragraph = document.add_paragraph()
    style_paragraph(meta_paragraph, after_pt=3, line_spacing=1.15)
    label_run = meta_paragraph.add_run("来源：")
    set_run_style(label_run, east_asia_font="黑体", size=11, bold=True, color="666666")
    value_run = meta_paragraph.add_run(publisher or "-")
    set_run_style(value_run, size=11, color="666666")

    key_paragraph = document.add_paragraph()
    style_paragraph(key_paragraph, after_pt=4, line_spacing=1.4)
    label_run = key_paragraph.add_run("1-2句话要点：")
    set_run_style(label_run, east_asia_font="黑体", size=11, bold=True, color="404040")
    value_run = key_paragraph.add_run(key_point or "请查看原文。")
    set_run_style(value_run, size=11)
    document.add_paragraph("")


def add_detail_block(document: Any, title: str, fields: list[tuple[str, str]], fill_color: str) -> None:
    del fill_color
    add_heading_safe(document, normalize_text(title) or "未命名信息", 2)
    for label, value in fields:
        paragraph = document.add_paragraph()
        style_paragraph(paragraph, after_pt=3, line_spacing=1.45)
        label_run = paragraph.add_run(f"{label}：")
        set_run_style(label_run, east_asia_font="黑体", size=11, bold=True, color="404040")
        cleaned_value = normalize_text(value) or "-"
        if label.endswith("链接") and cleaned_value.startswith(("http://", "https://")):
            add_hyperlink(paragraph, cleaned_value, cleaned_value)
        else:
            value_run = paragraph.add_run(cleaned_value)
            set_run_style(value_run, size=11)
    document.add_paragraph("")


def format_publish_date(value: date | None) -> str:
    return value.isoformat() if value else "-"


def format_publish_stamp(publish_date: date | None, publish_at: datetime | None) -> str:
    if publish_at:
        return publish_at.astimezone(LOCAL_TZ).strftime("%Y-%m-%d %H:%M")
    return format_publish_date(publish_date)


def sort_policy_items_for_report(items: list[PolicyItem]) -> list[PolicyItem]:
    return sorted(
        items,
        key=lambda item: (
            item.publish_at or datetime.combine(item.publish_date or date.min, datetime.min.time(), tzinfo=LOCAL_TZ),
            item.relevance_score,
            item.review_confidence or 0.0,
            item.title,
        ),
        reverse=True,
    )


def select_policy_items_for_homepage_preview(items: list[PolicyItem], limit: int = SUMMARY_TOP_N) -> list[PolicyItem]:
    selected: list[PolicyItem] = []
    seen_identity_keys: set[str] = set()
    for item in items:
        if not is_declaration_style_policy_text(
            item.title,
            item.body_excerpt,
            item.body_text or item.body_excerpt,
        ):
            continue
        identity_keys = build_record_identity_keys(item.title, item.url)
        if identity_keys & seen_identity_keys:
            continue
        selected.append(item)
        seen_identity_keys.update(identity_keys)
        if len(selected) >= limit:
            return selected
    for item in items:
        identity_keys = build_record_identity_keys(item.title, item.url)
        if identity_keys & seen_identity_keys:
            continue
        selected.append(item)
        seen_identity_keys.update(identity_keys)
        if len(selected) >= limit:
            break
    return selected


def sort_external_records_for_report(records: list[ExternalRecord]) -> list[ExternalRecord]:
    return sorted(
        records,
        key=lambda record: (
            record.publish_at or datetime.combine(record.publish_date or date.min, datetime.min.time(), tzinfo=LOCAL_TZ),
            -external_source_priority_rank(record),
            1 if record.action == "行业热点" else 0,
            record.review_confidence or 0.0,
            record.title,
        ),
        reverse=True,
    )


def is_in_report_window(
    publish_date: date | None,
    publish_at: datetime | None,
    start: datetime,
    end: datetime,
) -> bool:
    if publish_at:
        normalized = publish_at if publish_at.tzinfo else publish_at.replace(tzinfo=LOCAL_TZ)
        return start <= normalized < end
    if not publish_date:
        return False
    return start.date() <= publish_date < end.date()


def filter_policy_items_for_window(items: list[PolicyItem], start: datetime, end: datetime) -> list[PolicyItem]:
    return [
        item
        for item in items
        if not is_excluded_policy_item(item) and is_in_report_window(item.publish_date, item.publish_at, start, end)
    ]


def filter_external_records_for_window(records: list[ExternalRecord], start: datetime, end: datetime) -> list[ExternalRecord]:
    return [
        record
        for record in records
        if not is_low_value_public_event_record(record)
        and is_in_report_window(record.publish_date, record.publish_at, start, end)
    ]


def build_numbered_title(section_number: int, entry_index: int, title: str) -> str:
    return f"{section_number}.{entry_index} {normalize_text(title) or '未命名信息'}"


def write_policy_summary_entry(document: Any, section_number: int, entry_index: int, item: PolicyItem) -> None:
    add_summary_card(
        document=document,
        title=build_numbered_title(section_number, entry_index, item.title),
        publisher=item.source_name or item.department or "-",
        publish_time=format_publish_stamp(item.publish_date, item.publish_at),
        key_point=policy_brief_intro(item) or "请查看原文。",
        summary_text=build_policy_summary(item),
        fill_color="DDEBF7",
    )


def write_external_summary_entry(document: Any, section_number: int, entry_index: int, record: ExternalRecord) -> None:
    add_summary_card(
        document=document,
        title=build_numbered_title(section_number, entry_index, record.title),
        publisher=record.source_name or record.channel or "-",
        publish_time=format_publish_stamp(record.publish_date, record.publish_at),
        key_point=external_brief_intro(record) or "请查看原文。",
        summary_text=external_summary_text(record),
        fill_color="FFF2CC",
    )


def write_case_summary_entry(document: Any, section_number: int, entry_index: int, entry: dict[str, str]) -> None:
    add_summary_card(
        document=document,
        title=build_numbered_title(section_number, entry_index, entry["title"]),
        publisher=entry["publisher"],
        publish_time=entry["publish_time"],
        key_point=case_brief_intro(entry),
        summary_text=case_summary_text(entry),
        fill_color="FCE4D6" if "负面" in entry.get("case_type", "") else "E2F0D9",
    )


def write_policy_detail_entry(document: Any, section_number: int, entry_index: int, item: PolicyItem) -> None:
    fields = [
        ("发布单位", item.source_name or item.department or "-"),
        ("发布时间", format_publish_stamp(item.publish_date, item.publish_at)),
        ("信息类型", f"{item.category} / {item.action}"),
        ("主管部门", item.department or item.source_name or "-"),
        ("专项/主题", item.program_name or "、".join(item.topics) or "-"),
    ]
    apply_time = normalize_text(item.apply_time)
    if apply_time and not apply_time.startswith("未明确") and apply_time != "按发布时间参考":
        fields.append(("申报时间", apply_time))
    deadline_text = normalize_text(item.deadline_text)
    if not deadline_text or deadline_text == "未明确":
        _, inferred_deadline = extract_deadline_info(
            item.title,
            "\n".join([item.report_key_point, item.report_summary, item.body_text, item.body_excerpt]),
        )
        deadline_text = inferred_deadline
    if deadline_text and deadline_text != "未明确":
        fields.append(("截止时间", deadline_text))
    fields.extend(
        [
            ("摘要内容", build_policy_summary(item)),
            ("新闻链接", get_policy_report_link(item)),
        ]
    )
    add_detail_block(
        document,
        build_numbered_title(section_number, entry_index, item.title),
        fields,
        "DDEBF7",
    )


def write_external_detail_entry(document: Any, section_number: int, entry_index: int, record: ExternalRecord) -> None:
    fields = [
        ("发布单位", record.source_name or record.channel or "-"),
        ("发布时间", format_publish_stamp(record.publish_date, record.publish_at)),
        ("信息类型", record.source_scope or record.action or "行业热点"),
    ]
    if normalize_text(record.competitor) and normalize_text(record.competitor) != "-":
        fields.append(("涉及主体", record.competitor))
    fields.extend(
        [
            ("摘要内容", external_summary_text(record)),
            ("新闻链接", get_external_report_link(record)),
        ]
    )
    add_detail_block(
        document,
        build_numbered_title(section_number, entry_index, record.title),
        fields,
        "FFF2CC",
    )


def write_case_detail_entry(document: Any, section_number: int, entry_index: int, entry: dict[str, str]) -> None:
    add_detail_block(
        document,
        build_numbered_title(section_number, entry_index, entry["title"]),
        [
            ("案例类型", entry["case_type"]),
            ("发布单位", entry["publisher"]),
            ("发布时间", entry["publish_time"]),
            ("摘要内容", case_summary_text(entry)),
            ("新闻链接", get_case_report_link(entry)),
        ],
        "FCE4D6" if "负面" in entry.get("case_type", "") else "E2F0D9",
    )


def build_report_candidate_bundle(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord],
    start: datetime,
    end: datetime,
    period_label: str,
) -> dict[str, Any]:
    def build_policy_candidate(item: PolicyItem, index: int) -> dict[str, Any]:
        return {
            "id": f"policy-{index}",
            "title": item.title,
            "publisher": item.source_name or item.department or "-",
            "publish_time": format_publish_stamp(item.publish_date, item.publish_at),
            "url": get_policy_report_link(item),
            "category": item.category,
            "action": item.action,
            "source_text": normalize_text(item.body_text) or normalize_text(item.body_excerpt) or normalize_text(item.analysis_summary),
        }

    def build_external_candidate(record: ExternalRecord, index: int, prefix: str) -> dict[str, Any]:
        return {
            "id": f"{prefix}-{index}",
            "title": record.title,
            "publisher": record.source_name or record.channel or "-",
            "publish_time": format_publish_stamp(record.publish_date, record.publish_at),
            "url": get_external_report_link(record),
            "category": record.category,
            "action": record.action,
            "source_text": normalize_text(record.content_text) or normalize_text(record.content_excerpt) or normalize_text(record.summary),
        }

    return {
        "period_label": period_label,
        "window_start": start.strftime("%Y-%m-%d %H:%M:%S"),
        "window_end": end.strftime("%Y-%m-%d %H:%M:%S"),
        "policy_items": [build_policy_candidate(item, index) for index, item in enumerate(policy_items, start=1) if get_policy_report_link(item) != "-"],
        "external_records": [build_external_candidate(record, index, "external") for index, record in enumerate(external_records, start=1) if get_external_report_link(record) != "-"],
        "case_records": [build_external_candidate(record, index, "case") for index, record in enumerate(case_records, start=1) if get_external_report_link(record) != "-"],
    }


def load_manual_summary_payload(path: Path | None) -> dict[str, dict[str, dict[str, str]]]:
    if not path or not path.exists():
        return {"policy_items": {}, "external_records": {}, "case_records": {}}
    payload = json.loads(path.read_text(encoding="utf-8"))
    index: dict[str, dict[str, dict[str, str]]] = {"policy_items": {}, "external_records": {}, "case_records": {}}
    for key in index:
        for item in payload.get(key, []):
            item_id = normalize_text(item.get("id", ""))
            if not item_id:
                continue
            index[key][item_id] = {
                "key_point": normalize_text(item.get("key_point", "")),
                "summary": normalize_text(item.get("summary", "")),
                "title": normalize_text(item.get("title", "")),
                "url": normalize_url(normalize_text(item.get("url", ""))),
            }
    return index


def build_codex_manual_summary_path(output_dir: Path, as_of: date) -> Path:
    runtime_dir = get_runtime_cache_path(output_dir).parent
    return runtime_dir / f"codex_manual_summary_{as_of.strftime('%Y%m%d')}_daily.json"


def resolve_effective_manual_summary_path(output_dir: Path, as_of: date, manual_summary_path: Path | None) -> Path:
    if manual_summary_path is not None:
        return manual_summary_path
    return build_codex_manual_summary_path(output_dir, as_of)


def manual_summary_matches_target(override: dict[str, str], title: str, url: str) -> bool:
    expected_title = normalize_text(override.get("title", ""))
    expected_url = normalize_text(override.get("url", ""))
    if not expected_title and not expected_url:
        return False
    if expected_title and not titles_strongly_match(expected_title, title):
        return False
    if expected_url and normalize_url(url) != normalize_url(expected_url):
        return False
    return True


def infer_promoted_policy_metadata_from_external_record(record: ExternalRecord) -> tuple[str, str]:
    text = normalize_text(" ".join([record.title, record.summary, record.content_excerpt, record.content_text]))
    if any(keyword in text for keyword in ("评价工作", "评价系统", "认定", "评估结果", "结果公告")):
        return "资质", "申报"
    if any(keyword in text for keyword in ("创新中心", "平台", "园区", "绿色工厂")):
        return "平台", "申报"
    if any(keyword in text for keyword in ("奖补", "补贴", "资金项目", "资助")):
        return "项目", "申报"
    if any(keyword in text for keyword in ("案例名单", "典型案例", "公示")):
        return "项目管理政策", "项目管理政策"
    return "项目", "申报"


def build_policy_item_from_external_record(record: ExternalRecord) -> PolicyItem:
    category, action = infer_promoted_policy_metadata_from_external_record(record)
    normalized_url = normalize_url(record.url)
    is_wechat_source = "mp.weixin.qq.com/" in normalized_url
    body_excerpt = normalize_text(record.content_excerpt) or normalize_text(record.summary)
    body_text = normalize_text(record.content_text) or body_excerpt
    analysis_summary = normalize_text(record.summary) or body_excerpt
    return PolicyItem(
        source_id=f"wechat:{normalize_text(record.source_name)}" if is_wechat_source else "",
        source_name=normalize_text(record.source_name),
        source_level="微信公众号" if is_wechat_source else "",
        title=normalize_text(record.title),
        url=normalize_text(record.url),
        publish_date=record.publish_date,
        category=category,
        action=action,
        topics=[normalize_text(item) for item in record.topics if normalize_text(item)],
        deadline=None,
        deadline_text="",
        apply_time="",
        department=normalize_text(record.source_name),
        program_name=normalize_text(record.title),
        requirement_summary=analysis_summary,
        analysis_summary=analysis_summary,
        body_excerpt=body_excerpt,
        policy_signal=0,
        relevance_score=int(round((record.review_confidence or 0.0) * 100)),
        body_text=body_text,
        publish_at=record.publish_at,
        review_status=normalize_text(record.review_status),
        review_confidence=record.review_confidence,
        review_reason=normalize_text(record.review_reason),
        strategy_used=[normalize_text(item) for item in record.strategy_used if normalize_text(item)],
        repair_attempts=record.repair_attempts,
        repair_result=normalize_text(record.repair_result),
        report_key_point="",
        report_summary="",
        report_link_verified=bool(record.report_link_verified),
    )


def build_case_record_from_policy_item(item: PolicyItem) -> ExternalRecord:
    title = normalize_text(item.title)
    content_excerpt = normalize_text(item.body_excerpt) or normalize_text(item.analysis_summary) or normalize_text(item.requirement_summary)
    content_text = normalize_text(item.body_text) or content_excerpt
    if title and title not in content_excerpt:
        content_excerpt = f"{title}。{content_excerpt}" if content_excerpt else title
    if title and title not in content_text:
        content_text = f"{title}。{content_text}" if content_text else title
    summary = normalize_text(item.analysis_summary) or normalize_text(item.requirement_summary) or content_excerpt
    normalized_url = normalize_url(item.url)
    source_priority = "official_mp" if "mp.weixin.qq.com/" in normalized_url else "official_site"
    return ExternalRecord(
        record_type="案例信息",
        category="案例信息",
        action="案例信息",
        source_name=normalize_text(item.source_name or item.department),
        title=title,
        url=normalized_url,
        publish_date=item.publish_date,
        summary=summary,
        topics=[normalize_text(topic) for topic in item.topics if normalize_text(topic)],
        competitor="",
        channel=normalize_text(item.source_name or item.department),
        source_scope="案例信息",
        publish_at=item.publish_at,
        review_status=normalize_text(item.review_status),
        review_confidence=item.review_confidence,
        review_reason=normalize_text(item.review_reason),
        strategy_used=[normalize_text(strategy) for strategy in item.strategy_used if normalize_text(strategy)],
        repair_attempts=item.repair_attempts,
        repair_result=normalize_text(item.repair_result),
        content_excerpt=content_excerpt,
        content_text=content_text,
        source_priority=source_priority,
        report_key_point=normalize_text(item.report_key_point),
        report_summary=normalize_text(item.report_summary),
        report_link_verified=bool(item.report_link_verified),
    )


def reroute_case_like_policy_items(items: list[PolicyItem]) -> tuple[list[PolicyItem], list[ExternalRecord]]:
    kept_policy_items: list[PolicyItem] = []
    rerouted_case_records: list[ExternalRecord] = []
    for item in items:
        if should_route_policy_item_to_case(item):
            rerouted_case_records.append(build_case_record_from_policy_item(item))
        else:
            kept_policy_items.append(item)
    return kept_policy_items, dedupe_external_records(rerouted_case_records)


def apply_manual_summary_overrides(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord],
    start: datetime,
    end: datetime,
    manual_summary_path: Path | None,
) -> None:
    summary_index = load_manual_summary_payload(manual_summary_path)
    if not any(summary_index.values()):
        return

    window_policy_items = filter_policy_items_for_window(policy_items, start, end)
    window_external_records = filter_external_records_for_window(external_records, start, end)
    window_case_records = filter_external_records_for_window(case_records, start, end)
    filtered_policies = [
        item for item in sort_policy_items_for_report(window_policy_items)
        if get_policy_report_link(item) != "-"
    ]
    filtered_external = [
        record for record in sort_external_records_for_report(window_external_records)
        if get_external_report_link(record) != "-"
    ]
    filtered_cases = [
        record for record in sort_external_records_for_report(window_case_records)
        if get_external_report_link(record) != "-"
    ]

    applied_policy_override_ids: set[str] = set()

    for index, item in enumerate(filtered_policies, start=1):
        override_id = f"policy-{index}"
        override = summary_index["policy_items"].get(override_id)
        if not override:
            continue
        if not manual_summary_matches_target(override, item.title, get_policy_report_link(item)):
            LOGGER.warning("跳过人工摘要：policy-%d 标题或链接与当前候选不匹配", index)
            continue
        applied_policy_override_ids.add(override_id)
        if override["key_point"]:
            item.report_key_point = override["key_point"]
        if override["summary"]:
            item.report_summary = override["summary"]

    promoted_policy_identity_keys: set[str] = set()
    for override_id, override in summary_index["policy_items"].items():
        if override_id in applied_policy_override_ids:
            continue
        matched_policy = next(
            (
                item
                for item in policy_items
                if manual_summary_matches_target(override, item.title, get_policy_report_link(item))
            ),
            None,
        )
        if matched_policy:
            if override["key_point"]:
                matched_policy.report_key_point = override["key_point"]
            if override["summary"]:
                matched_policy.report_summary = override["summary"]
            continue
        matched_record = next(
            (
                record
                for record in sort_external_records_for_report(window_case_records + window_external_records)
                if get_policy_promotion_candidate_link(record) != "-"
                and manual_summary_matches_target(override, record.title, record.url)
            ),
            None,
        )
        if not matched_record:
            continue
        identity_keys = build_record_identity_keys(matched_record.title, get_external_report_link(matched_record))
        if identity_keys & promoted_policy_identity_keys:
            continue
        promoted = build_policy_item_from_external_record(matched_record)
        if is_excluded_policy_item(promoted):
            continue
        if is_excluded_wechat_policy_item(promoted):
            continue
        if override["key_point"]:
            promoted.report_key_point = override["key_point"]
        if override["summary"]:
            promoted.report_summary = override["summary"]
        policy_items.append(promoted)
        promoted_policy_identity_keys.update(identity_keys)

    for index, record in enumerate(filtered_external, start=1):
        override = summary_index["external_records"].get(f"external-{index}")
        if not override:
            continue
        if not manual_summary_matches_target(override, record.title, get_external_report_link(record)):
            LOGGER.warning("跳过人工摘要：external-%d 标题或链接与当前候选不匹配", index)
            continue
        if override["key_point"]:
            record.report_key_point = override["key_point"]
        if override["summary"]:
            record.report_summary = override["summary"]

    applied_case_override_ids: set[str] = set()
    applied_case_identity_keys: set[str] = set()

    for index, record in enumerate(filtered_cases, start=1):
        override_id = f"case-{index}"
        override = summary_index["case_records"].get(override_id)
        if not override:
            continue
        if is_positive_case_list_publicity_text(record.title, record.summary, record.content_excerpt, record.content_text):
            continue
        if not is_negative_case_record_text(record.title, record.summary, record.content_excerpt, record.content_text):
            continue
        if not manual_summary_matches_target(override, record.title, get_external_report_link(record)):
            LOGGER.warning("跳过人工摘要：case-%d 标题或链接与当前候选不匹配", index)
            continue
        applied_case_override_ids.add(override_id)
        if override["key_point"]:
            record.report_key_point = override["key_point"]
        if override["summary"]:
            record.report_summary = override["summary"]
        applied_case_identity_keys.update(build_record_identity_keys(record.title, get_external_report_link(record)))

    for override_id, override in summary_index["case_records"].items():
        if override_id in applied_case_override_ids:
            continue
        matched_case = next(
            (
                record
                for record in filtered_cases
                if is_negative_case_record_text(record.title, record.summary, record.content_excerpt, record.content_text)
                and not is_positive_case_list_publicity_text(
                    record.title,
                    record.summary,
                    record.content_excerpt,
                    record.content_text,
                )
                if manual_summary_matches_target(override, record.title, get_external_report_link(record))
            ),
            None,
        )
        if matched_case:
            if override["key_point"]:
                matched_case.report_key_point = override["key_point"]
            if override["summary"]:
                matched_case.report_summary = override["summary"]
            applied_case_identity_keys.update(build_record_identity_keys(matched_case.title, get_external_report_link(matched_case)))
            continue
        matched_policy = next(
            (
                item
                for item in sort_policy_items_for_report(window_policy_items)
                if manual_summary_matches_target(override, item.title, item.url)
            ),
            None,
        )
        if not matched_policy:
            matched_policy = next(
                (
                    item
                    for item in window_policy_items
                    if manual_summary_matches_target(override, item.title, item.url)
                ),
                None,
            )
        if not matched_policy:
            continue
        if is_positive_case_list_publicity_text(
            matched_policy.title,
            matched_policy.program_name,
            matched_policy.requirement_summary,
            matched_policy.analysis_summary,
            matched_policy.body_excerpt,
            matched_policy.body_text,
        ):
            continue
        if not is_negative_case_record_text(
            matched_policy.title,
            matched_policy.program_name,
            matched_policy.requirement_summary,
            matched_policy.analysis_summary,
            matched_policy.body_excerpt,
            matched_policy.body_text,
        ):
            continue
        promoted = build_case_record_from_policy_item(matched_policy)
        identity_keys = build_record_identity_keys(promoted.title, get_external_report_link(promoted))
        if identity_keys & applied_case_identity_keys:
            continue
        if override["key_point"]:
            promoted.report_key_point = override["key_point"]
        if override["summary"]:
            promoted.report_summary = override["summary"]
        case_records.append(promoted)
        applied_case_identity_keys.update(identity_keys)


def backfill_policy_report_narratives(items: list[PolicyItem]) -> int:
    backfilled = 0
    for item in items:
        updated = False
        if not normalize_text(item.report_key_point):
            item.report_key_point = build_policy_brief_intro_fallback(item)
            updated = True
        if not normalize_text(item.report_summary):
            item.report_summary = build_policy_summary_fallback(item)
            updated = True
        if updated:
            backfilled += 1
    return backfilled


def backfill_external_report_narratives(records: list[ExternalRecord]) -> int:
    backfilled = 0
    for record in records:
        updated = False
        if not normalize_text(record.report_key_point):
            record.report_key_point = build_external_brief_intro_fallback(record)
            updated = True
        if not normalize_text(record.report_summary):
            record.report_summary = build_external_summary_fallback(record)
            updated = True
        if updated:
            backfilled += 1
    return backfilled


def finalize_report_narratives(
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord],
    start: datetime,
    end: datetime,
    manual_summary_path: Path | None,
    strict_report_narratives: bool,
) -> list[CrawlFailure]:
    manual_summary_present = bool(manual_summary_path and manual_summary_path.exists())
    if manual_summary_present:
        for item in policy_items:
            item.report_key_point = ""
            item.report_summary = ""
        for record in list(external_records) + list(case_records):
            record.report_key_point = ""
            record.report_summary = ""
    apply_manual_summary_overrides(
        policy_items=policy_items,
        external_records=external_records,
        case_records=case_records,
        start=start,
        end=end,
        manual_summary_path=manual_summary_path,
    )
    if manual_summary_present:
        return []
    if strict_report_narratives:
        return collect_missing_report_narrative_failures(
            policy_items,
            external_records,
            case_records,
            start=start,
            end=end,
        )
    missing_failures = collect_missing_report_narrative_failures(
        policy_items,
        external_records,
        case_records,
        start=start,
        end=end,
    )
    if missing_failures:
        LOGGER.warning(
            "检测到 %d 条记录缺少简报要点或摘要；程序将先自动回填兜底简报内容，并保留候选包供 Codex 后续优化。",
            len(missing_failures),
        )
        backfill_policy_report_narratives(policy_items)
        backfill_external_report_narratives(external_records)
        backfill_external_report_narratives(case_records)
        remaining_failures = collect_missing_report_narrative_failures(
            policy_items,
            external_records,
            case_records,
            start=start,
            end=end,
        )
        if remaining_failures:
            LOGGER.error(
                "自动回填后仍有 %d 条记录缺少简报要点或摘要，本次简报不应被视为完整成功。",
                len(remaining_failures),
            )
        return remaining_failures
    return missing_failures


def write_summary_section_preview(
    document: Any,
    section_number: int,
    section_title: str,
    entries: list[Any],
    empty_text: str,
    renderer: Any,
    total_count: int | None = None,
) -> None:
    add_heading_safe(document, f"{section_number}. {section_title}", 1)
    if not entries:
        document.add_paragraph(empty_text)
        return
    if total_count is not None and total_count > len(entries):
        document.add_paragraph(f"本板块精选展示 {len(entries)} 条重点信息，详细情况总结共收录 {total_count} 条。")
    else:
        document.add_paragraph(f"本板块共 {len(entries)} 条重点信息。")
    for index, entry in enumerate(entries, start=1):
        renderer(document, section_number, index, entry)


def write_period_report_docx(
    output_path: Path,
    template_path: Path | None,
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    period_label: str,
    start: date,
    end: date,
    report_title: str,
    report_subtitle: str,
    case_records: list[ExternalRecord] | None = None,
) -> None:
    document = init_report_document(template_path)

    period_policies = sort_policy_items_for_report(
        [
            item
            for item in filter_policy_items_for_window(policy_items, start, end)
            if get_policy_report_link(item) != "-" and has_policy_report_narratives(item)
        ]
    )
    period_external_records = sort_external_records_for_report(
        [
            record
            for record in filter_external_records_for_window(external_records, start, end)
            if get_external_report_link(record) != "-" and has_external_report_narratives(record)
        ]
    )
    period_case_records = sort_external_records_for_report(
        [
            record
            for record in filter_external_records_for_window(case_records or [], start, end)
            if get_external_report_link(record) != "-" and has_external_report_narratives(record)
        ]
    )
    period_cases = collect_case_entries(
        period_policies,
        period_external_records,
        period_case_records,
        limit=max(DETAIL_TOP_N // 2, 20),
    )

    summary_hotspots = period_external_records[:SUMMARY_TOP_N]
    summary_policies = select_policy_items_for_homepage_preview(period_policies, SUMMARY_TOP_N)
    summary_cases = period_cases[:SUMMARY_TOP_N]

    document.add_paragraph("")
    add_heading_safe(document, report_title, 0)
    add_field_paragraph(document, "统计范围", f"{period_label}（{format_window_label(start, end)}）")
    add_field_paragraph(document, "生成时间", datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S'))
    if normalize_text(report_subtitle):
        add_field_paragraph(document, "副标题", report_subtitle)
    add_field_paragraph(
        document,
        "本期概览",
        f"行业热点 {len(period_external_records)} 条；政策信息 {len(period_policies)} 条；案例信息 {len(period_cases)} 条。",
    )

    add_heading_safe(document, "信息简报", 1)
    write_summary_section_preview(
        document,
        1,
        "行业热点",
        summary_hotspots,
        "本周期未检索到符合条件的行业热点。",
        write_external_summary_entry,
    )
    write_summary_section_preview(
        document,
        2,
        "政策信息",
        summary_policies,
        "本周期未检索到符合条件的政策信息。",
        write_policy_summary_entry,
    )
    write_summary_section_preview(
        document,
        3,
        "案例信息",
        summary_cases,
        "本周期未检索到符合条件的案例信息。",
        write_case_summary_entry,
    )

    document.add_page_break()

    add_heading_safe(document, "信息详细情况总结", 0)
    add_field_paragraph(document, "统计范围", f"{period_label}（{format_window_label(start, end)}）")

    add_heading_safe(document, "1. 行业热点", 1)
    if not period_external_records:
        document.add_paragraph("本周期未检索到符合条件的行业热点。")
    for index, record in enumerate(period_external_records[:DETAIL_TOP_N], start=1):
        write_external_detail_entry(document, 1, index, record)

    add_heading_safe(document, "2. 政策信息", 1)
    if not period_policies:
        document.add_paragraph("本周期未检索到符合条件的政策信息。")
    for index, item in enumerate(period_policies[:DETAIL_TOP_N], start=1):
        write_policy_detail_entry(document, 2, index, item)

    add_heading_safe(document, "3. 案例信息", 1)
    if not period_cases:
        document.add_paragraph("本周期未检索到符合条件的案例信息。")
    for index, entry in enumerate(period_cases[:DETAIL_TOP_N], start=1):
        write_case_detail_entry(document, 3, index, entry)

    document.save(output_path)


def write_period_report_docx(
    output_path: Path,
    template_path: Path | None,
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    period_label: str,
    start: date,
    end: date,
    report_title: str,
    report_subtitle: str,
    case_records: list[ExternalRecord] | None = None,
) -> None:
    document = init_report_document(template_path)

    period_policies = sort_policy_items_for_report(
        [
            item
            for item in filter_policy_items_for_window(policy_items, start, end)
            if get_policy_report_link(item) != "-" and has_policy_report_narratives(item)
        ]
    )
    period_external_records = sort_external_records_for_report(
        [
            record
            for record in filter_external_records_for_window(external_records, start, end)
            if get_external_report_link(record) != "-" and has_external_report_narratives(record)
        ]
    )
    period_case_records = sort_external_records_for_report(
        [
            record
            for record in filter_external_records_for_window(case_records or [], start, end)
            if get_external_report_link(record) != "-" and has_external_report_narratives(record)
        ]
    )
    period_cases = collect_case_entries(
        period_policies,
        period_external_records,
        period_case_records,
        limit=max(DETAIL_TOP_N // 2, 20),
    )

    summary_hotspots = period_external_records[:SUMMARY_TOP_N]
    summary_policies = select_policy_items_for_homepage_preview(period_policies, SUMMARY_TOP_N)
    summary_cases = period_cases[:SUMMARY_TOP_N]

    document.add_paragraph("")
    add_heading_safe(document, report_title, 0)
    add_field_paragraph(document, "统计范围", f"{period_label}（{format_window_label(start, end)}）")
    add_field_paragraph(document, "生成时间", datetime.now(LOCAL_TZ).strftime("%Y-%m-%d %H:%M:%S"))
    if normalize_text(report_subtitle):
        add_field_paragraph(document, "副标题", report_subtitle)

    overview_parts = [
        f"行业热点 {len(period_external_records)} 条",
        f"政策信息 {len(period_policies)} 条",
    ]
    if period_cases:
        overview_parts.append(f"案例信息 {len(period_cases)} 条")
    add_field_paragraph(document, "本期概览", "；".join(overview_parts) + "。")

    add_heading_safe(document, "信息简报", 1)
    write_summary_section_preview(
        document,
        1,
        "行业热点",
        summary_hotspots,
        "本周期未检索到符合条件的行业热点。",
        write_external_summary_entry,
    )
    write_summary_section_preview(
        document,
        2,
        "政策信息",
        summary_policies,
        "本周期未检索到符合条件的政策信息。",
        write_policy_summary_entry,
    )
    if period_cases:
        write_summary_section_preview(
            document,
            3,
            "案例信息",
            summary_cases,
            "本周期未检索到符合条件的案例信息。",
            write_case_summary_entry,
        )

    document.add_page_break()

    add_heading_safe(document, "信息详细情况总结", 0)
    add_field_paragraph(document, "统计范围", f"{period_label}（{format_window_label(start, end)}）")

    add_heading_safe(document, "1. 行业热点", 1)
    if not period_external_records:
        document.add_paragraph("本周期未检索到符合条件的行业热点。")
    for index, record in enumerate(period_external_records[:DETAIL_TOP_N], start=1):
        write_external_detail_entry(document, 1, index, record)

    add_heading_safe(document, "2. 政策信息", 1)
    if not period_policies:
        document.add_paragraph("本周期未检索到符合条件的政策信息。")
    for index, item in enumerate(period_policies[:DETAIL_TOP_N], start=1):
        write_policy_detail_entry(document, 2, index, item)

    if period_cases:
        add_heading_safe(document, "3. 案例信息", 1)
        for index, entry in enumerate(period_cases[:DETAIL_TOP_N], start=1):
            write_case_detail_entry(document, 3, index, entry)

    document.save(output_path)


def write_period_report_docx(
    output_path: Path,
    template_path: Path | None,
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    period_label: str,
    start: date,
    end: date,
    report_title: str,
    report_subtitle: str,
    case_records: list[ExternalRecord] | None = None,
) -> None:
    del period_label
    document = init_report_document(template_path)

    period_policies = sort_policy_items_for_report(
        [
            item
            for item in filter_policy_items_for_window(policy_items, start, end)
            if get_policy_report_link(item) != "-" and has_policy_report_narratives(item)
        ]
    )
    period_external_records = sort_external_records_for_report(
        [
            record
            for record in filter_external_records_for_window(external_records, start, end)
            if get_external_report_link(record) != "-" and has_external_report_narratives(record)
        ]
    )
    period_case_records = sort_external_records_for_report(
        [
            record
            for record in filter_external_records_for_window(case_records or [], start, end)
            if get_external_report_link(record) != "-" and has_external_report_narratives(record)
        ]
    )
    period_cases = collect_case_entries(
        period_policies,
        period_external_records,
        period_case_records,
        limit=max(DETAIL_TOP_N // 2, 20),
    )

    summary_hotspots = period_external_records[:SUMMARY_TOP_N]
    summary_policies = select_policy_items_for_homepage_preview(period_policies, SUMMARY_TOP_N)
    summary_cases = period_cases[:SUMMARY_TOP_N]
    time_range_label = format_window_label(start, end)

    document.add_paragraph("")
    add_heading_safe(document, report_title, 0)
    add_subtitle_paragraph(document, report_subtitle)
    add_field_paragraph(document, "统计范围", time_range_label)

    overview_parts = [
        f"行业热点 {len(period_external_records)} 条",
        f"政策信息 {len(period_policies)} 条",
    ]
    summary_overview_parts = [
        f"行业热点 {len(summary_hotspots)} 条",
        f"政策信息 {len(summary_policies)} 条",
    ]
    if period_cases:
        overview_parts.append(f"案例信息 {len(period_cases)} 条")
        summary_overview_parts.append(f"案例信息 {len(summary_cases)} 条")
    add_field_paragraph(
        document,
        "本期概览",
        f"本期共收录：{'；'.join(overview_parts)}。首页精选展示：{'；'.join(summary_overview_parts)}。",
    )

    write_summary_section_preview(
        document,
        1,
        "行业热点",
        summary_hotspots,
        "本周期未检索到符合条件的行业热点。",
        write_external_summary_entry,
        total_count=len(period_external_records),
    )
    write_summary_section_preview(
        document,
        2,
        "政策信息",
        summary_policies,
        "本周期未检索到符合条件的政策信息。",
        write_policy_summary_entry,
        total_count=len(period_policies),
    )
    if period_cases:
        write_summary_section_preview(
            document,
            3,
            "案例信息",
            summary_cases,
            "本周期未检索到符合条件的案例信息。",
            write_case_summary_entry,
            total_count=len(period_cases),
        )

    document.add_page_break()

    add_heading_safe(document, "信息详细情况总结", 0)

    add_heading_safe(document, "1. 行业热点", 1)
    if not period_external_records:
        document.add_paragraph("本周期未检索到符合条件的行业热点。")
    for index, record in enumerate(period_external_records[:DETAIL_TOP_N], start=1):
        write_external_detail_entry(document, 1, index, record)

    add_heading_safe(document, "2. 政策信息", 1)
    if not period_policies:
        document.add_paragraph("本周期未检索到符合条件的政策信息。")
    for index, item in enumerate(period_policies[:DETAIL_TOP_N], start=1):
        write_policy_detail_entry(document, 2, index, item)

    if period_cases:
        add_heading_safe(document, "3. 案例信息", 1)
        for index, entry in enumerate(period_cases[:DETAIL_TOP_N], start=1):
            write_case_detail_entry(document, 3, index, entry)

    document.save(output_path)


def write_sources_keywords_docx(
    output_path: Path,
    template_path: Path | None,
    as_of: date,
    sources: list[SourceConfig],
    site_strategies: dict[str, SiteStrategy],
    query_templates: dict[str, dict[str, str]],
    optimization_notes: list[str],
    previous_repaired_failures: list[CrawlFailure],
    wechat_accounts: list[WeChatAccountConfig] | None = None,
    report_start: datetime | None = None,
    report_end: datetime | None = None,
) -> None:
    document = init_report_document(template_path)
    del site_strategies, optimization_notes, previous_repaired_failures
    wechat_accounts = wechat_accounts or []
    global_keyword_pool = build_global_keyword_pool(wechat_accounts)
    keyword_groups = build_keyword_topic_groups(wechat_accounts)
    report_start = report_start or get_report_window(as_of)[0]
    report_end = report_end or get_report_window(as_of)[1]

    document.add_paragraph("")
    add_heading_safe(document, "信息来源与搜索关键词", 0)
    document.add_paragraph(f"生成时间：{datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')}")
    document.add_paragraph(f"报告周期覆盖：今天（{format_window_label(report_start, report_end)}）")
    document.add_page_break()

    toc_entries = [
        ("1. 抓取范围总览", "src_section_overview"),
        ("2. 官网与站点来源", "src_section_web_sources"),
        ("3. 公众号来源", "src_section_wechat_sources"),
        ("4. 关键词体系", "src_section_keywords"),
        ("5. 全来源检索模板", "src_section_query_templates"),
        ("6. 微信公众号采集策略说明", "src_section_wechat_strategy"),
    ]
    add_heading_safe(document, "目录", 1)
    for entry_title, bookmark in toc_entries:
        add_directory_entry(document, entry_title, bookmark)
    document.add_page_break()

    add_heading_with_bookmark(document, "1. 抓取范围总览", 1, "src_section_overview", 1)
    add_field_paragraph(document, "统计窗口", format_window_label(report_start, report_end))
    add_field_paragraph(document, "政策官网来源", f"{len(sources)} 个")
    add_field_paragraph(document, "行业热点扩展来源", f"{len(INDUSTRY_OFFICIAL_MEDIA_SITES)} 个")
    add_field_paragraph(document, "案例官方来源", f"{len(CASE_OFFICIAL_SOURCE_SITES)} 个")
    add_field_paragraph(document, "公众号来源", f"{len(wechat_accounts)} 个，参与行业热点、政策信息与案例信息三块内容")
    document.add_paragraph("行业相关公众号已纳入政策信息、行业热点和案例信息的统一抓取范围。")
    document.add_paragraph("官网、外部媒体、竞对和案例来源统一按全局关键词池分组检索；PDF 简报只展示筛选后的重点条目，Excel 与缓存保留全量命中和失败记录。")

    add_heading_with_bookmark(document, "2. 官网与站点来源", 1, "src_section_web_sources", 2)
    add_heading_safe(document, "2.1 政策官网来源", 2)
    if not sources:
        document.add_paragraph("当前未加载任何来源配置。")
    for source in sources:
        add_field_paragraph(document, "机构名称", source.name)
        add_field_paragraph(document, "层级", source.level)
        add_field_paragraph(document, "基础链接", source.base_url)
        if source.seed_urls:
            for index, seed_url in enumerate(source.seed_urls[:8], start=1):
                add_field_paragraph(document, f"Seed链接{index}", seed_url)
        else:
            add_field_paragraph(document, "Seed链接", "-")
        document.add_paragraph("")

    add_heading_safe(document, "2.2 行业热点扩展来源", 2)
    for site_name, site_url in INDUSTRY_OFFICIAL_MEDIA_SITES:
        add_field_paragraph(document, "来源名称", site_name)
        add_field_paragraph(document, "来源链接", site_url)
    add_heading_safe(document, "2.3 案例官方来源", 2)
    for site_name, site_url in CASE_OFFICIAL_SOURCE_SITES:
        add_field_paragraph(document, "来源名称", site_name)
        add_field_paragraph(document, "来源链接", site_url)
    document.add_paragraph("")

    add_heading_with_bookmark(document, "3. 公众号来源", 1, "src_section_wechat_sources", 3)
    if not wechat_accounts:
        document.add_paragraph("当前未配置公众号来源。")
    for account in wechat_accounts:
        add_field_paragraph(document, "公众号名称", account.name)
        add_field_paragraph(document, "采集范围", account.scope)
        add_field_paragraph(document, "来源优先级", account.priority)
        add_field_paragraph(document, "关键词", "、".join(account.normalized_keywords()) or "-")
        document.add_paragraph("")

    add_heading_with_bookmark(document, "4. 关键词体系", 1, "src_section_keywords", 4)
    add_field_paragraph(document, "统一关键词池", "、".join(global_keyword_pool) or "-")
    add_heading_safe(document, "4.1 主题分组关键词", 2)
    for group_name, keywords in keyword_groups.items():
        add_field_paragraph(document, group_name, "、".join(keywords) or "-")
    add_heading_safe(document, "4.2 历史检索关键词", 2)
    for query_config in INDUSTRY_HOTSPOT_QUERIES:
        add_field_paragraph(
            document,
            f"行业热点历史检索词（{query_config.get('channel', query_config.get('engine', 'search'))}）",
            query_config.get("query", "-"),
        )
    for query_config in CASE_OFFICIAL_QUERIES:
        add_field_paragraph(
            document,
            f"案例信息历史检索词（{query_config.get('channel', query_config.get('engine', 'search'))}）",
            query_config.get("query", "-"),
        )
    document.add_paragraph("")

    add_heading_with_bookmark(document, "5. 全来源检索模板", 1, "src_section_query_templates", 5)
    if sources:
        add_heading_safe(document, "5.1 官网 site: 分组检索模板", 2)
        sample_source = sources[0]
        for query_meta in build_grouped_site_search_queries(sample_source, keyword_groups)[: min(8, len(keyword_groups) * len(SEARCH_QUERY_ENGINES))]:
            add_field_paragraph(
                document,
                f"官网分组检索模板（{sample_source.name}-{query_meta['keyword_group']}-{query_meta['engine']}）",
                query_meta["query"],
            )
        document.add_paragraph("说明：全部官网来源均按“site:官网域名 + 统一关键词池分组”展开检索，并与列表页直抓结果合并去重。")
    add_heading_safe(document, "5.2 外部媒体分组检索模板", 2)
    for query_meta in build_external_media_grouped_queries(keyword_groups)[:8]:
        add_field_paragraph(
            document,
            f"外部媒体检索模板（{query_meta['media_group']}-{query_meta['keyword_group']}-{query_meta['engine']}）",
            query_meta["query"],
        )
    add_heading_safe(document, "5.3 案例官方分组检索模板", 2)
    for query_meta in build_case_official_grouped_queries(keyword_groups)[:8]:
        add_field_paragraph(
            document,
            f"案例官方检索模板（{query_meta['keyword_group']}-{query_meta['engine']}）",
            query_meta["query"],
        )
    add_heading_safe(document, "5.4 竞对分组检索模板", 2)
    for scope, config in query_templates.items():
        add_field_paragraph(document, f"竞对检索模板（{scope}）", config.get("query", "-"))
        add_field_paragraph(document, f"竞对检索引擎（{scope}）", config.get("engine", "-"))
        add_field_paragraph(document, f"竞对抓取通道（{scope}）", config.get("channel", "-"))
    for task_meta in build_competitor_grouped_query_tasks(keyword_groups)[: min(12, max(1, len(query_templates) * 3))]:
        add_field_paragraph(
            document,
            f"竞对分组扩展模板（{task_meta['competitor']}-{task_meta['scope']}-{task_meta['keyword_group']}）",
            task_meta["query_url"],
        )
    document.add_paragraph("")

    add_heading_with_bookmark(document, "6. 微信公众号采集策略说明", 1, "src_section_wechat_strategy", 6)
    document.add_paragraph("通过微信公众平台后台的“插入超链接”能力搜索目标公众号，并分页拉取历史文章标题与链接。")
    document.add_paragraph("采集流程为：扫码登录公众号后台、进入图文编辑页、搜索目标公众号、按统一关键词池与时间窗口筛选、回访正文页提取内容。")
    document.add_paragraph("为降低接口受限风险，搜索翻页与账号切换期间加入随机休眠，并复用 storage_state/cookies 登录态。")

    document.save(output_path)


def build_sources_usage_paths(output_dir: Path, as_of: date) -> tuple[Path, Path]:
    date_tag = get_report_date(as_of).strftime("%Y%m%d")
    runtime_dir = get_runtime_cache_path(output_dir).parent
    docx_path = runtime_dir / f"信息来源与搜索关键词使用说明_{date_tag}.docx"
    pdf_path = output_dir / f"信息来源与搜索关键词使用说明_{date_tag}.pdf"
    return docx_path, pdf_path


def write_sources_usage_docx(
    output_path: Path,
    template_path: Path | None,
    as_of: date,
    sources: list[SourceConfig],
    query_templates: dict[str, dict[str, str]],
    wechat_accounts: list[WeChatAccountConfig] | None = None,
    report_start: datetime | None = None,
    report_end: datetime | None = None,
) -> None:
    document = init_report_document(template_path)
    wechat_accounts = wechat_accounts or []
    report_start = report_start or get_report_window(as_of)[0]
    report_end = report_end or get_report_window(as_of)[1]
    global_keyword_pool = build_global_keyword_pool(wechat_accounts)
    keyword_groups = build_keyword_topic_groups(wechat_accounts)

    add_heading_safe(document, "信息来源与搜索关键词使用说明", 0)
    document.add_paragraph(f"生成时间：{datetime.now(LOCAL_TZ).strftime('%Y-%m-%d %H:%M:%S')}")
    document.add_paragraph(f"适用统计窗口：{format_window_label(report_start, report_end)}")
    document.add_page_break()

    toc_entries = [
        ("1. 文件作用", "usage_role"),
        ("2. 爬取过程如何使用", "usage_flow"),
        ("3. 各来源的使用方式", "usage_sources"),
        ("4. 关键词如何进入查询", "usage_keywords"),
        ("5. 输出文件之间的关系", "usage_outputs"),
        ("6. 从爬取到简报输出的完整流程", "usage_end_to_end"),
    ]
    add_heading_safe(document, "目录", 1)
    for title, bookmark in toc_entries:
        add_directory_entry(document, title, bookmark)
    document.add_page_break()

    add_heading_with_bookmark(document, "1. 文件作用", 1, "usage_role", 1)
    document.add_paragraph("《信息来源与搜索关键词》不是事后附录，而是本轮抓取任务的配置说明和审计清单。它把官网、外部媒体、竞对检索、案例来源和微信公众号统一列出，便于人工复核每条信息来自哪里、为什么会被纳入抓取。")
    document.add_paragraph("程序读取配置文件后，会把来源清单和关键词池转换为可执行任务；最终简报只展示筛选后的重点条目，Excel 与缓存文件保留全量命中、失败原因和修复记录。")

    add_heading_with_bookmark(document, "2. 爬取过程如何使用", 1, "usage_flow", 2)
    document.add_paragraph("核心关系：信息来源决定“去哪里找”，搜索关键词决定“找什么”，查询模板决定“怎样把来源和关键词组合成可执行任务”。同一批关键词不会只服务某一个渠道，而是按来源类型和主题分组被重新组合。")
    for rule in [
        "官网使用关键词：使用统一关键词池中的政策管理组、技术产业组、科研经费/案例组、机构/区域/公众号补充组。规则是先抓官网 seed/list 页面，再对每个官网生成 site:官网域名 + 主题关键词组 查询。使用原因是官网列表页可能漏掉检索入口或动态栏目，site: 检索可以补足官网内具体正文页。",
        "公众号使用关键词：实际筛选使用统一关键词池，账号自身 keywords 作为账号偏好和附件展示，不作为唯一命中条件。规则是先通过公众号后台历史文章接口拿标题、摘要和链接，再按统一关键词池、账号 scope、发布时间窗口过滤，并回访正文。使用原因是公众号文章标题风格不稳定，单靠账号自带关键词容易漏掉政策、行业热点或案例。",
        "外部媒体使用关键词：以技术产业组为主，叠加政策管理组和科研经费/案例组中的公开主题词。规则是媒体站点集合 × 主题关键词组，生成 Bing/Google 查询。使用原因是外部媒体没有统一列表页，分组检索能覆盖 AI、算力、芯片、通信、存储、数据中心等行业热点。",
        "案例来源使用关键词：以科研经费/案例组为主，包含套取科研经费、违规使用科研经费、科研经费、经费管理、资金使用、处理决定、案件通报、问责、追回、案例、典型等。规则是官方案例站点和 trusted_repost 公众号优先匹配这些词。使用原因是案例信息数量少且容易被普通通知稀释，必须用案例/经费词提高准确率。",
        "竞对搜索使用关键词：按 scope 适配。专利用技术产业组，标准用政策管理组和技术产业组，论文用科研/技术相关词，技术实时资讯用技术产业组全量扩展。使用原因是竞对信息的标题和来源差异大，按 scope 分流能减少无关结果。",
    ]:
        add_bullet_paragraph(document, rule)

    for step in [
        "加载来源配置：读取 config/sources.json、config/wechat_accounts.json、config/query_templates.json 等配置。",
        "构造统一关键词池：合并政策意图词、技术产业词、科研经费/案例词、公众号自带关键词，并去重分组。",
        "生成抓取任务：官网走列表页直抓和 site:官网域名 分组检索双链路；公众号走后台历史文章分页；外部媒体和竞对按主题分组检索。",
        "正文回访校验：所有候选链接都要回访正文页，过滤首页、列表页、搜索页和标题不匹配页面。",
        "汇总与输出：通过时间窗、关键词、正文长度和来源优先级筛选后，进入候选包、Excel、PDF 简报和来源说明文件。",
    ]:
        add_bullet_paragraph(document, step)

    add_heading_with_bookmark(document, "3. 各来源的使用方式", 1, "usage_sources", 3)
    add_heading_safe(document, "3.1 官网来源", 2)
    add_field_paragraph(document, "官网数量", f"{len(sources)} 个")
    if sources:
        sample_source = sources[0]
        add_field_paragraph(document, "示例官网", sample_source.name)
        add_field_paragraph(document, "示例官网链接", sample_source.base_url)
    add_field_paragraph(document, "官网使用关键词", "政策管理组、技术产业组、科研经费/案例组、机构/区域/公众号补充组")
    add_field_paragraph(document, "使用规则", "列表页直抓 + site:官网域名 + 主题关键词组检索；命中后必须回访正文页并校验标题、正文长度和时间窗口。")
    add_field_paragraph(document, "失败重试顺序", official_source_retry_strategy_summary())
    add_field_paragraph(document, "网络规则", OFFICIAL_SOURCE_DIRECT_NETWORK_RULE)
    add_field_paragraph(document, "使用原因", "官网栏目结构和搜索入口不统一，双链路能减少漏抓，并保证最终报告只保留具体正文链接。")
    document.add_paragraph("官网任务先抓取 seed/list 页面，再对每个官网域名生成 site:官网域名 + 主题关键词组查询；普通抓取、请求头、分页、附件、Sitemap/RSS、API 和站内/搜索引擎补漏均未解决时，最后再用 Playwright 渲染抽链。")

    add_heading_safe(document, "3.2 微信公众号来源", 2)
    add_field_paragraph(document, "公众号数量", f"{len(wechat_accounts)} 个")
    if wechat_accounts:
        add_field_paragraph(document, "示例公众号", wechat_accounts[0].name)
        add_field_paragraph(document, "示例公众号关键词", "、".join(wechat_accounts[0].normalized_keywords()) or "-")
    add_field_paragraph(document, "公众号使用关键词", "统一关键词池全量筛选；账号自身关键词作为偏好提示和来源说明展示。")
    add_field_paragraph(document, "使用规则", "先拉取目标公众号历史文章，再按标题、摘要、正文、发布时间、账号 scope 和统一关键词池过滤。")
    add_field_paragraph(document, "使用原因", "公众号既用于行业热点，也用于政策信息和案例信息，不能只按单账号关键词筛选，否则会漏掉跨主题内容。")
    for account in wechat_accounts:
        add_field_paragraph(
            document,
            f"公众号账号关键词-{account.name}",
            "、".join(account.normalized_keywords()) or "-",
        )
    document.add_paragraph("公众号任务通过微信公众平台后台“插入超链接”入口读取目标公众号历史文章，再用统一关键词池和时间窗口筛选，命中的文章继续回访正文页。")

    add_heading_safe(document, "3.3 外部媒体、竞对和案例来源", 2)
    add_field_paragraph(document, "外部媒体使用关键词", "技术产业组为主，叠加政策管理组、科研经费/案例组中的公开主题词。")
    add_field_paragraph(document, "案例来源使用关键词", "科研经费/案例组优先，重点覆盖经费违规、处理决定、案件通报、问责、追回、典型案例等。")
    add_field_paragraph(document, "竞对搜索使用关键词", "按专利、标准、论文、技术实时资讯等 scope 注入不同主题关键词组。")
    add_field_paragraph(document, "使用原因", "不同来源的信息形态不同：媒体适合捕捉热点，案例源适合捕捉合规样本，竞对检索适合按技术/专利/标准/论文分流。")
    document.add_paragraph("外部媒体按官方企业媒体、国际科技媒体、国内科技媒体、高校/研究机构资讯分组；竞对按专利、标准、论文、技术实时资讯等 scope 适配关键词；案例来源优先使用科研经费/案例组关键词。")

    add_heading_with_bookmark(document, "4. 关键词如何进入查询", 1, "usage_keywords", 4)
    add_field_paragraph(document, "统一关键词池", "、".join(global_keyword_pool) or "-")
    for group_name, keywords in keyword_groups.items():
        add_field_paragraph(document, group_name, "、".join(keywords) or "-")
    add_heading_safe(document, "4.1 查询模板示例", 2)
    if sources:
        sample_source = sources[0]
        grouped_queries = build_grouped_site_search_queries(sample_source, keyword_groups)
        if grouped_queries:
            add_field_paragraph(document, "官网分组查询", grouped_queries[0]["query"])
    for scope, config in query_templates.items():
        add_field_paragraph(document, f"竞对模板-{scope}", config.get("query", "-"))

    add_heading_with_bookmark(document, "5. 输出文件之间的关系", 1, "usage_outputs", 5)
    for item in [
        "科研信息简报 PDF：只放入经过正文链接校验、时间窗筛选和人工摘要整理后的重点条目。",
        "信息来源与搜索关键词 PDF：展示来源清单、公众号清单、关键词池、查询模板和微信采集策略。",
        "爬取记录和总结 Excel：保留成功记录、失败记录、修复措施、失败归因和来源级汇总。",
        "内部缓存 JSON：保存全量抓取结果和候选包，供后续 Codex 人工摘要回写或不重新爬取时重渲染。",
    ]:
        add_bullet_paragraph(document, item)

    add_heading_with_bookmark(document, "6. 从爬取到简报输出的完整流程", 1, "usage_end_to_end", 6)
    for step in [
        "1. 确定统计窗口：默认以北京时间当天 16:00 为窗口结束；如果前一日不是中国大陆法定工作日，窗口开始回退到前一工作日 16:00。",
        "2. 加载配置：读取官网来源、公众号账号、站点策略、竞对别名、查询模板和报告配置。",
        "3. 构造关键词：合并政策意图词、主题词、科研经费/案例词、公众号关键词，形成统一关键词池，并拆分为政策管理组、技术产业组、科研经费/案例组、机构/区域/公众号补充组。",
        "4. 生成并行任务：政策官网、site: 检索、外部媒体、竞对、案例来源和公众号账号任务统一进入并行调度；公众号任务单独限流，降低微信后台风控风险。",
        "5. 抓取候选内容：官网先走 requests+HTML、浏览器请求头、分页、附件、Sitemap/RSS、API、站内/搜索引擎补漏和站点规则，最后才用 Playwright 渲染抽链；公众号通过后台历史文章列表获取标题、摘要和链接；中国政府网站、实验室、学会、协会和公众号抓取统一走本机境内直连网络，不走 VPN、系统代理或浏览器代理。",
        "6. 正文回访校验：排除首页、列表页、搜索页、无正文页和标题不匹配页，只保留可点击直达同一篇正文的链接。",
        "7. 时间窗与主题过滤：按统计窗口、关键词命中、主题相关性、来源优先级、正文长度和去重规则筛选。",
        "8. 生成候选包：把可进入报告的政策、热点、案例候选写入 .runtime/简报候选包，用于 Codex 人工摘要。",
        "9. Codex 编写摘要：1-2句话要点和摘要内容由 Codex 根据正文和业务目标整理，不使用代码截取原文凑数。",
        "10. 导出成果：生成科研信息简报 PDF、信息来源与搜索关键词 PDF、使用说明 PDF、爬取记录和总结 Excel、内部缓存 JSON。",
    ]:
        add_bullet_paragraph(document, step)
    add_heading_safe(document, "6.1 重建与维护要点", 2)
    for item in [
        "新增官网：在 config/sources.json 增加机构名称、层级、base_url 和 seed_urls；中国政府官网除首页外，必须同时补齐通知公告/公示/政策发布等对应栏目 URL；必要时在 site_strategies.json 增加正文选择器或编码策略。",
        "新增公众号：在 config/wechat_accounts.json 增加 name、scope、priority、enabled、keywords；确保 scope 能对应行业热点、政策信息或案例信息；中国政府网站、实验室、学会、协会和公众号抓取统一使用本机境内直连网络，不走 VPN 或代理。",
        "调整关键词：优先维护主题词和公众号关键词，再由统一关键词池自动扩散到官网、公众号、媒体、竞对和案例来源。",
        "排查空报告：先看 .runtime/简报候选包，再看 Excel 失败记录；重点检查登录态、时间窗口、标题匹配、正文长度、链接是否为列表页。",
        "维护微信链路：如果 storage_state 失效，重新执行 --wechat-login 扫码；抓取时保持低并发和随机等待。",
        "维护报告质量：简报只放重点条目，全量结果在 Excel 和缓存中保留；任何摘要缺失或链接不匹配的条目不应进入正式简报。",
    ]:
        add_bullet_paragraph(document, item)

    document.save(output_path)


def write_docx_report(text: str, output_path: Path) -> None:
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Pt

    document = Document()
    style = document.styles["Normal"]
    style.font.name = "微软雅黑"
    style.font.size = Pt(10.5)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

    for raw_line in text.splitlines():
        line = raw_line.rstrip()
        if not line:
            document.add_paragraph("")
            continue
        if line.startswith("# "):
            document.add_heading(line[2:], level=0)
            continue
        if line.startswith("## "):
            document.add_heading(line[3:], level=1)
            continue
        if line.startswith("### "):
            document.add_heading(line[4:], level=2)
            continue
        if line.startswith("- "):
            document.add_paragraph(line[2:], style="List Bullet")
            continue
        document.add_paragraph(line)
    document.save(output_path)


def export_pdf_via_word(docx_path: Path, pdf_path: Path) -> bool:
    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if not powershell:
        return False
    docx_literal = str(docx_path.resolve()).replace("'", "''")
    pdf_literal = str(pdf_path.resolve()).replace("'", "''")
    script = (
        f"$word = New-Object -ComObject Word.Application;"
        f"$word.Visible = $false;"
        f"$doc = $word.Documents.Open('{docx_literal}');"
        f"$doc.ExportAsFixedFormat('{pdf_literal}', 17);"
        f"$doc.Close();"
        f"$word.Quit();"
    )
    try:
        subprocess.run(
            [powershell, "-NoProfile", "-Command", script],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        return False
    return pdf_path.exists()


def export_pdf_via_libreoffice(docx_path: Path, pdf_path: Path) -> bool:
    office_binary = shutil.which("soffice") or shutil.which("libreoffice")
    if not office_binary:
        return False
    try:
        subprocess.run(
            [
                office_binary,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(pdf_path.parent),
                str(docx_path),
            ],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        return False
    generated = pdf_path.parent / f"{docx_path.stem}.pdf"
    if generated.exists() and generated != pdf_path:
        generated.replace(pdf_path)
    return pdf_path.exists()


def export_pdf(docx_path: Path, pdf_path: Path, pdf_engine: str) -> bool:
    if pdf_engine == "none":
        return False
    if pdf_engine == "word":
        return export_pdf_via_word(docx_path, pdf_path)
    if pdf_engine == "libreoffice":
        return export_pdf_via_libreoffice(docx_path, pdf_path)
    return export_pdf_via_word(docx_path, pdf_path) or export_pdf_via_libreoffice(docx_path, pdf_path)


def export_pdf_preserving_existing(docx_path: Path, pdf_path: Path, pdf_engine: str) -> bool:
    temp_path = pdf_path.with_name(f".{pdf_path.stem}.tmp_{os.getpid()}_{time.time_ns()}{pdf_path.suffix}")
    try:
        if temp_path.exists():
            temp_path.unlink()
        if export_pdf(docx_path, temp_path, pdf_engine):
            temp_path.replace(pdf_path)
            return True
    finally:
        if temp_path.exists():
            temp_path.unlink()
    return pdf_path.exists()


def get_runtime_cache_path(output_dir: Path) -> Path:
    runtime_dir = output_dir / INTERNAL_RUNTIME_DIRNAME
    runtime_dir.mkdir(parents=True, exist_ok=True)
    return runtime_dir / INTERNAL_CACHE_FILENAME


def write_live_intelligence_cache(
    output_dir: Path,
    as_of: date,
    policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord],
    failures: list[CrawlFailure],
    stats: Counter,
    partial: bool = True,
) -> Path:
    cache_path = get_runtime_cache_path(output_dir)
    payload = {
        "generated_at": datetime.now(LOCAL_TZ).isoformat(),
        "as_of": as_of.isoformat(),
        "report_date": get_report_date(as_of).isoformat(),
        "partial": partial,
        "raw_policy_count": len(policy_items),
        "filtered_policy_count": len(policy_items),
        "external_record_count": len(external_records),
        "case_record_count": len(case_records),
        "failure_count": len(failures),
        "stats": dict(stats),
        "policy_items": [item.to_dict() for item in policy_items],
        "external_records": [record.to_dict() for record in external_records],
        "case_records": [record.to_dict() for record in case_records],
        "failures": [failure.to_dict() for failure in failures],
    }
    cache_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8")
    return cache_path


def build_output_paths(output_dir: Path, as_of: date) -> tuple[dict[str, Path], dict[str, Path], Path, Path, Path]:
    report_date = get_report_date(as_of)
    date_tag = report_date.strftime("%Y%m%d")
    runtime_dir = get_runtime_cache_path(output_dir).parent
    period_docx_paths: dict[str, Path] = {}
    period_pdf_paths: dict[str, Path] = {}
    for label, _, _ in get_report_period_windows(as_of):
        filename_stem = build_period_report_filename_stem(label, date_tag)
        period_docx_paths[label] = runtime_dir / f"{filename_stem}.docx"
        period_pdf_paths[label] = output_dir / f"{filename_stem}.pdf"
    sources_docx_path = runtime_dir / f"信息来源与搜索关键词_{date_tag}.docx"
    sources_pdf_path = output_dir / f"信息来源与搜索关键词_{date_tag}.pdf"
    crawl_records_excel_path = output_dir / f"爬取记录和总结_{date_tag}.xlsx"
    return period_docx_paths, period_pdf_paths, sources_docx_path, sources_pdf_path, crawl_records_excel_path


def write_support_scripts(output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    start_cmd_content = """@echo off
setlocal
cd /d "%~dp0.."

set "LOCAL_PY=%LOCALAPPDATA%\\Programs\\Python\\Python312\\python.exe"
if exist "%LOCAL_PY%" (
  "%LOCAL_PY%" "agent_confirm_ui.py"
) else (
  where py >nul 2>nul
  if not errorlevel 1 (
    py -3 --version >nul 2>nul
    if not errorlevel 1 (
      py -3 "agent_confirm_ui.py"
    ) else (
      where python >nul 2>nul
      if not errorlevel 1 (
        python --version >nul 2>nul
        if not errorlevel 1 (
          python "agent_confirm_ui.py"
        ) else (
          echo Python 3.12+ not found.
          pause
        )
      ) else (
        echo Python 3.12+ not found.
        pause
      )
    )
  ) else (
    where python >nul 2>nul
    if not errorlevel 1 (
      python --version >nul 2>nul
      if not errorlevel 1 (
        python "agent_confirm_ui.py"
      ) else (
        echo Python 3.12+ not found.
        pause
      )
    ) else (
      echo Python 3.12+ not found.
      pause
    )
  )
)

endlocal
"""
    start_cmd_path = output_dir / "start_confirm_ui.cmd"
    alt_cmd_path = output_dir / "启动采集确认界面.cmd"
    install_task_path = output_dir / "安装工作日9点任务.ps1"
    uninstall_task_path = output_dir / "卸载工作日9点任务.ps1"

    install_task_content = """$ErrorActionPreference = "Stop"

$taskName = "GovPolicyAgent_Weekday9AM_ConfirmUI"
$launcher = Join-Path $PSScriptRoot "start_confirm_ui.cmd"
if (-not (Test-Path -LiteralPath $launcher)) {
    throw "Launcher not found: $launcher"
}

$fullUserName = "$env:USERDOMAIN\\$env:USERNAME"
$action = New-ScheduledTaskAction -Execute "cmd.exe" -Argument "/c `"$launcher`""
$trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At 09:00
$principal = New-ScheduledTaskPrincipal -UserId $fullUserName -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable

Register-ScheduledTask -TaskName $taskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Description "Weekday 9AM policy crawl confirm UI" -Force | Out-Null

Write-Host "Task created or updated: $taskName"
Write-Host "Trigger: Weekdays 09:00"
Write-Host "Launcher: $launcher"
"""
    uninstall_task_content = """$ErrorActionPreference = "Stop"
$taskName = "GovPolicyAgent_Weekday9AM_ConfirmUI"
if (Get-ScheduledTask -TaskName $taskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $taskName -Confirm:$false
    Write-Host "Task removed: $taskName"
}
else {
    Write-Host "Task not found: $taskName"
}
"""

    start_cmd_path.write_text(start_cmd_content, encoding="utf-8")
    alt_cmd_path.write_text(start_cmd_content, encoding="utf-8")
    install_task_path.write_text(install_task_content, encoding="utf-8")
    uninstall_task_path.write_text(uninstall_task_content, encoding="utf-8")


def save_outputs(
    policy_items: list[PolicyItem],
    all_policy_items: list[PolicyItem],
    external_records: list[ExternalRecord],
    case_records: list[ExternalRecord],
    failures: list[CrawlFailure],
    as_of: date,
    stats: Counter,
    output_dir: Path,
    sources: list[SourceConfig],
    report_bundles: Sequence[str],
    report_options: ReportOptions,
    site_strategies: dict[str, SiteStrategy],
    query_templates: dict[str, dict[str, str]],
    optimization_notes: list[str],
    previous_repaired_failures: list[CrawlFailure],
    source_run_stats: dict[str, SourceRunStat],
    pdf_engine: str,
    wechat_accounts: list[WeChatAccountConfig] | None = None,
    report_start: datetime | None = None,
    report_end: datetime | None = None,
    manual_summary_path: Path | None = None,
) -> tuple[Path, Path, dict[str, Path], Path | None]:
    output_dir.mkdir(parents=True, exist_ok=True)
    cache_path = get_runtime_cache_path(output_dir)
    (
        period_docx_paths,
        period_pdf_paths,
        sources_docx_path,
        sources_pdf_path,
        crawl_records_excel_path,
    ) = build_output_paths(output_dir, as_of)
    sources_usage_docx_path, sources_usage_pdf_path = build_sources_usage_paths(output_dir, as_of)

    report_start = report_start or get_report_window(as_of)[0]
    report_end = report_end or get_report_window(as_of)[1]
    effective_manual_summary_path = resolve_effective_manual_summary_path(output_dir, as_of, manual_summary_path)
    manual_summary_present = effective_manual_summary_path.exists()
    optimized_hostnames = collect_optimized_hostnames(previous_repaired_failures, optimization_notes)
    write_crawl_records_excel(
        policy_items=policy_items,
        external_records=external_records,
        case_records=case_records,
        failures=failures,
        output_path=crawl_records_excel_path,
        sources=sources,
        source_run_stats=source_run_stats,
        optimized_hostnames=optimized_hostnames,
        optimization_notes=optimization_notes,
        report_start=report_start,
        report_end=report_end,
    )
    period_label = get_report_period_windows(as_of)[0][0]
    candidate_bundle = build_report_candidate_bundle(
        policy_items=[
            item for item in sort_policy_items_for_report(filter_policy_items_for_window(policy_items, report_start, report_end))
            if get_policy_report_link(item) != "-"
        ],
        external_records=[
            item for item in sort_external_records_for_report(filter_external_records_for_window(external_records, report_start, report_end))
            if get_external_report_link(item) != "-"
        ],
        case_records=[
            item for item in sort_external_records_for_report(filter_external_records_for_window(case_records, report_start, report_end))
            if get_external_report_link(item) != "-"
        ],
        start=report_start,
        end=report_end,
        period_label=period_label,
    )
    candidate_bundle_path = cache_path.parent / f"简报候选包_{report_start.strftime('%Y%m%d')}.json"
    candidate_bundle_path.write_text(json.dumps(candidate_bundle, ensure_ascii=False, indent=2), encoding="utf-8")
    apply_manual_summary_overrides(
        policy_items=policy_items,
        external_records=external_records,
        case_records=case_records,
        start=report_start,
        end=report_end,
        manual_summary_path=effective_manual_summary_path,
    )
    generated_period_pdfs: dict[str, Path] = {}
    generated_sources_pdf: Path | None = None
    generated_sources_usage_pdf: Path | None = None
    try:
        template_path = Path(report_options.template_path) if report_options.template_path else DEFAULT_REPORT_TEMPLATE_PATH
        if manual_summary_present:
            for label, start, end in [(period_label, report_start, report_end)]:
                docx_path = period_docx_paths[label]
                pdf_path = period_pdf_paths[label]
                write_period_report_docx(
                    output_path=docx_path,
                    template_path=template_path,
                    policy_items=policy_items,
                    external_records=external_records,
                    period_label=label,
                    start=start,
                    end=end,
                    report_title=report_options.titles.get("summary", DEFAULT_REPORT_TITLES["summary"]),
                    report_subtitle=report_options.subtitle,
                    case_records=case_records,
                )
                if export_pdf_preserving_existing(docx_path, pdf_path, pdf_engine):
                    generated_period_pdfs[label] = pdf_path
                else:
                    LOGGER.warning("PDF 导出失败：%s", pdf_path)
        else:
            for label in period_docx_paths:
                if period_docx_paths[label].exists():
                    period_docx_paths[label].unlink()
                if period_pdf_paths[label].exists():
                    period_pdf_paths[label].unlink()
            LOGGER.warning(
                "缺少 Codex 人工筛选结果，仅保留候选包和来源文件，暂不导出最终日报：%s",
                effective_manual_summary_path,
            )

        write_sources_keywords_docx(
            output_path=sources_docx_path,
            template_path=template_path,
            as_of=as_of,
            sources=sources,
            site_strategies=site_strategies,
            query_templates=query_templates,
            optimization_notes=optimization_notes,
            previous_repaired_failures=previous_repaired_failures,
            wechat_accounts=wechat_accounts,
            report_start=report_start,
            report_end=report_end,
        )
        if export_pdf_preserving_existing(sources_docx_path, sources_pdf_path, pdf_engine):
            generated_sources_pdf = sources_pdf_path
        else:
            LOGGER.warning("信息来源与搜索关键词 PDF 导出失败：%s", sources_pdf_path)

        write_sources_usage_docx(
            output_path=sources_usage_docx_path,
            template_path=template_path,
            as_of=as_of,
            sources=sources,
            query_templates=query_templates,
            wechat_accounts=wechat_accounts,
            report_start=report_start,
            report_end=report_end,
        )
        if export_pdf_preserving_existing(sources_usage_docx_path, sources_usage_pdf_path, pdf_engine):
            generated_sources_usage_pdf = sources_usage_pdf_path
        else:
            LOGGER.warning("信息来源与搜索关键词使用说明 PDF 导出失败：%s", sources_usage_pdf_path)
    except Exception as exc:
        LOGGER.warning("简报生成失败：%s", exc)
    write_support_scripts(output_dir)

    payload = {
        "generated_at": datetime.now(LOCAL_TZ).isoformat(),
        "as_of": as_of.isoformat(),
        "report_date": get_report_date(as_of).isoformat(),
        "partial": False,
        "raw_policy_count": len(all_policy_items),
        "filtered_policy_count": len(policy_items),
        "external_record_count": len(external_records),
        "case_record_count": len(case_records),
        "failure_count": len(failures),
        "report_files": {
            "pdf": {label: str(path) for label, path in generated_period_pdfs.items()},
            "source_keywords_pdf": str(generated_sources_pdf) if generated_sources_pdf else "",
            "source_keywords_usage_pdf": str(generated_sources_usage_pdf) if generated_sources_usage_pdf else "",
            "crawl_records_excel": str(crawl_records_excel_path),
            "failures_excel": str(crawl_records_excel_path),
            "candidate_bundle_json": str(candidate_bundle_path),
        },
        "codex_manual_summary": {
            "required": True,
            "path": str(effective_manual_summary_path),
            "present": manual_summary_present,
            "final_brief_exported": bool(generated_period_pdfs),
        },
        "optimization_notes": optimization_notes,
        "previous_failure_optimization_applied": sorted(optimized_hostnames),
        "previous_repaired_failures": [item.to_dict() for item in previous_repaired_failures],
        "success_strategy_summary": build_success_strategy_summary(policy_items, external_records + case_records),
        "source_run_stats": {name: stat.to_dict() for name, stat in source_run_stats.items()},
        "stats": dict(stats),
        "policy_items": [item.to_dict() for item in policy_items],
        "external_records": [item.to_dict() for item in external_records],
        "case_records": [item.to_dict() for item in case_records],
        "failures": [item.to_dict() for item in failures],
    }
    json_text = json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False)
    resolved_cache_path = cache_path
    try:
        cache_path.write_text(json_text, encoding="utf-8")
    except PermissionError as exc:
        fallback_cache_path = cache_path.with_name(
            f"{cache_path.stem}_{datetime.now(LOCAL_TZ).strftime('%Y%m%d_%H%M%S')}.json"
        )
        try:
            fallback_cache_path.write_text(json_text, encoding="utf-8")
            resolved_cache_path = fallback_cache_path
            LOGGER.warning("内部缓存文件被占用，已回退写入：%s（原因：%s）", fallback_cache_path, exc)
        except Exception as fallback_exc:
            LOGGER.warning("内部缓存写入失败：%s", fallback_exc)
    return resolved_cache_path, crawl_records_excel_path, generated_period_pdfs, generated_sources_pdf


def policy_item_from_dict(payload: dict[str, Any]) -> PolicyItem:
    publish_date = extract_date_from_text(str(payload.get("publish_date"))) if payload.get("publish_date") else None
    publish_at = datetime.fromisoformat(str(payload.get("publish_at"))) if payload.get("publish_at") else None
    deadline = extract_date_from_text(str(payload.get("deadline"))) if payload.get("deadline") else None
    return PolicyItem(
        source_id=normalize_text(payload.get("source_id", "")),
        source_name=normalize_text(payload.get("source_name", "")),
        source_level=normalize_text(payload.get("source_level", "")),
        title=normalize_text(payload.get("title", "")),
        url=normalize_text(payload.get("url", "")),
        publish_date=publish_date,
        category=normalize_text(payload.get("category", "项目")) or "项目",
        action=normalize_text(payload.get("action", "其他")) or "其他",
        topics=[normalize_text(item) for item in payload.get("topics", []) if normalize_text(item)],
        deadline=deadline,
        deadline_text=normalize_text(payload.get("deadline_text", "")),
        apply_time=normalize_text(payload.get("apply_time", "")),
        department=normalize_text(payload.get("department", "")),
        program_name=normalize_text(payload.get("program_name", "")),
        requirement_summary=normalize_text(payload.get("requirement_summary", "")),
        analysis_summary=normalize_text(payload.get("analysis_summary", "")),
        body_excerpt=normalize_text(payload.get("body_excerpt", "")),
        policy_signal=int(payload.get("policy_signal", 0) or 0),
        relevance_score=int(payload.get("relevance_score", 0) or 0),
        body_text=normalize_text(payload.get("body_text", "")),
        publish_at=publish_at,
        review_status=normalize_text(payload.get("review_status", "待审核")) or "待审核",
        review_confidence=float(payload["review_confidence"]) if payload.get("review_confidence") is not None else None,
        review_reason=normalize_text(payload.get("review_reason", "")),
        strategy_used=[normalize_text(item) for item in payload.get("strategy_used", []) if normalize_text(item)],
        repair_attempts=int(payload.get("repair_attempts", 0) or 0),
        repair_result=normalize_text(payload.get("repair_result", "")),
        report_key_point=normalize_text(payload.get("report_key_point", "")),
        report_summary=normalize_text(payload.get("report_summary", "")),
        report_link_verified=bool(payload.get("report_link_verified", False)),
    )


def external_record_from_dict(payload: dict[str, Any]) -> ExternalRecord:
    publish_date = extract_date_from_text(str(payload.get("publish_date"))) if payload.get("publish_date") else None
    publish_at = datetime.fromisoformat(str(payload.get("publish_at"))) if payload.get("publish_at") else None
    return ExternalRecord(
        record_type=normalize_text(payload.get("record_type", "热点资讯")) or "热点资讯",
        category=normalize_text(payload.get("category", "热点资讯")) or "热点资讯",
        action=normalize_text(payload.get("action", "技术实时资讯")) or "技术实时资讯",
        source_name=normalize_text(payload.get("source_name", "")),
        title=normalize_text(payload.get("title", "")),
        url=normalize_text(payload.get("url", "")),
        publish_date=publish_date,
        summary=normalize_text(payload.get("summary", "")),
        topics=[normalize_text(item) for item in payload.get("topics", []) if normalize_text(item)],
        competitor=normalize_text(payload.get("competitor", "")),
        channel=normalize_text(payload.get("channel", "")),
        source_scope=normalize_text(payload.get("source_scope", "")),
        publish_at=publish_at,
        review_status=normalize_text(payload.get("review_status", "待审核")) or "待审核",
        review_confidence=float(payload["review_confidence"]) if payload.get("review_confidence") is not None else None,
        review_reason=normalize_text(payload.get("review_reason", "")),
        strategy_used=[normalize_text(item) for item in payload.get("strategy_used", []) if normalize_text(item)],
        repair_attempts=int(payload.get("repair_attempts", 0) or 0),
        repair_result=normalize_text(payload.get("repair_result", "")),
        content_excerpt=normalize_text(payload.get("content_excerpt", "")),
        content_text=normalize_text(payload.get("content_text", "")),
        source_priority=normalize_text(payload.get("source_priority", "other_media")) or "other_media",
        report_key_point=normalize_text(payload.get("report_key_point", "")),
        report_summary=normalize_text(payload.get("report_summary", "")),
        report_link_verified=bool(payload.get("report_link_verified", False)),
    )


def failure_from_dict(payload: dict[str, Any]) -> CrawlFailure:
    return CrawlFailure(
        source_type=normalize_text(payload.get("source_type", "")),
        source_name=normalize_text(payload.get("source_name", "")),
        stage=normalize_text(payload.get("stage", "")),
        url=normalize_text(payload.get("url", "")),
        error=normalize_text(payload.get("error", "")),
        retry_count=int(payload.get("retry_count", 0) or 0),
        occurred_at=normalize_text(payload.get("occurred_at", "")),
        before_strategy=normalize_text(payload.get("before_strategy", "")),
        adjustment_strategy=normalize_text(payload.get("adjustment_strategy", "")),
        adjustment_success=normalize_text(payload.get("adjustment_success", "未处理")) or "未处理",
        adjustment_detail=normalize_text(payload.get("adjustment_detail", "")),
        adjustment_title=normalize_text(payload.get("adjustment_title", "")),
        adjustment_url=normalize_text(payload.get("adjustment_url", "")),
        adjustment_excerpt=normalize_text(payload.get("adjustment_excerpt", "")),
        failure_attribution=normalize_text(payload.get("failure_attribution", "")),
        repair_attempts=int(payload.get("repair_attempts", 0) or 0),
        from_previous_failure_replay=normalize_text(payload.get("from_previous_failure_replay", "否")) or "否",
    )


def load_latest_payload(output_dir: Path) -> dict[str, Any]:
    cache_path = get_runtime_cache_path(output_dir)
    if not cache_path.exists():
        fallback_candidates = sorted(cache_path.parent.glob(f"{cache_path.stem}*.json"), reverse=True)
        if fallback_candidates:
            cache_path = fallback_candidates[0]
        else:
            raise FileNotFoundError(f"未在 {cache_path} 找到可用于 repair-only 的缓存文件")
    try:
        return json.loads(cache_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise FileNotFoundError(f"repair-only 缓存文件无效：{cache_path}") from exc


def log_runtime_dependency_status(disable_playwright: bool, report_bundles: Sequence[str], pdf_engine: str) -> None:
    if not disable_playwright:
        try:
            import playwright  # noqa: F401
        except Exception:
            LOGGER.warning("Playwright 不可用，外部热点与竞对扩展采集可能失败。")
    if report_bundles:
        try:
            import docx  # noqa: F401
        except Exception:
            LOGGER.warning("python-docx 未安装，Word 报告生成将失败。")
    if pdf_engine != "none":
        has_word_route = bool(shutil.which("powershell") or shutil.which("pwsh"))
        has_office_route = bool(shutil.which("soffice") or shutil.which("libreoffice"))
        if not has_word_route and not has_office_route:
            LOGGER.warning("未检测到 Word COM 或 LibreOffice，PDF 导出可能失败。")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="政府科研政策抓取与分类分析 Agent")
    parser.add_argument(
        "--config",
        type=Path,
        default=Path("config/sources.json"),
        help="机构源配置文件（JSON）",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("outputs"),
        help="报告输出目录",
    )
    parser.add_argument(
        "--as-of",
        type=str,
        default=None,
        help="统计基准日期（YYYY-MM-DD），默认当前日期（Asia/Shanghai）",
    )
    parser.add_argument(
        "--window-start",
        type=str,
        default=None,
        help="显式指定北京时间窗口开始，格式 YYYY-MM-DD HH:MM:SS",
    )
    parser.add_argument(
        "--window-end",
        type=str,
        default=None,
        help="显式指定北京时间窗口结束，格式 YYYY-MM-DD HH:MM:SS",
    )
    parser.add_argument(
        "--max-list-pages-per-source",
        type=int,
        default=8,
        help="每个机构最多抓取多少个列表页（含seed）",
    )
    parser.add_argument(
        "--max-articles-per-source",
        type=int,
        default=80,
        help="每个机构最多抓取多少篇正文页",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=15,
        help="HTTP请求超时（秒）",
    )
    parser.add_argument(
        "--parallel-workers",
        type=int,
        default=8,
        help="来源抓取并行 worker 数；默认 8，0 表示按 CPU 与来源数量自动取值，1 表示关闭并行",
    )
    parser.add_argument(
        "--no-topic-filter",
        action="store_true",
        help="关闭主题过滤（默认只保留服务器/AI/云计算/通信/存储/散热/芯片/集成电路相关）",
    )
    parser.add_argument(
        "--include-unknown-date",
        action="store_true",
        help="保留无法提取发布日期的条目（默认剔除）",
    )
    parser.add_argument(
        "--disable-playwright",
        action="store_true",
        help="关闭Playwright扩展采集（热点资讯/竞对进展）",
    )
    parser.add_argument(
        "--playwright-max-results",
        type=int,
        default=5,
        help="每个Playwright检索查询最多保留多少条结果",
    )
    parser.add_argument(
        "--disable-playwright-repair",
        action="store_true",
        help="保留 Playwright/公众号采集，但关闭失败链接的 Playwright 兜底修复，避免慢站点拖住导出",
    )
    parser.add_argument(
        "--disable-llm-review",
        action="store_true",
        help="关闭大模型审核，仅使用规则检查和筛选",
    )
    parser.add_argument(
        "--llm-required",
        action="store_true",
        help="要求必须启用大模型审核，若缺少 OPENAI_API_KEY 则直接失败",
    )
    parser.add_argument(
        "--llm-optional",
        action="store_true",
        help="大模型审核可选，缺少 OPENAI_API_KEY 时自动回退规则筛选",
    )
    parser.add_argument(
        "--llm-model",
        type=str,
        default=os.getenv("OPENAI_MODEL", "gpt-5.2"),
        help="大模型审核使用的模型名称",
    )
    parser.add_argument(
        "--llm-api-base",
        type=str,
        default=os.getenv("OPENAI_BASE_URL", "https://api.openai.com/v1"),
        help="大模型API地址，默认读取 OPENAI_BASE_URL 或 OpenAI 官方地址",
    )
    parser.add_argument(
        "--llm-batch-size",
        type=int,
        default=10,
        help="每次送入大模型审核的批大小",
    )
    parser.add_argument(
        "--report-bundles",
        type=str,
        default="summary",
        help="保留兼容参数；当前固定只输出 summary 简报",
    )
    parser.add_argument(
        "--cookie-dir",
        type=Path,
        default=None,
        help="Playwright 复用的 cookie/storage_state 目录",
    )
    parser.add_argument(
        "--wechat-login",
        action="store_true",
        help="打开微信公众平台登录页，扫码后保存 storage_state 到 --cookie-dir",
    )
    parser.add_argument(
        "--wechat-check",
        action="store_true",
        help="无头检查微信公众号登录态是否可获取后台 token",
    )
    parser.add_argument(
        "--enable-wechat-search",
        action="store_true",
        help="启用微信公众号后台历史文章搜索采集",
    )
    parser.add_argument(
        "--wechat-config",
        type=Path,
        default=DEFAULT_WECHAT_CONFIG,
        help="微信公众号账号与关键词配置文件",
    )
    parser.add_argument(
        "--manual-summary-json",
        type=Path,
        default=None,
        help="Codex 人工总结结果 JSON，用于回写 1-2 句话要点与摘要内容",
    )
    parser.add_argument(
        "--strict-report-narratives",
        action="store_true",
        help="仅保留已有人工/模型摘要的记录；默认会在缺少外部 API 时自动回填兜底摘要，避免导出空简报",
    )
    parser.add_argument(
        "--site-strategy-config",
        type=Path,
        default=DEFAULT_SITE_STRATEGY_CONFIG,
        help="站点专用抓取策略配置文件",
    )
    parser.add_argument(
        "--pdf-engine",
        type=str,
        default="auto",
        choices=["auto", "word", "libreoffice", "none"],
        help="PDF 导出引擎",
    )
    parser.add_argument(
        "--repair-only",
        action="store_true",
        help="仅对最近一次导出的失败记录执行修复并重导出",
    )
    parser.add_argument(
        "--competitor-alias-config",
        type=Path,
        default=DEFAULT_COMPETITOR_ALIAS_CONFIG,
        help="竞争对手别名配置文件",
    )
    parser.add_argument(
        "--query-template-config",
        type=Path,
        default=DEFAULT_QUERY_TEMPLATE_CONFIG,
        help="竞对检索查询模板配置文件",
    )
    parser.add_argument(
        "--report-options-config",
        type=Path,
        default=DEFAULT_REPORT_OPTIONS_CONFIG,
        help="报告标题与模板配置文件",
    )
    parser.add_argument("--verbose", action="store_true", help="输出调试日志")
    return parser.parse_args()


def resolve_as_of(as_of_str: str | None) -> date:
    if not as_of_str:
        return datetime.now(LOCAL_TZ).date()
    return datetime.strptime(as_of_str, "%Y-%m-%d").date()


def main() -> int:
    args = parse_args()
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
    )

    if not args.config.exists():
        raise FileNotFoundError(f"未找到配置文件：{args.config}")

    global COMPETITOR_ALIASES, COMPETITOR_SCOPE_QUERIES
    COMPETITOR_ALIASES = load_competitor_aliases(args.competitor_alias_config)
    COMPETITOR_SCOPE_QUERIES = enrich_query_templates(load_query_templates(args.query_template_config))

    report_bundles = expand_report_bundles(args.report_bundles)
    report_options = load_report_options(args.report_options_config)
    site_strategies = load_site_strategies(args.site_strategy_config)
    cookie_dir = args.cookie_dir if args.cookie_dir else None
    if (args.wechat_login or args.wechat_check) and not cookie_dir:
        raise RuntimeError("执行 --wechat-login 或 --wechat-check 时必须同时提供 --cookie-dir。")
    if args.enable_wechat_search and not cookie_dir:
        raise RuntimeError("启用公众号搜索时必须同时提供 --cookie-dir。")
    if args.wechat_check:
        if check_wechat_login_state(cookie_dir):
            print("WECHAT_TOKEN_AVAILABLE")
            return 0
        print("WECHAT_TOKEN_UNAVAILABLE")
        return 1
    if args.wechat_login:
        saved_state = run_wechat_login(cookie_dir)
        print(safe_console_text(f"WECHAT_STORAGE_STATE: {saved_state}"))
        return 0
    wechat_accounts = load_wechat_accounts(args.wechat_config if args.enable_wechat_search else None)
    if args.enable_wechat_search:
        storage_state_path = cookie_dir / "storage_state.json" if cookie_dir else None
        if not storage_state_path or not storage_state_path.exists():
            raise RuntimeError("启用微信公众号搜索前，请先执行 --wechat-login --cookie-dir <目录> 完成扫码登录。")
    log_runtime_dependency_status(args.disable_playwright, report_bundles, args.pdf_engine)
    disable_failure_repair = args.disable_playwright or args.disable_playwright_repair

    llm_mode = "disabled" if args.disable_llm_review else "required" if args.llm_required else "optional"
    api_key = None if llm_mode == "disabled" else os.getenv("OPENAI_API_KEY")
    if llm_mode == "required" and not api_key:
        raise RuntimeError("已启用 --llm-required，但未检测到 OPENAI_API_KEY。")
    if llm_mode == "optional" and not api_key:
        LOGGER.warning("未检测到 OPENAI_API_KEY，当前回退为规则筛选，未实际调用大模型。")

    report_start, report_end, report_date = resolve_report_window(
        args.as_of,
        args.window_start,
        args.window_end,
    )
    as_of = report_end.date()
    sources = load_sources(args.config)
    previous_repaired_failures: list[CrawlFailure] = []
    optimization_notes: list[str] = []
    raw_failures: list[CrawlFailure] = []
    collection_failures: list[CrawlFailure] = []
    external_enrich_failures: list[CrawlFailure] = []
    case_enrich_failures: list[CrawlFailure] = []
    narrative_failures: list[CrawlFailure] = []

    if args.repair_only:
        payload = load_latest_payload(args.output_dir)
        report_start, report_end, report_date = resolve_report_window(
            args.as_of or payload.get("as_of"),
            args.window_start,
            args.window_end,
        )
        as_of = report_end.date()
        reviewed_policy_items = [policy_item_from_dict(item) for item in payload.get("policy_items", [])]
        reviewed_external_records = [external_record_from_dict(item) for item in payload.get("external_records", [])]
        reviewed_case_records = [external_record_from_dict(item) for item in payload.get("case_records", [])]
        reviewed_policy_items, rerouted_case_records = reroute_case_like_policy_items(reviewed_policy_items)
        reviewed_policy_items = filter_items(
            reviewed_policy_items,
            as_of=report_end.date(),
            topic_filter=not args.no_topic_filter,
            require_publish_date=not args.include_unknown_date,
        )
        reviewed_policy_items = review_policy_items(
            reviewed_policy_items,
            api_key=api_key,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, args.llm_batch_size),
        )
        reviewed_case_records = dedupe_external_records(reviewed_case_records + rerouted_case_records)
        all_items = reviewed_policy_items[:]
        source_run_stats_snapshot = {
            name: SourceRunStat(**stat)
            for name, stat in dict(payload.get("source_run_stats", {})).items()
            if isinstance(stat, dict)
        }
        raw_failures = [failure_from_dict(item) for item in payload.get("failures", [])]
        repaired_failures = (
            repair_failures_with_playwright(
                raw_failures,
                max_results_per_query=max(1, args.playwright_max_results),
                cookie_dir=cookie_dir,
            )
            if not disable_failure_repair
            else mark_failures_without_repair(
                raw_failures,
                detail="本次运行已关闭 Playwright 失败修复，直接沿用历史失败记录。",
                strategy="未执行（本次关闭 Playwright 失败修复）",
            )
        )
        stats = Counter(payload.get("stats", {}))
        site_strategies_snapshot = site_strategies
        query_templates_snapshot = COMPETITOR_SCOPE_QUERIES
    else:
        (
            site_strategies,
            COMPETITOR_SCOPE_QUERIES,
            previous_repaired_failures,
            optimization_notes,
        ) = apply_previous_failure_optimizations(
            output_dir=args.output_dir,
            site_strategies=site_strategies,
            query_templates=COMPETITOR_SCOPE_QUERIES,
            max_results_per_query=max(1, args.playwright_max_results),
            cookie_dir=cookie_dir,
            allow_playwright_repair=not disable_failure_repair,
        )
        all_items, external_records, case_records, collection_failures, stats, source_run_stats_snapshot = collect_pipeline_inputs(
            sources=sources,
            site_strategies=site_strategies,
            parallel_workers=args.parallel_workers,
            max_list_pages_per_source=max(1, args.max_list_pages_per_source),
            max_articles_per_source=max(1, args.max_articles_per_source),
            timeout_sec=max(3, args.timeout),
            cookie_dir=cookie_dir,
            disable_playwright=args.disable_playwright,
            max_results_per_query=max(1, args.playwright_max_results),
            report_start=report_start,
            report_end=report_end,
            wechat_accounts=wechat_accounts,
            output_dir=args.output_dir,
        )
        if args.enable_wechat_search and any(failure.stage == "wechat_launch" for failure in collection_failures):
            raise RuntimeError("微信公众号登录态已失效，请重新执行 --wechat-login --cookie-dir <目录> 扫码登录后再重跑。")
        all_items, rerouted_case_records = reroute_case_like_policy_items(all_items)
        case_records = dedupe_external_records(case_records + rerouted_case_records)
        filtered_items = filter_items(
            all_items,
            as_of=report_end.date(),
            topic_filter=not args.no_topic_filter,
            require_publish_date=not args.include_unknown_date,
        )
        reviewed_policy_items = review_policy_items(
            filtered_items,
            api_key=api_key,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, args.llm_batch_size),
        )

        reviewed_external_records = review_external_records(
            external_records,
            api_key=api_key,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, args.llm_batch_size),
        )
        reviewed_external_records, external_enrich_failures = hydrate_external_records_for_report(
            reviewed_external_records,
            cookie_dir=cookie_dir,
            allow_playwright=not args.disable_playwright,
        )
        reviewed_policy_items = generate_policy_report_narratives(
            reviewed_policy_items,
            api_key=None,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, min(args.llm_batch_size, 6)),
        )
        reviewed_external_records = generate_external_report_narratives(
            reviewed_external_records,
            api_key=None,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, min(args.llm_batch_size, 6)),
        )
        reviewed_case_records = review_external_records(
            case_records,
            api_key=api_key,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, args.llm_batch_size),
        )
        reviewed_case_records, case_enrich_failures = hydrate_external_records_for_report(
            reviewed_case_records,
            cookie_dir=cookie_dir,
            allow_playwright=not args.disable_playwright,
        )
        reviewed_case_records = generate_external_report_narratives(
            reviewed_case_records,
            api_key=None,
            api_base=args.llm_api_base,
            model=args.llm_model,
            batch_size=max(1, min(args.llm_batch_size, 6)),
        )
        narrative_failures = collect_missing_report_narrative_failures(
            reviewed_policy_items,
            reviewed_external_records,
            reviewed_case_records,
            start=report_start,
            end=report_end,
        )

        all_failures = collection_failures + external_enrich_failures + case_enrich_failures + narrative_failures
        repaired_failures = (
            repair_failures_with_playwright(
                all_failures,
                max_results_per_query=max(1, args.playwright_max_results),
                cookie_dir=cookie_dir,
            )
            if not disable_failure_repair
            else mark_failures_without_repair(
                all_failures,
                detail="本次运行已关闭 Playwright 失败修复，失败记录仅保留原始错误与规则级分析。",
                strategy="未执行（本次关闭 Playwright 失败修复）",
            )
        )
        site_strategies_snapshot = site_strategies
        query_templates_snapshot = COMPETITOR_SCOPE_QUERIES

    effective_manual_summary_path = resolve_effective_manual_summary_path(args.output_dir, as_of, args.manual_summary_json)
    manual_summary_present = effective_manual_summary_path.exists()

    narrative_failures = finalize_report_narratives(
        policy_items=reviewed_policy_items,
        external_records=reviewed_external_records,
        case_records=reviewed_case_records,
        start=report_start,
        end=report_end,
        manual_summary_path=effective_manual_summary_path,
        strict_report_narratives=args.strict_report_narratives,
    )
    if args.repair_only:
        base_failures = [
            failure
            for failure in raw_failures
            if failure.stage not in {"policy_report_narrative", "external_report_narrative"}
        ]
        all_failures = base_failures + narrative_failures
        repaired_failures = (
            repair_failures_with_playwright(
                all_failures,
                max_results_per_query=max(1, args.playwright_max_results),
                cookie_dir=cookie_dir,
            )
            if not disable_failure_repair
            else mark_failures_without_repair(
                all_failures,
                detail="本次运行已关闭 Playwright 失败修复，直接沿用历史失败记录。",
                strategy="未执行（本次关闭 Playwright 失败修复）",
            )
        )
    else:
        all_failures = collection_failures + external_enrich_failures + case_enrich_failures + narrative_failures
        repaired_failures = (
            repair_failures_with_playwright(
                all_failures,
                max_results_per_query=max(1, args.playwright_max_results),
                cookie_dir=cookie_dir,
            )
            if not disable_failure_repair
            else mark_failures_without_repair(
                all_failures,
                detail="本次运行已关闭 Playwright 失败修复，失败记录仅保留原始错误与规则级分析。",
                strategy="未执行（本次关闭 Playwright 失败修复）",
            )
        )

    cache_path, crawl_records_excel_path, generated_period_pdfs, generated_sources_pdf = save_outputs(
        policy_items=reviewed_policy_items,
        all_policy_items=all_items,
        external_records=reviewed_external_records,
        case_records=reviewed_case_records,
        failures=repaired_failures,
        as_of=as_of,
        stats=stats,
        output_dir=args.output_dir,
        sources=sources,
        report_bundles=report_bundles,
        report_options=report_options,
        site_strategies=site_strategies_snapshot,
        query_templates=query_templates_snapshot,
        optimization_notes=optimization_notes,
        previous_repaired_failures=previous_repaired_failures,
        source_run_stats=source_run_stats_snapshot,
        pdf_engine=args.pdf_engine,
        wechat_accounts=wechat_accounts,
        report_start=report_start,
        report_end=report_end,
        manual_summary_path=effective_manual_summary_path,
    )

    LOGGER.info(
        "完成：有效政策 %d 条，热点资讯 %d 条，案例信息 %d 条，失败记录 %d 条，简报 PDF %d 份，来源关键词 PDF %s，爬取记录和总结 1 份，输出目录 %s",
        len(reviewed_policy_items),
        len(reviewed_external_records),
        len(reviewed_case_records),
        len(repaired_failures),
        len(generated_period_pdfs),
        "已生成" if generated_sources_pdf else "未生成",
        args.output_dir,
    )
    print(safe_console_text(f"CRAWL_RECORD_EXCEL: {crawl_records_excel_path}"))
    print(safe_console_text(f"FAILED_EXCEL: {crawl_records_excel_path}"))
    for label, pdf_path in generated_period_pdfs.items():
        print(safe_console_text(f"REPORT_PDF_{label}: {pdf_path}"))
    if generated_sources_pdf:
        print(safe_console_text(f"SOURCE_KEYWORDS_PDF: {generated_sources_pdf}"))
    if not manual_summary_present:
        print(safe_console_text(f"CODEX_MANUAL_SUMMARY_REQUIRED: {effective_manual_summary_path}"))
        LOGGER.debug("内部修复缓存：%s", cache_path)
        return 2
    LOGGER.debug("内部修复缓存：%s", cache_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
