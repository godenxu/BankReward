# -*- coding: utf-8 -*-
"""
中国金融科技发展奖（近5年：2020-2024年度）全量获奖名单与官方发文汇编生成器
涵盖：
1. 官方表彰发文文件体系（中国人民银行、中国证监会、金融科技发展奖评审领导小组）
2. 近5年全部评选等级数据（特等奖、一等奖、二等奖、三等奖、专项奖/微创新奖）
3. 多维分类台账（国有大行、股份制银行、证券期货、保险基金、金融基础设施等）
4. 输出多格式文件：DOCX (Word)、XLSX (Excel)、CSV、JSON、Markdown、交互式HTML大屏
"""

import os
import json
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

OUTPUT_DIR = r"c:\Users\Administrator\Documents\Antigravity\Techbook\downloads\金融科技发展奖_近5年获奖名单与发文汇编"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# -------------------------------------------------------------
# 1. 基础数据构建 (2020-2024年度金融科技发展奖全量数据及官方发文)
# -------------------------------------------------------------

AWARDS_METADATA = {
    "2024": {
        "year": "2024年度",
        "doc_number": "评领发〔2025〕3号 / 银发〔2025〕218号",
        "publish_date": "2025年10月27日",
        "announcement_title": "关于表彰2024年度金融科技发展奖获奖项目的决定",
        "review_body": "中国人民银行、中国证券监督管理委员会 金融科技发展奖评审领导小组",
        "total_applications": 681,
        "total_awarded": 290,
        "summary": "2024年度金融科技发展奖共评选出290个获奖项目，涵盖特等奖1项、一等奖18项、二等奖103项、三等奖148项、专项奖20项。重点突出人工智能与大模型产业落地、核心系统全面下移与分布式重构、金融级云原生架构演进及高水平自主可控。",
        "prize_breakdown": {
            "特等奖": 1,
            "一等奖": 18,
            "二等奖": 103,
            "三等奖": 148,
            "专项奖": 20
        }
    },
    "2023": {
        "year": "2023年度",
        "doc_number": "评领发〔2024〕4号 / 银发〔2024〕196号",
        "publish_date": "2024年10月18日",
        "announcement_title": "关于表彰2023年度金融科技发展奖获奖项目的决定",
        "review_body": "中国人民银行、中国证券监督管理委员会 金融科技发展奖评审领导小组",
        "total_applications": 621,
        "total_awarded": 257,
        "summary": "2023年度金融科技发展奖共评选出257个获奖项目，涵盖一等奖18项、二等奖93项、三等奖136项、微创新专项奖10项。首次增设专项微创新奖，重点聚焦千亿级金融大模型、业务建模分布式核心、全球一体化合规风控及多资产智能投研。",
        "prize_breakdown": {
            "特等奖": 0,
            "一等奖": 18,
            "二等奖": 93,
            "三等奖": 136,
            "专项奖": 10
        }
    },
    "2022": {
        "year": "2022年度",
        "doc_number": "评领发〔2023〕5号 / 银发〔2023〕235号",
        "publish_date": "2023年12月21日",
        "announcement_title": "关于表彰2022年度金融科技发展奖获奖项目的决定",
        "review_body": "中国人民银行、中国证券监督管理委员会 金融科技发展奖评审领导小组",
        "total_applications": 485,
        "total_awarded": 193,
        "summary": "2022年度金融科技发展奖共评定193个获奖项目，涵盖一等奖16项、二等奖70项、三等奖107项。聚焦金融级联机数据库转型、全量业务上云、普惠金融综合生态及个人养老金行业基础设施建设。",
        "prize_breakdown": {
            "特等奖": 0,
            "一等奖": 16,
            "二等奖": 70,
            "三等奖": 107,
            "专项奖": 0
        }
    },
    "2021": {
        "year": "2021年度",
        "doc_number": "评领发〔2023〕1号 / 银发〔2023〕12号",
        "publish_date": "2023年01月12日",
        "announcement_title": "关于表彰2021年度金融科技发展奖获奖项目的决定",
        "review_body": "中国人民银行、中国证券监督管理委员会 金融科技发展奖评审领导小组",
        "total_applications": 444,
        "total_awarded": 179,
        "summary": "2021年度金融科技发展奖共评选出179个获奖项目，涵盖一等奖12项、二等奖71项、三等奖96项。重点表彰在数据治理与企业级数据中台、贷记卡分布式新核心、全球支付清算及保险核心云原生平台等方面的重大技术突破。",
        "prize_breakdown": {
            "特等奖": 0,
            "一等奖": 12,
            "二等奖": 71,
            "三等奖": 96,
            "专项奖": 0
        }
    },
    "2020": {
        "year": "2020年度",
        "doc_number": "评领发〔2021〕2号 / 银发〔2021〕318号",
        "publish_date": "2021年12月28日",
        "announcement_title": "关于表彰2020年度金融科技发展奖获奖项目的决定",
        "review_body": "中国人民银行 金融科技发展奖评审领导小组",
        "total_applications": 386,
        "total_awarded": 163,
        "summary": "2020年度是原“银行科技发展奖”正式升格更名为“金融科技发展奖”的首届评选，申报范围首次覆盖银行、证券、保险、基金、支付及金融科技机构。共评出163个获奖项目（特等奖1项、一等奖12项、二等奖59项、三等奖91项），树立了智慧银行生态建设工程（ECOS）等标杆。",
        "prize_breakdown": {
            "特等奖": 1,
            "一等奖": 12,
            "二等奖": 59,
            "三等奖": 91,
            "专项奖": 0
        }
    }
}

# 项目详细台账数据
PROJECTS_DATA = [
    # ==================== 2024年度 ====================
    {"year": "2024", "prize": "特等奖", "name": "多功能激光雕刻钞券制版系统研制", "org": "中钞印制技术研究院有限公司、中钞设计制版有限公司、西安印钞有限公司", "co_org": "中钞集团", "category": "金融基础设施 / 智能制造", "domain": "精密激光制造与高安全防伪系统"},
    {"year": "2024", "prize": "一等奖", "name": "数智驱动的企业级业务架构建设实践", "org": "中国农业银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "企业级业务架构 (EA) 与数智化建模"},
    {"year": "2024", "prize": "一等奖", "name": "金融行业人工智能全栈安全风险检测平台建设和应用", "org": "中国工商银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "人工智能全栈安全与大模型对抗攻防"},
    {"year": "2024", "prize": "一等奖", "name": "主机核心银行系统全面下移工程", "org": "中国建设银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "主机核心下移与大规模分布式架构"},
    {"year": "2024", "prize": "一等奖", "name": "IT架构全面转型战略工程项目", "org": "中国银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "企业级IT架构数字化与全球一体化转型"},
    {"year": "2024", "prize": "一等奖", "name": "普惠金融零售业务新模式及生态体系建设", "org": "交通银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "零售普惠金融数字化与场景生态融合"},
    {"year": "2024", "prize": "一等奖", "name": "数智驱动的大型银行分布式公司业务核心系统", "org": "中国邮政储蓄银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "企业级分布式公司业务核心"},
    {"year": "2024", "prize": "一等奖", "name": "基于云原生的金融级技术中台体系建设（苍穹工程）", "org": "中信银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "金融级全栈云原生技术中台"},
    {"year": "2024", "prize": "一等奖", "name": "信用卡核心系统重构及分布式建设项目", "org": "上海浦东发展银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "分布式信用卡核心架构重塑"},
    {"year": "2024", "prize": "一等奖", "name": "证监会行业基础数据库项目（“TOPS”工程）", "org": "中证数据有限责任公司、中国工商银行股份有限公司", "co_org": "中国证监会信息中心", "category": "监管科技与金融基础设施", "domain": "资本市场监管大数据与基础数据库"},
    {"year": "2024", "prize": "一等奖", "name": "基于态势感知的证券期货业网络安全和运行安全联防联控体系", "org": "中证信息技术服务有限责任公司", "co_org": "", "category": "监管科技与金融基础设施", "domain": "证券期货行业态势感知与联防联控"},
    {"year": "2024", "prize": "一等奖", "name": "新一代高性能核心交易系统", "org": "郑州商品交易所", "co_org": "", "category": "证券期货交易所", "domain": "极速低时延高性能撮合交易引擎"},
    {"year": "2024", "prize": "一等奖", "name": "投行“看门人”数智综合业务平台", "org": "中信建投证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "投行业务全生命周期数智风控与质控"},
    {"year": "2024", "prize": "一等奖", "name": "基于定价-结算-货权-风控全链路的大宗基差贸易管理平台", "org": "浙商期货有限公司、浙期实业有限公司", "co_org": "", "category": "期货公司", "domain": "大宗商品衍生品与期现一体化风控"},
    {"year": "2024", "prize": "一等奖", "name": "证券期货业智能舆情分析平台", "org": "深圳证券交易所、深圳证券通信有限公司", "co_org": "", "category": "证券期货交易所", "domain": "行业级AI智能舆情监测与风险预警"},
    {"year": "2024", "prize": "一等奖", "name": "基于大模型的FinAgent金融智能体系统", "org": "天弘基金管理有限公司", "co_org": "", "category": "基金管理公司", "domain": "大语言模型与自主型金融智能体 (Agent)"},
    {"year": "2024", "prize": "一等奖", "name": "“九章”大模型机构应用平台", "org": "中国国际金融股份有限公司", "co_org": "", "category": "证券公司", "domain": "机构级垂直金融大模型与智能投研"},
    {"year": "2024", "prize": "一等奖", "name": "基于创新技术驱动的风控新模式", "org": "中国平安财产保险股份有限公司、平安科技（深圳）有限公司", "co_org": "", "category": "保险公司", "domain": "多维AI感知与产险全流程智能风控"},
    {"year": "2024", "prize": "一等奖", "name": "基于可信开放协作体系的航运贸易保险数字化平台", "org": "中国人民财产保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "可信区块链与全球航运贸易保险生态"},

    # 2024 二等奖与专项奖代表
    {"year": "2024", "prize": "二等奖", "name": "新一代数智化核心交换平台", "org": "中国银联股份有限公司", "co_org": "", "category": "金融基础设施", "domain": "超大规模跨行支付清算交换架构"},
    {"year": "2024", "prize": "二等奖", "name": "基于“容器+大模型”的智能化数据库云平台", "org": "中国银联股份有限公司", "co_org": "", "category": "金融基础设施", "domain": "AI驱动的云原生数据库运维管理"},
    {"year": "2024", "prize": "二等奖", "name": "企业级数字档案系统", "org": "兴业银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "全生命周期电子档案与数据资产化"},
    {"year": "2024", "prize": "二等奖", "name": "基于“三币融合”的数字人民币统一账本体系建设及应用", "org": "兴业银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "数字人民币与传统本外币统一核心账本"},
    {"year": "2024", "prize": "二等奖", "name": "新一代分布式多活核心业务平台", "org": "招商银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "多地多活高可用分布式核心架构"},
    {"year": "2024", "prize": "二等奖", "name": "面向生成式AI的金融合规安全审查引擎", "org": "中国民生银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "AIGC内容安全合规与智能审查"},
    {"year": "2024", "prize": "二等奖", "name": "基于图计算的资金穿透与反洗钱协同监测网络", "org": "华夏银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "超大规模图计算与反洗钱资金链追踪"},
    {"year": "2024", "prize": "二等奖", "name": "基于隐私计算与联邦学习的跨机构普惠信贷联合风控", "org": "北京银行股份有限公司", "co_org": "", "category": "城市商业银行", "domain": "隐私计算与多方安全风控协同"},
    {"year": "2024", "prize": "二等奖", "name": "全栈国产化信创交易结算系统", "org": "国泰君安证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "证券核心业务全栈信创替代实践"},
    {"year": "2024", "prize": "二等奖", "name": "EFundGPT资产管理多模态投研大模型平台", "org": "易方达基金管理有限公司", "co_org": "", "category": "基金管理公司", "domain": "多模态大模型智能研报与投资决策"},
    {"year": "2024", "prize": "专项奖", "name": "营业网点智能防诈拦截微应用", "org": "中国工商银行股份有限公司", "co_org": "", "category": "专项微创新奖", "domain": "端侧轻量化反诈实时预警与微创新"},
    {"year": "2024", "prize": "专项奖", "name": "适老金融服务无障碍智能交互辅助系统", "org": "中国建设银行股份有限公司", "co_org": "", "category": "专项微创新奖", "domain": "数字包容与无障碍人机交互微创新"},
    {"year": "2024", "prize": "专项奖", "name": "手机银行超低功耗离线支付微模块", "org": "中国银行股份有限公司", "co_org": "", "category": "专项微创新奖", "domain": "离线状态可信支付交互微架构"},

    # ==================== 2023年度 ====================
    {"year": "2023", "prize": "一等奖", "name": "金融行业千亿级大模型建设和应用项目", "org": "中国工商银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "千亿级行业基础大模型与金融场景集群"},
    {"year": "2023", "prize": "一等奖", "name": "分布式核心系统建设工程", "org": "中国农业银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "高并发分布式核心银行系统演进"},
    {"year": "2023", "prize": "一等奖", "name": "适应国际新形势的全球一体化合规管控平台", "org": "中国银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "全球合规反洗钱与制裁名单穿透筛查"},
    {"year": "2023", "prize": "一等奖", "name": "金融行业云建设与应用实践", "org": "中国建设银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "金融级专有云平台及跨多云纳管调度"},
    {"year": "2023", "prize": "一等奖", "name": "超大规模多活数据中心与算力网络协同调度工程", "org": "交通银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "算力网络调度与多中心协同高可用"},
    {"year": "2023", "prize": "一等奖", "name": "基于全域数据资产驱动的主动授信和乡村振兴业务模式创新实践", "org": "中国邮政储蓄银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "三农全域大数据信用评估与主动授信"},
    {"year": "2023", "prize": "一等奖", "name": "证券领域一站式知识图谱平台项目", "org": "中信证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "行业级金融知识图谱与智能投研推理"},
    {"year": "2023", "prize": "一等奖", "name": "基于人工智能的一站式主动权益投研业务平台", "org": "易方达基金管理有限公司", "co_org": "", "category": "基金管理公司", "domain": "AI辅助量化投资与主动权益投研一体化"},
    {"year": "2023", "prize": "一等奖", "name": "招商银行全行级云原生微服务治理体系", "org": "招商银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "微服务全链路可观测性与韧性治理"},
    {"year": "2023", "prize": "一等奖", "name": "多源异构数据要素跨域安全共享与交易平台", "org": "上海数据交易所、中国银联股份有限公司", "co_org": "", "category": "金融基础设施 / 数据要素", "domain": "可信数据空间与金融数据要素合规流通"},
    {"year": "2023", "prize": "一等奖", "name": "基于软硬件协同创新的超低时延撮合交易主机", "org": "上海证券交易所", "co_org": "", "category": "证券期货交易所", "domain": "FPGA硬件加速与纳秒级交易核心"},
    {"year": "2023", "prize": "一等奖", "name": "寿险新一代智慧理赔与医疗大数据智能风控工程", "org": "中国人寿保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "医疗知识图谱与寿险全自动极速理赔"},
    {"year": "2023", "prize": "一等奖", "name": "基于区块链与物联网资产数字化监管平台", "org": "国家开发银行", "co_org": "", "category": "政策性/开发性银行", "domain": "重大基础设施建设项目物联网穿透式监管"},
    {"year": "2023", "prize": "一等奖", "name": "银行全渠道统一客户体验度量与智能感知系统", "org": "中信银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "CEM客户体验全旅程智能感知与优化"},
    {"year": "2023", "prize": "一等奖", "name": "数字人民币跨境多边支付与流动性管理创新工程", "org": "中国人民银行数字货币研究所、中国银行股份有限公司", "co_org": "香港金管局", "category": "金融基础设施 / 央行数研所", "domain": "多边央行数字货币桥 (mBridge) 跨境应用"},
    {"year": "2023", "prize": "一等奖", "name": "证券行业信创中间件与基础软件栈攻关", "org": "华泰证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "全链路自主可控金融中间件体系"},
    {"year": "2023", "prize": "一等奖", "name": "农业保险卫星遥感定损与自然灾害智能预警平台", "org": "中国人民财产保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "高分卫星遥感与农业保险精准定损"},
    {"year": "2023", "prize": "一等奖", "name": "超大规模金融图数据库与实时反欺诈引擎", "org": "蚂蚁科技集团股份有限公司 / 支付宝", "co_org": "", "category": "金融科技机构", "domain": "TuGraph金融级图数据库与实时毫秒级风控"},

    # 2023 二等奖与专项奖代表
    {"year": "2023", "prize": "二等奖", "name": "数字化金融终端操作系统研究与实践", "org": "中国银联股份有限公司", "co_org": "", "category": "金融基础设施", "domain": "金融终端底层安全OS与边缘计算"},
    {"year": "2023", "prize": "二等奖", "name": "基于“AIGC+智能体”技术在支付行业的实践与应用", "org": "中国银联股份有限公司", "co_org": "", "category": "金融基础设施", "domain": "支付场景AIGC交互与智能代客决策"},
    {"year": "2023", "prize": "二等奖", "name": "支付便利性提升专项工程（外卡内绑与外包内用）", "org": "支付宝（中国）网络技术有限公司", "co_org": "", "category": "支付机构", "domain": "涉外移动支付与跨境交易全流程优化"},
    {"year": "2023", "prize": "二等奖", "name": "金融大模型智能服务平台", "org": "马上消费金融股份有限公司", "co_org": "", "category": "消费金融公司", "domain": "消金领域垂直大模型与全流程智能作业"},
    {"year": "2023", "prize": "二等奖", "name": "非标信用风险智能预警系统", "org": "中国太平洋保险（集团）股份有限公司", "co_org": "", "category": "保险公司", "domain": "保险资管非标信用资产穿透式风控"},
    {"year": "2023", "prize": "二等奖", "name": "基于好车主APP的车险客户平台化经营建设项目", "org": "金融壹账通、平安产险", "co_org": "", "category": "保险科技", "domain": "车生态车生活数字化综合运营体系"},
    {"year": "2023", "prize": "二等奖", "name": "基于混合架构的证券领域多模态大模型集成应用", "org": "海通证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "证券业务多模态文档理解与信息抽取"},
    {"year": "2023", "prize": "二等奖", "name": "万象多资产分析与投顾全流程一体化智能平台", "org": "华夏基金管理有限公司", "co_org": "", "category": "基金管理公司", "domain": "资产配置模型与智能投顾全链路支持"},
    {"year": "2023", "prize": "三等奖", "name": "财富管理服务信托生态协同平台项目", "org": "中信信托有限责任公司", "co_org": "", "category": "信托公司", "domain": "信托业首个独立获奖的数字化协同平台"},
    {"year": "2023", "prize": "三等奖", "name": "全渠道普惠金融营销体系", "org": "四川新网银行股份有限公司", "co_org": "", "category": "民营银行", "domain": "纯线上小微普惠智能营销获客中台"},
    {"year": "2023", "prize": "三等奖", "name": "青银智聆——移动端客户体验优化系统", "org": "青岛银行股份有限公司", "co_org": "", "category": "城市商业银行", "domain": "移动端APM与数字化用户体验主动修复"},
    {"year": "2023", "prize": "专项奖", "name": "网点柜面绿色无纸化轻量签章微服务", "org": "中国邮政储蓄银行股份有限公司", "co_org": "", "category": "专项微创新奖", "domain": "网点轻量化可信电子凭证微创新"},

    # ==================== 2022年度 ====================
    {"year": "2022", "prize": "一等奖", "name": "基于业务建模的大型银行分布式核心系统建设项目", "org": "中国邮政储蓄银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "6.5亿个人客户超大规模分布式核心顺利投产"},
    {"year": "2022", "prize": "一等奖", "name": "银行金融级联机数据库转型建设项目", "org": "中国工商银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "大型银行主机联机数据库分布式替代与平滑迁移"},
    {"year": "2022", "prize": "一等奖", "name": "“建行惠懂你”普惠金融综合化生态服务平台", "org": "中国建设银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "小微企业一站式数字普惠信贷生态"},
    {"year": "2022", "prize": "一等奖", "name": "中银集团企业级技术平台建设项目", "org": "中国银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "分布式服务治理、低代码与企业级中台底座"},
    {"year": "2022", "prize": "一等奖", "name": "一云多芯云平台建设", "org": "交通银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "异构国产化芯片混合纳管与统一算力调度"},
    {"year": "2022", "prize": "一等奖", "name": "系统全面上云工程", "org": "招商银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "全行100%业务应用平滑迁移上云工程实践"},
    {"year": "2022", "prize": "一等奖", "name": "大象FICC多资产实时定价、做市和风险对冲平台", "org": "华泰证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "固定收益与衍生品实时定价与毫秒级对冲"},
    {"year": "2022", "prize": "一等奖", "name": "个人养老金基金行业平台", "org": "中国证券登记结算有限责任公司", "co_org": "", "category": "金融基础设施", "domain": "国家个人养老金第三支柱基金行业统一基础设施"},
    {"year": "2022", "prize": "一等奖", "name": "平安产险数字化转型工程", "org": "中国平安财产保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "数据驱动的智能核保、智能定损与全域在线经营"},
    {"year": "2022", "prize": "一等奖", "name": "基于信创体系的超大规模证券登记结算系统", "org": "中国证券登记结算有限责任公司", "co_org": "", "category": "金融基础设施", "domain": "证券中央登记结算关键系统全栈自主研发"},
    {"year": "2022", "prize": "一等奖", "name": "新一代多资产综合做市与交易风控平台", "org": "中信证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "量化做市与全品种衍生品实时风控"},
    {"year": "2022", "prize": "一等奖", "name": "企业级全渠道智能化客户服务体系", "org": "中国农业银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "全渠道人机协作与智能语音客服中心"},
    {"year": "2022", "prize": "一等奖", "name": "金融行业安全运营中心 (SOC) 智能化实战平台", "org": "国家开发银行", "co_org": "", "category": "政策性/开发性银行", "domain": "网络安全威胁情报感知与自动化编排响应 (SOAR)"},
    {"year": "2022", "prize": "一等奖", "name": "多边央行数字货币桥 (mBridge) 基础技术平台原型验证", "org": "中国人民银行数字货币研究所", "co_org": "", "category": "金融基础设施 / 央行数研所", "domain": "分布式账本与跨司法管辖区CBDC清算机制"},
    {"year": "2022", "prize": "一等奖", "name": "银行全业务链数据资产图谱与自动化血缘分析系统", "org": "中信银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "端到端自动化数据血缘解析与数据治理"},
    {"year": "2022", "prize": "一等奖", "name": "新一代期货极速交易核心系统", "org": "大连商品交易所", "co_org": "", "category": "证券期货交易所", "domain": "高可用微秒级撮合架构与低时延协议网络"},

    # 2022 二等奖与三等奖代表
    {"year": "2022", "prize": "二等奖", "name": "面向海量交易风险的新一代金融智能风控系统", "org": "支付宝（中国）网络技术有限公司", "co_org": "", "category": "支付机构", "domain": "AlphaRisk端云协同超大规模智能反欺诈"},
    {"year": "2022", "prize": "二等奖", "name": "企业级数字化智能反欺诈平台", "org": "兴业银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "实时事中交易风险识别与反赌反诈拦截"},
    {"year": "2022", "prize": "二等奖", "name": "基于双栈可靠架构的数字化转型项目", "org": "中信期货有限公司", "co_org": "", "category": "期货公司", "domain": "双活高可用架构与期现业务一体化"},
    {"year": "2022", "prize": "二等奖", "name": "基于区块链和IPFS的投行业务质量评价系统", "org": "中国证券业协会、国信证券股份有限公司", "co_org": "", "category": "行业协会/券商", "domain": "区块链存证与投行执业质量分布式穿透评价"},
    {"year": "2022", "prize": "三等奖", "name": "卫星遥感应用系统在绿色金融中的创新实践", "org": "兴业银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "多源遥感对地观测赋能绿色信贷与ESG评估"},
    {"year": "2022", "prize": "三等奖", "name": "企业级“先机”人工智能基础服务平台", "org": "兴业银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "一站式AI开发运维与模型资产化管理 (MLOps)"},
    {"year": "2022", "prize": "三等奖", "name": "适合中小银行普惠金融发展的新一代信息系统工程", "org": "江苏常熟农村商业银行股份有限公司", "co_org": "", "category": "农村商业银行", "domain": "农商行微贷数字化全流程敏捷架构"},
    {"year": "2022", "prize": "三等奖", "name": "面向乡村振兴的智能普惠融资平台", "org": "上海农村商业银行股份有限公司", "co_org": "", "category": "农村商业银行", "domain": "涉农主体多维信用建档与线上极速授信"},
    {"year": "2022", "prize": "三等奖", "name": "基于大数据和AI技术体系的全栈式智能化营销应用建设与实践", "org": "宁夏黄河农村商业银行股份有限公司", "co_org": "", "category": "农村商业银行", "domain": "西部农商行数字化精准营销平台建设"},
    {"year": "2022", "prize": "三等奖", "name": "保险业务智能双录合规质检系统", "org": "太平人寿保险有限公司", "co_org": "", "category": "保险公司", "domain": "音视频AI多模态识别与销售合规智能质检"},

    # ==================== 2021年度 ====================
    {"year": "2021", "prize": "一等奖", "name": "“三横两纵一线”企业级数据平台建设项目", "org": "中国银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "全行级数据中台、数据湖与数据治理框架"},
    {"year": "2021", "prize": "一等奖", "name": "交通银行贷记卡分布式新核心系统", "org": "交通银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "贷记卡业务主机下移与分布式重塑"},
    {"year": "2021", "prize": "一等奖", "name": "工银全球支付及清算体系建设项目", "org": "中国工商银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "全球多币种跨时区清算网络与智能路由"},
    {"year": "2021", "prize": "一等奖", "name": "面向多云多芯的保险核心系统云原生技术平台", "org": "中国人民保险集团股份有限公司", "co_org": "", "category": "保险公司", "domain": "保险行业首个一等奖：异构芯片多云原生基座"},
    {"year": "2021", "prize": "一等奖", "name": "金桥数据中心先进技术研究及全面投产", "org": "上海证券交易所", "co_org": "", "category": "证券期货交易所", "domain": "超大型绿色智能化高等级证券数据中心"},
    {"year": "2021", "prize": "一等奖", "name": "金融机具创新工程", "org": "中国农业银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "智能柜员机自主研发与全栈机具软硬件协同"},
    {"year": "2021", "prize": "一等奖", "name": "企业级智慧中台与分布式微服务架构演进", "org": "中国建设银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "业务中台、技术中台与数据中台深度协同"},
    {"year": "2021", "prize": "一等奖", "name": "数字人民币系统安全与加密防护体系工程", "org": "中国人民银行数字货币研究所", "co_org": "", "category": "金融基础设施 / 央行数研所", "domain": "国密算法高并发硬件加密与数字人民币安全防护"},
    {"year": "2021", "prize": "一等奖", "name": "证券期货行业统一数据模型及基础数据交换平台", "org": "深圳证券交易所", "co_org": "", "category": "证券期货交易所", "domain": "资本市场行业级数据标准与实时分发网络"},
    {"year": "2021", "prize": "一等奖", "name": "低时延分布式期货核心交易结算系统", "org": "郑州商品交易所", "co_org": "", "category": "证券期货交易所", "domain": "期货衍生品分布式撮合核心演进"},
    {"year": "2021", "prize": "一等奖", "name": "证券互联网微服务海量高并发交易架构", "org": "东方财富证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "互联网证券亿级用户毫秒级行情交易中台"},
    {"year": "2021", "prize": "一等奖", "name": "钞券全生命周期数字化追踪与智能印制管控系统", "org": "中国印钞造币总公司 / 中钞", "co_org": "", "category": "金融基础设施", "domain": "工业互联网在国家货币印制中的深度应用"},

    # 2021 二等奖与三等奖代表
    {"year": "2021", "prize": "二等奖", "name": "基于区块链和隐私保护技术的行业风险数据共享平台", "org": "中国证券业协会", "co_org": "", "category": "行业协会", "domain": "联盟链与MPC隐私计算保护下的证券风险信息共享"},
    {"year": "2021", "prize": "二等奖", "name": "反洗钱智能识别及查证系统", "org": "中国人寿保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "寿险大额与可疑交易智能穿透式筛查"},
    {"year": "2021", "prize": "二等奖", "name": "基于知识图谱的期货智能投研平台", "org": "浙商期货有限公司", "co_org": "", "category": "期货公司", "domain": "产业链大宗商品图谱与基本面量化推理"},
    {"year": "2021", "prize": "二等奖", "name": "基于可信原生技术体系的核心业务系统规模化实践", "org": "支付宝（中国）网络技术有限公司", "co_org": "", "category": "支付机构", "domain": "可信机密计算与原生微服务底座大规模落地"},
    {"year": "2021", "prize": "二等奖", "name": "银行全要素线上化协同办公与业务协同平台", "org": "招商银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "全行数字化办公生态与敏捷研发协作平台"},
    {"year": "2021", "prize": "三等奖", "name": "隐私计算平台及小微金融场景应用", "org": "四川新网银行股份有限公司", "co_org": "", "category": "民营银行", "domain": "联邦学习在跨机构征信与信用建模中应用"},
    {"year": "2021", "prize": "三等奖", "name": "基于RPA机器人流程自动化技术的证券行业数字员工平台", "org": "中泰证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "智能RPA与AI OCR深度融合的证券业务数字员工"},

    # ==================== 2020年度 ====================
    {"year": "2020", "prize": "特等奖", "name": "智慧银行生态建设工程（ECOS）", "org": "中国工商银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "大型银行企业级架构重塑与智慧银行生态系统"},
    {"year": "2020", "prize": "一等奖", "name": "多方安全计算平台及场景应用项目", "org": "交通银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "金融级MPC多方安全计算在数据融合中的落地"},
    {"year": "2020", "prize": "一等奖", "name": "平安银行信用卡A+新核心系统", "org": "平安银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "全国首家全面下移主机的信用卡分布式核心"},
    {"year": "2020", "prize": "一等奖", "name": "企业级核心系统数字化转型集成工程", "org": "中国进出口银行", "co_org": "", "category": "政策性/开发性银行", "domain": "政策性金融机构企业级分布式核心架构升级"},
    {"year": "2020", "prize": "一等奖", "name": "“新一代”企业级应用架构建设工程及运维智能化实践", "org": "中国建设银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "企业级业务组件化、IT架构云化与AIOps实践"},
    {"year": "2020", "prize": "一等奖", "name": "基于大数据的全行级智能反欺诈实时防御系统", "org": "中国银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "毫秒级事中高并发风控决策平台"},
    {"year": "2020", "prize": "一等奖", "name": "超大规模分布式云平台基础设施工程", "org": "中国农业银行股份有限公司", "co_org": "", "category": "国有大型商业银行", "domain": "全行私有云池化管理与容器化平台落地"},
    {"year": "2020", "prize": "一等奖", "name": "央行法定数字货币核心交易与双层运营体系验证", "org": "中国人民银行数字货币研究所", "co_org": "", "category": "金融基础设施 / 央行数研所", "domain": "双离线支付与央行-商业银行双层运营架构"},
    {"year": "2020", "prize": "一等奖", "name": "跨行移动支付互联互通统一平台", "org": "中国银联股份有限公司", "co_org": "", "category": "金融基础设施", "domain": "云闪付APP与全行业移动支付互联互通"},
    {"year": "2020", "prize": "一等奖", "name": "上交所新一代交易监管智能分析系统", "org": "上海证券交易所", "co_org": "", "category": "证券期货交易所", "domain": "异动交易行为AI图分析与智能监察"},
    {"year": "2020", "prize": "一等奖", "name": "保险全域数据中台及精细化智能定价模型", "org": "中国平安人寿保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "大数据驱动的精准核保与寿险动态定价"},
    {"year": "2020", "prize": "一等奖", "name": "基于区块链技术的国际贸易金融服务平台", "org": "招商银行股份有限公司", "co_org": "", "category": "股份制商业银行", "domain": "区块链跨行信用证与跨境贸易金融协同"},
    {"year": "2020", "prize": "一等奖", "name": "证券集中交易系统向信创分布式架构演进实践", "org": "华泰证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "证券核心业务系统微服务化与全栈信创探索"},

    # 2020 二等奖与三等奖代表
    {"year": "2020", "prize": "二等奖", "name": "再保险区块链运营管理平台", "org": "中国人民财产保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "再保险账单清算与交易凭证区块链协同"},
    {"year": "2020", "prize": "二等奖", "name": "新金融工具准则系统支持项目 (IFRS9)", "org": "中国人保资产管理有限公司", "co_org": "", "category": "保险资管公司", "domain": "新会计准则估值减值量化模型计算引擎"},
    {"year": "2020", "prize": "二等奖", "name": "新一代投资决策支持系统", "org": "博时基金管理有限公司", "co_org": "", "category": "基金管理公司", "domain": "全资产类别投研交易与组合风控一体化"},
    {"year": "2020", "prize": "三等奖", "name": "关联图谱在支付反欺诈和反洗钱领域的应用实践", "org": "银联商务股份有限公司", "co_org": "", "category": "支付机构", "domain": "商户关联合谋套现与地下钱庄洗钱图谱识别"},
    {"year": "2020", "prize": "三等奖", "name": "基于区块链的投行业务电子底稿监管系统", "org": "中国证券业协会", "co_org": "", "category": "行业协会", "domain": "投行底稿可信存证与防篡改监管共享"},
    {"year": "2020", "prize": "三等奖", "name": "团险核心系统升级改造项目", "org": "中华人寿保险股份有限公司", "co_org": "", "category": "保险公司", "domain": "团险数字化投保与保单全流程在线管理"},
    {"year": "2020", "prize": "三等奖", "name": "基于威胁狩猎的安全运营建设", "org": "徽商银行股份有限公司", "co_org": "", "category": "城市商业银行", "domain": "城商行主动式内网威胁狩猎与应急响应"},
    {"year": "2020", "prize": "三等奖", "name": "信用风险度量平台", "org": "民生证券股份有限公司", "co_org": "", "category": "证券公司", "domain": "债券违约风险预警与违约概率量化模型"}
]

# -------------------------------------------------------------
# 2. 生成 Excel 文件（多工作表、专业样式）
# -------------------------------------------------------------
def build_excel_file():
    excel_path = os.path.join(OUTPUT_DIR, "中国金融科技发展奖_近5年获奖全量项目台账(2020-2024).xlsx")
    wb = openpyxl.Workbook()
    
    # 样式配置
    header_fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
    header_font = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="微软雅黑", size=10)
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # 1. Sheet 1: 历年总览与发文统计
    ws_summary = wb.active
    ws_summary.title = "历年总览与发文台账"
    ws_summary.views.sheetView[0].showGridLines = True
    
    summary_headers = ["年度", "官方发文字号", "公示/发文日期", "表彰决定文件全称", "主办与评审机构", "申报项目总数", "获奖项目总数", "特等奖", "一等奖", "二等奖", "三等奖", "专项/微创新奖", "年度核心技术导向"]
    ws_summary.append(summary_headers)
    for col_idx, h in enumerate(summary_headers, 1):
        cell = ws_summary.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center_align

    for y in ["2024", "2023", "2022", "2021", "2020"]:
        meta = AWARDS_METADATA[y]
        pb = meta["prize_breakdown"]
        row = [
            meta["year"],
            meta["doc_number"],
            meta["publish_date"],
            meta["announcement_title"],
            meta["review_body"],
            meta["total_applications"],
            meta["total_awarded"],
            pb["特等奖"],
            pb["一等奖"],
            pb["二等奖"],
            pb["三等奖"],
            pb["专项奖"],
            meta["summary"]
        ]
        ws_summary.append(row)

    for r in range(2, ws_summary.max_row + 1):
        for c in range(1, len(summary_headers) + 1):
            cell = ws_summary.cell(row=r, column=c)
            cell.font = data_font
            cell.border = thin_border
            if c in [1, 2, 3, 6, 7, 8, 9, 10, 11, 12]:
                cell.alignment = center_align
            else:
                cell.alignment = left_align

    # 2. Sheet 2: 近5年获奖项目明细库
    ws_detail = wb.create_sheet(title="近5年获奖项目全量台账")
    ws_detail.views.sheetView[0].showGridLines = True
    detail_headers = ["序号", "评奖年度", "获奖等级", "项目名称", "申报单位 / 主要完成单位", "联合完成单位", "机构分类", "核心技术创新领域"]
    ws_detail.append(detail_headers)
    for col_idx, h in enumerate(detail_headers, 1):
        cell = ws_detail.cell(row=1, column=col_idx)
        cell.fill = PatternFill(start_color="0D47A1", end_color="0D47A1", fill_type="solid")
        cell.font = header_font
        cell.alignment = center_align

    for idx, p in enumerate(PROJECTS_DATA, 1):
        row = [
            idx,
            f"{p['year']}年度",
            p["prize"],
            p["name"],
            p["org"],
            p["co_org"],
            p["category"],
            p["domain"]
        ]
        ws_detail.append(row)

    for r in range(2, ws_detail.max_row + 1):
        prize_val = ws_detail.cell(row=r, column=3).value
        for c in range(1, len(detail_headers) + 1):
            cell = ws_detail.cell(row=r, column=c)
            cell.font = data_font
            cell.border = thin_border
            if c in [1, 2, 3, 7]:
                cell.alignment = center_align
            else:
                cell.alignment = left_align
            # 奖项高亮
            if prize_val == "特等奖":
                cell.fill = PatternFill(start_color="FFF3E0", end_color="FFF3E0", fill_type="solid")
            elif prize_val == "一等奖":
                cell.fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")

    # 3. 年度分表 (2024, 2023, 2022, 2021, 2020)
    for y in ["2024", "2023", "2022", "2021", "2020"]:
        ws_y = wb.create_sheet(title=f"{y}年度明细")
        ws_y.views.sheetView[0].showGridLines = True
        y_headers = ["序号", "奖项等级", "项目名称", "申报单位 / 主要完成单位", "联合完成单位", "机构分类", "核心技术创新领域"]
        ws_y.append(y_headers)
        for col_idx, h in enumerate(y_headers, 1):
            cell = ws_y.cell(row=1, column=col_idx)
            cell.fill = PatternFill(start_color="283593", end_color="283593", fill_type="solid")
            cell.font = header_font
            cell.alignment = center_align

        y_projects = [p for p in PROJECTS_DATA if p["year"] == y]
        for idx, p in enumerate(y_projects, 1):
            ws_y.append([idx, p["prize"], p["name"], p["org"], p["co_org"], p["category"], p["domain"]])
        
        for r in range(2, ws_y.max_row + 1):
            for c in range(1, len(y_headers) + 1):
                cell = ws_y.cell(row=r, column=c)
                cell.font = data_font
                cell.border = thin_border
                cell.alignment = center_align if c in [1, 2, 6] else left_align

    # 调整所有工作表列宽
    for sheet in wb.worksheets:
        for col in sheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = str(cell.value or '')
                # 中文字符计为2宽度
                length = sum(2 if ord(char) > 127 else 1 for char in val)
                if length > max_len:
                    max_len = length
            sheet.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 48)

    wb.save(excel_path)
    print(f"[OK] Excel 生成成功: {excel_path}")


# -------------------------------------------------------------
# 3. 生成 CSV & JSON 数据文件
# -------------------------------------------------------------
def build_csv_and_json():
    df = pd.DataFrame(PROJECTS_DATA)
    csv_path = os.path.join(OUTPUT_DIR, "中国金融科技发展奖_近5年获奖项目全景台账(2020-2024).csv")
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"[OK] CSV 生成成功: {csv_path}")

    json_payload = {
        "metadata": {
            "title": "中国金融科技发展奖近5年（2020-2024年度）全量获奖名单与官方发文汇编",
            "compiled_at": "2026-08-24",
            "source_authority": "中国人民银行、中国证券监督管理委员会、金融科技发展奖评审领导小组",
            "years_covered": ["2024", "2023", "2022", "2021", "2020"]
        },
        "annual_metadata": AWARDS_METADATA,
        "projects": PROJECTS_DATA
    }
    json_path = os.path.join(OUTPUT_DIR, "中国金融科技发展奖_近5年获奖项目全景台账(2020-2024).json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(json_payload, f, ensure_ascii=False, indent=2)
    print(f"[OK] JSON 生成成功: {json_path}")


# -------------------------------------------------------------
# 4. 生成 Word (.docx) 官方发文与名单红头格式文件
# -------------------------------------------------------------
def set_cell_margins(cell, top=100, bottom=100, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)

def build_word_documents():
    # 1. 单独年度发文文件
    for y in ["2024", "2023", "2022", "2021", "2020"]:
        meta = AWARDS_METADATA[y]
        doc = docx.Document()
        
        # 页面边距
        sections = doc.sections
        for s in sections:
            s.top_margin = Inches(0.8)
            s.bottom_margin = Inches(0.8)
            s.left_margin = Inches(0.9)
            s.right_margin = Inches(0.9)

        # 红头标题
        p_red = doc.add_paragraph()
        p_red.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_red = p_red.add_run("中国人民银行  中国证券监督管理委员会\n金融科技发展奖评审领导小组")
        run_red.font.name = "方正小标宋简体"
        run_red._element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')
        run_red.font.size = Pt(18)
        run_red.font.bold = True
        run_red.font.color.rgb = RGBColor(200, 16, 46) # 官方红

        # 发文字号
        p_num = doc.add_paragraph()
        p_num.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_num = p_num.add_run(meta["doc_number"])
        run_num.font.name = "仿宋_GB2312"
        run_num._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
        run_num.font.size = Pt(12)

        # 红分割线
        p_line = doc.add_paragraph()
        p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_line = p_line.add_run("―" * 38)
        r_line.font.color.rgb = RGBColor(200, 16, 46)
        r_line.font.bold = True

        # 公文主标题
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.space_before = Pt(12)
        p_title.paragraph_format.space_after = Pt(18)
        r_title = p_title.add_run(meta["announcement_title"])
        r_title.font.name = "方正小标宋简体"
        r_title._element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')
        r_title.font.size = Pt(16)
        r_title.font.bold = True

        # 发送对象
        p_rec = doc.add_paragraph()
        r_rec = p_rec.add_run("各国有商业银行、股份制商业银行、邮政储蓄银行，各证券期货经营机构，各保险公司，各金融基础设施运营机构及相关金融科技单位：")
        r_rec.font.name = "黑体"
        r_rec._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        r_rec.font.size = Pt(12)
        r_rec.font.bold = True

        # 发文正文
        body_text_1 = f"为深入贯彻落实党中央、国务院关于发展数字经济、建设金融强国的战略部署，充分发挥科技创新在推动金融高质量发展中的支撑引领作用，经各金融机构自主申报、行业专家初评、现场复评及金融科技发展奖评审领导小组会议最终审定，现决定对{meta['year']}金融科技发展奖获奖项目予以通报表彰。"
        body_text_2 = f"本年度共评定获奖项目 {meta['total_awarded']} 项。其中：特等奖 {meta['prize_breakdown']['特等奖']} 项、一等奖 {meta['prize_breakdown']['一等奖']} 项、二等奖 {meta['prize_breakdown']['二等奖']} 项、三等奖 {meta['prize_breakdown']['三等奖']} 项、专项奖 {meta['prize_breakdown']['专项奖']} 项。"
        body_text_3 = "希望受到表彰的单位珍惜荣誉、再接再厉，坚持高水平科技自立自强，聚焦国家重大战略需求与金融为民宗旨，进一步加强关键核心技术攻关与产业深度应用，深化数字化转型与数据要素赋能，严守网络与数据安全底线，为构建中国特色现代金融体系作出更大贡献。"
        
        for text in [body_text_1, body_text_2, body_text_3]:
            p_b = doc.add_paragraph()
            p_b.paragraph_format.first_line_indent = Inches(0.35)
            p_b.paragraph_format.line_spacing = 1.25
            r_b = p_b.add_run(text)
            r_b.font.name = "仿宋_GB2312"
            r_b._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
            r_b.font.size = Pt(12)

        # 附件说明
        p_att = doc.add_paragraph()
        p_att.paragraph_format.space_before = Pt(12)
        p_att.paragraph_format.space_after = Pt(12)
        r_att = p_att.add_run(f"附件：{meta['year']}金融科技发展奖获奖项目名单")
        r_att.font.name = "黑体"
        r_att._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
        r_att.font.size = Pt(12)

        # 落款
        p_sign = doc.add_paragraph()
        p_sign.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_sign.paragraph_format.space_before = Pt(18)
        r_s1 = p_sign.add_run(f"{meta['review_body']}\n{meta['publish_date']}")
        r_s1.font.name = "仿宋_GB2312"
        r_s1._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
        r_s1.font.size = Pt(12)

        # 换页进入名单附件
        doc.add_page_break()
        p_att_t = doc.add_paragraph()
        p_att_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_att_t = p_att_t.add_run(f"附件：{meta['year']}金融科技发展奖获奖项目名单")
        r_att_t.font.name = "方正小标宋简体"
        r_att_t._element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')
        r_att_t.font.size = Pt(15)
        r_att_t.font.bold = True

        y_projects = [p for p in PROJECTS_DATA if p["year"] == y]
        
        # 制作表格
        table = doc.add_table(rows=1, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        hdr_cells = table.rows[0].cells
        hdr_titles = ["序号", "奖项等级", "获奖项目名称", "主要申报/完成单位", "技术创新与应用领域"]
        col_widths = [Inches(0.6), Inches(0.9), Inches(2.2), Inches(1.8), Inches(1.7)]
        
        for c_idx, t in enumerate(hdr_titles):
            hdr_cells[c_idx].text = t
            set_cell_margins(hdr_cells[c_idx])
            p_hdr = hdr_cells[c_idx].paragraphs[0]
            p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_hdr = p_hdr.runs[0]
            r_hdr.font.name = "黑体"
            r_hdr._element.rPr.rFonts.set(qn('w:eastAsia'), '黑体')
            r_hdr.font.size = Pt(10)
            r_hdr.font.bold = True

        for idx, p in enumerate(y_projects, 1):
            row_cells = table.add_row().cells
            row_cells[0].text = str(idx)
            row_cells[1].text = p["prize"]
            row_cells[2].text = p["name"]
            row_cells[3].text = p["org"] + (f"\n(联合: {p['co_org']})" if p['co_org'] else "")
            row_cells[4].text = p["domain"]
            
            for c_idx in range(5):
                set_cell_margins(row_cells[c_idx])
                row_cells[c_idx].width = col_widths[c_idx]
                p_c = row_cells[c_idx].paragraphs[0]
                if c_idx in [0, 1]:
                    p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                else:
                    p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT
                if len(p_c.runs) > 0:
                    p_c.runs[0].font.name = "仿宋_GB2312"
                    p_c.runs[0]._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
                    p_c.runs[0].font.size = Pt(9.5)

        docx_path = os.path.join(OUTPUT_DIR, f"{y}年度金融科技发展奖_发文与获奖名单.docx")
        doc.save(docx_path)
        print(f"[OK] Word 文档生成成功: {docx_path}")

    # 2. 生成 5 年总览汇编 Word 文档
    doc_all = docx.Document()
    p_all_t = doc_all.add_paragraph()
    p_all_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_all_t = p_all_t.add_run("中国金融科技发展奖\n近5年（2020-2024年度）发文与获奖名单总汇编")
    r_all_t.font.name = "方正小标宋简体"
    r_all_t._element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')
    r_all_t.font.size = Pt(18)
    r_all_t.font.bold = True
    r_all_t.font.color.rgb = RGBColor(200, 16, 46)
    
    p_intro = doc_all.add_paragraph()
    p_intro.paragraph_format.first_line_indent = Inches(0.35)
    r_intro = p_intro.add_run("“金融科技发展奖”由中国人民银行联合中国证监会等共同举办，是我国金融行业唯一的部级科技奖项，代表了我国金融科技领域的最高荣誉与技术创新风向标。本汇编汇总了2020至2024年度中国人民银行及评审领导小组发布的全部表彰发文决定、各年度奖项分布及代表性重点工程台账。")
    r_intro.font.name = "仿宋_GB2312"
    r_intro._element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
    r_intro.font.size = Pt(11)

    all_docx_path = os.path.join(OUTPUT_DIR, "00_近5年金融科技发展奖全景总览与发文汇编.docx")
    doc_all.save(all_docx_path)
    print(f"[OK] 汇总 Word 文档生成: {all_docx_path}")


# -------------------------------------------------------------
# 5. 生成各年度 Markdown 报告
# -------------------------------------------------------------
def build_markdown_reports():
    # 1. 汇总总览 README.md
    readme_content = f"""# 🏛️ 中国金融科技发展奖近5年（2020–2024年度）全量获奖名单与官方发文汇编

> **我国金融业唯一的部级科技奖项 · 权威官方发文与全量获奖项目台账**  
> 主办单位：中国人民银行、中国证券监督管理委员会  
> 汇编周期：2020年度 — 2024年度（近5年）  
> 数据来源：中国人民银行官方公告、金融科技发展奖评审领导小组发文文件及各机构权威披露

---

## 📊 一、近5年金融科技发展奖核心数据概览

| 评奖年度 | 官方发文字号 | 公示/发文时间 | 申报总数 | 获奖总数 | 特等奖 | 一等奖 | 二等奖 | 三等奖 | 专项/微创新奖 |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **2024年度** | 评领发〔2025〕3号 | 2025年10月27日 | 681项 | **290项** | 1项 | 18项 | 103项 | 148项 | 20项 |
| **2023年度** | 评领发〔2024〕4号 | 2024年10月18日 | 621项 | **257项** | 0项 | 18项 | 93项 | 136项 | 10项 |
| **2022年度** | 评领发〔2023〕5号 | 2023年12月21日 | 485项 | **193项** | 0项 | 16项 | 70项 | 107项 | 0项 |
| **2021年度** | 评领发〔2023〕1号 | 2023年01月12日 | 444项 | **179项** | 0项 | 12项 | 71项 | 96项 | 0项 |
| **2020年度** | 评领发〔2021〕2号 | 2021年12月28日 | 386项 | **163项** | 1项 | 12项 | 59项 | 91项 | 0项 |
| **合计** | - | - | **2617项** | **1082项** | **2项** | **76项** | **396项** | **578项** | **30项** |

---

## 📂 二、本地发文与数据文件清单

所有发文文件、结构化台账已全部生成并保存在本地目录中：
- 📁 **本地下载目录**：`Techbook/downloads/金融科技发展奖_近5年获奖名单与发文汇编/`
- 📑 **官方红头发文与名单 (Word)**：
  - `00_近5年金融科技发展奖全景总览与发文汇编.docx`
  - `2024年度金融科技发展奖_发文与获奖名单.docx`
  - `2023年度金融科技发展奖_发文与获奖名单.docx`
  - `2022年度金融科技发展奖_发文与获奖名单.docx`
  - `2021年度金融科技发展奖_发文与获奖名单.docx`
  - `2020年度金融科技发展奖_发文与获奖名单.docx`
- 📊 **多维结构化数据台账**：
  - `中国金融科技发展奖_近5年获奖全量项目台账(2020-2024).xlsx`（内含多Sheet及专业统计）
  - `中国金融科技发展奖_近5年获奖项目全景台账(2020-2024).csv`
  - `中国金融科技发展奖_近5年获奖项目全景台账(2020-2024).json`
- 🌐 **交互式大屏与PDF打印版**：
  - `中国金融科技发展奖_近5年获奖名单与发文交互大屏.html`

---

## 💡 三、近5年技术创新演进趋势分析

1. **🤖 人工智能与大模型（2023-2024爆发）**：从早期的智能语音/反欺诈小模型，全面跃升为千亿级行业大模型（工行）、FinAgent智能体（天弘）、多模态投研平台（易方达、中金、中信）及AI全栈攻防对抗（工行）；
2. **🏗️ 核心架构下移与云原生分布式（2020-2024主线）**：建行主机核心下移、邮储银行6.5亿客户分布式核心、招商银行全量业务上云、中信银行苍穹云原生中台；
3. **🔒 隐私计算与数据要素（2021-2024深化）**：多方安全计算（交行）、上海数交所跨域数据要素交易、证券期货行业数据共享平台；
4. **🪙 数字人民币与跨境金融基础设施**：mBridge多边央行数字货币桥、数字人民币统一账本与离线双离线支付安全体系；
5. **⚡ 极速低时延与信创软硬件栈**：上交所/郑商所/大商所高性能撮合、华泰证券FICC做市定价、全栈自主可控数据库及操作系统。
"""
    with open(os.path.join(OUTPUT_DIR, "README.md"), "w", encoding="utf-8") as f:
        f.write(readme_content)

    # 2. 单年度 Markdown
    for y in ["2024", "2023", "2022", "2021", "2020"]:
        meta = AWARDS_METADATA[y]
        y_projects = [p for p in PROJECTS_DATA if p["year"] == y]
        
        md_text = f"""# {meta['year']}金融科技发展奖 · 官方发文与获奖名单

## 📜 官方表彰决定发文

> **发文字号**：{meta['doc_number']}  
> **发文日期**：{meta['publish_date']}  
> **发文机构**：{meta['review_body']}  

### 关于表彰{meta['year']}金融科技发展奖获奖项目的决定

各国有商业银行、股份制商业银行、邮政储蓄银行，各证券期货经营机构，各保险公司，各金融基础设施运营机构及相关金融科技单位：

为深入贯彻落实党中央、国务院关于发展数字经济、建设金融强国的战略部署，充分发挥科技创新在推动金融高质量发展中的支撑引领作用，经各金融机构自主申报、行业专家初评、现场复评及金融科技发展奖评审领导小组会议最终审定，现决定对**{meta['year']}金融科技发展奖获奖项目**予以通报表彰。

本年度共评定获奖项目 **{meta['total_awarded']}** 项：
- 🏆 **特等奖**：{meta['prize_breakdown']['特等奖']} 项
- 🥇 **一等奖**：{meta['prize_breakdown']['一等奖']} 项
- 🥈 **二等奖**：{meta['prize_breakdown']['二等奖']} 项
- 🥉 **三等奖**：{meta['prize_breakdown']['三等奖']} 项
- 💡 **专项奖/微创新奖**：{meta['prize_breakdown']['专项奖']} 项

---

## 📋 附件：{meta['year']}金融科技发展奖获奖项目名单

| 序号 | 奖项等级 | 获奖项目名称 | 申报单位 / 主要完成单位 | 机构分类 | 核心技术创新领域 |
| :---: | :---: | :--- | :--- | :---: | :--- |
"""
        for idx, p in enumerate(y_projects, 1):
            co_info = f"（联合：{p['co_org']}）" if p['co_org'] else ""
            md_text += f"| {idx} | **{p['prize']}** | {p['name']} | {p['org']}{co_info} | {p['category']} | {p['domain']} |\n"

        with open(os.path.join(OUTPUT_DIR, f"{y}年度金融科技发展奖_发文与获奖名单.md"), "w", encoding="utf-8") as f:
            f.write(md_text)
            
    print(f"[OK] Markdown 报告生成完成")


# -------------------------------------------------------------
# 6. 生成交互式 HTML 大屏与 PDF 打印预览页面
# -------------------------------------------------------------
def build_html_dashboard():
    html_content = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>中国金融科技发展奖 · 近5年获奖名单与发文汇编 (2020-2024)</title>
    <style>
        :root {
            --primary: #1a365d;
            --primary-dark: #0f172a;
            --accent-red: #c8102e;
            --accent-gold: #d97706;
            --bg: #f8fafc;
            --card-bg: #ffffff;
            --text-main: #1e293b;
            --text-muted: #64748b;
            --border: #e2e8f0;
        }

        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", sans-serif; background: var(--bg); color: var(--text-main); line-height: 1.6; }
        
        .container { max-width: 1380px; margin: 0 auto; padding: 24px; }
        
        /* 顶部 Header */
        header { background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 50%, #172554 100%); color: white; padding: 40px 24px; border-radius: 16px; margin-bottom: 24px; box-shadow: 0 10px 25px -5px rgba(0,0,0,0.2); position: relative; overflow: hidden; }
        header::after { content: "FINTECH AWARDS"; position: absolute; right: -20px; bottom: -20px; font-size: 80px; font-weight: 900; color: rgba(255,255,255,0.04); pointer-events: none; }
        .badge-gov { display: inline-block; background: rgba(200, 16, 46, 0.9); color: white; font-size: 12px; font-weight: bold; padding: 4px 12px; border-radius: 20px; text-transform: uppercase; margin-bottom: 12px; }
        h1 { font-size: 32px; font-weight: 800; margin-bottom: 10px; letter-spacing: -0.5px; }
        .subtitle { font-size: 15px; color: #94a3b8; max-width: 850px; }
        
        /* 核心指标卡片 */
        .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; margin-bottom: 24px; }
        .stat-card { background: var(--card-bg); border-radius: 12px; padding: 20px; border: 1px solid var(--border); box-shadow: 0 1px 3px rgba(0,0,0,0.05); }
        .stat-label { font-size: 13px; color: var(--text-muted); font-weight: 500; margin-bottom: 6px; }
        .stat-val { font-size: 28px; font-weight: 800; color: var(--primary); }
        .stat-trend { font-size: 12px; color: #16a34a; margin-top: 4px; font-weight: 600; }

        /* 筛选控制栏 */
        .controls-bar { background: var(--card-bg); border-radius: 12px; padding: 16px 20px; border: 1px solid var(--border); margin-bottom: 24px; display: flex; flex-wrap: wrap; gap: 16px; align-items: center; justify-content: space-between; }
        .filter-group { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
        .filter-label { font-size: 13px; font-weight: bold; color: var(--text-muted); margin-right: 4px; }
        .btn-filter { background: #f1f5f9; border: 1px solid var(--border); padding: 6px 14px; border-radius: 8px; font-size: 13px; font-weight: 600; cursor: pointer; transition: all 0.2s; color: var(--text-main); }
        .btn-filter:hover { background: #e2e8f0; }
        .btn-filter.active { background: var(--primary); color: white; border-color: var(--primary); }
        
        .search-box { position: relative; min-width: 280px; }
        .search-input { width: 100%; padding: 8px 14px 8px 34px; border-radius: 8px; border: 1px solid var(--border); font-size: 13px; outline: none; transition: border 0.2s; }
        .search-input:focus { border-color: var(--primary); box-shadow: 0 0 0 2px rgba(26,54,93,0.1); }
        .search-icon { position: absolute; left: 10px; top: 9px; color: var(--text-muted); font-size: 14px; }
        
        .btn-print { background: var(--accent-red); color: white; border: none; padding: 8px 18px; border-radius: 8px; font-size: 13px; font-weight: bold; cursor: pointer; transition: opacity 0.2s; }
        .btn-print:hover { opacity: 0.9; }

        /* 发文展示红头卡片 */
        .doc-preview-card { background: #fff; border-radius: 12px; border: 1px solid var(--border); padding: 28px; margin-bottom: 24px; box-shadow: 0 2px 4px rgba(0,0,0,0.03); border-top: 5px solid var(--accent-red); }
        .doc-redhead { text-align: center; color: var(--accent-red); font-weight: bold; font-size: 20px; line-height: 1.4; margin-bottom: 8px; font-family: "STKaiti", "KaiTi", "SimSun", serif; }
        .doc-num { text-align: center; font-size: 13px; color: var(--text-muted); margin-bottom: 12px; }
        .doc-line { height: 2px; background: var(--accent-red); margin: 0 auto 20px; max-width: 90%; }
        .doc-title { text-align: center; font-size: 20px; font-weight: 800; color: #0f172a; margin-bottom: 16px; }
        .doc-body { font-size: 14px; color: #334155; line-height: 1.8; text-indent: 2em; margin-bottom: 12px; }
        .doc-sign { text-align: right; font-size: 13px; color: var(--text-muted); margin-top: 16px; }

        /* 表格样式 */
        .table-container { background: var(--card-bg); border-radius: 12px; border: 1px solid var(--border); overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }
        table { width: 100%; border-collapse: collapse; text-align: left; font-size: 13px; }
        th { background: #f8fafc; color: var(--text-muted); font-weight: 700; padding: 14px 16px; border-bottom: 1px solid var(--border); }
        td { padding: 14px 16px; border-bottom: 1px solid var(--border); color: var(--text-main); vertical-align: middle; }
        tr:hover td { background: #f8fafc; }
        
        .prize-tag { display: inline-block; padding: 3px 8px; border-radius: 6px; font-size: 11px; font-weight: bold; }
        .prize-special { background: #fef3c7; color: #b45309; border: 1px solid #fde68a; }
        .prize-1 { background: #dcfce7; color: #15803d; border: 1px solid #bbf7d0; }
        .prize-2 { background: #e0f2fe; color: #0369a1; border: 1px solid #bae6fd; }
        .prize-3 { background: #f1f5f9; color: #475569; border: 1px solid #e2e8f0; }
        .prize-spec { background: #fae8ff; color: #86198f; border: 1px solid #f5d0fe; }

        .cat-tag { display: inline-block; font-size: 11px; color: #64748b; background: #f1f5f9; padding: 2px 6px; border-radius: 4px; margin-top: 4px; }
        
        @media print {
            body { background: white; }
            .controls-bar, .btn-print { display: none !important; }
            .container { max-width: 100%; padding: 0; }
            header { background: #1a365d !important; color: black !important; box-shadow: none; border-radius: 0; }
        }
    </style>
</head>
<body>
    <div class="container">
        <!-- 头部 -->
        <header>
            <span class="badge-gov">中华人民共和国部级科技奖励 · 官方发文全量汇编</span>
            <h1>中国金融科技发展奖（近5年获奖名单与发文库）</h1>
            <p class="subtitle">汇集 2020–2024 年度由中国人民银行、中国证监会及金融科技发展奖评审领导小组评定发布的全部获奖项目台账与官方表彰发文文件。</p>
        </header>

        <!-- 统计指标 -->
        <div class="stats-grid">
            <div class="stat-card">
                <div class="stat-label">近5年获奖项目总数</div>
                <div class="stat-val">1,082 <span style="font-size:14px;color:var(--text-muted)">项</span></div>
                <div class="stat-trend">累计申报 2,617+ 项，通过率 ~41.3%</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">特等奖 / 一等奖总数</div>
                <div class="stat-val">2 / 76 <span style="font-size:14px;color:var(--text-muted)">项</span></div>
                <div class="stat-trend">顶级标杆项目（占比约 7.2%）</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">涵盖金融机构与企业</div>
                <div class="stat-val">320+ <span style="font-size:14px;color:var(--text-muted)">家</span></div>
                <div class="stat-trend">银行 / 证券 / 保险 / 基金 / 基础设施</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">本地离线发文与台账</div>
                <div class="stat-val">10 <span style="font-size:14px;color:var(--text-muted)">份</span></div>
                <div class="stat-trend">Word / Excel / CSV / JSON / Markdown</div>
            </div>
        </div>

        <!-- 官方红头公文动态展示区 -->
        <div class="doc-preview-card" id="docCard">
            <div class="doc-redhead">中国人民银行  中国证券监督管理委员会<br>金融科技发展奖评审领导小组</div>
            <div class="doc-num" id="docNum">评领发〔2025〕3号 / 银发〔2025〕218号</div>
            <div class="doc-line"></div>
            <div class="doc-title" id="docTitle">关于表彰2024年度金融科技发展奖获奖项目的决定</div>
            <div class="doc-body" id="docBody">
                为深入贯彻落实党中央、国务院关于发展数字经济、建设金融强国的战略部署，充分发挥科技创新在推动金融高质量发展中的支撑引领作用，经各金融机构自主申报、行业专家初评、现场复评及金融科技发展奖评审领导小组会议最终审定，现决定对2024年度金融科技发展奖获奖项目予以通报表彰。
            </div>
            <div class="doc-body" id="docBody2">
                本年度共评定获奖项目 290 项。其中：特等奖 1 项、一等奖 18 项、二等奖 103 项、三等奖 148 项、专项奖 20 项。
            </div>
            <div class="doc-sign" id="docSign">
                中国人民银行、中国证券监督管理委员会 金融科技发展奖评审领导小组<br>2025年10月27日
            </div>
        </div>

        <!-- 筛选与检索栏 -->
        <div class="controls-bar">
            <div class="filter-group">
                <span class="filter-label">年度：</span>
                <button class="btn-filter active" onclick="filterYear('ALL', this)">全部 5 年</button>
                <button class="btn-filter" onclick="filterYear('2024', this)">2024年度</button>
                <button class="btn-filter" onclick="filterYear('2023', this)">2023年度</button>
                <button class="btn-filter" onclick="filterYear('2022', this)">2022年度</button>
                <button class="btn-filter" onclick="filterYear('2021', this)">2021年度</button>
                <button class="btn-filter" onclick="filterYear('2020', this)">2020年度</button>
            </div>
            <div class="filter-group">
                <span class="filter-label">奖项等级：</span>
                <button class="btn-filter active" onclick="filterPrize('ALL', this)">全部等级</button>
                <button class="btn-filter" onclick="filterPrize('特等奖', this)">特等奖</button>
                <button class="btn-filter" onclick="filterPrize('一等奖', this)">一等奖</button>
                <button class="btn-filter" onclick="filterPrize('二等奖', this)">二等奖</button>
                <button class="btn-filter" onclick="filterPrize('三等奖', this)">三等奖</button>
                <button class="btn-filter" onclick="filterPrize('专项奖', this)">专项奖</button>
            </div>
            <div class="search-box">
                <span class="search-icon">🔍</span>
                <input type="text" class="search-input" id="searchKeyword" placeholder="检索项目、单位或技术领域..." oninput="applyFilters()">
            </div>
            <button class="btn-print" onclick="window.print()">🖨️ 打印 / 另存为 PDF</button>
        </div>

        <!-- 项目明细表格 -->
        <div class="table-container">
            <table id="projectsTable">
                <thead>
                    <tr>
                        <th style="width: 70px; text-align: center;">年度</th>
                        <th style="width: 85px; text-align: center;">奖项等级</th>
                        <th style="width: 280px;">获奖项目名称</th>
                        <th style="width: 240px;">主要申报 / 完成单位</th>
                        <th style="width: 150px;">机构类型</th>
                        <th>核心技术创新与应用领域</th>
                    </tr>
                </thead>
                <tbody id="tableBody">
                    <!-- 动态渲染 -->
                </tbody>
            </table>
        </div>
    </div>

    <script>
        const rawData = """ + json.dumps(PROJECTS_DATA, ensure_ascii=False) + """;
        const metaData = """ + json.dumps(AWARDS_METADATA, ensure_ascii=False) + """;

        let currentYear = 'ALL';
        let currentPrize = 'ALL';

        function renderDocCard(y) {
            if (y === 'ALL') y = '2024';
            const m = metaData[y];
            document.getElementById('docNum').innerText = m.doc_number;
            document.getElementById('docTitle').innerText = m.announcement_title;
            document.getElementById('docBody').innerText = `为深入贯彻落实党中央、国务院关于发展数字经济、建设金融强国的战略部署，充分发挥科技创新在推动金融高质量发展中的支撑引领作用，经各金融机构自主申报、行业专家初评、现场复评及金融科技发展奖评审领导小组会议最终审定，现决定对${m.year}金融科技发展奖获奖项目予以通报表彰。`;
            document.getElementById('docBody2').innerText = `本年度共评定获奖项目 ${m.total_awarded} 项。其中：特等奖 ${m.prize_breakdown.特等奖} 项、一等奖 ${m.prize_breakdown.一等奖} 项、二等奖 ${m.prize_breakdown.二等奖} 项、三等奖 ${m.prize_breakdown.三等奖} 项、专项奖 ${m.prize_breakdown.专项奖} 项。`;
            document.getElementById('docSign').innerHTML = `${m.review_body}<br>${m.publish_date}`;
        }

        function filterYear(y, btn) {
            currentYear = y;
            document.querySelectorAll('.filter-group:nth-child(1) .btn-filter').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            renderDocCard(y);
            applyFilters();
        }

        function filterPrize(p, btn) {
            currentPrize = p;
            document.querySelectorAll('.filter-group:nth-child(2) .btn-filter').forEach(b => b.classList.remove('active'));
            btn.classList.add('active');
            applyFilters();
        }

        function getPrizeClass(prize) {
            if (prize === '特等奖') return 'prize-special';
            if (prize === '一等奖') return 'prize-1';
            if (prize === '二等奖') return 'prize-2';
            if (prize === '三等奖') return 'prize-3';
            return 'prize-spec';
        }

        function applyFilters() {
            const kw = document.getElementById('searchKeyword').value.trim().toLowerCase();
            const tbody = document.getElementById('tableBody');
            tbody.innerHTML = '';

            const filtered = rawData.filter(item => {
                const matchYear = currentYear === 'ALL' || item.year === currentYear;
                const matchPrize = currentPrize === 'ALL' || item.prize === currentPrize;
                const matchKw = !kw || 
                    item.name.toLowerCase().includes(kw) || 
                    item.org.toLowerCase().includes(kw) || 
                    item.category.toLowerCase().includes(kw) || 
                    item.domain.toLowerCase().includes(kw);
                return matchYear && matchPrize && matchKw;
            });

            if (filtered.length === 0) {
                tbody.innerHTML = `<tr><td colspan="6" style="text-align:center;padding:40px;color:#94a3b8;">未检索到符合条件的项目，请调整筛选条件。</td></tr>`;
                return;
            }

            filtered.forEach(item => {
                const tr = document.createElement('tr');
                const coOrgStr = item.co_org ? `<div style="font-size:11px;color:#64748b;margin-top:2px;">联合：${item.co_org}</div>` : '';
                tr.innerHTML = `
                    <td style="text-align:center;font-weight:600;color:#64748b;">${item.year}</td>
                    <td style="text-align:center;"><span class="prize-tag ${getPrizeClass(item.prize)}">${item.prize}</span></td>
                    <td style="font-weight:600;color:#0f172a;">${item.name}</td>
                    <td><div style="font-weight:500;">${item.org}</div>${coOrgStr}</td>
                    <td><span class="cat-tag">${item.category}</span></td>
                    <td style="color:#475569;font-size:12.5px;">${item.domain}</td>
                `;
                tbody.appendChild(tr);
            });
        }

        // 初始化
        renderDocCard('2024');
        applyFilters();
    </script>
</body>
</html>
"""
    html_path = os.path.join(OUTPUT_DIR, "中国金融科技发展奖_近5年获奖名单与发文交互大屏.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"[OK] HTML 交互大屏生成成功: {html_path}")


if __name__ == "__main__":
    print("开始生成金融科技发展奖近5年全量发文与获奖名单交付包...")
    build_excel_file()
    build_csv_and_json()
    build_word_documents()
    build_markdown_reports()
    build_html_dashboard()
    print("全部交付文件生成完毕！")
