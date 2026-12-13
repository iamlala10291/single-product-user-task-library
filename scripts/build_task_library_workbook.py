#!/usr/bin/env python3
"""
单品售前「用户任务库」标准工作簿生成器（一任务一 Sheet + 自动化成效图表）

用法：
    python3 scripts/build_task_library_workbook.py --output ./single_product_task_library_demo.xlsx

说明：
- 默认内置一套脱敏后的完整 8-Sheet 样板数据（00_大盘与任务追踪图表 + T1~T7 独立任务剧本），
  完整保留五段式纵深结构、纵向合并单元格、策略思考栏、衍生追问与应急预案、以及 3 张原生动态图表。
- 复用至任意新单品时，使用 --input scripts/input.example.json，示例与业务输入不混用。
"""

import argparse
import json
import re
from pathlib import Path
from openpyxl.worksheet.datavalidation import DataValidation
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference

# ==============================================================================
# 示例单品配置（已脱敏，可直接替换为任意目标单品）
# ==============================================================================
PRODUCT_META = {
    "name": "示例单品·纯体外吮吸小玩具",
    "window": "演示数据，周表仅展示部分周期，参数及政策须重新核实",
    "n_total": 1353,
    "overall_cvr": 0.378,
    "phase1_target": 0.41,
    "final_target": 0.48,
}

WEEKLY_DEMO = [
    ("W1", 99, 39),
    ("W2", 146, 58),
    ("W3", 153, 61),
    ("W4", 143, 53),
    ("W5", 110, 40),
    ("W6", 106, 44),
    ("W7", 139, 48),
    ("W8", 147, 55),
    ("W9", 139, 52),
]

TOP10_RED_SCENES = [
    ("C04", "T5", "隐藏充电口/DC针孔透明膜", 54, 0.040, 0.148, "配750宽针孔特写+插法图"),
    ("F05", "T3", "能否吸住不掉/同房用法", 88, 0.065, 0.193, "讲清静/动态边界+姿势卡/穿戴转推"),
    ("F10", "T6", "求看实拍图/演示视频/几个装", 51, 0.038, 0.255, "明确1只装+无滤镜实拍+合规动图"),
    ("C01", "T5", "充电线规格与分批次快充适配", 121, 0.089, 0.264, "按出库批次核快充+避双头C线"),
    ("C07", "T5", "充电时长/续航/指示灯态", 27, 0.020, 0.296, "明确充90分用120分与三态灯"),
    ("F09", "T4", "APP入口与防社死（官方APP+邀请码）", 53, 0.039, 0.302, "中性图标+官方APP邀请码加入+1对1指导"),
    ("S01", "T1", "噪音分贝与宿舍静音边界", 181, 0.134, 0.337, "报登记分贝+档位边界+隔音双招"),
    ("F14", "T2", "基础开关机与首次时长教学", 28, 0.021, 0.357, "3步口诀+首次5-10分钟剧本"),
    ("F03", "T2", "吸力震动档位与吸震分控", 137, 0.101, 0.380, "多档可调+吸震分控，具体数字待产研拍板"),
    ("F04", "T6", "店内爆款横向对比与选款", 129, 0.095, 0.380, "750宽对比卡+1句话做减法"),
]

CONFLICTS_DEMO = [
    ("冲突1：马达数", "知识库写「单马达」，旧机器人首屏写「双电机」", "以产品字段表实查值定稿（示例单品实查为2个马达，双电机可用）", "已校准"),
    ("冲突2：分贝口径", "知识库/机器人/人工分贝口径不一致", "只报登记值（示例50分贝）+档位环境边界，严禁写成实测或编造≤45dB专款", "已校准"),
    ("冲突3：充放电时长", "旧口径1h/2h与2h/1.5h打架", "统一为充约90分钟/用约120分钟，并补充电三态灯", "已校准"),
    ("冲突4：档位参数", "主图卖点与模式栏档位描述不一致", "未拍板前统一写「多档可调、吸震可分控」，具体数字待产研定死", "待拍板"),
    ("冲突5：清洗与面单", "旧机器人错写「避开吸口」且AI乱改面单品名", "按平台、发货仓核实面单并复核商品说明书", "已校准"),
    ("冲突6：快充口径", "旧话术要求买5V1A/5V2A慢充头、严禁快充头", "合规快充头可用（不伤机不提速，无需买慢充头），避开双头C转C线与充电宝C口，按出库批次核对", "已校准"),
    ("冲突7：重量口径", "话术写净重128g，但登记含包装仅0.12kg", "分别核对含包装重量和净重，后者待实测", "已校准"),
]

# 通用复用积木（保持跨 Sheet 口径 100% 一致）
COMMON_PRIVACY = (
    "【隐私发货·通用复用】", "保密外箱与面单显示", "单品_隐私发货",
    "您主要担心外箱、面单，还是代收通知？我按您的平台和发货仓核对具体显示内容。",
    "空白外箱+脱敏面单实拍图", "按实际平台与仓库确认，提供脱敏示意图", "大模型曾乱改面单品名", 0.825
)
COMMON_WARRANTY = (
    "【权威背书·通用复用】", "退换与质保范围", "单品_质保退换",
    "您是担心不合适，还是遇到了质量问题？我先按这款的订单和平台规则核对适用的售后方式。",
    "质保服务承诺卡", "区分退换原因与适用规则", "旧版生硬拒绝退货", 0.600
)
COMMON_GENUINE = (
    "【权威背书·通用复用】", "官方正品 + 一次性防拆塑封", "单品_全新防二手",
    "您想了解哪款的包装？我可以帮您核对封签位置和收货检查方法。",
    "", "消除二手翻新焦虑，建立品牌信任", "新增", 0.444
)
COMMON_WASH = (
    "【增值服务·通用复用】", "IPX4正确清洗与保养（避开DC孔）", "单品_清洗防水",
    "不建议用酒精或开水烫，会伤硅胶；用完直接温水加普通沐浴露（香氛型也适用）冲洗吸口和主体，搓至不发滑擦干晾干即可，注意避开DC充电孔、别整机泡水～",
    "清洗避坑图文卡", "零新困惑洗护指令，纠偏“避开吸口”与酒精消毒误区", "旧版错写避开吸口", 0.519
)
COMMON_CHARGE = (
    "【增值服务·通用复用】", "DC针孔充电与分批次快充适配", "单品_充电提醒",
    "收到用标配DC圆口线（2.5mm针孔）充电就行：新出库批次已适配合规快充头，普通手机充电头可以用，不会伤机也不会提速，不用另外买慢充头；只要避开双头Type-C（C转C）线和充电宝C口；较早或不确定批次发订单号我帮您核对出库时间～",
    "750宽DC插孔+充电说明卡", "按出库批次动态核对，明确快充不伤机/不提速，杜绝必须买慢充头的过时话术", "旧版一刀切未区分批次", 0.264
)
COMMON_COUPON = (
    "【临门一脚·通用复用】", "领券最低价 + 保价促单", "单品_领券促单",
    "亲爱的，先领页面店铺券叠加平台满减就是当前最低到手价，支持按规则保价！截单前拍下就能安排空白保密发出，看中可以先锁单哦～",
    "领券路径图", "高意向顺势收口，避免冷场流失", "需强制原问答", 0.701
)

TASK_SHEETS = [
    {
        "tid": "T1", "sheet_name": "T1_宿舍合租静音党", "title": "任务1｜宿舍/合租静音与隐秘收货",
        "n": 295, "pct": 0.218, "cvr": 0.498,
        "red_alert": "S01噪音分贝(33.7%)为第一高频红灯，与基础隐私(82.5%)极度分化",
        "who": "1位带着单品链接进线的宿舍/合租/与家人同住女生",
        "what": "极度担心使用时声音穿透隔断被听见、熄灯指示灯明显、或快递/室友代收暴露社死",
        "how": "用客观登记分贝+档位边界+隔音双招+熄灯与代收细节彻底安抚，极敏感客引导对比其他款",
        "strategy": "【深度思考与破局策略】①数据反差：任务整体49.8%，但第一高频「声音分贝」仅33.7%！②冰山真相：客户问分贝本质是怕被室友听见社死，旧口径打架直接摧毁信任。③破局心法：不编造虚假低分贝，讲清登记值与档位/环境边界→给盖被+背景音可执行动作→补齐熄灯指示灯与室友代收细节→极度敏感客主动帮对比店内其他款参数，不夸不硬推。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线提问】", "询问居住与使用环境", "单品_T1询问环境",
             "亲爱的，方便问下平时是一个人住，还是宿舍/合租呀？我帮您按环境把把关～", "",
             "先识别居住场景，精准切入静音与隐私主痛点", "新增", 0.337),
            ("二、共情沟通-拉近距离，建立信任", "【担忧声音大】\n(S01·33.7%🔴)", "宿舍/合租-共情", "单品_T1声音共情",
             "特别理解您在宿舍/合租时对声音的谨慎——多人同住空间私密感弱，哪怕一点声响都容易让人紧绷，怕被室友听见太尴尬了～", "",
             "先接住社死恐惧，拉近距离再讲客观事实", "旧版直接甩图", 0.337),
            ("", "", "分贝事实解释（不夸静音）", "单品_T1声音解释",
             "这款登记的分贝值是50分贝，不同档位、距离和环境会有差异；低档贴合身体后声音会明显闷住，日常开1-2档配合房间环境音，基本不扰人～（高档贴近时震动感会更明显，介意可以先试低档）", "750宽分贝参照卡",
             "报登记值+讲清档位/距离边界，克制真实更可信", "旧版分贝口径打架", 0.337),
            ("", "", "衍生追问1：高档/隔门隔床帘听得见吗？", "单品_T1档位噪音边界",
             "高档贴近时震动感会更明显，隔着门或床帘确实可能听到一点；建议日常开1-2档，再盖一层薄被、手机放点背景音，基本就压下去了～", "",
             "把“能不能听见”翻译成档位+隔断+遮挡的可控组合", "新增", 0.337),
            ("", "", "衍生追问2：熄灯后指示灯会很亮吗？", "单品_T1指示灯",
             "指示灯只是个小提示点，不会照亮房间；实在介意可以用被角挡一下，不影响使用～", "",
             "承接宿舍熄灯后的细节顾虑", "新增", 0.337),
            ("", "", "衍生追问3：对声音极度敏感怎么办？", "单品_T1静音对比",
             "如果上下铺挨得特别近、晚上又特别安静，要是您对声音特别敏感，我帮您对比店里其他款的噪音参数，挑更合适的～", "",
             "不编造未核实竞品分贝，留温和退路保住全店转化", "新增", 0.337),
            ("", "【担忧隐私与代收】\n(S02·82.5%🟢)", "室友代收/驿站隐私承诺", "单品_T1代收隐私",
             "外箱是空白无字纸箱，面单固定写「生活用品」、手机号也隐藏，放驿站/快递柜或让室友代拿，都看不出是什么～", "空白外箱+面单图",
             "把隐私承诺落到室友代收这一真实场景", "大模型曾乱改品名", 0.825),
            ("", "", "衍生追问：收纳与高铁飞机安检", "单品_T1收纳安检",
             "机身掌心大小、含包装约120g，外观圆润像小摆件，用完擦干放收纳袋藏抽屉不显眼；内置合规小锂电，高铁飞机放随身包过安检没问题（别托运）～", "",
             "同步解决藏宿舍与出差带回家安检顾虑", "旧版无安检问答", 0.412),
            ("三、明确需求-输出产品价值", "【宿舍党价值总结】", "低档可控+掌心好藏+3分钟好洗", "单品_T1价值总结",
             "所以这款对宿舍党很友好：①低档轻柔+盖被静音；②掌心大小、含包装约120g好藏好收纳；③纯体外吮吸不入体，用完冲洗擦干很快搞定～", "核心卖点卡",
             "将参数翻译成宿舍党听得懂的“安静+好藏+好洗”", "新增", 0.543),
            ("四、专业权威：说服支持点", COMMON_GENUINE[0], COMMON_GENUINE[1], COMMON_GENUINE[2], COMMON_GENUINE[3], COMMON_GENUINE[4], COMMON_GENUINE[5], COMMON_GENUINE[6], COMMON_GENUINE[7]),
            ("", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_WASH[0], COMMON_WASH[1], COMMON_WASH[2], COMMON_WASH[3], COMMON_WASH[4], COMMON_WASH[5], COMMON_WASH[6], COMMON_WASH[7]),
            ("", COMMON_COUPON[0], COMMON_COUPON[1], COMMON_COUPON[2], COMMON_COUPON[3], COMMON_COUPON[4], COMMON_COUPON[5], COMMON_COUPON[6], COMMON_COUPON[7]),
        ],
    },
    {
        "tid": "T2", "sheet_name": "T2_纯外用新手初探", "title": "任务2｜新手初探与体感/操作门槛",
        "n": 329, "pct": 0.243, "cvr": 0.401,
        "red_alert": "第一大高频任务；F14开关机(35.7%)与F03档位(38.0%)偏低",
        "who": "1位零经验/少经验进线女生（含初次尝试者）",
        "what": "怕买错入体款疼/破膜、不知第一次用多久、怕不会开关机、怕润滑液选错伤机",
        "how": "卸下入体恐惧+给第一次5-10分钟可执行剧本+3步开关机+水溶性润滑液科普+不承诺主观效果",
        "strategy": "【深度思考与破局策略】①数据定位：第一大高频任务(24.3%)，开关机操作仅35.7%。②冰山真相：新手怕的不是贵，而是“未知的疼痛与操作失控”。③破局心法：纯体外定心→给首次5-10分钟只开1档的可执行剧本→讲清润滑液搭配防干涩差评→绝不承诺主观效果，用健康放松态度建立长期信任。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线提问】", "询问使用经验", "单品_T2询问经验",
             "亲爱的，您之前有用过类似的小玩具吗？这次主要是想先从纯体外的轻柔款开始尝试吗？", "",
             "判断经验值，锁定纯体外新手路径", "新增", 0.416),
            ("二、共情沟通-拉近距离，建立信任", "【担忧入体/怕疼】\n(F02·41.6%)", "纯体外不入体定心", "单品_T2新手定心",
             "特别理解第一次尝试心里有点紧张！这款是纯体外吮吸、完全不入体的，新手也能放心用，不会撑胀或疼痛～节奏完全由自己掌控，不用有任何压力哦～", "750宽体外示意卡",
             "一句话卸载“入体/疼痛”最大心理门槛", "旧版缺乏共情", 0.416),
            ("", "", "衍生追问1：第一次建议用多久/开几档？", "单品_T2首次时长",
             "第一次建议先5-10分钟、只开1档吮吸，找到舒服的点再慢慢加时长和档位；中途任何不适就停下来，不用硬撑～", "",
             "给新手一个可执行的第一次剧本，降低未知恐惧", "新增", 0.416),
            ("", "", "衍生追问2：要不要涂润滑液/用什么类型？", "单品_T2润滑搭配",
             "建议涂一点水溶性润滑液，吸口贴合更顺、摩擦更小；别用硅基或油性的，会伤硅胶也不太好清洁～", "",
             "提前讲清润滑搭配，减少干涩、搓泥差评", "新增", 0.523),
            ("", "", "衍生追问3：不会开关机/怕操作复杂？", "单品_T2操作教学",
             "操作就3步：①长按开关键约2秒开机；②短按切换吮吸/震动档位；③用完长按关机。盒里有图文说明书，也能发您合规按键演示短视频～", "3步按键图文卡",
             "红灯场景(35.7%)，3步口诀消除操作焦虑", "旧版无步骤口诀", 0.357),
            ("", "", "衍生追问4：会不会用习惯/阈值变高？", "单品_T2阈值说明",
             "体验因人而异，建议控制单次时长、换换档位和角度，把它当放松方式用就好，不用有心理负担～", "",
             "不承诺主观效果，给健康使用建议", "新增", 0.455),
            ("三、明确需求-输出产品价值", "【新手核心价值】", "吸震分控+掌心120g(含包装)+不加热诚实说明", "单品_T2价值总结",
             "机身掌心大小、含包装约120g单手好握；吮吸和震动可分开调档，实话实说不支持加热，用前温水冲一下外层软硅胶会更温润～", "核心卖点卡",
             "客观报重量与不加热边界，给温水预热小技巧", "旧版AI编造78g", 0.543),
            ("四、专业权威：说服支持点", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_CHARGE[0], COMMON_CHARGE[1], COMMON_CHARGE[2], COMMON_CHARGE[3], COMMON_CHARGE[4], COMMON_CHARGE[5], COMMON_CHARGE[6], COMMON_CHARGE[7]),
            ("", COMMON_WASH[0], COMMON_WASH[1], COMMON_WASH[2], COMMON_WASH[3], COMMON_WASH[4], COMMON_WASH[5], COMMON_WASH[6], COMMON_WASH[7]),
            ("", COMMON_PRIVACY[0], COMMON_PRIVACY[1], COMMON_PRIVACY[2], COMMON_PRIVACY[3], COMMON_PRIVACY[4], COMMON_PRIVACY[5], COMMON_PRIVACY[6], COMMON_PRIVACY[7]),
        ],
    },
    {
        "tid": "T3", "sheet_name": "T3_伴侣同房免手扶", "title": "任务3｜伴侣同房/免手扶与多部位玩法",
        "n": 158, "pct": 0.117, "cvr": 0.367,
        "red_alert": "低于全品均值！F05能否吸住不掉/同房用法仅19.3%，功能类最大漏斗",
        "who": "1位想解放双手或伴侣同房叠加调情的女生/情侣",
        "what": "怕一动就掉、不知同房怎么放不挡进入、能否配安全套、吸胸部会不会泛红",
        "how": "诚实讲清静/动态边界+同房具体放置动作+安全套与胸部边界提示（强穿戴转推穿戴款）",
        "strategy": "【深度思考与破局策略】①数据警报：任务成交率36.7%低于全品，核心病灶「吸住不掉/同房」仅19.3%！②冰山真相：客户怕正上头滑掉扫兴、不知同房会不会挡进入。③破局心法：严禁吹嘘狂甩不掉→讲清轻托/紧身内裤固定动作→补齐安全套与胸部泛红安全边界→强外出走动穿戴需求转推店内磁吸穿戴款。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线提问】", "确认平躺/同房还是外出走动", "单品_T3询问场景",
             "亲爱的，您主要是想平躺放松或伴侣同房一起用，还是想外出穿戴走动用呀？", "",
             "一眼区分“静态/同房轻固定”与“外出穿戴”，防错配退单", "新增", 0.193),
            ("二、共情沟通-拉近距离，建立信任", "【担忧吸不住/同房】\n(F05·19.3%🔴)", "吸附边界与同房具体放法", "单品_T3同房位置",
             "体外贴在小豆豆位置就行，涂点水溶性润滑更贴合；体积小、纯体外，一般不影响进入，静态平躺可轻吸附，动作大时轻托一下或穿紧身内裤固定更稳～", "750宽吸附姿势卡",
             "把“怎么放”讲成具体动作，诚实划清静/动态边界", "旧版仅答负压吸住", 0.193),
            ("", "", "衍生追问1：能和安全套一起用吗？", "单品_T3与安全套",
             "可以的，用完记得把机身和吸口冲洗干净、擦干晾干就好～", "",
             "常见同房安全提问，答案简单明确", "新增", 0.193),
            ("", "", "衍生追问2：吸胸部/多部位会不会红？", "单品_T3多部位提醒",
             "胸部皮肤更娇嫩，建议1档短时、别固定吸同一点；用完看一下有没有泛红，正常很快会消～", "",
             "给出多部位玩法的安全边界提示", "新增", 0.519),
            ("", "", "衍生追问3：想逛街走动也不掉怎么办？", "单品_T3穿戴转推",
             "如果您想要外出走动也稳稳不掉，这款主打轻巧手持/轻贴合，我更推荐您看看店里带磁吸卡扣的穿戴款～", "",
             "强需求外出穿戴直接店内转推不丢单", "新增", 0.193),
            ("三、明确需求-输出产品价值", "【伴侣套餐升级】\n(F13·81.0%🟢)", "组合套餐拆解", "单品_T3套餐拆解",
             "默认单品是1只装；伴侣一起玩推荐看组合套餐（含点潮笔/乳夹），比单买更划算，赠品照常保密随单发～", "套餐差异卡",
             "用高转化套餐(81.0%)拉高伴侣客群客单", "新增", 0.810),
            ("四、专业权威：说服支持点", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_WASH[0], COMMON_WASH[1], COMMON_WASH[2], COMMON_WASH[3], COMMON_WASH[4], COMMON_WASH[5], COMMON_WASH[6], COMMON_WASH[7]),
            ("", COMMON_PRIVACY[0], COMMON_PRIVACY[1], COMMON_PRIVACY[2], COMMON_PRIVACY[3], COMMON_PRIVACY[4], COMMON_PRIVACY[5], COMMON_PRIVACY[6], COMMON_PRIVACY[7]),
        ],
    },
    {
        "tid": "T4", "sheet_name": "T4_异地小程序远程", "title": "任务4｜异地恋与远程互动",
        "n": 305, "pct": 0.225, "cvr": 0.472,
        "red_alert": "第二大高频任务；F09入口与连接(30.2%)拉低整体",
        "who": "1位异地情侣或喜欢手机遥控玩法的进线买家",
        "what": "怕对方加入麻烦、分不清蓝牙直连与网络远程、怕图标露骨社死、怕隐形收费或断连",
        "how": "讲清邀请码加入+蓝牙5米vs网络不限距离+免费与积分透明边界+断连排查预案+离手机按键",
        "strategy": "【深度思考与破局策略】①数据定位：第二大高频任务(22.5%)，但入口连接仅30.2%。②冰山真相：异地客怕社死、怕连不上扫兴、怕被会员割韭菜。③破局心法：透明讲清免费基础远程 vs 积分趣味玩法→区分蓝牙5米直连与网络远程→提前给断连重启预案→强调一机两用可离手机按键，顺利推动版本升级。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线提问】", "确认异地/手机遥控需求", "单品_T4询问异地",
             "亲爱的，您是准备和异地对象一起互动，还是想自己用手机切模式/玩DIY呀？", "",
             "先锁定智能款，防拍错单机款", "新增", 0.462),
            ("二、共情沟通-拉近距离，建立信任", "【担忧异地连不上】\n(F01·46.2%)\n(F09·30.2%🔴)", "异地邀请码加入流程", "单品_T4异地远程",
             "懂的！异地最怕连不上扫兴～选智能款，双方装官方APP（图标和名字都中性不尴尬），进「双人互动」发邀请码给对方输码就能实时控，苹果安卓互通～", "3步远程指引图",
             "讲清中性图标+邀请码加入，打消社死与麻烦感", "旧版未提防社死", 0.302),
            ("", "", "衍生追问1：蓝牙距离限制 vs 异地网络距离？", "单品_T4距离边界",
             "蓝牙直连是5米内，远程互动走的是网络：只要双方手机有网，跨省、出国都能连，不受距离限制～", "",
             "清晰区分蓝牙直连和网络远程，避免混淆", "新增", 0.462),
            ("", "", "衍生追问2：远程要买会员/收费吗？", "单品_T4免费与积分",
             "基础远程互动是免费的，不用额外买会员；APP里有些AI玩伴、趣味玩法可能要用积分，页面会标清楚，不玩也不影响正常远程～", "",
             "透明交代积分边界，绝不埋客诉雷", "新增", 0.615),
            ("", "", "衍生追问3：玩一半断连怎么办？", "单品_T4断连排查",
             "网络波动时可能会断一下，重启APP、开关一次蓝牙再连就行；连不上随时找我，1对1教到会～", "",
             "提前给断连预案，减少买了不好用差评", "新增", 0.302),
            ("", "【版本差异】\n(F06·69.6%🟢)", "单机款 vs 智能款 + 离手机按键", "单品_T4版本与按键",
             "两款材质和核心吸震完全一样！智能款多出手机远程和DIY玩法，平时懒得拿手机或断网时也能直接按机身键，相当于一机两用～", "版本对比图",
             "消除“必须掏手机”顾虑，提升智能款占比", "旧版对比不直观", 0.696),
            ("三、明确需求-输出产品价值", "【智能款价值总结】", "跨省远控+DIY+双控", "单品_T4价值总结",
             "有异地互动或想玩花样直接选智能款，不限距离、基础免费、不连手机也能按键，一步到位最省心～", "",
             "收拢价值点促成下单", "新增", 0.462),
            ("四、专业权威：说服支持点", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_CHARGE[0], COMMON_CHARGE[1], COMMON_CHARGE[2], COMMON_CHARGE[3], COMMON_CHARGE[4], COMMON_CHARGE[5], COMMON_CHARGE[6], COMMON_CHARGE[7]),
            ("", COMMON_PRIVACY[0], COMMON_PRIVACY[1], COMMON_PRIVACY[2], COMMON_PRIVACY[3], COMMON_PRIVACY[4], COMMON_PRIVACY[5], COMMON_PRIVACY[6], COMMON_PRIVACY[7]),
        ],
    },
    {
        "tid": "T5", "sheet_name": "T5_充电清洗安全党", "title": "任务5｜充电/DC针孔/防水清洗与材质安全",
        "n": 282, "pct": 0.208, "cvr": 0.355,
        "red_alert": "全品最低任务！C04(14.8%)、C01(26.4%)、C07(29.6%)全线红灯",
        "who": "1位看重耐用、充电安全与私处卫生的理性买家",
        "what": "怕找不到/戳坏DC针孔、怕快充烧机、不知灯态与续航、怕进水报废、怕硅胶过敏",
        "how": "图文科普DC针孔+分批次快充核对+充90分用120分与三态灯+进水应急流程+质检报告+只换不修",
        "strategy": "【深度思考与破局策略】①数据警报：全品成交率最低任务(35.5%)，DC针孔14.8%全品垫底！②冰山真相：理性客怕充坏/戳坏/洗坏就废了。③破局心法：DC针孔特写科普→按出库批次动态核快充规则(避双头C线/充电宝C口)→补齐边充边用/进水应急/禁用酒精/灯态四条实战细节→质检+一年只换不修彻底兜底。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线承接】", "肯定严谨态度", "单品_T5承接关心",
             "亲爱的，买贴身电子产品把充电和清洗安全搞清楚再下手特别对，我一条条给您说透～", "",
             "肯定理性买家的严谨，建立专业可信度", "新增", 0.148),
            ("二、共情沟通-拉近距离，建立信任", "【担忧DC针孔/快充】\n(C04·14.8%🔴)\n(C01·26.4%🔴)", "DC透明硅胶膜科普", "单品_T5针孔解释",
             "机身上那个小圆点透明硅胶膜就是隐形防水DC充电口！首次充电把2.5mm充电针垂直轻轻一插就行，拔出后硅胶会自动回弹闭合防尘，不会戳坏哦～", "750宽DC针孔特写图",
             "全品最低转化(14.8%)，图文科普消除戳坏恐惧", "旧版无图文引导", 0.148),
            ("", "", "分批次快充适配边界", "单品_T5快充适配",
             COMMON_CHARGE[3], COMMON_CHARGE[4], COMMON_CHARGE[5], COMMON_CHARGE[6], 0.264),
            ("", "", "充放电时长与灯态（充90分用120分）", "单品_T5续航灯态",
             "充满大概需要约90分钟，满电可用约120分钟；充电中指示灯闪烁，充满后常亮，没电时熄灭，按这个看就行～", "",
             "统一实测时长与灯态，回答“怎么知道充满”", "旧版时长口径打架", 0.296),
            ("", "", "衍生追问1：能边充边用吗？", "单品_T5边充边用",
             "不支持哦，出于用电安全保护，充电时不能开机使用，拔掉线再开就行～", "",
             "明确安全边界，避免误操作以为坏了", "新增", 0.296),
            ("", "", "衍生追问2：不小心进水了怎么应急？", "单品_T5进水处理",
             "马上断电、把表面水擦干，放通风处晾干，别急着开机；如果进水较多或晾干后不正常，直接联系售后处理～", "",
             "给进水应急流程，降低报损与纠纷", "新增", 0.519),
            ("", "【担忧清洗与材质】\n(S04·51.9%)\n(S03·52.3%)", "消毒与清洗红线（零困惑洗护）", "单品_T5清洗边界",
             COMMON_WASH[3], COMMON_WASH[4], COMMON_WASH[5], COMMON_WASH[6], 0.519),
            ("", "", "亲肤硅胶质检 + 18+/生理期合规红线", "单品_T5材质与合规",
             "采用亲肤安全硅胶，有第三方质检报告可查；仅限年满18周岁成年人使用，生理期、孕期或有炎症破损期间请暂停使用哦～", "质检报告脱敏图",
             "质检铁证 + 守住合规红线", "旧版无质检铁证", 0.523),
            ("三、明确需求-输出产品价值", "【安全耐用总结】", "好充+好洗+质保兜底", "单品_T5价值总结",
             "只要避开双头C线、别泡水别用酒精烫，日常温水沐浴露30秒冲净，加上一年只换不修兜底，用着很省心～", "",
             "收拢技术细节为一句安心承诺", "新增", 0.355),
            ("四、专业权威：说服支持点", COMMON_GENUINE[0], COMMON_GENUINE[1], COMMON_GENUINE[2], COMMON_GENUINE[3], COMMON_GENUINE[4], COMMON_GENUINE[5], COMMON_GENUINE[6], COMMON_GENUINE[7]),
            ("", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_COUPON[0], COMMON_COUPON[1], COMMON_COUPON[2], COMMON_COUPON[3], COMMON_COUPON[4], COMMON_COUPON[5], COMMON_COUPON[6], COMMON_COUPON[7]),
        ],
    },
    {
        "tid": "T6", "sheet_name": "T6_跨款对比实拍党", "title": "任务6｜跨款对比/实拍验真与正品售后",
        "n": 229, "pct": 0.169, "cvr": 0.380,
        "red_alert": "F10求实拍/几个装仅25.5%🔴，急需无滤镜实拍与合规动图",
        "who": "1位货比三家、谨慎防踩雷的对比型买家",
        "what": "店内多款挑花眼、误以为一单两只、怕精修图照骗、纠结为什么比白牌贵",
        "how": "1句话做减法+明确1只装+发无滤镜手持实拍与合规负压动图+只讲可验证差异(不拉踩)",
        "strategy": "【深度思考与破局策略】①数据定位：整体38.0%，但求实拍/几个装仅25.5%🔴！②冰山真相：对比客需要顾问帮做减法；实拍客怕照骗且常把主图多角度看成2只装。③破局心法：1句话定位分流→立刻澄清1只装+发合规真机实拍→回应性价比质疑绝不拉踩，只讲材质/质检/售后可验证差异。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线提问】", "缩小对比范围", "单品_T6询问对比",
             "亲爱的，您目前主要是在这款和哪一款之间纠结呀？最看重纯体外、低噪还是异地玩法呢？", "",
             "先缩小对比范围，避免一次铺太多款让客户更晕", "新增", 0.380),
            ("二、共情沟通-拉近距离，建立信任", "【跨款对比】\n(F04·38.0%)", "1句话帮做减法", "单品_T6爆款对比",
             "款式多确实容易挑花眼！简单分：①纯体外不入体+轻巧上手+异地远程选本款；②想内外双攻/分体看分体款；③想深入伸缩+加温看伸缩款。您更想要纯体外还是带入体呀？", "750宽爆款对比卡",
             "只比客观事实不拉踩，二选一促拍板", "旧版大段文字看不清", 0.380),
            ("", "【实拍与1只装】\n(F10·25.5%🔴)", "明确1只装（消除误解）", "单品_T6只数澄清",
             "默认拍下是【1只装】哦，页面图里展示的是不同角度，不是两只～", "",
             "直接消除以为两只的误解，避免收货差评", "新增", 0.255),
            ("", "", "发无滤镜手持实拍 + 合规演示", "单品_T6真机实拍",
             "可以，我给您发无滤镜手持实拍，拿在手里就是掌心大小、含包装约120g；人体演示视频平台不允许发，给您合规的负压演示动图～", "无滤镜实拍+合规动图",
             "真机实拍破照骗顾虑，严守合规红线", "旧版缺合规素材", 0.255),
            ("", "", "衍生追问：为什么比别家几十块的贵？", "单品_T6性价比解释",
             "差别主要在材质、做工和售后：咱是品牌官方直发，有第三方质检报告可查，还有一年只换不修兜底，用着更放心～", "质检报告脱敏图",
             "不拉踩竞品，只讲可验证差异", "新增", 0.380),
            ("三、明确需求-输出产品价值", "【对比收口】", "官方直发+实拍一致", "单品_T6价值总结",
             "看完实拍对比就能放心啦，质感跟详情页一致，看您更中意单机款还是智能款～", "",
             "收拢对比情绪转向选版本", "新增", 0.380),
            ("四、专业权威：说服支持点", COMMON_GENUINE[0], COMMON_GENUINE[1], COMMON_GENUINE[2], COMMON_GENUINE[3], COMMON_GENUINE[4], COMMON_GENUINE[5], COMMON_GENUINE[6], COMMON_GENUINE[7]),
            ("", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_PRIVACY[0], COMMON_PRIVACY[1], COMMON_PRIVACY[2], COMMON_PRIVACY[3], COMMON_PRIVACY[4], COMMON_PRIVACY[5], COMMON_PRIVACY[6], COMMON_PRIVACY[7]),
            ("", COMMON_COUPON[0], COMMON_COUPON[1], COMMON_COUPON[2], COMMON_COUPON[3], COMMON_COUPON[4], COMMON_COUPON[5], COMMON_COUPON[6], COMMON_COUPON[7]),
        ],
    },
    {
        "tid": "T7", "sheet_name": "T7_优惠快递临门一脚", "title": "任务7｜价格优惠/赠品与快递履约临门一脚",
        "n": 176, "pct": 0.130, "cvr": 0.705,
        "red_alert": "高意向收口区(70.5%🟢)，全量配置强制原问答秒回防丢单",
        "who": "1位已决定购买、临下单前核对价格/赠品/快递/改地址/开票的买家",
        "what": "怕买贵没领券、怕赠品暴露隐私、怕快递慢或不在家、想改地址或开电子发票",
        "how": "强制原问答秒回优惠与保价+快递留余地+补齐改地址/延迟发货/不要赠品/开票全细节",
        "strategy": "【深度思考与破局策略】①数据定位：全品最高转化区(70.5%🟢)。②冰山真相：已过“买不买”阶段，最怕回复慢冷却冲动或履约细节没接住。③破局心法：强制原问答保秒回→快递承诺留操作空间不把话说死→补齐改地址、不要赠品、电子发票等高频收口问题直接锁单。",
        "rows": [
            ("一、提问：挖掘出用户任务", "【进线确认】", "确认版本与收货时间", "单品_T7快速确认",
             "亲爱的，看您准备拍单啦！选好版本了吗？大概哪天想收到，我帮您核最低价和发货时效～", "",
             "高意向不啰嗦，直接帮算价核时效", "新增", 0.701),
            ("二、共情沟通-拉近距离，建立信任", "【优惠与赠品】\n(C03·70.1%🟢)", "领券最低价与保价", "单品_T7优惠保价",
             COMMON_COUPON[3], COMMON_COUPON[4], COMMON_COUPON[5], COMMON_COUPON[6], 0.701),
            ("", "", "标配清单与支持不要赠品", "单品_T7配件赠品",
             "标配含主机+DC充电线+说明书，赠品同箱保密发；如因隐私不想收赠品，拍后告诉我帮您备注【不发赠品】（赠品不折现）～", "",
             "照顾极度隐私客“不要赠品”需求", "新增", 0.633),
            ("", "【快递与履约】\n(C02·79.7%🟢)\n(C08·100%🟢)", "默认快递与指定顺丰（留余地）", "单品_T7指定快递",
             "默认就近仓发主流快递，急用可以补差发顺丰；具体以仓库当天合作为准，我帮您备注～", "",
             "不把快递承诺说死，留仓库操作空间", "需强制原问答", 0.797),
            ("", "", "衍生追问1：未发货改地址 / 延迟发货", "单品_T7改地址",
             "还没发货都可以改，把订单号发我，我帮您改地址或备注延迟发货/放驿站快递柜～", "",
             "承接下单后的地址与时间变更", "新增", 1.000),
            ("", "", "衍生追问2：可以开电子发票吗？", "单品_T7开发票",
             "可以开电子发票，下单备注或拍后把抬头、税号发我就行～", "",
             "补齐开票高频收口问题", "新增", 0.444),
            ("三、明确需求-输出产品价值", "【临门一脚核对】", "隐私+正品+时效一次确认", "单品_T7收口确认",
             "全部给您核对好啦：空白无敏纸箱+面单「生活用品」+全新塑封，您直接拍下，有备注发订单号给我立刻登记！", "",
             "给足确定性推动立即付款", "新增", 0.825),
            ("四、专业权威：说服支持点", COMMON_WARRANTY[0], COMMON_WARRANTY[1], COMMON_WARRANTY[2], COMMON_WARRANTY[3], COMMON_WARRANTY[4], COMMON_WARRANTY[5], COMMON_WARRANTY[6], COMMON_WARRANTY[7]),
            ("五、增值服务与临门一脚", COMMON_CHARGE[0], COMMON_CHARGE[1], COMMON_CHARGE[2], COMMON_CHARGE[3], COMMON_CHARGE[4], COMMON_CHARGE[5], COMMON_CHARGE[6], COMMON_CHARGE[7]),
        ],
    },
]



def prepare(config):
    """Derive rates from counts. Tasks can overlap and need not cover the entire cohort."""
    def prose(v):
        if not isinstance(v, str) or not v.strip() or len(v) > 32767:
            raise ValueError("需要非空文字")
        return v

    def counts(n, converted, upper=None):
        if type(n) is not int or type(converted) is not int or not 0 <= converted <= n or not n:
            raise ValueError("需提供正整数会话数，成交会话数应介于 0 和会话数之间")
        if upper and (converted > upper[1] or n-converted > upper[0]-upper[1]):
            raise ValueError("明细计数与上级样本不一致")

    def rate(v):
        if type(v) not in (int, float) or not 0 <= v <= 1:
            raise ValueError("比例填写 0 到 1 的数值")
        return v

    def columns(row, size):
        if not isinstance(row, list) or len(row) != size:
            raise ValueError(f"需要 {size} 列")

    weeks = config['weeks']
    if not isinstance(weeks, list) or not weeks:
        raise ValueError("缺少调前周数据")
    labels = set()
    for row in weeks:
        columns(row, 3)
        if prose(row[0]) in labels:
            raise ValueError("周期重复")
        labels.add(row[0])
        counts(*row[1:])
    total = sum(w[1] for w in weeks)
    sales = sum(w[2] for w in weeks)
    meta = dict(name=prose(config['name']), window=prose(config['window']),
                phase1_target=rate(config['phase1_target']), final_target=rate(config['final_target']),
                n_total=total, overall_cvr=sales/total)
    tasks, names = {}, {'00_大盘与任务追踪图表'}
    for task in config['tasks']:
        for k in ('tid','sheet_name','title','who','what','how','strategy','red_alert'):
            prose(task[k])
        tid, name = task['tid'], task['sheet_name'].casefold()
        if tid in tasks or name in names or len(name)>31 or re.search(r"[\\/*?:\[\]]",name) or name.strip("'") != name:
            raise ValueError("任务码重复或工作表名称重复、过长、含非法字符")
        names.add(name)
        n, paid = task['n'], task['converted']
        counts(n, paid, (total, sales))
        if not task['rows']:
            raise ValueError("任务缺少话术")
        for i, row in enumerate(task['rows']):
            columns(row, 9)
            if not all(isinstance(x, str) and len(x)<=32767 for x in row[:8]):
                raise ValueError("话术前八列应为文字")
            for j in (2,3,4,6):
                prose(row[j])
            if not i:
                prose(row[0])
                prose(row[1])
            if row[8] is not None:
                rate(row[8])
        tasks[tid] = dict(task, pct=n/total, cvr=paid/n)
    scenes, codes = [], set()
    for sc in config['scenes']:
        code, tid = prose(sc['code']), sc['tid']
        if code in codes or tid not in tasks:
            raise ValueError("场景码重复或任务码不存在")
        codes.add(code)
        n, paid = sc['n'], sc['converted']
        counts(n, paid, (tasks[tid]['n'], tasks[tid]['converted']))
        scenes.append((code,tid,prose(sc['name']),n,n/total,paid/n,prose(sc['action'])))
    if not tasks or not scenes:
        raise ValueError("至少提供一个任务和一个追踪场景")
    conflicts = config.get('conflicts', [])
    for row in conflicts:
        columns(row, 4)
        for v in row:
            prose(v)
    return meta, weeks, list(tasks.values()), sorted(scenes,key=lambda x:x[5]), conflicts


def build_workbook(out_path: str, config=None):
    if config is None:
        meta, weeks, tasks, scenes, conflicts = PRODUCT_META, WEEKLY_DEMO, TASK_SHEETS, TOP10_RED_SCENES, CONFLICTS_DEMO
    else:
        meta, weeks, tasks, scenes, conflicts = prepare(config)
    # Only formulas constructed by this script may execute. Keep imported text literal.
    def write_cell(ws, row, column, value, formula=False):
        cell = ws.cell(row, column, value)
        if isinstance(value, str) and not formula:
            cell.data_type = 's'
        return cell

    def latest(row, columns):
        # Individual weeks are rates. Never average them or substitute the baseline.
        result = '""'
        for col in columns:
            result = f'IF(ISNUMBER({col}{row}),{col}{row},{result})'
        return '=' + result

    wb = openpyxl.Workbook()

    NAVY = PatternFill("solid", fgColor="1F4E79")
    GREEN_HDR = PatternFill("solid", fgColor="1E6B3A")
    SUB = PatternFill("solid", fgColor="EDF1F5")
    STAGE_FILL = PatternFill("solid", fgColor="D9E2F3")
    CAT_FILL = PatternFill("solid", fgColor="F2F6FC")
    PINK = PatternFill("solid", fgColor="FDECEF")
    WARN = PatternFill("solid", fgColor="FFF4D6")
    TRACK = PatternFill("solid", fgColor="EEF6EE")
    ZEBRA = PatternFill("solid", fgColor="FAFBFD")
    GRAY_BG = PatternFill("solid", fgColor="F7F7F7")

    WHITE_B = Font(name="PingFang SC", size=10, bold=True, color="FFFFFF")
    TITLE_F = Font(name="PingFang SC", size=12.5, bold=True, color="191D24")
    STAGE_F = Font(name="PingFang SC", size=10, bold=True, color="1F4E79")
    CAT_F = Font(name="PingFang SC", size=9.5, bold=True, color="1F2329")
    BODY_F = Font(name="PingFang SC", size=9.5, color="1F2329")
    CODE_F = Font(name="PingFang SC", size=9, bold=True, color="244B7A")
    GRAY_F = Font(name="PingFang SC", size=9, color="595959")
    PINK_B = Font(name="PingFang SC", size=9.5, bold=True, color="C92A49")
    AMBER_B = Font(name="PingFang SC", size=9.5, bold=True, color="B26A00")
    GREEN_B = Font(name="PingFang SC", size=9.5, bold=True, color="1E6B3A")
    BOLD_F = Font(name="PingFang SC", size=9.5, bold=True, color="1F2329")

    THIN = Side(style="thin", color="D8DEE6")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    WRAP_CTR = Alignment(wrap_text=True, vertical="center", horizontal="center")
    WRAP_ML = Alignment(wrap_text=True, vertical="center", horizontal="left")

    overall = meta["overall_cvr"]

    def cvr_style(cvr):
        if cvr is None:
            return SUB, GRAY_F
        if cvr < overall:
            return PINK, PINK_B
        if cvr < meta["final_target"]:
            return WARN, AMBER_B
        return TRACK, GREEN_B

    def merge_vertical(ws, col_idx, start_row, end_row):
        cur_start = start_row
        for row_i in range(start_row + 1, end_row + 2):
            val = ws.cell(row=row_i, column=col_idx).value if row_i <= end_row else "__END__"
            if val is not None:
                if row_i - 1 > cur_start:
                    ws.merge_cells(start_row=cur_start, start_column=col_idx, end_row=row_i - 1, end_column=col_idx)
                cur_start = row_i

    # --- Sheet 0: Dashboard & Automated Charts ---
    ws0 = wb.active
    ws0.title = "00_大盘与任务追踪图表"
    ws0.views.sheetView[0].showGridLines = True

    ws0.merge_cells("A1:M1")
    ws0["A1"] = f"{meta['name']}｜用户任务总览、周度大盘 & 话术调优效果追踪（自动化图表）"
    ws0["A1"].font = TITLE_F
    ws0["A1"].alignment = WRAP_ML
    ws0.row_dimensions[1].height = 28

    ws0.merge_cells("A2:M2")
    ws0["A2"] = (
        f"【严格口径】{meta['window']}｜严格纯售前 N={meta['n_total']}｜"
        f"全品当日成交率基线：{overall*100:.1f}%（一期目标 {meta['phase1_target']*100:.0f}% / 终期目标 {meta['final_target']*100:.0f}%｜按会话去重，任务可重叠）"
    )
    ws0["A2"].font = GRAY_F
    ws0["A2"].fill = SUB
    ws0["A2"].alignment = WRAP_ML
    ws0.row_dimensions[2].height = 42

    ws0.merge_cells("A4:M4")
    ws0["A4"] = "一、每项任务对应一张表。填入调后各周成交率，未测留空，变化按最新有数据周计算。"
    ws0["A4"].font = STAGE_F
    ws0["A4"].fill = STAGE_FILL
    ws0["A4"].alignment = WRAP_ML
    ws0.row_dimensions[4].height = 24

    th = ["任务码", "对应话术Sheet", "任务会话数", "占纯售前%", "调前基线\n当日成交率", "对比全品", "状态", "核心红灯诊断", "上线日", "调后W1", "调后W2", "调后W3", "调后W4", "调后最新\n成交率", "变化(pp)"]
    ws0.row_dimensions[5].height = 38
    for i, h in enumerate(th, 1):
        c = ws0.cell(row=5, column=i, value=h)
        c.fill = GREEN_HDR if i >= 9 else NAVY
        c.font = WHITE_B
        c.alignment = WRAP_CTR
        c.border = BORDER

    r = 6
    for t in tasks:
        cf, cfont = cvr_style(t["cvr"])
        tag = "🔴低于全品" if t["cvr"] < overall else ("🟡未达目标" if t["cvr"] < meta["final_target"] else "🟢高转化")
        ws0.row_dimensions[r].height = 48
        vals = [
            t["tid"], t["sheet_name"], t["n"], t["pct"], t["cvr"], f"=E{r}-{overall}", tag, t["red_alert"],
            "待填", None, None, None, None, latest(r,"JKLM"),
            f'=IF(NOT(ISNUMBER(N{r})),"待回填",(N{r}-E{r})*100)'
        ]
        for ci, v in enumerate(vals, 1):
            cell = write_cell(ws0, r, ci, v, ci in (6,14,15))
            cell.font = BOLD_F if ci <= 2 else BODY_F
            cell.border = BORDER
            cell.alignment = WRAP_CTR if ci not in (2, 8) else WRAP_ML
            if ci in (4, 5, 10, 11, 12, 13, 14): cell.number_format = "0.0%"
            elif ci == 6: cell.number_format = "+0.0%;-0.0%;0.0%"
            elif ci == 15: cell.number_format = "+0.0;-0.0;0.0"
            if ci in (5, 7): cell.fill, cell.font = cf, cfont
            elif ci >= 9: cell.fill = TRACK
        r += 1

    last_task = r - 1
    weekly = last_task + 3
    # Weekly trend
    ws0.merge_cells(f"A{weekly}:H{weekly}")
    ws0[f"A{weekly}"] = "二、全品周度当日成交率趋势（历史周 + 调后W1~W4追踪）"
    ws0[f"A{weekly}"].font = STAGE_F
    ws0[f"A{weekly}"].fill = STAGE_FILL
    ws0[f"A{weekly}"].alignment = WRAP_ML
    ws0.row_dimensions[weekly].height = 24

    wh = ["周期", "阶段", "纯售前会话", "当日下单", "全品当日成交率", "一期目标", "终期目标", "机器人命中率"]
    ws0.row_dimensions[weekly+1].height = 26
    for i, h in enumerate(wh, 1):
        c = ws0.cell(row=weekly+1, column=i, value=h)
        c.fill = GREEN_HDR if i == 8 else NAVY
        c.font = WHITE_B
        c.alignment = WRAP_CTR
        c.border = BORDER

    wr = weekly + 2
    for lbl, n, o in weeks:
        ws0.row_dimensions[wr].height = 21
        vals = [lbl, "调前历史", n, o, f'=IF(AND(COUNT(C{wr}:D{wr})=2,C{wr}>0,D{wr}>=0,D{wr}<=C{wr}),D{wr}/C{wr},"")' , meta["phase1_target"], meta["final_target"], None]
        for ci, v in enumerate(vals, 1):
            c = write_cell(ws0, wr, ci, v, ci == 5)
            c.font, c.border, c.alignment = BODY_F, BORDER, WRAP_CTR
            if ci in (5, 6, 7, 8): c.number_format = "0.0%"
            if wr % 2 == 0: c.fill = ZEBRA
        wr += 1
    for lbl in ["调后W1", "调后W2", "调后W3", "调后W4"]:
        ws0.row_dimensions[wr].height = 21
        vals = [lbl, "调后追踪", None, None, f'=IF(AND(COUNT(C{wr}:D{wr})=2,C{wr}>0,D{wr}>=0,D{wr}<=C{wr}),D{wr}/C{wr},"")', meta["phase1_target"], meta["final_target"], None]
        for ci, v in enumerate(vals, 1):
            c = write_cell(ws0, wr, ci, v, ci == 5)
            c.font, c.fill, c.border, c.alignment = (GREEN_B if ci <= 2 else BODY_F), TRACK, BORDER, WRAP_CTR
            if ci in (5, 6, 7, 8): c.number_format = "0.0%"
        wr += 1
    last_wr = wr - 1

    # TOP10 red scenes
    s_start = last_wr + 2
    ws0.merge_cells(f"A{s_start}:M{s_start}")
    ws0[f"A{s_start}"] = "三、细分场景「调前基线 vs 调后成效」重点追踪"
    ws0[f"A{s_start}"].font, ws0[f"A{s_start}"].fill, ws0[f"A{s_start}"].alignment = STAGE_F, STAGE_FILL, WRAP_ML
    ws0.row_dimensions[s_start].height = 24

    sh_r = s_start + 1
    sh = ["场景码", "所属任务", "细分场景名称", "调前会话", "占比%", "调前基线\n成交率", "状态", "上线日期", "调后W1", "调后W2", "调后W3", "调后W4", "调后最新\n成交率", "变化(pp)", "改造动作摘要"]
    ws0.row_dimensions[sh_r].height = 38
    for i, h in enumerate(sh, 1):
        c = ws0.cell(row=sh_r, column=i, value=h)
        c.fill = GREEN_HDR if i >= 8 else NAVY
        c.font, c.alignment, c.border = WHITE_B, WRAP_CTR, BORDER

    sr = sh_r + 1
    first_sr = sr
    for code, tid, name, cnt, pct, cvr, act in scenes:
        cf, cfont = cvr_style(cvr)
        ws0.row_dimensions[sr].height = 55
        vals = [code, tid, name, cnt, pct, cvr, "🔴低于全品" if cvr < overall else "达到全品基线", "待填", None, None, None, None, latest(sr,"IJKL"), f'=IF(NOT(ISNUMBER(M{sr})),"待回填",(M{sr}-F{sr})*100)', act]
        for ci, v in enumerate(vals, 1):
            c = write_cell(ws0, sr, ci, v, ci in (13,14))
            c.font, c.border = BODY_F, BORDER
            c.alignment = WRAP_CTR if ci not in (3, 15) else WRAP_ML
            if ci in (5, 6, 9, 10, 11, 12, 13): c.number_format = "0.0%"
            elif ci == 14: c.number_format = "+0.0;-0.0;0.0"
            if ci in (6, 7): c.fill, c.font = cf, cfont
            elif ci >= 8: c.fill = TRACK
        sr += 1

    # Conflicts
    cf_start = sr + 1
    ws0.merge_cells(f"A{cf_start}:M{cf_start}")
    ws0[f"A{cf_start}"] = "四、上线前事实冲突拍板清单"
    ws0[f"A{cf_start}"].font, ws0[f"A{cf_start}"].fill, ws0[f"A{cf_start}"].alignment = PINK_B, PINK, WRAP_ML
    ws0.row_dimensions[cf_start].height = 24
    cfr = cf_start + 1
    for title, detail, act, status in conflicts:
        ws0.row_dimensions[cfr].height = 62
        ws0.merge_cells(f"B{cfr}:G{cfr}")
        ws0.merge_cells(f"H{cfr}:K{cfr}")
        ws0.merge_cells(f"L{cfr}:M{cfr}")
        write_cell(ws0, cfr, 1, title).font = PINK_B
        write_cell(ws0, cfr, 2, detail).font = BODY_F
        write_cell(ws0, cfr, 8, act).font = BODY_F
        write_cell(ws0, cfr, 12, status).font = GREEN_B
        for ci in range(1, 14):
            cell = ws0.cell(row=cfr, column=ci)
            cell.border = BORDER
            cell.alignment = WRAP_CTR if ci in (1, 12) else WRAP_ML
            if ci == 1: cell.fill = PINK
            elif ci >= 12: cell.fill = TRACK
        cfr += 1

    # Keep unmatched customer questions visible without creating artificial tasks.
    backlog = cfr + 1
    ws0.merge_cells(f"A{backlog}:O{backlog}")
    heading = ws0.cell(backlog, 1, "五、未覆盖问法与复核记录｜每轮保留旧版，用同一组问法复测人工、机器人和页面")
    heading.fill, heading.font = STAGE_FILL, STAGE_F
    for i, label in enumerate(["日期", "证据代号", "脱敏问法", "所属任务", "场景或待判", "实际问题",
                               "人工作答", "机器人作答", "页面缺口", "修订前", "拟改版", "负责人",
                               "核准依据", "上线日期", "复测结果"], 1):
        cell = ws0.cell(backlog+1, i, label)
        cell.fill, cell.font, cell.alignment = NAVY, WHITE_B, WRAP_CTR
        for n in range(backlog+2, backlog+12):
            entry = ws0.cell(n, i)
            entry.border, entry.alignment, entry.number_format = BORDER, WRAP_ML, "@"
            ws0.row_dimensions[n].height = 46

    # 3 Live Charts
    ch1 = LineChart()
    ch1.title = "全品周度当日成交率趋势 vs 目标线"
    ch1.style = 10
    ch1.y_axis.number_format = "0%"
    ch1.add_data(Reference(ws0, min_col=5, max_col=7, min_row=weekly+1, max_row=last_wr), titles_from_data=True)
    ch1.set_categories(Reference(ws0, min_col=1, min_row=weekly+2, max_row=last_wr))
    ch1.width, ch1.height = 16, 9
    ws0.add_chart(ch1, "Q42")

    ch2 = BarChart()
    ch2.type = "col"
    ch2.title = "用户任务：调前基线 vs 调后最新成交率"
    ch2.style = 10
    ch2.y_axis.number_format = "0%"
    ch2.add_data(Reference(ws0, min_col=5, min_row=5, max_row=last_task), titles_from_data=True)
    ch2.add_data(Reference(ws0, min_col=14, min_row=5, max_row=last_task), titles_from_data=True)
    ch2.set_categories(Reference(ws0, min_col=1, min_row=6, max_row=last_task))
    ch2.width, ch2.height = 15, 8.5
    ws0.add_chart(ch2, "Q4")

    ch3 = BarChart()
    ch3.type = "bar"
    ch3.title = "细分场景：调前基线 vs 调后成效"
    ch3.style = 10
    ch3.x_axis.number_format = "0%"
    ch3.add_data(Reference(ws0, min_col=6, min_row=sh_r, max_row=sr - 1), titles_from_data=True)
    ch3.add_data(Reference(ws0, min_col=13, min_row=sh_r, max_row=sr - 1), titles_from_data=True)
    ch3.set_categories(Reference(ws0, min_col=3, min_row=first_sr, max_row=sr - 1))
    ch3.width, ch3.height = 15, 10.0
    ws0.add_chart(ch3, "Q22")

    for i, w in enumerate([16, 24, 24, 12, 15, 13, 16, 32, 13, 12, 12, 12, 13, 14, 28], 1):
        ws0.column_dimensions[get_column_letter(i)].width = w
    ws0.freeze_panes = "A6"
    rates = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
    rates.showErrorMessage = True
    rates.error = "请输入百分比或 0 到 1 的小数"
    ws0.add_data_validation(rates)
    rates.add(f"J6:M{last_task}")
    rates.add(f"I{first_sr}:L{sr-1}")
    rates.add(f"H{weekly+2}:H{last_wr}")

    # --- Task Sheets T1..T7 ---
    task_headers = ["一、对话阶段", "二、用户场景/顾虑", "三、细分场景与衍生追问", "团队快捷编码", "候选话术（核准后使用）", "配套图文/素材", "设计逻辑（为什么这么写）", "现有旧话术漏洞", "当前场景\n当日成交率", "调后最新\n成交率"]
    col_wt = [16, 18, 22, 18, 46, 18, 28, 20, 12, 11]

    for t in tasks:
        ws = wb.create_sheet(t["sheet_name"])
        ws.views.sheetView[0].showGridLines = True
        diff = (t["cvr"] - overall) * 100
        sign = "+" if diff >= 0 else ""

        ws.merge_cells("A1:J1")
        ws["A1"] = (
            f"用户任务库｜{t['title']}｜任务会话：{t['n']}（占纯售前 {t['pct']*100:.1f}%）｜"
            f"本任务当日成交率：{t['cvr']*100:.1f}%（vs 全品 {overall*100:.1f}%：{sign}{diff:.1f}pp）\n"
            f"(Who) {t['who']}\n(What) {t['what']}\n(How) {t['how']}"
        )
        ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = STAGE_F, STAGE_FILL, WRAP_ML
        ws.row_dimensions[1].height = 64

        ws.merge_cells("A2:J2")
        write_cell(ws, 2, 1, t["strategy"])
        ws["A2"].font = Font(name="PingFang SC", size=9.5, bold=True, color="7A4300")
        ws["A2"].fill, ws["A2"].alignment = WARN, WRAP_ML
        ws.row_dimensions[2].height = 46

        ws.row_dimensions[3].height = 30
        for idx, h in enumerate(task_headers, 1):
            c = ws.cell(row=3, column=idx, value=h)
            c.fill = GREEN_HDR if idx >= 9 else NAVY
            c.font, c.alignment, c.border = WHITE_B, WRAP_CTR, BORDER

        r = 4
        for stage, cat, sub, code, script, mat, logic, old_bug, cvr_val in t["rows"]:
            cf, cfont = cvr_style(cvr_val)
            vals = [stage or None, cat or None, sub, code, script, mat, logic, old_bug, cvr_val, None]
            est_lines = max(len(script) // 28 + script.count("\n") + 1, len(logic) // 18 + 1, 2)
            ws.row_dimensions[r].height = max(38, min(115, est_lines * 15.5))
            for col_i, v in enumerate(vals, 1):
                cell = write_cell(ws, r, col_i, v)
                cell.border = BORDER
                if col_i == 1: cell.font, cell.fill, cell.alignment = STAGE_F, STAGE_FILL, WRAP_CTR
                elif col_i == 2: cell.font, cell.fill, cell.alignment = CAT_F, CAT_FILL, WRAP_CTR
                elif col_i == 3:
                    cell.font = BOLD_F if "衍生追问" not in sub else BODY_F
                    cell.alignment = WRAP_ML
                    if r % 2 == 0: cell.fill = ZEBRA
                elif col_i == 4:
                    cell.font, cell.alignment = CODE_F, WRAP_CTR
                    if r % 2 == 0: cell.fill = ZEBRA
                elif col_i == 5:
                    cell.font, cell.alignment = BODY_F, WRAP_ML
                    if r % 2 == 0: cell.fill = ZEBRA
                elif col_i == 6:
                    cell.font, cell.alignment = GRAY_F, WRAP_CTR
                    if r % 2 == 0: cell.fill = ZEBRA
                elif col_i == 7:
                    cell.font, cell.alignment = BODY_F, WRAP_ML
                    if r % 2 == 0: cell.fill = ZEBRA
                elif col_i == 8:
                    cell.font, cell.fill, cell.alignment = GRAY_F, GRAY_BG, WRAP_ML
                elif col_i == 9:
                    cell.fill, cell.font, cell.alignment = cf, cfont, WRAP_CTR
                    cell.number_format = "0.0%"
                elif col_i == 10:
                    cell.fill, cell.font, cell.alignment = TRACK, GREEN_B, WRAP_CTR
                    cell.number_format = "0.0%"
            r += 1

        merge_vertical(ws, 1, 4, r - 1)
        merge_vertical(ws, 2, 4, r - 1)
        for i, w in enumerate(col_wt, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = "E4"

    wb.save(out_path)
    print(f"Saved: {out_path} ({len(wb.sheetnames)} sheets)")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build Single-Product User Task Library Excel Workbook")
    parser.add_argument("--output", default="./single_product_task_library_demo.xlsx", help="Output .xlsx path")
    parser.add_argument("--input", type=Path, help="Local JSON, see scripts/input.example.json")
    args = parser.parse_args()
    if args.input and args.input.resolve() == Path(args.output).resolve():
        parser.error("输入和输出不能同名")
    try:
        config = json.loads(args.input.read_text(encoding="utf-8-sig")) if args.input else None
        if args.input and not isinstance(config, dict):
            raise ValueError("输入应为 JSON 对象")
        build_workbook(args.output, config)
    except (ValueError, TypeError, KeyError, OSError) as exc:
        parser.error(str(exc))
