#!/usr/bin/env python3
"""Build printable A4 module checklists pack:
  1. checklists.html (Interactive filter + auto-fill site/date + one-click A4 print)
  2. templates/JBC各模块可打印A4检查清单套装.pdf (Verified 10-page A4 print-ready PDF)
"""
import os, html, json, subprocess

ROOT = "/Users/fredchan/Sites/JBC-event-organizer"
CHECKLISTS_HTML = os.path.join(ROOT, "checklists.html")
CHECKLISTS_PDF = os.path.join(ROOT, "templates", "JBC各模块可打印A4检查清单套装.pdf")
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

SHEETS = [
    {
        "code": "CL-01",
        "module": "看场与布场组",
        "short": "看场踩点",
        "color": "#1D63DC",
        "timing": "T-6 周 ~ T-4 周 · 实地看场评估",
        "title": "JBC 看场踩点 15 项必核检查表",
        "subtitle": "对照场馆实景逐项实测并拍照留档，确认满足 3–4 ㎡/人 + 500 ㎡ 领队区基准后再签约",
        "guide": {
            "do": "带卷尺、测速手机实地走遍馆内外，按「面积地面→舞台强电→消防卸货→房间卫生间→停车雨天安保」顺序实测拍照，拿齐 CAD 后再签约。",
            "watch": "净面积按 3–4 ㎡/人 + 500 ㎡ 领队区算（扣看台/柱子）；必测无线麦断频、信号屏蔽与 T-1 布场档期，顺手拍地库/地铁入场引导视频。",
            "sync": "外联场馆工程、物业与安保；对内向项目总负责人提交实测表、CAD 与照片，同步搭建公司出图。",
        },
        "redline": "必须拿到精确 CAD 平面图并实测净面积；严禁忽略地胶起皱、消防栓位置、无线麦频段干扰与雨天集结避雨方案。",
        "items": [
            ("净可用面积与 CAD 图", "扣除看台、篮球架、立柱与死角后满足 3–4 ㎡/人 + 500 ㎡ 领队区；索取精确 CAD 电子图。"),
            ("地面材质与地胶状态", "确认木地板是否须铺地毯保护；挑战地图铺设区地面平整干燥、无起皱翘边地胶。"),
            ("T-1 进场布场档期", "书面确认允许 T-1 至少提前半天至一天进场铺毯、搭建与粘贴图纸，明确最晚施工时间。"),
            ("舞台与电子大屏尺寸", "实测舞台长宽高、大屏分辨率/宽高比（如 8×4m）及起算高度（地面起算还是舞台面起算）。"),
            ("电源分布与 380V 接口", "标记墙插、立柱隐藏插座与强电箱点位，核实控台、成统中心与高组别集中充电区供电余量。"),
            ("消防栓与安全出口", "标清全部消防栓（综合服务台须避让 ≥ 2m）与消防通道禁堵线，核对疏散门开启方向。"),
            ("卸货通道与货梯尺寸", "实测货车限高/限行时段、卸货区至主厅动线、货梯门宽与承重（无货梯则评估人力搬运）。"),
            ("核心功能房间配套", "确认独立封闭学术物料室、志愿者存包室、裁判长午间固定会议室、家长等候/观摩区。"),
            ("场内外卫生间配置", "核实场内及场外（检录前可用）卫生间位置、坑位数、指示动线及卫生纸补给责任方。"),
            ("音响抗干扰与网络信号", "现场实测馆内无线麦是否串频断音（不行即单租）；测试 5G/Wi-Fi，确认无信号抑制器。"),
            ("停车与公共交通动线", "核实地下车库入口/收费、大巴停放位与地铁步行路线，同步录制入场引导短视频素材。"),
            ("雨天应急集结预案", "评估场外集结区遮雨能力；提前与馆方约定暴雨时允许队伍提前入内场避雨的触发条件。"),
            ("餐饮与饮水管理政策", "明确场馆是否允许外带简餐、指定用餐区位置及各楼层热水/直饮水点位分布。"),
            ("安保保洁与报备周期", "确认公安/消防大型活动报备时限、场馆方配备安保与保洁人数及垃圾清运责任界定。"),
            ("公众险与 T-1 夜间安保", "核验场馆公众责任险范围、T-1 晚间器材留场安保闭馆机制及 T-0 最早开门时间。"),
        ],
    },
    {
        "code": "CL-02",
        "module": "布场与安全组",
        "short": "T-1布场安全",
        "color": "#0F766E",
        "timing": "T-1 完工验收 & T-0 开场前 60 分钟双重勾选",
        "title": "T-1 布场完工与场地安全验收检查单",
        "subtitle": "由项目总负责人带队，逐项实查地面保护、强电盖板、隔离防线与三段式导视落位",
        "guide": {
            "do": "T-1 搭建完工由总负责人带队按「入口→地面舞台→强电隔离→导视保洁」拉网走查并当场整改；T-0 开场前 60 分钟复查无新增隐患再开馆。",
            "watch": "俯身清查遗留刀片/钉子/扎带头；通道线缆 100% 覆盖线板；服务台避消防栓 ≥ 2m；室外道旗禁旋转下横杆；标牌按三段编号反向盘点。",
            "sync": "现场整改直连搭建工长与场馆电工/保洁；重大安全或延期风险立即上报项目总负责人决策。",
        },
        "redline": "施工刀片/钉子清场、通道强电覆过线盖板、室外道旗禁带旋转下横杆、消防栓 2m 避让为绝对安全红线，一项不过不得开馆。",
        "items": [
            ("入口通道完全畅通", "主入口、检录口及内部主通道无堆放纸箱、架子或遮挡物，通行宽度满足高峰人流。"),
            ("地面平整与地毯粘牢", "入口及全场地面无凹凸绊脚点，所有地毯接缝用宽布基胶带压实粘牢无翘边。"),
            ("危险施工遗留物清场", "全场俯身巡检，彻底清除搭建遗留的美工刀片、螺丝钉、铁丝与尖锐扎带剪头。"),
            ("木地板与铁马防划保护", "舞台下方铺设保护地毯/木板，铁马脚垫及重型器材接触地面均已做好防划伤隔离。"),
            ("舞台防滑与吉祥物站位", "舞台上下台阶踏步稳固防滑、边缘贴警示条；吉祥物摆放处于舞台大合影构图框内。"),
            ("室外物料配重与防风", "室外背景板、道旗、立屏均用配重水袋或木质加重座固定；严禁使用带旋转下横杆道旗。"),
            ("强电绝缘与过线盖板", "电箱接线绝缘规范、桌下插排无过载串联；所有过人通道线缆 100% 覆盖重型过线盖板。"),
            ("综合服务台合规落位", "综合服务台避让消防栓 ≥ 2 米；台号标牌清晰，已配齐独立专用广播话筒并试音正常。"),
            ("凹字形双层隔离与应急口", "出入口凹字形铁马 + 外层一米线双层隔离就位；超长隔离带已预留可快拆应急通道口。"),
            ("高组别充电区与维修区", "新秀/进阶/高手集中充电带通电正常；A/B/C/D 维修区四面立柱高辨识度标牌落位。"),
            ("工作人员快速通道隔离", "内部工作人员专用快速通道畅通无阻，入口已悬挂醒目「访客禁止通行」大号标牌。"),
            ("场内分色立柱与软围挡", "各级别分色四面立柱（启蒙绿/探索蓝/入门红/新秀紫/进阶橙）及弹性 A 字板「挑战区」围挡就位。"),
            ("核心导视与三段式盘点", "卫生间/颁奖区/维修区/退场口高挂大箭头指示牌清晰；按三段式标牌编号反向盘点零漏摆。"),
            ("保洁垃圾桶与耗材到位", "各功能区大号垃圾桶摆放充足；场馆内外卫生间卫生纸存量已核查补足并明确巡补频次。"),
            ("T-1 闭馆留守与交接", "贵重器材入库锁闭，与场馆夜间安保确认巡查机制及 T-0 次日开门联络人电话。"),
        ],
    },
    {
        "code": "CL-03",
        "module": "学术与物料组",
        "short": "学术与道具",
        "color": "#7C3AED",
        "timing": "T-1 场地铺设 & 物料装箱出库验收",
        "title": "学术场地铺设与裁判道具分装核查单",
        "subtitle": "确保挑战图纸尺寸无误、十字单元精准编号、每袋裁判道具按上下午并集零漏装",
        "guide": {
            "do": "到货先开箱实测图纸与道具规格 → 按布场图网格铺图贴号 → 按分装表配齐每名裁判双面编号纸袋 → 摆齐补料桌、进度码与备用打印。",
            "watch": "编号贴场地远端避开启动区；跨级裁判黄标行配齐两级道具；飞叠杯防异形、纸盒严守 5cm、易拉罐封盖且按 4 罐/袋 + 机动池备足。",
            "sync": "铺图协同布场组与换图机动员；裁判包、任务单与计分单逐箱点数交接给分区裁判长与志愿者统筹。",
        },
        "redline": "图纸必须开箱实测尺寸；编号严禁贴在启动区边缘；飞叠杯防异形、纸盒严守 5cm、易拉罐须提前封盖。",
        "items": [
            ("图纸开箱实测尺寸", "印刷厂到货立即抽箱实测各级别图纸长宽比例，杜绝整批印小直到布场才发现。"),
            ("图纸数量与平整度验收", "全场铺设图纸数量与布场总图 100% 一致，纸面平整无折皱，用 5cm 无痕胶带粘牢四角及边线。"),
            ("远端贴号避开启动区", "队伍编号贴在场地远端外沿（严禁贴在启动区边缘防跪坐蹭破）；多场次预串胶带一次贴齐。"),
            ("十字站位与矮凳编号", "标准 4 块场地居中配 1 张带编号裁判凳，矮凳编号与布场图裁判号位 100% 对应。"),
            ("学术物料室独立封闭", "学术物料与道具存放在独立可锁房间（绝不与综合服务台混放），通道便于分装补给。"),
            ("立式纸袋双面大号编号", "每名裁判配独立立式纸袋，正反双面贴超大裁判编号，按上下午执裁级别并集最大值配齐道具。"),
            ("跨级换场裁判黄标复核", "对照《裁判物料分装表》亮黄行，逐袋复核上下午跨级裁判是否已配齐两个级别的全部道具。"),
            ("道具规格抽检与备品池", "飞叠杯抽检剔除异形杯；纸盒实测严守 5cm 高度；易拉罐已封盖并按 4 罐/袋 + 分区机动池备足。"),
            ("任务单与计分单一一对应", "1 种任务单严格对应 1 种计分单（右上角印独立页码与裁判号）；印好场次标不手写，+15%~20% 备印。"),
            ("分区立柱进度二维码", "现场标签机打印各分区专属进度二维码贴在分区立柱上，并逐个扫码实测可正常打开。"),
            ("备用打印与应急文具", "备用打印机 + 专用电脑开机联网测试打印通过；足量纸巾、剪刀、胶带、签字笔(+50%)入箱。"),
            ("学术补料桌与换图机动员", "中央主通道学术补料桌摆齐备用图、硬底板与高耗道具；1–2 名换图机动员专职对接布场方。"),
            ("计时器配发与高损耗小件核查", "确保每位执裁志愿者配发大屏厨房计时器（严禁用手机计时防没电中断）；核对计时器/乒乓球/EVA 方块/检录贴(+10%~20%)、板夹/白板笔(+5%~10%)及备用 7 号电池齐备。"),
            ("物料出库逐箱点数签收", "所有学术与道具箱交接由本模块负责人现场逐箱开箱点数签收，留存领用清单。"),
        ],
    },
    {
        "code": "CL-04",
        "module": "报名与志愿者组",
        "short": "报到与志愿者",
        "color": "#0284C7",
        "timing": "T-1 晚间预分装 & T-0 07:30–09:00 到岗",
        "title": "报到处、领队对接与志愿者到岗核查单",
        "subtitle": "落实大机构分校预装、号码布规范印号、提前 15 分钟签到与个人换场精准查询",
        "guide": {
            "do": "T-1 提前扣好挂绳、按校区预装 50 人以上机构蓝袋并点数纪念品 → T-0 提前 15 分钟完成志愿者签到、发马甲对讲机及机构顺畅领袋。",
            "watch": "确认财务与总控名单闭环唯一；号码布只印清晰队伍编号；严禁 V1 新裁判跨 3 级；群名统一改「姓名+编号」，换场前 10 分钟重发查询页。",
            "sync": "名单异动/补报只走总控唯一台账；志愿者缺岗替补与换场联动各分区裁判长与秩序组长。",
        },
        "redline": "号码布必须印队伍编号（严禁印学生姓名）；严禁安排 V1 新裁判同时跨 3 个级别执裁；胸牌挂绳须在 T-1 提前扣好。",
        "items": [
            ("总控唯一数据源核账闭环", "报名前收款账号与最终总控报名数据完成财务核账闭环，所有模块共享同一份最新版本名单。"),
            ("大机构按校区预分装蓝袋", "50 人以上大机构提前核实分校并按校区打好蓝色分装袋，正面贴队名/级别、背面贴队员姓名。"),
            ("号码布规范印制核验", "抽检号码布确认印制清晰队伍编号（禁止印学生姓名妨碍检录与 AI 找图）且预留领队电话栏。"),
            ("领队包与胸牌提前预装", "领队胸牌全部在 T-1 提前扣好高亮挂绳；家长一次性观摩凭证、布场图、日程单入袋无缺。"),
            ("《领队须知包》线上触达", "寻位查询码、交通停车入场短视频、观摩开放时间、自带装备清单与违规定位红线已全员推送。"),
            ("志愿者提前 15 分钟签到", "按「8:30 到岗、8:15 报到」节奏核验全员签到率，缺岗立即启用机动替补名单顶上。"),
            ("志愿者存包与纪念品清点", "志愿者存包区桌椅及号牌就位；志愿者纪念徽章、证书提前逐个点数，确保零漏发。"),
            ("各色马甲清点与 +20 余量", "裁判红马甲、秩序绿马甲、成统黄马甲及学生白马甲逐色清点，各色均预留 ≥ 20 件机动余量。"),
            ("微信群统一实名编号", "核查裁判与志愿者工作群昵称已统一改为「姓名+编号」（如 张伟-012），紧急寻人一秒定位。"),
            ("V1 新手单组别保护核查", "复核排班表确认无 V1 初次参与志愿者同时跨 3 个级别执裁，单岗职责配备一页纸说明书。"),
            ("个人分场次查询页发送", "多场次志愿者个人换场查询页已发群验证可查，并设定下一场开场前 10 分钟重发提醒。"),
            ("全员对讲机满电通联", "按模块分频道发放满电对讲机（总裁判长配双机不混频），开场前逐频段试呼确认信号清晰。"),
            ("饮水点位与志愿者餐票", "核实矿泉水总箱数及各楼层/各区摆放点位到位；确认自助午餐 90% 保底报数、餐票与用餐区。"),
        ],
    },
    {
        "code": "CL-05",
        "module": "秩序与安保组",
        "short": "秩序与安保",
        "color": "#059669",
        "timing": "T-0 全天（入场 / 挑战中 / 退场交接）",
        "title": "秩序管控、安全护送与动线疏导检查单",
        "subtitle": "守住双层隔离与领队准入边界，做好维修/如厕护送与退场安全交接",
        "guide": {
            "do": "开场守凹字形出入口防对冲 → 发题时逐区清场让领队退离隔离带 → 全程巡查防隔栏指导并护送维修/如厕 → 退场按门号核验领队带出。",
            "watch": "全员熟记《领队可入场情形清单》统一口径；裁判绝不离岗，护送全由绿马甲承担；遇激动家长微笑引至服务台，切勿在孩子面前争吵。",
            "sync": "走散与争议移交综合服务台/总仲裁；维修护送对接维修区；大客流/雨天应急口听指挥中心统一调度。",
        },
        "redline": "退场必须由领队核验带出；严禁家长或领队在隔离栏外喊话/招手指导；裁判绝不离岗，一切场外护送由绿马甲承担。",
        "items": [
            ("凹字形出入口单向值守", "入口、出口双通道绿马甲定点值守，严防进退场对冲；双入口并行活动须用超大字防混流。"),
            ("领队可入场情形书面化", "全员手握并熟记《领队可入场情形清单》，杜绝不同点位口径不一引发家长或领队争执。"),
            ("任务发布清场闭环确认", "任务发布第二步时逐区清场，向裁判长确认最后一名领队离开挑战区隔离带后再发题。"),
            ("隔离栏外防指导巡查", "沿铁马与一米线高频流动巡查，温和制止隔离栏外喊话、打手势或招手唤学生至场边提示行为。"),
            ("维修区绿马甲专人护送", "队员零件损坏时由本区绿马甲全程护送往返 A/B/C/D 维修区，确保一线裁判绝不离开执裁位。"),
            ("如厕护送与低龄报备", "队员中途急需上厕所由秩序员护送往返；低龄限时搭建中断需重计时，须报总仲裁统一审批。"),
            ("家长观摩层准时放行", "严格按公告时间（如上午 10:15 / 下午 14:15）开放家长观摩区，查验一次性打孔观摩凭证。"),
            ("四条核心通道零阻塞", "持续巡检前往卫生间、颁奖区、维修区与退场出口的四条核心通道，即时清理滞留行李与人群。"),
            ("精准退场门号与领队交接", "全员熟知各分区对应退场门号；学生离场须由对应领队核验身份后带出，严禁低龄儿童独自出馆。"),
            ("走散儿童寻人应急流程", "发现走散孩子立即护送至综合服务台安抚，核对号码布领队电话并用专用广播话筒通知领回。"),
            ("情绪激动家长柔性疏导", "遇家长情绪激动冲场或规则质疑，微笑隔绝并引流至服务台/沟通区交总仲裁，绝不在孩子面前争吵。"),
            ("暴雨/大客流应急口演练", "熟知超长隔离带快拆应急口位置及雨天提前放行避雨动线，听从指挥中心统一调度开启。"),
            ("全馆清场防物品遗落", "每场结束与闭馆前分区拉网巡检，回收遗落器材箱、平板与水杯统一交综合服务台登记招领。"),
        ],
    },
    {
        "code": "CL-06",
        "module": "学术与总裁判长",
        "short": "裁判长与执裁",
        "color": "#DC2626",
        "timing": "T-0 开场前 / 挑战执裁中 / 午间复盘",
        "title": "裁判长控场与一线执裁标准核查单",
        "subtitle": "严守任务发布四步铁律、单轮执裁 8 步流程与公平轮转原则，确保零争议执裁",
        "guide": {
            "do": "岗前按 jbc-scoring-sheet.itccc.app 统一计分单培训并校对手卡 → 按四步铁律开场 → 5 分钟公平轮转执裁 → 分批交单并开午间复盘会。",
            "watch": "只按当场书面任务单判，禁凭惯例加要求；严禁连给某队多次机会；表头四要素+纯数字裁判号（不加J）；坚持「先签字、再发贴纸、后放行」。",
            "sync": "换图呼换图机动员（不扰总裁判长）；一切加时、重计、调组与规则争议只报总仲裁唯一审批并入总控台账。",
        },
        "redline": "只按当场书面任务单判定（禁止凭惯例加要求）；严禁连给某队多次机会；总仲裁为全部特殊处理的唯一审批口。",
        "items": [
            ("计分单填写标准培训", "岗前按 jbc-scoring-sheet.itccc.app（A–F 手写示范与 9 分钟视频）统一口径：表头四要素、纯数字裁判号、编号由小到大预填。"),
            ("裁判长手卡逐字校对", "开场前自查手卡上的日期、场次、各级别获奖门槛及任务单编号，确保口播与实物 100% 一致。"),
            ("任务发布四步铁律执行", "严格按「①先讲获奖门槛 → ②领队全部退场 → ③发题讲解并让队员复述 → ④统一倒计时」执行。"),
            ("三号核验与单轮 8 步流程", "每轮开始前核对号码布/记分单/机器人号一致，确认驱动轮与启动区边界，执行 1分/30秒/10秒倒数。"),
            ("严格 5 分钟公平轮转", "按队号轮流每队每轮最多 5 分钟（启蒙A 10分/B 4分），严禁连给某队多次机会；全自主已出发须等跑完。"),
            ("白纸黑字判例红线", "全体裁判仅以当场书面任务单文字为准，规则未禁止即可为，严禁凭往年印象自行附加条件。"),
            ("总仲裁唯一特批与入账", "分区裁判长不私自特批加时或豁免；一切调组（原号不变）、补报、重计须总仲裁审批并入总控台账。"),
            ("换图呼叫专线不扰总裁", "图纸破损/起皱先稳住队伍，通过换图专线呼换图机动员 3 分钟内更换并补时，不占用总裁判长频道。"),
            ("分批定时交单严禁压单", "新秀/进阶/高手区由裁判长助理分批定时向成统前置桌交单，严禁全部轮次结束一次性压单。"),
            ("特殊单据规范标注", "未完成或弃权必须写数字「0」（严禁留空）；队伍缺勤须交标「-1」空单；合并/拆分须双单互注。"),
            ("正向鼓励与双方签字", "完成任务后由队员代表与裁判双方核对签字确认；未成功时给予温暖正向鼓励，保护孩子自信。"),
            ("午间裁判长碰头会复盘", "利用 75–90 分钟午休在固定会议室同步午餐与上午判例复盘，杜绝上午争议延续至下午。"),
            ("场尾整理与核单闭环", "倒计时结束后指导队员整理散落纸张与易拉罐，核清场地号/裁判号/奖等勾选后再交前置桌。"),
        ],
    },
    {
        "code": "CL-07",
        "module": "成绩统计组",
        "short": "成绩统计闭环",
        "color": "#D97706",
        "timing": "T-0 开场前 / 收单录入中 / 发布前强检",
        "title": "成绩统计“零错漏”闭环与发布前 6 红线核查单",
        "subtitle": "落实前端初检、收单即扫、半天分桶、录复分离与系统数据强校验，守住零错漏底线",
        "guide": {
            "do": "开场前测供电、平板与拆分区视图 → 前置桌 4 项初检并带框打勾 → 半天分袋 + 10–20 队分桶双人唱录 → 另一组独立复核 → 过 6 红线放行。",
            "watch": "录入完成 ≠ 复核完成（严禁同人勾选）；上下午绝不混袋；缺单只画圈交助理催收、录入员不离岗；证书姓名用标准黑体；断网切离线表不停摆。",
            "sync": "缺单/错填催收对接各区裁判长助理；调组/补报对接总控台账；成绩对外发布前报项目总负责人与总仲裁签放。",
        },
        "redline": "录入完成 ≠ 复核完成！成绩/喜报/证书对外发布前，必须以系统实时数据逐条通过文末【发布前 6 条硬红线】，严禁凭口头放行。",
        "items": [
            ("独立连片成统区供电测试", "独立连片桌椅（2 人 1 桌）就位，独立专线布电与桌面插排全部通电带载测试通过。"),
            ("前置桌硬件与工具就位", "带框数字核对表、平板收单进度屏、快劳夹、分桶纸箱与半天收纳袋齐备。"),
            ("线上系统视图与离线备表", "大组别按物理小区拆视图，新增排底不跳行，保留「未到场」可见；本地离线校验公式表测试通过。"),
            ("前置桌 4 项初检把关", "对照 jbc-scoring-sheet.itccc.app 核验：表头四要素（纯数字裁判号）、队伍编号顺排、单横线划改简签、队员签字与奖等勾选。"),
            ("带框核对与助理定向催单", "收齐一单在带框数字表打 ☑，缺单/缺页立即画 ◯ 交由裁判长助理定向催收，录入员固守机位不离岗。"),
            ("带框核对与实时追踪", "单据初检通过后立即在《带框数字核对表》打 ☑ 并同步前置桌平板进度屏，确保缺单秒查。"),
            ("半天小循环上下午绝不混袋", "上午单据单独装袋、排序、录入、复核并在袋外签字闭环后，再开启下午场收纳袋。"),
            ("10–20 队动态分桶双人唱录", "按号段粗分桶（1–20 / 21–40…），采用「1 人唱纸单 + 1 人录屏显」搭档逐桶消化。"),
            ("录入与独立交叉复核分离", "录入员点击「已录入」严禁同点「已复核」；须由另一组人员持原始纸单独立交叉复核 0 分项与勾选项。"),
            ("仪表盘待录张数红黄预警", "成统核心紧盯待录单据张数，触黄线查瓶颈、触红线（如 ≥50 单）立即从完工小组调兵增援。"),
            ("【发布红线①②】清零检查", "系统筛选「挑战中」队伍数 = 0；所有未完成/弃权挑战均已补填数字「0」（严禁留空）。"),
            ("【发布红线③④】缺单与归袋", "全场缺单与缺勤「-1」空单 100% 闭环；纸质原始单据按场次/组别排序归袋且袋外签字封存。"),
            ("【发布红线⑤】全量双人复核", "确认全部模块与小区 100% 完成独立交叉复核并在系统标记「已复核」，无遗漏尾单。"),
            ("【发布红线⑥】证书字体核验", "证书姓名栏强制使用标准黑体（防艺术字库缺失生僻字空白/乱码），全称与机构名抽检无误。"),
        ],
    },
    {
        "code": "CL-08",
        "module": "仪式与颁奖组",
        "short": "仪式与颁奖",
        "color": "#BE185D",
        "timing": "T-1 彩排准备 & T-0 全天仪式/颁奖/摄影",
        "title": "仪式播报、颁奖分流通道与摄影全覆盖检查单",
        "subtitle": "打造高仪式感、零拥堵、零冒领且 100% 队伍出片的荣誉体验",
        "guide": {
            "do": "T-1 提前拆奖牌袋竖装入盒、核 6 套手卡并彩排翻页试音 → T-0 准点播报与倒计时 → 启分奖等立柱一米线发奖并落实摄影 1 对 1 跟拍划勾。",
            "watch": "一等奖拆设「启蒙/探索/入门」双通道分流；分散颁奖当场回收已拍照贴纸防冒领；巡游旗不提前穿杆；双语字幕用人工 PPT；喔图按区建相册。",
            "sync": "播报计时紧跟总裁判长口令；开奖前确认成统组 6 条红线放行；颁奖区通道秩序协同秩序组绿马甲维护。",
        },
        "redline": "奖牌必须在 T-1 提前拆塑料袋竖装入盒；分散颁奖须专人当场回收已拍照贴纸；巡游旗帜绝不提前穿杆。",
        "items": [
            ("主持人手卡校对与备份", "主持人手卡（大场备 6 套）逐字校对日期、站点标准全称、场次时间与各级别获奖门槛。"),
            ("音响无线麦全场试音", "舞台与场地全区域试音确认无线麦无啸叫断频；常备满电备用电池及有线应急话筒。"),
            ("控台翻页与双语字幕彩排", "控台翻页志愿者配对讲机同步口令；嘉宾双语字幕坚持人工切页 PPT（绝不做死节奏视频）。"),
            ("大屏倒计时与顶屏暖心提示", "jbc-timer.itccc.app 大屏倒计时与 60/30/15/5 分闹钟设妥；高空顶屏暖心执裁提示画面正常。"),
            ("舞台前摄影专属一米线", "舞台正前方拉设一米线划出摄影师专属拍摄区，防止家长涌至台前遮挡官方镜头。"),
            ("奖牌 T-1 拆袋竖装入盒", "全部奖牌提前拆除塑料包装袋按奖等竖装入盒；金奖奖杯、分级别贴纸、双档勇士徽章清点齐备。"),
            ("奖等分色立柱与一米线通道", "金/一/二/三等奖独立色柱直连平行一米线通道；一等奖专门拆设「启蒙/探索/入门」双通道分流。"),
            ("分散颁奖贴纸当场回收", "流水颁奖区设专人核验贴纸领牌、按机构合影后当场撕回已拍照贴纸，彻底堵住转贴冒领漏洞。"),
            ("集中颁奖上台挂牌动线", "集中典礼坚持单向上下台，低龄队伍每批多上台防拥堵，先登台再由嘉宾/裁判长亲手挂牌。"),
            ("勇士巡游免排队与双面牌", "采用双面超大数字手举牌由主持人唱名致敬、自由有序上场；巡游旗帜绝不提前穿到旗杆上。"),
            ("特别活动防拥挤管控", "现场趣味打卡/徽章种类精简可控，不设 3 人以上易混乱大游戏，严防孩子翻箱搜寻物料。"),
            ("喔图按级别分区独立建相册", "直播相册严禁大杂烩，按「新秀1区 / 入门A / 舞台颁奖」分建子相册并置顶「热门精选」栏。"),
            ("摄影师 1 对 1 志愿者跟拍划勾", "每名摄影师配 1 名跟拍志愿者手持分区名单拍一队划一勾（必要时贴色点），确保 100% 队伍覆盖。"),
        ],
    },
    {
        "code": "CL-09",
        "module": "指挥中心（总控）",
        "short": "活动日总控",
        "color": "#0F2942",
        "timing": "T-0 活动日全天分时段巡检调度",
        "title": "活动日总控时间轴与跨模块巡检调度单",
        "subtitle": "供项目总负责人随身夹板使用，按时间轴卡点调度各模块，确保节奏零延误、收尾零遗失",
        "guide": {
            "do": "手持本单按全天时间轴卡点巡馆：开场保通联 → 上午盯发题、台账与分批交单 → 午休锁上午成统并开裁判长会 → 下午督放行退场 → 撤场亲盯押运。",
            "watch": "总负责人绝不兼任总裁判长或志愿者统筹；调组/补报/特批只走唯一总控台账（调组原号不变）；计分单、电脑与奖牌余量必须自有团队押运回库。",
            "sync": "横向直连学术、成统、秩序、仪式、志愿、后勤六大模块组长；对外统筹场馆方、嘉宾与医疗安保应急联络。",
        },
        "redline": "项目总负责人绝不兼任总裁判长或志愿者统筹；全部调组/补报/特批入唯一总控台账；核心计分单绝不交小时工外运。",
        "items": [
            ("【T-90~60分】开馆总巡检", "确认供电、网络、音响、大屏倒计时就位；各模块对讲机满电通联；完成 30 项开场快检。"),
            ("【T-60~45分】志愿者与报到启动", "确认志愿者 98%+ 到岗补齐；大机构分校领袋顺畅，凹字入口人流均衡无长队积压。"),
            ("【T-15~0分】准时开幕与四步发题", "核对主持人准点开场；确认领队全员退离隔离带后下发任务单，大屏与裁判同步启动倒计时。"),
            ("【挑战前 30 分】总控台账运行检查", "核实调组（原号不变）、未到场、现场补报（加表尾+机动空位）全部走唯一总控流水台账。"),
            ("【挑战中段】换图与维修区压力巡查", "巡查地图破损频次、换图机动员响应（≤3 分钟）及 A/B/C/D 维修区排队情况，必要时加派人手。"),
            ("【挑战中后段】督促分批交单与播报", "确认高组别已分批向成统前置桌交单防压单；核查 60 / 30 / 15 / 5 分钟倒计时播报准点触达。"),
            ("【上午尾声】上午成统小循环锁定", "盯紧上午单据 100% 回收、初检、入袋与复核进度，严防上午遗留问题拖入下午。"),
            ("【午休 75–90 分】裁判长会与换场准备", "主持裁判长固定会议室午餐复盘；保障志愿者就餐补水；确认下午场个人换场表提前 10 分钟重发。"),
            ("【下午场】节奏巡控与应急督办", "复核下午场四步发题与补料到位；统筹处理现场突发仲裁、医疗/走散求助与 VIP 嘉宾接待。"),
            ("【颁奖前】成统 6 条红线最终签放", "亲自核验仪表盘「挑战中=0」、全量双人复核与证书字体无误后，正式签批对外发布成绩。"),
            ("【颁奖与退场】双通道分流与安全交接", "巡视分奖等立柱一米线通道秩序与贴纸回收；确认全部低龄队员由领队签领安全退场。"),
            ("【撤场押运】自有人员清点计分单回库", "亲自核点全部原始纸质计分单、电脑、奖牌余量、厨房计时器与对讲机由自有团队押运回库，严禁外包小时工。"),
        ],
    },
    {
        "code": "CL-10",
        "module": "指挥中心 / 财务 / 品宣",
        "short": "T+14收尾复盘",
        "color": "#4F46E5",
        "timing": "T+0 晚间 ~ T+14 天 · 全链路收尾闭环",
        "title": "活动后 T+14 天收尾、归档与复盘进化检查单",
        "subtitle": "将单场执行沉淀为长期资产：资产入库、素材双备、财务结清、经验入库与生态留存",
        "guide": {
            "do": "按 T+0 晚入库 → 48h 素材双备与致谢 → 72h 跨模块复盘入库 → T+7 报告/证书/补寄/问卷 → T+14 财务决算与模板迭代，五步逐项销号。",
            "watch": "摄影原图原视频务必「本地 SSD + 云盘」双备份防相册过期；72h 内完成跨模块复盘归档；证书抽查生僻字；复盘结论须落实到修订清单或工具。",
            "sync": "品宣管素材致谢，成统管报告证书，财务管两周结算返佣，全模块组长共同参加 72h 复盘会闭环改进。",
        },
        "redline": "72 小时内必须完成跨模块复盘并结构化归档；原图原视频务必本地 SSD + 云盘双备份防第三方相册过期。",
        "items": [
            ("【T+0 晚】资产与计分单入库台账", "自有团队押运回库后，逐项清点原始纸质计分单、余量奖牌、厨房计时器、对讲机与工具箱并更新库存表。"),
            ("【T+48h】摄影原图视频双备份归档", "下载全部官方摄影原图与视频，执行「本地固态硬盘 + 云盘」双备份冷归档，防范第三方相册过期。"),
            ("【T+48h】六类合作方分层致谢交付", "向场馆方、赞助商（附露出图与简报）、嘉宾、裁判长、志愿者与领队发送正式感谢信与精选图库。"),
            ("【T+72h】跨模块复盘会与经验归档", "对照总控台账与仲裁分类表召开复盘会，将新发现问题与好做法按结构沉淀至团队复盘台账。"),
            ("【T+7 天】官方成绩与完成率分析报告", "按组委会标准模板提交最终官方成绩与各级别任务完成率分析报告，供下站题目与采购优化。"),
            ("【T+7 天】官网证书开放与全称核验", "官网上线可查可分享电子证书（含机构全称与连续参与年份角标），抽查生僻字渲染无异常。"),
            ("【T+7 天】未领奖品与证书补寄闭环", "整理现场未领奖牌/奖杯及补寄地址清单，统一打包寄出并回填快递单号至领队群或查询页。"),
            ("【T+7 天】三方轻量反馈问卷回收", "分别向领队/机构、家长、志愿者回收轻量线上问卷，统计满意度短板与场地/规则改进建议。"),
            ("【T+14 天】全项财务结算与返佣核对", "统一收齐报销单据，结清场馆、搭建、餐饮、印刷、专家与合作机构返佣，做到账实 100% 相符。"),
            ("【T+14 天】预算 vs. 决算对比复盘", "输出本站最终预算与实际决算差异报告，更新单人成本、备品损耗率与赞助权益基准数据。"),
            ("【持续进化】反向修订清单与工具模板", "明确复盘改进落地载体——同步更新 A4 检查清单、布场/分装 Excel 模板或线上工具功能。"),
            ("【生态增长】老学员护照与星级机构运营", "发放 JBC 通行护照集章记录、更新「JBC 校友」连续参与认证与星级合作机构/带队教练授牌名单。"),
        ],
    },
]


def build_checklists_html():
    pills_html = ['<button class="flt-pill active" data-code="ALL" type="button">全部 10 套</button>']
    sheets_html = []

    for idx, s in enumerate(SHEETS, 1):
        pills_html.append(
            f'<button class="flt-pill active" data-code="{s["code"]}" type="button">'
            f'<span class="dot" style="background:{s["color"]}"></span>{s["code"]} {html.escape(s["short"])}</button>'
        )
        rows = []
        for i, (k, desc) in enumerate(s["items"], 1):
            rows.append(
                f'<tr class="chk-row" data-sheet="{s["code"]}">'
                f'<td class="c-chk"><label class="box-wrap"><input type="checkbox" class="item-cb"><span class="print-box"></span></label></td>'
                f'<td class="c-no">{i:02d}</td>'
                f'<td class="c-main"><strong>{html.escape(k)}</strong>：<span class="c-desc">{html.escape(desc)}</span></td>'
                f'<td class="c-note"></td>'
                f'</tr>'
            )
        # Tailor generous handwriting rows for exception log based on item count
        exc_rows_count = max(4, 19 - len(s["items"]))
        exc_rows_html = "".join(
            '<div class="exc-row">'
            '<div class="exc-c-no"></div>'
            '<div class="exc-c-desc"></div>'
            '<div class="exc-c-st"><span class="exc-mini-box"></span> 已闭环</div>'
            '</div>'
            for _ in range(exc_rows_count)
        )
        g = s["guide"]
        sheets_html.append(f"""
<section class="a4-sheet" id="sheet-{s['code']}" data-code="{s['code']}">
  <div class="sheet-screen-bar no-print">
    <span class="sheet-prog" id="prog-{s['code']}">已核对 0 / {len(s['items'])}</span>
    <div style="display:flex;gap:6px;">
      <button class="mini-btn" type="button" onclick="resetSheet('{s['code']}')">清空本页勾选</button>
      <button class="mini-btn mini-btn-pri" type="button" onclick="printSingle('{s['code']}')">🖨️ 仅打印本页 A4</button>
    </div>
  </div>

  <header class="s-header" style="border-top: 4px solid {s['color']};">
    <div class="s-top-row">
      <div class="s-badges">
        <span class="s-code" style="background:{s['color']};">{s['code']}</span>
        <span class="s-mod">{html.escape(s['module'])}</span>
        <span class="s-time">⏱ {html.escape(s['timing'])}</span>
      </div>
      <div class="s-brand">Botball 国际教育机器人大会 · JBC 活动标准作业单</div>
    </div>
    <h2 class="s-title">{html.escape(s['title'])}</h2>
    <div class="s-sub">{html.escape(s['subtitle'])}</div>
    <div class="s-meta">
      <div class="m-cell"><span class="m-lbl">活动站点：</span><span class="m-val js-site"></span></div>
      <div class="m-cell m-sm"><span class="m-lbl">日期：</span><span class="m-val js-date"></span></div>
      <div class="m-cell m-sm"><span class="m-lbl">责任人：</span><span class="m-val"></span></div>
      <div class="m-cell m-sm"><span class="m-lbl">对讲频道：</span><span class="m-val"></span></div>
    </div>
  </header>

  <div class="s-guide" style="border-left-color:{s['color']};">
    <div class="g-line"><span class="g-tag g-do">做什么</span><span>{html.escape(g['do'])}</span></div>
    <div class="g-line"><span class="g-tag g-watch">注意啥</span><span>{html.escape(g['watch'])}</span></div>
    <div class="g-line"><span class="g-tag g-sync">对接谁</span><span>{html.escape(g['sync'])}</span></div>
  </div>

  <table class="s-table">
    <thead>
      <tr>
        <th class="c-chk">核查</th>
        <th class="c-no">序</th>
        <th class="c-main">检查要点与执行标准</th>
        <th class="c-note">实测 / 简注</th>
      </tr>
    </thead>
    <tbody>
      {''.join(rows)}
    </tbody>
  </table>

  <div class="s-exc-box">
    <div class="exc-head">
      <div class="exc-c-no">对应序号</div>
      <div class="exc-c-desc">📝 异常记录、问题处置与跨模块交接备忘（紧接上方核查项详细填写）</div>
      <div class="exc-c-st">跟进人 / 闭环</div>
    </div>
    <div class="exc-body">
      {exc_rows_html}
    </div>
  </div>

  <footer class="s-footer">
    <div class="s-redline">
      <strong>⚠️ 本模块不可妥协底线：</strong>{html.escape(s['redline'])}
    </div>
    <div class="s-sign">
      <span>执行检查人签字：________________</span>
      <span>核查时间：___月___日 ___:___</span>
      <span>总控 / 复核签字：________________</span>
      <span class="s-pg">{s['code']} · {idx}/{len(SHEETS)}</span>
    </div>
  </footer>
</section>
""")

    doc = f"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>JBC 各模块可打印 A4 检查清单套装（10 套）</title>
<style>
:root {{
  --navy: #0F2942;
  --blue: #1D63DC;
  --ink: #1E293B;
  --muted: #64748B;
  --border: #CBD5E1;
  --bg: #EEF2F7;
}}
* {{ box-sizing: border-box; }}
body {{
  margin: 0;
  font-family: 'PingFang SC', 'Hiragino Sans GB', 'Microsoft YaHei', -apple-system, sans-serif;
  background: var(--bg);
  color: var(--ink);
  -webkit-print-color-adjust: exact;
  print-color-adjust: exact;
}}

/* Screen Toolbar */
.toolbar {{
  position: sticky;
  top: 0;
  z-index: 50;
  background: var(--navy);
  color: #F8FAFC;
  padding: 14px 22px 12px;
  box-shadow: 0 4px 18px rgba(15, 41, 66, 0.22);
}}
.tb-inner {{ max-width: 1120px; margin: 0 auto; }}
.tb-top {{
  display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 10px;
  margin-bottom: 10px;
}}
.tb-title {{ font-size: 18px; font-weight: 800; color: #FFF; }}
.tb-sub {{ font-size: 12px; color: #93C5FD; margin-top: 2px; }}
.tb-actions {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }}
.tb-btn {{
  border: none; border-radius: 8px; padding: 8px 13px; font-size: 12.5px; font-weight: 700;
  cursor: pointer; text-decoration: none; font-family: inherit; display: inline-flex; align-items: center; gap: 5px;
}}
.tb-btn-ghost {{ background: rgba(255,255,255,0.12); color: #E2E8F0; }}
.tb-btn-ghost:hover {{ background: rgba(255,255,255,0.22); color: #FFF; }}
.tb-btn-amber {{ background: #F59E0B; color: #0F2942; }}
.tb-btn-amber:hover {{ background: #FBBF24; }}
.tb-btn-pri {{ background: #1D63DC; color: #FFF; }}
.tb-btn-pri:hover {{ background: #2563EB; }}

.tb-controls {{
  display: flex; flex-wrap: wrap; gap: 10px; align-items: center;
  background: rgba(255,255,255,0.08); border-radius: 9px; padding: 8px 12px; margin-bottom: 9px;
}}
.tb-inp-grp {{ display: flex; align-items: center; gap: 6px; font-size: 12px; color: #CBD5E1; font-weight: 600; }}
.tb-inp-grp input[type="text"], .tb-inp-grp input[type="date"] {{
  background: #FFF; color: #0F2942; border: none; border-radius: 6px; padding: 5px 9px; font-size: 12.5px; font-family: inherit;
}}
.tb-chk-lbl {{ display: inline-flex; align-items: center; gap: 5px; font-size: 12px; color: #E2E8F0; cursor: pointer; margin-left: auto; }}

.flt-bar {{ display: flex; flex-wrap: wrap; gap: 6px; }}
.flt-pill {{
  border: 1px solid rgba(255,255,255,0.2); background: rgba(255,255,255,0.07); color: #CBD5E1;
  border-radius: 999px; padding: 4px 10px; font-size: 11.8px; font-weight: 600; cursor: pointer;
  display: inline-flex; align-items: center; gap: 5px; font-family: inherit; transition: all .15s;
}}
.flt-pill:hover {{ background: rgba(255,255,255,0.16); color: #FFF; }}
.flt-pill.active {{ background: #FFFFFF; color: #0F2942; border-color: #FFFFFF; }}
.flt-pill .dot {{ width: 8px; height: 8px; border-radius: 50%; display: inline-block; }}

/* A4 Sheet Canvas on Screen */
.sheets-wrap {{
  max-width: 210mm;
  margin: 22px auto 48px;
  display: flex;
  flex-direction: column;
  gap: 22px;
  padding: 0 10px;
}}
.a4-sheet {{
  width: 210mm;
  max-width: 100%;
  min-height: 282mm;
  background: #FFFFFF;
  border-radius: 8px;
  box-shadow: 0 6px 24px rgba(15, 41, 66, 0.12);
  padding: 9mm 10mm 8.5mm;
  display: flex;
  flex-direction: column;
  position: relative;
}}
.a4-sheet.hidden-sheet {{ display: none !important; }}

.sheet-screen-bar {{
  display: flex; justify-content: space-between; align-items: center;
  margin-bottom: 8px; padding-bottom: 7px; border-bottom: 1px dashed #CBD5E1;
}}
.sheet-prog {{ font-size: 12px; font-weight: 700; color: #059669; background: #ECFDF5; padding: 3px 10px; border-radius: 999px; }}
.mini-btn {{
  border: 1px solid #CBD5E1; background: #F8FAFC; color: #334155;
  border-radius: 6px; padding: 4px 10px; font-size: 11.8px; font-weight: 700; cursor: pointer; font-family: inherit;
}}
.mini-btn:hover {{ background: #E2E8F0; }}
.mini-btn-pri {{ background: #1D63DC; color: #FFF; border-color: #1D63DC; }}
.mini-btn-pri:hover {{ background: #1E40AF; }}

/* Sheet Header */
.s-header {{
  padding-top: 6px;
  margin-bottom: 7px;
}}
.s-top-row {{
  display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 5px;
}}
.s-badges {{ display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }}
.s-code {{
  color: #FFF; font-size: 10.5pt; font-weight: 800; padding: 1.5px 8px; border-radius: 4px; letter-spacing: 0.4px;
}}
.s-mod {{
  background: #F1F5F9; color: #0F2942; font-size: 9pt; font-weight: 700; padding: 2px 8px; border-radius: 4px; border: 1px solid #CBD5E1;
}}
.s-time {{ font-size: 8.5pt; color: #475569; font-weight: 600; }}
.s-brand {{ font-size: 8pt; color: #64748B; font-weight: 600; }}
.s-title {{
  margin: 0 0 2px; font-size: 14.5pt; font-weight: 800; color: #0F2942; line-height: 1.25;
}}
.s-sub {{
  font-size: 8.6pt; color: #475569; margin-bottom: 7px;
}}
.s-meta {{
  display: grid; grid-template-columns: 1.9fr 1fr 0.95fr 0.85fr; gap: 8px;
  background: #F8FAFC; border: 1px solid #CBD5E1; border-radius: 5px; padding: 5px 8px;
}}
.m-cell {{ display: flex; align-items: baseline; gap: 3px; font-size: 8.5pt; }}
.m-lbl {{ color: #475569; font-weight: 700; white-space: nowrap; }}
.m-val {{
  flex: 1; border-bottom: 1px solid #94A3B8; min-height: 13px; color: #0F2942; font-weight: 700; padding: 0 2px;
}}

/* Quick Module Briefing Card (self-contained without needing the full handbook) */
.s-guide {{
  background: #F4F8FF;
  border: 1px solid #C7D8F2;
  border-left: 4px solid #1D63DC;
  border-radius: 4px;
  padding: 5px 8px;
  margin-bottom: 6px;
  display: flex;
  flex-direction: column;
  gap: 2.5px;
}}
.g-line {{
  display: flex;
  align-items: baseline;
  gap: 6px;
  font-size: 7.9pt;
  line-height: 1.35;
  color: #1E293B;
}}
.g-tag {{
  display: inline-block;
  flex-shrink: 0;
  font-size: 7.2pt;
  font-weight: 800;
  padding: 0.5px 5px;
  border-radius: 3px;
  letter-spacing: 0.2px;
}}
.g-do {{ background: #DBEAFE; color: #1E40AF; border: 1px solid #93C5FD; }}
.g-watch {{ background: #FEF3C7; color: #92400E; border: 1px solid #FCD34D; }}
.g-sync {{ background: #DCFCE7; color: #065F46; border: 1px solid #86EFAC; }}

/* Checklist Table */
.s-table {{
  width: 100%;
  border-collapse: collapse;
  font-size: 8.4pt;
  line-height: 1.33;
  margin-bottom: 6px;
}}
.s-table th {{
  background: #0F2942;
  color: #FFFFFF;
  font-weight: 700;
  padding: 4.5px 6px;
  border: 1px solid #0F2942;
  text-align: left;
  font-size: 8.2pt;
}}
.s-table th.c-chk, .s-table th.c-no {{ text-align: center; }}
.s-table td {{
  border: 1px solid #CBD5E1;
  padding: 4px 5.5px;
  vertical-align: middle;
}}
.s-table tbody tr:nth-child(even) {{ background: #FAFBFD; }}
.s-table tbody tr.checked-row {{ background: #ECFDF5 !important; }}
.c-chk {{ width: 38px; text-align: center; white-space: nowrap; }}
.c-no {{ width: 26px; text-align: center; font-weight: 800; color: #475569; font-size: 8.2pt; white-space: nowrap; }}
.c-main {{ width: auto; color: #1E293B; }}
.c-main strong {{ color: #0F2942; }}
.c-desc {{ color: #334155; }}
.c-note {{ width: 124px; }}

/* Crisp Dual Screen/Print Checkbox */
.box-wrap {{ display: inline-flex; align-items: center; justify-content: center; cursor: pointer; }}
.item-cb {{ position: absolute; opacity: 0; width: 0; height: 0; }}
.print-box {{
  width: 14px; height: 14px; border: 1.6px solid #334155; border-radius: 2.5px;
  background: #FFFFFF; display: inline-flex; align-items: center; justify-content: center;
  position: relative;
}}
.item-cb:checked + .print-box {{
  background: #059669; border-color: #059669;
}}
.item-cb:checked + .print-box::after {{
  content: ""; width: 4px; height: 8px; border: solid #FFF; border-width: 0 2px 2px 0;
  transform: rotate(45deg); margin-bottom: 2px;
}}

/* Exception Log Area immediately following checklist items (fills remaining A4 height) */
.s-exc-box {{
  flex: 1;
  display: flex;
  flex-direction: column;
  border: 1px solid #94A3B8;
  border-radius: 4px;
  overflow: hidden;
  margin-bottom: 6px;
  background: #FFFFFF;
  min-height: 92px;
}}
.exc-head {{
  display: flex;
  background: #E2E8F0;
  color: #0F2942;
  font-size: 8.2pt;
  font-weight: 800;
  border-bottom: 1px solid #94A3B8;
}}
.exc-head > div {{
  padding: 4.5px 6px;
}}
.exc-body {{
  flex: 1;
  display: flex;
  flex-direction: column;
}}
.exc-row {{
  flex: 1;
  display: flex;
  min-height: 24px;
  border-bottom: 1px dashed #CBD5E1;
}}
.exc-row:last-child {{ border-bottom: none; }}
.exc-c-no {{
  width: 58px;
  text-align: center;
  border-right: 1px solid #CBD5E1;
  flex-shrink: 0;
}}
.exc-c-desc {{
  flex: 1;
  border-right: 1px solid #CBD5E1;
}}
.exc-c-st {{
  width: 118px;
  flex-shrink: 0;
  display: flex;
  align-items: center;
  justify-content: flex-end;
  padding: 0 7px;
  gap: 4px;
  font-size: 7.6pt;
  color: #64748B;
}}
.exc-head .exc-c-st {{
  justify-content: center;
  color: #0F2942;
  font-size: 8.2pt;
}}
.exc-mini-box {{
  width: 10px;
  height: 10px;
  border: 1.3px solid #64748B;
  border-radius: 2px;
  display: inline-block;
  flex-shrink: 0;
}}

/* Sheet Footer */
.s-footer {{ flex-shrink: 0; }}
.s-redline {{
  background: #FEF2F2;
  border: 1px solid #FCA5A5;
  border-left: 4px solid #DC2626;
  border-radius: 4px;
  padding: 5.5px 9px;
  font-size: 8.3pt;
  line-height: 1.4;
  color: #991B1B;
  margin-bottom: 7px;
}}
.s-sign {{
  display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 6px;
  font-size: 8.1pt; color: #334155; font-weight: 600;
  padding-top: 6px; border-top: 1px solid #CBD5E1;
}}
.s-pg {{ color: #64748B; font-weight: 700; }}

/* A4 Print Rules */
@page {{
  size: A4 portrait;
  margin: 8.5mm 9.5mm;
}}
@media print {{
  html, body {{ background: #FFFFFF !important; margin: 0 !important; padding: 0 !important; }}
  .no-print, .toolbar, .sheet-screen-bar {{ display: none !important; }}
  .sheets-wrap {{
    max-width: none !important; margin: 0 !important; padding: 0 !important; gap: 0 !important; display: block !important;
  }}
  .a4-sheet {{
    width: 100% !important;
    min-height: 277mm !important;
    height: 277mm !important;
    margin: 0 !important;
    padding: 0 !important;
    border-radius: 0 !important;
    box-shadow: none !important;
    break-after: page;
    page-break-after: always;
    overflow: hidden;
  }}
  .a4-sheet.last-visible {{
    break-after: auto !important;
    page-break-after: auto !important;
  }}
  body.print-blank .item-cb:checked + .print-box {{
    background: #FFFFFF !important; border-color: #334155 !important;
  }}
  body.print-blank .item-cb:checked + .print-box::after {{ display: none !important; }}
  body.print-blank .s-table tbody tr.checked-row {{ background: transparent !important; }}
  body.print-blank .s-table tbody tr:nth-child(even) {{ background: #FAFBFD !important; }}
}}
</style>
</head>
<body class="print-blank">

<div class="toolbar no-print">
  <div class="tb-inner">
    <div class="tb-top">
      <div>
        <div class="tb-title">📋 JBC 各模块可打印 A4 检查清单套装（10 套独立页）</div>
        <div class="tb-sub">每套严格排版为 1 页标准 A4（黑白/彩色激光打印均清晰）· 支持筛选模块、批量填写站点与单页打印</div>
      </div>
      <div class="tb-actions">
        <a class="tb-btn tb-btn-ghost" href="./index.html">← 返回组织指南</a>
        <a class="tb-btn tb-btn-ghost" href="./calculators.html">🧮 计算器套件</a>
        <a class="tb-btn tb-btn-amber" href="./templates/JBC各模块可打印A4检查清单套装.pdf" download>📥 下载 10 页 A4 PDF</a>
        <button class="tb-btn tb-btn-pri" id="btn-print-all" type="button">🖨️ 打印当前选中清单（A4）</button>
      </div>
    </div>

    <div class="tb-controls">
      <label class="tb-inp-grp">活动站点：<input type="text" id="inp-site" placeholder="如：2026 Botball 开放挑战 杭州站" style="width:230px;"></label>
      <label class="tb-inp-grp">活动日期：<input type="date" id="inp-date"></label>
      <label class="tb-chk-lbl">
        <input type="checkbox" id="chk-print-blank" checked>
        打印空白勾选项（推荐打印供现场手写打钩；取消勾选则保留网页已勾选状态）
      </label>
    </div>

    <div class="flt-bar" id="flt-bar">
      {''.join(pills_html)}
    </div>
  </div>
</div>

<main class="sheets-wrap" id="sheets-wrap">
  {''.join(sheets_html)}
</main>

<script>
(function() {{
  const allCodes = {json.dumps([s['code'] for s in SHEETS])};
  let selected = new Set(allCodes);
  let singlePrintBackup = null;

  function syncVisibility() {{
    const visibleSheets = [];
    document.querySelectorAll('.a4-sheet').forEach(el => {{
      const show = selected.has(el.dataset.code);
      el.classList.toggle('hidden-sheet', !show);
      el.classList.remove('last-visible');
      if (show) visibleSheets.push(el);
    }});
    if (visibleSheets.length > 0) {{
      visibleSheets[visibleSheets.length - 1].classList.add('last-visible');
    }}
    document.querySelectorAll('.flt-pill').forEach(btn => {{
      const c = btn.dataset.code;
      if (c === 'ALL') {{
        btn.classList.toggle('active', selected.size === allCodes.length);
      }} else {{
        btn.classList.toggle('active', selected.has(c));
      }}
    }});
    const pBtn = document.getElementById('btn-print-all');
    pBtn.textContent = `🖨️ 打印当前选中清单（${{visibleSheets.length}} 页 A4）`;
    pBtn.disabled = visibleSheets.length === 0;
  }}

  document.getElementById('flt-bar').addEventListener('click', (e) => {{
    const btn = e.target.closest('.flt-pill');
    if (!btn) return;
    const c = btn.dataset.code;
    if (c === 'ALL') {{
      selected = (selected.size === allCodes.length) ? new Set([allCodes[0]]) : new Set(allCodes);
    }} else {{
      if (selected.size === allCodes.length) {{
        selected = new Set([c]);
      }} else if (selected.has(c)) {{
        if (selected.size > 1) selected.delete(c);
      }} else {{
        selected.add(c);
      }}
    }}
    syncVisibility();
  }});

  // Global site & date auto-fill
  const inpSite = document.getElementById('inp-site');
  const inpDate = document.getElementById('inp-date');
  function syncMeta() {{
    const siteVal = inpSite.value.trim();
    const dateVal = inpDate.value.trim();
    document.querySelectorAll('.js-site').forEach(el => el.textContent = siteVal);
    document.querySelectorAll('.js-date').forEach(el => el.textContent = dateVal);
  }}
  inpSite.addEventListener('input', syncMeta);
  inpDate.addEventListener('input', syncMeta);

  // Blank print toggle
  document.getElementById('chk-print-blank').addEventListener('change', (e) => {{
    document.body.classList.toggle('print-blank', e.target.checked);
  }});

  // Interactive checkbox progress
  function updateProgress(code) {{
    const sheet = document.getElementById('sheet-' + code);
    const cbs = sheet.querySelectorAll('.item-cb');
    let done = 0;
    cbs.forEach(cb => {{
      const tr = cb.closest('tr');
      tr.classList.toggle('checked-row', cb.checked);
      if (cb.checked) done++;
    }});
    document.getElementById('prog-' + code).textContent = `已核对 ${{done}} / ${{cbs.length}}`;
  }}

  document.querySelectorAll('.item-cb').forEach(cb => {{
    cb.addEventListener('change', () => {{
      updateProgress(cb.closest('.a4-sheet').dataset.code);
    }});
  }});

  window.resetSheet = function(code) {{
    const sheet = document.getElementById('sheet-' + code);
    sheet.querySelectorAll('.item-cb').forEach(cb => cb.checked = false);
    updateProgress(code);
  }};

  window.printSingle = function(code) {{
    singlePrintBackup = new Set(selected);
    selected = new Set([code]);
    syncVisibility();
    window.print();
  }};

  window.addEventListener('afterprint', () => {{
    if (singlePrintBackup) {{
      selected = singlePrintBackup;
      singlePrintBackup = null;
      syncVisibility();
    }}
  }});

  document.getElementById('btn-print-all').addEventListener('click', () => window.print());

  syncVisibility();
}})();
</script>
</body>
</html>
"""
    with open(CHECKLISTS_HTML, "w", encoding="utf-8") as f:
        f.write(doc)
    print(f"[BUILD] checklists.html ({os.path.getsize(CHECKLISTS_HTML)//1024} KB, {len(SHEETS)} A4 sheets)")
    return doc


def build_checklists_pdf():
    os.makedirs(os.path.dirname(CHECKLISTS_PDF), exist_ok=True)
    cmd = [
        CHROME,
        "--headless=new",
        "--disable-gpu",
        "--no-pdf-header-footer",
        f"--print-to-pdf={CHECKLISTS_PDF}",
        f"file://{CHECKLISTS_HTML}",
    ]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    print(f"[BUILD] {os.path.basename(CHECKLISTS_PDF)} ({os.path.getsize(CHECKLISTS_PDF)//1024} KB)")
    return CHECKLISTS_PDF


if __name__ == "__main__":
    build_checklists_html()
    build_checklists_pdf()
