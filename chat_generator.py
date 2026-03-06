import random
from datetime import datetime, timedelta
from openpyxl import Workbook

# 定义20个群成员
users = [
    "摸鱼真君", "全干工程师", "法师塔主", "韭菜本菜", "提瓦特打工仔", 
    "Web3探索者", "码农一号", "炸鸡杀手", "休闲玩家", "深夜哲学家",
    "Bug制造机", "发量王者", "云玩家", "老王", "设计小妹",
    "架构大师", "划水冠军", "外卖品鉴师", "前端切图仔", "后端背锅侠"
]

# 定义不同话题的语料库（润色后）
topics = {
    "gaming": [
        "今晚Dota2有人来吗？还缺个稳一点的辅助。",
        "魔兽世界这周大秘境词缀有点折磨人。",
        "原神日常还没清，等我十分钟上线。",
        "最近有人在玩那个生存小游戏吗？",
        "我Dota连跪三把了，心态已经碎了。",
        "新版本技能图标像重做过，辨识度高了不少。",
        "那个单文件HTML小游戏发我一份，我也试试。",
        "今天谁带我上分，在线等。",
        "我昨晚吃鸡第二名，被平底锅拍了。",
        "LOL这赛季匹配机制是不是又改了？",
        "艾尔登法环我又开新档了，根本戒不掉。",
        "手柄漂移太严重了，角色自己在散步。",
        "昨天公会赛打满两小时，手都麻了。",
        "你们会把剧情全看完，还是一路跳过？",
        "我发现开黑前先热身一把胜率会高一点。",
        "那个Boss二阶段突然狂暴，完全不给反应时间。",
        "今天不打排位了，我怕连败影响睡眠。",
        "有人想一起刷成就吗？我差三个隐藏任务。",
        "这游戏优化真神奇，我显卡风扇直接起飞。",
        "我在练新英雄，今晚先别喷我。",
        "你们觉得键鼠党和手柄党谁更占优势？",
        "我现在是资源采集机器人，挖矿挖到怀疑人生。",
        "新活动奖励看着一般，但皮肤还挺好看。",
        "这周末搞个通宵局？我先囤咖啡。",
        "语音里别放歌，我听不到脚步声。",
        "我刚学会一个小技巧，团战能多活三秒。",
        "有没有那种十分钟一把的休闲游戏推荐？",
        "排到的路人全是沉默怪，像在打单机。",
        "我想重温老游戏，有没有怀旧服组队？",
        "今天目标很简单：不红温，不摔键盘。"
    ],
    "coding": [
        "最近Cursor在国内怎么订阅更稳？",
        "Tauri打包我踩了点坑，有人有经验吗？",
        "Trae国内版只能用国内模型，体验差一截。",
        "MongoDB聚合查询慢得离谱，有优化思路吗？",
        "IM系统做DDD时，你们一般怎么切边界上下文？",
        "AI写代码现在确实猛，尤其是重构场景。",
        "我在给游戏加AI聊天总结功能，正在灰度测试。",
        "那个图标背景不是真透明，是灰白棋盘格。",
        "今天又在和时区问题搏斗，UTC真是永恒主题。",
        "前端缓存没清，害我以为自己代码没生效。",
        "你们写接口文档是手写还是自动生成？",
        "单元测试全绿了，集成测试一跑全红。",
        "我把正则改了一行，结果日志系统全炸了。",
        "这个PR只有200行，但看起来像2000行。",
        "需求写的是小改动，实际是半个重构。",
        "有人用过OpenTelemetry落地到生产吗？",
        "CI队列排了二十分钟，我咖啡都喝完了。",
        "我现在最怕看到线上偶现，无法复现。",
        "Redis过期策略配错，缓存雪崩差点复刻。",
        "你们会在代码里保留TODO，还是强制提工单？",
        "GraphQL灵活是灵活，就是排查性能有点费劲。",
        "今天把N+1查询干掉了，接口快了一倍。",
        "Typescript类型体操写爽了，读起来像谜语。",
        "我开始理解为什么大家都在推e2e测试了。",
        "这个bug只在老板演示时出现，太懂场合了。",
        "你们本地开发会开Mock，还是直连测试环境？",
        "数据库索引一加，世界突然安静了。",
        "我想把日志改成结构化，后续排查会轻松很多。",
        "线上报警半夜三点响一次，人能老十岁。",
        "今天的代码评审关键词：命名、边界、兜底。"
    ],
    "travel": [
        "五一想去杭州，大家觉得住西湖边还是地铁口更方便？",
        "我准备做个日本关西七天行程，京都和大阪怎么分配时间更合理？",
        "谁去过西北自驾？租车路线和加油点有推荐吗？",
        "机票最近波动太大了，我是不是该先锁一张可退改的？",
        "海边城市你们更推荐厦门还是三亚，主要想放空看海。",
        "我上次去成都，最惊艳的是社区小店的蹄花和冰粉。",
        "周末两天短途游，有没有高铁三小时内的城市推荐？",
        "我现在做行程都先标餐厅，再反推每天路线。",
        "出国旅行你们会买随身Wi-Fi还是直接办eSIM？",
        "酒店早餐值不值得加钱？我总是纠结这个选项。",
        "打算去云南看雪山，丽江和香格里拉要不要都去？",
        "我每次旅行最怕排队，景点预约真的能省很多时间。",
        "去泰国自由行的话，曼谷+清迈一周会不会太赶？",
        "旅行预算怎么分配比较稳，交通住宿餐饮各占多少合适？",
        "你们会为了一家餐厅专门改路线吗？我现在就是这样。",
        "冬天去北海道是不是一定要准备防滑鞋套？",
        "我发现早班机虽然痛苦，但能多出半天玩耍时间。",
        "行李箱到底买24寸还是26寸，纠结好久了。",
        "如果第一次去欧洲，你们建议先从哪几个城市入门？",
        "我上次在重庆迷路，结果吃到了最好吃的一碗小面。",
        "旅行拍照你们用手机还是相机？我想轻装又想出片。",
        "有人试过反向旅游吗？专挑淡季去真的很舒服。",
        "我计划去福建沿海吃海鲜，泉州和霞浦都想去。",
        "你们会提前做详细攻略，还是到当地再随缘走？",
        "飞机中转四小时够不够出机场吃顿饭？",
        "这次想住民宿体验本地生活，但又担心卫生和隔音。",
        "我最成功的一次旅行是把景点减半，幸福感翻倍。",
        "去西北环线一定要带墨镜和防晒，不然真的扛不住。",
        "有没有适合带父母的轻松行程，节奏别太赶。",
        "下次旅行目标：少打卡，多散步，多吃本地菜。"
    ],
    "daily": [
        "晚上吃啥？我先看外卖满减。",
        "麦当劳又涨价了，套餐快吃不起了。",
        "今天这天气太适合睡午觉了。",
        "群主发个红包，提升一下活跃度。",
        "没人理我，那我先去点外卖了。",
        "今天周几来着，我日历已经混乱了。",
        "不想上班，想直接退休。",
        "你们到底哪来这么多时间摸鱼？",
        "我刚泡了杯咖啡，闻着像续命药水。",
        "午饭吃太饱了，下午效率直接腰斩。",
        "有人推荐下低卡又好吃的夜宵吗？",
        "我今天步数还不到两千，太宅了。",
        "公司空调开太猛，我已经穿上外套了。",
        "下午三点以后，我的大脑自动切省电模式。",
        "会议一多，时间就像被偷走了一样。",
        "我准备周末把房间彻底收拾一遍。",
        "快递到了但我懒得下楼拿。",
        "早起打卡三天了，第四天差点破功。",
        "最近睡眠质量不行，半夜总是醒。",
        "今晚要不要来个线上电影局？",
        "我又把水杯忘在会议室了。",
        "早餐吃得好，心情真的会好很多。",
        "你们有谁在坚持记账吗？我老是断更。",
        "电量和精力一样，下午都只剩20%。",
        "刚听了一首老歌，瞬间回到学生时代。",
        "我今天的成就：把待办清单清掉两项。",
        "明天我要早起运动，先立个flag。",
        "外卖骑手辛苦了，今天给他点了个好评。",
        "周五晚上就是要放空，谁也别找我开会。",
        "23:59之前我只想安静躺平五分钟。"
    ]
}

quick_replies = [
    "哈哈哈哈", "确实", "+1", "牛啊", "看不懂但大受震撼", "？", "细说",
    "有道理", "我同意", "先记下来"
]

IMAGE_COUNT_PER_TOPIC = 5
IMAGE_PREFIX = "发送了一张图片: "

image_description_pool = {
    "gaming": [
        "展示了Dota2河道团战，天辉三人残血拉扯，夜魇五人追到高地下坡。",
        "截图是魔兽副本尾王狂暴瞬间，治疗蓝量见底，团队血线全在报警。",
        "原神深渊12层通关画面，计时还剩12秒，主C暴击数字铺满屏幕。",
        "吃鸡决赛圈只剩四队，画面里烟雾弹连开，空投箱旁两队正在贴脸对枪。",
        "动作游戏Boss二阶段截图，角色翻滚躲红圈，血条只剩最后一格。",
        "MOBA结算面板里经济差仅一千，MVP助攻二十次，双方评分很接近。",
        "RPG地图截图显示雪山夜景和篝火营地，队友正在交换稀有材料。",
        "竞速游戏终点回放画面，第一名领先0.03秒，观众弹幕全在刷离谱。"
    ],
    "coding": [
        "截图显示AI编程工具报错，终端提示依赖冲突，建议升级Node到LTS。",
        "界面展示代码补全对比，左侧手写函数，右侧AI生成并附单元测试。",
        "分享页是排障流程图，从问题复现到回滚策略，每步都标了负责人。",
        "PR工具截图里有二十条评论，争议集中在命名混乱和异常兜底缺失。",
        "监控面板显示接口延迟突增，火焰图定位到慢查询和缓存击穿热点。",
        "IDE截图中多文件重构完成，类型检查全绿，但e2e测试仍有两项失败。",
        "文档工具页面列出十个实用插件，包含抓包、Mock生成和日志追踪模板。",
        "命令行窗口里CI流水线重试成功，构建耗时从十八分钟降到九分钟。"
    ],
    "travel": [
        "照片拍的是海边日落，天空从橙色过渡到粉紫，沙滩上有人散步拍照。",
        "机场登机口截图里行李排得很整齐，电子屏显示航班准点起飞。",
        "古城街景夜拍，青石路两侧挂满灯笼，小吃摊前排着长队。",
        "山间公路自驾视角，远处雪山清晰可见，路边观景台停满车辆。",
        "民宿早餐桌面照，有现烤面包、水果和当地特色汤面。",
        "夜市照片里烤串和海鲜摊烟火气十足，手写价牌一排排挂着。",
        "博物馆外立面与广场合影，游客在喷泉边休息，天气晴朗通透。",
        "高铁车窗外掠过油菜花田，座位小桌上摆着地图和咖啡。"
    ],
    "daily": [
        "照片是深夜烧烤摊，烤串冒油滋滋作响，旁边冰可乐起了一层白雾。",
        "周末露营照里天幕和折叠椅都摆好了，朋友围着小炉子煮咖啡聊天。",
        "甜品店橱窗摆满草莓蛋糕和可颂，排队的人已经拐到街角两个路口。",
        "游乐园夜场烟花刚升空，摩天轮灯带全亮，大家举着手机连续拍照。",
        "午后公园照片里有人遛狗跑步，长椅上还摆着奶茶、薯条和相机包。",
        "海边日落照把天空染成橙粉色，沙滩上有人放风筝也有人正在弹吉他。",
        "火锅店桌面照里毛肚和肥牛铺满一桌，锅底翻滚得让人立刻想下单。",
        "周末桌游局现场照片，骰子和卡牌摆满桌面，大家笑到前仰后合停不下。"
    ]
}

# 用户与话题的固定映射：每个用户只会谈论 1-2 个话题
user_topic_map = {
    "摸鱼真君": ["daily", "gaming"],
    "全干工程师": ["coding", "daily"],
    "法师塔主": ["gaming"],
    "韭菜本菜": ["travel"],
    "提瓦特打工仔": ["gaming", "daily"],
    "Web3探索者": ["travel", "coding"],
    "码农一号": ["coding"],
    "炸鸡杀手": ["daily"],
    "休闲玩家": ["gaming", "daily"],
    "深夜哲学家": ["travel", "daily"],
    "Bug制造机": ["coding"],
    "发量王者": ["coding", "daily"],
    "云玩家": ["gaming"],
    "老王": ["daily", "travel"],
    "设计小妹": ["coding", "daily"],
    "架构大师": ["coding"],
    "划水冠军": ["daily"],
    "外卖品鉴师": ["daily", "gaming"],
    "前端切图仔": ["coding"],
    "后端背锅侠": ["coding", "travel"]
}

# 反向映射：某个话题可由哪些用户发送
topic_user_map = {
    topic: [user for user, allowed_topics in user_topic_map.items() if topic in allowed_topics]
    for topic in topics
}


def generate_timestamps(num_records, start_time, end_time):
    """在指定时间范围内生成有序时间戳，保证首尾覆盖。"""
    if num_records <= 0:
        return []

    total_seconds = int((end_time - start_time).total_seconds())
    if num_records == 1:
        return [start_time]
    if num_records > total_seconds + 1:
        raise ValueError("消息数量超过秒级时间容量，无法生成唯一时间戳。")

    middle_count = num_records - 2
    middle_offsets = sorted(random.sample(range(1, total_seconds), middle_count)) if middle_count > 0 else []
    offsets = [0] + middle_offsets + [total_seconds]
    return [start_time + timedelta(seconds=offset) for offset in offsets]


def build_topic_image_descriptions():
    """每个话题随机抽取5条图片描述。"""
    descriptions = {}
    for topic in topics:
        pool = image_description_pool[topic]
        if len(pool) < IMAGE_COUNT_PER_TOPIC:
            raise ValueError(f"{topic} 的图片描述库存不足 {IMAGE_COUNT_PER_TOPIC} 条。")
        descriptions[topic] = random.sample(pool, IMAGE_COUNT_PER_TOPIC)
    return descriptions


def build_image_message_plan(num_records):
    """生成图片描述消息分布：4个话题各5条，共20条。"""
    topic_descriptions = build_topic_image_descriptions()
    image_payloads = [
        (topic, f"{IMAGE_PREFIX}{description}")
        for topic in topics
        for description in topic_descriptions[topic]
    ]
    if num_records < len(image_payloads):
        raise ValueError("消息总数不足，无法容纳固定20条图片描述消息。")

    # 先确定图片描述位置：均匀分布在整段消息中，位置固定可复现。
    image_count = len(image_payloads)
    slots = [
        ((idx + 1) * num_records) // (image_count + 1)
        for idx in range(image_count)
    ]
    return {slot: payload for slot, payload in zip(slots, image_payloads)}


def generate_chat_records(num_records=1000):
    start_time = datetime(2026, 3, 5, 8, 0, 0)
    end_time = datetime(2026, 3, 5, 23, 59, 59)
    records = []
    timestamps = generate_timestamps(num_records, start_time, end_time)
    image_plan = build_image_message_plan(num_records)

    last_user = None
    for i, msg_time in enumerate(timestamps):
        if i in image_plan:
            topic, message = image_plan[i]
            candidate_users = [u for u in topic_user_map[topic] if u != last_user]
            if not candidate_users:
                candidate_users = topic_user_map[topic]
            user = random.choice(candidate_users)
        else:
            user = random.choice(users)
            while user == last_user:
                user = random.choice(users)
            topic = random.choice(user_topic_map[user])

            if i > 0 and random.random() < 0.18:
                message = random.choice(quick_replies)
            else:
                message = random.choice(topics[topic])

        time_str = msg_time.strftime("%Y-%m-%d %H:%M:%S")
        records.append((i + 1, time_str, user, message))
        last_user = user

    return records


def save_records_to_xlsx(records, output_path="chat_history_1000.xlsx"):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "chat_history"
    sheet.append(["msg_id", "time", "user", "content"])

    for msg_id, time_str, user, content in records:
        sheet.append([msg_id, time_str, user, content])

    sheet.column_dimensions["A"].width = 10
    sheet.column_dimensions["B"].width = 22
    sheet.column_dimensions["C"].width = 16
    sheet.column_dimensions["D"].width = 90

    workbook.save(output_path)


def main():
    records = generate_chat_records(1000)
    save_records_to_xlsx(records, "chat_history_1000.xlsx")
    print(
        "成功生成 1000 条群聊记录（2026-03-05 08:00:00 - 23:59:59），"
        "包含20条图片描述消息，已保存为 chat_history_1000.xlsx"
    )


if __name__ == "__main__":
    main()
