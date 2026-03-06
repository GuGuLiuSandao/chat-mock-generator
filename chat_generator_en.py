import random
from datetime import datetime, timedelta
from openpyxl import Workbook

# 20 group members
users = [
    "IdleWizard",
    "FullStackNinja",
    "TowerMage",
    "DipBuyer",
    "TeyvatGrinder",
    "Web3Scout",
    "CoderOne",
    "FriedChickenFan",
    "CasualGamer",
    "MidnightThinker",
    "BugFactory",
    "HairlineHero",
    "CloudGamer",
    "OldWang",
    "DesignBuddy",
    "ArchMaster",
    "SlackChampion",
    "TakeoutCritic",
    "FrontendCutter",
    "BackendFirefighter",
]

# Topic corpora
topics = {
    "gaming": [
        "Anyone up for Dota2 tonight? We still need a stable support.",
        "Mythic+ this week is rough in WoW.",
        "I still have Genshin dailies to clear, give me ten minutes.",
        "Is anyone playing that new survival game lately?",
        "Three losses in a row in Dota and my mental is gone.",
        "The new patch icons look cleaner than before.",
        "Send me that one-file HTML mini game, I want to try it.",
        "Who can carry me for a few ranked wins today?",
        "I got second place in BR last night and lost to a pan.",
        "Did League matchmaking change again this season?",
        "I started another Elden Ring run. I cannot stop.",
        "My controller drift is wild, the character keeps walking.",
        "Guild match ran for two hours and my hands are numb.",
        "Do you watch all cutscenes or skip everything?",
        "I feel my win rate is better after one warm-up game.",
        "That boss phase two goes berserk with no reaction window.",
        "No ranked tonight, I do not want a losing streak before bed.",
        "Anyone wants to farm achievements? I need three hidden ones.",
        "This game optimization is funny, my GPU fan went full jet mode.",
        "I am practicing a new hero, do not flame me tonight.",
        "Who has the advantage, mouse-keyboard or controller players?",
        "I have become a mining robot in this crafting game.",
        "Event rewards are average, but the skin looks great.",
        "Overnight gaming session this weekend? I will stock coffee.",
        "Please no music in voice chat, I cannot hear footsteps.",
        "I learned a small trick that keeps me alive in teamfights.",
        "Any recommendations for 10-minute casual games?",
        "The random teammates are silent like I am playing single-player.",
        "I want to replay old games. Anyone for a classic server run?",
        "Goal for today: no tilt, no keyboard damage.",
    ],
    "coding": [
        "Any stable way to subscribe to Cursor from here recently?",
        "I hit a few issues while packaging with Tauri. Any tips?",
        "The domestic AI client only supports local models and feels limited.",
        "My MongoDB aggregation is painfully slow. Optimization ideas?",
        "How do you split bounded contexts for IM systems with DDD?",
        "AI coding is strong now, especially for refactoring tasks.",
        "I am adding AI chat summary to a game and doing gray release.",
        "That icon background is checkerboard, not true transparency.",
        "Fighting timezone bugs again today. UTC never ends.",
        "Frontend cache was stale and made me doubt my own code.",
        "Do you write API docs manually or generate them?",
        "Unit tests are all green, integration tests are all red.",
        "I changed one regex line and the logging pipeline exploded.",
        "This PR is 200 lines but reads like 2000.",
        "The ticket says tiny change, but it is half a refactor.",
        "Anyone running OpenTelemetry in production successfully?",
        "CI queue took twenty minutes and I already finished my coffee.",
        "My biggest fear is a random prod issue that cannot be reproduced.",
        "Wrong Redis expiry strategy almost caused cache avalanche.",
        "Do you keep TODO in code or always create tickets?",
        "GraphQL is flexible, but performance debugging is painful.",
        "I removed an N+1 query and the API got twice as fast.",
        "TypeScript type gymnastics are fun but read like riddles.",
        "I now understand why everyone pushes e2e testing.",
        "This bug only appears during the boss demo. Perfect timing.",
        "Local development with mocks or direct test environment?",
        "One index added and suddenly life is peaceful.",
        "I want to switch logs to structured format for easier incident work.",
        "A 3 a.m. alert ages people by ten years.",
        "Code review keywords today: naming, boundaries, fallbacks.",
    ],
    "travel": [
        "I am planning a spring trip to Kyoto. Any neighborhood recommendations for first-timers?",
        "For a 7-day Japan itinerary, how would you split time between Osaka and Kyoto?",
        "Has anyone done a northwest China road trip? Tips for fuel stops and route pacing?",
        "Flight prices are jumping every day. Should I lock a refundable ticket first?",
        "Between Xiamen and Sanya, which is better for a quiet beach vacation?",
        "My best Chengdu memory was a tiny local place with amazing trotters and iced jelly.",
        "Any city within a three-hour high-speed train ride for a weekend escape?",
        "I now plan trips by food map first, then build the daily route around meals.",
        "For international travel, do you prefer pocket Wi-Fi or an eSIM?",
        "Do you usually pay extra for hotel breakfast or skip it?",
        "I want to see Yunnan snow mountains. Should I do both Lijiang and Shangri-La?",
        "Timed reservations really save queue time at popular attractions.",
        "Is Bangkok plus Chiang Mai in one week too rushed?",
        "How do you split travel budget across transport, hotels, and food?",
        "Would you change your itinerary just for one famous restaurant?",
        "Going to Hokkaido in winter. Are anti-slip shoe covers necessary?",
        "Early flights are painful but they give you an extra half day to explore.",
        "24-inch or 26-inch suitcase for a one-week trip?",
        "If it is your first Europe trip, which cities are easiest to start with?",
        "I got lost in Chongqing once and found the best noodles of my life.",
        "Do you shoot travel photos on phone or camera when packing light?",
        "Anyone tried reverse tourism by traveling only in off-season months?",
        "I am planning a Fujian coastal food trip and want to include Quanzhou and Xiapu.",
        "Do you make a detailed itinerary or decide plans after arrival?",
        "Is a four-hour layover enough to leave the airport for one meal?",
        "I want to stay in homestays for local vibes but worry about hygiene and noise.",
        "My best trip decision was cutting attractions in half and slowing down.",
        "For northwest loop routes, sunglasses and sunscreen are absolutely mandatory.",
        "Any relaxed itinerary ideas for traveling with parents?",
        "Next trip rule: fewer check-ins, more walking, more local food.",
    ],
    "daily": [
        "What should we eat tonight? Let me check delivery discounts.",
        "Fast food got expensive again. Combo prices are wild.",
        "This weather makes me want a long nap.",
        "Admin, drop a red packet to boost group activity.",
        "No one replied, I am ordering food first.",
        "What day is it again? My calendar sense is gone.",
        "I do not want to work, I want early retirement.",
        "Where do you all find time to slack off?",
        "I just made coffee and it smells like life support.",
        "Lunch was too heavy and my afternoon productivity is halved.",
        "Any low-calorie but tasty late-night snack ideas?",
        "I have not reached 2,000 steps today. Too much indoors.",
        "Office AC is freezing and I already put on a jacket.",
        "After 3 p.m. my brain enters power-saving mode.",
        "Too many meetings and the day disappears.",
        "I plan to deep-clean my room this weekend.",
        "My package arrived but I am too lazy to go downstairs.",
        "I did early check-in for three days, almost failed on day four.",
        "Sleep quality has been bad and I keep waking up at night.",
        "Online movie night later?",
        "I left my water bottle in the meeting room again.",
        "A good breakfast really improves my mood.",
        "Who here tracks expenses consistently? I keep dropping it.",
        "Battery and energy both stay at 20 percent by afternoon.",
        "Heard an old song and got instant student-era memories.",
        "Today's achievement: cleared two items from my todo list.",
        "I will wake up early to exercise tomorrow. Marking this flag.",
        "Delivery rider worked hard, I left a five-star review.",
        "Friday night means no more meetings, please.",
        "Before 23:59 I just want five minutes of peace.",
    ],
}

quick_replies = [
    "lol",
    "true",
    "+1",
    "nice",
    "wild",
    "?",
    "say more",
    "makes sense",
    "agreed",
    "noted",
]

IMAGE_COUNT_PER_TOPIC = 5
IMAGE_PREFIX = "Sent an image: "

image_description_pool = {
    "gaming": [
        "Dota2 river fight screenshot where three Radiant heroes kite at low HP while Dire chases downhill.",
        "WoW raid final boss berserk moment with healer mana almost empty and everyone's HP in danger.",
        "Genshin Abyss floor 12 clear with only 12 seconds left and huge crit numbers across the screen.",
        "Battle royale final circle with four squads left, smoke everywhere, and two teams close-range fighting near airdrop.",
        "Action game boss phase two frame where player dodges red zones with only one sliver of HP.",
        "MOBA end screen showing only 1k gold difference and MVP with twenty assists.",
        "RPG map screenshot of snowy night camp where teammates trade rare materials.",
        "Racing game finish replay where first place wins by 0.03 seconds.",
    ],
    "coding": [
        "AI coding tool screenshot shows dependency conflict and suggests upgrading Node to LTS.",
        "Code completion comparison with handwritten function on the left and AI version with tests on the right.",
        "Troubleshooting flowchart from issue reproduction to rollback plan with owner for each step.",
        "PR page with twenty comments focused on unclear naming and missing exception handling.",
        "Monitoring dashboard shows latency spike and flame graph points to slow query plus cache miss hotspot.",
        "IDE screenshot after multi-file refactor where type checks pass but two e2e tests still fail.",
        "Documentation page listing practical plugins for packet capture, mock generation, and log tracing templates.",
        "CI pipeline window shows retry succeeded and build time dropped from 18 to 9 minutes.",
    ],
    "travel": [
        "Photo shows a sunset beach promenade with warm orange sky and people taking slow evening walks.",
        "Airport gate screenshot with boarding lines, carry-ons, and an on-time departure board.",
        "Night shot of an old town street with lanterns, stone pavement, and long queues at snack stalls.",
        "Road-trip viewpoint between mountains where snow peaks are visible in the distance.",
        "Homestay breakfast table with fresh bread, fruit, and a regional noodle soup.",
        "Busy night market scene full of grilled skewers and seafood under neon signs.",
        "Museum exterior and plaza under clear weather with travelers resting near a fountain.",
        "High-speed train window view over rapeseed fields, with a map and coffee on the tray table.",
    ],
    "daily": [
        "Late-night barbecue stand photo with skewers sizzling and cold cola bottle covered in mist.",
        "Weekend camping shot with canopy and fold chairs set up while friends brew coffee by a small stove.",
        "Dessert shop window full of strawberry cakes and croissants with queue around the corner.",
        "Amusement park fireworks at night with ferris wheel lights on and everyone recording on phones.",
        "Afternoon park photo with people walking dogs and a bench holding milk tea, fries, and camera bag.",
        "Beach sunset scene with orange-pink sky, people flying kites, and someone playing guitar.",
        "Hotpot table photo packed with sliced beef and tripe while broth boils hard.",
        "Weekend board game session with dice and cards all over the table and nonstop laughter.",
    ],
}

# Each user only talks about one or two topics.
user_topic_map = {
    "IdleWizard": ["daily", "gaming"],
    "FullStackNinja": ["coding", "daily"],
    "TowerMage": ["gaming"],
    "DipBuyer": ["travel"],
    "TeyvatGrinder": ["gaming", "daily"],
    "Web3Scout": ["travel", "coding"],
    "CoderOne": ["coding"],
    "FriedChickenFan": ["daily"],
    "CasualGamer": ["gaming", "daily"],
    "MidnightThinker": ["travel", "daily"],
    "BugFactory": ["coding"],
    "HairlineHero": ["coding", "daily"],
    "CloudGamer": ["gaming"],
    "OldWang": ["daily", "travel"],
    "DesignBuddy": ["coding", "daily"],
    "ArchMaster": ["coding"],
    "SlackChampion": ["daily"],
    "TakeoutCritic": ["daily", "gaming"],
    "FrontendCutter": ["coding"],
    "BackendFirefighter": ["coding", "travel"],
}

# Reverse mapping: which users can post under each topic.
topic_user_map = {
    topic: [user for user, allowed_topics in user_topic_map.items() if topic in allowed_topics]
    for topic in topics
}


def generate_timestamps(num_records, start_time, end_time):
    """Generate sorted timestamps in range while covering both endpoints."""
    if num_records <= 0:
        return []

    total_seconds = int((end_time - start_time).total_seconds())
    if num_records == 1:
        return [start_time]
    if num_records > total_seconds + 1:
        raise ValueError("Record count exceeds second-level time capacity.")

    middle_count = num_records - 2
    middle_offsets = (
        sorted(random.sample(range(1, total_seconds), middle_count))
        if middle_count > 0
        else []
    )
    offsets = [0] + middle_offsets + [total_seconds]
    return [start_time + timedelta(seconds=offset) for offset in offsets]


def build_topic_image_descriptions():
    """Sample 5 image descriptions per topic."""
    descriptions = {}
    for topic in topics:
        pool = image_description_pool[topic]
        if len(pool) < IMAGE_COUNT_PER_TOPIC:
            raise ValueError(f"Not enough image descriptions for {topic}.")
        descriptions[topic] = random.sample(pool, IMAGE_COUNT_PER_TOPIC)
    return descriptions


def build_image_message_plan(num_records):
    """Build a fixed plan with 20 image-description messages (5 per topic)."""
    topic_descriptions = build_topic_image_descriptions()
    image_payloads = [
        (topic, f"{IMAGE_PREFIX}{description}")
        for topic in topics
        for description in topic_descriptions[topic]
    ]
    if num_records < len(image_payloads):
        raise ValueError("Total records are insufficient for 20 image-description rows.")

    # Distribute image rows evenly across the full message range.
    image_count = len(image_payloads)
    slots = [((idx + 1) * num_records) // (image_count + 1) for idx in range(image_count)]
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


def save_records_to_xlsx(records, output_path="chat_history_1000_en.xlsx"):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "chat_history"
    sheet.append(["msg_id", "time", "user", "content"])

    for msg_id, time_str, user, content in records:
        sheet.append([msg_id, time_str, user, content])

    sheet.column_dimensions["A"].width = 10
    sheet.column_dimensions["B"].width = 22
    sheet.column_dimensions["C"].width = 20
    sheet.column_dimensions["D"].width = 95

    workbook.save(output_path)


def main():
    records = generate_chat_records(1000)
    save_records_to_xlsx(records, "chat_history_1000_en.xlsx")
    print(
        "Generated 1000 English chat records (2026-03-05 08:00:00 - 23:59:59), "
        "including 20 image-description rows. Saved to chat_history_1000_en.xlsx"
    )


if __name__ == "__main__":
    main()
