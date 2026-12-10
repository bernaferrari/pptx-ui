// Stress decks for the benchmark: one dense, one multilingual. Built with the
// function-call API so they need no transpilation.
import type { RawElement } from "@pptx-ui/core";
import { Box, Chart, Column, Deck, Row, Slide, Table, Text } from "@pptx-ui/core/jsx";

const REGIONS = ["North", "South", "East", "West", "Central", "Coastal"];

/** 30 slides of cards, 14-row tables and charts: 150 laid-out nodes and 140 table rows. */
export function denseDeck(): RawElement {
  const slides = Array.from({ length: 30 }, (_, index) => {
    const id = `dense-${index + 1}`;
    const kind = index % 3;
    const title = Text({
      id: `${id}--title`,
      role: "title",
      children: `Regional review ${index + 1}: what moved this week`,
    });
    if (kind === 0) {
      return Slide({
        id,
        title: `Review ${index + 1}`,
        children: [
          title,
          Row({
            id: `${id}--cards`,
            style: { flexGrow: 1, gap: 12 },
            children: REGIONS.slice(0, 3).map((region, card) =>
              Column({
                id: `${id}--card-${card}`,
                style: { flexGrow: 1, flexBasis: 0, gap: 6, padding: 12, backgroundColor: "F4F4F5", borderRadius: 8 },
                children: [
                  Text({ id: `${id}--card-${card}--head`, role: "heading", children: `${region} region` }),
                  Text({
                    id: `${id}--card-${card}--body`,
                    style: { fontSize: 12, maxLines: 6, overflow: "shrink", minFontSize: 11 },
                    children: `Orders rose ${card + 3}% on the week as covered pickup lockers opened in ${region.toLowerCase()} stores. Returns held flat and wait times fell by ${card + 1} minutes at peak.`,
                  }),
                ],
              }),
            ),
          }),
        ],
      });
    }
    if (kind === 1) {
      return Slide({
        id,
        title: `Review ${index + 1}`,
        style: { gap: 12 },
        children: [
          title,
          Table({
            id: `${id}--table`,
            header: true,
            fontSize: 10,
            style: { flexGrow: 1 },
            columns: [{ header: "Store" }, { header: "Region" }, { header: "Orders" }, { header: "Change" }],
            rows: Array.from({ length: 14 }, (_, row) => [
              `Store ${index * 14 + row + 1}`,
              REGIONS[row % REGIONS.length] ?? "North",
              String(1200 + row * 37),
              `${(row % 5) - 2}%`,
            ]),
          }),
        ],
      });
    }
    return Slide({
      id,
      title: `Review ${index + 1}`,
      children: [
        title,
        Chart({
          id: `${id}--chart`,
          kind: index % 2 ? "line" : "bar",
          title: "Orders by region",
          categories: ["W1", "W2", "W3", "W4", "W5", "W6"],
          series: REGIONS.slice(0, 3).map((region, series) => ({
            name: region,
            values: [10, 12, 11, 14, 15, 17].map((value) => value + series * 3),
          })),
        }),
      ],
    });
  });
  return Deck({ id: "dense", title: "Dense benchmark", children: slides });
}

/** Lines that exercise each script's wrapping rules: ideographs, kinsoku, Hangul spaces, RTL, Devanagari, Thai and long compounds. */
export const MULTILINGUAL_SAMPLES: ReadonlyArray<{
  readonly language: string;
  readonly title: string;
  readonly body: string;
}> = [
  {
    language: "ja-JP",
    title: "今四半期、すべての地域で売上が伸びました",
    body: "屋根付きの受け取りロッカーを導入した店舗では、「待ち時間」が平均で三分短くなり、返品率も変わりませんでした。来月はEnglish表記の案内を追加します。",
  },
  {
    language: "zh-CN",
    title: "本季度各地区销售额均实现增长",
    body: "引入有顶自提柜的门店，高峰时段的平均等待时间缩短了三分钟，退货率保持稳定。下个月我们将在另外十二家门店推广这一做法。",
  },
  {
    language: "ko-KR",
    title: "이번 분기 모든 지역에서 매출이 늘었습니다",
    body: "지붕이 있는 픽업 보관함을 설치한 매장에서는 혼잡 시간대 평균 대기 시간이 3분 줄었고 반품률은 그대로였습니다.",
  },
  {
    language: "ar-SA",
    title: "نمت المبيعات في كل المناطق هذا الربع",
    body: "في المتاجر التي أضافت خزائن استلام مغطاة، انخفض متوسط وقت الانتظار في أوقات الذروة بثلاث دقائق، وبقي معدل الإرجاع ثابتاً.",
  },
  {
    language: "he-IL",
    title: "המכירות גדלו בכל האזורים ברבעון הזה",
    body: "בחנויות שהוסיפו תאי איסוף מקורים, זמן ההמתנה הממוצע בשעות העומס ירד בשלוש דקות ושיעור ההחזרות נשאר יציב.",
  },
  {
    language: "hi-IN",
    title: "इस तिमाही हर क्षेत्र में बिक्री बढ़ी",
    body: "जिन दुकानों में ढके हुए पिकअप लॉकर लगाए गए, वहाँ व्यस्त समय में औसत प्रतीक्षा तीन मिनट कम हुई और वापसी की दर स्थिर रही।",
  },
  {
    language: "th-TH",
    title: "ยอดขายเพิ่มขึ้นในทุกภูมิภาคในไตรมาสนี้",
    body: "ร้านที่ติดตั้งตู้รับสินค้าแบบมีหลังคาช่วยลดเวลารอเฉลี่ยในช่วงเวลาเร่งด่วนลงสามนาทีและอัตราการคืนสินค้ายังคงที่",
  },
  {
    language: "de-DE",
    title: "Umsatzwachstum in allen Regionen",
    body: "Die Kundenzufriedenheitsumfrageergebnisse zeigen, dass überdachte Abholschließfächer die durchschnittliche Wartezeit zur Hauptverkehrszeit um drei Minuten verkürzt haben.",
  },
];

export function multilingualDeck(): RawElement {
  return Deck({
    id: "multilingual",
    title: "Multilingual benchmark",
    children: MULTILINGUAL_SAMPLES.map((sample, index) =>
      Slide({
        id: `lang-${index + 1}`,
        title: sample.language,
        children: [
          Text({ id: `lang-${index + 1}--title`, role: "title", children: sample.title }),
          Row({
            id: `lang-${index + 1}--columns`,
            style: { flexGrow: 1, gap: 24 },
            children: [
              Box({
                id: `lang-${index + 1}--wide`,
                style: { flexGrow: 2, flexBasis: 0 },
                children: Text({ id: `lang-${index + 1}--body`, style: { fontSize: 20 }, children: sample.body }),
              }),
              Box({
                id: `lang-${index + 1}--narrow`,
                style: { flexGrow: 1, flexBasis: 0 },
                children: Text({
                  id: `lang-${index + 1}--narrow-body`,
                  style: { fontSize: 14 },
                  children: sample.body,
                }),
              }),
            ],
          }),
        ],
      }),
    ),
  });
}
