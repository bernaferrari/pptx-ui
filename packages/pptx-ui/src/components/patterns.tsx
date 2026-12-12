/** @jsxImportSource @pptx-ui/core */
import { token, type ImageFit, type RawChild, type RawElement, type ThemeOverride } from "@pptx-ui/core";
import { Box, Column, Image, List, ListItem, Row, Shape, Slide, Text, ThemeProvider } from "@pptx-ui/core/jsx";
import { assertContentBudget, type ContentBudget } from "./budget.js";
import { SlideHeader } from "./primitives.js";

/**
 * The everyday slide patterns: cover, section, agenda, bullets, two columns,
 * image with text, comparison and quote. Each reads theme tokens only, checks
 * its content budget, and gives every editable leaf a stable `<id>--*` id.
 */

const SLIDE_STYLE = { padding: 48, gap: 24 } as const;

/** A list entry: plain text, rich content, or an item with a nesting level. */
export type PatternListItem = string | { id?: string; level?: number; content: RawChild };

function idSegment(component: string, value: string): string {
  if (!/^[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(value)) {
    throw new Error(
      `${component} id must be a stable segment of letters, numbers, "_" or "-"; received ${JSON.stringify(value)}.`,
    );
  }
  return value;
}

function textLength(value: RawChild): number {
  if (typeof value === "string" || typeof value === "number") return String(value).length;
  if (Array.isArray(value)) return value.reduce((total: number, child) => total + textLength(child), 0);
  if (typeof value === "object" && value !== null) {
    // Semantic elements keep children on the element; React elements keep them on props.
    if ("children" in value) return textLength((value as RawElement).children as RawChild);
    const props = (value as { props?: { children?: unknown } }).props;
    if (props && "children" in props) return textLength(props.children as RawChild);
  }
  return 0;
}

function patternList(
  id: string,
  items: readonly PatternListItem[],
  options: { ordered?: boolean; fontSize?: number; maxCharacters: number; component: string },
): RawElement {
  const seen = new Set<string>();
  return (
    <List
      id={id}
      role="body"
      {...(options.ordered ? { ordered: true } : {})}
      style={{
        flexShrink: 1,
        minHeight: 0,
        fontSize: options.fontSize ?? 20,
        minFontSize: 14,
        lineHeight: 1.3,
        overflow: "shrink",
      }}
    >
      {items.map((item, index) => {
        const entry = typeof item === "string" ? { content: item } : item;
        const itemId =
          entry.id === undefined ? `${id}-${index + 1}` : `${id}-${idSegment(options.component, entry.id)}`;
        if (seen.has(itemId)) throw new Error(`${options.component} item ids must be unique; duplicate ${itemId}.`);
        seen.add(itemId);
        if (textLength(entry.content) > options.maxCharacters) {
          throw new Error(
            `${options.component} content budget exceeded:\n- item ${index + 1} contains ${textLength(entry.content)} characters; budget is ${options.maxCharacters}.`,
          );
        }
        return (
          <ListItem id={itemId} {...(entry.level === undefined ? {} : { level: entry.level })}>
            {entry.content}
          </ListItem>
        );
      })}
    </List>
  ) as RawElement;
}

const titleBudget: ContentBudget = {
  title: { maxCharacters: 90, maxWords: 14 },
  description: { maxCharacters: 200, maxWords: 32 },
};

export interface TitleSlideProps {
  id: string;
  title: string;
  /** One sentence under the title. */
  subtitle?: string;
  /** Small caps line above the title, such as a team or event. */
  eyebrow?: string;
  /** Presenter, date or venue, in the bottom-left corner. */
  byline?: string;
}

/** A cover slide in the theme's own colors. For a dark brand opener, see `HeroSlide`. */
export function TitleSlide({ id, title, subtitle, eyebrow, byline }: TitleSlideProps): RawElement {
  assertContentBudget(
    "TitleSlide",
    { title, ...(subtitle === undefined ? {} : { description: subtitle }) },
    titleBudget,
  );
  return (
    <Slide id={id} title={title} style={{ ...SLIDE_STYLE, padding: 64, justifyContent: "space-between" }}>
      <Shape
        id={`${id}--rule`}
        kind="rect"
        fill={token("colors.primary")}
        style={{ width: 56, height: 6, borderRadius: 3 }}
      />
      <Column style={{ gap: 16, maxWidth: 760 }}>
        {eyebrow ? (
          <Text id={`${id}--eyebrow`} role="label" style={{ color: token("colors.primaryInk"), letterSpacing: 1.4 }}>
            {eyebrow}
          </Text>
        ) : null}
        <Text
          id={`${id}--title`}
          role="display"
          style={{ maxLines: 3, minFontSize: 32, overflow: "shrink", textWrap: "balance" }}
        >
          {title}
        </Text>
        {subtitle ? (
          <Text
            id={`${id}--subtitle`}
            role="body"
            style={{
              color: token("colors.mutedForeground"),
              fontSize: 20,
              maxLines: 3,
              minFontSize: 15,
              overflow: "shrink",
            }}
          >
            {subtitle}
          </Text>
        ) : null}
      </Column>
      {byline ? (
        <Text id={`${id}--byline`} role="caption" style={{ color: token("colors.mutedForeground"), maxLines: 1 }}>
          {byline}
        </Text>
      ) : (
        <Box />
      )}
    </Slide>
  ) as RawElement;
}

const sectionTheme: ThemeOverride = {
  colors: {
    foreground: "FFFFFF",
    mutedForeground: "E6ECF2",
    primaryInk: "FFFFFF",
  },
};

export interface SectionSlideProps {
  id: string;
  title: string;
  /** Section number or short label, shown large above the title, such as "02". */
  number?: string;
  description?: string;
}

/** A divider between parts of a deck, on the theme's primary color. */
export function SectionSlide({ id, title, number, description }: SectionSlideProps): RawElement {
  assertContentBudget(
    "SectionSlide",
    { title, ...(description === undefined ? {} : { description }) },
    { title: { maxCharacters: 60, maxWords: 9 }, description: { maxCharacters: 160, maxWords: 26 } },
  );
  return (
    <Slide
      id={id}
      title={title}
      background={token("colors.primary")}
      style={{ ...SLIDE_STYLE, padding: 64, justifyContent: "center" }}
    >
      <ThemeProvider value={sectionTheme}>
        <Column style={{ gap: 14, maxWidth: 720 }}>
          {number ? (
            <Text
              id={`${id}--number`}
              role="display"
              style={{ color: token("colors.mutedForeground"), fontSize: 56, maxLines: 1 }}
            >
              {number}
            </Text>
          ) : null}
          <Text
            id={`${id}--title`}
            role="display"
            style={{
              color: token("colors.foreground"),
              maxLines: 2,
              minFontSize: 30,
              overflow: "shrink",
              textWrap: "balance",
            }}
          >
            {title}
          </Text>
          {description ? (
            <Text
              id={`${id}--description`}
              role="body"
              style={{
                color: token("colors.mutedForeground"),
                fontSize: 19,
                maxLines: 3,
                minFontSize: 15,
                overflow: "shrink",
              }}
            >
              {description}
            </Text>
          ) : null}
        </Column>
      </ThemeProvider>
    </Slide>
  ) as RawElement;
}

export interface AgendaSlideProps {
  id: string;
  title?: string;
  /** Two to eight agenda entries. */
  items: readonly string[];
  /** 0-based index of the entry to highlight, for a "where we are" agenda. */
  current?: number;
}

/** Numbered agenda; `current` highlights one entry and dims the rest. */
export function AgendaSlide({ id, title = "Agenda", items, current }: AgendaSlideProps): RawElement {
  assertContentBudget(
    "AgendaSlide",
    { title, itemCount: items.length },
    {
      title: { maxCharacters: 40, maxWords: 6 },
      items: { min: 2, max: 8 },
    },
  );
  if (current !== undefined && !(Number.isInteger(current) && current >= 0 && current < items.length)) {
    throw new Error(`AgendaSlide current must be an index from 0 to ${items.length - 1}.`);
  }
  return (
    <Slide id={id} title={title} style={SLIDE_STYLE}>
      <Text id={`${id}--title`} role="title" style={{ maxLines: 1 }}>
        {title}
      </Text>
      <Column id={`${id}--items`} style={{ flexGrow: 1, gap: items.length > 5 ? 10 : 16, justifyContent: "center" }}>
        {items.map((item, index) => {
          const active = current === undefined || current === index;
          return (
            <Row style={{ gap: 20, alignItems: "center" }}>
              <Text
                id={`${id}--number-${index + 1}`}
                role="heading"
                style={{
                  width: 44,
                  flexShrink: 0,
                  color: active ? token("colors.primaryInk") : token("colors.mutedForeground"),
                  maxLines: 1,
                }}
              >
                {String(index + 1).padStart(2, "0")}
              </Text>
              <Text
                id={`${id}--item-${index + 1}`}
                role="heading"
                style={{
                  flexGrow: 1,
                  flexBasis: 0,
                  color: active ? token("colors.foreground") : token("colors.mutedForeground"),
                  fontWeight: current === index ? 700 : 500,
                  maxLines: 1,
                  minFontSize: 16,
                  overflow: "shrink",
                }}
              >
                {item}
              </Text>
            </Row>
          );
        })}
      </Column>
    </Slide>
  ) as RawElement;
}

export interface BulletsSlideProps {
  id: string;
  title: string;
  eyebrow?: string;
  description?: string;
  /** Two to seven entries. Strings, or `{ content, level }` for rich or nested entries. */
  items: readonly PatternListItem[];
  ordered?: boolean;
}

/** The workhorse: a header and one native bulleted (or numbered) list. */
export function BulletsSlide({ id, title, eyebrow, description, items, ordered }: BulletsSlideProps): RawElement {
  assertContentBudget(
    "BulletsSlide",
    { title, ...(description === undefined ? {} : { description }), itemCount: items.length },
    {
      title: { maxCharacters: 82, maxWords: 13 },
      description: { maxCharacters: 180, maxWords: 28 },
      items: { min: 1, max: 7 },
    },
  );
  return (
    <Slide id={id} title={title} style={SLIDE_STYLE}>
      <SlideHeader
        id={`${id}--header`}
        title={title}
        {...(eyebrow === undefined ? {} : { eyebrow })}
        {...(description === undefined ? {} : { description })}
      />
      {patternList(`${id}--items`, items, {
        component: "BulletsSlide",
        maxCharacters: 140,
        // Fewer items read from further back; the list still shrinks to fit if it must.
        fontSize: items.length <= 4 ? 26 : items.length <= 6 ? 23 : 20,
        ...(ordered ? { ordered } : {}),
      })}
    </Slide>
  ) as RawElement;
}

export interface TwoColumnSlideProps {
  id: string;
  title: string;
  eyebrow?: string;
  description?: string;
  left: RawChild;
  right: RawChild;
  /** Optional heading above each column. */
  leftHeading?: string;
  rightHeading?: string;
  /** Share of the width the left column takes, from 0.25 to 0.75. Defaults to 0.5. */
  split?: number;
}

/** A header over two columns of any content: text, lists, tables, charts or images. */
export function TwoColumnSlide({
  id,
  title,
  eyebrow,
  description,
  left,
  right,
  leftHeading,
  rightHeading,
  split = 0.5,
}: TwoColumnSlideProps): RawElement {
  assertContentBudget(
    "TwoColumnSlide",
    { title, ...(description === undefined ? {} : { description }) },
    { title: { maxCharacters: 82, maxWords: 13 }, description: { maxCharacters: 180, maxWords: 28 } },
  );
  if (!(split >= 0.25 && split <= 0.75)) throw new Error("TwoColumnSlide split must be between 0.25 and 0.75.");
  const column = (side: "left" | "right", heading: string | undefined, content: RawChild, grow: number) => (
    <Column id={`${id}--${side}`} style={{ flexGrow: grow, flexBasis: 0, minWidth: 0, minHeight: 0, gap: 12 }}>
      {heading ? (
        <Text id={`${id}--${side}-heading`} role="heading" style={{ maxLines: 1 }}>
          {heading}
        </Text>
      ) : null}
      {typeof content === "string" ? (
        <Text id={`${id}--${side}-body`} role="body" style={{ minFontSize: 14, overflow: "shrink" }}>
          {content}
        </Text>
      ) : (
        content
      )}
    </Column>
  );
  return (
    <Slide id={id} title={title} style={SLIDE_STYLE}>
      <SlideHeader
        id={`${id}--header`}
        title={title}
        {...(eyebrow === undefined ? {} : { eyebrow })}
        {...(description === undefined ? {} : { description })}
      />
      <Row style={{ flexGrow: 1, gap: 40, minHeight: 0 }}>
        {column("left", leftHeading, left, split)}
        {column("right", rightHeading, right, 1 - split)}
      </Row>
    </Slide>
  ) as RawElement;
}

export interface ImageTextSlideProps {
  id: string;
  title: string;
  eyebrow?: string;
  /** A paragraph, or bullets when given an array. */
  body?: string | readonly PatternListItem[];
  image: { src: string; alt: string; fit?: ImageFit };
  /** Which side the image sits on. Defaults to `right`. */
  imageSide?: "left" | "right";
}

/** A full-height image beside a title and a paragraph or bullets. */
export function ImageTextSlide({
  id,
  title,
  eyebrow,
  body,
  image,
  imageSide = "right",
}: ImageTextSlideProps): RawElement {
  assertContentBudget(
    "ImageTextSlide",
    {
      title,
      ...(typeof body === "string" ? { description: body } : {}),
      ...(Array.isArray(body) ? { itemCount: body.length } : {}),
    },
    {
      title: { maxCharacters: 70, maxWords: 11 },
      description: { maxCharacters: 320, maxWords: 55 },
      items: { max: 5 },
    },
  );
  const text = (
    <Column id={`${id}--content`} style={{ flexGrow: 1, flexBasis: 0, minWidth: 0, gap: 16, justifyContent: "center" }}>
      {eyebrow ? (
        <Text id={`${id}--eyebrow`} role="label" style={{ color: token("colors.primaryInk"), letterSpacing: 1.4 }}>
          {eyebrow}
        </Text>
      ) : null}
      <Text
        id={`${id}--title`}
        role="title"
        style={{ maxLines: 3, minFontSize: 24, overflow: "shrink", textWrap: "balance" }}
      >
        {title}
      </Text>
      {typeof body === "string" ? (
        <Text
          id={`${id}--body`}
          role="body"
          style={{ color: token("colors.mutedForeground"), minFontSize: 14, overflow: "shrink" }}
        >
          {body}
        </Text>
      ) : body ? (
        patternList(`${id}--items`, body, { component: "ImageTextSlide", maxCharacters: 120, fontSize: 20 })
      ) : null}
    </Column>
  );
  const picture = (
    <Image
      id={`${id}--image`}
      src={image.src}
      alt={image.alt}
      fit={image.fit ?? "cover"}
      style={{ flexGrow: 1, flexBasis: 0, minWidth: 0, borderRadius: token("radii.lg") }}
    />
  );
  return (
    <Slide id={id} title={title} style={{ ...SLIDE_STYLE, flexDirection: "row", gap: 40 }}>
      {imageSide === "left" ? [picture, text] : [text, picture]}
    </Slide>
  ) as RawElement;
}

export interface ComparisonSide {
  title: string;
  /** Up to five entries. */
  items: readonly PatternListItem[];
  /** Tone of the side's top rule. Defaults to `muted` on the left and `primary` on the right. */
  tone?: "muted" | "primary" | "accent" | "success" | "warning" | "destructive";
}

export interface ComparisonSlideProps {
  id: string;
  title: string;
  eyebrow?: string;
  left: ComparisonSide;
  right: ComparisonSide;
  /** One line under the comparison stating the conclusion. */
  verdict?: string;
}

/** Two options side by side, such as before and after, or build and buy. */
export function ComparisonSlide({ id, title, eyebrow, left, right, verdict }: ComparisonSlideProps): RawElement {
  assertContentBudget(
    "ComparisonSlide",
    { title, ...(verdict === undefined ? {} : { description: verdict }) },
    {
      title: { maxCharacters: 82, maxWords: 13 },
      description: { maxCharacters: 140, maxWords: 24 },
    },
  );
  for (const side of [left, right]) {
    assertContentBudget(
      "ComparisonSlide",
      { title: side.title, itemCount: side.items.length },
      {
        title: { maxCharacters: 40, maxWords: 6 },
        items: { min: 1, max: 5 },
      },
    );
  }
  const card = (key: "left" | "right", side: ComparisonSide, fallbackTone: NonNullable<ComparisonSide["tone"]>) => {
    const tone = side.tone ?? fallbackTone;
    return (
      <Column
        id={`${id}--${key}`}
        style={{
          flexGrow: 1,
          flexBasis: 0,
          minWidth: 0,
          minHeight: 0,
          gap: 14,
          padding: [0, 24, 24, 24],
          backgroundColor: token("colors.card"),
          borderColor: token("colors.border"),
          borderWidth: 1,
          borderRadius: token("radii.lg"),
        }}
      >
        <Shape
          kind="rect"
          fill={token(tone === "muted" ? "colors.border" : `colors.${tone}`)}
          style={{ height: 4, margin: [0, -24, 6, -24] }}
        />
        <Text id={`${id}--${key}-title`} role="heading" style={{ maxLines: 1 }}>
          {side.title}
        </Text>
        {patternList(`${id}--${key}-items`, side.items, {
          component: "ComparisonSlide",
          maxCharacters: 100,
          fontSize: 19,
        })}
      </Column>
    );
  };
  return (
    <Slide id={id} title={title} style={SLIDE_STYLE}>
      <SlideHeader id={`${id}--header`} title={title} {...(eyebrow === undefined ? {} : { eyebrow })} />
      <Row style={{ flexGrow: 1, gap: 24, minHeight: 0 }}>
        {card("left", left, "muted")}
        {card("right", right, "primary")}
      </Row>
      {verdict ? (
        <Text
          id={`${id}--verdict`}
          role="body"
          style={{ fontWeight: 600, maxLines: 2, minFontSize: 14, overflow: "shrink" }}
        >
          {verdict}
        </Text>
      ) : null}
    </Slide>
  ) as RawElement;
}

export interface QuoteSlideProps {
  id: string;
  quote: string;
  /** Who said it. */
  author: string;
  /** Their role or organization. */
  role?: string;
  /** Slide title for screen readers and the outline. Defaults to the author's name. */
  title?: string;
}

/** One large quotation with its attribution. */
export function QuoteSlide({ id, quote, author, role, title }: QuoteSlideProps): RawElement {
  assertContentBudget(
    "QuoteSlide",
    { title: author, description: quote },
    {
      title: { maxCharacters: 60 },
      description: { maxCharacters: 260, maxWords: 48 },
    },
  );
  return (
    <Slide
      id={id}
      title={title ?? `Quote from ${author}`}
      style={{ ...SLIDE_STYLE, padding: 72, justifyContent: "center" }}
    >
      <Text
        id={`${id}--mark`}
        role="display"
        style={{ color: token("colors.primaryInk"), fontSize: 88, lineHeight: 0.9, maxLines: 1 }}
      >
        “
      </Text>
      <Text
        id={`${id}--quote`}
        role="title"
        style={{
          fontWeight: 500,
          lineHeight: 1.3,
          maxLines: 6,
          minFontSize: 20,
          overflow: "shrink",
          textWrap: "balance",
        }}
      >
        {quote}
      </Text>
      <Column style={{ gap: 4 }}>
        <Text id={`${id}--author`} role="heading" style={{ maxLines: 1 }}>
          {author}
        </Text>
        {role ? (
          <Text id={`${id}--role`} role="body" style={{ color: token("colors.mutedForeground"), maxLines: 1 }}>
            {role}
          </Text>
        ) : null}
      </Column>
    </Slide>
  ) as RawElement;
}
