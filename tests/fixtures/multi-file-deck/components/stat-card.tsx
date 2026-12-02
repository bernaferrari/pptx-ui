/** @jsxImportSource @pptx-ui/jsx */
import { Column, Text } from "@pptx-ui/jsx";
import type { RawElement } from "@pptx-ui/core";
import { themeLabel } from "../theme.ts";

export interface StatCardProps {
  readonly id: string;
  readonly label: string;
  readonly value: string;
  readonly accent?: string;
}

export function StatCard({ id, label, value, accent = "111111" }: StatCardProps): RawElement {
  return (
    <Column id={id} style={{ gap: 4 }}>
      <Text id={`${id}--value`} role="title">
        {`${value} ${themeLabel}`}
      </Text>
      <Text id={`${id}--label`} role="body">
        {label}
      </Text>
    </Column>
  ) as RawElement;
}
