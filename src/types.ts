export type ToolSection = "home" | "formulas" | "banking" | "charts" | "audit";

export type FormulaTool = {
  id: string;
  name: string;
  category: "Core" | "Credit" | "Investment" | "Risk";
  description: string;
  formula: (address: string) => string;
  format?: string;
  requirement?: string;
};

export type LoanInput = {
  principal: number;
  annualRate: number;
  years: number;
  collateralValue: number;
  annualIncome: number;
  annualDebt: number;
};

export type ActionResult = {
  title: string;
  detail: string;
};

export type ChartKind = "column" | "line" | "pie";
