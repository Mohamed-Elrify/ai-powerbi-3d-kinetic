import { formattingSettings } from "powerbi-visuals-utils-formattingmodel";

const METRIC_OPTIONS = [
  { value: "margin", displayName: "Profitability (Gross Margin %)" },
  { value: "reservation", displayName: "Fulfillment Risk (Reservation %)" }
];

const SPEED_OPTIONS = [
  { value: "normal", displayName: "Normal" },
  { value: "fast", displayName: "Fast" },
  { value: "slow", displayName: "Slow" }
];

const CURRENCY_OPTIONS = [
  { value: "$", displayName: "$ (USD)" },
  { value: "SAR ", displayName: "SAR" },
  { value: "EGP ", displayName: "EGP" },
  { value: "€", displayName: "€ (EUR)" },
  { value: "", displayName: "None" }
];

const color = (name: string, displayName: string, value: string) =>
  new formattingSettings.ColorPicker({ name, displayName, value: { value } });

class WorldSettingsCard extends formattingSettings.SimpleCard {
  colorMetric = new formattingSettings.ItemDropdown({
    name: "colorMetric",
    displayName: "Default Story Lens",
    items: METRIC_OPTIONS,
    value: METRIC_OPTIONS[0]
  });

  vanSpeed = new formattingSettings.ItemDropdown({
    name: "vanSpeed",
    displayName: "Fleet Animation Speed",
    items: SPEED_OPTIONS,
    value: SPEED_OPTIONS[0]
  });

  currencySymbol = new formattingSettings.ItemDropdown({
    name: "currencySymbol",
    displayName: "Currency Symbol",
    items: CURRENCY_OPTIONS,
    value: CURRENCY_OPTIONS[0]
  });

  lowColor = color("lowColor", "Risk / Low Margin Color", "#DC2626");
  highColor = color("highColor", "Healthy / High Margin Color", "#1D4ED8");

  name: string = "worldSettings";
  displayName: string = "AI-Power BI-3D Settings";
  slices = [this.colorMetric, this.vanSpeed, this.currencySymbol, this.lowColor, this.highColor];
}

export class VisualFormattingSettingsModel extends formattingSettings.Model {
  worldSettings = new WorldSettingsCard();
  cards = [this.worldSettings];
}