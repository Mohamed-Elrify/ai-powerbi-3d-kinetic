import powerbi from "powerbi-visuals-api";
import * as THREE from "three";
import { FormattingSettingsService } from "powerbi-visuals-utils-formattingmodel";
import { VisualFormattingSettingsModel } from "./settings";

interface ProductStat {
  name: string;
  stock: number;
  reserved: number;
  sales: number;
  margin: number;
  marginPct: number;
  reservationPct: number;
  selectionIds: powerbi.visuals.ISelectionId[];
}

interface LocationStat {
  name: string;
  isOnline: boolean;
  stock: number;
  reserved: number;
  sales: number;
  margin: number;
  marginPct: number;
  reservationPct: number;
  selectionIds: powerbi.visuals.ISelectionId[];
}

interface PairFlow {
  prodName: string;
  locName: string;
  sales: number;
  stock: number;
  margin: number;
}

interface FloatingLabel {
  el: HTMLDivElement;
  anchor: THREE.Object3D;
  column: "fixed" | "brand" | "gateway";
  minGap: number;
  screenX: number;
  screenY: number;
  visible: boolean;
}

interface RibbonEntry {
  mesh: THREE.Mesh;
  material: THREE.MeshPhysicalMaterial;
  baseOpacity: number;
  sourceKey: string;
  targetKey: string;
}

interface FlowParticle {
  mesh: THREE.Mesh;
  curve: THREE.CubicBezierCurve3;
  progress: number;
  speed: number;
  sourceKey: string;
  targetKey: string;
}

const LINKEDIN_URL = "https://www.linkedin.com/in/mohamed-elrify/";

const MONTH_ORDER: Record<string, number> = {
  jan: 1, january: 1, "1": 1, "01": 1, "\u064a\u0646\u0627\u064a\u0631": 1,
  feb: 2, february: 2, "2": 2, "02": 2, "\u0641\u0628\u0631\u0627\u064a\u0631": 2,
  mar: 3, march: 3, "3": 3, "03": 3, "\u0645\u0627\u0631\u0633": 3,
  apr: 4, april: 4, "4": 4, "04": 4, "\u0623\u0628\u0631\u064a\u0644": 4, "\u0627\u0628\u0631\u064a\u0644": 4,
  may: 5, "5": 5, "05": 5, "\u0645\u0627\u064a\u0648": 5,
  jun: 6, june: 6, "6": 6, "06": 6, "\u064a\u0648\u0646\u064a\u0648": 6,
  jul: 7, july: 7, "7": 7, "07": 7, "\u064a\u0648\u0644\u064a\u0648": 7,
  aug: 8, august: 8, "8": 8, "08": 8, "\u0623\u063a\u0633\u0637\u0633": 8, "\u0627\u063a\u0633\u0637\u0633": 8,
  sep: 9, sept: 9, september: 9, "9": 9, "09": 9, "\u0633\u0628\u062a\u0645\u0628\u0631": 9,
  oct: 10, october: 10, "10": 10, "\u0623\u0643\u062a\u0648\u0628\u0631": 10, "\u0627\u0643\u062a\u0648\u0628\u0631": 10,
  nov: 11, november: 11, "11": 11, "\u0646\u0648\u0641\u0645\u0628\u0631": 11,
  dec: 12, december: 12, "12": 12, "\u062f\u064a\u0633\u0645\u0628\u0631": 12
};

function getMonthRank(m: string): number {
  const key = m.trim().toLowerCase();
  return MONTH_ORDER[key] ?? 99;
}

function clearElement(el: HTMLElement): void {
  while (el.firstChild) {
    el.removeChild(el.firstChild);
  }
}

export class Visual implements powerbi.extensibility.visual.IVisual {
  private host: powerbi.extensibility.visual.IVisualHost;
  private selectionManager: powerbi.extensibility.ISelectionManager;
  private service = new FormattingSettingsService();
  private settings!: VisualFormattingSettingsModel;

  private root: HTMLDivElement;
  private canvasHost: HTMLDivElement;
  private labelsLayer: HTMLDivElement;
  private kpiHost: HTMLDivElement;
  private legendHost: HTMLDivElement;
  private timeFilterHost: HTMLDivElement;
  private cardHost: HTMLDivElement;
  private hoverTip: HTMLDivElement;
  private storyBanner: HTMLDivElement;
  private hintPill: HTMLDivElement;
  private lensBtn: HTMLButtonElement;
  private themeBtn: HTMLButtonElement;
  private langBtn: HTMLButtonElement;
  private resetBtn: HTMLButtonElement;

  private scene: THREE.Scene;
  private camera: THREE.PerspectiveCamera;
  private renderer: THREE.WebGLRenderer;
  private worldGroup: THREE.Group;
  private raycaster = new THREE.Raycaster();
  private mouse = new THREE.Vector2();

  private labels: FloatingLabel[] = [];
  private ribbons: RibbonEntry[] = [];
  private particles: FlowParticle[] = [];
  private clickableObjects: THREE.Object3D[] = [];
  private animId: number | null = null;

  private targetPoint = new THREE.Vector3(2.3, 1.1, 0.4);
  private spherical = { theta: -0.08, phi: 0.90, radius: 46 };
  private isDragging = false;
  private hasDragged = false;
  private prevMouse = { x: 0, y: 0 };

  private speedMultiplier = 1;
  private currency = "$";
  private activeLens: "margin" | "reservation" = "margin";
  private manualLensOverride: "margin" | "reservation" | null = null;
  private isDark = false;
  private lang: "en" | "ar" = "en";
  private selectedFilterKey: string | null = null;

  private selectedYears = new Set<string>();
  private selectedMonths = new Set<string>();
  private availableYears: string[] = [];
  private availableMonths: string[] = [];
  private hasYearRole = false;
  private hasMonthRole = false;
  private lastDataView?: powerbi.DataView;

  private lowHex = "#D96B52";
  private midHex = "#E0A44C";
  private highHex = "#1E6FD9";

  private cachedProducts: ProductStat[] = [];
  private cachedLocations: LocationStat[] = [];
  private cachedFlows: PairFlow[] = [];
  private cachedTotals = { stock: 0, reserved: 0, sales: 0, margin: 0 };

  constructor(options: powerbi.extensibility.visual.VisualConstructorOptions) {
    this.host = options.host;
    this.selectionManager = this.host.createSelectionManager();

    this.root = document.createElement("div");
    this.root.style.cssText =
      "position:relative;width:100%;height:100%;overflow:hidden;background:#f4f6f9;font-family:'Segoe UI',Tahoma,Arial,sans-serif;user-select:none;";
    options.element.appendChild(this.root);

    this.canvasHost = document.createElement("div");
    this.canvasHost.style.cssText = "position:absolute;inset:0;";
    this.root.appendChild(this.canvasHost);

    this.labelsLayer = document.createElement("div");
    this.labelsLayer.style.cssText = "position:absolute;inset:0;pointer-events:none;overflow:hidden;";
    this.root.appendChild(this.labelsLayer);

    this.scene = new THREE.Scene();
    this.scene.background = new THREE.Color("#f4f6f9");
    this.scene.fog = new THREE.Fog("#f4f6f9", 74, 150);

    this.camera = new THREE.PerspectiveCamera(34, 1, 0.1, 240);
    this.updateCamera();

    this.renderer = new THREE.WebGLRenderer({ antialias: true });
    this.renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 2));
    this.canvasHost.appendChild(this.renderer.domElement);

    const hemiLight = new THREE.HemisphereLight(0xffffff, 0xdbe3ee, 1.25);
    this.scene.add(hemiLight);

    const keyLight = new THREE.DirectionalLight(0xffffff, 0.95);
    keyLight.position.set(16, 36, 24);
    this.scene.add(keyLight);

    const fillLight = new THREE.DirectionalLight(0xe2e8f0, 0.45);
    fillLight.position.set(-18, 22, -16);
    this.scene.add(fillLight);

    this.worldGroup = new THREE.Group();
    this.scene.add(this.worldGroup);

    const headerWrap = document.createElement("div");
    headerWrap.style.cssText =
      "position:absolute;top:10px;left:14px;right:14px;z-index:12;display:flex;flex-direction:column;gap:6px;pointer-events:none;";

    const topRow = document.createElement("div");
    topRow.style.cssText =
      "display:flex;justify-content:space-between;align-items:flex-start;gap:10px;flex-wrap:wrap;";

    const titleZone = document.createElement("div");
    titleZone.style.cssText = "display:flex;flex-direction:column;gap:5px;pointer-events:auto;";

    const titleLine = document.createElement("div");
    titleLine.style.cssText = "display:flex;align-items:center;gap:9px;";

    const titleEl = document.createElement("span");
    titleEl.id = "ai3d-title";
    titleEl.textContent = "AI-Power BI-3D";
    titleEl.style.cssText =
      "font-size:30px;font-weight:800;color:#1e293b;letter-spacing:0.3px;";
    titleLine.appendChild(titleEl);

    const authorPill = document.createElement("button");
    authorPill.id = "ai3d-author";
    authorPill.type = "button";
    authorPill.title = LINKEDIN_URL;
    authorPill.style.cssText =
      "display:inline-flex;align-items:center;gap:6px;background:#ffffff;border:1px solid #cbd5e1;border-radius:14px;padding:4px 12px;font-size:18px;font-weight:700;color:#1e6fd9;cursor:pointer;box-shadow:0 1px 3px rgba(15,23,42,0.06);";
    const inBadge = document.createElement("span");
    inBadge.textContent = "in";
    inBadge.style.cssText =
      "background:#0a66c2;color:#ffffff;font-size:16px;font-weight:800;padding:1px 5px;border-radius:3px;";
    const authorTxt = document.createElement("span");
    authorTxt.textContent = "Mohamed Elrify";
    authorPill.append(inBadge, authorTxt);
    authorPill.addEventListener("click", () => {
      const h = this.host as any;
      if (typeof h.launchUrl === "function") {
        h.launchUrl(LINKEDIN_URL);
      } else {
        window.open(LINKEDIN_URL, "_blank", "noopener,noreferrer");
      }
    });
    titleLine.appendChild(authorPill);

    titleZone.appendChild(titleLine);

    const btnBar = document.createElement("div");
    btnBar.style.cssText = "display:flex;gap:6px;flex-wrap:wrap;";

    this.resetBtn = document.createElement("button");
    this.resetBtn.type = "button";
    this.resetBtn.style.cssText =
      "background:#ffffff;border:1px solid #cbd5e1;border-radius:16px;padding:6px 14px;font-size:18px;font-weight:600;color:#334155;cursor:pointer;box-shadow:0 1px 4px rgba(15,23,42,0.06);";
    this.resetBtn.addEventListener("click", () => {
      this.spherical = { theta: -0.08, phi: 0.90, radius: 46 };
      this.targetPoint.set(2.3, 1.1, 0.4);
      this.selectedFilterKey = null;
      this.selectedYears.clear();
      this.selectedMonths.clear();
      this.cardHost.style.display = "none";
      this.selectionManager.clear();
      this.refreshAllFromDataView();
      this.updateCamera();
    });
    btnBar.appendChild(this.resetBtn);

    this.lensBtn = document.createElement("button");
    this.lensBtn.type = "button";
    this.lensBtn.style.cssText =
      "background:#1e6fd9;border:1px solid #1e6fd9;border-radius:16px;padding:6px 14px;font-size:18px;font-weight:700;color:#ffffff;cursor:pointer;box-shadow:0 1px 4px rgba(15,23,42,0.1);";
    this.lensBtn.addEventListener("click", () => {
      this.manualLensOverride = this.activeLens === "margin" ? "reservation" : "margin";
      this.activeLens = this.manualLensOverride;
      this.updateControlButtons();
      this.buildWorld(
        this.cachedProducts,
        this.cachedLocations,
        this.cachedFlows,
        this.cachedTotals
      );
    });
    btnBar.appendChild(this.lensBtn);

    this.themeBtn = document.createElement("button");
    this.themeBtn.type = "button";
    this.themeBtn.style.cssText =
      "background:#ffffff;border:1px solid #cbd5e1;border-radius:16px;padding:6px 14px;font-size:18px;font-weight:600;color:#334155;cursor:pointer;box-shadow:0 1px 4px rgba(15,23,42,0.06);";
    this.themeBtn.addEventListener("click", () => {
      this.isDark = !this.isDark;
      this.applyThemeChrome();
      this.renderTimeFilterPanel();
      this.buildWorld(
        this.cachedProducts,
        this.cachedLocations,
        this.cachedFlows,
        this.cachedTotals
      );
    });
    btnBar.appendChild(this.themeBtn);

    this.langBtn = document.createElement("button");
    this.langBtn.type = "button";
    this.langBtn.style.cssText =
      "background:#ffffff;border:1px solid #1e6fd9;border-radius:16px;padding:6px 14px;font-size:18px;font-weight:700;color:#1e6fd9;cursor:pointer;box-shadow:0 1px 4px rgba(15,23,42,0.06);";
    this.langBtn.addEventListener("click", () => {
      this.lang = this.lang === "en" ? "ar" : "en";
      this.cardHost.style.display = "none";
      this.applyThemeChrome();
      this.updateControlButtons();
      this.renderTimeFilterPanel();
      this.updateExecutiveStory(this.cachedProducts, this.cachedLocations, this.cachedTotals);
      this.buildWorld(
        this.cachedProducts,
        this.cachedLocations,
        this.cachedFlows,
        this.cachedTotals
      );
    });
    btnBar.appendChild(this.langBtn);

    titleZone.appendChild(btnBar);
    topRow.appendChild(titleZone);

    this.kpiHost = document.createElement("div");
    this.kpiHost.style.cssText = "display:flex;gap:7px;flex-wrap:wrap;justify-content:flex-end;";
    topRow.appendChild(this.kpiHost);

    headerWrap.appendChild(topRow);

    this.storyBanner = document.createElement("div");
    this.storyBanner.style.cssText =
      "align-self:flex-start;background:rgba(255,255,255,0.95);border-left:4px solid #1e6fd9;border-radius:6px;padding:9px 14px;font-size:18px;font-weight:600;color:#334155;box-shadow:0 2px 6px rgba(15,23,42,0.06);max-width:calc(100% - 260px);line-height:1.35;";
    headerWrap.appendChild(this.storyBanner);

    this.root.appendChild(headerWrap);

    this.timeFilterHost = document.createElement("div");
    this.timeFilterHost.style.cssText =
      "position:absolute;top:98px;right:14px;width:210px;max-height:calc(100% - 148px);overflow-y:auto;background:rgba(255,255,255,0.97);border:1px solid #cbd5e1;border-radius:10px;padding:10px 12px;box-shadow:0 4px 14px rgba(15,23,42,0.08);z-index:16;color:#1e293b;";
    this.root.appendChild(this.timeFilterHost);

    this.legendHost = document.createElement("div");
    this.legendHost.style.cssText =
      "position:absolute;bottom:10px;left:14px;background:rgba(255,255,255,0.96);border:1px solid #cbd5e1;border-radius:10px;padding:12px 16px;font-size:17px;color:#334155;max-width:340px;box-shadow:0 3px 10px rgba(15,23,42,0.07);z-index:10;";
    this.root.appendChild(this.legendHost);

    this.hintPill = document.createElement("div");
    this.hintPill.style.cssText =
      "position:absolute;bottom:10px;right:14px;background:rgba(255,255,255,0.96);border:1px solid #cbd5e1;border-radius:16px;padding:8px 14px;font-size:18px;font-weight:600;color:#475569;box-shadow:0 2px 6px rgba(15,23,42,0.06);z-index:10;";
    this.root.appendChild(this.hintPill);

    this.cardHost = document.createElement("div");
    this.cardHost.style.cssText =
      "display:none;position:absolute;top:98px;right:236px;background:#ffffff;border:1px solid #94a3b8;border-radius:10px;padding:13px 16px;max-width:300px;box-shadow:0 8px 24px rgba(15,23,42,0.14);z-index:25;color:#1e293b;";
    this.root.appendChild(this.cardHost);

    this.hoverTip = document.createElement("div");
    this.hoverTip.style.cssText =
      "display:none;position:absolute;pointer-events:none;background:rgba(15,23,42,0.92);color:#f8fafc;border-radius:8px;padding:8px 12px;font-size:18px;font-weight:600;white-space:nowrap;box-shadow:0 4px 12px rgba(0,0,0,0.2);z-index:30;transform:translate(12px,-50%);";
    this.root.appendChild(this.hoverTip);

    this.applyThemeChrome();
    this.updateControlButtons();
    this.bindControls();
    this.startLoop();
  }

  private t(en: string, ar: string): string {
    return this.lang === "ar" ? ar : en;
  }

  private applyThemeChrome(): void {
    const bgHex = this.isDark ? "#0f172a" : "#f4f6f9";
    this.root.style.background = bgHex;
    this.scene.background = new THREE.Color(bgHex);
    this.scene.fog = new THREE.Fog(bgHex, 74, 150);

    const titleEl = this.root.querySelector("#ai3d-title") as HTMLElement | null;
    if (titleEl) titleEl.style.color = this.isDark ? "#f1f5f9" : "#1e293b";

    const authorPill = this.root.querySelector("#ai3d-author") as HTMLElement | null;
    if (authorPill) {
      authorPill.style.background = this.isDark ? "#1e293b" : "#ffffff";
      authorPill.style.color = this.isDark ? "#93c5fd" : "#1e6fd9";
      authorPill.style.borderColor = this.isDark ? "#334155" : "#cbd5e1";
    }

    this.resetBtn.textContent = this.t("Reset view", "\u0625\u0639\u0627\u062f\u0629 \u0627\u0644\u0636\u0628\u0637");
    this.resetBtn.style.background = this.isDark ? "#1e293b" : "#ffffff";
    this.resetBtn.style.color = this.isDark ? "#e2e8f0" : "#334155";
    this.resetBtn.style.borderColor = this.isDark ? "#334155" : "#cbd5e1";

    this.themeBtn.textContent = this.isDark
      ? this.t("Theme: Refined Dark", "\u0627\u0644\u0645\u0638\u0647\u0631: \u062f\u0627\u0643\u0646")
      : this.t("Theme: Balanced Light", "\u0627\u0644\u0645\u0638\u0647\u0631: \u0641\u0627\u062a\u062d");
    this.themeBtn.style.background = this.isDark ? "#1e293b" : "#ffffff";
    this.themeBtn.style.color = this.isDark ? "#f1f5f9" : "#334155";
    this.themeBtn.style.borderColor = this.isDark ? "#475569" : "#cbd5e1";

    this.langBtn.textContent = this.lang === "en" ? "\ud83c\udf10 \u0627\u0644\u0639\u0631\u0628\u064a\u0629" : "\ud83c\udf10 English";
    this.langBtn.style.background = this.isDark ? "#1e293b" : "#ffffff";
    this.langBtn.style.color = this.isDark ? "#93c5fd" : "#1e6fd9";
    this.langBtn.style.borderColor = this.isDark ? "#3b82f6" : "#1e6fd9";

    this.storyBanner.style.background = this.isDark ? "rgba(30,41,59,0.94)" : "rgba(255,255,255,0.95)";
    this.storyBanner.style.color = this.isDark ? "#e2e8f0" : "#334155";
    this.storyBanner.style.direction = this.lang === "ar" ? "rtl" : "ltr";

    this.timeFilterHost.style.background = this.isDark ? "rgba(30,41,59,0.96)" : "rgba(255,255,255,0.97)";
    this.timeFilterHost.style.color = this.isDark ? "#f1f5f9" : "#1e293b";
    this.timeFilterHost.style.borderColor = this.isDark ? "#334155" : "#cbd5e1";
    this.timeFilterHost.style.direction = this.lang === "ar" ? "rtl" : "ltr";

    this.legendHost.style.background = this.isDark ? "rgba(30,41,59,0.94)" : "rgba(255,255,255,0.96)";
    this.legendHost.style.color = this.isDark ? "#cbd5e1" : "#334155";
    this.legendHost.style.borderColor = this.isDark ? "#334155" : "#cbd5e1";
    this.legendHost.style.direction = this.lang === "ar" ? "rtl" : "ltr";

    this.hintPill.textContent = this.t(
      "Click any Core or Gateway to isolate flows \u2022 Drag to orbit",
      "\u0627\u0646\u0642\u0631 \u0639\u0644\u0649 \u0623\u064a \u0646\u0648\u0627\u0629 \u0623\u0648 \u0628\u0648\u0627\u0628\u0629 \u0644\u0639\u0632\u0644 \u0627\u0644\u062a\u062f\u0641\u0642\u0627\u062a \u2022 \u0627\u0633\u062d\u0628 \u0644\u0644\u062a\u062f\u0648\u064a\u0631"
    );
    this.hintPill.style.background = this.isDark ? "rgba(30,41,59,0.94)" : "rgba(255,255,255,0.96)";
    this.hintPill.style.color = this.isDark ? "#94a3b8" : "#475569";
    this.hintPill.style.borderColor = this.isDark ? "#334155" : "#cbd5e1";

    this.cardHost.style.background = this.isDark ? "#1e293b" : "#ffffff";
    this.cardHost.style.color = this.isDark ? "#f1f5f9" : "#1e293b";
    this.cardHost.style.borderColor = this.isDark ? "#475569" : "#94a3b8";
    this.cardHost.style.direction = this.lang === "ar" ? "rtl" : "ltr";
  }

  private updateControlButtons(): void {
    this.lensBtn.textContent =
      this.activeLens === "margin"
        ? this.t("Lens: Profit Margin %", "\u0627\u0644\u0639\u062f\u0633\u0629: \u0647\u0627\u0645\u0634 \u0627\u0644\u0631\u0628\u062d %")
        : this.t("Lens: Reservation Risk %", "\u0627\u0644\u0639\u062f\u0633\u0629: \u0646\u0633\u0628\u0629 \u0627\u0644\u062d\u062c\u0632 %");
    this.lensBtn.style.background = this.activeLens === "margin" ? "#1e6fd9" : "#c97a16";
    this.lensBtn.style.borderColor = this.activeLens === "margin" ? "#1e6fd9" : "#c97a16";
  }

  private bindControls(): void {
    const dom = this.renderer.domElement;

    dom.addEventListener("mousedown", (e: MouseEvent) => {
      this.isDragging = true;
      this.hasDragged = false;
      this.prevMouse = { x: e.clientX, y: e.clientY };
    });

    window.addEventListener("mousemove", (e: MouseEvent) => {
      if (this.isDragging) {
        const dx = e.clientX - this.prevMouse.x;
        const dy = e.clientY - this.prevMouse.y;
        if (Math.abs(dx) > 3 || Math.abs(dy) > 3) {
          this.hasDragged = true;
        }
        this.prevMouse = { x: e.clientX, y: e.clientY };

        this.spherical.theta -= dx * 0.006;
        this.spherical.phi = Math.max(0.28, Math.min(1.38, this.spherical.phi - dy * 0.006));
        this.updateCamera();
        this.hoverTip.style.display = "none";
        return;
      }

      const rect = dom.getBoundingClientRect();
      if (
        e.clientX < rect.left ||
        e.clientX > rect.right ||
        e.clientY < rect.top ||
        e.clientY > rect.bottom
      ) {
        this.hoverTip.style.display = "none";
        return;
      }

      this.mouse.x = ((e.clientX - rect.left) / rect.width) * 2 - 1;
      this.mouse.y = -((e.clientY - rect.top) / rect.height) * 2 + 1;
      this.raycaster.setFromCamera(this.mouse, this.camera);
      const hits = this.raycaster.intersectObjects(this.clickableObjects, true);
      if (hits.length > 0) {
        let obj: THREE.Object3D | null = hits[0].object;
        while (obj && !obj.userData["hoverTextEn"]) {
          obj = obj.parent;
        }
        if (obj && obj.userData["hoverTextEn"]) {
          this.hoverTip.textContent = String(
            this.lang === "ar" ? obj.userData["hoverTextAr"] : obj.userData["hoverTextEn"]
          );
          this.hoverTip.style.direction = this.lang === "ar" ? "rtl" : "ltr";
          this.hoverTip.style.left = `${e.clientX - rect.left}px`;
          this.hoverTip.style.top = `${e.clientY - rect.top}px`;
          this.hoverTip.style.display = "block";
          dom.style.cursor = "pointer";
          return;
        }
      }
      this.hoverTip.style.display = "none";
      dom.style.cursor = "grab";
    });

    window.addEventListener("mouseup", () => {
      this.isDragging = false;
    });

    dom.addEventListener(
      "wheel",
      (e: WheelEvent) => {
        e.preventDefault();
        this.spherical.radius = Math.max(22, Math.min(78, this.spherical.radius + e.deltaY * 0.03));
        this.updateCamera();
      },
      { passive: false }
    );

    dom.addEventListener("click", (e: MouseEvent) => {
      if (this.hasDragged) return;
      const rect = dom.getBoundingClientRect();
      this.mouse.x = ((e.clientX - rect.left) / rect.width) * 2 - 1;
      this.mouse.y = -((e.clientY - rect.top) / rect.height) * 2 + 1;

      this.raycaster.setFromCamera(this.mouse, this.camera);
      const hits = this.raycaster.intersectObjects(this.clickableObjects, true);

      if (hits.length > 0) {
        let obj: THREE.Object3D | null = hits[0].object;
        while (obj && !obj.userData["cardTitleEn"]) {
          obj = obj.parent;
        }
        if (obj && obj.userData["cardTitleEn"]) {
          const title = String(
            this.lang === "ar" ? obj.userData["cardTitleAr"] : obj.userData["cardTitleEn"]
          );
          const filterKey = String(obj.userData["filterKey"] || "");
          const lines =
            (this.lang === "ar"
              ? (obj.userData["cardLinesAr"] as string[])
              : (obj.userData["cardLinesEn"] as string[])) || [];
          const actionNote = String(
            this.lang === "ar" ? obj.userData["actionNoteAr"] : obj.userData["actionNoteEn"]
          );
          const selIds = (obj.userData["selectionIds"] as powerbi.visuals.ISelectionId[]) || [];

          this.selectedFilterKey = filterKey || null;
          this.applyHighlightState();
          this.openDetailCard(title, lines, actionNote);

          if (selIds.length > 0) {
            this.selectionManager.select(selIds, false);
          }
          return;
        }
      }

      this.selectedFilterKey = null;
      this.applyHighlightState();
      this.cardHost.style.display = "none";
      if (this.selectedYears.size === 0 && this.selectedMonths.size === 0) {
        this.selectionManager.clear();
      }
    });
  }

  private applyHighlightState(): void {
    const key = this.selectedFilterKey;
    for (const r of this.ribbons) {
      if (!key || key === "WAREHOUSE") {
        r.material.opacity = r.baseOpacity;
      } else if (r.sourceKey === key || r.targetKey === key) {
        r.material.opacity = Math.min(0.88, r.baseOpacity + 0.35);
      } else {
        r.material.opacity = 0.07;
      }
    }
    for (const p of this.particles) {
      if (!key || key === "WAREHOUSE") {
        p.mesh.visible = true;
      } else {
        p.mesh.visible = p.sourceKey === key || p.targetKey === key;
      }
    }
  }

  private updateCamera(): void {
    const { theta, phi, radius } = this.spherical;
    const x = this.targetPoint.x + radius * Math.sin(phi) * Math.sin(theta);
    const y = this.targetPoint.y + radius * Math.cos(phi);
    const z = this.targetPoint.z + radius * Math.sin(phi) * Math.cos(theta);
    this.camera.position.set(x, y, z);
    this.camera.lookAt(this.targetPoint);
  }

  public update(options: powerbi.extensibility.visual.VisualUpdateOptions): void {
    const w = Math.max(options.viewport.width, 120);
    const h = Math.max(options.viewport.height, 120);
    this.camera.aspect = w / h;
    this.camera.updateProjectionMatrix();
    this.renderer.setSize(w, h);

    const dataView = options.dataViews?.[0];
    this.lastDataView = dataView;
    this.settings = this.service.populateFormattingSettingsModel(VisualFormattingSettingsModel, dataView);
    const cfg = (this.settings as any)?.worldSettings;

    const settingLens = cfg?.colorMetric?.value?.value === "reservation" ? "reservation" : "margin";
    this.activeLens = this.manualLensOverride ?? settingLens;
    this.updateControlButtons();

    this.currency = String(cfg?.currencySymbol?.value?.value ?? "$");
    const spd = String(cfg?.vanSpeed?.value?.value ?? "normal");
    this.speedMultiplier = spd === "fast" ? 1.8 : spd === "slow" ? 0.5 : 1.0;

    this.refreshAllFromDataView();
  }

  private refreshAllFromDataView(): void {
    const parsed = this.parseData(this.lastDataView);
    this.cachedProducts = parsed.products;
    this.cachedLocations = parsed.locations;
    this.cachedFlows = parsed.flows;
    this.cachedTotals = parsed.totals;

    this.renderTimeFilterPanel();
    this.updateExecutiveStory(parsed.products, parsed.locations, parsed.totals);
    this.buildWorld(parsed.products, parsed.locations, parsed.flows, parsed.totals);
    this.applyHighlightState();
  }

  private renderTimeFilterPanel(): void {
    clearElement(this.timeFilterHost);

    const headerRow = document.createElement("div");
    headerRow.style.cssText =
      "display:flex;justify-content:space-between;align-items:center;margin-bottom:7px;padding-bottom:4px;border-bottom:1px solid rgba(148,163,184,0.3);";

    const titleSpan = document.createElement("span");
    titleSpan.textContent = this.t("TIME FILTER", "\u0641\u0644\u062a\u0631 \u0627\u0644\u0641\u062a\u0631\u0629");
    titleSpan.style.cssText = "font-size:17px;font-weight:800;letter-spacing:0.3px;color:#1e6fd9;";
    headerRow.appendChild(titleSpan);

    if (this.selectedYears.size > 0 || this.selectedMonths.size > 0) {
      const clearBtn = document.createElement("button");
      clearBtn.type = "button";
      clearBtn.textContent = this.t("Clear", "\u0645\u0633\u062d");
      clearBtn.style.cssText =
        "background:#fee2e2;color:#b91c1c;border:none;border-radius:8px;padding:3px 9px;font-size:16px;font-weight:700;cursor:pointer;";
      clearBtn.addEventListener("click", () => {
        this.selectedYears.clear();
        this.selectedMonths.clear();
        this.selectionManager.clear();
        this.refreshAllFromDataView();
      });
      headerRow.appendChild(clearBtn);
    }
    this.timeFilterHost.appendChild(headerRow);

    if (!this.hasYearRole && !this.hasMonthRole) {
      const emptyMsg = document.createElement("div");
      emptyMsg.textContent = this.t(
        "Drag Year & Month fields into Visualizations to filter here.",
        "\u0627\u0633\u062d\u0628 \u062d\u0642\u0644\u064a \u0627\u0644\u0633\u0646\u0629 \u0648\u0627\u0644\u0634\u0647\u0631 \u0641\u064a \u0625\u0639\u062f\u0627\u062f\u0627\u062a \u0627\u0644\u0628\u064a\u0627\u0646\u0627\u062a \u0644\u0644\u062a\u0635\u0641\u064a\u0629 \u0647\u0646\u0627."
      );
      emptyMsg.style.cssText = "font-size:17px;line-height:1.45;opacity:0.8;";
      this.timeFilterHost.appendChild(emptyMsg);
      return;
    }

    if (this.hasYearRole && this.availableYears.length > 0) {
      const yLbl = document.createElement("div");
      yLbl.textContent = this.t("YEAR", "\u0627\u0644\u0633\u0646\u0629");
      yLbl.style.cssText = "font-size:16px;font-weight:800;opacity:0.8;margin-bottom:5px;";
      this.timeFilterHost.appendChild(yLbl);

      const yGrid = document.createElement("div");
      yGrid.style.cssText = "display:flex;flex-wrap:wrap;gap:4px;margin-bottom:9px;";

      const allYBtn = this.createFilterChip(
        this.t("All", "\u0627\u0644\u0643\u0644"),
        this.selectedYears.size === 0,
        () => {
          this.selectedYears.clear();
          this.syncTimeSelectionToHost();
          this.refreshAllFromDataView();
        }
      );
      yGrid.appendChild(allYBtn);

      this.availableYears.forEach(yr => {
        const isSelected = this.selectedYears.has(yr);
        const btn = this.createFilterChip(yr, isSelected, () => {
          if (this.selectedYears.has(yr)) {
            this.selectedYears.delete(yr);
          } else {
            this.selectedYears.add(yr);
          }
          this.syncTimeSelectionToHost();
          this.refreshAllFromDataView();
        });
        yGrid.appendChild(btn);
      });

      this.timeFilterHost.appendChild(yGrid);
    }

    if (this.hasMonthRole && this.availableMonths.length > 0) {
      const mLbl = document.createElement("div");
      mLbl.textContent = this.t("MONTH", "\u0627\u0644\u0634\u0647\u0631");
      mLbl.style.cssText = "font-size:16px;font-weight:800;opacity:0.8;margin-bottom:5px;";
      this.timeFilterHost.appendChild(mLbl);

      const mGrid = document.createElement("div");
      mGrid.style.cssText = "display:grid;grid-template-columns:repeat(3,1fr);gap:4px;";

      const allMBtn = this.createFilterChip(
        this.t("All", "\u0627\u0644\u0643\u0644"),
        this.selectedMonths.size === 0,
        () => {
          this.selectedMonths.clear();
          this.syncTimeSelectionToHost();
          this.refreshAllFromDataView();
        }
      );
      allMBtn.style.gridColumn = "span 3";
      mGrid.appendChild(allMBtn);

      this.availableMonths.forEach(mo => {
        const isSelected = this.selectedMonths.has(mo);
        const btn = this.createFilterChip(this.shortText(mo, 6), isSelected, () => {
          if (this.selectedMonths.has(mo)) {
            this.selectedMonths.delete(mo);
          } else {
            this.selectedMonths.add(mo);
          }
          this.syncTimeSelectionToHost();
          this.refreshAllFromDataView();
        });
        mGrid.appendChild(btn);
      });

      this.timeFilterHost.appendChild(mGrid);
    }
  }

  private createFilterChip(label: string, active: boolean, onClick: () => void): HTMLButtonElement {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = label;
    btn.style.cssText = active
      ? "background:#1e6fd9;color:#ffffff;border:1px solid #1e6fd9;border-radius:7px;padding:5px 7px;font-size:16px;font-weight:700;cursor:pointer;text-align:center;"
      : this.isDark
        ? "background:#0f172a;color:#cbd5e1;border:1px solid #334155;border-radius:7px;padding:5px 7px;font-size:16px;font-weight:600;cursor:pointer;text-align:center;"
        : "background:#f1f5f9;color:#334155;border:1px solid #cbd5e1;border-radius:7px;padding:5px 7px;font-size:16px;font-weight:600;cursor:pointer;text-align:center;";
    btn.addEventListener("click", onClick);
    return btn;
  }

  private syncTimeSelectionToHost(): void {
    if (this.selectedYears.size === 0 && this.selectedMonths.size === 0) {
      this.selectionManager.clear();
      return;
    }
    const table = this.lastDataView?.table;
    if (!table || !table.rows || !table.columns || !table.identity) return;

    const yearIdx = table.columns.findIndex(c => c.roles?.["yearGroup"]);
    const monthIdx = table.columns.findIndex(c => c.roles?.["monthGroup"]);
    const ids: powerbi.visuals.ISelectionId[] = [];

    for (let i = 0; i < table.rows.length; i++) {
      const r = table.rows[i];
      const yVal = yearIdx >= 0 ? String(r[yearIdx] ?? "") : "";
      const mVal = monthIdx >= 0 ? String(r[monthIdx] ?? "") : "";
      const yMatch = this.selectedYears.size === 0 || this.selectedYears.has(yVal);
      const mMatch = this.selectedMonths.size === 0 || this.selectedMonths.has(mVal);
      if (yMatch && mMatch && table.identity[i]) {
        const sel = this.host.createSelectionIdBuilder().withTable(table, i).createSelectionId();
        ids.push(sel);
        if (ids.length >= 60) break;
      }
    }

    if (ids.length > 0) {
      this.selectionManager.select(ids, false);
    }
  }

  private updateExecutiveStory(
    products: ProductStat[],
    locations: LocationStat[],
    totals: { stock: number; reserved: number; sales: number; margin: number }
  ): void {
    if (products.length === 0 && locations.length === 0) {
      this.storyBanner.textContent = this.t(
        "Connect Product, Market/Channel, Stock, Reserved, Sales & Margin to ignite 3D flows.",
        "\u0627\u0631\u0628\u0637 \u062d\u0642\u0648\u0644 \u0627\u0644\u0645\u0646\u062a\u062c \u0648\u0627\u0644\u0642\u0646\u0627\u0629 \u0648\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0648\u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a \u0648\u0627\u0644\u0631\u0628\u062d \u0644\u062a\u0634\u063a\u064a\u0644 \u0627\u0644\u062a\u062f\u0641\u0642 \u062b\u0644\u0627\u062b\u064a \u0627\u0644\u0623\u0628\u0639\u0627\u062f."
      );
      return;
    }

    const sortedByMargin = [...products].sort((a, b) => b.marginPct - a.marginPct);
    const topProd = sortedByMargin[0];
    const lowProd = sortedByMargin[sortedByMargin.length - 1];
    const topLoc = [...locations].sort((a, b) => b.sales - a.sales)[0];
    const overallResPct = totals.stock > 0 ? (totals.reserved / totals.stock) * 100 : 0;

    const parts: string[] = [];
    if (topProd && lowProd && topProd.name !== lowProd.name) {
      parts.push(
        this.t(
          `Margin Spread: ${topProd.name} (${topProd.marginPct.toFixed(1)}%) vs ${lowProd.name} (${lowProd.marginPct.toFixed(1)}%)`,
          `\u0641\u062c\u0648\u0629 \u0627\u0644\u0631\u0628\u062d\u064a\u0629: ${topProd.name} (${topProd.marginPct.toFixed(1)}%) \u0645\u0642\u0627\u0628\u0644 ${lowProd.name} (${lowProd.marginPct.toFixed(1)}%)`
        )
      );
    } else if (topProd) {
      parts.push(
        this.t(
          `Top Brand: ${topProd.name} (${topProd.marginPct.toFixed(1)}% margin)`,
          `\u0627\u0644\u0639\u0644\u0627\u0645\u0629 \u0627\u0644\u0623\u0639\u0644\u0649: ${topProd.name} (${topProd.marginPct.toFixed(1)}%)`
        )
      );
    }
    if (topLoc) {
      parts.push(
        this.t(
          `Primary Stream: ${topLoc.name} (${this.formatCompact(topLoc.sales, this.currency)})`,
          `\u0627\u0644\u0642\u0646\u0627\u0629 \u0627\u0644\u0623\u0639\u0644\u0649: ${topLoc.name} (${this.formatCompact(topLoc.sales, this.currency)})`
        )
      );
    }
    parts.push(
      this.t(
        `Locked Stock: ${overallResPct.toFixed(2)}%`,
        `\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0645\u062d\u062c\u0648\u0632: ${overallResPct.toFixed(2)}%`
      )
    );

    const prefix = this.t("Kinetic Insight:", "\u0631\u0624\u064a\u0629 \u062a\u062d\u0644\u064a\u0644\u064a\u0629:");
    this.storyBanner.textContent = `${prefix} ${parts.join("  \u2022  ")}`;
  }

  private parseData(dataView?: powerbi.DataView): {
    products: ProductStat[];
    locations: LocationStat[];
    flows: PairFlow[];
    totals: { stock: number; reserved: number; sales: number; margin: number };
  } {
    const table = dataView?.table;
    if (!table || !table.rows || !table.columns) {
      this.hasYearRole = false;
      this.hasMonthRole = false;
      this.availableYears = [];
      this.availableMonths = [];
      return {
        products: [],
        locations: [],
        flows: [],
        totals: { stock: 0, reserved: 0, sales: 0, margin: 0 }
      };
    }

    const idx = {
      prod: table.columns.findIndex(c => c.roles?.["productGroup"]),
      loc: table.columns.findIndex(c => c.roles?.["locationGroup"]),
      stock: table.columns.findIndex(c => c.roles?.["stockOnHand"]),
      res: table.columns.findIndex(c => c.roles?.["reservedQty"]),
      sales: table.columns.findIndex(c => c.roles?.["salesAmount"]),
      margin: table.columns.findIndex(c => c.roles?.["grossMargin"]),
      year: table.columns.findIndex(c => c.roles?.["yearGroup"]),
      month: table.columns.findIndex(c => c.roles?.["monthGroup"])
    };

    this.hasYearRole = idx.year >= 0;
    this.hasMonthRole = idx.month >= 0;

    const yearSet = new Set<string>();
    const monthSet = new Set<string>();

    for (let i = 0; i < table.rows.length; i++) {
      const r = table.rows[i];
      if (idx.year >= 0 && r[idx.year] !== null && r[idx.year] !== undefined) {
        yearSet.add(String(r[idx.year]));
      }
      if (idx.month >= 0 && r[idx.month] !== null && r[idx.month] !== undefined) {
        monthSet.add(String(r[idx.month]));
      }
    }

    this.availableYears = Array.from(yearSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    this.availableMonths = Array.from(monthSet).sort((a, b) => {
      const ra = getMonthRank(a);
      const rb = getMonthRank(b);
      return ra !== rb ? ra - rb : a.localeCompare(b);
    });

    Array.from(this.selectedYears).forEach(y => {
      if (!yearSet.has(y)) this.selectedYears.delete(y);
    });
    Array.from(this.selectedMonths).forEach(m => {
      if (!monthSet.has(m)) this.selectedMonths.delete(m);
    });

    const prodMap = new Map<string, ProductStat>();
    const locMap = new Map<string, LocationStat>();
    const pairMap = new Map<string, PairFlow>();

    let totalStock = 0;
    let totalRes = 0;
    let totalSales = 0;
    let totalMargin = 0;

    for (let i = 0; i < table.rows.length; i++) {
      const r = table.rows[i];

      if (this.selectedYears.size > 0 && idx.year >= 0) {
        const yVal = String(r[idx.year] ?? "");
        if (!this.selectedYears.has(yVal)) continue;
      }
      if (this.selectedMonths.size > 0 && idx.month >= 0) {
        const mVal = String(r[idx.month] ?? "");
        if (!this.selectedMonths.has(mVal)) continue;
      }

      const prodName = idx.prod >= 0 ? String(r[idx.prod] ?? "General") : "General";
      const locName = idx.loc >= 0 ? String(r[idx.loc] ?? "Main Market") : "Main Market";
      const stock = idx.stock >= 0 ? Number(r[idx.stock] ?? 0) : 0;
      const res = idx.res >= 0 ? Number(r[idx.res] ?? 0) : 0;
      const sales = idx.sales >= 0 ? Number(r[idx.sales] ?? 0) : 0;
      const margin = idx.margin >= 0 ? Number(r[idx.margin] ?? 0) : 0;

      totalStock += stock;
      totalRes += res;
      totalSales += sales;
      totalMargin += margin;

      const builder = this.host.createSelectionIdBuilder();
      if (table.identity && table.identity[i]) {
        builder.withTable(table, i);
      }
      const selId = builder.createSelectionId();

      let p = prodMap.get(prodName);
      if (!p) {
        p = {
          name: prodName,
          stock: 0,
          reserved: 0,
          sales: 0,
          margin: 0,
          marginPct: 0,
          reservationPct: 0,
          selectionIds: []
        };
        prodMap.set(prodName, p);
      }
      p.stock += stock;
      p.reserved += res;
      p.sales += sales;
      p.margin += margin;
      if (p.selectionIds.length < 25) p.selectionIds.push(selId);

      let l = locMap.get(locName);
      if (!l) {
        l = {
          name: locName,
          isOnline: locName.toLowerCase().indexOf("online") !== -1,
          stock: 0,
          reserved: 0,
          sales: 0,
          margin: 0,
          marginPct: 0,
          reservationPct: 0,
          selectionIds: []
        };
        locMap.set(locName, l);
      }
      l.stock += stock;
      l.reserved += res;
      l.sales += sales;
      l.margin += margin;
      if (l.selectionIds.length < 25) l.selectionIds.push(selId);

      const pairKey = `${prodName}|||${locName}`;
      let pf = pairMap.get(pairKey);
      if (!pf) {
        pf = { prodName, locName, sales: 0, stock: 0, margin: 0 };
        pairMap.set(pairKey, pf);
      }
      pf.sales += sales;
      pf.stock += stock;
      pf.margin += margin;
    }

    const finalize = <
      T extends {
        stock: number;
        reserved: number;
        sales: number;
        margin: number;
        marginPct: number;
        reservationPct: number;
      }
    >(
      arr: T[]
    ): T[] => {
      arr.forEach(item => {
        item.marginPct = item.sales !== 0 ? (item.margin / item.sales) * 100 : 0;
        item.reservationPct = item.stock > 0 ? (item.reserved / item.stock) * 100 : 0;
      });
      return arr;
    };

    const products = finalize(Array.from(prodMap.values()))
      .sort((a, b) => (b.stock || b.sales) - (a.stock || a.sales))
      .slice(0, 8);

    const locations = finalize(Array.from(locMap.values()))
      .sort((a, b) => (b.sales || b.stock) - (a.sales || a.stock))
      .slice(0, 6);

    const prodSet = new Set(products.map(p => p.name));
    const locSet = new Set(locations.map(l => l.name));
    const flows = Array.from(pairMap.values())
      .filter(f => prodSet.has(f.prodName) && locSet.has(f.locName))
      .sort((a, b) => (b.sales || b.stock) - (a.sales || a.stock))
      .slice(0, 24);

    return {
      products,
      locations,
      flows,
      totals: { stock: totalStock, reserved: totalRes, sales: totalSales, margin: totalMargin }
    };
  }

  private getRelativeColor(
    val: number,
    minVal: number,
    maxVal: number,
    isOnline = false
  ): THREE.Color {
    if (isOnline && this.activeLens === "reservation") {
      return new THREE.Color("#d97706");
    }
    const low = new THREE.Color(this.lowHex);
    const mid = new THREE.Color(this.midHex);
    const high = new THREE.Color(this.highHex);

    const span = maxVal - minVal;
    const rawRatio = span > 0.0001 ? (val - minVal) / span : 0.72;
    const ratio =
      this.activeLens === "margin"
        ? Math.max(0, Math.min(1, rawRatio))
        : Math.max(0, Math.min(1, 1 - rawRatio));

    if (ratio < 0.5) {
      return low.clone().lerp(mid, ratio * 2);
    }
    return mid.clone().lerp(high, (ratio - 0.5) * 2);
  }

  private formatCompact(val: number, prefix = ""): string {
    const abs = Math.abs(val);
    const sign = val < 0 ? "-" : "";
    if (abs >= 1e9) return `${sign}${prefix}${(abs / 1e9).toFixed(2)}B`;
    if (abs >= 1e6) return `${sign}${prefix}${(abs / 1e6).toFixed(1)}M`;
    if (abs >= 1e3) return `${sign}${prefix}${(abs / 1e3).toFixed(1)}K`;
    return `${sign}${prefix}${Math.round(abs)}`;
  }

  private shortText(txt: string, maxLen: number): string {
    return txt.length > maxLen ? txt.slice(0, maxLen - 1) + "\u2026" : txt;
  }

  private buildWorld(
    products: ProductStat[],
    locations: LocationStat[],
    flows: PairFlow[],
    totals: { stock: number; reserved: number; sales: number; margin: number }
  ): void {
    while (this.worldGroup.children.length > 0) {
      this.worldGroup.remove(this.worldGroup.children[0]);
    }
    clearElement(this.labelsLayer);
    this.labels = [];
    this.ribbons = [];
    this.particles = [];
    this.clickableObjects = [];

    const allMetrics = [
      ...products.map(p => (this.activeLens === "margin" ? p.marginPct : p.reservationPct)),
      ...locations.map(l => (this.activeLens === "margin" ? l.marginPct : l.reservationPct))
    ];
    const minMetric = allMetrics.length > 0 ? Math.min(...allMetrics) : 0;
    const maxMetric = allMetrics.length > 0 ? Math.max(...allMetrics) : 50;

    this.renderKpis(totals);
    this.renderLegend(minMetric, maxMetric);

    const floorColor = this.isDark ? "#131c31" : "#e8edf4";
    const gridPrimary = this.isDark ? "#283854" : "#b8c4d4";
    const gridSecondary = this.isDark ? "#1b263e" : "#d4dde8";

    const stageMesh = new THREE.Mesh(
      new THREE.BoxGeometry(50, 0.24, 24),
      new THREE.MeshStandardMaterial({
        color: floorColor,
        roughness: 0.65,
        metalness: 0.15
      })
    );
    stageMesh.position.y = -0.12;
    this.worldGroup.add(stageMesh);

    const grid = new THREE.GridHelper(48, 30, gridPrimary, gridSecondary);
    grid.position.y = 0.01;
    this.worldGroup.add(grid);

    const dividerMat = new THREE.MeshBasicMaterial({
      color: this.isDark ? "#475569" : "#94a3b8",
      transparent: true,
      opacity: 0.45
    });
    [-9.2, 8.2].forEach(dx => {
      const strip = new THREE.Mesh(new THREE.BoxGeometry(0.08, 0.03, 21.5), dividerMat);
      strip.position.set(dx, 0.02, 0);
      this.worldGroup.add(strip);
    });

    const invX = -16.8;
    const invGroup = new THREE.Group();
    invGroup.position.set(invX, 0, 0);

    const baseRing = new THREE.Mesh(
      new THREE.CylinderGeometry(3.0, 3.3, 0.35, 32),
      new THREE.MeshStandardMaterial({
        color: this.isDark ? "#1e293b" : "#cbd5e1",
        metalness: 0.3,
        roughness: 0.45
      })
    );
    baseRing.position.y = 0.175;
    invGroup.add(baseRing);

    const haloRing = new THREE.Mesh(
      new THREE.TorusGeometry(3.25, 0.055, 12, 48),
      new THREE.MeshBasicMaterial({ color: "#1e6fd9" })
    );
    haloRing.rotation.x = Math.PI / 2;
    haloRing.position.y = 0.38;
    invGroup.add(haloRing);

    const towerTotalH = 6.8;
    const resRatio =
      totals.stock > 0 ? Math.max(0.08, Math.min(0.65, totals.reserved / totals.stock)) : 0.12;
    const resH = towerTotalH * resRatio;
    const availH = towerTotalH - resH;
    const availTotal = totals.stock - totals.reserved;
    const overallResPct = totals.stock > 0 ? (totals.reserved / totals.stock) * 100 : 0;

    const resCore = new THREE.Mesh(
      new THREE.CylinderGeometry(1.7, 1.7, resH, 28),
      new THREE.MeshStandardMaterial({
        color: "#e0a44c",
        emissive: "#b47b28",
        emissiveIntensity: this.isDark ? 0.25 : 0.1,
        roughness: 0.35
      })
    );
    resCore.position.y = 0.4 + resH / 2;
    invGroup.add(resCore);

    const availCore = new THREE.Mesh(
      new THREE.CylinderGeometry(1.7, 1.7, availH, 28),
      new THREE.MeshStandardMaterial({
        color: "#1e6fd9",
        emissive: "#1d4ed8",
        emissiveIntensity: this.isDark ? 0.22 : 0.08,
        roughness: 0.3
      })
    );
    availCore.position.y = 0.4 + resH + availH / 2;
    invGroup.add(availCore);

    const glassShell = new THREE.Mesh(
      new THREE.CylinderGeometry(2.15, 2.15, towerTotalH + 0.4, 32, 1, true),
      new THREE.MeshPhysicalMaterial({
        color: this.isDark ? "#cbd5e1" : "#94a3b8",
        transparent: true,
        opacity: 0.2,
        roughness: 0.15,
        side: THREE.DoubleSide
      })
    );
    glassShell.position.y = 0.4 + (towerTotalH + 0.4) / 2;
    invGroup.add(glassShell);

    const topRing = new THREE.Mesh(
      new THREE.TorusGeometry(2.15, 0.07, 12, 48),
      new THREE.MeshBasicMaterial({ color: "#1e6fd9" })
    );
    topRing.rotation.x = Math.PI / 2;
    topRing.position.y = 0.4 + towerTotalH + 0.4;
    invGroup.add(topRing);

    const invAnchor = new THREE.Object3D();
    invAnchor.position.set(0, towerTotalH + 1.25, 0);
    invGroup.add(invAnchor);
    this.addPillLabel(
      this.t(
        `1 \u2022 INVENTORY (${this.formatCompact(totals.stock)})`,
        `1 \u2022 \u0627\u0644\u0645\u062e\u0632\u0648\u0646 (${this.formatCompact(totals.stock)})`
      ),
      invAnchor,
      "#ffffff",
      "#1e6fd9",
      true,
      "fixed",
      0
    );

    const resAnchor = new THREE.Object3D();
    resAnchor.position.set(0, 0.4 + resH / 2, 2.2);
    invGroup.add(resAnchor);
    this.addPillLabel(
      this.t(`Locked: ${overallResPct.toFixed(1)}%`, `\u0645\u062d\u062c\u0648\u0632: ${overallResPct.toFixed(1)}%`),
      resAnchor,
      "#1e293b",
      "#f6d399",
      false,
      "fixed",
      0
    );

    invGroup.userData["hoverTextEn"] =
      `Central Inventory: ${this.formatCompact(totals.stock)} | Available: ${this.formatCompact(availTotal)}`;
    invGroup.userData["hoverTextAr"] =
      `\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0645\u0631\u0643\u0632\u064a: ${this.formatCompact(totals.stock)} | \u0627\u0644\u0645\u062a\u0627\u062d: ${this.formatCompact(availTotal)}`;

    invGroup.userData["cardTitleEn"] = "1 \u2022 CENTRAL INVENTORY POOL";
    invGroup.userData["cardTitleAr"] = "1 \u2022 \u062d\u0648\u0636 \u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0645\u0631\u0643\u0632\u064a";
    invGroup.userData["filterKey"] = "WAREHOUSE";
    invGroup.userData["cardLinesEn"] = [
      `Stock on Hand: ${Math.round(totals.stock).toLocaleString()}`,
      `Reserved Lock: ${Math.round(totals.reserved).toLocaleString()} (${overallResPct.toFixed(2)}%)`,
      `Available to Promise: ${Math.round(availTotal).toLocaleString()}`
    ];
    invGroup.userData["cardLinesAr"] = [
      `\u0625\u062c\u0645\u0627\u0644\u064a \u0627\u0644\u0645\u062e\u0632\u0648\u0646: ${Math.round(totals.stock).toLocaleString()}`,
      `\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0645\u062d\u062c\u0648\u0632: ${Math.round(totals.reserved).toLocaleString()} (${overallResPct.toFixed(2)}%)`,
      `\u0627\u0644\u0645\u062a\u0627\u062d \u0644\u0644\u062a\u0648\u0631\u064a\u062f: ${Math.round(availTotal).toLocaleString()}`
    ];
    invGroup.userData["actionNoteEn"] =
      availTotal < 0
        ? "Deficit Alert: Reserved commitments exceed physical stock!"
        : overallResPct > 5
          ? "Moderate Demand Lock: Monitor replenishment cadence."
          : "Strong Liquidity: Inventory ready for balanced channel allocation.";
    invGroup.userData["actionNoteAr"] =
      availTotal < 0
        ? "\u062a\u0646\u0628\u064a\u0647 \u0639\u062c\u0632: \u0627\u0644\u062d\u062c\u0632 \u064a\u062a\u062c\u0627\u0648\u0632 \u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0641\u0639\u0644\u064a!"
        : overallResPct > 5
          ? "\u062d\u062c\u0632 \u0645\u062a\u0648\u0633\u0637: \u0631\u0627\u0642\u0628 \u0648\u062a\u064a\u0631\u0629 \u0625\u0639\u0627\u062f\u0629 \u0627\u0644\u062a\u0648\u0631\u064a\u062f."
          : "\u0633\u064a\u0648\u0644\u0629 \u0645\u0631\u062a\u0641\u0639\u0629: \u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u062c\u0627\u0647\u0632 \u0644\u0644\u062a\u0648\u0632\u064a\u0639 \u0627\u0644\u0645\u062a\u0648\u0627\u0632\u0646.";

    this.worldGroup.add(invGroup);
    this.clickableObjects.push(invGroup);

    const availOutPort = new THREE.Vector3(invX + 2.0, 0.4 + resH + availH * 0.55, 0);

    const displayProds =
      products.length > 0
        ? products
        : [{ name: "Add Brand", stock: 100, reserved: 5, sales: 1000, margin: 300, marginPct: 30, reservationPct: 5, selectionIds: [] }];

    const maxProdStock = Math.max(...displayProds.map(p => p.stock || p.sales), 1);
    const avgProdStock =
      displayProds.reduce((acc, p) => acc + (p.stock || p.sales), 0) / displayProds.length;

    const prodPorts = new Map<string, { inPt: THREE.Vector3; outPt: THREE.Vector3; color: THREE.Color; stock: number }>();

    const pCount = displayProds.length;
    displayProds.forEach((prod, idx) => {
      const tNorm = pCount === 1 ? 0.5 : idx / (pCount - 1);
      const pz = (tNorm - 0.5) * 16.8;
      const px = idx % 2 === 0 ? -2.45 : 2.35;

      const prismGroup = new THREE.Group();
      prismGroup.position.set(px, 0, pz);

      const primaryVal = prod.stock || prod.sales;
      const fillRatio = Math.max(0.22, Math.min(1, primaryVal / maxProdStock));
      const metricVal = this.activeLens === "margin" ? prod.marginPct : prod.reservationPct;
      const coreColor = this.getRelativeColor(metricVal, minMetric, maxMetric);

      const shellH = 4.2;
      const coreH = Math.max(0.8, fillRatio * (shellH - 0.35));

      const ped = new THREE.Mesh(
        new THREE.CylinderGeometry(1.1, 1.25, 0.24, 6),
        new THREE.MeshStandardMaterial({
          color: this.isDark ? "#334155" : "#cbd5e1",
          metalness: 0.25
        })
      );
      ped.position.y = 0.12;
      prismGroup.add(ped);

      const coreMesh = new THREE.Mesh(
        new THREE.CylinderGeometry(0.74, 0.74, coreH, 6),
        new THREE.MeshStandardMaterial({
          color: coreColor,
          emissive: coreColor,
          emissiveIntensity: this.isDark ? 0.25 : 0.1,
          roughness: 0.35
        })
      );
      coreMesh.position.y = 0.26 + coreH / 2;
      prismGroup.add(coreMesh);

      const outerGlass = new THREE.Mesh(
        new THREE.CylinderGeometry(0.98, 0.98, shellH, 6, 1, true),
        new THREE.MeshPhysicalMaterial({
          color: this.isDark ? "#cbd5e1" : "#94a3b8",
          transparent: true,
          opacity: 0.18,
          roughness: 0.15,
          side: THREE.DoubleSide
        })
      );
      outerGlass.position.y = 0.26 + shellH / 2;
      prismGroup.add(outerGlass);

      const capRing = new THREE.Mesh(
        new THREE.TorusGeometry(0.92, 0.04, 8, 6),
        new THREE.MeshBasicMaterial({ color: coreColor })
      );
      capRing.rotation.x = Math.PI / 2;
      capRing.position.y = 0.26 + shellH;
      prismGroup.add(capRing);

      const tagAnchor = new THREE.Object3D();
      tagAnchor.position.set(0, 0.26 + shellH + 0.45, 0);
      prismGroup.add(tagAnchor);

      const cleanName = this.shortText(prod.name, 14);
      this.addPillLabel(
        `${cleanName} \u2022 ${metricVal.toFixed(1)}%`,
        tagAnchor,
        this.isDark ? "#f1f5f9" : "#1e293b",
        this.isDark ? "rgba(30,41,59,0.95)" : "rgba(255,255,255,0.96)",
        false,
        "brand",
        22
      );

      let actionEn = "Balanced stock depth and margin contribution.";
      let actionAr = "\u062a\u0648\u0627\u0632\u0646 \u062c\u064a\u062f \u0628\u064a\u0646 \u0639\u0645\u0642 \u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0648\u0627\u0644\u0631\u0628\u062d\u064a\u0629.";
      if (prod.marginPct >= (minMetric + maxMetric) / 2 && primaryVal < avgProdStock) {
        actionEn = "Opportunity: High-margin brand with leaner stock — prioritize replenishment.";
        actionAr = "\u0641\u0631\u0635\u0629 \u0646\u0645\u0648: \u0639\u0644\u0627\u0645\u0629 \u0639\u0627\u0644\u064a\u0629 \u0627\u0644\u0631\u0628\u062d\u064a\u0629 \u0628\u0645\u062e\u0632\u0648\u0646 \u0623\u0642\u0644 — \u0623\u0639\u0637\u0647\u0627 \u0623\u0648\u0644\u0648\u064a\u0629 \u0627\u0644\u062a\u0648\u0631\u064a\u062f.";
      } else if (prod.marginPct < (minMetric + maxMetric) / 2 && primaryVal >= avgProdStock) {
        actionEn = "Margin Watch: Heavy inventory in lower-margin brand — review pricing.";
        actionAr = "\u062a\u0646\u0628\u064a\u0647 \u0647\u0627\u0645\u0634: \u0645\u062e\u0632\u0648\u0646 \u0645\u0631\u062a\u0641\u0639 \u0641\u064a \u0639\u0644\u0627\u0645\u0629 \u0623\u0642\u0644 \u0631\u0628\u062d\u064a\u0629 — \u0631\u0627\u062c\u0639 \u0627\u0644\u062a\u0633\u0639\u064a\u0631.";
      } else if (prod.reservationPct >= 8) {
        actionEn = "High Reservation Lock: Expedite fulfillment to prevent stockout.";
        actionAr = "\u062d\u062c\u0632 \u0645\u0631\u062a\u0641\u0639: \u0633\u0631\u0651\u0639 \u0627\u0644\u062a\u0648\u0631\u064a\u062f \u0644\u062a\u062c\u0646\u0628 \u0646\u0641\u0627\u062f \u0627\u0644\u0645\u062e\u0632\u0648\u0646.";
      }

      prismGroup.userData["hoverTextEn"] =
        `${prod.name} \u2022 Sales: ${this.formatCompact(prod.sales, this.currency)} | Margin: ${prod.marginPct.toFixed(1)}%`;
      prismGroup.userData["hoverTextAr"] =
        `${prod.name} \u2022 \u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a: ${this.formatCompact(prod.sales, this.currency)} | \u0627\u0644\u0647\u0627\u0645\u0634: ${prod.marginPct.toFixed(1)}%`;

      prismGroup.userData["cardTitleEn"] = prod.name;
      prismGroup.userData["cardTitleAr"] = prod.name;
      prismGroup.userData["filterKey"] = `PROD:${prod.name}`;
      prismGroup.userData["cardLinesEn"] = [
        `Stock on Hand: ${Math.round(prod.stock).toLocaleString()}`,
        `Reserved Qty: ${Math.round(prod.reserved).toLocaleString()} (${prod.reservationPct.toFixed(2)}%)`,
        `Sales Amount: ${this.formatCompact(prod.sales, this.currency)}`,
        `Gross Margin: ${this.formatCompact(prod.margin, this.currency)} (${prod.marginPct.toFixed(1)}%)`
      ];
      prismGroup.userData["cardLinesAr"] = [
        `\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0645\u062a\u0648\u0641\u0631: ${Math.round(prod.stock).toLocaleString()}`,
        `\u0627\u0644\u0643\u0645\u064a\u0629 \u0627\u0644\u0645\u062d\u062c\u0648\u0632\u0629: ${Math.round(prod.reserved).toLocaleString()} (${prod.reservationPct.toFixed(2)}%)`,
        `\u0625\u062c\u0645\u0627\u0644\u064a \u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a: ${this.formatCompact(prod.sales, this.currency)}`,
        `\u0645\u062c\u0645\u0644 \u0627\u0644\u0631\u0628\u062d: ${this.formatCompact(prod.margin, this.currency)} (${prod.marginPct.toFixed(1)}%)`
      ];
      prismGroup.userData["actionNoteEn"] = actionEn;
      prismGroup.userData["actionNoteAr"] = actionAr;
      prismGroup.userData["selectionIds"] = prod.selectionIds;

      this.worldGroup.add(prismGroup);
      this.clickableObjects.push(prismGroup);

      const portY = 0.26 + coreH * 0.6;
      prodPorts.set(prod.name, {
        inPt: new THREE.Vector3(px - 0.88, portY, pz),
        outPt: new THREE.Vector3(px + 0.88, portY, pz),
        color: coreColor,
        stock: primaryVal
      });
    });

    const displayLocs =
      locations.length > 0
        ? locations
        : [{ name: "Retail", isOnline: false, stock: 100, reserved: 0, sales: 1000, margin: 300, marginPct: 30, reservationPct: 0, selectionIds: [] }];

    const maxLocSales = Math.max(...displayLocs.map(l => l.sales || l.stock), 1);
    const locPorts = new Map<string, { inPt: THREE.Vector3; color: THREE.Color }>();

    const lCount = displayLocs.length;
    displayLocs.forEach((loc, idx) => {
      const tNorm = lCount === 1 ? 0.5 : idx / (lCount - 1);
      const lz = lCount === 1 ? 0 : (tNorm - 0.5) * 15.6;
      const gx = lCount >= 3 ? (idx % 2 === 0 ? 11.4 : 13.4) : 12.6;

      const gateGroup = new THREE.Group();
      gateGroup.position.set(gx, 0, lz);

      const salesRatio = Math.max(0.28, Math.min(1, (loc.sales || loc.stock) / maxLocSales));
      const gateH = 2.0 + salesRatio * 3.1;
      const metricVal = this.activeLens === "margin" ? loc.marginPct : loc.reservationPct;
      const gateColor = loc.isOnline
        ? new THREE.Color("#d9822b")
        : this.getRelativeColor(metricVal, minMetric, maxMetric, false);

      const platform = new THREE.Mesh(
        new THREE.CylinderGeometry(1.65, 1.9, 0.28, 24),
        new THREE.MeshStandardMaterial({
          color: this.isDark ? "#334155" : "#cbd5e1",
          metalness: 0.3
        })
      );
      platform.position.y = 0.14;
      gateGroup.add(platform);

      const monolith = new THREE.Mesh(
        new THREE.BoxGeometry(1.3, gateH, 1.85),
        new THREE.MeshStandardMaterial({
          color: gateColor,
          emissive: gateColor,
          emissiveIntensity: this.isDark ? 0.24 : 0.08,
          roughness: 0.35
        })
      );
      monolith.position.y = 0.28 + gateH / 2;
      gateGroup.add(monolith);

      const arch = new THREE.Mesh(
        new THREE.TorusGeometry(1.25, 0.065, 12, 32),
        new THREE.MeshBasicMaterial({ color: gateColor })
      );
      arch.rotation.y = Math.PI / 2;
      arch.position.set(-0.75, 0.28 + gateH * 0.5, 0);
      gateGroup.add(arch);

      const gateLabelAnchor = new THREE.Object3D();
      gateLabelAnchor.position.set(1.05, 0.28 + gateH * 0.52, 0);
      gateGroup.add(gateLabelAnchor);

      this.addGatewayTag(
        loc.name,
        `${this.formatCompact(loc.sales, this.currency)} \u2022 ${metricVal.toFixed(1)}%`,
        gateLabelAnchor,
        loc.isOnline ? "#d9822b" : "#1e6fd9"
      );

      gateGroup.userData["hoverTextEn"] =
        `${loc.name} \u2022 Sales: ${this.formatCompact(loc.sales, this.currency)} | Margin: ${loc.marginPct.toFixed(1)}%`;
      gateGroup.userData["hoverTextAr"] =
        `${loc.name} \u2022 \u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a: ${this.formatCompact(loc.sales, this.currency)} | \u0627\u0644\u0647\u0627\u0645\u0634: ${loc.marginPct.toFixed(1)}%`;

      gateGroup.userData["cardTitleEn"] = loc.isOnline
        ? `${loc.name} (Digital Gateway)`
        : `${loc.name} (Market Gateway)`;
      gateGroup.userData["cardTitleAr"] = loc.isOnline
        ? `${loc.name} (\u0627\u0644\u0628\u0648\u0627\u0628\u0629 \u0627\u0644\u0631\u0642\u0645\u064a\u0629)`
        : `${loc.name} (\u0628\u0648\u0627\u0628\u0629 \u0627\u0644\u0645\u062a\u0627\u062c\u0631)`;
      gateGroup.userData["filterKey"] = `LOC:${loc.name}`;
      gateGroup.userData["cardLinesEn"] = [
        `Sales Amount: ${this.formatCompact(loc.sales, this.currency)}`,
        `Gross Margin: ${this.formatCompact(loc.margin, this.currency)} (${loc.marginPct.toFixed(1)}%)`,
        `Stock on Hand: ${Math.round(loc.stock).toLocaleString()}`,
        `Reserved: ${Math.round(loc.reserved).toLocaleString()} (${loc.reservationPct.toFixed(2)}%)`
      ];
      gateGroup.userData["cardLinesAr"] = [
        `\u0625\u062c\u0645\u0627\u0644\u064a \u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a: ${this.formatCompact(loc.sales, this.currency)}`,
        `\u0645\u062c\u0645\u0644 \u0627\u0644\u0631\u0628\u062d: ${this.formatCompact(loc.margin, this.currency)} (${loc.marginPct.toFixed(1)}%)`,
        `\u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u0627\u0644\u0645\u0631\u062a\u0628\u0637: ${Math.round(loc.stock).toLocaleString()}`,
        `\u0627\u0644\u0643\u0645\u064a\u0629 \u0627\u0644\u0645\u062d\u062c\u0648\u0632\u0629: ${Math.round(loc.reserved).toLocaleString()} (${loc.reservationPct.toFixed(2)}%)`
      ];
      gateGroup.userData["actionNoteEn"] = loc.isOnline
        ? "Online Gateway: Direct-to-customer digital fulfillment stream."
        : "Physical Retail Gateway: Store network revenue & stock absorption.";
      gateGroup.userData["actionNoteAr"] = loc.isOnline
        ? "\u0627\u0644\u0628\u0648\u0627\u0628\u0629 \u0627\u0644\u0631\u0642\u0645\u064a\u0629: \u062a\u062f\u0641\u0642 \u0627\u0644\u062a\u0648\u0631\u064a\u062f \u0627\u0644\u0645\u0628\u0627\u0634\u0631 \u0644\u0644\u0645\u0628\u064a\u0639\u0627\u062a \u0627\u0644\u0625\u0644\u0643\u062a\u0631\u0648\u0646\u064a\u0629."
        : "\u0628\u0648\u0627\u0628\u0629 \u0627\u0644\u0641\u0631\u0648\u0639: \u0625\u064a\u0631\u0627\u062f\u0627\u062a \u0648\u0627\u0633\u062a\u064a\u0639\u0627\u0628 \u0634\u0628\u0643\u0629 \u0627\u0644\u0645\u062a\u0627\u062c\u0631 \u0627\u0644\u0641\u0639\u0644\u064a\u0629.";
      gateGroup.userData["selectionIds"] = loc.selectionIds;

      this.worldGroup.add(gateGroup);
      this.clickableObjects.push(gateGroup);

      locPorts.set(loc.name, {
        inPt: new THREE.Vector3(gx - 0.8, 0.28 + gateH * 0.5, lz),
        color: gateColor
      });
    });

    const frontZ = 10.6;
    const s1Floor = new THREE.Object3D();
    s1Floor.position.set(invX, 0.1, frontZ);
    this.worldGroup.add(s1Floor);
    this.addPillLabel(
      this.t("STAGE 1 \u2022 INVENTORY POOL", "\u0627\u0644\u0645\u0631\u062d\u0644\u0629 1 \u2022 \u062d\u0648\u0636 \u0627\u0644\u0645\u062e\u0632\u0648\u0646"),
      s1Floor,
      "#ffffff",
      "#1e6fd9",
      true,
      "fixed",
      0
    );

    const s2Floor = new THREE.Object3D();
    s2Floor.position.set(-0.2, 0.1, frontZ);
    this.worldGroup.add(s2Floor);
    this.addPillLabel(
      this.t("STAGE 2 \u2022 BRAND ENERGY CORES", "\u0627\u0644\u0645\u0631\u062d\u0644\u0629 2 \u2022 \u0623\u0646\u0648\u064a\u0629 \u0627\u0644\u0639\u0644\u0627\u0645\u0627\u062a"),
      s2Floor,
      "#ffffff",
      "#1e6fd9",
      true,
      "fixed",
      0
    );

    const s3Floor = new THREE.Object3D();
    s3Floor.position.set(12.6, 0.1, frontZ);
    this.worldGroup.add(s3Floor);
    this.addPillLabel(
      this.t("STAGE 3 \u2022 CHANNEL GATEWAYS", "\u0627\u0644\u0645\u0631\u062d\u0644\u0629 3 \u2022 \u0628\u0648\u0627\u0628\u0627\u062a \u0627\u0644\u0642\u0646\u0648\u0627\u062a"),
      s3Floor,
      "#ffffff",
      "#1e6fd9",
      true,
      "fixed",
      0
    );

    const particleGeo = new THREE.SphereGeometry(0.12, 10, 10);

    displayProds.forEach((prod, idx) => {
      const pPort = prodPorts.get(prod.name);
      if (!pPort) return;

      const weight = Math.max(0.18, Math.min(1, (prod.stock || prod.sales) / maxProdStock));
      const tubeRadius = 0.05 + weight * 0.11;

      const midX = (availOutPort.x + pPort.inPt.x) * 0.5;
      const curve = new THREE.CubicBezierCurve3(
        availOutPort.clone(),
        new THREE.Vector3(midX, availOutPort.y, availOutPort.z),
        new THREE.Vector3(midX, pPort.inPt.y, pPort.inPt.z),
        pPort.inPt.clone()
      );

      this.createEnergyRibbon(
        curve,
        tubeRadius,
        pPort.color,
        `PROD:${prod.name}`,
        "WAREHOUSE",
        particleGeo,
        Math.max(2, Math.round(weight * 4)),
        idx * 0.13
      );
    });

    const maxFlowVal = Math.max(...flows.map(f => f.sales || f.stock), 1);
    flows.forEach((fl, idx) => {
      const pPort = prodPorts.get(fl.prodName);
      const lPort = locPorts.get(fl.locName);
      if (!pPort || !lPort) return;

      const weight = Math.max(0.15, Math.min(1, (fl.sales || fl.stock) / maxFlowVal));
      const tubeRadius = 0.04 + weight * 0.1;

      const midX = (pPort.outPt.x + lPort.inPt.x) * 0.5;
      const curve = new THREE.CubicBezierCurve3(
        pPort.outPt.clone(),
        new THREE.Vector3(midX, pPort.outPt.y, pPort.outPt.z),
        new THREE.Vector3(midX, lPort.inPt.y, lPort.inPt.z),
        lPort.inPt.clone()
      );

      this.createEnergyRibbon(
        curve,
        tubeRadius,
        lPort.color,
        `PROD:${fl.prodName}`,
        `LOC:${fl.locName}`,
        particleGeo,
        Math.max(1, Math.round(weight * 3)),
        idx * 0.19
      );
    });
  }

  private createEnergyRibbon(
    curve: THREE.CubicBezierCurve3,
    radius: number,
    color: THREE.Color,
    sourceKey: string,
    targetKey: string,
    particleGeo: THREE.SphereGeometry,
    particleCount: number,
    phaseOffset: number
  ): void {
    const baseOpacity = this.isDark ? 0.32 : 0.36;
    const mat = new THREE.MeshPhysicalMaterial({
      color,
      emissive: color,
      emissiveIntensity: this.isDark ? 0.18 : 0.06,
      transparent: true,
      opacity: baseOpacity,
      roughness: 0.3
    });

    const tubeGeo = new THREE.TubeGeometry(curve, 32, radius, 8, false);
    const mesh = new THREE.Mesh(tubeGeo, mat);
    this.worldGroup.add(mesh);

    this.ribbons.push({
      mesh,
      material: mat,
      baseOpacity,
      sourceKey,
      targetKey
    });

    const pMat = new THREE.MeshBasicMaterial({
      color: this.isDark ? "#f8fafc" : color
    });

    for (let i = 0; i < particleCount; i++) {
      const pMesh = new THREE.Mesh(particleGeo, pMat);
      pMesh.scale.setScalar(0.72 + radius * 3.0);
      this.worldGroup.add(pMesh);

      this.particles.push({
        mesh: pMesh,
        curve,
        progress: (phaseOffset + i / particleCount) % 1,
        speed: 0.0032 + radius * 0.012,
        sourceKey,
        targetKey
      });
    }
  }

  private addPillLabel(
    text: string,
    anchor: THREE.Object3D,
    color: string,
    bg: string,
    bold: boolean,
    column: "fixed" | "brand" | "gateway",
    minGap: number
  ): void {
    const el = document.createElement("div");
    el.textContent = text;
    el.style.cssText = `position:absolute;transform:translate(-50%,-50%);background:${bg};color:${color};font-size:${bold ? "12px" : "11px"};font-weight:${bold ? "800" : "700"};padding:${bold ? "4px 10px" : "3px 8px"};border-radius:8px;white-space:nowrap;box-shadow:0 2px 6px rgba(15,23,42,0.12);border:1px solid rgba(148,163,184,0.35);`;
    this.labelsLayer.appendChild(el);
    this.labels.push({
      el,
      anchor,
      column,
      minGap,
      screenX: 0,
      screenY: 0,
      visible: true
    });
  }

  private addGatewayTag(
    name: string,
    subText: string,
    anchor: THREE.Object3D,
    accentHex: string
  ): void {
    const el = document.createElement("div");
    el.style.cssText = this.isDark
      ? `position:absolute;transform:translate(6px,-50%);background:rgba(30,41,59,0.96);color:#f1f5f9;border-left:3px solid ${accentHex};border-top:1px solid #334155;border-right:1px solid #334155;border-bottom:1px solid #334155;padding:5px 10px;border-radius:6px;white-space:nowrap;box-shadow:0 2px 8px rgba(0,0,0,0.28);line-height:1.25;`
      : `position:absolute;transform:translate(6px,-50%);background:rgba(255,255,255,0.97);color:#1e293b;border-left:3px solid ${accentHex};border-top:1px solid #cbd5e1;border-right:1px solid #cbd5e1;border-bottom:1px solid #cbd5e1;padding:5px 10px;border-radius:6px;white-space:nowrap;box-shadow:0 2px 8px rgba(15,23,42,0.1);line-height:1.25;`;

    const topLine = document.createElement("div");
    topLine.textContent = this.shortText(name, 14);
    topLine.style.cssText = "font-size:17px;font-weight:800;";

    const botLine = document.createElement("div");
    botLine.textContent = subText;
    botLine.style.cssText = this.isDark
      ? "font-size:16px;font-weight:700;color:#93c5fd;"
      : `font-size:16px;font-weight:700;color:${accentHex};`;

    el.append(topLine, botLine);
    this.labelsLayer.appendChild(el);

    this.labels.push({
      el,
      anchor,
      column: "gateway",
      minGap: 58,
      screenX: 0,
      screenY: 0,
      visible: true
    });
  }

  private renderKpis(totals: { stock: number; reserved: number; sales: number; margin: number }): void {
    clearElement(this.kpiHost);
    const avail = totals.stock - totals.reserved;
    const marginPct = totals.sales !== 0 ? (totals.margin / totals.sales) * 100 : 0;

    const cards = [
      { value: this.formatCompact(totals.sales, this.currency), label: this.t("SUM OF SALES", "\u0625\u062c\u0645\u0627\u0644\u064a \u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a") },
      { value: this.formatCompact(totals.margin, this.currency), label: this.t("GROSS MARGIN", "\u0645\u062c\u0645\u0644 \u0627\u0644\u0631\u0628\u062d") },
      { value: `${marginPct.toFixed(1)}%`, label: this.t("PROFIT MARGIN %", "\u0647\u0627\u0645\u0634 \u0627\u0644\u0631\u0628\u062d %") },
      { value: `${this.formatCompact(totals.stock)} / ${this.formatCompact(avail)}`, label: this.t("STOCK / AVAIL", "\u0627\u0644\u0645\u062e\u0632\u0648\u0646 / \u0627\u0644\u0645\u062a\u0627\u062d") }
    ];

    cards.forEach(c => {
      const box = document.createElement("div");
      box.style.cssText = this.isDark
        ? "background:#1e293b;border:1px solid #334155;color:#f1f5f9;border-radius:8px;padding:9px 14px;min-width:150px;box-shadow:0 2px 8px rgba(0,0,0,0.25);"
        : "background:#ffffff;border:1px solid #cbd5e1;color:#1e293b;border-radius:8px;padding:9px 14px;min-width:150px;box-shadow:0 2px 6px rgba(15,23,42,0.06);";
      const val = document.createElement("div");
      val.textContent = c.value;
      val.style.cssText = "font-size:24px;font-weight:800;line-height:1.2;";
      const lbl = document.createElement("div");
      lbl.textContent = c.label;
      lbl.style.cssText = "font-size:16px;font-weight:600;color:#64748b;letter-spacing:0.3px;margin-top:3px;";
      box.append(val, lbl);
      this.kpiHost.appendChild(box);
    });
  }

  private renderLegend(minVal: number, maxVal: number): void {
    clearElement(this.legendHost);
    const title = document.createElement("div");
    title.textContent =
      this.activeLens === "margin"
        ? this.t("BALANCED SPECTRUM = GROSS MARGIN %", "\u0627\u0644\u0637\u064a\u0641 \u0627\u0644\u0645\u062a\u0632\u0646 = \u0647\u0627\u0645\u0634 \u0627\u0644\u0631\u0628\u062d %")
        : this.t("BALANCED SPECTRUM = RESERVATION %", "\u0627\u0644\u0637\u064a\u0641 \u0627\u0644\u0645\u062a\u0632\u0646 = \u0646\u0633\u0628\u0629 \u0627\u0644\u062d\u062c\u0632 %");
    title.style.cssText = "font-size:16px;font-weight:800;letter-spacing:0.2px;margin-bottom:6px;";
    this.legendHost.appendChild(title);

    const bar = document.createElement("div");
    bar.style.cssText = `height:6px;border-radius:4px;background:linear-gradient(90deg, ${this.lowHex}, ${this.midHex}, ${this.highHex});margin-bottom:4px;`;
    this.legendHost.appendChild(bar);

    const scaleRow = document.createElement("div");
    scaleRow.style.cssText =
      "display:flex;justify-content:space-between;font-size:16px;font-weight:700;margin-bottom:5px;direction:ltr;";

    const midVal = (minVal + maxVal) / 2;
    const leftSpan = document.createElement("span");
    leftSpan.style.color = this.lowHex;
    leftSpan.textContent = `\u25bc ${minVal.toFixed(1)}%`;

    const midSpan = document.createElement("span");
    midSpan.textContent = `${midVal.toFixed(1)}%`;

    const rightSpan = document.createElement("span");
    rightSpan.style.color = this.highHex;
    rightSpan.textContent = `\u25b2 ${maxVal.toFixed(1)}%`;

    scaleRow.append(leftSpan, midSpan, rightSpan);
    this.legendHost.appendChild(scaleRow);

    const note = document.createElement("div");
    note.textContent = this.t(
      "Core height = stock \u2022 Ribbon width & pulse = sales flow.",
      "\u0627\u0631\u062a\u0641\u0627\u0639 \u0627\u0644\u0646\u0648\u0627\u0629 = \u0627\u0644\u0645\u062e\u0632\u0648\u0646 \u2022 \u0633\u064f\u0645\u0643 \u0627\u0644\u0634\u0631\u064a\u0637 = \u062d\u062c\u0645 \u0627\u0644\u0645\u0628\u064a\u0639\u0627\u062a."
    );
    note.style.cssText = "font-size:16px;line-height:1.4;opacity:0.85;";
    this.legendHost.appendChild(note);
  }

  private openDetailCard(title: string, lines: string[], actionNote: string): void {
    clearElement(this.cardHost);
    const headRow = document.createElement("div");
    headRow.style.cssText = "display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:5px;";

    const h = document.createElement("div");
    h.textContent = title;
    h.style.cssText = "font-size:22px;font-weight:800;color:#1e6fd9;";
    headRow.appendChild(h);

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.textContent = "\u2715";
    closeBtn.style.cssText =
      "background:transparent;border:none;color:#64748b;font-size:20px;font-weight:800;cursor:pointer;padding:0 2px;";
    closeBtn.addEventListener("click", () => {
      this.cardHost.style.display = "none";
      this.selectedFilterKey = null;
      this.applyHighlightState();
    });
    headRow.appendChild(closeBtn);
    this.cardHost.appendChild(headRow);

    lines.forEach(txt => {
      const row = document.createElement("div");
      row.textContent = txt;
      row.style.cssText = "font-size:18px;line-height:1.45;margin-top:4px;";
      this.cardHost.appendChild(row);
    });

    if (actionNote) {
      const actionBox = document.createElement("div");
      actionBox.textContent = actionNote;
      actionBox.style.cssText = this.isDark
        ? "margin-top:8px;padding:7px 10px;background:#0f172a;border-radius:6px;font-size:17px;line-height:1.45;font-weight:700;color:#e2e8f0;"
        : "margin-top:8px;padding:7px 10px;background:#f1f5f9;border-radius:6px;font-size:17px;line-height:1.45;font-weight:700;color:#1e293b;";
      this.cardHost.appendChild(actionBox);
    }

    this.cardHost.style.display = "block";
  }

  private resolveColumnCollisions(items: FloatingLabel[], topSafe: number, bottomSafe: number): void {
    const visibleItems = items.filter(i => i.visible);
    if (visibleItems.length === 0) return;

    visibleItems.sort((a, b) => a.screenY - b.screenY);

    if (visibleItems[0].screenY < topSafe) {
      visibleItems[0].screenY = topSafe;
    }

    for (let i = 1; i < visibleItems.length; i++) {
      const prev = visibleItems[i - 1];
      const curr = visibleItems[i];
      const gap = Math.max(prev.minGap, curr.minGap);
      if (curr.screenY - prev.screenY < gap) {
        curr.screenY = prev.screenY + gap;
      }
    }

    const last = visibleItems[visibleItems.length - 1];
    if (last.screenY > bottomSafe) {
      last.screenY = bottomSafe;
      for (let i = visibleItems.length - 2; i >= 0; i--) {
        const next = visibleItems[i + 1];
        const curr = visibleItems[i];
        const gap = Math.max(next.minGap, curr.minGap);
        if (next.screenY - curr.screenY < gap) {
          curr.screenY = Math.max(topSafe, next.screenY - gap);
        }
      }
    }
  }

  private startLoop(): void {
    const worldPos = new THREE.Vector3();
    const pt = new THREE.Vector3();

    const tick = () => {
      this.animId = requestAnimationFrame(tick);

      for (const p of this.particles) {
        p.progress = (p.progress + p.speed * this.speedMultiplier) % 1;
        p.curve.getPointAt(p.progress, pt);
        p.mesh.position.copy(pt);
      }

      this.worldGroup.updateMatrixWorld(true);
      const w = this.renderer.domElement.clientWidth;
      const h = this.renderer.domElement.clientHeight;
      const topSafe = 112;
      const bottomSafe = Math.max(topSafe + 40, h - 46);
      const rightSafeForGateways = Math.max(220, w - 315);

      const brandLabels: FloatingLabel[] = [];
      const gatewayLabels: FloatingLabel[] = [];

      for (const item of this.labels) {
        item.anchor.getWorldPosition(worldPos);
        worldPos.project(this.camera);

        if (worldPos.z > 1) {
          item.visible = false;
        } else {
          item.visible = true;
          item.screenX = (worldPos.x * 0.5 + 0.5) * w;
          item.screenY = (-worldPos.y * 0.5 + 0.5) * h;

          if (item.column === "brand") {
            brandLabels.push(item);
          } else if (item.column === "gateway") {
            if (item.screenX > rightSafeForGateways) {
              item.screenX = rightSafeForGateways;
            }
            gatewayLabels.push(item);
          }
        }
      }

      this.resolveColumnCollisions(brandLabels, topSafe, bottomSafe);
      this.resolveColumnCollisions(gatewayLabels, topSafe, bottomSafe);

      for (const item of this.labels) {
        if (!item.visible) {
          item.el.style.display = "none";
        } else {
          item.el.style.display = "block";
          item.el.style.left = `${item.screenX}px`;
          item.el.style.top = `${item.screenY}px`;
        }
      }

      this.renderer.render(this.scene, this.camera);
    };

    tick();
  }

  public getFormattingModel(): powerbi.visuals.FormattingModel {
    return this.service.buildFormattingModel(this.settings);
  }

  public destroy(): void {
    if (this.animId !== null) {
      cancelAnimationFrame(this.animId);
    }
    this.renderer.dispose();
  }
}