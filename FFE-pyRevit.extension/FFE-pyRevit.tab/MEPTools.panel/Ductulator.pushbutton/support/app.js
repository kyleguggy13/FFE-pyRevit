// Ductulator page logic. One state object feeds one render path:
//   Revit or user input -> state -> build*/get* functions -> render.
// The calculation and state functions never touch the DOM, so they can be
// tested in Node (tests/ductulator.test.cjs).
(function attachDuctulator(globalScope) {
  "use strict";

  const FT_TO_M = 0.3048;
  const IN_TO_M = 0.0254;
  const FPM_TO_MPS = FT_TO_M / 60;
  const IN_WC_TO_PA = 249.08891;
  const AIR_DENSITY = 1.204;
  const AIR_VISCOSITY = 1.81e-5;
  const GALVANIZED_STEEL_ROUGHNESS_M = 0.00015;
  const RE_LAMINAR_MAX = 2300;
  const RE_TURBULENT_FLOOR = 4000;
  const LENGTH_100_FT_M = 100 * FT_TO_M;

  function isFiniteNumber(value) {
    if (value === null || value === undefined || value === "") {
      return false;
    }
    return Number.isFinite(Number(value));
  }

  function parseOptionalPositive(rawValue) {
    if (rawValue === null || rawValue === undefined) {
      return { provided: false, valid: true, value: null };
    }

    const trimmed = String(rawValue).trim();
    if (!trimmed) {
      return { provided: false, valid: true, value: null };
    }

    const value = Number(trimmed);
    if (!Number.isFinite(value) || value <= 0) {
      return { provided: true, valid: false, value: null };
    }

    return { provided: true, valid: true, value };
  }

  function parseOptionalAspectRatio(rawValue) {
    const parsed = parseOptionalPositive(rawValue);
    if (parsed.provided && parsed.valid && parsed.value < 1) {
      return { provided: true, valid: false, value: null };
    }
    return parsed;
  }

  function roundAreaSqFt(diameterIn) {
    const diameterFt = diameterIn / 12;
    return (Math.PI * diameterFt * diameterFt) / 4;
  }

  function rectangularAreaSqFt(widthIn, heightIn) {
    return (widthIn * heightIn) / 144;
  }

  function hydraulicDiameterRectangularIn(widthIn, heightIn) {
    return (2 * widthIn * heightIn) / (widthIn + heightIn);
  }

  function rectangularAspectRatio(widthIn, heightIn) {
    return Math.max(widthIn, heightIn) / Math.min(widthIn, heightIn);
  }

  function buildGeometry(inputs) {
    if (inputs.ductType === "round") {
      if (!inputs.diameter.valid) {
        return { error: "Diameter must be greater than zero." };
      }

      if (!inputs.diameter.provided) {
        return { error: "Enter a round-duct diameter." };
      }

      const hydraulicDiameterIn = inputs.diameter.value;
      return {
        areaSqFt: roundAreaSqFt(inputs.diameter.value),
        hydraulicDiameterIn,
        hydraulicDiameterM: hydraulicDiameterIn * IN_TO_M
      };
    }

    if (!inputs.width.valid || !inputs.height.valid) {
      return { error: "Width and height must both be greater than zero." };
    }

    if (!inputs.width.provided || !inputs.height.provided) {
      return { error: "Enter width and height for the rectangular duct." };
    }

    if (inputs.maxAspectRatio.provided && !inputs.maxAspectRatio.valid) {
      return { error: "Maximum aspect ratio must be 1.00 or greater." };
    }

    const aspectRatio = rectangularAspectRatio(inputs.width.value, inputs.height.value);
    if (
      inputs.maxAspectRatio.provided &&
      aspectRatio > inputs.maxAspectRatio.value + 1e-9
    ) {
      return {
        error: `Rectangular aspect ratio ${aspectRatio.toFixed(2)} exceeds the maximum of ${inputs.maxAspectRatio.value.toFixed(2)}.`
      };
    }

    const hydraulicDiameterIn = hydraulicDiameterRectangularIn(
      inputs.width.value,
      inputs.height.value
    );

    return {
      areaSqFt: rectangularAreaSqFt(inputs.width.value, inputs.height.value),
      hydraulicDiameterIn,
      hydraulicDiameterM: hydraulicDiameterIn * IN_TO_M
    };
  }

  function previewGeometry(inputs) {
    if (inputs.ductType === "round") {
      if (inputs.diameter.provided && inputs.diameter.valid) {
        return buildGeometry(inputs);
      }

      return null;
    }

    if (
      inputs.width.provided &&
      inputs.height.provided &&
      inputs.width.valid &&
      inputs.height.valid
    ) {
      return buildGeometry(inputs);
    }

    return null;
  }

  function reynoldsNumber(velocityMps, hydraulicDiameterM) {
    return (AIR_DENSITY * velocityMps * hydraulicDiameterM) / AIR_VISCOSITY;
  }

  function flowRegime(reynolds) {
    if (reynolds < RE_LAMINAR_MAX) {
      return "laminar";
    }
    if (reynolds < RE_TURBULENT_FLOOR) {
      return "transitional";
    }
    return "turbulent";
  }

  function colebrookFrictionFactor(reynolds, hydraulicDiameterM) {
    const relativeRoughness = GALVANIZED_STEEL_ROUGHNESS_M / hydraulicDiameterM;
    let friction = 1 / Math.pow(
      -1.8 * Math.log10(Math.pow(relativeRoughness / 3.7, 1.11) + 6.9 / reynolds),
      2
    );

    for (let index = 0; index < 25; index += 1) {
      const inverseRoot = -2 * Math.log10(
        (relativeRoughness / 3.7) + (2.51 / (reynolds * Math.sqrt(friction)))
      );
      const nextFriction = 1 / (inverseRoot * inverseRoot);

      if (Math.abs(nextFriction - friction) / Math.max(nextFriction, 1e-9) < 1e-8) {
        return nextFriction;
      }

      friction = nextFriction;
    }

    return friction;
  }

  function frictionFactor(reynolds, hydraulicDiameterM) {
    if (reynolds < RE_LAMINAR_MAX) {
      return 64 / reynolds;
    }

    return colebrookFrictionFactor(reynolds, hydraulicDiameterM);
  }

  function pressureDropFromVelocityMps(velocityMps, hydraulicDiameterM) {
    const reynolds = reynoldsNumber(velocityMps, hydraulicDiameterM);
    const friction = frictionFactor(reynolds, hydraulicDiameterM);
    const regime = flowRegime(reynolds);
    const deltaP =
      friction *
      (LENGTH_100_FT_M / hydraulicDiameterM) *
      ((AIR_DENSITY * velocityMps * velocityMps) / 2);

    return {
      pressureDropPa: deltaP,
      pressureDropInWc: deltaP / IN_WC_TO_PA,
      reynolds,
      friction,
      regime
    };
  }

  function computeFromVelocity(velocityFpm, geometry, sourceLabel) {
    const velocityMps = velocityFpm * FPM_TO_MPS;
    const pressure = pressureDropFromVelocityMps(velocityMps, geometry.hydraulicDiameterM);
    const flowRateCfm = velocityFpm * geometry.areaSqFt;

    return {
      pressureDrop: pressure.pressureDropInWc,
      velocity: velocityFpm,
      flowRate: flowRateCfm,
      reynolds: pressure.reynolds,
      frictionFactor: pressure.friction,
      flowRegime: pressure.regime,
      hydraulicDiameterIn: geometry.hydraulicDiameterIn,
      areaSqFt: geometry.areaSqFt,
      solvePath: sourceLabel
    };
  }

  function computeFromFlowRate(flowRateCfm, geometry) {
    const velocityFpm = flowRateCfm / geometry.areaSqFt;
    return computeFromVelocity(
      velocityFpm,
      geometry,
      "Flow rate -> velocity -> pressure drop"
    );
  }

  function solveVelocityFromPressureDrop(pressureDropInWc, geometry) {
    const targetPa = pressureDropInWc * IN_WC_TO_PA;

    let low = 0.01;
    let high = 1;

    while (
      pressureDropFromVelocityMps(high, geometry.hydraulicDiameterM).pressureDropPa < targetPa &&
      high < 150
    ) {
      high *= 2;
    }

    if (high >= 150) {
      return { error: "Pressure-drop input is outside the solver range." };
    }

    for (let index = 0; index < 70; index += 1) {
      const mid = (low + high) / 2;
      const current = pressureDropFromVelocityMps(mid, geometry.hydraulicDiameterM).pressureDropPa;

      if (current < targetPa) {
        low = mid;
      } else {
        high = mid;
      }
    }

    return { value: ((low + high) / 2) / FPM_TO_MPS };
  }

  function computeFromPressureDrop(pressureDropInWc, geometry) {
    const velocity = solveVelocityFromPressureDrop(pressureDropInWc, geometry);
    if (velocity.error) {
      return { error: velocity.error };
    }

    return computeFromVelocity(
      velocity.value,
      geometry,
      "Pressure drop -> velocity -> flow rate"
    );
  }

  function nearlyEqual(a, b) {
    const scale = Math.max(Math.abs(a), Math.abs(b), 1);
    return Math.abs(a - b) / scale <= 0.02;
  }

  function buildConsistencyMessages(inputs, result) {
    const messages = [];

    if (inputs.velocity.provided && !nearlyEqual(inputs.velocity.value, result.velocity)) {
      messages.push(
        "Velocity input does not match the selected duct area or the primary solve path."
      );
    }

    if (inputs.flowRate.provided && !nearlyEqual(inputs.flowRate.value, result.flowRate)) {
      messages.push(
        "Flow-rate input does not match the selected duct area or the primary solve path."
      );
    }

    if (
      inputs.pressureDrop.provided &&
      !nearlyEqual(inputs.pressureDrop.value, result.pressureDrop)
    ) {
      messages.push(
        "Pressure-drop input does not match the Darcy-Weisbach result for the computed velocity."
      );
    }

    return messages;
  }

  function solve(inputs) {
    if (!inputs.pressureDrop.valid || !inputs.velocity.valid || !inputs.flowRate.valid) {
      return {
        status: "error",
        message: "Operating values must be greater than zero when provided."
      };
    }

    const providedCount = [
      inputs.pressureDrop.provided,
      inputs.velocity.provided,
      inputs.flowRate.provided
    ].filter(Boolean).length;

    if (!providedCount) {
      return {
        status: "idle",
        message:
          "Enter geometry and one operating value to solve the remaining fields.",
        geometry: previewGeometry(inputs)
      };
    }

    const geometry = buildGeometry(inputs);
    if (geometry.error) {
      return { status: "error", message: geometry.error };
    }

    let result;
    if (inputs.velocity.provided) {
      result = computeFromVelocity(
        inputs.velocity.value,
        geometry,
        "Velocity -> flow rate -> pressure drop"
      );
    } else if (inputs.flowRate.provided) {
      result = computeFromFlowRate(inputs.flowRate.value, geometry);
    } else {
      result = computeFromPressureDrop(inputs.pressureDrop.value, geometry);
    }

    if (result.error) {
      return { status: "error", message: result.error };
    }

    const consistencyMessages = buildConsistencyMessages(inputs, result);
    const warnings = consistencyMessages.slice();

    if (result.flowRegime === "transitional") {
      warnings.push(
        "Calculated Reynolds number is in the transition zone between laminar and turbulent flow; the calculator uses the turbulent Colebrook branch in this range."
      );
    }

    if (warnings.length) {
      return {
        status: "warning",
        message: warnings.join(" "),
        geometry,
        result
      };
    }

    return {
      status: "ready",
      message: "Solved with Darcy-Weisbach using the current geometry and operating inputs.",
      geometry,
      result
    };
  }

  // ── Solution Grid computation ────────────────────────────────────
  const DUCT_SIZE_MIN_IN = 4;
  const DUCT_SIZE_STEP_IN = 2;

  function ceilDuctSize(valueIn) {
    return Math.max(
      DUCT_SIZE_MIN_IN,
      Math.ceil(valueIn / DUCT_SIZE_STEP_IN) * DUCT_SIZE_STEP_IN
    );
  }

  function rectangularGridStep(sizeIn) {
    const bandIndex = Math.max(0, Math.floor(sizeIn / 100));
    return DUCT_SIZE_STEP_IN * Math.pow(2, bandIndex);
  }

  function generateRectangularGridSizes(maxSizeIn) {
    const maxDimensionIn = ceilDuctSize(maxSizeIn);
    const sizes = [DUCT_SIZE_MIN_IN];

    while (sizes[sizes.length - 1] < maxDimensionIn) {
      const currentSize = sizes[sizes.length - 1];
      let nextSize = currentSize + rectangularGridStep(currentSize);
      const nextBoundary = (Math.floor(currentSize / 100) + 1) * 100;
      if (currentSize < nextBoundary && nextBoundary < nextSize) {
        nextSize = nextBoundary;
      }
      sizes.push(Math.min(nextSize, maxDimensionIn));
    }

    return sizes;
  }

  function generateRoundSolutionGrid(flowRateCfm, primaryMetric, maxDuctSizeIn, minValue, maxValue) {
    if (flowRateCfm <= 0) {
      return { status: "error", message: "Flow rate must be greater than zero." };
    }
    if (primaryMetric !== "velocity" && primaryMetric !== "pressure_drop") {
      return { status: "error", message: "Select either velocity or pressure drop." };
    }
    if (maxDuctSizeIn <= 0) {
      return { status: "error", message: "Maximum duct size must be greater than zero." };
    }
    if (minValue > maxValue) {
      return { status: "error", message: "Minimum bound cannot be greater than maximum bound." };
    }

    const maxDiameterIn = ceilDuctSize(maxDuctSizeIn);
    const rows = [];

    for (let diameterIn = DUCT_SIZE_MIN_IN; diameterIn <= maxDiameterIn; diameterIn += DUCT_SIZE_STEP_IN) {
      const geometry = {
        areaSqFt: roundAreaSqFt(diameterIn),
        hydraulicDiameterIn: diameterIn,
        hydraulicDiameterM: diameterIn * IN_TO_M
      };
      const result = computeFromFlowRate(flowRateCfm, geometry);
      const metricValue = primaryMetric === "velocity" ? result.velocity : result.pressureDrop;

      if (metricValue < minValue || metricValue > maxValue) {
        continue;
      }

      rows.push({
        diameterIn,
        areaSqFt: geometry.areaSqFt,
        velocity: result.velocity,
        pressureDrop: result.pressureDrop,
        reynolds: result.reynolds,
        frictionFactor: result.frictionFactor
      });
    }

    if (!rows.length) {
      const metricName = primaryMetric === "velocity" ? "velocity" : "pressure-drop";
      return {
        status: "error",
        message: `No round duct sizes up to the selected maximum matched the current airflow within the selected ${metricName} bounds.`
      };
    }

    rows.sort((a, b) => a.diameterIn - b.diameterIn);

    const metricLabel = primaryMetric === "velocity" ? "velocity" : "pressure drop per 100'";
    const metricUnits = primaryMetric === "velocity" ? "fpm" : "in. w.c. / 100'";
    const firstDiameter = rows[0].diameterIn;
    const lastDiameter = rows[rows.length - 1].diameterIn;

    return {
      status: "ready",
      message: `Generated ${rows.length} round options from ${firstDiameter} to ${lastDiameter} inches in ${DUCT_SIZE_STEP_IN}-inch increments, showing ${metricLabel} at each diameter, with bounds limited to ${minValue}\u2013${maxValue} ${metricUnits} and a maximum size of ${maxDiameterIn} inches.`,
      rows
    };
  }

  function generateRectangularSolutionGrid(flowRateCfm, primaryMetric, maxAspectRatio, maxDuctSizeIn, minValue, maxValue) {
    if (flowRateCfm <= 0) {
      return { status: "error", message: "Flow rate must be greater than zero." };
    }
    if (primaryMetric !== "velocity" && primaryMetric !== "pressure_drop") {
      return { status: "error", message: "Select either velocity or pressure drop." };
    }
    if (maxDuctSizeIn <= 0) {
      return { status: "error", message: "Maximum duct size must be greater than zero." };
    }
    if (minValue > maxValue) {
      return { status: "error", message: "Minimum bound cannot be greater than maximum bound." };
    }
    if (maxAspectRatio < 1) {
      return { status: "error", message: "Maximum aspect ratio must be 1.00 or greater." };
    }

    const rectangularSizes = generateRectangularGridSizes(maxDuctSizeIn);
    const maxDimensionIn = rectangularSizes[rectangularSizes.length - 1];
    const widthsSet = new Set();
    const heightsSet = new Set();
    const cells = [];

    for (const heightIn of rectangularSizes) {
      const minWidthIn = heightIn / maxAspectRatio;
      const maxWidthIn = Math.min(maxDimensionIn, heightIn * maxAspectRatio);

      for (const widthIn of rectangularSizes) {
        if (widthIn < minWidthIn) {
          continue;
        }
        if (widthIn > maxWidthIn) {
          break;
        }

        const hydraulicDiamIn = hydraulicDiameterRectangularIn(widthIn, heightIn);
        const geometry = {
          areaSqFt: rectangularAreaSqFt(widthIn, heightIn),
          hydraulicDiameterIn: hydraulicDiamIn,
          hydraulicDiameterM: hydraulicDiamIn * IN_TO_M
        };
        const result = computeFromFlowRate(flowRateCfm, geometry);
        const metricValue = primaryMetric === "velocity" ? result.velocity : result.pressureDrop;

        if (metricValue < minValue || metricValue > maxValue) {
          continue;
        }

        widthsSet.add(widthIn);
        heightsSet.add(heightIn);
        cells.push({ widthIn, heightIn, velocity: result.velocity, pressureDrop: result.pressureDrop });
      }
    }

    if (!cells.length) {
      const metricName = primaryMetric === "velocity" ? "velocity" : "pressure-drop";
      return {
        status: "error",
        message: `No rectangular duct sizes matched the current airflow, aspect ratio, and selected ${metricName} bounds.`
      };
    }

    const metricLabel = primaryMetric === "velocity" ? "velocity" : "pressure drop per 100'";
    const metricUnits = primaryMetric === "velocity" ? "fpm" : "in. w.c. / 100'";

    return {
      status: "ready",
      message: `Generated a rectangular solution matrix with ${cells.length} valid cells. Heights run down the left, widths run across the top, cells show ${metricLabel}, and only values between ${minValue} and ${maxValue} ${metricUnits} are shown.`,
      widths: [...widthsSet].sort((a, b) => a - b),
      heights: [...heightsSet].sort((a, b) => a - b),
      cells
    };
  }

  // ── Heat map ─────────────────────────────────────────────────────
  // Blends from white (#ffffff) toward dark green (#0f6b3a) by amount 0-1
  function heatColor(value, target) {
    if (target === null || target <= 0 || !Number.isFinite(target)) {
      return null;
    }
    var distance = Math.abs(value - target) / target;
    var amount = Math.max(0, 1 - distance * 4);   // fades to white beyond 25% away
    if (amount <= 0) { return null; }
    var r = Math.round(255 + (15  - 255) * amount);
    var g = Math.round(255 + (107 - 255) * amount);
    var b = Math.round(255 + (58  - 255) * amount);
    var luminance = 0.299 * r + 0.587 * g + 0.114 * b;
    var textColor = luminance < 140 ? "#ffffff" : "#111111";
    return { bg: "rgb(" + r + "," + g + "," + b + ")", text: textColor };
  }

  function formatValue(value, options) {
    if (!Number.isFinite(value)) {
      return "-";
    }

    return new Intl.NumberFormat("en-US", options).format(value);
  }

  function formatPressure(value) {
    const options =
      Math.abs(value) >= 1
        ? { maximumFractionDigits: 3, minimumFractionDigits: 3 }
        : { maximumFractionDigits: 4, minimumFractionDigits: 4 };
    return formatValue(value, options);
  }

  function formatDimension(value) {
    return `${formatValue(value, {
      maximumFractionDigits: 2,
      minimumFractionDigits: 2
    })} in`;
  }

  function formatArea(value) {
    return `${formatValue(value, {
      maximumFractionDigits: 3,
      minimumFractionDigits: 3
    })} ft\u00b2`;
  }

  function formatFriction(value) {
    return formatValue(value, { maximumFractionDigits: 4, minimumFractionDigits: 4 });
  }

  // Drops trailing zeros so whole-inch sizes read "24", not "24.00".
  function formatInches(value) {
    return formatValue(Number(value), { maximumFractionDigits: 2 });
  }

  function formatSize(size) {
    if (size.shape === "round") {
      return formatInches(size.diameterIn) + " in round";
    }
    return formatInches(size.widthIn) + " \u00d7 " + formatInches(size.heightIn) + " in";
  }

  function formatAirflow(value) {
    return formatValue(Number(value), { maximumFractionDigits: 1 });
  }

  function formatWhole(value) {
    return formatValue(value, { maximumFractionDigits: 0 });
  }

  function formatLimit(value) {
    return formatValue(value, { maximumFractionDigits: 4 });
  }

  // Table cells use three decimals to keep the matrix narrow.
  function formatCellPressure(value) {
    const digits = value < 0.01 ? 4 : 3;
    return formatValue(value, { maximumFractionDigits: digits, minimumFractionDigits: digits });
  }

  // ── State ────────────────────────────────────────────────────────
  const SETTINGS_KEY = "ffe.ductulator.settings.v1";

  const METRICS = {
    pressure_drop: { label: "Friction", unit: "in. w.c./100 ft" },
    velocity: { label: "Velocity", unit: "fpm" }
  };

  // VA Table 3-3, Duct Sizing Criteria. Both maximums apply to every duct.
  const SERVICES = {
    low: {
      label: "Low pressure",
      use: "Supply, return, relief and exhaust. Supply downstream of VAVs and CAVs.",
      velocity: 1500,
      friction: 0.08
    },
    medium: {
      label: "Medium/high pressure",
      use: "Supply upstream of VAVs and CAVs.",
      velocity: 2500,
      friction: 0.2
    },
    transfer: {
      label: "Transfer air",
      use: "Transfer air ducts.",
      velocity: 750,
      friction: 0.04
    }
  };

  // "Limit use" is a size's velocity or friction as a fraction of its maximum.
  const LIMIT_TOLERANCE = 1e-9;
  const LEAST_USE_SHOWN = 0.25;
  const MOST_USE_SHOWN = 1.5;

  function vaLimits() {
    const limits = {};
    Object.keys(SERVICES).forEach(function (service) {
      limits[service] = {
        velocity: String(SERVICES[service].velocity),
        friction: String(SERVICES[service].friction)
      };
    });
    return limits;
  }

  function defaultSettings() {
    return { metric: "pressure_drop", maxSize: "120", maxAspect: "4" };
  }

  // Keeps only usable saved values, so a half-typed entry never comes back.
  function mergeSettings(saved) {
    const settings = defaultSettings();
    if (!saved || typeof saved !== "object") {
      return settings;
    }

    if (Object.prototype.hasOwnProperty.call(METRICS, saved.metric)) {
      settings.metric = saved.metric;
    }

    const maxSize = parseOptionalPositive(saved.maxSize);
    if (maxSize.provided && maxSize.valid) {
      settings.maxSize = String(saved.maxSize);
    }

    const maxAspect = parseOptionalAspectRatio(saved.maxAspect);
    if (maxAspect.provided && maxAspect.valid) {
      settings.maxAspect = String(saved.maxAspect);
    }

    return settings;
  }

  // Field values stay as typed text; they are parsed only when calculating.
  // Limits are not saved, so an altered limit never carries into another session.
  function createState(savedSettings) {
    return {
      shape: "rectangular",
      airflow: "",
      service: "low",
      limits: vaLimits(),
      settings: mergeSettings(savedSettings),
      size: { diameter: "", width: "", height: "" },
      duct: null,
      ductTypeIds: { round: "", rectangular: "" },
      pendingAction: null,
      status: null
    };
  }

  function ductSize(duct) {
    return duct.shape === "round"
      ? { shape: "round", diameterIn: Number(duct.diameterIn) }
      : { shape: "rectangular", widthIn: Number(duct.widthIn), heightIn: Number(duct.heightIn) };
  }

  function isSameDuctSize(candidate, duct) {
    if (!candidate || !duct || candidate.shape !== duct.shape) {
      return false;
    }

    if (candidate.shape === "round") {
      return Math.abs(Number(candidate.diameterIn) - Number(duct.diameterIn)) <= 0.01;
    }

    return (
      Math.abs(Number(candidate.widthIn) - Number(duct.widthIn)) <= 0.01 &&
      Math.abs(Number(candidate.heightIn) - Number(duct.heightIn)) <= 0.01
    );
  }

  function setCheckedSize(state, size) {
    const text = (value) => String(Number(Number(value).toFixed(3)));
    if (size.shape === "round") {
      state.size.diameter = text(size.diameterIn);
    } else {
      state.size.width = text(size.widthIn);
      state.size.height = text(size.heightIn);
    }
  }

  function hasRevitAirflow(duct) {
    return isFiniteNumber(duct.flowCfm) && Number(duct.flowCfm) > 0;
  }

  // A newly selected duct replaces the job inputs and takes its suggested service.
  // Limits altered for a service stay altered.
  function loadDuctIntoState(state, duct) {
    state.duct = duct || null;
    if (!duct) {
      return;
    }

    state.shape = duct.shape;
    state.service = Object.prototype.hasOwnProperty.call(SERVICES, duct.service)
      ? duct.service
      : "low";
    state.airflow = hasRevitAirflow(duct)
      ? String(Number(Number(duct.flowCfm).toFixed(1)))
      : "";
    setCheckedSize(state, ductSize(duct));
    state.status = hasRevitAirflow(duct)
      ? null
      : {
          status: "warning",
          message: "Revit reports no airflow for this duct. Enter an airflow to see sizes."
        };
  }

  // Handles the reply to both bridge requests. Only a new selection reloads the
  // inputs; an applied, failed, or canceled request leaves what the user typed.
  function applyBridgeResult(state, result) {
    const action = state.pendingAction;
    state.pendingAction = null;
    if (!result) {
      return;
    }

    state.status = { status: result.status || "idle", message: result.message || "" };
    if (!result.duct) {
      return;
    }

    if (action === "apply") {
      state.duct = result.duct;
      return;
    }

    loadDuctIntoState(state, result.duct);
    if (!state.status) {
      state.status = { status: result.status || "idle", message: result.message || "" };
    }
  }

  // ── Derived values ───────────────────────────────────────────────
  function activeLimits(state) {
    return state.limits[state.service];
  }

  function positiveOrNull(rawValue) {
    const parsed = parseOptionalPositive(rawValue);
    return parsed.provided && parsed.valid ? parsed.value : null;
  }

  function readLimits(state) {
    const limits = activeLimits(state);
    const velocity = positiveOrNull(limits.velocity);
    const friction = positiveOrNull(limits.friction);
    return velocity === null || friction === null ? null : { velocity, friction };
  }

  function areLimitsChanged(state) {
    const limits = activeLimits(state);
    const standard = SERVICES[state.service];
    return Number(limits.velocity) !== standard.velocity ||
      Number(limits.friction) !== standard.friction;
  }

  // The limit with the higher use governs; a duct passes only if both do.
  function measureLimitUse(result, limits) {
    const velocity = result.velocity / limits.velocity;
    const friction = result.pressureDrop / limits.friction;
    return {
      velocity,
      friction,
      highest: Math.max(velocity, friction),
      governs: velocity > friction ? "velocity" : "friction"
    };
  }

  function isOverLimit(use) {
    return use > 1 + LIMIT_TOLERANCE;
  }

  function buildGrid(state) {
    const airflow = parseOptionalPositive(state.airflow);
    if (!airflow.provided) {
      return { status: "idle", message: "Enter an airflow to see the sizes that work." };
    }
    if (!airflow.valid) {
      return { status: "error", message: "Airflow must be greater than zero." };
    }

    const limits = readLimits(state);
    if (!limits) {
      return { status: "error", message: "Enter a maximum velocity and a maximum friction greater than zero." };
    }
    const maxSize = positiveOrNull(state.settings.maxSize);
    if (maxSize === null) {
      return { status: "error", message: "Under Size limits, enter a largest size greater than zero." };
    }

    // The generators filter by one metric only, so ask for every size and
    // filter by both limits here.
    let grid;
    if (state.shape === "round") {
      grid = generateRoundSolutionGrid(airflow.value, "velocity", maxSize, 0, Infinity);
    } else {
      const maxAspect = parseOptionalAspectRatio(state.settings.maxAspect);
      if (!maxAspect.provided || !maxAspect.valid) {
        return { status: "error", message: "Under Size limits, enter an aspect ratio of 1 or greater." };
      }
      grid = generateRectangularSolutionGrid(airflow.value, "velocity", maxAspect.value, maxSize, 0, Infinity);
    }

    const options = (grid.rows || grid.cells).map(function (option) {
      const use = measureLimitUse(option, limits);
      return Object.assign({ use, isOver: isOverLimit(use.highest) }, option);
    });
    // At low airflow even the smallest duct can fall below the usual cutoff.
    // Lowering the cutoff to the best passing size keeps that answer visible.
    const bestPassing = options.reduce(function (best, option) {
      return option.isOver ? best : Math.max(best, option.use.highest);
    }, 0);
    const leastUse = bestPassing > 0 ? Math.min(LEAST_USE_SHOWN, bestPassing) : LEAST_USE_SHOWN;
    const shown = options.filter(function (option) {
      return option.use.highest >= leastUse && option.use.highest <= MOST_USE_SHOWN;
    });

    if (!shown.length) {
      return {
        status: "empty",
        message: `No ${state.shape} sizes up to ${formatInches(maxSize)} in carry ${formatAirflow(airflow.value)} CFM within these limits. Try a larger size under Size limits.`
      };
    }
    return Object.assign(
      { status: "ready", passingCount: shown.filter((option) => !option.isOver).length },
      state.shape === "round" ? { rows: shown } : rectangularGridFrom(shown)
    );
  }

  function rectangularGridFrom(cells) {
    const sortedUnique = (values) => [...new Set(values)].sort((a, b) => a - b);
    return {
      cells,
      widths: sortedUnique(cells.map((cell) => cell.widthIn)),
      heights: sortedUnique(cells.map((cell) => cell.heightIn))
    };
  }

  function readCheckedSize(state) {
    const keys = state.shape === "round" ? ["diameter"] : ["width", "height"];
    const values = keys.map((key) => parseOptionalPositive(state.size[key]));

    if (values.some((value) => !value.valid)) {
      return { size: null, message: "Duct dimensions must be greater than zero." };
    }
    if (values.some((value) => !value.provided)) {
      return {
        size: null,
        message: state.shape === "round"
          ? "Click a size in the table, or type a diameter."
          : "Click a size in the table, or type a width and height."
      };
    }

    return {
      size: state.shape === "round"
        ? { shape: "round", diameterIn: values[0].value }
        : { shape: "rectangular", widthIn: values[0].value, heightIn: values[1].value },
      message: ""
    };
  }

  function geometryForSize(size) {
    const hydraulicDiameterIn = size.shape === "round"
      ? size.diameterIn
      : hydraulicDiameterRectangularIn(size.widthIn, size.heightIn);
    return {
      areaSqFt: size.shape === "round"
        ? roundAreaSqFt(size.diameterIn)
        : rectangularAreaSqFt(size.widthIn, size.heightIn),
      hydraulicDiameterIn,
      hydraulicDiameterM: hydraulicDiameterIn * IN_TO_M
    };
  }

  // Airflow this size carries at one limit, independent of the entered airflow.
  function capacityAtLimit(geometry, metric, limit) {
    const result = metric === "velocity"
      ? computeFromVelocity(limit, geometry, "")
      : computeFromPressureDrop(limit, geometry);
    return result.error ? null : result.flowRate;
  }

  // The most airflow that meets both limits, and which limit it reaches first.
  function capacityWithinLimits(geometry, limits) {
    const byVelocity = capacityAtLimit(geometry, "velocity", limits.velocity);
    const byFriction = capacityAtLimit(geometry, "pressure_drop", limits.friction);
    if (byFriction === null || byVelocity < byFriction) {
      return { airflow: byVelocity, governs: "velocity" };
    }
    return { airflow: byFriction, governs: "friction" };
  }

  function evaluateSize(state, size) {
    const geometry = geometryForSize(size);
    const airflow = positiveOrNull(state.airflow);
    const limits = readLimits(state);
    const result = airflow === null ? null : computeFromFlowRate(airflow, geometry);
    return {
      size,
      geometry,
      result,
      use: result && limits ? measureLimitUse(result, limits) : null,
      capacity: limits ? capacityWithinLimits(geometry, limits) : null
    };
  }

  function describeDeviations(evaluation, limits) {
    const deviations = [];
    if (evaluation.use && isOverLimit(evaluation.use.velocity)) {
      deviations.push(`Velocity ${formatWhole(evaluation.result.velocity)} fpm is over the ${formatWhole(limits.velocity)} fpm limit.`);
    }
    if (evaluation.use && isOverLimit(evaluation.use.friction)) {
      deviations.push(`Friction ${formatPressure(evaluation.result.pressureDrop)} is over the ${formatLimit(limits.friction)} limit.`);
    }
    if (deviations.length) {
      deviations.push("Review deviations with the VA.");
    }
    return deviations;
  }

  function buildCheck(state) {
    const checked = readCheckedSize(state);
    const check = {
      message: checked.message,
      selected: checked.size ? evaluateSize(state, checked.size) : null,
      current: state.duct ? evaluateSize(state, ductSize(state.duct)) : null,
      isCurrent: isSameDuctSize(checked.size, state.duct),
      warnings: []
    };

    if (!check.selected) {
      return check;
    }

    check.warnings.push(...describeDeviations(check.selected, readLimits(state)));

    const maxAspect = parseOptionalAspectRatio(state.settings.maxAspect);
    if (checked.size.shape === "rectangular" && maxAspect.provided && maxAspect.valid) {
      const aspect = rectangularAspectRatio(checked.size.widthIn, checked.size.heightIn);
      if (aspect > maxAspect.value + 1e-9) {
        check.warnings.push(
          `Aspect ratio ${formatInches(aspect)}:1 is over your ${formatInches(maxAspect.value)}:1 limit.`
        );
      }
    }
    if (check.selected.result && check.selected.result.flowRegime === "transitional") {
      check.warnings.push("Airflow is between laminar and turbulent, so friction is less certain.");
    }
    return check;
  }

  function isShapeChange(state) {
    return Boolean(state.duct && state.shape !== state.duct.shape);
  }

  // Revit sets a duct's shape through its type, so a shape change needs a type.
  // A project with only one type for the shape leaves nothing to ask.
  function getDuctTypeChoice(state) {
    const options = ((state.duct && state.duct.ductTypes) || [])
      .filter((type) => type.shape === state.shape);
    const chosen = options.length === 1
      ? options[0]
      : options.find((type) => String(type.id) === state.ductTypeIds[state.shape]);
    return { options, chosen: chosen || null };
  }

  // Returns why Apply is unavailable, or the payload script.py expects.
  function getApplyState(state) {
    const blocked = (reason) => ({ enabled: false, reason, payload: null });
    const duct = state.duct;

    if (state.pendingAction) {
      return blocked("Waiting for Revit\u2026");
    }
    if (!duct) {
      return blocked("Select a Revit duct to apply a size.");
    }

    const typeChoice = isShapeChange(state) ? getDuctTypeChoice(state) : null;
    if (typeChoice && !typeChoice.options.length) {
      return blocked(`This project has no ${state.shape} duct types.`);
    }

    const size = readCheckedSize(state).size;
    if (!size) {
      return blocked("Choose a size to apply.");
    }
    if (typeChoice) {
      return typeChoice.chosen
        ? {
            enabled: true,
            reason: "",
            payload: Object.assign(
              { elementId: duct.elementId, ductTypeId: typeChoice.chosen.id },
              size
            )
          }
        : blocked(`Choose a ${state.shape} duct type.`);
    }

    const writeState = duct.writeState || {};
    const locked = Object.keys(writeState).filter((key) => writeState[key] !== "writable");
    if (locked.length) {
      return blocked(`Revit won't allow changes to this duct's ${locked.join(" or ")}.`);
    }
    if (isSameDuctSize(size, duct)) {
      return blocked("This is the duct's current size.");
    }

    return {
      enabled: true,
      reason: "",
      payload: Object.assign({ elementId: duct.elementId }, size)
    };
  }

  // Exports only the sizes that meet both limits.
  function buildCsv(grid, metric) {
    const lines = [];
    if (grid.rows) {
      lines.push("Diameter (in),Area (ft2),Velocity (fpm),Pressure Drop (in.wc/100'),Reynolds,Friction Factor");
      grid.rows.filter((row) => !row.isOver).forEach(function (row) {
        lines.push([
          row.diameterIn,
          row.areaSqFt.toFixed(4),
          row.velocity.toFixed(1),
          row.pressureDrop.toFixed(4),
          Math.round(row.reynolds),
          row.frictionFactor.toFixed(4)
        ].join(","));
      });
      return lines.join("\n");
    }

    const isVelocity = metric === "velocity";
    const unit = isVelocity ? "fpm" : "in.wc/100'";
    const passing = rectangularGridFrom(grid.cells.filter((cell) => !cell.isOver));
    const cellMap = mapCells(passing.cells);
    lines.push("Height (in)," + passing.widths.map((width) => `W=${width} (${unit})`).join(","));
    passing.heights.forEach(function (height) {
      lines.push([height].concat(passing.widths.map(function (width) {
        const cell = cellMap.get(width + "," + height);
        if (!cell) {
          return "";
        }
        return isVelocity ? cell.velocity.toFixed(1) : cell.pressureDrop.toFixed(4);
      })).join(","));
    });
    return lines.join("\n");
  }

  function mapCells(cells) {
    return new Map(cells.map((cell) => [cell.widthIn + "," + cell.heightIn, cell]));
  }

  // ── Page ─────────────────────────────────────────────────────────
  const GRID_DELAY_MS = 150;

  let state = createState(null);
  let page = null;

  function byId(id) {
    return document.getElementById(id);
  }

  function makeElement(tagName, className, text) {
    const element = document.createElement(tagName);
    if (className) {
      element.className = className;
    }
    if (text !== undefined) {
      element.textContent = text;
    }
    return element;
  }

  function readSavedSettings() {
    try {
      return JSON.parse(globalScope.localStorage.getItem(SETTINGS_KEY));
    } catch (error) {
      return null; // Storage can be unavailable; defaults still work.
    }
  }

  function saveSettings() {
    try {
      globalScope.localStorage.setItem(
        SETTINGS_KEY,
        JSON.stringify(mergeSettings(state.settings))
      );
    } catch (error) {
      // Remembering settings is a convenience, so a failure is not reported.
    }
  }

  // Maps each text field to the state value it edits.
  const FIELDS = {
    airflow: { read: () => state.airflow, write: (value) => { state.airflow = value; } },
    "max-velocity": limitField("velocity"),
    "max-friction": limitField("friction"),
    "max-size": settingField("maxSize"),
    "max-aspect": settingField("maxAspect"),
    diameter: sizeField("diameter"),
    width: sizeField("width"),
    height: sizeField("height")
  };

  function limitField(key) {
    return {
      isRequired: true,
      read: () => activeLimits(state)[key],
      write: (value) => { activeLimits(state)[key] = value; }
    };
  }

  function settingField(key) {
    return {
      isSetting: true,
      isRequired: true,
      read: () => state.settings[key],
      write: (value) => { state.settings[key] = value; }
    };
  }

  function sizeField(key) {
    return {
      read: () => state.size[key],
      write: (value) => { state.size[key] = value; }
    };
  }

  function isFieldInvalid(id) {
    const field = FIELDS[id];
    const parsed = id === "max-aspect"
      ? parseOptionalAspectRatio(field.read())
      : parseOptionalPositive(field.read());
    return !parsed.valid || Boolean(field.isRequired && !parsed.provided);
  }

  function renderInputs() {
    const settings = state.settings;

    Object.keys(FIELDS).forEach(function (id) {
      const input = byId(id);
      const value = FIELDS[id].read();
      if (input.value !== value) {
        input.value = value;
      }
      input.setAttribute("aria-invalid", String(isFieldInvalid(id)));
    });

    document.querySelectorAll('input[name="shape"]').forEach(function (input) {
      input.checked = input.value === state.shape;
    });
    document.querySelectorAll('input[name="metric"]').forEach(function (input) {
      input.checked = input.value === settings.metric;
    });
    document.querySelectorAll("[data-shape]").forEach(function (element) {
      element.hidden = element.dataset.shape !== state.shape;
    });

    byId("service").value = state.service;
    byId("service-note").textContent = describeService();
    byId("limits-changed").hidden = !areLimitsChanged(state);
    byId("limits-standard").hidden = areLimitsChanged(state);

    const summary = [`Up to ${settings.maxSize || "?"} in`];
    if (state.shape === "rectangular") {
      summary.push(`${settings.maxAspect || "?"}:1`);
    }
    byId("limits-summary").textContent = summary.join(" \u00b7 ");
  }

  // Explains the suggestion while it applies, and recalls it once overridden.
  function describeService() {
    const duct = state.duct;
    const service = SERVICES[state.service];
    if (!duct || !duct.serviceReason) {
      return service.use;
    }
    if (!SERVICES[duct.service]) {
      return `${duct.serviceReason} ${service.use}`;
    }
    return duct.service === state.service
      ? `Suggested: ${duct.serviceReason}`
      : `${service.use} Revit suggested ${SERVICES[duct.service].label.toLowerCase()}: ${duct.serviceReason}`;
  }

  function renderDuct() {
    const duct = state.duct;
    const facts = byId("duct-facts");
    facts.textContent = "";

    if (!duct) {
      facts.appendChild(makeElement("span", "duct-empty", "No duct selected"));
    } else {
      facts.appendChild(makeElement("strong", "", formatSize(ductSize(duct))));
      const details = [
        hasRevitAirflow(duct) ? formatAirflow(duct.flowCfm) + " CFM" : "No airflow",
        duct.systemName,
        "ID " + duct.elementId
      ];
      details.filter(Boolean).forEach(function (detail) {
        facts.appendChild(makeElement("span", "", detail));
      });
    }

    const button = byId("select-duct");
    button.textContent = duct ? "Select another duct" : "Select duct";
    button.disabled = Boolean(state.pendingAction);
  }

  // ── Size table ───────────────────────────────────────────────────
  function tagSizeCell(cell, size, label) {
    cell.classList.add("size-cell");
    cell.setAttribute("role", "gridcell");
    cell.setAttribute("aria-label", label);
    cell.tabIndex = -1;
    cell.ductSize = size;
  }

  // Shades passing sizes by limit use, so the darkest are the smallest that pass.
  function paintLimitUse(cell, option) {
    if (option.isOver) {
      cell.classList.add("is-over");
      return;
    }
    const heat = heatColor(option.use.highest, 1);
    if (heat) {
      cell.style.background = heat.bg;
      cell.style.color = heat.text;
    }
  }

  function buildRoundTable(grid) {
    const table = makeElement("table", "size-table size-table--round");
    const headRow = table.createTHead().insertRow();
    ["Diameter (in)", "Friction (in. w.c./100 ft)", "Velocity (fpm)", "Area (ft\u00b2)"].forEach(function (text) {
      const header = makeElement("th", "", text);
      header.scope = "col";
      headRow.appendChild(header);
    });

    const body = table.createTBody();
    grid.rows.forEach(function (row) {
      const tableRow = body.insertRow();
      const sizeCell = tableRow.insertCell();
      const friction = tableRow.insertCell();
      const velocity = tableRow.insertCell();
      const area = tableRow.insertCell();
      sizeCell.textContent = row.diameterIn;
      friction.textContent = formatCellPressure(row.pressureDrop);
      velocity.textContent = formatWhole(row.velocity);
      area.textContent = formatValue(row.areaSqFt, { maximumFractionDigits: 2, minimumFractionDigits: 2 });
      // Marking the governing value shows which limit the size reaches first.
      paintLimitUse(row.use.governs === "velocity" ? velocity : friction, row);
      tableRow.classList.toggle("is-over-row", row.isOver);
      tagSizeCell(
        sizeCell,
        { shape: "round", diameterIn: row.diameterIn },
        `${row.diameterIn} inch round, friction ${friction.textContent}, velocity ${velocity.textContent}${row.isOver ? ", over limit" : ""}`
      );
    });
    return table;
  }

  function buildRectangularTable(grid, metric) {
    const table = makeElement("table", "size-table size-table--rectangular");
    const headRow = table.createTHead().insertRow();
    const corner = makeElement("th", "corner", "H \u2193  W \u2192");
    corner.setAttribute("aria-label", "Height down, width across, in inches");
    headRow.appendChild(corner);
    grid.widths.forEach(function (width) {
      const header = makeElement("th", "", width);
      header.scope = "col";
      headRow.appendChild(header);
    });

    const cellMap = mapCells(grid.cells);
    const body = table.createTBody();
    grid.heights.forEach(function (height) {
      const tableRow = body.insertRow();
      const header = makeElement("th", "", height);
      header.scope = "row";
      tableRow.appendChild(header);

      grid.widths.forEach(function (width) {
        const tableCell = tableRow.insertCell();
        const cell = cellMap.get(width + "," + height);
        if (!cell) {
          return;
        }
        const value = metric === "velocity" ? cell.velocity : cell.pressureDrop;
        tableCell.textContent = metric === "velocity"
          ? formatWhole(value)
          : formatCellPressure(value);
        paintLimitUse(tableCell, cell);
        tagSizeCell(
          tableCell,
          { shape: "rectangular", widthIn: width, heightIn: height },
          `${width} by ${height} inches, ${METRICS[metric].label.toLowerCase()} ${tableCell.textContent}${cell.isOver ? ", over limit" : ""}`
        );
      });
    });
    return table;
  }

  function sizeCells() {
    return Array.from(byId("size-table").querySelectorAll(".size-cell"));
  }

  // Scrolls only the table pane, allowing for its sticky headers.
  function revealCell(cell, center) {
    const pane = byId("size-table");
    const headerCell = pane.querySelector("thead th");
    const isRound = cell.ductSize.shape === "round";
    const stickyTop = headerCell.offsetHeight;
    const stickyLeft = isRound ? 0 : headerCell.offsetWidth;
    const paneBox = pane.getBoundingClientRect();
    const cellBox = cell.getBoundingClientRect();
    const top = cellBox.top - paneBox.top - stickyTop;
    const left = cellBox.left - paneBox.left - stickyLeft;
    const roomY = pane.clientHeight - stickyTop - cellBox.height;
    const roomX = pane.clientWidth - stickyLeft - cellBox.width;

    if (top < 0 || top > roomY) {
      pane.scrollTop += center ? top - roomY / 2 : (top < 0 ? top : top - roomY);
    }
    if (left < 0 || left > roomX) {
      pane.scrollLeft += center ? left - roomX / 2 : (left < 0 ? left : left - roomX);
    }
  }

  // Finds a practical starting point: the passing sizes nearest the limits, then
  // the closest to square. If nothing passes, it is the size least over.
  function findSuggestedCell(cells, grid) {
    const options = grid.rows || grid.cells;
    const passing = options.filter((option) => !option.isOver);
    const candidates = passing.length ? passing : options;
    const miss = (option) => Math.abs(1 - option.use.highest);
    const aspect = (option) => grid.rows ? 1 : rectangularAspectRatio(option.widthIn, option.heightIn);
    const closest = Math.min(...candidates.map(miss));
    const best = candidates
      .filter((option) => miss(option) <= closest + 0.05)
      .sort((a, b) => aspect(a) - aspect(b))[0];
    return cells.find(function (cell) {
      return grid.rows
        ? cell.ductSize.diameterIn === best.diameterIn
        : cell.ductSize.widthIn === best.widthIn && cell.ductSize.heightIn === best.heightIn;
    });
  }

  function renderGrid() {
    const metric = state.settings.metric;
    const gridKey = JSON.stringify([
      state.shape, state.airflow, metric, activeLimits(state),
      state.settings.maxSize, state.settings.maxAspect
    ]);
    if (page.gridKey === gridKey) {
      renderSelection(false);
      return;
    }

    const grid = buildGrid(state);
    const isReady = grid.status === "ready";
    const pane = byId("size-table");
    page.gridKey = gridKey;
    page.grid = isReady ? grid : null;
    page.gridMetric = metric;

    pane.textContent = "";
    pane.scrollTop = 0;
    pane.scrollLeft = 0;
    byId("export-csv").disabled = !isReady || !grid.passingCount;
    byId("legend").hidden = !isReady;
    byId("legend-over").hidden = !isReady ||
      (grid.rows || grid.cells).length === grid.passingCount;
    byId("grid-title").textContent = isReady
      ? `Sizes for ${formatAirflow(positiveOrNull(state.airflow))} CFM`
      : "Sizes";

    if (!isReady) {
      byId("grid-subtitle").textContent = "";
      const message = makeElement("p", "empty-message", grid.message);
      message.classList.toggle("is-error", grid.status === "error");
      pane.appendChild(message);
      return;
    }

    const count = grid.passingCount;
    byId("grid-subtitle").textContent =
      (count ? `${count} ${count === 1 ? "meets" : "meet"} both limits` : "None meet both limits") +
      " \u00b7 " +
      (state.shape === "round"
        ? "Click a row to choose it"
        : `${METRICS[metric].label}, ${METRICS[metric].unit}`);

    const table = state.shape === "round"
      ? buildRoundTable(grid)
      : buildRectangularTable(grid, metric);
    table.setAttribute("role", "grid");
    table.setAttribute("aria-label", "Duct sizes");
    pane.appendChild(table);

    const cells = sizeCells();
    const suggested = findSuggestedCell(cells, grid);
    suggested.tabIndex = 0;
    revealCell(suggested, true);
    renderSelection(true);
  }

  function renderSelection(center) {
    const selectedSize = readCheckedSize(state).size;
    const cells = sizeCells();
    let selectedCell = null;
    let hasCurrent = false;

    cells.forEach(function (cell) {
      const isSelected = isSameDuctSize(cell.ductSize, selectedSize);
      const isCurrent = isSameDuctSize(cell.ductSize, state.duct);
      const marked = cell.ductSize.shape === "round" ? cell.parentElement : cell;
      marked.classList.toggle("is-selected", isSelected);
      marked.classList.toggle("is-current", isCurrent);
      cell.setAttribute("aria-selected", String(isSelected));
      hasCurrent = hasCurrent || isCurrent;
      if (isSelected) {
        selectedCell = cell;
      }
    });

    if (selectedCell) {
      cells.forEach((cell) => { cell.tabIndex = cell === selectedCell ? 0 : -1; });
      revealCell(selectedCell, center);
    }

    const isSelectedCurrent = isSameDuctSize(selectedSize, state.duct);
    byId("legend-selected").hidden = !selectedCell;
    byId("legend-selected-text").textContent = isSelectedCurrent
      ? "Selected and current size"
      : "Selected size";
    byId("legend-current").hidden = !state.duct || Boolean(selectedCell && isSelectedCurrent);
    byId("legend-current-text").textContent = hasCurrent
      ? "Current size"
      : "Current size is not in this table";
  }

  // ── Check a size ─────────────────────────────────────────────────
  function addResultRow(body, label, evaluation) {
    const row = body.insertRow();
    const header = makeElement("th", "", "");
    header.scope = "row";
    header.appendChild(makeElement("span", "row-label", label));
    header.appendChild(document.createTextNode(formatSize(evaluation.size)));
    row.appendChild(header);

    const { result, use, capacity } = evaluation;
    addResultCell(row, result ? formatPressure(result.pressureDrop) : "\u2013", use && isOverLimit(use.friction));
    addResultCell(row, result ? formatWhole(result.velocity) : "\u2013", use && isOverLimit(use.velocity));
    const capacityCell = addResultCell(row, capacity ? formatWhole(capacity.airflow) : "\u2013", false);
    if (capacity) {
      capacityCell.appendChild(makeElement("small", "", ` at ${capacity.governs} limit`));
    }
  }

  function addResultCell(row, text, isOver) {
    const cell = row.insertCell();
    if (isOver) {
      cell.className = "is-over";
      cell.appendChild(makeElement("small", "", "over "));
    }
    cell.appendChild(document.createTextNode(text));
    return cell;
  }

  function renderDuctTypes() {
    const choice = getDuctTypeChoice(state);
    const select = byId("duct-type");
    byId("type-row").hidden = !isShapeChange(state) || !choice.options.length;
    byId("type-prompt").textContent = `Change to ${state.shape} using duct type`;

    // Rebuilding only on change keeps an open list from closing.
    const optionsKey = JSON.stringify(choice.options);
    if (page.typeOptionsKey !== optionsKey) {
      page.typeOptionsKey = optionsKey;
      select.textContent = "";
      if (choice.options.length !== 1) {
        select.appendChild(new Option("Choose a type\u2026", ""));
      }
      choice.options.forEach(function (type) {
        select.appendChild(new Option(type.name, String(type.id)));
      });
    }
    select.value = choice.chosen ? String(choice.chosen.id) : "";
  }

  function renderCheck() {
    renderDuctTypes();
    const check = buildCheck(state);
    const apply = getApplyState(state);
    const body = byId("result-rows");
    const note = byId("check-note");
    const limits = readLimits(state);

    body.textContent = "";
    if (check.selected) {
      addResultRow(body, check.isCurrent ? "Current" : "New", check.selected);
    }
    if (check.current && !check.isCurrent) {
      addResultRow(body, "Current", check.current);
    }
    byId("results").hidden = !body.rows.length;
    byId("friction-limit").textContent = limits ? `max ${formatLimit(limits.friction)}` : "";
    byId("velocity-limit").textContent = limits ? `max ${formatWhole(limits.velocity)}` : "";

    note.textContent = check.message || check.warnings.join(" ");
    note.hidden = !note.textContent;
    note.classList.toggle("is-warning", check.warnings.length > 0);

    const selected = check.selected;
    const result = selected && selected.result;
    byId("detail-reynolds").textContent = result
      ? formatValue(result.reynolds, { maximumFractionDigits: 0 })
      : "\u2013";
    byId("detail-friction").textContent = result ? formatFriction(result.frictionFactor) : "\u2013";
    byId("detail-hydraulic").textContent = selected
      ? formatDimension(selected.geometry.hydraulicDiameterIn)
      : "\u2013";
    byId("detail-area").textContent = selected ? formatArea(selected.geometry.areaSqFt) : "\u2013";

    byId("apply-size").disabled = !apply.enabled;
    byId("apply-reason").textContent = apply.enabled
      ? `${formatSize(ductSize(state.duct))} \u2192 ${formatSize(selected.size)}`
      : apply.reason;
  }

  function renderStatus() {
    const element = byId("status");
    const status = state.status || { status: "idle", message: "" };
    element.textContent = status.message || "Ready";
    element.dataset.status = status.message ? status.status : "idle";
  }

  function render() {
    if (!page) {
      return;
    }
    globalScope.clearTimeout(page.gridTimer);
    renderInputs();
    renderDuct();
    renderCheck();
    renderStatus();
    renderGrid();
  }

  // While typing, everything but the table updates at once.
  function renderWhileTyping() {
    globalScope.clearTimeout(page.gridTimer);
    renderInputs();
    renderCheck();
    renderStatus();
    page.gridTimer = globalScope.setTimeout(renderGrid, GRID_DELAY_MS);
  }

  // ── User actions ─────────────────────────────────────────────────
  // An old result should not linger beside newer inputs.
  function clearFinishedStatus() {
    if (!state.pendingAction) {
      state.status = null;
    }
  }

  function chooseCell(cell) {
    setCheckedSize(state, cell.ductSize);
    clearFinishedStatus();
    render();
    cell.focus({ preventScroll: true });
  }

  function handleTableClick(event) {
    const row = event.target.closest("tbody tr");
    const cell = event.target.closest(".size-cell") ||
      (state.shape === "round" && row ? row.querySelector(".size-cell") : null);
    if (cell) {
      chooseCell(cell);
    }
  }

  // Arrow keys move between sizes, so Tab can leave the table in one press.
  function handleTableKey(event) {
    const cell = event.target.closest(".size-cell");
    if (!cell) {
      return;
    }
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      chooseCell(cell);
      return;
    }

    const step = {
      ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1]
    }[event.key];
    if (!step) {
      return;
    }
    event.preventDefault();

    const rows = Array.from(cell.closest("tbody").rows);
    let rowIndex = rows.indexOf(cell.parentElement) + step[0];
    let columnIndex = cell.cellIndex + step[1];
    while (rows[rowIndex] && rows[rowIndex].cells[columnIndex]) {
      const next = rows[rowIndex].cells[columnIndex];
      if (next.classList.contains("size-cell")) {
        cell.tabIndex = -1;
        next.tabIndex = 0;
        next.focus({ preventScroll: true });
        revealCell(next, false);
        return;
      }
      rowIndex += step[0];
      columnIndex += step[1];
    }
  }

  function exportCsv() {
    if (!page.grid) {
      return;
    }
    const blob = new Blob([buildCsv(page.grid, page.gridMetric)], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "ductulator.csv";
    link.click();
    URL.revokeObjectURL(url);
  }

  function postRevitMessage(message) {
    const webview = globalScope.chrome && globalScope.chrome.webview;
    if (!webview || typeof webview.postMessage !== "function") {
      return false;
    }
    webview.postMessage(JSON.stringify(message));
    return true;
  }

  function sendToRevit(action, busyMessage, message) {
    if (postRevitMessage(message)) {
      state.pendingAction = action;
      state.status = { status: "busy", message: busyMessage };
    } else {
      state.status = { status: "error", message: "Revit isn't connected. Open this tool from the FFE tab in Revit." };
    }
    render();
  }

  function requestDuctSelection() {
    sendToRevit("select", "Pick one rigid duct in Revit, or press Esc to cancel.", { type: "selectDuct" });
  }

  function applyCheckedSize() {
    const apply = getApplyState(state);
    if (apply.enabled) {
      sendToRevit("apply", "Applying the new size in Revit\u2026", {
        type: "applyDuctSize",
        payload: apply.payload
      });
    }
  }

  function initPage() {
    page = { grid: null, gridMetric: null, gridKey: null, gridTimer: null, typeOptionsKey: null };
    state.settings = mergeSettings(readSavedSettings());
    Object.keys(SERVICES).forEach(function (service) {
      byId("service").appendChild(new Option(SERVICES[service].label, service));
    });

    Object.keys(FIELDS).forEach(function (id) {
      byId(id).addEventListener("input", function (event) {
        FIELDS[id].write(event.target.value);
        clearFinishedStatus();
        if (FIELDS[id].isSetting) {
          saveSettings();
        }
        renderWhileTyping();
      });
    });

    document.querySelectorAll('input[name="shape"]').forEach(function (input) {
      input.addEventListener("change", function () {
        state.shape = input.value;
        clearFinishedStatus();
        render();
      });
    });
    document.querySelectorAll('input[name="metric"]').forEach(function (input) {
      input.addEventListener("change", function () {
        state.settings.metric = input.value;
        saveSettings();
        render();
      });
    });

    document.querySelectorAll("form").forEach(function (form) {
      form.addEventListener("submit", (event) => event.preventDefault());
    });
    byId("duct-type").addEventListener("change", function (event) {
      state.ductTypeIds[state.shape] = event.target.value;
      clearFinishedStatus();
      render();
    });
    byId("service").addEventListener("change", function (event) {
      state.service = event.target.value;
      clearFinishedStatus();
      render();
    });
    byId("restore-limits").addEventListener("click", function () {
      state.limits[state.service] = vaLimits()[state.service];
      render();
      byId("max-velocity").focus();
    });
    byId("reset-sizes").addEventListener("click", function () {
      const defaults = defaultSettings();
      state.settings.maxSize = defaults.maxSize;
      state.settings.maxAspect = defaults.maxAspect;
      saveSettings();
      render();
    });
    byId("size-table").addEventListener("click", handleTableClick);
    byId("size-table").addEventListener("keydown", handleTableKey);
    // Opening Details or resizing the window shrinks the table pane.
    new ResizeObserver(function () {
      const selected = byId("size-table").querySelector('.size-cell[aria-selected="true"]');
      if (selected) {
        revealCell(selected, false);
      }
    }).observe(byId("size-table"));
    byId("export-csv").addEventListener("click", exportCsv);
    byId("select-duct").addEventListener("click", requestDuctSelection);
    byId("apply-size").addEventListener("click", applyCheckedSize);

    render();
    postRevitMessage({ type: "appReady" });
  }

  // ── Calls from script.py ─────────────────────────────────────────
  if (globalScope) {
    globalScope.ffeRevit = {
      loadDuct: function (duct) {
        loadDuctIntoState(state, duct);
        render();
      },
      setStatus: function (status) {
        // script.py reports progress as a warning; show it as work in progress.
        const isProgress = state.pendingAction && status.status === "warning";
        state.status = isProgress ? Object.assign({}, status, { status: "busy" }) : status;
        render();
      },
      handleResizeResult: function (result) {
        applyBridgeResult(state, result);
        render();
      }
    };
  }

  if (typeof module !== "undefined" && module.exports) {
    module.exports = {
      buildGeometry,
      computeFromFlowRate,
      computeFromPressureDrop,
      computeFromVelocity,
      frictionFactor,
      generateRectangularSolutionGrid,
      generateRoundSolutionGrid,
      hydraulicDiameterRectangularIn,
      pressureDropFromVelocityMps,
      reynoldsNumber,
      solve,
      solveVelocityFromPressureDrop,
      SERVICES,
      applyBridgeResult,
      areLimitsChanged,
      buildCheck,
      buildCsv,
      buildGrid,
      createState,
      getApplyState,
      loadDuctIntoState,
      mergeSettings
    };
  }

  if (globalScope && typeof globalScope.addEventListener === "function") {
    globalScope.addEventListener("DOMContentLoaded", initPage);
  }
})(typeof window !== "undefined" ? window : globalThis);
