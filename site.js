const defaultColor = "#00F8ED";
const defaultBadgeColor = "#DDB36E";
const defaultTextColor = "#F7EDDB";
const textColorOverrides = {
  "#000": "#8393ad",
  "#000000": "#8393ad",
  "#fff": "#f7eddb",
  "#ffffff": "#f7eddb",
};
const segmentCount = 10;
const animationDuration = 1100;

const amountFormat = new Intl.NumberFormat("ru-RU", {
  style: "currency",
  currency: "RUB",
  minimumFractionDigits: 0,
  maximumFractionDigits: 2,
});
const countFormat = new Intl.NumberFormat("ru-RU");
const percentFormat = new Intl.NumberFormat("ru-RU", {
  style: "percent",
  maximumFractionDigits: 0,
});

const element = (id) => document.getElementById(id);

function readHexColor(value, fallback) {
  const color = typeof value === "string" ? value.trim() : "";
  return /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(color) ? color : fallback;
}

function readTextColor(value, fallback) {
  const color = readHexColor(value, fallback);
  return textColorOverrides[color.toLowerCase()] ?? color;
}

function luminance(color) {
  const hex = color.length === 4
    ? [...color.slice(1)].map((digit) => digit.repeat(2)).join("")
    : color.slice(1);
  const [red, green, blue] = hex.match(/../g).map((pair) => {
    const channel = Number.parseInt(pair, 16) / 255;
    return channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
}

function badgeTextColor(background) {
  const base = luminance(background) + 0.05;
  const inks = ["#192437", "#f7eddb", "#010309", "#fffef8"];
  return inks.find((ink) => {
    const tone = luminance(ink) + 0.05;
    return Math.max(base, tone) / Math.min(base, tone) >= 4.5;
  }) ?? inks[0];
}

function displayCollection(data) {
  const heading = data.title.trim();
  const period = [data.month, data.year].filter(Boolean).join(" ");
  const collectedColor = readTextColor(data.collectedColor, defaultColor);
  const progressBadgeColor = readHexColor(data.progressBadgeColor, defaultBadgeColor);
  const progressColor = readHexColor(data.progressColor, defaultColor);
  const textColor = readTextColor(data.textColor, defaultTextColor);

  document.title = heading;
  element("collection-title").textContent = heading;
  element("collection-period").textContent = period;
  element("collection-period").hidden = !period;

  element("collected-label").textContent = data.collectedLabel;
  element("goal-label").textContent = data.goalLabel;
  element("goal-value").textContent = amountFormat.format(data.goal);
  const remainingLabel = typeof data.remainingLabel === "string" && data.remainingLabel.trim()
    ? data.remainingLabel
    : "Осталось собрать";
  const remaining = Number.isFinite(data.remaining) ? data.remaining : Math.max(0, data.goal - data.collected);
  element("remaining-label").textContent = remainingLabel;
  element("remaining-value").textContent = amountFormat.format(remaining);
  element("participants-label").textContent = data.participantsLabel;

  const theme = document.documentElement.style;
  theme.setProperty("--collected-color", collectedColor);
  theme.setProperty("--progress-badge-color", progressBadgeColor);
  theme.setProperty("--progress-label-ink", badgeTextColor(progressBadgeColor));
  theme.setProperty("--progress-color", progressColor);
  theme.setProperty("--text-color", textColor);

  const wholeRubles = Number.isInteger(data.collected);
  const collectedValue = element("collected-value");
  const participantsValue = element("participants-value");
  const progress = element("collection-progress");
  const progressLabel = element("progress-label");
  const track = element("progress-track");
  const segments = Array.from({ length: segmentCount }, () => {
    const segment = document.createElement("span");
    segment.className = "progress-segment";
    segment.setAttribute("aria-hidden", "true");
    return segment;
  });

  track.replaceChildren(...segments);

  const hasGoal = data.goal > 0;
  const ratio = hasGoal ? data.collected / data.goal : 0;
  progress.hidden = !hasGoal;
  if (hasGoal) {
    progress.setAttribute("aria-valuenow", String(Math.min(ratio, 1) * 100));
    progress.setAttribute("aria-valuetext", percentFormat.format(ratio));
  }

  function renderFigures(fraction) {
    const collected = data.collected * fraction;
    collectedValue.textContent = amountFormat.format(wholeRubles ? Math.round(collected) : collected);
    participantsValue.textContent = countFormat.format(Math.round(data.participants * fraction));

    if (!hasGoal) {
      return;
    }

    const currentRatio = ratio * fraction;
    const filled = Math.min(currentRatio, 1);
    progress.style.setProperty("--progress", `${filled * 100}%`);
    progressLabel.textContent = percentFormat.format(currentRatio);
    segments.forEach((segment, index) => {
      const fill = Math.max(0, Math.min(1, filled * segmentCount - index));
      segment.style.setProperty("--segment-fill", String(fill));
    });
  }

  const reducedMotion = window.matchMedia("(prefers-reduced-motion: reduce)");
  let animationFrame;

  function playAnimation() {
    if (animationFrame !== undefined) {
      cancelAnimationFrame(animationFrame);
    }
    if (reducedMotion.matches) {
      renderFigures(1);
      return;
    }

    renderFigures(0);
    let startTime;
    function animate(time) {
      startTime ??= time;
      const elapsed = reducedMotion.matches ? 1 : Math.min(1, (time - startTime) / animationDuration);
      renderFigures(1 - (1 - elapsed) ** 3);
      animationFrame = elapsed < 1 ? requestAnimationFrame(animate) : undefined;
    }
    animationFrame = requestAnimationFrame(animate);
  }

  playAnimation();
  window.addEventListener("pageshow", (event) => {
    if (event.persisted) {
      playAnimation();
    }
  });

  element("collection-details").hidden = false;
  element("collection-status").hidden = true;
}

try {
  const response = await fetch("./data/collection.json", { cache: "no-store" });
  if (!response.ok) {
    throw new Error(`Collection response: ${response.status}`);
  }

  const data = await response.json();
  if (!["collected", "goal", "participants"].every((key) => Number.isFinite(data[key]) && data[key] >= 0)) {
    throw new Error("Invalid collection figures");
  }

  displayCollection(data);
} catch (error) {
  element("collection-status").textContent = "Не удалось загрузить данные сбора. Обновите страницу чуть позже.";
  console.error(error);
}

