function fitBounds(saved, workAreas) {
  const bounds = saved || { width: 1360, height: 900 };
  let area = workAreas[0];
  let overlap = 0;
  for (const candidate of workAreas) {
    const intersection = Math.max(0, Math.min(bounds.x + bounds.width, candidate.x + candidate.width) -
      Math.max(bounds.x, candidate.x)) *
      Math.max(0, Math.min(bounds.y + bounds.height, candidate.y + candidate.height) -
      Math.max(bounds.y, candidate.y));
    if (intersection > overlap) {
      area = candidate;
      overlap = intersection;
    }
  }
  const width = Math.min(Math.max(800, bounds.width), area.width);
  const height = Math.min(Math.max(600, bounds.height), area.height);
  return {
    x: Math.round(overlap ? Math.max(area.x, Math.min(bounds.x, area.x + area.width - width)) :
      area.x + (area.width - width) / 2),
    y: Math.round(overlap ? Math.max(area.y, Math.min(bounds.y, area.y + area.height - height)) :
      area.y + (area.height - height) / 2),
    width: Math.round(width), height: Math.round(height),
  };
}

module.exports = { fitBounds };
