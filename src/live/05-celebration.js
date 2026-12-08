  // Match Security's opening celebration and keep the trigger within the signed-in couple.
  function celebrateOpening() {
    const couple = profile(), today = day();
    if (!couple || window.matchMedia?.("(prefers-reduced-motion: reduce)")?.matches) return;
    const birthday = [couple.birthday1, couple.birthday2].some(date => D.sameYearlyDay(date, today));
    const anniversary = D.sameYearlyDay(couple.anniversary, today);
    if (!birthday && !anniversary) return;
    const key = "rci-marriage:opening-celebration";
    try { if (localStorage.getItem(key) === today) return; } catch { /* Storage can be unavailable. */ }
    const canvas = document.createElement("canvas");
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    try { localStorage.setItem(key, today); } catch { /* Still celebrate on this opening. */ }
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.cssText = "position:fixed;inset:0;width:100%;height:100%;pointer-events:none;z-index:1000";
    const scale = Math.min(window.devicePixelRatio || 1, 2);
    const width = window.innerWidth, height = window.innerHeight;
    canvas.width = width * scale; canvas.height = height * scale;
    ctx.scale(scale, scale);
    document.body.appendChild(canvas);

    const colors = ["#D2B07C", "#BD9863", "#072442", "#FFFFFF", "#1E8A52", "#C62828", "#4A90D9"];
    const randomColor = () => colors[Math.floor(Math.random() * colors.length)];
    const bits = anniversary ? Array.from({ length: 160 }, () => ({
      x: width * (.35 + Math.random() * .3), y: height * .35,
      vx: (Math.random() - .5) * 16, vy: -Math.random() * 18 - 6,
      angle: Math.random() * Math.PI, spin: (Math.random() - .5) * .3,
      size: 6 + Math.random() * 6, color: randomColor()
    })) : [];
    const balloons = birthday ? Array.from({ length: 14 }, (_, i) => ({
      x: width * (.07 + (i + Math.random()) * .86 / 14),
      y: height + 24 + Math.random() * height * .45,
      speed: height * (.33 + Math.random() * .15),
      size: Math.min(18 + Math.random() * 9, width / 11), color: randomColor()
    })) : [];

    const start = performance.now(), duration = birthday ? 4400 : 3500;
    let last = start;
    function frame(now) {
      const age = now - start;
      if (age >= duration) { canvas.remove(); return; }
      const step = Math.min(2, (now - last) / 16.67);
      last = now;
      ctx.clearRect(0, 0, width, height);
      ctx.globalAlpha = Math.min(1, (duration - age) / 850);
      for (const bit of bits) {
        bit.vy += .45 * step; bit.x += bit.vx * step; bit.y += bit.vy * step; bit.angle += bit.spin * step;
        ctx.save();
        ctx.translate(bit.x, bit.y);
        ctx.rotate(bit.angle);
        ctx.fillStyle = bit.color;
        ctx.fillRect(-bit.size / 2, -bit.size / 2, bit.size, bit.size * .65);
        ctx.restore();
      }
      for (const balloon of balloons) {
        const x = balloon.x + Math.sin(age / 440 + balloon.x) * 8;
        const y = balloon.y - balloon.speed * age / 1000;
        const r = balloon.size;
        ctx.beginPath();
        ctx.moveTo(x, y + r);
        ctx.quadraticCurveTo(x + 8, y + r + 10, x - 3, y + r + 25);
        ctx.strokeStyle = "#9AA3AE";
        ctx.stroke();
        ctx.beginPath();
        ctx.ellipse(x, y, r * .75, r, 0, 0, Math.PI * 2);
        ctx.fillStyle = balloon.color;
        ctx.fill();
        ctx.beginPath();
        ctx.ellipse(x - r * .22, y - r * .33, r * .1, r * .2, .4, 0, Math.PI * 2);
        ctx.fillStyle = "rgba(255,255,255,.6)";
        ctx.fill();
      }
      requestAnimationFrame(frame);
    }
    requestAnimationFrame(frame);
  }
