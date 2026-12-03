import React, { useEffect, useRef } from "react";

const BUBBLE_PALETTE = [
  { r: 14, g: 165, b: 233 },  // Sky Blue
  { r: 0, g: 168, b: 204 },   // Cyan
  { r: 20, g: 184, b: 166 },  // Teal
  { r: 99, g: 102, b: 241 },  // Indigo
  { r: 56, g: 189, b: 248 },  // Light Azure
];

export const ParticleBackground = () => {
  const canvasRef = useRef(null);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    let bubbles = [];
    let animationFrameId;

    const resize = () => {
      canvas.width = window.innerWidth;
      canvas.height = window.innerHeight;
      initBubbles();
    };

    const initBubbles = () => {
      bubbles = [];
      const area = window.innerWidth * window.innerHeight;
      const bubbleCount = Math.max(24, Math.min(46, Math.floor(area / 32000)));

      for (let i = 0; i < bubbleCount; i++) {
        const color = BUBBLE_PALETTE[i % BUBBLE_PALETTE.length];
        const radius = Math.random() * 4.2 + 2.2; // Subtle 2.2px - 6.4px radius

        bubbles.push({
          x: Math.random() * canvas.width,
          y: Math.random() * canvas.height,
          radius,
          speedX: (Math.random() - 0.5) * 0.35,
          speedY: -(Math.random() * 0.36 + 0.14),
          wobblePhase: Math.random() * Math.PI * 2,
          wobbleSpeed: Math.random() * 0.015 + 0.007,
          fillAlpha: Math.random() * 0.14 + 0.12,
          strokeAlpha: Math.random() * 0.22 + 0.2,
          color,
        });
      }
    };

    const animate = () => {
      ctx.clearRect(0, 0, canvas.width, canvas.height);

      bubbles.forEach((b, i) => {
        b.wobblePhase += b.wobbleSpeed;
        b.x += b.speedX + Math.sin(b.wobblePhase) * 0.2;
        b.y += b.speedY;

        if (b.y + b.radius < -10) {
          b.y = canvas.height + b.radius + 10;
          b.x = Math.random() * canvas.width;
        }
        if (b.x - b.radius > canvas.width + 10) b.x = -b.radius;
        if (b.x + b.radius < -10) b.x = canvas.width + b.radius;

        const { r, g, b: blue } = b.color;

        const grad = ctx.createRadialGradient(
          b.x - b.radius * 0.3,
          b.y - b.radius * 0.3,
          b.radius * 0.1,
          b.x,
          b.y,
          b.radius
        );
        grad.addColorStop(0, `rgba(255, 255, 255, ${Math.min(0.65, b.fillAlpha + 0.22)})`);
        grad.addColorStop(0.6, `rgba(${r}, ${g}, ${blue}, ${b.fillAlpha})`);
        grad.addColorStop(1, `rgba(${r}, ${g}, ${blue}, ${b.fillAlpha * 1.35})`);

        ctx.beginPath();
        ctx.arc(b.x, b.y, b.radius, 0, Math.PI * 2);
        ctx.fillStyle = grad;
        ctx.fill();

        ctx.lineWidth = 0.75;
        ctx.strokeStyle = `rgba(${r}, ${g}, ${blue}, ${b.strokeAlpha})`;
        ctx.stroke();

        // Subtle connecting lines between nearby micro-bubbles
        for (let j = i + 1; j < bubbles.length; j++) {
          const b2 = bubbles[j];
          const dx = b.x - b2.x;
          const dy = b.y - b2.y;
          const dist = Math.sqrt(dx * dx + dy * dy);
          if (dist < 100) {
            ctx.beginPath();
            ctx.strokeStyle = `rgba(14, 165, 233, ${0.12 * (1 - dist / 100)})`;
            ctx.lineWidth = 0.55;
            ctx.moveTo(b.x, b.y);
            ctx.lineTo(b2.x, b2.y);
            ctx.stroke();
          }
        }
      });

      animationFrameId = requestAnimationFrame(animate);
    };

    window.addEventListener("resize", resize);
    resize();
    animate();

    return () => {
      window.removeEventListener("resize", resize);
      cancelAnimationFrame(animationFrameId);
    };
  }, []);

  return (
    <canvas
      ref={canvasRef}
      style={{
        position: "fixed",
        inset: 0,
        pointerEvents: "none",
        zIndex: 1,
        opacity: 0.85,
      }}
      aria-hidden="true"
    />
  );
};
