import React, { useEffect, useRef } from 'react';

export default function SpaceBackground() {
  const layer1Ref = useRef(null);
  const layer2Ref = useRef(null);
  const layer3Ref = useRef(null);

  useEffect(() => {
    let rafId = null;

    const updateParallax = () => {
      const y = window.scrollY;
      if (layer1Ref.current) layer1Ref.current.style.transform = `translate3d(0, ${y * 0.1}px, 0)`;
      if (layer2Ref.current) layer2Ref.current.style.transform = `translate3d(0, ${y * 0.25}px, 0)`;
      if (layer3Ref.current) layer3Ref.current.style.transform = `translate3d(0, ${y * 0.4}px, 0)`;
      rafId = null;
    };

    const handleScroll = () => {
      if (rafId === null) {
        rafId = window.requestAnimationFrame(updateParallax);
      }
    };

    window.addEventListener('scroll', handleScroll, { passive: true });
    return () => {
      window.removeEventListener('scroll', handleScroll);
      if (rafId !== null) window.cancelAnimationFrame(rafId);
    };
  }, []);

  return (
    <div className="fixed inset-0 w-full h-full z-[-1] overflow-hidden bg-[#050510] pointer-events-none">
      {/* GPU-composited continuous animation layers + rAF Scroll Parallax */}
      <div ref={layer1Ref} className="absolute inset-0 will-change-transform">
        <div className="stars-layer-1 absolute inset-0" />
      </div>
      <div ref={layer2Ref} className="absolute inset-0 will-change-transform">
        <div className="stars-layer-2 absolute inset-0" />
      </div>
      <div ref={layer3Ref} className="absolute inset-0 will-change-transform">
        <div className="stars-layer-3 absolute inset-0" />
      </div>

      {/* Subtle glowing nebula effects */}
      <div className="absolute top-[-20%] left-[-10%] w-[60%] h-[60%] rounded-full bg-indigo-900/10 blur-[120px] mix-blend-screen pointer-events-none" />
      <div className="absolute bottom-[-10%] right-[-10%] w-[50%] h-[50%] rounded-full bg-blue-900/10 blur-[120px] mix-blend-screen pointer-events-none" />
    </div>
  );
}
