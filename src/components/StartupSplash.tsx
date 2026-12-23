import React, { useEffect, useState } from 'react';
import { SmartOfficeSymbol } from './SmartIcons';

interface StartupSplashProps {
  visible: boolean;
  onFinish: () => void;
}

export const StartupSplash: React.FC<StartupSplashProps> = ({ visible, onFinish }) => {
  const [fading, setFading] = useState(false);

  useEffect(() => {
    if (!visible) return;
    setFading(false);
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    const fadeDelay = reducedMotion ? 350 : 950;
    const closeDelay = reducedMotion ? 500 : 1250;
    const t1 = window.setTimeout(() => setFading(true), fadeDelay);
    const t2 = window.setTimeout(() => onFinish(), closeDelay);
    return () => {
      window.clearTimeout(t1);
      window.clearTimeout(t2);
    };
  }, [visible, onFinish]);

  if (!visible) return null;

  return (
    <div
      role="status"
      aria-label="Starting SmartOffice+"
      className={`fixed inset-0 z-[70] bg-[#07152F] text-white flex flex-col items-center justify-center px-6 transition-opacity duration-300 ${
        fading ? 'opacity-0 pointer-events-none' : 'opacity-100'
      }`}
    >
      <div className="flex flex-col items-center text-center max-w-md space-y-5 animate-[fadeScaleIn_420ms_cubic-bezier(0.16,1,0.3,1)_forwards]">
        <div className="relative flex items-center justify-center">
          <SmartOfficeSymbol className="w-24 h-24 drop-shadow-lg" uid="splash-sym" />
        </div>

        <div className="space-y-1.5">
          <h1 className="text-4xl font-bold tracking-tight">
            <span className="text-white">Smart</span>
            <span className="text-[#F5B942]">Office+</span>
          </h1>
          <p className="text-sm font-medium text-slate-200">Work Smarter. Create More. Achieve Greater.</p>
          <p className="text-xs font-medium text-[#16C8F4]">The Next-Generation Intelligent Office Suite</p>
          <p className="text-[11px] font-semibold tracking-wide text-[#F5B942] pt-1">Developed by Slimani Salim</p>
        </div>

        <div className="w-56 h-1 rounded bg-slate-800 overflow-hidden">
          <div className="h-full bg-[#1677FF] animate-[splashBar_900ms_ease-out_forwards]" />
        </div>

        <button
          type="button"
          onClick={onFinish}
          className="text-[11px] text-slate-400 hover:text-white transition-colors pt-1"
        >
          Skip intro
        </button>
      </div>
    </div>
  );
};
