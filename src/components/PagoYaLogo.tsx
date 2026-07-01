import React from "react";

interface PagoYaLogoProps {
  size?: "sm" | "md" | "lg" | "xl" | "xxl";
  className?: string;
  withText?: boolean;
  textColor?: string;
}

export const PagoYaLogo: React.FC<PagoYaLogoProps> = ({
  size = "md",
  className = "",
  withText = false,
  textColor = "text-slate-900",
}) => {
  // Dimensions based on size
  const dimensions = {
    sm: "w-8 h-8",      // For navbar icon
    md: "w-12 h-12",    // For standard headers
    lg: "w-20 h-20",    // For dashboard highlights
    xl: "w-32 h-32",    // For login page / hero section
    xxl: "w-44 h-44",   // For larger screens/prominent branding
  };

  const dimClass = dimensions[size] || dimensions.md;

  return (
    <div className={`flex items-center gap-3 select-none ${className}`}>
      {/* Dynamic Logo SVG Container */}
      <div className={`${dimClass} transition-transform duration-300 hover:scale-105 active:scale-95 cursor-pointer relative`}>
        <svg
          viewBox="0 0 512 512"
          width="100%"
          height="100%"
          className="w-full h-full drop-shadow-md"
          xmlns="http://www.w3.org/2000/svg"
        >
          <defs>
            {/* Background Gradient: Light teal to Dark blue-teal */}
            <linearGradient id="bgGrad" x1="0%" y1="0%" x2="100%" y2="100%">
              <stop offset="0%" stopColor="#24a1b0" />
              <stop offset="40%" stopColor="#1b8296" />
              <stop offset="100%" stopColor="#114e5b" />
            </linearGradient>
            
            {/* Phone Gradient */}
            <linearGradient id="phoneGrad" x1="0%" y1="0%" x2="0%" y2="100%">
              <stop offset="0%" stopColor="#ffffff" stopOpacity="0.18" />
              <stop offset="100%" stopColor="#ffffff" stopOpacity="0.04" />
            </linearGradient>

            {/* Arrow Gradient */}
            <linearGradient id="arrowGrad" x1="0%" y1="100%" x2="100%" y2="0%">
              <stop offset="0%" stopColor="#208c9d" />
              <stop offset="100%" stopColor="#5be1df" />
            </linearGradient>

            {/* Shadow filters for depth */}
            <filter id="dropShadow" x="-10%" y="-10%" width="130%" height="130%">
              <feDropShadow dx="0" dy="10" stdDeviation="12" floodColor="#062229" floodOpacity="0.3" />
            </filter>
            
            <filter id="subtleShadow" x="-10%" y="-10%" width="120%" height="120%">
              <feDropShadow dx="0" dy="5" stdDeviation="6" floodColor="#020e12" floodOpacity="0.25" />
            </filter>
          </defs>

          {/* Main Rounded Rect (Icon Body matching iOS app icon shape) */}
          <rect x="0" y="0" width="512" height="512" rx="120" fill="url(#bgGrad)" />

          {/* Inside Content Group with drop shadow */}
          <g filter="url(#dropShadow)">
            
            {/* Phone Body Outline */}
            <rect 
              x="180" 
              y="110" 
              width="152" 
              height="292" 
              rx="28" 
              fill="url(#phoneGrad)" 
              stroke="#0f4551" 
              strokeWidth="8" 
            />
            
            {/* Phone Notch/Speaker */}
            <rect x="236" y="122" width="40" height="6" rx="3" fill="#0f4551" />
            
            {/* Phone Home Indicator / Screen details */}
            <circle cx="256" cy="378" r="8" fill="#0f4551" />

            {/* Money Bag */}
            <g transform="translate(232, 185)" filter="url(#subtleShadow)">
              {/* Bag path */}
              <path 
                d="M 24,0 C 35,0 42,10 40,20 C 39,26 48,36 48,50 C 48,64 37,72 24,72 C 11,72 0,64 0,50 C 0,36 9,26 8,20 C 6,10 13,0 24,0 Z" 
                fill="#f5a623" 
              />
              {/* Bag Ties */}
              <path d="M 12,22 C 18,25 30,25 36,22" stroke="#d07b07" strokeWidth="4" fill="none" strokeLinecap="round" />
              {/* Bs. Text */}
              <text 
                x="24" 
                y="52" 
                fill="#ffffff" 
                fontFamily="'Inter', 'Space Grotesk', sans-serif" 
                fontWeight="900" 
                fontSize="16" 
                textAnchor="middle" 
                letterSpacing="-0.5"
              >
                Bs.
              </text>
            </g>

            {/* Green Checkmark Badge under bag */}
            <g transform="translate(256, 280)">
              <circle cx="0" cy="0" r="16" fill="#10b981" stroke="#ffffff" strokeWidth="3" filter="url(#subtleShadow)" />
              <path 
                d="M -8 -1 L -2 5 L 8 -5" 
                fill="none" 
                stroke="#ffffff" 
                strokeWidth="3.5" 
                strokeLinecap="round" 
                strokeLinejoin="round" 
              />
            </g>

            {/* Dynamic Upward Arrow Overlay */}
            <path 
              d="M 142 344 
                 C 142 344, 215 255, 230 252
                 C 245 249, 255 258, 268 280
                 L 345 200
                 L 325 185
                 L 392 165
                 L 380 235
                 L 360 215
                 L 272 302
                 C 258 316, 244 314, 232 298
                 L 156 358
                 Z"
              fill="url(#arrowGrad)" 
              filter="url(#subtleShadow)" 
            />
          </g>
        </svg>
      </div>

      {/* Optional Side Branding Text matching the requested logo style */}
      {withText && (
        <div className="flex flex-col select-none">
          <span className={`text-2xl font-black tracking-tight leading-none ${textColor}`}>
            Pago<span className="text-[#24a1b0]">Ya</span>
          </span>
          <span className="text-[9px] font-bold text-slate-400 mt-1 uppercase tracking-wider">
            Control de Pago Móvil
          </span>
        </div>
      )}
    </div>
  );
};
