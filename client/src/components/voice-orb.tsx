import { Mic, MicOff } from "lucide-react";

interface VoiceOrbProps {
  isConnected: boolean;
  isSpeaking: boolean;
  onClick: () => void;
}

export function VoiceOrb({ isConnected, isSpeaking, onClick }: VoiceOrbProps) {
  return (
    <button
      onClick={onClick}
      className="relative group cursor-pointer focus:outline-none"
      data-testid="button-voice-orb"
      aria-label={isConnected ? "End voice session" : "Start voice session"}
    >
      {/* Outer rings - animate when connected */}
      {isConnected && (
        <>
          <div className="absolute inset-0 -m-4 rounded-full border border-primary/20 voice-orb-ring" />
          <div
            className="absolute inset-0 -m-8 rounded-full border border-primary/10 voice-orb-ring"
            style={{ animationDelay: "0.5s" }}
          />
          <div
            className="absolute inset-0 -m-12 rounded-full border border-primary/5 voice-orb-ring"
            style={{ animationDelay: "1s" }}
          />
        </>
      )}

      {/* Main orb */}
      <div
        className={`
          relative w-24 h-24 rounded-full flex items-center justify-center
          transition-all duration-500 ease-out
          ${
            isConnected
              ? isSpeaking
                ? "bg-gradient-to-br from-cyan-400 via-blue-500 to-indigo-600 gradient-shift shadow-[0_0_40px_rgba(6,182,212,0.4)]"
                : "bg-gradient-to-br from-cyan-500 to-blue-600 shadow-[0_0_30px_rgba(6,182,212,0.3)]"
              : "bg-gradient-to-br from-slate-600 to-slate-700 dark:from-slate-700 dark:to-slate-800 group-hover:from-cyan-600 group-hover:to-blue-700 group-hover:shadow-[0_0_20px_rgba(6,182,212,0.2)]"
          }
        `}
      >
        {/* Voice waves when speaking */}
        {isConnected && isSpeaking ? (
          <div className="flex items-center gap-1">
            {[0, 1, 2, 3, 4].map((i) => (
              <div
                key={i}
                className="w-1 bg-white rounded-full voice-wave-bar"
                style={{
                  height: "24px",
                  animationDelay: `${i * 0.15}s`,
                }}
              />
            ))}
          </div>
        ) : (
          <Mic
            className={`w-8 h-8 transition-colors duration-300 ${
              isConnected ? "text-white" : "text-white/80 group-hover:text-white"
            }`}
          />
        )}
      </div>

      {/* Status indicator */}
      <div
        className={`
          absolute -bottom-1 left-1/2 -translate-x-1/2
          w-3 h-3 rounded-full border-2 border-background
          transition-colors duration-300
          ${
            isConnected
              ? isSpeaking
                ? "bg-cyan-400"
                : "bg-emerald-400"
              : "bg-slate-400"
          }
        `}
      />
    </button>
  );
}
