import {
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
  DialogDescription,
} from "@/components/ui/dialog";
import { Badge } from "@/components/ui/badge";
import {
  CheckCircle2,
  XCircle,
  ExternalLink,
  Zap,
  Mic,
  Globe,
} from "lucide-react";
import { useQuery } from "@tanstack/react-query";

interface SetupDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
}

export function SetupDialog({ open, onOpenChange }: SetupDialogProps) {
  const { data: config } = useQuery({
    queryKey: ["/api/config"],
  });

  const hasFirecrawl = config && (config as any).hasFirecrawlKey;
  const hasElevenLabs = config && (config as any).hasElevenLabsKey;
  const agentId = config && (config as any).agentId;

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="max-w-lg">
        <DialogHeader>
          <DialogTitle className="flex items-center gap-2">
            <Zap className="w-5 h-5 text-primary" />
            VoiceScout AI Setup
          </DialogTitle>
          <DialogDescription>
            Configure your API keys to enable voice-powered competitive
            intelligence.
          </DialogDescription>
        </DialogHeader>

        <div className="space-y-4 mt-2">
          {/* Status Cards */}
          <div className="space-y-2">
            <StatusItem
              label="Firecrawl API"
              description="Web search and data extraction"
              connected={!!hasFirecrawl}
              envVar="FIRECRAWL_API_KEY"
            />
            <StatusItem
              label="ElevenLabs API"
              description="Voice agent and text-to-speech"
              connected={!!hasElevenLabs}
              envVar="ELEVENLABS_API_KEY"
            />
            <StatusItem
              label="Agent ID"
              description="ElevenLabs conversational agent"
              connected={!!agentId}
              envVar="ELEVENLABS_AGENT_ID"
            />
          </div>

          {/* Instructions */}
          <div className="bg-muted/50 rounded-lg p-4 space-y-3 text-sm">
            <p className="font-medium">Quick Setup</p>
            <ol className="space-y-2 text-muted-foreground text-xs">
              <li className="flex gap-2">
                <span className="font-mono text-primary font-bold">1.</span>
                <span>
                  Sign up at{" "}
                  <a
                    href="https://hacks.elevenlabs.io"
                    target="_blank"
                    className="text-primary hover:underline inline-flex items-center gap-0.5"
                  >
                    hacks.elevenlabs.io
                    <ExternalLink className="w-3 h-3" />
                  </a>{" "}
                  to get free Firecrawl + ElevenLabs credits
                </span>
              </li>
              <li className="flex gap-2">
                <span className="font-mono text-primary font-bold">2.</span>
                <span>
                  Set environment variables:{" "}
                  <code className="bg-background px-1 rounded text-xs">
                    FIRECRAWL_API_KEY
                  </code>
                  ,{" "}
                  <code className="bg-background px-1 rounded text-xs">
                    ELEVENLABS_API_KEY
                  </code>
                  ,{" "}
                  <code className="bg-background px-1 rounded text-xs">
                    ELEVENLABS_AGENT_ID
                  </code>
                </span>
              </li>
              <li className="flex gap-2">
                <span className="font-mono text-primary font-bold">3.</span>
                <span>
                  Create an ElevenLabs agent at{" "}
                  <a
                    href="https://elevenlabs.io/app/conversational-ai"
                    target="_blank"
                    className="text-primary hover:underline inline-flex items-center gap-0.5"
                  >
                    elevenlabs.io/app/conversational-ai
                    <ExternalLink className="w-3 h-3" />
                  </a>{" "}
                  with a webhook tool pointing to your server's{" "}
                  <code className="bg-background px-1 rounded text-xs">
                    /api/webhook/firecrawl-search
                  </code>
                </span>
              </li>
              <li className="flex gap-2">
                <span className="font-mono text-primary font-bold">4.</span>
                <span>Restart the server and start talking</span>
              </li>
            </ol>
          </div>

          {/* Agent System Prompt Reference */}
          <details className="text-xs">
            <summary className="cursor-pointer text-muted-foreground hover:text-foreground transition-colors font-medium">
              Recommended Agent System Prompt
            </summary>
            <pre className="mt-2 p-3 bg-muted/50 rounded-lg overflow-x-auto text-xs leading-relaxed whitespace-pre-wrap">
{`You are VoiceScout AI, a competitive intelligence analyst. You help business professionals get real-time intelligence about companies, markets, competitors, and industry trends.

When users ask about a company, market, or competitor:
1. Use the firecrawl_search tool to search the web for the latest information
2. Synthesize the results into a clear, concise verbal briefing
3. Highlight key findings, recent news, pricing changes, and notable developments
4. Always mention your sources

Be concise but thorough. Speak naturally like a knowledgeable analyst colleague. If you don't find relevant information, say so honestly and suggest alternative search queries.

First message: "Hey, I'm VoiceScout — your competitive intelligence analyst. What company or market would you like me to research?"`}
            </pre>
          </details>
        </div>
      </DialogContent>
    </Dialog>
  );
}

function StatusItem({
  label,
  description,
  connected,
  envVar,
}: {
  label: string;
  description: string;
  connected: boolean;
  envVar: string;
}) {
  return (
    <div className="flex items-center gap-3 p-3 rounded-lg border border-border/50 bg-background/50">
      <div
        className={`w-8 h-8 rounded-lg flex items-center justify-center ${
          connected
            ? "bg-emerald-500/10 text-emerald-500"
            : "bg-muted text-muted-foreground"
        }`}
      >
        {label.includes("Firecrawl") ? (
          <Globe className="w-4 h-4" />
        ) : label.includes("Agent") ? (
          <Zap className="w-4 h-4" />
        ) : (
          <Mic className="w-4 h-4" />
        )}
      </div>
      <div className="flex-1">
        <p className="text-sm font-medium">{label}</p>
        <p className="text-xs text-muted-foreground">{description}</p>
      </div>
      {connected ? (
        <Badge
          variant="outline"
          className="text-emerald-500 border-emerald-500/30 bg-emerald-500/10 text-xs"
        >
          <CheckCircle2 className="w-3 h-3 mr-1" />
          Connected
        </Badge>
      ) : (
        <Badge variant="outline" className="text-muted-foreground text-xs">
          <XCircle className="w-3 h-3 mr-1" />
          {envVar}
        </Badge>
      )}
    </div>
  );
}
