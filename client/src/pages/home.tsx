import { useState, useEffect, useRef, useCallback } from "react";
import { useConversation } from "@elevenlabs/react";
import { useQuery, useMutation } from "@tanstack/react-query";
import { apiRequest, queryClient } from "@/lib/queryClient";
import { Button } from "@/components/ui/button";
import { Card } from "@/components/ui/card";
import { Badge } from "@/components/ui/badge";
import { Input } from "@/components/ui/input";
import {
  Mic,
  MicOff,
  Search,
  Globe,
  Newspaper,
  ExternalLink,
  MessageSquare,
  Loader2,
  Volume2,
  VolumeX,
  Settings,
  Zap,
  Send,
  Moon,
  Sun,
  Radio,
} from "lucide-react";
import type { ChatMessage } from "@shared/schema";
import { VoiceOrb } from "@/components/voice-orb";
import { SourceCard } from "@/components/source-card";
import { SetupDialog } from "@/components/setup-dialog";

interface SearchResultItem {
  title: string;
  description?: string;
  url: string;
  snippet?: string;
  markdown?: string;
  date?: string;
}

export default function Home() {
  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [textInput, setTextInput] = useState("");
  const [isSearching, setIsSearching] = useState(false);
  const [searchResults, setSearchResults] = useState<SearchResultItem[]>([]);
  const [showSetup, setShowSetup] = useState(false);
  const [isDark, setIsDark] = useState(true);
  const [agentId, setAgentId] = useState("");
  const messagesEndRef = useRef<HTMLDivElement>(null);
  const searchResultsRef = useRef<HTMLDivElement>(null);

  // Theme
  useEffect(() => {
    document.documentElement.classList.toggle("dark", isDark);
  }, [isDark]);

  // Initialize dark mode
  useEffect(() => {
    document.documentElement.classList.add("dark");
  }, []);

  // Get config
  const { data: config } = useQuery({
    queryKey: ["/api/config"],
  });

  useEffect(() => {
    if (config && (config as any).agentId) {
      setAgentId((config as any).agentId);
    }
  }, [config]);

  // ElevenLabs conversation
  const conversation = useConversation({
    onMessage: (message: any) => {
      if (message.source === "ai" && message.message) {
        setMessages((prev) => [
          ...prev,
          {
            role: "agent",
            content: message.message,
            timestamp: new Date().toISOString(),
          },
        ]);
      }
    },
    onConnect: () => {
      console.log("Connected to ElevenLabs agent");
    },
    onDisconnect: () => {
      console.log("Disconnected from ElevenLabs agent");
    },
    onError: (error: any) => {
      console.error("ElevenLabs error:", error);
    },
  });

  const isConnected = conversation.status === "connected";
  const isSpeaking = conversation.isSpeaking;

  // Start/Stop voice conversation
  const handleVoiceToggle = useCallback(async () => {
    if (isConnected) {
      await conversation.endSession();
    } else {
      try {
        await navigator.mediaDevices.getUserMedia({ audio: true });

        if (agentId) {
          await conversation.startSession({
            agentId: agentId,
          });
        } else {
          // Try getting token from backend
          const res = await fetch("/api/conversation-token");
          if (res.ok) {
            const body = await res.json();
            if (body.token) {
              await conversation.startSession({
                conversationToken: body.token,
              });
            }
          }
        }
      } catch (err) {
        console.error("Failed to start voice session:", err);
      }
    }
  }, [isConnected, agentId, conversation]);

  // Text search
  const searchMutation = useMutation({
    mutationFn: async (query: string) => {
      setIsSearching(true);
      const res = await apiRequest("POST", "/api/search", { query, limit: 5 });
      return res.json();
    },
    onSuccess: (data) => {
      setIsSearching(false);
      const results = data.data?.web || data.data || [];
      setSearchResults(results);

      // Add to messages
      if (results.length > 0) {
        const sources = results.map((r: any) => ({
          title: r.title || "Untitled",
          url: r.url,
          snippet: r.description || "",
        }));

        setMessages((prev) => [
          ...prev,
          {
            role: "agent",
            content: `Found ${results.length} results. Here are the top findings:`,
            timestamp: new Date().toISOString(),
            sources,
          },
        ]);
      }

      queryClient.invalidateQueries({ queryKey: ["/api/search/history"] });
    },
    onError: (err) => {
      setIsSearching(false);
      console.error("Search failed:", err);
    },
  });

  const handleTextSearch = (e: React.FormEvent) => {
    e.preventDefault();
    if (!textInput.trim()) return;

    setMessages((prev) => [
      ...prev,
      {
        role: "user",
        content: textInput,
        timestamp: new Date().toISOString(),
      },
    ]);

    searchMutation.mutate(textInput);
    setTextInput("");
  };

  // Send text to voice agent
  const handleSendToAgent = () => {
    if (!textInput.trim() || !isConnected) return;

    setMessages((prev) => [
      ...prev,
      {
        role: "user",
        content: textInput,
        timestamp: new Date().toISOString(),
      },
    ]);

    conversation.sendUserMessage(textInput);
    setTextInput("");
  };

  // Auto-scroll messages
  useEffect(() => {
    messagesEndRef.current?.scrollIntoView({ behavior: "smooth" });
  }, [messages]);

  // Search history
  const { data: searchHistory } = useQuery({
    queryKey: ["/api/search/history"],
  });

  const hasApiKeys = config && (config as any).hasFirecrawlKey;

  return (
    <div className="min-h-screen bg-background flex flex-col">
      {/* Header */}
      <header className="border-b border-border/50 bg-card/50 backdrop-blur-xl sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-3 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-8 h-8 rounded-lg bg-gradient-to-br from-cyan-500 to-blue-600 flex items-center justify-center">
              <Zap className="w-4 h-4 text-white" />
            </div>
            <div>
              <h1 className="text-base font-bold tracking-tight" data-testid="text-app-title">
                VoiceScout AI
              </h1>
              <p className="text-xs text-muted-foreground -mt-0.5">
                Competitive Intelligence, Powered by Voice
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {isConnected && (
              <Badge
                variant="outline"
                className="text-emerald-500 border-emerald-500/30 bg-emerald-500/10 text-xs"
                data-testid="badge-connected"
              >
                <Radio className="w-3 h-3 mr-1 animate-pulse" />
                Live
              </Badge>
            )}
            <Button
              variant="ghost"
              size="icon"
              className="h-8 w-8"
              onClick={() => setIsDark(!isDark)}
              data-testid="button-theme-toggle"
            >
              {isDark ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
            </Button>
            <Button
              variant="ghost"
              size="icon"
              className="h-8 w-8"
              onClick={() => setShowSetup(true)}
              data-testid="button-settings"
            >
              <Settings className="w-4 h-4" />
            </Button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-1 max-w-7xl mx-auto w-full px-4 sm:px-6 py-6">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 h-full">
          {/* Left Panel: Voice + Chat */}
          <div className="lg:col-span-7 flex flex-col gap-4">
            {/* Voice Orb Section */}
            <Card className="p-6 flex flex-col items-center gap-4 bg-card/80 backdrop-blur border-border/50">
              <VoiceOrb
                isConnected={isConnected}
                isSpeaking={isSpeaking}
                onClick={handleVoiceToggle}
              />

              <div className="text-center">
                <p className="text-sm font-medium" data-testid="text-voice-status">
                  {isConnected
                    ? isSpeaking
                      ? "Agent is speaking..."
                      : "Listening..."
                    : "Click to start voice conversation"}
                </p>
                <p className="text-xs text-muted-foreground mt-1">
                  {isConnected
                    ? "Ask about any company, market, or competitor"
                    : agentId
                      ? "Microphone access required"
                      : "Configure your agent ID in settings first"}
                </p>
              </div>

              {isConnected && (
                <Button
                  variant="outline"
                  size="sm"
                  onClick={() => conversation.endSession()}
                  className="text-xs"
                  data-testid="button-end-session"
                >
                  <MicOff className="w-3 h-3 mr-1" />
                  End Session
                </Button>
              )}
            </Card>

            {/* Chat / Transcript */}
            <Card className="flex-1 flex flex-col min-h-[350px] bg-card/80 backdrop-blur border-border/50">
              <div className="px-4 py-3 border-b border-border/50 flex items-center gap-2">
                <MessageSquare className="w-4 h-4 text-primary" />
                <span className="text-sm font-medium">Conversation</span>
                {messages.length > 0 && (
                  <Badge variant="secondary" className="text-xs ml-auto">
                    {messages.length} messages
                  </Badge>
                )}
              </div>

              <div className="flex-1 overflow-y-auto p-4 space-y-3">
                {messages.length === 0 ? (
                  <div className="flex flex-col items-center justify-center h-full text-center text-muted-foreground">
                    <Globe className="w-10 h-10 mb-3 opacity-30" />
                    <p className="text-sm font-medium">No messages yet</p>
                    <p className="text-xs mt-1 max-w-[260px]">
                      Start a voice conversation or type a search query below
                    </p>
                  </div>
                ) : (
                  messages.map((msg, i) => (
                    <div
                      key={i}
                      className={`flex gap-3 animate-fade-in-up ${
                        msg.role === "user" ? "justify-end" : "justify-start"
                      }`}
                      style={{ animationDelay: `${i * 50}ms` }}
                    >
                      <div
                        className={`max-w-[85%] rounded-xl px-3 py-2 text-sm ${
                          msg.role === "user"
                            ? "bg-primary text-primary-foreground ml-auto"
                            : "bg-muted"
                        }`}
                        data-testid={`message-${msg.role}-${i}`}
                      >
                        <p>{msg.content}</p>
                        {msg.sources && msg.sources.length > 0 && (
                          <div className="mt-2 space-y-1">
                            {msg.sources.map((src, j) => (
                              <a
                                key={j}
                                href={src.url}
                                target="_blank"
                                rel="noopener noreferrer"
                                className="flex items-center gap-1 text-xs opacity-80 hover:opacity-100 transition-opacity"
                              >
                                <ExternalLink className="w-3 h-3 flex-shrink-0" />
                                <span className="truncate">{src.title}</span>
                              </a>
                            ))}
                          </div>
                        )}
                      </div>
                    </div>
                  ))
                )}
                <div ref={messagesEndRef} />
              </div>

              {/* Input */}
              <form
                onSubmit={isConnected ? (e) => { e.preventDefault(); handleSendToAgent(); } : handleTextSearch}
                className="p-3 border-t border-border/50 flex gap-2"
              >
                <Input
                  value={textInput}
                  onChange={(e) => setTextInput(e.target.value)}
                  placeholder={
                    isConnected
                      ? "Type a message to the agent..."
                      : "Search any company, market, or competitor..."
                  }
                  className="text-sm"
                  data-testid="input-search"
                />
                <Button
                  type="submit"
                  size="icon"
                  disabled={!textInput.trim() || isSearching}
                  data-testid="button-search"
                >
                  {isSearching ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : isConnected ? (
                    <Send className="w-4 h-4" />
                  ) : (
                    <Search className="w-4 h-4" />
                  )}
                </Button>
              </form>
            </Card>
          </div>

          {/* Right Panel: Sources & Results */}
          <div className="lg:col-span-5 flex flex-col gap-4">
            {/* Live Sources */}
            <Card className="flex-1 flex flex-col min-h-[300px] bg-card/80 backdrop-blur border-border/50">
              <div className="px-4 py-3 border-b border-border/50 flex items-center gap-2">
                <Globe className="w-4 h-4 text-primary" />
                <span className="text-sm font-medium">Live Sources</span>
                {searchResults.length > 0 && (
                  <Badge variant="secondary" className="text-xs ml-auto">
                    {searchResults.length} results
                  </Badge>
                )}
              </div>

              <div
                ref={searchResultsRef}
                className="flex-1 overflow-y-auto p-3 space-y-2"
              >
                {isSearching ? (
                  <div className="flex flex-col items-center justify-center h-full">
                    <Loader2 className="w-8 h-8 animate-spin text-primary mb-3" />
                    <p className="text-sm text-muted-foreground">
                      Searching the web...
                    </p>
                  </div>
                ) : searchResults.length === 0 ? (
                  <div className="flex flex-col items-center justify-center h-full text-center text-muted-foreground">
                    <Search className="w-10 h-10 mb-3 opacity-30" />
                    <p className="text-sm font-medium">No search results yet</p>
                    <p className="text-xs mt-1 max-w-[220px]">
                      Search results will appear here as you query
                    </p>
                  </div>
                ) : (
                  searchResults.map((result, i) => (
                    <SourceCard
                      key={i}
                      title={result.title}
                      description={result.description || result.snippet || ""}
                      url={result.url}
                      index={i}
                    />
                  ))
                )}
              </div>
            </Card>

            {/* Recent Searches */}
            <Card className="bg-card/80 backdrop-blur border-border/50">
              <div className="px-4 py-3 border-b border-border/50 flex items-center gap-2">
                <Newspaper className="w-4 h-4 text-primary" />
                <span className="text-sm font-medium">Recent Searches</span>
              </div>
              <div className="p-3 space-y-1 max-h-[200px] overflow-y-auto">
                {searchHistory && Array.isArray(searchHistory) && (searchHistory as any[]).length > 0 ? (
                  (searchHistory as any[]).slice(0, 8).map((item: any, i: number) => (
                    <button
                      key={i}
                      onClick={() => {
                        setTextInput(item.query);
                        searchMutation.mutate(item.query);
                      }}
                      className="w-full text-left px-3 py-2 rounded-lg text-xs hover:bg-muted/50 transition-colors truncate flex items-center gap-2"
                      data-testid={`button-history-${i}`}
                    >
                      <Search className="w-3 h-3 text-muted-foreground flex-shrink-0" />
                      <span className="truncate">{item.query}</span>
                      <span className="text-muted-foreground ml-auto flex-shrink-0">
                        {new Date(item.createdAt).toLocaleTimeString([], {
                          hour: "2-digit",
                          minute: "2-digit",
                        })}
                      </span>
                    </button>
                  ))
                ) : (
                  <p className="text-xs text-muted-foreground text-center py-4">
                    No search history yet
                  </p>
                )}
              </div>
            </Card>

            {/* Quick Actions */}
            <div className="grid grid-cols-2 gap-2">
              {[
                { label: "Competitor pricing", query: "competitor pricing analysis" },
                { label: "Market trends", query: "latest market trends 2026" },
                { label: "Funding news", query: "latest startup funding rounds" },
                { label: "Product launches", query: "new product launches this week" },
              ].map((action, i) => (
                <Button
                  key={i}
                  variant="outline"
                  size="sm"
                  className="text-xs justify-start h-auto py-2"
                  onClick={() => {
                    setTextInput(action.query);
                    setMessages((prev) => [
                      ...prev,
                      {
                        role: "user",
                        content: action.query,
                        timestamp: new Date().toISOString(),
                      },
                    ]);
                    searchMutation.mutate(action.query);
                  }}
                  data-testid={`button-quick-${i}`}
                >
                  <Zap className="w-3 h-3 mr-1 text-primary" />
                  {action.label}
                </Button>
              ))}
            </div>
          </div>
        </div>
      </main>

      {/* Footer */}
      <footer className="border-t border-border/30 py-3 text-center">
        <div className="flex items-center justify-center gap-4 text-xs text-muted-foreground">
          <span>Powered by Firecrawl + ElevenLabs</span>
          <span>·</span>
          <span>#ElevenHacks</span>
          <span>·</span>
          <a
            href="https://www.perplexity.ai/computer"
            target="_blank"
            rel="noopener noreferrer"
            className="hover:text-foreground transition-colors"
          >
            Created with Perplexity Computer
          </a>
        </div>
      </footer>

      {/* Setup Dialog */}
      <SetupDialog open={showSetup} onOpenChange={setShowSetup} />
    </div>
  );
}
