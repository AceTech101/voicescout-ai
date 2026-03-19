import type { Express } from "express";
import { createServer, type Server } from "http";
import { storage } from "./storage";

export async function registerRoutes(
  httpServer: Server,
  app: Express
): Promise<Server> {
  
  // Firecrawl search proxy endpoint
  app.post("/api/search", async (req, res) => {
    try {
      const { query, limit = 5 } = req.body;
      
      if (!query) {
        return res.status(400).json({ error: "Query is required" });
      }

      const firecrawlApiKey = process.env.FIRECRAWL_API_KEY;
      if (!firecrawlApiKey) {
        return res.status(500).json({ error: "Firecrawl API key not configured" });
      }

      const response = await fetch("https://api.firecrawl.dev/v2/search", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${firecrawlApiKey}`,
        },
        body: JSON.stringify({
          query,
          limit,
          scrapeOptions: {
            formats: [{ type: "markdown" }],
          },
        }),
      });

      if (!response.ok) {
        const errorText = await response.text();
        console.error("Firecrawl error:", errorText);
        return res.status(response.status).json({ error: "Firecrawl search failed", details: errorText });
      }

      const data = await response.json();
      
      // Store the search result
      await storage.createSearchResult({
        query,
        results: data.data || data,
        summary: null,
        createdAt: new Date().toISOString(),
      });

      res.json(data);
    } catch (error: any) {
      console.error("Search error:", error);
      res.status(500).json({ error: error.message });
    }
  });

  // Firecrawl news search
  app.post("/api/search/news", async (req, res) => {
    try {
      const { query, limit = 5 } = req.body;
      
      if (!query) {
        return res.status(400).json({ error: "Query is required" });
      }

      const firecrawlApiKey = process.env.FIRECRAWL_API_KEY;
      if (!firecrawlApiKey) {
        return res.status(500).json({ error: "Firecrawl API key not configured" });
      }

      const response = await fetch("https://api.firecrawl.dev/v2/search", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${firecrawlApiKey}`,
        },
        body: JSON.stringify({
          query,
          limit,
          sources: ["news"],
          scrapeOptions: {
            formats: [{ type: "markdown" }],
          },
        }),
      });

      if (!response.ok) {
        const errorText = await response.text();
        return res.status(response.status).json({ error: "News search failed", details: errorText });
      }

      const data = await response.json();
      res.json(data);
    } catch (error: any) {
      console.error("News search error:", error);
      res.status(500).json({ error: error.message });
    }
  });

  // Webhook endpoint for ElevenLabs agent to call Firecrawl
  app.post("/api/webhook/firecrawl-search", async (req, res) => {
    try {
      const { query, limit = 5 } = req.body;
      
      if (!query) {
        return res.status(400).json({ error: "Query parameter is required" });
      }

      const firecrawlApiKey = process.env.FIRECRAWL_API_KEY;
      if (!firecrawlApiKey) {
        return res.status(500).json({ error: "Firecrawl API key not configured" });
      }

      // Search web
      const webResponse = await fetch("https://api.firecrawl.dev/v2/search", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${firecrawlApiKey}`,
        },
        body: JSON.stringify({
          query,
          limit,
          scrapeOptions: {
            formats: [{ type: "markdown" }],
          },
        }),
      });

      let webData: any = { data: [] };
      if (webResponse.ok) {
        webData = await webResponse.json();
      }

      // Search news
      const newsResponse = await fetch("https://api.firecrawl.dev/v2/search", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Authorization": `Bearer ${firecrawlApiKey}`,
        },
        body: JSON.stringify({
          query,
          limit: 3,
          sources: ["news"],
        }),
      });

      let newsData: any = { data: {} };
      if (newsResponse.ok) {
        newsData = await newsResponse.json();
      }

      const webResults = webData.data?.web || webData.data || [];
      const newsResults = newsData.data?.news || [];

      // Format response for the agent
      let briefing = `## Search Results for: "${query}"\n\n`;
      
      if (Array.isArray(webResults) && webResults.length > 0) {
        briefing += "### Web Results:\n";
        webResults.slice(0, 5).forEach((r: any, i: number) => {
          briefing += `${i + 1}. **${r.title || "Untitled"}**\n`;
          briefing += `   ${r.description || r.markdown?.substring(0, 200) || "No description"}\n`;
          briefing += `   Source: ${r.url}\n\n`;
        });
      }

      if (Array.isArray(newsResults) && newsResults.length > 0) {
        briefing += "### Latest News:\n";
        newsResults.slice(0, 3).forEach((r: any, i: number) => {
          briefing += `${i + 1}. **${r.title || "Untitled"}** ${r.date ? `(${r.date})` : ""}\n`;
          briefing += `   ${r.snippet || "No description"}\n`;
          briefing += `   Source: ${r.url}\n\n`;
        });
      }

      // Store result
      await storage.createSearchResult({
        query,
        results: { web: webResults, news: newsResults },
        summary: briefing,
        createdAt: new Date().toISOString(),
      });

      res.json({
        briefing,
        webResultCount: webResults.length,
        newsResultCount: newsResults.length,
      });
    } catch (error: any) {
      console.error("Webhook search error:", error);
      res.status(500).json({ error: error.message });
    }
  });

  // Get search history
  app.get("/api/search/history", async (_req, res) => {
    try {
      const results = await storage.getSearchResults();
      res.json(results);
    } catch (error: any) {
      res.status(500).json({ error: error.message });
    }
  });

  // Store conversation
  app.post("/api/conversations", async (req, res) => {
    try {
      const { messages, searchQueries } = req.body;
      const conv = await storage.createConversation({
        messages: messages || [],
        searchQueries: searchQueries || [],
        createdAt: new Date().toISOString(),
      });
      res.json(conv);
    } catch (error: any) {
      res.status(500).json({ error: error.message });
    }
  });

  // Get config (non-secret settings)
  app.get("/api/config", (_req, res) => {
    res.json({
      hasFirecrawlKey: !!process.env.FIRECRAWL_API_KEY,
      hasElevenLabsKey: !!process.env.ELEVENLABS_API_KEY,
      agentId: process.env.ELEVENLABS_AGENT_ID || "",
    });
  });

  // ElevenLabs conversation token endpoint (for authenticated agent access)
  app.get("/api/conversation-token", async (_req, res) => {
    try {
      const apiKey = process.env.ELEVENLABS_API_KEY;
      const agentId = process.env.ELEVENLABS_AGENT_ID;

      if (!apiKey || !agentId) {
        return res.status(500).json({ error: "ElevenLabs not configured" });
      }

      const response = await fetch(
        `https://api.elevenlabs.io/v1/convai/conversation/token?agent_id=${agentId}`,
        {
          headers: {
            "xi-api-key": apiKey,
          },
        }
      );

      if (!response.ok) {
        const errorText = await response.text();
        return res.status(response.status).json({ error: errorText });
      }

      const body = await response.json();
      res.json(body);
    } catch (error: any) {
      res.status(500).json({ error: error.message });
    }
  });

  return httpServer;
}
