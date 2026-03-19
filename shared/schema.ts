import { sql } from "drizzle-orm";
import { pgTable, text, varchar, integer, jsonb, timestamp } from "drizzle-orm/pg-core";
import { createInsertSchema } from "drizzle-zod";
import { z } from "zod";

export const searchResults = pgTable("search_results", {
  id: varchar("id").primaryKey().default(sql`gen_random_uuid()`),
  query: text("query").notNull(),
  results: jsonb("results").notNull(),
  summary: text("summary"),
  createdAt: text("created_at").notNull(),
});

export const conversations = pgTable("conversations", {
  id: varchar("id").primaryKey().default(sql`gen_random_uuid()`),
  messages: jsonb("messages").notNull(),
  searchQueries: jsonb("search_queries"),
  createdAt: text("created_at").notNull(),
});

export const insertSearchResultSchema = createInsertSchema(searchResults).omit({ id: true });
export const insertConversationSchema = createInsertSchema(conversations).omit({ id: true });

export type InsertSearchResult = z.infer<typeof insertSearchResultSchema>;
export type SearchResult = typeof searchResults.$inferSelect;
export type InsertConversation = z.infer<typeof insertConversationSchema>;
export type Conversation = typeof conversations.$inferSelect;

// Firecrawl search response types
export interface FirecrawlWebResult {
  title: string;
  description: string;
  url: string;
  markdown?: string;
}

export interface FirecrawlSearchResponse {
  success: boolean;
  data: {
    web?: FirecrawlWebResult[];
    news?: Array<{
      title: string;
      snippet: string;
      url: string;
      date?: string;
      imageUrl?: string;
    }>;
  };
}

// Chat message type
export interface ChatMessage {
  role: "user" | "agent";
  content: string;
  timestamp: string;
  sources?: Array<{ title: string; url: string; snippet: string }>;
}
