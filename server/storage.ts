import {
  type SearchResult,
  type InsertSearchResult,
  type Conversation,
  type InsertConversation,
} from "@shared/schema";
import { randomUUID } from "crypto";

export interface IStorage {
  createSearchResult(result: InsertSearchResult): Promise<SearchResult>;
  getSearchResults(): Promise<SearchResult[]>;
  getSearchResult(id: string): Promise<SearchResult | undefined>;
  createConversation(conv: InsertConversation): Promise<Conversation>;
  getConversations(): Promise<Conversation[]>;
}

export class MemStorage implements IStorage {
  private searchResults: Map<string, SearchResult>;
  private conversations: Map<string, Conversation>;

  constructor() {
    this.searchResults = new Map();
    this.conversations = new Map();
  }

  async createSearchResult(insert: InsertSearchResult): Promise<SearchResult> {
    const id = randomUUID();
    const result: SearchResult = { ...insert, id };
    this.searchResults.set(id, result);
    return result;
  }

  async getSearchResults(): Promise<SearchResult[]> {
    return Array.from(this.searchResults.values()).sort(
      (a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime()
    );
  }

  async getSearchResult(id: string): Promise<SearchResult | undefined> {
    return this.searchResults.get(id);
  }

  async createConversation(insert: InsertConversation): Promise<Conversation> {
    const id = randomUUID();
    const conv: Conversation = { ...insert, id };
    this.conversations.set(id, conv);
    return conv;
  }

  async getConversations(): Promise<Conversation[]> {
    return Array.from(this.conversations.values()).sort(
      (a, b) => new Date(b.createdAt).getTime() - new Date(a.createdAt).getTime()
    );
  }
}

export const storage = new MemStorage();
