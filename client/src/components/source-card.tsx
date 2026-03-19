import { ExternalLink, Globe } from "lucide-react";

interface SourceCardProps {
  title: string;
  description: string;
  url: string;
  index: number;
}

function getDomain(url: string): string {
  try {
    return new URL(url).hostname.replace("www.", "");
  } catch {
    return url;
  }
}

function getFavicon(url: string): string {
  try {
    const domain = new URL(url).hostname;
    return `https://www.google.com/s2/favicons?domain=${domain}&sz=32`;
  } catch {
    return "";
  }
}

export function SourceCard({ title, description, url, index }: SourceCardProps) {
  const domain = getDomain(url);
  const favicon = getFavicon(url);

  return (
    <a
      href={url}
      target="_blank"
      rel="noopener noreferrer"
      className="block p-3 rounded-lg border border-border/50 bg-background/50 hover:bg-muted/50 hover:border-primary/30 transition-all duration-200 group animate-fade-in-up"
      style={{ animationDelay: `${index * 80}ms` }}
      data-testid={`source-card-${index}`}
    >
      <div className="flex items-start gap-3">
        <div className="w-8 h-8 rounded-md bg-muted flex items-center justify-center flex-shrink-0 overflow-hidden">
          {favicon ? (
            <img
              src={favicon}
              alt=""
              className="w-4 h-4"
              onError={(e) => {
                (e.target as HTMLImageElement).style.display = "none";
                (e.target as HTMLImageElement).nextElementSibling?.classList.remove("hidden");
              }}
            />
          ) : null}
          <Globe className={`w-4 h-4 text-muted-foreground ${favicon ? "hidden" : ""}`} />
        </div>

        <div className="flex-1 min-w-0">
          <div className="flex items-center gap-2">
            <h4 className="text-sm font-medium truncate group-hover:text-primary transition-colors">
              {title || "Untitled"}
            </h4>
            <ExternalLink className="w-3 h-3 text-muted-foreground opacity-0 group-hover:opacity-100 transition-opacity flex-shrink-0" />
          </div>

          <p className="text-xs text-muted-foreground mt-0.5 line-clamp-2">
            {description || "No description available"}
          </p>

          <p className="text-xs text-primary/70 mt-1 truncate">{domain}</p>
        </div>
      </div>
    </a>
  );
}
