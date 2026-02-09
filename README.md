# Word AI Plugin POC

A proof-of-concept Microsoft Word Add-in with AI capabilities for document editing.

## Features

- 🔄 **Rewrite** — Improve selected text using AI
- 📝 **Summarize** — Generate summaries of selected content
- ✨ **Expand** — Elaborate on selected text
- 🔧 **Fix Grammar** — Correct grammar and spelling
- 🎯 **Change Tone** — Adjust tone (formal, casual, professional)

## Prerequisites

- Node.js 18+
- Microsoft 365 subscription (for Word)
- OpenAI API key (or other AI provider)

## Quick Start

### 1. Install dependencies

```bash
npm install
```

### 2. Configure environment

```bash
cp .env.example .env
# Edit .env and add your API keys
```

### 3. Start development server

```bash
npm run dev
```

### 4. Sideload in Word

**Desktop (Windows/Mac):**
```bash
npm run sideload
```

**Word Online:**
1. Open Word Online
2. Go to Insert → Add-ins → Upload My Add-in
3. Upload `manifest.xml`

## Project Structure

```
├── src/
│   ├── taskpane/
│   │   ├── taskpane.html    # Add-in UI
│   │   ├── taskpane.ts      # UI logic
│   │   └── taskpane.css     # Styles
│   ├── commands/
│   │   └── commands.ts      # Ribbon commands
│   └── services/
│       └── ai-service.ts    # AI API integration
├── manifest.xml             # Office Add-in manifest
├── webpack.config.js        # Build configuration
└── package.json
```

## Architecture

```
┌─────────────────────────────────────┐
│           Microsoft Word            │
│  ┌───────────────────────────────┐  │
│  │     Add-in Task Pane          │  │
│  │  ┌─────────┐    ┌──────────┐  │  │
│  │  │Office.js│◄──►│   React  │  │  │
│  │  └────┬────┘    └────┬─────┘  │  │
│  └───────┼──────────────┼────────┘  │
└──────────┼──────────────┼───────────┘
           │              │
           ▼              ▼
    [Word Document]   [API Server]
                           │
                           ▼
                    [OpenAI / Claude]
```

## API Endpoints

The add-in communicates with a backend API:

| Endpoint | Method | Description |
|----------|--------|-------------|
| `/api/rewrite` | POST | Rewrite text with improvements |
| `/api/summarize` | POST | Summarize content |
| `/api/expand` | POST | Expand/elaborate text |
| `/api/grammar` | POST | Fix grammar issues |
| `/api/tone` | POST | Adjust text tone |

## Development

### Build for production

```bash
npm run build
```

### Run tests

```bash
npm test
```

## Deployment

1. Build the production bundle
2. Host static files (Vercel, Azure, etc.)
3. Update `manifest.xml` with production URLs
4. Distribute via SharePoint catalog or AppSource

## Resources

- [Office Add-ins documentation](https://learn.microsoft.com/en-us/office/dev/add-ins/)
- [Word JavaScript API](https://learn.microsoft.com/en-us/javascript/api/word)
- [Office Add-in samples](https://github.com/OfficeDev/Office-Add-in-samples)

## License

MIT
