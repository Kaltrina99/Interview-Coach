# Nail It — Technical Interview Coach

Nail It is a technical interview practice app for mock interviews, AI-assisted code reviews, multiple-choice quizzes, revision flashcards, and role-specific study guides. Choose a preset or configure a target role, seniority, and technology stack to tailor the practice content.

## Requirements

- Node.js 20 or later
- npm
- A Google Gemini API key for AI-generated content (the app's built-in practice content remains available without one)

## Set up locally

```bash
npm install
```

Copy `.env.example` to `.env` and add your Gemini API key:

```dotenv
GEMINI_API_KEY=your_api_key
```

Start the app:

```bash
npm run dev
```

Open [http://localhost:3000](http://localhost:3000).

## Production

```bash
npm run lint
npm run build
npm start
```

The server uses port `3000` by default and respects the `PORT` environment variable when deployed. Keep API keys in environment variables; never commit `.env` files.

## Available scripts

| Script | Description |
| --- | --- |
| `npm run dev` | Start the app with the Vite development server |
| `npm run lint` | Run the TypeScript compiler without emitting files |
| `npm run build` | Build the frontend and production server bundle |
| `npm start` | Start the production server |
| `npm run clean` | Remove generated build output |
