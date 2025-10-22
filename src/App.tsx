import React, { useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';

// Types
export type RowObject = Record<string, string | number | boolean | null>;

type ChatMessage = {
  id: string;
  role: 'user' | 'assistant' | 'system';
  content: string;
};

function normalizeHeader(header: string): string {
  return header.trim().toLowerCase();
}

function stringifyCell(value: unknown): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  return JSON.stringify(value);
}

function buildSearchIndex(rows: RowObject[], headers: string[]): Array<{ text: string; row: RowObject }> {
  const normHeaders = headers.map(normalizeHeader);
  return rows.map((row) => {
    const parts: string[] = [];
    for (const h of normHeaders) {
      const v = stringifyCell(row[h]);
      if (v) parts.push(`${h}: ${v}`);
    }
    return { text: parts.join(' \n ').toLowerCase(), row };
  });
}

function simpleSearch(query: string, index: Array<{ text: string; row: RowObject }>, topK = 5) {
  const q = query.toLowerCase();
  const scored = index
    .map((item) => {
      let score = 0;
      // term frequency like scoring
      const terms = q.split(/\s+/).filter(Boolean);
      for (const term of terms) {
        const matches = item.text.split(term).length - 1;
        score += matches;
      }
      // exact substring boost
      if (item.text.includes(q)) score += 3;
      return { ...item, score };
    })
    .filter((x) => x.score > 0)
    .sort((a, b) => b.score - a.score)
    .slice(0, topK);
  return scored;
}

async function callOpenAI(apiKey: string, system: string, messages: ChatMessage[]): Promise<string> {
  const resp = await fetch('https://api.openai.com/v1/chat/completions', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${apiKey}`,
    },
    body: JSON.stringify({
      model: 'gpt-4o-mini',
      messages: [
        { role: 'system', content: system },
        ...messages.map((m) => ({ role: m.role, content: m.content })),
      ],
      temperature: 0.2,
    }),
  });
  if (!resp.ok) {
    const text = await resp.text();
    throw new Error(text);
  }
  const data = await resp.json();
  const content = data?.choices?.[0]?.message?.content;
  return content || 'I could not generate a response.';
}

const App: React.FC = () => {
  const [headers, setHeaders] = useState<string[]>([]);
  const [rows, setRows] = useState<RowObject[]>([]);
  const [index, setIndex] = useState<Array<{ text: string; row: RowObject }>>([]);
  const [messages, setMessages] = useState<ChatMessage[]>([]);
  const [apiKey, setApiKey] = useState<string>('');
  const [uploadInfo, setUploadInfo] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const systemPrompt = useMemo(
    () =>
      'You are a helpful assistant for a dental clinic. Answer user questions using the provided customer dataset. If you are not sure, ask a clarifying question. Keep answers concise and accurate.',
    []
  );

  const handleFile = async (file: File) => {
    const data = await file.arrayBuffer();
    const wb = XLSX.read(data, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const json = XLSX.utils.sheet_to_json<RowObject>(ws, { defval: '', raw: true });

    if (json.length === 0) {
      setHeaders([]);
      setRows([]);
      setIndex([]);
      setUploadInfo('No rows found.');
      return;
    }

    const hdrs = Object.keys(json[0] || {}).map((h) => normalizeHeader(String(h)));
    setHeaders(hdrs);
    setRows(json);
    const idx = buildSearchIndex(json, hdrs);
    setIndex(idx);
    setUploadInfo(`Loaded ${json.length} rows, ${hdrs.length} headers.`);
  };

  const onAsk = async (question: string) => {
    const userMsg: ChatMessage = { id: crypto.randomUUID(), role: 'user', content: question };
    setMessages((m) => [...m, userMsg]);

    // If no data uploaded
    if (index.length === 0) {
      const fallback = 'Please upload an Excel file with customer records first.';
      const asst: ChatMessage = { id: crypto.randomUUID(), role: 'assistant', content: fallback };
      setMessages((m) => [...m, userMsg, asst]);
      return;
    }

    // Local retrieval
    const results = simpleSearch(question, index, 5);
    const contextBullets = results.map((r, i) => {
      const lines = r.text.split(' \n ').slice(0, 6).join('\n');
      return `Result ${i + 1}:\n${lines}`;
    });

    const context = `Use these customer records to answer. If the question mentions a specific customer (by name, id, phone, or email), prioritize exact matches. Otherwise, summarize the most relevant info.\n\n${contextBullets.join('\n\n')}`;

    // Compose local answer heuristically
    let localAnswer = '';
    if (results.length === 0) {
      localAnswer = 'I could not find relevant records. Please refine your question or provide customer identifiers like name or phone.';
    } else {
      localAnswer = `I found ${results.length} relevant record(s). What specifically would you like to know?`;
    }

    // If API Key provided, call LLM using the context
    if (apiKey.trim()) {
      try {
        const llmAnswer = await callOpenAI(
          apiKey.trim(),
          systemPrompt,
          [
            { id: crypto.randomUUID(), role: 'system', content: context },
            userMsg,
          ]
        );
        const asst: ChatMessage = { id: crypto.randomUUID(), role: 'assistant', content: llmAnswer };
        setMessages((m) => [...m, userMsg, asst]);
        return;
      } catch (e) {
        const asst: ChatMessage = {
          id: crypto.randomUUID(),
          role: 'assistant',
          content: `${localAnswer} (Note: LLM call failed, using local search only.)`,
        };
        setMessages((m) => [...m, userMsg, asst]);
        return;
      }
    }

    const asst: ChatMessage = { id: crypto.randomUUID(), role: 'assistant', content: localAnswer };
    setMessages((m) => [...m, userMsg, asst]);
  };

  return (
    <div className="min-h-screen p-4 sm:p-6 md:p-8">
      <div className="mx-auto max-w-5xl space-y-6">
        <header className="flex flex-col gap-2 sm:flex-row sm:items-center sm:justify-between">
          <h1 className="text-2xl font-semibold">Customer Q&A Chatbot</h1>
          <div className="flex items-center gap-2">
            <input
              ref={fileInputRef}
              className="hidden"
              type="file"
              accept=".xlsx,.xls"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (f) handleFile(f);
              }}
            />
            <button className="btn" onClick={() => fileInputRef.current?.click()}>Upload Excel</button>
            <input
              className="input w-72"
              placeholder="Optional: OpenAI API Key"
              value={apiKey}
              onChange={(e) => setApiKey(e.target.value)}
            />
          </div>
        </header>

        {uploadInfo && <p className="text-sm text-gray-600 dark:text-gray-300">{uploadInfo}</p>}

        {headers.length > 0 && (
          <div className="card p-4">
            <div className="overflow-x-auto text-sm">
              <div className="font-medium mb-2">Detected headers</div>
              <div className="flex flex-wrap gap-2">
                {headers.map((h) => (
                  <span key={h} className="rounded bg-gray-100 dark:bg-gray-700 px-2 py-1">{h}</span>
                ))}
              </div>
            </div>
          </div>
        )}

        <div className="card p-4 h-[60vh] flex flex-col">
          <div className="flex-1 overflow-auto space-y-3 pr-1">
            {messages.map((m) => (
              <div key={m.id} className={m.role === 'user' ? 'text-right' : 'text-left'}>
                <div
                  className={
                    'inline-block max-w-[85%] rounded-lg px-3 py-2 whitespace-pre-wrap ' +
                    (m.role === 'user'
                      ? 'bg-blue-600 text-white'
                      : 'bg-gray-100 dark:bg-gray-700')
                  }
                >
                  {m.content}
                </div>
              </div>
            ))}
          </div>

          <AskBar onAsk={onAsk} />
        </div>
      </div>
    </div>
  );
};

const AskBar: React.FC<{ onAsk: (q: string) => void }> = ({ onAsk }) => {
  const [q, setQ] = useState('');
  return (
    <form
      className="mt-4 flex items-center gap-2"
      onSubmit={(e) => {
        e.preventDefault();
        if (!q.trim()) return;
        onAsk(q.trim());
        setQ('');
      }}
    >
      <input
        className="input flex-1"
        placeholder="Ask about customers, e.g., appointment for John Doe?"
        value={q}
        onChange={(e) => setQ(e.target.value)}
      />
      <button className="btn" type="submit">Ask</button>
    </form>
  );
};

export default App;
