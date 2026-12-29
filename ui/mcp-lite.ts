// Zero-dependency MCP Apps postMessage JSON-RPC 2.0 client (matches @modelcontextprotocol/ext-apps v1.7.5)
export const LATEST_PROTOCOL_VERSION = '2026-01-26';

export type HostContext = {
  theme?: 'light' | 'dark' | string;
  styles?: {
    variables?: Record<string, string | undefined>;
  };
  [key: string]: any;
};

export function applyDocumentTheme(theme: string): void {
  const root = document.documentElement;
  root.setAttribute('data-theme', theme);
  root.style.colorScheme = theme;
}

export function applyHostStyleVariables(
  vars: Record<string, string | undefined>,
  target: HTMLElement = document.documentElement,
): void {
  for (const [k, v] of Object.entries(vars)) {
    if (v !== undefined) target.style.setProperty(k, v);
  }
}

type PendingCall = {
  resolve: (value: any) => void;
  reject: (err: Error) => void;
  timer: number;
};

export class App {
  private _appInfo: { name: string; version: string };
  private _capabilities: Record<string, unknown>;
  private _hostContext: HostContext | undefined;
  private _nextId = 1;
  private _pending = new Map<number, PendingCall>();
  private _connected = false;
  private _listener: ((ev: MessageEvent) => void) | null = null;

  public ontoolinput?: (params: any) => void | Promise<void>;
  public ontoolresult?: (params: any) => void | Promise<void>;
  public onhostcontextchanged?: (params: any) => void | Promise<void>;

  constructor(appInfo: { name: string; version: string }, capabilities: Record<string, unknown> = {}) {
    this._appInfo = appInfo;
    this._capabilities = capabilities;
  }

  public getHostContext(): HostContext | undefined {
    return this._hostContext;
  }

  private _sendRaw(msg: Record<string, unknown>): void {
    window.parent.postMessage(msg, '*');
  }

  private _request(method: string, params?: Record<string, unknown>, timeoutMs = 120000): Promise<any> {
    const id = this._nextId++;
    return new Promise((resolve, reject) => {
      const timer = window.setTimeout(() => {
        this._pending.delete(id);
        reject(new Error(`MCP request timeout: ${method}`));
      }, timeoutMs);
      this._pending.set(id, { resolve, reject, timer });
      const payload: Record<string, unknown> = { jsonrpc: '2.0', id, method };
      if (params !== undefined) payload.params = params;
      this._sendRaw(payload);
    });
  }

  private _notify(method: string, params?: Record<string, unknown>): void {
    const payload: Record<string, unknown> = { jsonrpc: '2.0', method };
    if (params !== undefined) payload.params = params;
    this._sendRaw(payload);
  }

  public async connect(): Promise<void> {
    if (this._connected) return;
    this._connected = true;

    this._listener = (ev: MessageEvent) => {
      if (ev.source && ev.source !== window.parent) return;
      const msg = ev.data;
      if (!msg || typeof msg !== 'object' || msg.jsonrpc !== '2.0') return;

      // Response to an outgoing request
      if (msg.id !== undefined && ('result' in msg || 'error' in msg)) {
        const entry = this._pending.get(Number(msg.id));
        if (!entry) return;
        this._pending.delete(Number(msg.id));
        window.clearTimeout(entry.timer);
        if (msg.error) {
          entry.reject(new Error(msg.error?.message || JSON.stringify(msg.error)));
        } else {
          entry.resolve(msg.result);
        }
        return;
      }

      // Incoming host request
      if (msg.id !== undefined && typeof msg.method === 'string') {
        if (msg.method === 'ping' || msg.method === 'ui/resource-teardown') {
          this._sendRaw({ jsonrpc: '2.0', id: msg.id, result: {} });
        }
        return;
      }

      // Incoming host notification
      if (msg.method === 'ui/notifications/tool-input') {
        this.ontoolinput?.(msg.params);
      } else if (msg.method === 'ui/notifications/tool-result') {
        this.ontoolresult?.(msg.params);
      } else if (msg.method === 'ui/notifications/host-context-changed') {
        this._hostContext = { ...this._hostContext, ...(msg.params || {}) };
        this.onhostcontextchanged?.(msg.params);
      }
    };

    window.addEventListener('message', this._listener);

    try {
      const res = await this._request(
        'ui/initialize',
        {
          appCapabilities: this._capabilities,
          appInfo: this._appInfo,
          protocolVersion: LATEST_PROTOCOL_VERSION,
        },
        15000,
      );
      if (res && typeof res === 'object') {
        this._hostContext = res.hostContext;
      }
      this._notify('ui/notifications/initialized');
    } catch (err) {
      this._connected = false;
      if (this._listener) {
        window.removeEventListener('message', this._listener);
        this._listener = null;
      }
      throw err;
    }
  }

  public callServerTool(params: { name: string; arguments?: Record<string, unknown> }): Promise<any> {
    return this._request('tools/call', params);
  }

  public readServerResource(params: { uri: string }): Promise<any> {
    return this._request('resources/read', params);
  }
}
