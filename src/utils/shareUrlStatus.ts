export type ShareProbeReason =
  | 'ok'
  | 'auth_required'
  | 'not_published'
  | 'http_error'
  | 'network_error'
  | 'no_url';

export interface ShareProbeResult {
  url: string;
  reachable: boolean;
  status: number;
  reason: ShareProbeReason;
  redirectTarget?: string;
}

const AUTH_REDIRECT_PATTERN =
  /__cookie_check|accounts\.google\.com|aistudio\.google\.com|ServiceLogin|\/signin|\/login|\/oauth/i;

const AUTH_HTML_PATTERN =
  /__cookie_check|ServiceLogin|accounts\.google\.com\/ServiceLogin|Sign in - Google Accounts|Inicia sesión.*Google|Acceso restringido|Permission denied/i;

export function isAuthGateLocation(locationHeader: string | null | undefined): boolean {
  if (!locationHeader) return false;
  return AUTH_REDIRECT_PATTERN.test(locationHeader.trim());
}

export function isAuthGateHtml(htmlSnippet: string | null | undefined): boolean {
  if (!htmlSnippet) return false;
  return AUTH_HTML_PATTERN.test(htmlSnippet);
}

export function isAllowedRunAppCheckUrl(rawUrl: string): boolean {
  try {
    const parsed = new URL(rawUrl);
    if (parsed.protocol !== 'https:') return false;
    return /^[a-z0-9-]+\.[a-z0-9.-]+\.run\.app$/i.test(parsed.hostname);
  } catch {
    return false;
  }
}

export async function probePublicRunAppUrl(
  targetUrl: string,
  fetchFn: typeof fetch = fetch,
  timeoutMs: number = 5000
): Promise<ShareProbeResult> {
  let currentUrl = targetUrl;
  const maxRedirects = 3;

  try {
    for (let hop = 0; hop <= maxRedirects; hop++) {
      const probe = await fetchFn(currentUrl, {
        method: 'GET',
        redirect: 'manual',
        signal: AbortSignal.timeout(timeoutMs)
      });

      const status = probe.status;
      const location = probe.headers.get('location') || '';

      if (status >= 300 && status < 400) {
        if (isAuthGateLocation(location) || !location) {
          return {
            url: targetUrl,
            reachable: false,
            status,
            reason: 'auth_required',
            redirectTarget: location || undefined
          };
        }

        // Resolver redirección relativa si no apunta a auth; si apunta fuera de *.run.app o repite, cortar
        let nextUrl = '';
        try {
          nextUrl = new URL(location, currentUrl).toString();
        } catch {
          return {
            url: targetUrl,
            reachable: false,
            status,
            reason: 'http_error',
            redirectTarget: location
          };
        }

        if (isAuthGateLocation(nextUrl) || !isAllowedRunAppCheckUrl(nextUrl)) {
          return {
            url: targetUrl,
            reachable: false,
            status,
            reason: 'auth_required',
            redirectTarget: nextUrl
          };
        }

        currentUrl = nextUrl;
        continue;
      }

      if (status === 401 || status === 403) {
        return {
          url: targetUrl,
          reachable: false,
          status,
          reason: 'auth_required'
        };
      }

      if (status === 404) {
        return {
          url: targetUrl,
          reachable: false,
          status,
          reason: 'not_published'
        };
      }

      if (status >= 200 && status < 300) {
        const contentType = (probe.headers.get('content-type') || '').toLowerCase();
        if (contentType.includes('text/html')) {
          try {
            const snippet = (await probe.text()).slice(0, 8192);
            if (isAuthGateHtml(snippet)) {
              return {
                url: targetUrl,
                reachable: false,
                status,
                reason: 'auth_required'
              };
            }
          } catch {
            // Si no se pudo leer el cuerpo HTML, confiar en status 200 no redirigido
          }
        }
        return {
          url: targetUrl,
          reachable: true,
          status,
          reason: 'ok'
        };
      }

      return {
        url: targetUrl,
        reachable: false,
        status,
        reason: 'http_error'
      };
    }

    return {
      url: targetUrl,
      reachable: false,
      status: 302,
      reason: 'auth_required'
    };
  } catch {
    return {
      url: targetUrl,
      reachable: false,
      status: 0,
      reason: 'network_error'
    };
  }
}
