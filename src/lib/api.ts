
const API_BASE = '/api';

async function request<T>(path: string, options: RequestInit = {}): Promise<T> {
  const res = await fetch(`${API_BASE}${path}`, {
    ...options,
    headers: {
      'Content-Type': 'application/json',
      ...options.headers,
    },
  });

  if (!res.ok) {
    const error = await res.json().catch(() => ({ error: 'Unknown error' }));
    throw new Error(error.error || error.message || 'API request failed');
  }

  return res.json();
}

export const api = {
  get: <T>(path: string) => request<T>(path),
  post: <T>(path: string, body: any) => request<T>(path, { method: 'POST', body: JSON.stringify(body) }),
  put: <T>(path: string, body: any) => request<T>(path, { method: 'PUT', body: JSON.stringify(body) }),
  delete: <T>(path: string) => request<T>(path, { method: 'DELETE' }),
  
  // Generic CRUD helpers
  crud: (resource: string) => ({
    list: <T>() => request<T[]>(`/${resource}`),
    get: <T>(id: string | number) => request<T>(`/${resource}/${id}`),
    create: <T>(data: any) => request<T>(`/${resource}`, { method: 'POST', body: JSON.stringify(data) }),
    update: <T>(id: string | number, data: any) => request<T>(`/${resource}/${id}`, { method: 'PUT', body: JSON.stringify(data) }),
    delete: (id: string | number) => request(`/${resource}/${id}`, { method: 'DELETE' }),
  })
};
