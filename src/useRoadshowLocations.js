import { useEffect, useState } from 'react';
export function useRoadshowLocations() {
  const [locations, setLocations] = useState([]), [error, setError] = useState(''), [loading, setLoading] = useState(true), [retry, setRetry] = useState(0);
  useEffect(() => {
    const controller = new AbortController(); let live = true;
    setLoading(true); setError('');
    fetch('/api/roadshow-locations', { cache: 'no-store', signal: controller.signal }).then(async response => {
      const body = await response.json();
      if (!response.ok || !body.ok || !Array.isArray(body.locations)) throw Error();
      if (live) setLocations(body.locations);
    }).catch(() => { if (live) { setLocations([]); setError('Roadshow locations could not be loaded. Please retry.'); } }).finally(() => { if (live) setLoading(false); });
    return () => { live = false; controller.abort(); };
  }, [retry]);
  return { locations, locationError: error, locationsLoading: loading, retryLocations: () => setRetry(v => v + 1) };
}
