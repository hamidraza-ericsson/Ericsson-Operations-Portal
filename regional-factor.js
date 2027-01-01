// ============================================================================
// ERICSSON OPERATIONS EXECUTIVE PORTAL — REGIONAL FACTOR & GPS DISTANCE ENGINE
// Exact Zones A - I Regional Multiplier Table + 19-Item E2E BOQ Rate Card
// Supports Place Name lookup (80+ Pakistan cities/Sindh/DG Khan areas),
// GPS Coordinates (Lat, Lon), live Haversine distance, Zone & Applicability,
// Bulk Paste multi-site calculator & Saved Regional Register.
// ============================================================================

window.PortalRegional = (function () {
  const HUBS = {
    hyderabad: { name: 'Hyderabad City', lat: 25.3960, lon: 68.3578 },
    sukkur:    { name: 'Sukkur City',    lat: 27.7052, lon: 68.8574 },
    karachi:   { name: 'Karachi City',   lat: 24.8607, lon: 67.0011 },
    dgkhan:    { name: 'DG Khan City',   lat: 30.0489, lon: 70.6455 },
    islamabad: { name: 'Islamabad',      lat: 33.6844, lon: 73.0479 }
  };

  const ZONES = [
    { zone: 'A',   factor: 1.0, def: 'Islamabad and complete Punjab Province, Karachi City, Hyderabad City' },
    { zone: 'B',   factor: 1.1, def: 'Outside Hyderabad City within 100 KM' },
    { zone: 'C',   factor: 1.2, def: 'Outside Hyderabad City 100-200 KM' },
    { zone: 'C-1', factor: 1.3, def: 'Interior Sindh (Sukkur within 20KM 10% / 20-100KM 20% / Beyond 100KM 30%)' },
    { zone: 'D',   factor: 1.3, def: 'Hyderabad City Beyond 200 KM' },
    { zone: 'E',   factor: 1.1, def: 'Interior Sindh Sukkur City within 20 KM' },
    { zone: 'F',   factor: 1.2, def: 'Interior Sindh Sukkur City within 20 KM - 100 KM' },
    { zone: 'G',   factor: 1.3, def: 'DG Khan Surrounding areas (e.g. Sakhi Sarwar, Fort Munroe, Taunsa) — DG Khan City not inclusive' },
    { zone: 'H',   factor: 1.3, def: 'Interior Sindh Sukkur City outside 100 KM' },
    { zone: 'I',   factor: 1.3, def: 'USF Area (Material Transportation 4x4/Mule Tracks as per Quote separately)' }
  ];

  const BOQ_ITEMS = [
    { id: 1,  item: 'I&C Package 1: New MW 1+0 up to 0.9m', rate: 60000 },
    { id: 2,  item: 'I&C Package 2 - New MW 1+0 1.2m - 1.8m', rate: 75500 },
    { id: 3,  item: 'I&C Package 4 - New MW 1+1/2+0/4+0 up to 0.9m', rate: 76000 },
    { id: 4,  item: 'I&C Package 5 - New MW 1+1/2+0/4+0 1.2m - 1.8m', rate: 88000 },
    { id: 5,  item: 'I&C Package 5 - New MW 1+1 SD up to 0.9m', rate: 102000 },
    { id: 6,  item: 'I&C Package 6 - New MW 1+1 SD 1.2m - 1.8m', rate: 118000 },
    { id: 7,  item: 'I&C Package 7 - New MW 2+2SD/4+4SD up to 0.9m', rate: 108000 },
    { id: 8,  item: 'I&C Package 8 - New MW 2+2SD/4+4SD 1.2m - 1.8m', rate: 125000 },
    { id: 9,  item: 'Dismantling Package 1 - MW Antenna up to 0.9m', rate: 28000 },
    { id: 10, item: 'Dismantling Package 2 - MW Antenna 1.2m - 1.8m and over', rate: 35000 },
    { id: 11, item: 'Dismantling Package 4 - MW SD/2 Antenna up to 0.9m', rate: 35000 },
    { id: 12, item: 'Dismantling Package 5 - MW SD/2 Antenna 1.2m - 1.8m', rate: 59000 },
    { id: 13, item: 'Link Upgrade 1 - IDU Link Upgrade (MMU upgrade) per Link', rate: 14500 },
    { id: 14, item: 'Link Upgrade 2 - ODU Link Upgrade (RAU Addition/swap) per Link', rate: 33500 },
    { id: 15, item: 'Link Upgrade 3 - HW Upgrade without Antenna Change per Link', rate: 33500 },
    { id: 16, item: 'Link Upgrade 4 - SW Upgrade per Link', rate: 8983 },
    { id: 17, item: 'TMR', rate: 17500 },
    { id: 18, item: 'Antenna change 02 per link, antenna size up to 0.9m', rate: 58000 },
    { id: 19, item: 'Antenna change 02 per link, antenna size 1.2m - 1.8m', rate: 73000 }
  ];

  // Built-in Pakistan Telecom Site Places Directory (City/Town -> Lat, Lon, Belt)
  const PLACES = [
    // Zone A Cities & Punjab
    { name: 'Karachi', lat: 24.8607, lon: 67.0011, belt: 'zoneA' },
    { name: 'Hyderabad', lat: 25.3960, lon: 68.3578, belt: 'zoneA' },
    { name: 'Islamabad', lat: 33.6844, lon: 73.0479, belt: 'zoneA' },
    { name: 'Rawalpindi', lat: 33.5651, lon: 73.0169, belt: 'zoneA' },
    { name: 'Lahore', lat: 31.5204, lon: 74.3587, belt: 'zoneA' },
    { name: 'Multan', lat: 30.1575, lon: 71.5249, belt: 'zoneA' },
    { name: 'Faisalabad', lat: 31.4504, lon: 73.1350, belt: 'zoneA' },
    { name: 'Bahawalpur', lat: 29.3956, lon: 71.6836, belt: 'zoneA' },
    { name: 'Rahim Yar Khan', lat: 28.4202, lon: 70.2952, belt: 'zoneA' },
    { name: 'Sadiqabad', lat: 28.3062, lon: 70.1307, belt: 'zoneA' },
    { name: 'DG Khan City', lat: 30.0489, lon: 70.6455, belt: 'zoneA' },
    { name: 'Muzaffargarh', lat: 30.0703, lon: 71.1933, belt: 'zoneA' },
    { name: 'Rajanpur', lat: 29.1035, lon: 70.3250, belt: 'zoneA' },
    { name: 'Layyah', lat: 30.9613, lon: 70.9390, belt: 'zoneA' },
    { name: 'Khanewal', lat: 30.3017, lon: 71.9321, belt: 'zoneA' },
    { name: 'Vehari', lat: 30.0445, lon: 72.3556, belt: 'zoneA' },
    { name: 'Sahiwal', lat: 30.6682, lon: 73.1114, belt: 'zoneA' },
    { name: 'Okara', lat: 30.8081, lon: 73.4458, belt: 'zoneA' },
    { name: 'Bahawalnagar', lat: 29.9987, lon: 73.2536, belt: 'zoneA' },
    { name: 'Sialkot', lat: 32.4945, lon: 74.5229, belt: 'zoneA' },
    { name: 'Gujranwala', lat: 32.1877, lon: 74.1945, belt: 'zoneA' },
    { name: 'Sargodha', lat: 32.0836, lon: 72.6711, belt: 'zoneA' },
    { name: 'Jhang', lat: 31.2681, lon: 72.3181, belt: 'zoneA' },
    { name: 'Lodhran', lat: 29.5339, lon: 71.6324, belt: 'zoneA' },
    { name: 'Pakpattan', lat: 30.3410, lon: 73.3866, belt: 'zoneA' },
    { name: 'Mianwali', lat: 32.5839, lon: 71.5370, belt: 'zoneA' },
    { name: 'Bhakkar', lat: 31.6253, lon: 71.0657, belt: 'zoneA' },
    { name: 'Chakwal', lat: 32.9328, lon: 72.8630, belt: 'zoneA' },
    { name: 'Jhelum', lat: 32.9425, lon: 73.7257, belt: 'zoneA' },
    { name: 'Gujrat', lat: 32.5731, lon: 74.0750, belt: 'zoneA' },
    // Zone G: DG Khan Surrounding Areas (DG Khan City NOT inclusive)
    { name: 'Sakhi Sarwar', lat: 29.9912, lon: 70.3125, belt: 'dgkSurr' },
    { name: 'Fort Munroe', lat: 29.9278, lon: 69.9850, belt: 'dgkSurr' },
    { name: 'Fort Manru', lat: 29.9278, lon: 69.9850, belt: 'dgkSurr' },
    { name: 'Taunsa', lat: 30.7048, lon: 70.6505, belt: 'dgkSurr' },
    { name: 'Tonsa', lat: 30.7048, lon: 70.6505, belt: 'dgkSurr' },
    { name: 'Rakhi Gaaj', lat: 29.9550, lon: 70.1150, belt: 'dgkSurr' },
    { name: 'Vehova', lat: 31.1325, lon: 70.5125, belt: 'dgkSurr' },
    { name: 'Koh-e-Suleman', lat: 30.1800, lon: 70.0500, belt: 'dgkSurr' },
    // Lower / Central Sindh (Hyderabad Reference Hub -> Zones B, C, D)
    { name: 'Kotri', lat: 25.3657, lon: 68.3083, belt: 'hyderabad' },
    { name: 'Jamshoro', lat: 25.4304, lon: 68.2809, belt: 'hyderabad' },
    { name: 'Matiari', lat: 25.5971, lon: 68.4467, belt: 'hyderabad' },
    { name: 'Hala', lat: 25.8146, lon: 68.4220, belt: 'hyderabad' },
    { name: 'Tando Allahyar', lat: 25.4605, lon: 68.7195, belt: 'hyderabad' },
    { name: 'Tando Adam', lat: 25.7682, lon: 68.6620, belt: 'hyderabad' },
    { name: 'Tando Muhammad Khan', lat: 25.1239, lon: 68.5389, belt: 'hyderabad' },
    { name: 'Mirpurkhas', lat: 25.5276, lon: 69.0126, belt: 'hyderabad' },
    { name: 'Sanghar', lat: 26.0466, lon: 68.9481, belt: 'hyderabad' },
    { name: 'Shahdadpur', lat: 25.9254, lon: 68.6228, belt: 'hyderabad' },
    { name: 'Umerkot', lat: 25.3616, lon: 69.7362, belt: 'hyderabad' },
    { name: 'Kunri', lat: 25.1787, lon: 69.5697, belt: 'hyderabad' },
    { name: 'Badin', lat: 24.6560, lon: 68.8370, belt: 'hyderabad' },
    { name: 'Matli', lat: 25.0429, lon: 68.6559, belt: 'hyderabad' },
    { name: 'Thatta', lat: 24.7475, lon: 67.9235, belt: 'hyderabad' },
    { name: 'Sujawal', lat: 24.6064, lon: 68.0725, belt: 'hyderabad' },
    { name: 'Nawabshah', lat: 26.2442, lon: 68.4100, belt: 'hyderabad' },
    { name: 'Sakrand', lat: 26.1384, lon: 68.2744, belt: 'hyderabad' },
    { name: 'Mithi', lat: 24.7337, lon: 69.7967, belt: 'hyderabad' },
    { name: 'Islamkot', lat: 24.6997, lon: 70.1770, belt: 'hyderabad' },
    { name: 'Nagarparkar', lat: 24.3572, lon: 70.7556, belt: 'hyderabad' },
    { name: 'Sehwan', lat: 26.4249, lon: 67.8613, belt: 'hyderabad' },
    { name: 'Dadu', lat: 26.7319, lon: 67.7750, belt: 'hyderabad' },
    // Interior Sindh / Sukkur Reference Hub -> Zones E, F, H
    { name: 'Sukkur', lat: 27.7052, lon: 68.8574, belt: 'sukkur' },
    { name: 'Rohri', lat: 27.6920, lon: 68.8950, belt: 'sukkur' },
    { name: 'Pano Aqil', lat: 27.8562, lon: 69.1111, belt: 'sukkur' },
    { name: 'Khairpur', lat: 27.5295, lon: 68.7592, belt: 'sukkur' },
    { name: 'Ranipur', lat: 27.2872, lon: 68.5062, belt: 'sukkur' },
    { name: 'Gambhat', lat: 27.3517, lon: 68.5215, belt: 'sukkur' },
    { name: 'Moro', lat: 26.6632, lon: 68.0002, belt: 'sukkur' },
    { name: 'Naushahro Feroze', lat: 26.8401, lon: 68.1227, belt: 'sukkur' },
    { name: 'Kandiaro', lat: 27.0592, lon: 68.2102, belt: 'sukkur' },
    { name: 'Shikarpur', lat: 27.9556, lon: 68.6382, belt: 'sukkur' },
    { name: 'Larkana', lat: 27.5590, lon: 68.2120, belt: 'sukkur' },
    { name: 'Ratodero', lat: 27.8023, lon: 68.2890, belt: 'sukkur' },
    { name: 'Qambar', lat: 27.5875, lon: 68.0007, belt: 'sukkur' },
    { name: 'Shahdadkot', lat: 27.8473, lon: 67.9068, belt: 'sukkur' },
    { name: 'Mehar', lat: 27.1803, lon: 67.8205, belt: 'sukkur' },
    { name: 'Jacobabad', lat: 28.2819, lon: 68.4376, belt: 'sukkur' },
    { name: 'Thul', lat: 28.2403, lon: 68.7755, belt: 'sukkur' },
    { name: 'Kandhkot', lat: 28.2457, lon: 69.1797, belt: 'sukkur' },
    { name: 'Kashmore', lat: 28.4326, lon: 69.5836, belt: 'sukkur' },
    { name: 'Ghotki', lat: 28.0060, lon: 69.3161, belt: 'sukkur' },
    { name: 'Mirpur Mathelo', lat: 28.0214, lon: 69.5491, belt: 'sukkur' },
    { name: 'Daharki', lat: 28.0462, lon: 69.6962, belt: 'sukkur' },
    { name: 'Ubauro', lat: 28.1650, lon: 69.7311, belt: 'sukkur' }
  ];

  function toRad(deg) { return (deg * Math.PI) / 180; }

  function haversineKm(lat1, lon1, lat2, lon2) {
    if (!isFinite(lat1) || !isFinite(lon1) || !isFinite(lat2) || !isFinite(lon2)) return null;
    const dLat = toRad(lat2 - lat1);
    const dLon = toRad(lon2 - lon1);
    const a = Math.sin(dLat / 2) ** 2 + Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) * Math.sin(dLon / 2) ** 2;
    const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(Math.max(0, 1 - a)));
    return Math.round(6371 * c * 10) / 10;
  }

  function parseCoordsText(txt) {
    const m = String(txt || '').match(/(-?\d+(?:\.\d+)?)\s*[,;\s]\s*(-?\d+(?:\.\d+)?)/);
    if (!m) return null;
    const lat = Number(m[1]), lon = Number(m[2]);
    if (lat >= -90 && lat <= 90 && lon >= -180 && lon <= 180) return { lat, lon };
    return null;
  }

  function lookupPlace(name) {
    const q = String(name || '').trim().toLowerCase();
    if (!q) return null;
    const exact = PLACES.find(p => p.name.toLowerCase() === q);
    if (exact) return exact;
    return PLACES.find(p => p.name.toLowerCase().includes(q) || q.includes(p.name.toLowerCase())) || null;
  }

  function formatDuration(sec) {
    if (sec === null || sec === undefined || !isFinite(sec)) return '—';
    const mins = Math.max(1, Math.round(sec / 60));
    if (mins < 60) return `${mins} min`;
    const h = Math.floor(mins / 60);
    const m = mins % 60;
    return m > 0 ? `${h}h ${m}m` : `${h}h`;
  }

  function detectNearestOfflinePlace(lat, lon) {
    if (!isFinite(lat) || !isFinite(lon)) return null;
    let best = null;
    let bestKm = Infinity;
    for (const p of PLACES) {
      const d = haversineKm(lat, lon, p.lat, p.lon);
      if (d !== null && d < bestKm) {
        bestKm = d;
        best = p;
      }
    }
    return best ? { ...best, distKm: bestKm } : null;
  }

  function buildEstimatedRoadMetrics(lat, lon) {
    const est = (hub) => {
      const air = haversineKm(lat, lon, hub.lat, hub.lon);
      if (air === null) return { km: null, durationSec: null, timeText: '—' };
      const km = Math.round(air * 1.25 * 10) / 10;
      const durationSec = Math.round((km / 55) * 3600);
      return { km, durationSec, timeText: formatDuration(durationSec) };
    };
    return {
      source: 'est',
      hyderabad: est(HUBS.hyderabad),
      sukkur: est(HUBS.sukkur),
      karachi: est(HUBS.karachi),
      dgkhan: est(HUBS.dgkhan)
    };
  }

  async function reverseGeocodeOnline(lat, lon) {
    const url = `https://nominatim.openstreetmap.org/reverse?format=jsonv2&lat=${encodeURIComponent(lat)}&lon=${encodeURIComponent(lon)}&zoom=14&addressdetails=1`;
    const res = await fetch(url, { headers: { Accept: 'application/json' } });
    if (!res.ok) throw new Error('Reverse geocode unavailable');
    const data = await res.json();
    const addr = data.address || {};
    const locality = addr.city || addr.town || addr.village || addr.suburb || addr.hamlet || addr.municipality || addr.county || '';
    const district = addr.state_district || addr.county || '';
    const state = addr.state || '';
    const parts = [locality, district, state].filter((v, i, arr) => v && arr.indexOf(v) === i);
    const shortName = parts.slice(0, 2).join(', ') || (data.display_name ? data.display_name.split(',').slice(0, 2).join(', ').trim() : '');
    return {
      placeName: shortName || locality || 'Unknown Location',
      fullAddress: data.display_name || shortName,
      province: state
    };
  }

  async function fetchRoadDistancesAndTimes(lat, lon) {
    const coords = [
      `${lon},${lat}`,
      `${HUBS.hyderabad.lon},${HUBS.hyderabad.lat}`,
      `${HUBS.sukkur.lon},${HUBS.sukkur.lat}`,
      `${HUBS.karachi.lon},${HUBS.karachi.lat}`,
      `${HUBS.dgkhan.lon},${HUBS.dgkhan.lat}`
    ].join(';');
    const url = `https://router.project-osrm.org/table/v1/driving/${coords}?sources=0&destinations=1;2;3;4&annotations=distance,duration`;
    const res = await fetch(url, { headers: { Accept: 'application/json' } });
    if (!res.ok) throw new Error('OSRM road routing unavailable');
    const data = await res.json();
    if (!data || data.code !== 'Ok' || !data.distances || !data.distances[0]) {
      throw new Error('No driving route found');
    }
    const dists = data.distances[0];
    const durs = (data.durations && data.durations[0]) || [];
    const pack = (idx) => {
      const m = dists[idx];
      const s = durs[idx];
      if (m === null || m === undefined || !isFinite(m)) return { km: null, durationSec: null, timeText: 'No Road' };
      const km = Math.round((m / 1000) * 10) / 10;
      return { km, durationSec: s, timeText: formatDuration(s) };
    };
    return {
      source: 'road',
      hyderabad: pack(0),
      sukkur: pack(1),
      karachi: pack(2),
      dgkhan: pack(3)
    };
  }

  async function detectPlaceAndRoute(lat, lon) {
    const fLat = Number(lat), fLon = Number(lon);
    if (!isFinite(fLat) || !isFinite(fLon)) throw new Error('Valid Latitude & Longitude required');

    const [geoRes, roadRes] = await Promise.allSettled([
      reverseGeocodeOnline(fLat, fLon),
      fetchRoadDistancesAndTimes(fLat, fLon)
    ]);

    const offlineNear = detectNearestOfflinePlace(fLat, fLon);
    let placeName = '';
    let fullAddress = '';
    let placeSource = 'offline';
    if (geoRes.status === 'fulfilled' && geoRes.value && geoRes.value.placeName) {
      placeName = geoRes.value.placeName;
      fullAddress = geoRes.value.fullAddress;
      placeSource = 'online';
    } else if (offlineNear) {
      placeName = offlineNear.distKm <= 8 ? offlineNear.name : `Near ${offlineNear.name} (${offlineNear.distKm} km)`;
      fullAddress = placeName;
    }

    let roadMetrics;
    if (roadRes.status === 'fulfilled' && roadRes.value) {
      roadMetrics = roadRes.value;
    } else {
      roadMetrics = buildEstimatedRoadMetrics(fLat, fLon);
    }

    return {
      lat: Number(fLat.toFixed(5)),
      lon: Number(fLon.toFixed(5)),
      placeName,
      fullAddress,
      placeSource,
      roadMetrics
    };
  }

  function calculateSiteApplicability({ siteId, place, lat, lon, mode, boqItem, qty, roadMetrics }) {
    let fLat = (lat !== '' && lat !== null && lat !== undefined) ? Number(lat) : NaN;
    let fLon = (lon !== '' && lon !== null && lon !== undefined) ? Number(lon) : NaN;
    let matchedPlace = null;

    // Allow pasting "25.5234, 68.9123" directly into the Place box!
    if ((isNaN(fLat) || isNaN(fLon)) && place) {
      const fromTxt = parseCoordsText(place);
      if (fromTxt) {
        fLat = fromTxt.lat;
        fLon = fromTxt.lon;
      } else {
        matchedPlace = lookupPlace(place);
        if (matchedPlace) {
          fLat = matchedPlace.lat;
          fLon = matchedPlace.lon;
        }
      }
    } else if (place) {
      matchedPlace = lookupPlace(place);
    }

    const hasCoords = isFinite(fLat) && isFinite(fLon);
    const airHyd = hasCoords ? haversineKm(fLat, fLon, HUBS.hyderabad.lat, HUBS.hyderabad.lon) : null;
    const airSuk = hasCoords ? haversineKm(fLat, fLon, HUBS.sukkur.lat, HUBS.sukkur.lon) : null;
    const airKhi = hasCoords ? haversineKm(fLat, fLon, HUBS.karachi.lat, HUBS.karachi.lon) : null;
    const airDgk = hasCoords ? haversineKm(fLat, fLon, HUBS.dgkhan.lat, HUBS.dgkhan.lon) : null;

    // Use real OSRM road distance when available; otherwise Haversine + estimated travel time
    const rm = (roadMetrics && roadMetrics.hyderabad) ? roadMetrics : (hasCoords ? buildEstimatedRoadMetrics(fLat, fLon) : null);
    const isRealRoad = !!(roadMetrics && roadMetrics.source === 'road');

    const dHyd = isRealRoad && rm.hyderabad.km !== null ? rm.hyderabad.km : airHyd;
    const dSuk = isRealRoad && rm.sukkur.km !== null ? rm.sukkur.km : airSuk;
    const dKhi = isRealRoad && rm.karachi.km !== null ? rm.karachi.km : airKhi;
    const dDgk = isRealRoad && rm.dgkhan.km !== null ? rm.dgkhan.km : airDgk;

    const hydTime = rm ? rm.hyderabad.timeText : '—';
    const sukTime = rm ? rm.sukkur.timeText : '—';
    const khiTime = rm ? rm.karachi.timeText : '—';
    const dgkTime = rm ? rm.dgkhan.timeText : '—';

    // Nearest Designated Hub
    let nearestHub = '—', nearestKm = null, nearestTime = '—', mapsUrl = '';
    if (hasCoords) {
      const candidates = [
        { key: 'hyderabad', label: 'Hyderabad', km: dHyd, time: hydTime, hub: HUBS.hyderabad },
        { key: 'sukkur', label: 'Sukkur', km: dSuk, time: sukTime, hub: HUBS.sukkur },
        { key: 'karachi', label: 'Karachi', km: dKhi, time: khiTime, hub: HUBS.karachi },
        { key: 'dgkhan', label: 'DG Khan', km: dDgk, time: dgkTime, hub: HUBS.dgkhan }
      ].filter(c => c.km !== null).sort((a, b) => a.km - b.km);
      if (candidates.length) {
        nearestHub = candidates[0].label;
        nearestKm = candidates[0].km;
        nearestTime = candidates[0].time;
        mapsUrl = `https://www.google.com/maps/dir/?api=1&origin=${candidates[0].hub.lat},${candidates[0].hub.lon}&destination=${fLat},${fLon}&travelmode=driving`;
      }
    }

    const pLow = String(place || '').toLowerCase();
    const m = mode || 'Auto';
    let zone = 'A';
    let reason = 'Islamabad / Punjab / Karachi / Hyderabad City (Base Rate)';
    const distTag = isRealRoad ? 'Road' : 'Air';

    if (m === 'USF Area' || pLow.includes('usf')) {
      zone = 'I';
      reason = 'USF Area (+30% — 4x4/Mule Transportation quote separately)';
    } else if (m === 'Zone C-1 (Interior Sindh)') {
      zone = 'C-1';
      reason = 'Zone C-1 — Interior Sindh (+30% Multiplier)';
    } else if (m === 'DG Khan Surrounding' ||
               (matchedPlace && matchedPlace.belt === 'dgkSurr') ||
               /sakhi|fort\s*m|taunsa|tonsa|rakhi\s*gaaj|vehova|koh-e-suleman/i.test(pLow)) {
      zone = 'G';
      reason = `DG Khan Surrounding Area (${dDgk ?? '-'} KM ${distTag}, ${dgkTime}) — DG Khan City excluded`;
    } else if (m === 'Punjab / Islamabad' || m === 'Karachi / Hyderabad City') {
      zone = 'A';
      reason = 'Zone A — Islamabad / Punjab / Karachi / Hyderabad City (Base Rate)';
    } else if (m === 'Interior Sindh (Sukkur)') {
      if (dSuk === null || dSuk <= 20) { zone = 'E'; reason = `Interior Sindh Sukkur <= 20 KM (${dSuk ?? 0} KM ${distTag}, ${sukTime})`; }
      else if (dSuk <= 100) { zone = 'F'; reason = `Interior Sindh Sukkur 20-100 KM (${dSuk} KM ${distTag}, ${sukTime})`; }
      else { zone = 'H'; reason = `Interior Sindh Sukkur > 100 KM (${dSuk} KM ${distTag}, ${sukTime})`; }
    } else if (m === 'Outside Hyderabad') {
      if (dHyd !== null && dHyd <= 15) { zone = 'A'; reason = `Hyderabad City Core (${dHyd} KM ${distTag}, ${hydTime})`; }
      else if (dHyd === null || dHyd <= 100) { zone = 'B'; reason = `Outside Hyderabad <= 100 KM (${dHyd ?? 0} KM ${distTag}, ${hydTime})`; }
      else if (dHyd <= 200) { zone = 'C'; reason = `Outside Hyderabad 100-200 KM (${dHyd} KM ${distTag}, ${hydTime})`; }
      else { zone = 'D'; reason = `Outside Hyderabad > 200 KM (${dHyd} KM ${distTag}, ${hydTime})`; }
    } else {
      // AUTO mode
      if (matchedPlace && matchedPlace.belt === 'zoneA') {
        zone = 'A';
        reason = `${matchedPlace.name} — Zone A Base Rate`;
      } else if (hasCoords) {
        if (dKhi <= 35) { zone = 'A'; reason = `Karachi City (${dKhi} KM ${distTag}, ${khiTime})`; }
        else if (dHyd <= 18) { zone = 'A'; reason = `Hyderabad City (${dHyd} KM ${distTag}, ${hydTime})`; }
        else if (airDgk > 12 && airDgk <= 95 && fLon < 70.75 && fLat >= 29.4 && fLat <= 31.0) {
          zone = 'G'; reason = `DG Khan Surrounding Belt (${dDgk} KM ${distTag}, ${dgkTime})`;
        } else if (fLat >= 28.5) {
          zone = 'A'; reason = 'Punjab / Islamabad Region (Zone A Base Rate)';
        } else if ((matchedPlace && matchedPlace.belt === 'sukkur') || dSuk < dHyd) {
          if (dSuk <= 20) { zone = 'E'; reason = `Interior Sindh Sukkur <= 20 KM (${dSuk} KM ${distTag}, ${sukTime})`; }
          else if (dSuk <= 100) { zone = 'F'; reason = `Interior Sindh Sukkur 20-100 KM (${dSuk} KM ${distTag}, ${sukTime})`; }
          else { zone = 'H'; reason = `Interior Sindh Sukkur > 100 KM (${dSuk} KM ${distTag}, ${sukTime})`; }
        } else {
          if (dHyd <= 100) { zone = 'B'; reason = `Outside Hyderabad <= 100 KM (${dHyd} KM ${distTag}, ${hydTime})`; }
          else if (dHyd <= 200) { zone = 'C'; reason = `Outside Hyderabad 100-200 KM (${dHyd} KM ${distTag}, ${hydTime})`; }
          else { zone = 'D'; reason = `Outside Hyderabad > 200 KM (${dHyd} KM ${distTag}, ${hydTime})`; }
        }
      }
    }

    const zObj = ZONES.find(z => z.zone === zone) || ZONES[0];
    const factor = zObj.factor;
    const applicable = factor > 1 ? `Applicable (+${Math.round((factor - 1) * 100)}%)` : 'Base Rate (No Uplift)';

    const boqObj = BOQ_ITEMS.find(b => b.item === boqItem) || BOQ_ITEMS[0];
    const q = Math.max(1, Number(qty) || 1);
    const baseRate = boqObj ? boqObj.rate : 0;
    const baseTotal = baseRate * q;
    const finalAmount = Math.round(baseTotal * factor);
    const upliftAmount = finalAmount - baseTotal;

    return {
      siteId: String(siteId || '').trim(),
      place: String(place || '').trim() || (hasCoords ? `${fLat.toFixed(4)}, ${fLon.toFixed(4)}` : '-'),
      lat: hasCoords ? Number(fLat.toFixed(5)) : '',
      lon: hasCoords ? Number(fLon.toFixed(5)) : '',
      mode: m,
      boqItem: boqObj ? boqObj.item : '',
      qty: q,
      dHyd, dSuk, dKhi, dDgk,
      hydTime, sukTime, khiTime, dgkTime,
      roadSource: isRealRoad ? 'Road' : (hasCoords ? 'Est.' : ''),
      nearestHub, nearestKm, nearestTime, mapsUrl,
      zone,
      factor,
      applicable,
      reason,
      baseRate,
      baseTotal,
      upliftAmount,
      finalAmount
    };
  }

  async function geocodePlaceOnline(query) {
    const q = String(query || '').trim();
    if (!q) return null;
    const url = `https://nominatim.openstreetmap.org/search?format=json&limit=1&countrycodes=pk&q=${encodeURIComponent(q)}`;
    const res = await fetch(url, { headers: { Accept: 'application/json' } });
    if (!res.ok) throw new Error('Geocoding service unavailable');
    const data = await res.json();
    if (!Array.isArray(data) || !data.length) return null;
    return {
      lat: Number(Number(data[0].lat).toFixed(5)),
      lon: Number(Number(data[0].lon).toFixed(5)),
      displayName: data[0].display_name || q
    };
  }

  const ZONE_MODES = [
    'Auto',
    'Karachi / Hyderabad City',
    'Punjab / Islamabad',
    'Outside Hyderabad',
    'Interior Sindh (Sukkur)',
    'Zone C-1 (Interior Sindh)',
    'DG Khan Surrounding',
    'USF Area'
  ];

  return {
    HUBS,
    ZONES,
    BOQ_ITEMS,
    PLACES,
    ZONE_MODES,
    haversineKm,
    formatDuration,
    parseCoordsText,
    lookupPlace,
    detectNearestOfflinePlace,
    geocodePlaceOnline,
    reverseGeocodeOnline,
    fetchRoadDistancesAndTimes,
    detectPlaceAndRoute,
    calculateSiteApplicability
  };
})();
