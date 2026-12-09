function plainText(value) {
  return String(value || '')
    .replace(/<[^>]*>/g, ' ')
    .replace(/&amp;/g, '&')
    .replace(/&quot;/g, '"')
    .replace(/&#39;|&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/\s+/g, ' ')
    .trim();
}

async function toDataUrl(response, blob) {
  const contentType = (response.headers.get('content-type') || blob.type || '').split(';')[0].trim();
  if (!contentType.startsWith('image/')) {
    throw new Error('The image service returned a non-image file.');
  }
  if (blob.size > 2 * 1024 * 1024) {
    throw new Error('The image service returned an image larger than 2 MB.');
  }

  const bytes = new Uint8Array(await blob.arrayBuffer());
  let binary = '';
  for (let offset = 0; offset < bytes.length; offset += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
  }
  return `data:${contentType};base64,${btoa(binary)}`;
}

export async function searchWikimediaImage(query, fetchImpl = fetch) {
  const searchTerm = String(query || '').trim().slice(0, 180);
  if (!searchTerm) throw new Error('A search phrase is required to find an image.');

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 15000);
  try {
    const url = new URL('https://commons.wikimedia.org/w/api.php');
    url.search = new URLSearchParams({
      action: 'query',
      generator: 'search',
      gsrsearch: searchTerm,
      gsrnamespace: '6',
      gsrlimit: '1',
      prop: 'imageinfo',
      iiprop: 'url|extmetadata',
      iiurlwidth: '960',
      format: 'json',
      origin: '*'
    });
    const searchResponse = await fetchImpl(url, { signal: controller.signal });
    if (!searchResponse.ok) throw new Error(`Wikimedia image search failed (${searchResponse.status}).`);

    const searchData = await searchResponse.json();
    const page = Object.values(searchData.query?.pages || {})
      .find((item) => item.imageinfo?.[0]?.thumburl);
    if (!page) return null;

    const imageInfo = page.imageinfo[0];
    const imageResponse = await fetchImpl(imageInfo.thumburl, { signal: controller.signal });
    if (!imageResponse.ok) throw new Error(`Image download failed (${imageResponse.status}).`);
    const blob = await imageResponse.blob();
    const src = await toDataUrl(imageResponse, blob);
    const metadata = imageInfo.extmetadata || {};
    return {
      src,
      alt: plainText(metadata.ImageDescription?.value || page.title.replace(/^File:/, '')).slice(0, 180),
      title: plainText(page.title.replace(/^File:/, '')),
      source: imageInfo.descriptionurl || imageInfo.url || imageInfo.thumburl,
      artist: plainText(metadata.Artist?.value),
      license: plainText(metadata.LicenseShortName?.value || metadata.License?.value)
    };
  } catch (error) {
    if (error.name === 'AbortError') throw new Error('Image search timed out after 15 seconds.');
    throw error;
  } finally {
    clearTimeout(timeout);
  }
}
