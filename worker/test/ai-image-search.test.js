import assert from 'node:assert/strict';
import test from 'node:test';
import { searchWikimediaImage } from '../../ai-image-search.js';

test('finds and embeds a freely hosted image with attribution metadata', async () => {
  const calls = [];
  const fetchMock = async (input) => {
    calls.push(String(input));
    if (calls.length === 1) {
      return Response.json({
        query: {
          pages: {
            1: {
              title: 'File:City recycling.jpg',
              imageinfo: [{
                thumburl: 'https://upload.wikimedia.org/city.jpg',
                descriptionurl: 'https://commons.wikimedia.org/wiki/File:City_recycling.jpg',
                extmetadata: {
                  ImageDescription: { value: 'A city recycling center' },
                  Artist: { value: '<a>Jane Doe</a>' },
                  LicenseShortName: { value: 'CC BY-SA 4.0' }
                }
              }]
            }
          }
        }
      });
    }
    return new Response(new Uint8Array([0x89, 0x50, 0x4e, 0x47]), {
      headers: { 'Content-Type': 'image/png' }
    });
  };

  const image = await searchWikimediaImage('city recycling', fetchMock);
  assert.equal(image.alt, 'A city recycling center');
  assert.equal(image.artist, 'Jane Doe');
  assert.equal(image.license, 'CC BY-SA 4.0');
  assert.equal(image.source, 'https://commons.wikimedia.org/wiki/File:City_recycling.jpg');
  assert.match(image.src, /^data:image\/png;base64,/);
  assert.match(new URL(calls[0]).searchParams.get('gsrsearch'), /city recycling/);
});

test('returns null when the image search has no matches', async () => {
  const image = await searchWikimediaImage('no matching image', async () => Response.json({ query: { pages: {} } }));
  assert.equal(image, null);
});

test('rejects non-image downloads instead of embedding them', async () => {
  let callCount = 0;
  const fetchMock = async () => {
    callCount += 1;
    return callCount === 1
      ? Response.json({ query: { pages: { 1: { title: 'File:bad', imageinfo: [{ thumburl: 'https://example.test/not-image' }] } } } })
      : new Response('not an image', { headers: { 'Content-Type': 'text/plain' } });
  };
  await assert.rejects(searchWikimediaImage('image', fetchMock), /non-image file/);
});

test('limits image descriptions to concise alt text', async () => {
  const fetchMock = async (input) => String(input).includes('commons.wikimedia.org/w/api.php')
    ? Response.json({
      query: {
        pages: {
          1: {
            title: 'File:City.jpg',
            imageinfo: [{
              thumburl: 'https://upload.wikimedia.org/city.jpg',
              extmetadata: { ImageDescription: { value: 'A city park '.repeat(40) } }
            }]
          }
        }
      }
    })
    : new Response(new Uint8Array([0x89, 0x50]), { headers: { 'Content-Type': 'image/png' } });
  const image = await searchWikimediaImage('city park', fetchMock);
  assert.equal(image.alt.length, 180);
});
