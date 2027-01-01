import { describe, test } from '@e2e-dev/web';
import { expect } from 'e2e';

describe('welcome and routing', { tags: ['smoke'] }, () => {
  test('renders independent disclaimer and headline replay button', async ({ app, screen }) => {
    await app.open('/');

    await expect(
      screen.getByText('Alat bantu independen (bukan produk resmi IPB University) · Berkas diproses lokal di perangkat.'),
    ).toBeVisible();
    await expect(screen.getByRole('button', 'rapi sesuai PPTA 2026')).toBeVisible();
  });

  test('fits 360px mobile viewport without horizontal overflow', async ({ app, screen, browser }) => {
    await browser.setViewport({ width: 360, height: 740 });

    await app.open('/');
    await screen.getByRole('button', 'Periksa Naskah').waitFor();

    const overflow = await browser.evaluate(() => document.documentElement.scrollWidth > document.documentElement.clientWidth);
    expect(overflow).toBe(false);
    await expect(screen.getByRole('button', 'rapi sesuai PPTA 2026')).toBeVisible();
  });

  test('persists hash routes across reload and browser back/forward', async ({ app, screen, browser }) => {
    await app.open('/');

    await screen.getByRole('button', 'Periksa Naskah').tap();
    await expect(browser).toHaveURL(/#\/periksa$/);
    await screen.getByRole('button', 'Buat Baru').tap();
    await expect(browser).toHaveURL(/#\/buat-baru$/);
    await browser.reload();
    await expect(browser).toHaveURL(/#\/buat-baru$/);
    await browser.back();
    await expect(browser).toHaveURL(/#\/periksa$/);
    await browser.forward();

    await expect(browser).toHaveURL(/#\/buat-baru$/);
    await expect(screen.getByRole('button', 'Buat Baru')).toHaveAttribute('aria-current', 'page');
  });

  test('opens privacy disclaimer modal and closes with Escape', async ({ app, screen, browser }) => {
    await app.open('/#/periksa');

    await screen.getByRole('button', 'Privasi & Ketentuan').tap();
    await expect(screen.getByRole('dialog')).toBeVisible();
    await expect(screen.getByRole('heading', 'Privasi & Ketentuan Penggunaan')).toBeVisible();
    await browser.keyboard.press('Escape');

    await expect(screen.getByRole('dialog')).not.toBeVisible();
  });

  test('does not fetch audio media before clicking play', async ({ app, screen, browser }) => {
    const audioRequests: string[] = [];
    await browser.route('**/audio/**', (route) => {
      audioRequests.push(route.request.url);
      route.continue();
    });

    await app.open('/#/panduan');
    await screen.getByRole('button', 'Tata Letak & Tipografi').waitFor();

    expect(audioRequests).toHaveLength(0);
  });
});
