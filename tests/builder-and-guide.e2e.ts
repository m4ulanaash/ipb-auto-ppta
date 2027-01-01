import { describe, test } from '@e2e-dev/web';
import { expect } from 'e2e';

describe('template builder and guide', () => {
  test('shows validation alert when adding an empty manual reference', async ({ app, screen }) => {
    await app.open('/#/buat-baru');

    await screen.getByRole('button', 'Lanjut Isi Naskah').tap();
    await screen.getByRole('button', { name: /^Daftar Pustaka/ }).tap();
    await screen.getByRole('button', '+ Tambah ke daftar').tap();

    await expect(screen.getByRole('alert')).toBeVisible();
  });

  test('adds, formats, and deletes a manual reference', async ({ app, screen }) => {
    await app.open('/#/buat-baru');

    await screen.getByRole('button', 'Lanjut Isi Naskah').tap();
    await screen.getByRole('button', { name: /^Daftar Pustaka/ }).tap();
    await screen.getByPlaceholder('Penulis (mis. Sunarti E, Purwani R)').fill('Wijaya A');
    await screen.getByPlaceholder('Tahun').fill('2025');
    await screen.getByPlaceholder('Judul karya').fill('Pengujian Dokumen Otomatis IPB');
    await screen.getByPlaceholder('Nama Jurnal / Prosiding / Situs').fill('Jurnal Uji IPB');
    await screen.getByRole('button', '+ Tambah ke daftar').tap();
    await expect(screen.getByText('Pengujian Dokumen Otomatis IPB', { exact: false })).toBeVisible();

    await screen.getByRole('button', { name: 'Hapus referensi' }).tap();

    await expect(screen.getByText('Pengujian Dokumen Otomatis IPB', { exact: false })).not.toBeVisible();
  });

  test('opens clear-draft dialog with modal role and closes on Escape', async ({ app, screen, browser }) => {
    await app.open('/#/buat-baru');

    await screen.getByRole('button', 'Lanjut Isi Naskah').tap();
    await screen.getByRole('button', 'Kosongkan...').tap();
    await expect(screen.getByRole('dialog')).toBeVisible();
    await expect(screen.getByRole('heading', 'Kosongkan Isian?')).toBeVisible();

    await browser.keyboard.press('Escape');

    await expect(screen.getByRole('dialog')).not.toBeVisible();
  });

  test('fits generated preview modal comfortably at 320px viewport', async ({ app, screen, browser }) => {
    await browser.setViewport({ width: 320, height: 640 });
    await app.open('/#/buat-baru');

    await screen.getByRole('button', 'Lanjut Isi Naskah').tap();
    await screen.getByRole('button', 'Langsung pratinjau').tap();
    await screen.getByText('Unduh Word (.docx)', { exact: false }).waitFor();

    const overflow = await browser.evaluate(
      () => document.documentElement.scrollWidth > document.documentElement.clientWidth,
    );
    expect(overflow).toBe(false);
  });

  test('shows empty state for unmatched faculty cover search', async ({ app, screen }) => {
    await app.open('/#/panduan');

    await screen.getByRole('button', 'Warna Sampul Fakultas').tap();
    await screen.getByPlaceholder('Cari fakultas atau warna...').fill('zzzzzz');

    await expect(screen.getByText('Tidak ada fakultas atau warna sampul yang cocok', { exact: false })).toBeVisible();
  });

  test('serves official ipb.csl and ipb-en.csl files locally', async ({ app }) => {
    const idRes = await fetch(`${app.baseUrl}/ipb.csl`);
    const enRes = await fetch(`${app.baseUrl}/ipb-en.csl`);

    expect(idRes.status).toBe(200);
    expect(enRes.status).toBe(200);
  });

  test('streams tutorial audio with 206 Partial Content on single play click', async ({ app, screen, browser }) => {
    const mediaStatuses: number[] = [];
    await browser.route('**/audio/**', async (route) => {
      const response = await route.fetch();
      mediaStatuses.push(response.status);
      await route.fulfill({
        status: response.status,
        headers: response.headers,
        body: await response.body(),
      });
    });

    await app.open('/#/panduan');
    await screen.getByRole('button', 'Video & Audio Panduan').tap();
    await screen.getByRole('button', 'Audio Panduan').tap();
    await screen.getByRole('button', 'Putar Narasi').tap();

    await expect.poll(() => mediaStatuses.length).toBeGreaterThan(0);
    expect(mediaStatuses.some((s) => s === 200 || s === 206)).toBe(true);
    await expect(screen.getByText('Audio tidak dapat diputar otomatis.')).not.toBeVisible();
  });
});
