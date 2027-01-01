import { describe, test } from '@e2e-dev/web';
import { expect } from 'e2e';

describe('document workbench', () => {
  test('preserves diff review and restores original score after switching tabs', async ({ app, screen }) => {
    await app.open('/#/periksa');

    await screen.getByRole('button', 'Draf Belum Rapi').tap();
    await screen.getByRole('button', 'Rapikan Otomatis').waitFor();
    const initialScoreText = await screen.getByRole('img', { name: /Skor kepatuhan/ }).getAttribute('aria-label');

    await screen.getByRole('button', 'Rapikan Otomatis').tap();
    await screen.getByRole('heading', 'Hasil Perapihan').waitFor();
    await screen.getByRole('button', 'Buat Baru').tap();
    await screen.getByRole('button', 'Periksa & Rapikan').tap();
    await expect(screen.getByRole('heading', 'Hasil Perapihan')).toBeVisible();

    await screen.getByRole('button', 'Kembali ke Asli').tap();

    await expect(screen.getByRole('heading', 'Hasil Perapihan')).not.toBeVisible();
    await expect(screen.getByRole('img', { name: /Skor kepatuhan/ })).toHaveAttribute(
      'aria-label',
      initialScoreText ?? '',
    );
  });

  test('renders compliant draft sample with neutral optional tables chip and accurate EYD count', async ({ app, screen }) => {
    await app.open('/#/periksa');

    await screen.getByRole('button', 'Draf Standar').tap();
    await screen.getByRole('button', 'Rapikan Otomatis').waitFor();

    await expect(screen.getByText('0 perlu diperbaiki')).toBeVisible();
    await expect(screen.getByText('titik catatan kebahasaan di bab isi', { exact: false })).toBeVisible();
  });

  test('formats plain text without leaking state into Word mode or overflowing long lines', async ({ app, screen, browser }) => {
    const longToken = 'A'.repeat(300);
    await app.open('/#/periksa');

    await screen.getByRole('button', 'Tempel Teks').tap();
    await screen
      .getByPlaceholder('Tempel isi naskah mentah atau klik Isi Contoh di kanan atas...')
      .fill(`# BAB I PENDAHULUAN\n\n## 1.1. Latar Belakang\n${longToken}\n`);
    await screen.getByRole('button', 'Ubah ke Word').tap();
    await screen.getByRole('heading', 'Hasil Perapihan').waitFor();

    const overflow = await browser.evaluate(
      () => document.documentElement.scrollWidth > document.documentElement.clientWidth,
    );
    await screen.getByRole('button', 'Berkas Word').tap();

    expect(overflow).toBe(false);
    await expect(screen.getByText('Pilih Berkas Word (.docx)')).toBeVisible();
    await expect(screen.getByRole('heading', 'Hasil Perapihan')).not.toBeVisible();
  });
});
