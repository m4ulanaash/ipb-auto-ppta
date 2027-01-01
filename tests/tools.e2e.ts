import { describe, test } from '@e2e-dev/web';
import { expect } from 'e2e';

describe('tools hub', () => {
  test('loads local KBBI VI dictionary, flags typo, and applies suggestion on click', async ({ app, screen }) => {
    await app.open('/#/alat-bantu');

    await screen.getByRole('button', 'Cek Ejaan & EYD V').tap();
    await expect(screen.getByText('118.512 lema', { exact: false })).toBeVisible({ timeout: 15_000 });
    await screen.getByLabel('Paragraf Uji').fill('Peneltian ini dilakukan secara sistematis.');
    await expect(screen.getByText('Peneltian')).toBeVisible();

    await screen.getByRole('button', 'penelitian').tap();

    await expect(screen.getByLabel('Paragraf Uji')).toHaveValue(/penelitian ini dilakukan secara sistematis\./i);
  });

  test('renders table builder delete aria-labels and alerts on invalid 1-row paste', async ({ app, screen }) => {
    await app.open('/#/alat-bantu');

    await screen.getByRole('button', 'Penyusun Tabel').tap();
    await screen.getByRole('button', 'Tempel dari Excel / CSV').tap();
    await screen.getByLabel('Copy tabel dari Microsoft Excel / Google Sheets / SPSS lalu Paste di sini:').fill('HanyaSatuBaris');
    await screen.getByRole('button', 'Terapkan ke Tabel').tap();

    await expect(screen.getByRole('alert')).toBeVisible();
    await expect(screen.getByRole('button', { name: /Hapus kolom/ }).first()).toBeAttached();
  });

  test('keeps citation header controls inside the card and avoids double dots on bare journal', async ({ app, screen, browser }) => {
    await app.open('/#/alat-bantu');

    await screen.getByRole('button', 'Format Sitasi & Penerbit').tap();
    const headerOverflow = await browser.evaluate(() => {
      const heading = Array.from(document.querySelectorAll('h2')).find((el) =>
        el.textContent?.includes('Format Sitasi'),
      );
      const card = heading?.closest('div.rounded-2xl');
      if (!card) return true;
      return card.scrollWidth > card.clientWidth + 1;
    });
    await screen.getByLabel('Jenis Pustaka').selectOption({ value: 'journal' });
    await screen.getByLabel('Nama Penulis (kosongkan jika tanpa penulis)').fill('Wijaya A');
    await screen.getByLabel('Tahun').fill('2025');
    await screen.getByLabel('Judul Karya').fill('Uji Sitasi Bersih');
    await screen.getByLabel('Nama Jurnal / Prosiding / Institusi').fill('Jurnal IPB');

    expect(headerOverflow).toBe(false);
    await expect(screen.getByText('Jurnal IPB.', { exact: false })).toBeVisible();
    await expect(screen.getByText(/Jurnal IPB\.\./)).not.toBeVisible();
  });

  test('avoids double dots on bare patent citation', async ({ app, screen }) => {
    await app.open('/#/alat-bantu');

    await screen.getByRole('button', 'Format Sitasi & Penerbit').tap();
    await screen.getByLabel('Jenis Pustaka').selectOption({ value: 'patent' });
    await screen.getByLabel('Nama Penemu Paten').fill('Pratama B');
    await screen.getByLabel('Tahun').fill('2024');
    await screen.getByLabel('Judul Karya').fill('Alat Sortir Benih Otomatis');
    await screen.getByLabel('Lembaga Pemegang Paten').fill('IPB University');

    await expect(screen.getByText('IPB University.', { exact: false })).toBeVisible();
    await expect(screen.getByText(/IPB University\.\./)).not.toBeVisible();
  });
});
