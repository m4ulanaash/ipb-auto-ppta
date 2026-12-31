// Headless LibreOffice WASM (ZetaOffice) DOCX -> PDF converter worker thread
// Runs inside Emscripten pthread Web Worker bootstrapped by ZetaHelperMain.
import { ZetaHelperThread } from './zetaHelper.js';

const zHT = new ZetaHelperThread();
const zetajs = zHT.zetajs;
const css = zHT.css;

let xModel;
const beanHidden = new css.beans.PropertyValue({ Name: 'Hidden', Value: true });
const beanReadOnly = new css.beans.PropertyValue({ Name: 'ReadOnly', Value: true });
const beanOverwrite = new css.beans.PropertyValue({ Name: 'Overwrite', Value: true });
const beanPdfExport = new css.beans.PropertyValue({
  Name: 'FilterName',
  Value: 'writer_pdf_Export',
});

zHT.thrPort.onmessage = (e) => {
  const data = e.data || {};
  if (data.cmd !== 'convert') return;

  const { id, from, to } = data;
  try {
    if (
      xModel !== undefined &&
      xModel.queryInterface(zetajs.type.interface(css.util.XCloseable))
    ) {
      try {
        xModel.close(false);
      } catch {
        // ignore close errors on previous document
      }
      xModel = undefined;
    }

    xModel = zHT.desktop.loadComponentFromURL('file://' + from, '_blank', 0, [
      beanHidden,
      beanReadOnly,
    ]);
    if (!xModel) {
      throw new Error('LibreOffice gagal membuka dokumen .docx.');
    }

    xModel.storeToURL('file://' + to, [beanOverwrite, beanPdfExport]);

    try {
      if (xModel.queryInterface(zetajs.type.interface(css.util.XCloseable))) {
        xModel.close(false);
      }
    } catch {
      // ignore close errors
    }
    xModel = undefined;

    zetajs.mainPort.postMessage({ cmd: 'converted', id, from, to });
  } catch (err) {
    let message = 'Gagal mengonversi dokumen ke PDF di mesin WASM.';
    try {
      const exc = zetajs.catchUnoException(err);
      if (exc && exc.Message) {
        message = String(exc.Message);
      } else if (err && err.message) {
        message = String(err.message);
      }
    } catch {
      if (err && err.message) {
        message = String(err.message);
      }
    }
    zetajs.mainPort.postMessage({ cmd: 'error', id, from, to, message });
  }
};

zHT.thrPort.postMessage({ cmd: 'start' });
