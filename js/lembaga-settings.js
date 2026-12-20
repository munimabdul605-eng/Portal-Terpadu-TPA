(function (root) {
  'use strict';

  const STORAGE_KEY = 'mdta_lembaga_settings_v1';
  const DEFAULTS = {
    nama: 'Portal Terpadu TPA',
    yayasan: 'YAYASAN DARUL ULUM CANGKUANG',
    nsm: '70023603',
    alamat: 'Kp. Kekencehan, Ds. Cangkuang, Kec. Rancaekek, Kab. Bandung, RT 03 / RW 01, No. 120',
    kota: 'Bandung',
    kepsek_nama: 'Engkok Kosasih',
    kepsek_nip: '',
    tahun_ajaran: '2026/2027',
    semester: 'Ganjil',
  };

  function normalizeSettings(raw) {
    const src = raw && typeof raw === 'object' ? raw : {};
    const nama = String(src.nama || src.nama_lembaga || DEFAULTS.nama).trim() || DEFAULTS.nama;
    const kepsekNama = String(src.kepsek_nama || src.kepala_nama || DEFAULTS.kepsek_nama).trim() || DEFAULTS.kepsek_nama;
    const kepsekNip = String(src.kepsek_nip !== undefined ? src.kepsek_nip : (src.kepala_nip || DEFAULTS.kepsek_nip)).trim();
    const merged = Object.assign({}, DEFAULTS, src, {
      nama,
      nama_lembaga: nama,
      yayasan: String(src.yayasan || DEFAULTS.yayasan).trim() || DEFAULTS.yayasan,
      nsm: String(src.nsm !== undefined ? src.nsm : DEFAULTS.nsm).trim(),
      alamat: String(src.alamat || DEFAULTS.alamat).trim() || DEFAULTS.alamat,
      kota: String(src.kota || DEFAULTS.kota).trim() || DEFAULTS.kota,
      kepsek_nama: kepsekNama,
      kepala_nama: kepsekNama,
      kepsek_nip: kepsekNip,
      kepala_nip: kepsekNip,
    });
    return merged;
  }

  function get() {
    try {
      const raw = root.localStorage && root.localStorage.getItem(STORAGE_KEY);
      if (!raw) return normalizeSettings(DEFAULTS);
      return normalizeSettings(JSON.parse(raw));
    } catch (e) {
      return normalizeSettings(DEFAULTS);
    }
  }

  function save(next) {
    const merged = normalizeSettings(Object.assign({}, get(), next || {}));
    try {
      if (root.localStorage) {
        root.localStorage.setItem(STORAGE_KEY, JSON.stringify(merged));
      }
    } catch (e) {
      // ignore storage quota errors
    }
    applyToDom(merged);
    return merged;
  }

  function applyToDom(cfg) {
    const data = cfg ? normalizeSettings(cfg) : get();
    if (root.MDTA_CONFIG) {
      root.MDTA_CONFIG.INSTITUTION_NAME = data.yayasan || DEFAULTS.yayasan;
      root.MDTA_CONFIG.INSTITUTION_LOCATION = data.alamat || DEFAULTS.alamat;
      root.MDTA_CONFIG.INSTITUTION_NPSN = data.nsm || DEFAULTS.nsm;
      root.MDTA_CONFIG.INSTITUTION_KABUPATEN = data.kota || DEFAULTS.kota;
      root.MDTA_CONFIG.KEPSEK_NAME = data.kepsek_nama || DEFAULTS.kepsek_nama;
    }
    if (typeof document !== 'undefined') {
      document.querySelectorAll('.brand-title').forEach((el) => {
        if (data.nama) el.textContent = data.nama;
      });
    }
  }

  if (typeof document !== 'undefined') {
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', () => applyToDom());
    } else {
      applyToDom();
    }
  }

  root.MDTA_LEMBAGA = {
    DEFAULTS,
    get,
    save,
    applyToDom,
  };
})(window);
