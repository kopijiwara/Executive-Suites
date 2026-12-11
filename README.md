// ==================== KOPI JIWARA MASTER POS & ERP (v3.0 — HEADER-AWARE 2-WAY REALTIME SYNC) ====================
function setupMasterJiwaraSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var specs = {
    'DASHBOARD_LR': ['Ringkasan', 'Keterangan', 'Rumus_Otomatis'],
    'POS_TRANSAKSI': ['Timestamp', 'Outlet', 'No_Nota', 'Tanggal', 'Jam', 'Jenis_Order', 'Nama_Pelanggan', 'No_WA_CRM', 'Kasir', 'Metode_Bayar', 'Subtotal', 'Diskon_Promo', 'Kode_Promo', 'Total_Net', 'Total_HPP', 'Laba_Kotor', 'Status', 'Uang_Diterima', 'Kembalian', 'Ringkasan_Item'],
    'POS_ITEM_TERJUAL': ['Timestamp', 'Tanggal', 'Jam', 'No_Nota', 'Jenis_Order', 'SKU', 'Nama_Menu', 'Kategori', 'Brand', 'Kena_Komisi', 'Hitung_Porsi_Gaji', 'Qty', 'Harga_Satuan', 'HPP_Satuan', 'Subtotal_Jual', 'Subtotal_HPP', 'Profit_Item'],
    'OPEN_ORDERS': ['ID_Order', 'Tanggal', 'Jam', 'Tipe_Order', 'Meja_Pelanggan', 'No_WA', 'Kasir', 'Total_Tagihan', 'JSON_Items'],
    'CRM_PELANGGAN': ['ID_Pelanggan', 'Nama_Pelanggan', 'No_WA', 'Tier_Member', 'Total_Kunjungan', 'Total_Belanja', 'Voucher_Khusus', 'Potongan_Voucher', 'Berlaku_Sampai'],
    'ARUS_KAS_CASHFLOW': ['ID_Kas', 'Tanggal', 'Jam', 'Jenis', 'Kategori', 'Debit_Masuk', 'Kredit_Keluar', 'Keterangan', 'PIC'],
    'SETTLEMENT_BRAND': ['ID_Settlement', 'Tanggal_Transfer', 'Periode', 'Brand', 'Omzet_Kotor', 'Persen_Komisi', 'Potongan_Komisi', 'Porsi_Beban_Gaji', 'Net_Transfer', 'PIC'],
    'CLOSING_SHIFT': ['ID_Closing', 'Tanggal', 'Jam', 'Kasir', 'Modal_Awal', 'Sales_Cash', 'Sales_QRIS', 'Sales_Transfer', 'Sales_Online', 'Total_Omzet', 'Ekspektasi_Laci', 'Uang_Fisik', 'Selisih'],
    'AUDIT_OTORISASI': ['ID_Audit', 'Tanggal', 'Jam', 'No_Order_Nota', 'Tindakan_Item', 'Kasir', 'Otorisasi_Oleh', 'Alasan'],
    'MASTER_MENU': ['Update_Time', 'SKU', 'Nama_Menu', 'Kategori', 'Brand', 'Harga_Jual', 'HPP_Modal', 'Stok', 'Favorit', 'Status', 'Kena_Komisi', 'Hitung_Porsi_Gaji'],
    'MASTER_KATEGORI': ['Urutan', 'Nama_Kategori'],
    'GUDANG_STOK': ['Kode_Bahan', 'Nama_Bahan', 'Kategori', 'Stok_Saat_Ini', 'Stok_Minimum', 'Satuan', 'Opname_Terakhir'],
    'LOG_STOK_GUDANG': ['ID_Log', 'Tanggal', 'Jam', 'Nama_Bahan', 'Jenis_Mutasi', 'Jumlah', 'Stok_Akhir', 'PIC'],
    'MASTER_PEGAWAI': ['Update_Time', 'ID_Pegawai', 'Nama_Pegawai', 'Jabatan_Role', 'PIN_Akses', 'Upah_Harian', 'Status'],
    'MASTER_PROMO': ['Update_Time', 'ID_Promo', 'Kode_Promo', 'Nama_Program', 'Tipe_Diskon', 'Nilai_Potongan', 'Min_Belanja', 'Berlaku_Sampai', 'Status'],
    'ABSENSI_KARYAWAN': ['Tanggal', 'Nama_Pegawai', 'Jabatan', 'Jam_Masuk', 'Jam_Pulang', 'Upah_Harian', 'Status']
  };
  Object.keys(specs).forEach(function(name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(specs[name]);
      sh.getRange(1, 1, 1, specs[name].length).setFontWeight('bold').setBackground('#0B2E23').setFontColor('#FACC15');
    }
  });
}

function getHeaderMap(sh) {
  var lastCol = sh.getLastColumn();
  if (lastCol === 0) return {};
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  for (var i = 0; i < headers.length; i++) {
    var key = String(headers[i] || '').trim().toLowerCase();
    if (key) map[key] = i;
  }
  return map;
}

function buildRowByHeaders(sh, valueMap) {
  var lastCol = sh.getLastColumn();
  var headers = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var row = [];
  for (var i = 0; i < headers.length; i++) {
    var key = String(headers[i] || '').trim().toLowerCase();
    row.push(valueMap[key] !== undefined ? valueMap[key] : '');
  }
  return row;
}

function doGet(e) {
  setupMasterJiwaraSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var metaProps = PropertiesService.getScriptProperties();

  function readRows(sheetName) {
    var sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return { rows: [], h: {} };
    return {
      rows: sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues(),
      h: getHeaderMap(sh)
    };
  }

  var prodData = readRows('MASTER_MENU');
  var mH = prodData.h;
  var hasUpdateMenu = mH['update_time'] !== undefined;
  var idxSku = mH['sku'] !== undefined ? mH['sku'] : (hasUpdateMenu ? 1 : 0);
  var idxName = mH['nama_menu'] !== undefined ? mH['nama_menu'] : (hasUpdateMenu ? 2 : 1);
  var idxCat = mH['kategori'] !== undefined ? mH['kategori'] : (hasUpdateMenu ? 3 : 2);
  var idxBrand = mH['brand'] !== undefined ? mH['brand'] : (hasUpdateMenu ? 4 : 3);
  var idxPrice = mH['harga_jual'] !== undefined ? mH['harga_jual'] : (hasUpdateMenu ? 5 : 4);
  var idxCost = mH['hpp_modal'] !== undefined ? mH['hpp_modal'] : (hasUpdateMenu ? 6 : 5);
  var idxStock = mH['stok'] !== undefined ? mH['stok'] : (hasUpdateMenu ? 7 : 6);
  var idxFav = mH['favorit'] !== undefined ? mH['favorit'] : (hasUpdateMenu ? 8 : 7);
  var idxStatus = mH['status'] !== undefined ? mH['status'] : (hasUpdateMenu ? 9 : 8);
  var idxComm = mH['kena_komisi'] !== undefined ? mH['kena_komisi'] : (hasUpdateMenu ? 10 : 9);
  var idxSal = mH['hitung_porsi_gaji'] !== undefined ? mH['hitung_porsi_gaji'] : (hasUpdateMenu ? 11 : 10);

  var products = prodData.rows.filter(function(r) {
    return String(r[idxName] || '').trim() !== '';
  }).map(function(r, idx) {
    var favVal = String(r[idxFav] || '').trim().toLowerCase();
    var statVal = String(r[idxStatus] || 'Aktif').trim().toLowerCase();
    var commVal = idxComm < r.length ? String(r[idxComm] || 'Ya').trim().toLowerCase() : 'ya';
    var salVal = idxSal < r.length ? String(r[idxSal] || 'Ya').trim().toLowerCase() : 'ya';
    return {
      sku: String(r[idxSku] || ('SKU-' + (idx + 1))).trim(),
      name: String(r[idxName] || 'Menu').trim(),
      category: String(r[idxCat] || 'Kopi Jiwara').trim(),
      brand: String(r[idxBrand] || 'Kopi Jiwara').trim(),
      price: Number(r[idxPrice]) || 0,
      cost: Number(r[idxCost]) || 0,
      stock: Number(r[idxStock]) || 0,
      isFavorite: favVal === 'ya' || favVal === 'true',
      active: statVal !== 'nonaktif' && statVal !== 'tidak',
      includeCommissionShare: commVal !== 'tidak' && commVal !== 'nonaktif',
      includeSalaryShare: salVal !== 'tidak' && salVal !== 'nonaktif'
    };
  });

  var catData = readRows('MASTER_KATEGORI');
  var categories = catData.rows.map(function(r) { return String(r[1] || '').trim(); }).filter(Boolean);
  var brandsJson = metaProps.getProperty('BRANDS_LIST_JSON');
  var brandConfigJson = metaProps.getProperty('BRAND_CONFIG_JSON');
  var outletProfileJson = metaProps.getProperty('OUTLET_PROFILE_JSON');

  var invData = readRows('GUDANG_STOK');
  var inventory = invData.rows.map(function(r) {
    return { code: r[0], name: r[1], category: r[2], stock: Number(r[3]) || 0, minStock: Number(r[4]) || 0, unit: r[5], lastOpname: String(r[6] || '') };
  });

  var stfData = readRows('MASTER_PEGAWAI');
  var shH = stfData.h;
  var hasUpdateStf = shH['update_time'] !== undefined;
  var idxStfId = shH['id_pegawai'] !== undefined ? shH['id_pegawai'] : (shH['id_staf'] !== undefined ? shH['id_staf'] : (hasUpdateStf ? 1 : 0));
  var idxStfName = shH['nama_pegawai'] !== undefined ? shH['nama_pegawai'] : (hasUpdateStf ? 2 : 1);
  var idxStfRole = shH['jabatan_role'] !== undefined ? shH['jabatan_role'] : (shH['jabatan'] !== undefined ? shH['jabatan'] : (hasUpdateStf ? 3 : 2));
  var idxStfPin = shH['pin_akses'] !== undefined ? shH['pin_akses'] : (hasUpdateStf ? 4 : 3);
  var idxStfWage = shH['upah_harian'] !== undefined ? shH['upah_harian'] : (hasUpdateStf ? 5 : 4);
  var idxStfStatus = shH['status'] !== undefined ? shH['status'] : (hasUpdateStf ? 6 : 5);

  var staff = stfData.rows.filter(function(r) {
    return String(r[idxStfName] || '').trim() !== '';
  }).map(function(r, idx) {
    var rawPin = String(r[idxStfPin] || '1111').trim();
    while (rawPin.length < 4) rawPin = '0' + rawPin;
    return {
      id: String(r[idxStfId] || ('stf-' + (idx + 1))).trim(),
      name: String(r[idxStfName] || 'Staf').trim(),
      role: String(r[idxStfRole] || 'Kasir & Barista').trim(),
      pin: rawPin,
      dailyWage: Number(r[idxStfWage]) || 0,
      active: String(r[idxStfStatus] || 'Aktif').trim().toLowerCase() !== 'nonaktif'
    };
  });

  var prmData = readRows('MASTER_PROMO');
  var prH = prmData.h;
  var hasUpdatePrm = prH['update_time'] !== undefined || prH['id_promo'] !== undefined;
  var idxPrmId = prH['id_promo'] !== undefined ? prH['id_promo'] : (hasUpdatePrm ? 1 : -1);
  var idxPrmCode = prH['kode_promo'] !== undefined ? prH['kode_promo'] : (hasUpdatePrm ? 2 : 0);
  var idxPrmName = prH['nama_program'] !== undefined ? prH['nama_program'] : (prH['nama_promo'] !== undefined ? prH['nama_promo'] : (hasUpdatePrm ? 3 : 1));
  var idxPrmType = prH['tipe_diskon'] !== undefined ? prH['tipe_diskon'] : (prH['tipe'] !== undefined ? prH['tipe'] : (hasUpdatePrm ? 4 : 2));
  var idxPrmVal = prH['nilai_potongan'] !== undefined ? prH['nilai_potongan'] : (prH['nilai'] !== undefined ? prH['nilai'] : (hasUpdatePrm ? 5 : 3));
  var idxPrmMin = prH['min_belanja'] !== undefined ? prH['min_belanja'] : (hasUpdatePrm ? 6 : 4);
  var idxPrmExp = prH['berlaku_sampai'] !== undefined ? prH['berlaku_sampai'] : (hasUpdatePrm ? 7 : 5);
  var idxPrmStat = prH['status'] !== undefined ? prH['status'] : (hasUpdatePrm ? 8 : 6);

  var promos = prmData.rows.filter(function(r) {
    return String(r[idxPrmCode] || '').trim() !== '';
  }).map(function(r, idx) {
    var expVal = String(r[idxPrmExp] || '').trim();
    return {
      id: idxPrmId >= 0 && r[idxPrmId] ? String(r[idxPrmId]).trim() : ('prm-' + (idx + 1)),
      code: String(r[idxPrmCode] || '').trim().toUpperCase(),
      name: String(r[idxPrmName] || '').trim(),
      type: String(r[idxPrmType] || 'PERCENT').trim().toUpperCase().indexOf('NOM') >= 0 ? 'nominal' : 'percent',
      value: Number(r[idxPrmVal]) || 0,
      minOrder: Number(r[idxPrmMin]) || 0,
      validUntil: (expVal === '-' || expVal === '') ? '' : expVal,
      active: String(r[idxPrmStat] || 'Aktif').trim().toLowerCase() !== 'nonaktif'
    };
  });

  var cstData = readRows('CRM_PELANGGAN');
  var customers = cstData.rows.map(function(r) {
    return { id: r[0], name: r[1], phone: String(r[2] || ''), tier: r[3], visits: Number(r[4]) || 0, totalSpend: Number(r[5]) || 0, specialVoucher: r[6], voucherDiscount: Number(r[7]) || 0, voucherExpiry: String(r[8] || '') };
  });

  var openData = readRows('OPEN_ORDERS');
  var openOrders = openData.rows.map(function(r) {
    var items = [];
    try { items = JSON.parse(r[8] || '[]'); } catch (err) {}
    return { id: r[0], date: String(r[1] || ''), time: String(r[2] || ''), orderType: r[3], tableOrCustomer: r[4], customerPhone: String(r[5] || ''), cashier: r[6], total: Number(r[7]) || 0, items: items };
  });

  var trxData = readRows('POS_TRANSAKSI');
  var trH = trxData.h;
  var hasTsTrx = trH['timestamp'] !== undefined || trH['outlet'] !== undefined;
  var transactions = trxData.rows.slice(-200).map(function(r) {
    var idVal = trH['no_nota'] !== undefined ? r[trH['no_nota']] : (hasTsTrx ? r[2] : r[0]);
    var dateVal = trH['tanggal'] !== undefined ? r[trH['tanggal']] : (hasTsTrx ? r[3] : r[1]);
    var timeVal = trH['jam'] !== undefined ? r[trH['jam']] : (hasTsTrx ? r[4] : r[2]);
    var typeVal = trH['jenis_order'] !== undefined ? r[trH['jenis_order']] : (trH['tipe_order'] !== undefined ? r[trH['tipe_order']] : (hasTsTrx ? r[5] : r[3]));
    var custVal = trH['nama_pelanggan'] !== undefined ? r[trH['nama_pelanggan']] : (trH['meja_pelanggan'] !== undefined ? r[trH['meja_pelanggan']] : (hasTsTrx ? r[6] : r[4]));
    var phoneVal = trH['no_wa_crm'] !== undefined ? r[trH['no_wa_crm']] : '';
    var cashierVal = trH['kasir'] !== undefined ? r[trH['kasir']] : (hasTsTrx ? r[8] : r[5]);
    var payVal = trH['metode_bayar'] !== undefined ? r[trH['metode_bayar']] : (hasTsTrx ? r[9] : r[11]);
    var subVal = trH['subtotal'] !== undefined ? r[trH['subtotal']] : (hasTsTrx ? r[10] : r[7]);
    var discVal = trH['diskon_promo'] !== undefined ? r[trH['diskon_promo']] : (trH['diskon'] !== undefined ? r[trH['diskon']] : (hasTsTrx ? r[11] : r[8]));
    var promoVal = trH['kode_promo'] !== undefined ? r[trH['kode_promo']] : (hasTsTrx ? r[12] : r[9]);
    var netVal = trH['total_net'] !== undefined ? r[trH['total_net']] : (trH['total_bayar'] !== undefined ? r[trH['total_bayar']] : (hasTsTrx ? r[13] : r[10]));
    var statusVal = trH['status'] !== undefined ? r[trH['status']] : 'PAID';
    var jsonItems = [];
    var idxRingkasan = trH['ringkasan_item'];
    if (idxRingkasan !== undefined && r[idxRingkasan]) {
      var rawRing = String(r[idxRingkasan]).trim();
      if (rawRing.charAt(0) === '[') {
        try { jsonItems = JSON.parse(rawRing); } catch (err) {}
      }
    }
    return {
      id: String(idVal || ''),
      date: String(dateVal || ''),
      time: String(timeVal || ''),
      orderType: String(typeVal || 'Meja'),
      tableOrCustomer: String(custVal || '-'),
      customerPhone: String(phoneVal || ''),
      cashier: String(cashierVal || 'Kasir'),
      subtotal: Number(subVal) || Number(netVal) || 0,
      discount: Number(discVal) || 0,
      promoCode: (!promoVal || promoVal === '-') ? '' : String(promoVal),
      total: Number(netVal) || 0,
      paymentMethod: String(payVal || 'Cash'),
      status: String(statusVal || 'PAID').toUpperCase() === 'CANCELLED' ? 'CANCELLED' : 'PAID',
      items: jsonItems
    };
  });

  var itemData = readRows('POS_ITEM_TERJUAL');
  var itH = itemData.h;
  var transactionItems = itemData.rows.slice(-600).map(function(r) {
    var trxId = itH['no_nota'] !== undefined ? r[itH['no_nota']] : r[0];
    var sku = itH['sku'] !== undefined ? r[itH['sku']] : r[3];
    var name = itH['nama_menu'] !== undefined ? r[itH['nama_menu']] : r[4];
    var cat = itH['kategori'] !== undefined ? r[itH['kategori']] : '';
    var brand = itH['brand'] !== undefined ? r[itH['brand']] : r[5];
    var comm = itH['kena_komisi'] !== undefined ? r[itH['kena_komisi']] : 'Ya';
    var sal = itH['hitung_porsi_gaji'] !== undefined ? r[itH['hitung_porsi_gaji']] : 'Ya';
    var qty = itH['qty'] !== undefined ? Number(r[itH['qty']]) : Number(r[8]);
    var price = itH['harga_satuan'] !== undefined ? Number(r[itH['harga_satuan']]) : Number(r[9]);
    var unitCost = itH['hpp_satuan'] !== undefined ? Number(r[itH['hpp_satuan']]) : 0;
    var totalHpp = itH['subtotal_hpp'] !== undefined ? Number(r[itH['subtotal_hpp']]) : (itH['total_hpp'] !== undefined ? Number(r[itH['total_hpp']]) : (unitCost * qty));
    return {
      trxId: String(trxId || ''),
      sku: String(sku || '-'),
      name: String(name || 'Menu'),
      category: String(cat || ''),
      brand: String(brand || 'Kopi Jiwara'),
      includeCommissionShare: String(comm).toLowerCase() !== 'tidak',
      includeSalaryShare: String(sal).toLowerCase() !== 'tidak',
      qty: qty || 1,
      price: price || 0,
      unitCost: unitCost || (qty > 0 ? Math.round(totalHpp / qty) : 0),
      totalHpp: totalHpp || 0
    };
  });

  var cfData = readRows('ARUS_KAS_CASHFLOW');
  var cashflow = cfData.rows.slice(-150).map(function(r) {
    var isIn = String(r[3]).toUpperCase() === 'IN' || (Number(r[5]) || 0) > 0;
    return {
      id: r[0], date: String(r[1] || ''), time: String(r[2] || ''),
      type: isIn ? 'IN' : 'OUT', category: r[4],
      amount: isIn ? (Number(r[5]) || 0) : (Number(r[6]) || 0),
      note: r[7], pic: r[8]
    };
  });

  var attData = readRows('ABSENSI_KARYAWAN');
  var attendance = attData.rows.slice(-100).map(function(r) {
    return { date: String(r[0] || ''), staffName: r[1], role: r[2], clockIn: String(r[3] || '-'), clockOut: String(r[4] || '-'), wageEarned: Number(r[5]) || 0, status: r[6] || 'Hadir' };
  });

  var clsData = readRows('CLOSING_SHIFT');
  var closingHistory = clsData.rows.slice(-60).map(function(r) {
    return {
      id: String(r[0] || ''), date: String(r[1] || ''), time: String(r[2] || ''),
      cashier: String(r[3] || ''), openingCash: Number(r[4]) || 0,
      cashSales: Number(r[5]) || 0, qrisSales: Number(r[6]) || 0,
      transferSales: Number(r[7]) || 0, onlineSales: Number(r[8]) || 0,
      totalSales: Number(r[9]) || 0, expectedCash: Number(r[10]) || 0,
      actualCash: Number(r[11]) || 0, diff: Number(r[12]) || 0
    };
  });

  var audData = readRows('AUDIT_OTORISASI');
  var auditLogs = audData.rows.slice(-80).map(function(r) {
    return {
      id: String(r[0] || ''), date: String(r[1] || ''), time: String(r[2] || ''),
      orderId: String(r[3] || ''), itemName: String(r[4] || ''),
      cashier: String(r[5] || ''), authorizedBy: String(r[6] || ''), reason: String(r[7] || '')
    };
  });

  var logData = readRows('LOG_STOK_GUDANG');
  var stockLogs = logData.rows.slice(-100).map(function(r) {
    return {
      id: String(r[0] || ''), date: String(r[1] || ''), time: String(r[2] || ''),
      itemName: String(r[3] || ''), type: String(r[4] || ''),
      qty: Number(r[5]) || 0, afterStock: Number(r[6]) || 0, pic: String(r[7] || '')
    };
  });

  var setData = readRows('SETTLEMENT_BRAND');
  var brandSettlements = setData.rows.slice(-80).map(function(r) {
    return {
      id: r[0], date: String(r[1] || ''), periodLabel: r[2], brand: r[3],
      grossSales: Number(r[4]) || 0, commissionPct: Number(r[5]) || 10,
      commissionCut: Number(r[6]) || 0, salaryCut: Number(r[7]) || 0,
      netTransfer: Number(r[8]) || 0, pic: r[9]
    };
  });

  return ContentService.createTextOutput(JSON.stringify({
    status: 'ok',
    outletProfile: outletProfileJson ? JSON.parse(outletProfileJson) : null,
    brands: brandsJson ? JSON.parse(brandsJson) : null,
    brandConfig: brandConfigJson ? JSON.parse(brandConfigJson) : null,
    products: products,
    categories: categories,
    inventory: inventory,
    staff: staff,
    promos: promos,
    customers: customers,
    openOrders: openOrders,
    transactions: transactions,
    transactionItems: transactionItems,
    cashflow: cashflow,
    attendance: attendance,
    closingHistory: closingHistory,
    auditLogs: auditLogs,
    stockLogs: stockLogs,
    brandSettlements: brandSettlements
  })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  setupMasterJiwaraSheets();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var metaProps = PropertiesService.getScriptProperties();
  var body = JSON.parse(e.postData.contents);
  var type = body.eventType;
  var d = body.data || {};
  var nowIso = new Date().toISOString();

  function getOrCreate(name) { return ss.getSheetByName(name); }

  if (type === 'OUTLET_PROFILE_UPDATED') {
    metaProps.setProperty('OUTLET_PROFILE_JSON', JSON.stringify(d));
  } else if (type === 'POS_TRANSACTION_PAID') {
    var shPos = getOrCreate('POS_TRANSAKSI');
    var shItem = getOrCreate('POS_ITEM_TERJUAL');
    var posH = getHeaderMap(shPos);
    var notaColIdx = posH['no_nota'] !== undefined ? posH['no_nota'] : 0;
    var alreadyExists = false;
    if (shPos.getLastRow() > 1) {
      var existingIds = shPos.getRange(2, notaColIdx + 1, shPos.getLastRow() - 1, 1).getValues();
      for (var k = 0; k < existingIds.length; k++) {
        if (String(existingIds[k][0]) === String(d.id)) {
          alreadyExists = true;
          break;
        }
      }
    }
    if (!alreadyExists) {
      var items = d.items || [];
      var totalQty = items.reduce(function(s, i) { return s + (i.qty || 0); }, 0);
      var totalHpp = items.reduce(function(s, i) { return s + ((i.cost || 0) * (i.qty || 1)); }, 0);
      var labaKotor = (Number(d.total) || 0) - totalHpp;
      var cashRec = Number(d.cashReceived) || Number(d.total) || 0;
      var changeAmt = Number(d.changeAmount) || 0;

      var trxRow = buildRowByHeaders(shPos, {
        'timestamp': body.timestamp || nowIso,
        'outlet': body.outlet || 'Kopi Jiwara',
        'no_nota': d.id,
        'tanggal': d.date,
        'jam': d.time,
        'jenis_order': d.orderType,
        'tipe_order': d.orderType,
        'nama_pelanggan': d.tableOrCustomer || '-',
        'meja_pelanggan': d.tableOrCustomer || '-',
        'no_wa_crm': d.customerPhone || '-',
        'kasir': d.cashier,
        'metode_bayar': d.paymentMethod,
        'total_item': totalQty,
        'subtotal': d.subtotal,
        'diskon_promo': d.discount || 0,
        'diskon': d.discount || 0,
        'kode_promo': d.promoCode || '-',
        'total_net': d.total,
        'total_bayar': d.total,
        'total_hpp': totalHpp,
        'laba_kotor': labaKotor,
        'status': 'PAID',
        'uang_diterima': cashRec,
        'kembalian': changeAmt,
        'ringkasan_item': JSON.stringify(items)
      });
      shPos.appendRow(trxRow);

      items.forEach(function(it) {
        var qty = Number(it.qty) || 1;
        var unitPrice = Number(it.price) || 0;
        var unitCost = Number(it.cost) || 0;
        var subJual = unitPrice * qty;
        var subHpp = unitCost * qty;
        var itemRow = buildRowByHeaders(shItem, {
          'timestamp': body.timestamp || nowIso,
          'tanggal': d.date,
          'jam': d.time,
          'no_nota': d.id,
          'jenis_order': d.orderType,
          'sku': it.sku || '-',
          'nama_menu': it.name,
          'kategori': it.category || '',
          'brand': it.brand || 'Kopi Jiwara',
          'kena_komisi': it.includeCommissionShare === false ? 'Tidak' : 'Ya',
          'hitung_porsi_gaji': it.includeSalaryShare === false ? 'Tidak' : 'Ya',
          'qty': qty,
          'harga_satuan': unitPrice,
          'hpp_satuan': unitCost,
          'subtotal_jual': subJual,
          'subtotal_item': subJual,
          'subtotal_hpp': subHpp,
          'total_hpp': subHpp,
          'profit_item': subJual - subHpp,
          'laba_kotor_item': subJual - subHpp
        });
        shItem.appendRow(itemRow);
      });
    }
  } else if (type === 'PAID_TRX_CANCELLED') {
    var shPos2 = getOrCreate('POS_TRANSAKSI');
    var posH2 = getHeaderMap(shPos2);
    var notaIdx2 = posH2['no_nota'] !== undefined ? posH2['no_nota'] : 0;
    var statIdx2 = posH2['status'] !== undefined ? posH2['status'] : 12;
    if (shPos2.getLastRow() > 1) {
      var vals = shPos2.getRange(2, 1, shPos2.getLastRow() - 1, shPos2.getLastColumn()).getValues();
      for (var r = 0; r < vals.length; r++) {
        if (String(vals[r][notaIdx2]) === String(d.id)) {
          shPos2.getRange(r + 2, statIdx2 + 1).setValue('CANCELLED');
        }
      }
    }
  } else if (type === 'CASHFLOW_ADDED') {
    var shCf = getOrCreate('ARUS_KAS_CASHFLOW');
    shCf.appendRow([d.id, d.date, d.time, d.type, d.category, d.type === 'IN' ? d.amount : 0, d.type === 'OUT' ? d.amount : 0, d.note, d.pic]);
  } else if (type === 'ATTENDANCE_CLOCK') {
    var shAtt = getOrCreate('ABSENSI_KARYAWAN');
    var updatedAtt = false;
    if (shAtt.getLastRow() > 1) {
      var attVals = shAtt.getRange(2, 1, shAtt.getLastRow() - 1, 7).getValues();
      for (var aIdx = attVals.length - 1; aIdx >= 0; aIdx--) {
        if (String(attVals[aIdx][0]) === String(d.date) && String(attVals[aIdx][1]) === String(d.staffName)) {
          shAtt.getRange(aIdx + 2, 5).setValue(d.clockOut || '-');
          updatedAtt = true;
          break;
        }
      }
    }
    if (!updatedAtt) {
      shAtt.appendRow([d.date, d.staffName, d.role, d.clockIn, d.clockOut, d.wageEarned, d.status]);
    }
  } else if (type === 'SHIFT_CLOSED') {
    var shCls = getOrCreate('CLOSING_SHIFT');
    shCls.appendRow([d.id, d.date, d.time, d.cashier, d.openingCash, d.cashSales, d.qrisSales, d.transferSales, d.onlineSales, d.totalSales, d.expectedCash, d.actualCash, d.diff]);
  } else if (type === 'AUDIT_VOID_ITEM') {
    var shAud = getOrCreate('AUDIT_OTORISASI');
    shAud.appendRow([d.id, d.date, d.time, d.orderId, d.itemName, d.cashier, d.authorizedBy, d.reason]);
  } else if (type === 'INVENTORY_UPDATED') {
    var shLog = getOrCreate('LOG_STOK_GUDANG');
    shLog.appendRow([d.id, d.date, d.time, d.itemName, d.type, d.qty, d.afterStock, d.pic]);
  } else if (type === 'BRAND_SETTLEMENT_PAID') {
    var shSet = getOrCreate('SETTLEMENT_BRAND');
    shSet.appendRow([d.id, d.date, d.periodLabel, d.brand, d.grossSales, d.commissionPct, d.commissionCut, d.salaryCut, d.netTransfer, d.pic]);
  } else if (type === 'SYNC_MASTER_SNAPSHOT') {
    if (d.brands) metaProps.setProperty('BRANDS_LIST_JSON', JSON.stringify(d.brands));
    if (d.brandConfig) metaProps.setProperty('BRAND_CONFIG_JSON', JSON.stringify(d.brandConfig));
    if (d.products) {
      var shM = getOrCreate('MASTER_MENU');
      var mColCount = Math.max(12, shM.getLastColumn());
      if (shM.getLastRow() > 1) shM.getRange(2, 1, shM.getLastRow() - 1, mColCount).clearContent();
      if (d.products.length > 0) {
        var rowsM = d.products.map(function(p) {
          return buildRowByHeaders(shM, {
            'update_time': nowIso,
            'sku': p.sku,
            'nama_menu': p.name,
            'kategori': p.category,
            'brand': p.brand,
            'harga_jual': p.price,
            'hpp_modal': p.cost,
            'stok': p.stock,
            'favorit': p.isFavorite ? 'Ya' : 'Tidak',
            'status': p.active !== false ? 'Aktif' : 'Nonaktif',
            'kena_komisi': p.includeCommissionShare === false ? 'Tidak' : 'Ya',
            'hitung_porsi_gaji': p.includeSalaryShare === false ? 'Tidak' : 'Ya'
          });
        });
        shM.getRange(2, 1, rowsM.length, rowsM[0].length).setValues(rowsM);
      }
    }
    if (d.categories) {
      var shCat = getOrCreate('MASTER_KATEGORI');
      if (shCat.getLastRow() > 1) shCat.getRange(2, 1, shCat.getLastRow() - 1, 2).clearContent();
      if (d.categories.length > 0) {
        var rowsCat = d.categories.map(function(c, idx) { return [idx + 1, c]; });
        shCat.getRange(2, 1, rowsCat.length, 2).setValues(rowsCat);
      }
    }
    if (d.inventory) {
      var shI = getOrCreate('GUDANG_STOK');
      if (shI.getLastRow() > 1) shI.getRange(2, 1, shI.getLastRow() - 1, 7).clearContent();
      if (d.inventory.length > 0) {
        var rowsI = d.inventory.map(function(i) { return [i.code, i.name, i.category, i.stock, i.minStock, i.unit, i.lastOpname]; });
        shI.getRange(2, 1, rowsI.length, 7).setValues(rowsI);
      }
    }
    if (d.staff) {
      var shS = getOrCreate('MASTER_PEGAWAI');
      var stfColCount = Math.max(7, shS.getLastColumn());
      if (shS.getLastRow() > 1) shS.getRange(2, 1, shS.getLastRow() - 1, stfColCount).clearContent();
      if (d.staff.length > 0) {
        var rowsS = d.staff.map(function(s) {
          return buildRowByHeaders(shS, {
            'update_time': nowIso,
            'id_pegawai': s.id,
            'id_staf': s.id,
            'nama_pegawai': s.name,
            'jabatan_role': s.role,
            'jabatan': s.role,
            'pin_akses': s.pin,
            'upah_harian': s.dailyWage,
            'status': s.active ? 'Aktif' : 'Nonaktif'
          });
        });
        shS.getRange(2, 1, rowsS.length, rowsS[0].length).setValues(rowsS);
      }
    }
    if (d.promos) {
      var shP = getOrCreate('MASTER_PROMO');
      var prmColCount = Math.max(9, shP.getLastColumn());
      if (shP.getLastRow() > 1) shP.getRange(2, 1, shP.getLastRow() - 1, prmColCount).clearContent();
      if (d.promos.length > 0) {
        var rowsP = d.promos.map(function(p, idx) {
          return buildRowByHeaders(shP, {
            'update_time': nowIso,
            'id_promo': p.id || ('prm-' + (idx + 1)),
            'kode_promo': p.code,
            'nama_program': p.name,
            'nama_promo': p.name,
            'tipe_diskon': String(p.type || 'percent').toUpperCase(),
            'tipe': String(p.type || 'percent').toUpperCase(),
            'nilai_potongan': p.value,
            'nilai': p.value,
            'min_belanja': p.minOrder || 0,
            'berlaku_sampai': p.validUntil || '-',
            'status': p.active ? 'Aktif' : 'Nonaktif'
          });
        });
        shP.getRange(2, 1, rowsP.length, rowsP[0].length).setValues(rowsP);
      }
    }
    if (d.customers) {
      var shC = getOrCreate('CRM_PELANGGAN');
      if (shC.getLastRow() > 1) shC.getRange(2, 1, shC.getLastRow() - 1, 9).clearContent();
      if (d.customers.length > 0) {
        var rowsC = d.customers.map(function(c) { return [c.id, c.name, c.phone, c.tier, c.visits, c.totalSpend, c.specialVoucher, c.voucherDiscount, c.voucherExpiry]; });
        shC.getRange(2, 1, rowsC.length, 9).setValues(rowsC);
      }
    }
    if (d.openOrders !== undefined) {
      var shO = getOrCreate('OPEN_ORDERS');
      if (shO.getLastRow() > 1) shO.getRange(2, 1, shO.getLastRow() - 1, 9).clearContent();
      if (d.openOrders.length > 0) {
        var rowsO = d.openOrders.map(function(o) { return [o.id, o.date, o.time, o.orderType, o.tableOrCustomer, o.customerPhone || '', o.cashier, o.total, JSON.stringify(o.items || [])]; });
        shO.getRange(2, 1, rowsO.length, 9).setValues(rowsO);
      }
    }
  }

  return ContentService.createTextOutput(JSON.stringify({ status: 'ok', eventType: type })).setMimeType(ContentService.MimeType.JSON);
}