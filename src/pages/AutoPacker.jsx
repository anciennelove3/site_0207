import React, { useState } from 'react';
import { Plus, Trash2, FileSpreadsheet, Package, Calculator, User } from 'lucide-react';
import * as XLSX from 'xlsx-js-style';

// --- Constants ---
const WOOD_DENSITY_KG_M2 = 15.0; 
const PADDING_LW = 0.10; 
const PADDING_H = 0.15;  
const MAX_DIM = 1.6;     

export default function Book3DeclarationApp() {
  const [items, setItems] = useState([]);
  const [results, setResults] = useState(null);

  const [client, setClient] = useState({
    name: '"Ural Special Valve Plant" Limited Liability Company',
    address: "No. 103, building 2, 23A Chelyabinskaya street,\nChelyabinsk, 454904, Russia",
    tel: "007 (351) 210-00-91",
    contractNo: "ART/USVP-01",
    invoiceNo: "ART25CIS004"
  });

  const [newItem, setNewItem] = useState({
    po_no: 'Specification No. 16',
    desc: '',
    hs_code: '84819010',
    material: 'AISI 4130+ENP',
    qty: 0,
    unit_price: 0,
    weight_per_piece: 0,
    od_mm: 0,
    id_mm: 0,
    h_mm: 0,
  });

  const getCurrentDate = () => {
    const date = new Date();
    return date.toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' });
  };

  const handleAddItem = () => {
    if (!newItem.desc) return;
    setItems([...items, { ...newItem, id: Math.random().toString(36).substr(2, 9) }]);
    setNewItem({ ...newItem, desc: '', qty: 0, unit_price: 0, weight_per_piece: 0, od_mm: 0, id_mm: 0, h_mm: 0 });
    setResults(null); 
  };

  const handleDeleteItem = (id) => {
    setItems(items.filter(i => i.id !== id));
    setResults(null);
  };

  const calculatePacking = () => {
    const packedData = items.map(item => {
      const total_nw = item.qty * item.weight_per_piece;
      const amount = item.qty * item.unit_price;
      const l_item_m = item.od_mm / 1000;
      const w_item_m = item.od_mm / 1000; 
      const h_item_m = item.h_mm / 1000;
      const needs_case = total_nw > 15;
      let final_box_dims_str = "";
      let total_vol = 0;
      let total_gw = total_nw + 0.5;
      let cases_needed = 1;

      if (needs_case) {
        let valid_config_found = false;
        let best_dims = { l: 0, w: 0, h: 0 };
        for (let c = 1; c <= item.qty; c++) {
          cases_needed = c;
          const items_per_case = Math.ceil(item.qty / c);
          let best_layout = { nx: 1, ny: items_per_case };
          let min_diff = Infinity;
          for (let x = 1; x <= Math.sqrt(items_per_case); x++) {
            if (items_per_case % x === 0) {
               const y = Math.ceil(items_per_case / x);
               const d1 = x * l_item_m; const d2 = y * w_item_m;
               if (Math.abs(d1 - d2) < min_diff) { min_diff = Math.abs(d1 - d2); best_layout = { nx: x, ny: y }; }
            }
          }
          const box_l_ex = (best_layout.nx * l_item_m) + PADDING_LW;
          const box_w_ex = (best_layout.ny * w_item_m) + PADDING_LW;
          const box_h_ex = h_item_m + PADDING_H;
          if (box_l_ex <= MAX_DIM && box_w_ex <= MAX_DIM && box_h_ex <= MAX_DIM) {
            valid_config_found = true; best_dims = { l: box_l_ex, w: box_w_ex, h: box_h_ex }; break;
          }
        }
        if (!valid_config_found) { best_dims = { l: l_item_m + PADDING_LW, w: w_item_m + PADDING_LW, h: h_item_m + PADDING_H }; }
        const vol_per_case = best_dims.l * best_dims.w * best_dims.h;
        total_vol = vol_per_case * cases_needed;
        const surface_area_per_case = 2 * (best_dims.l*best_dims.w + best_dims.l*best_dims.h + best_dims.w*best_dims.h);
        const crate_weight_per_case = surface_area_per_case * WOOD_DENSITY_KG_M2;
        total_gw = total_nw + (crate_weight_per_case * cases_needed);
        final_box_dims_str = `${best_dims.l.toFixed(2)}*${best_dims.w.toFixed(2)}*${best_dims.h.toFixed(2)} (m) * ${cases_needed} case${cases_needed > 1 ? 's' : ''}`;
      }

      return { ...item, total_nw, total_gw, amount, has_case: needs_case, box_dims_str: final_box_dims_str, vol: total_vol, cases_count: cases_needed };
    });
    setResults(packedData);
  };

  // Helper for Styles
  const c = (val, bold = false, align = 'left', border = false, fontSize = 9, fontName = "Calibri") => {
    return {
      v: val,
      s: {
        font: { name: fontName, sz: fontSize, bold: bold },
        alignment: { vertical: "center", horizontal: align, wrapText: true },
        border: border ? { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } } : {}
      }
    };
  };

  const exportToExcel = () => {
    if (!results) return;

    const wb = XLSX.utils.book_new();
    const CURRENT_DATE = getCurrentDate(); 
    const totalQty = results.reduce((acc, r) => acc + r.qty, 0);
    const totalAmount = results.reduce((acc, r) => acc + r.amount, 0);
    const totalGW = results.reduce((acc, r) => acc + r.total_gw, 0);
    const totalNW = results.reduce((acc, r) => acc + r.total_nw, 0);
    const totalVol = results.reduce((acc, r) => acc + r.vol, 0);
    const totalCasesCount = results.reduce((acc, r) => acc + (r.has_case ? r.cases_count : 0), 0);

    // ==========================================
    // 1. INVOICE (Times New Roman)
    // ==========================================
    const cInv = (v, b=false, a='left', br=false, s=10) => c(v,b,a,br,s, "Times New Roman");

    const invData = [
      [cInv("WENZHOU ARTECH MACHINERY TECHNOLOGY CO., LTD.", true, 'center', false, 18)],
      [cInv("Add.: No.889 Lingzhan Rd., Lingkun St., Dongtou District, Wenzhou, Zhejiang, China 325000", false, 'center', false, 10)],
      [cInv("Tel :  + 86 - 0577 - 8637 5096        Fax : + 86 - 0577 - 8637 7378", false, 'center', false, 10)],
      [cInv("发票", true, 'center', false, 16)], [cInv("COMMERCIAL INVOICE", true, 'center', false, 14)],
      [cInv("To:", true), cInv(client.name), null, null, cInv("INVOICE NO.:", true), cInv(client.invoiceNo)],
      [cInv("Add.:", true), cInv(client.address), null, null, cInv("Commodity:", true), cInv("VALVE PART")],
      [null, null, null, null, cInv("HS CODE:", true), cInv("84819010")],
      [cInv("Tel:", true), cInv(client.tel), null, null, cInv("Date:", true), cInv(CURRENT_DATE)],
      [cInv("Contract No.:", true), cInv(`Contract No.:${client.contractNo}`), null, null, cInv("Currency:", true), cInv("CNY")],
      [], [cInv("Item No.", true, 'center', true), cInv("PO NO.", true, 'center', true), cInv("Description & Drawing no.", true, 'center', true), cInv("Material", true, 'center', true), cInv("Qty. (pcs)", true, 'center', true), cInv("Unit Price", true, 'center', true), cInv("Amount", true, 'center', true)]
    ];
    results.forEach((r, i) => invData.push([cInv(i + 1, false, 'center', true), cInv(r.po_no, false, 'left', true), cInv(r.desc, false, 'left', true), cInv(r.material, false, 'center', true), cInv(r.qty, false, 'center', true), cInv(r.unit_price, false, 'center', true), cInv(r.amount, false, 'center', true)]));
    invData.push([cInv("TOTAL", true, 'center', true), cInv("", false, 'center', true), cInv("", false, 'center', true), cInv("", false, 'center', true), cInv(totalQty, true, 'center', true), cInv("", false, 'center', true), cInv(totalAmount, true, 'center', true)]);
    invData.push([]); invData.push([null, cInv("Price term: EXW Zhejiang", false, 'left')]);
    const wsInv = XLSX.utils.aoa_to_sheet(invData);
    wsInv['!cols'] = [{wch:8}, {wch:25}, {wch:40}, {wch:25}, {wch:10}, {wch:12}, {wch:12}];
    wsInv['!merges'] = [{s:{r:0,c:0},e:{r:0,c:6}}, {s:{r:1,c:0},e:{r:1,c:6}}, {s:{r:2,c:0},e:{r:2,c:6}}, {s:{r:3,c:0},e:{r:3,c:6}}, {s:{r:4,c:0},e:{r:4,c:6}}, {s:{r:5,c:1},e:{r:5,c:3}}, {s:{r:6,c:1},e:{r:6,c:3}}, {s:{r:8,c:1},e:{r:8,c:3}}, {s:{r:9,c:1},e:{r:9,c:3}}];
    XLSX.utils.book_append_sheet(wb, wsInv, "INVOICE_№1");

    // 2. PACKING LIST
    const plData = [
      [cInv("WENZHOU ARTECH MACHINERY TECHNOLOGY CO.,LTD.", true, 'center', false, 18)],
      [cInv("Add.: No.889 Lingzhan Rd., Lingkun St., Dongtou District, Wenzhou, Zhejiang, China 325000", false, 'center', false, 10)],
      [cInv("Tel :  + 86 - 0577 - 8637 5096        Fax : + 86 - 0577 - 8637 7378       Web. : www.china-artech.com", false, 'center', false, 10)],
      [], [cInv("PACKING LIST", true, 'center', false, 14)],
      [cInv("To:", true), cInv(client.name), null, null, null, cInv("INVOICE NO.:", true), cInv(client.invoiceNo)],
      [cInv("Add.:", true), cInv(client.address), null, null, null, cInv("Commodity:", true), cInv("VALVE PART")],
      [null, null, null, null, null, cInv("HS CODE:", true), cInv("84819010")],
      [cInv("Tel:", true), cInv(client.tel), null, null, null, cInv("Date:", true), cInv(CURRENT_DATE)],
      [cInv("Contract No.:", true), cInv(`Contract No.:${client.contractNo}`), null, null, null, cInv("Currency:", true), cInv("CNY")],
      [], [cInv("PO NO.", true, 'center', true), cInv("S.No.", true, 'center', true), cInv("Description", true, 'center', true), cInv("Qty.\n(pcs)", true, 'center', true), cInv("G.W.\n(kgs)", true, 'center', true), cInv("N.W.\n(kgs)", true, 'center', true), cInv("L*W*H (m)", true, 'center', true), cInv("Volume\n(CBM)", true, 'center', true)]
    ];
    results.forEach((r, i) => plData.push([cInv(r.po_no, false, 'left', true), cInv(i + 1, false, 'center', true), cInv(r.desc, false, 'left', true), cInv(r.qty, false, 'center', true), cInv(parseFloat(r.total_gw.toFixed(2)), false, 'center', true), cInv(parseFloat(r.total_nw.toFixed(2)), false, 'center', true), cInv(r.box_dims_str, false, 'center', true), cInv(r.vol > 0 ? parseFloat(r.vol.toFixed(3)) : "", false, 'center', true)]));
    plData.push([cInv("TOTAL", true, 'center', true), cInv("", false, 'center', true), cInv("", false, 'center', true), cInv(totalQty, true, 'center', true), cInv(totalGW.toFixed(2), true, 'center', true), cInv(totalNW.toFixed(2), true, 'center', true), cInv("", false, 'center', true), cInv(totalVol.toFixed(3), true, 'center', true)]);
    const wsPL = XLSX.utils.aoa_to_sheet(plData);
    wsPL['!cols'] = [{wch:20}, {wch:6}, {wch:35}, {wch:10}, {wch:12}, {wch:12}, {wch:30}, {wch:12}];
    wsPL['!merges'] = [{s:{r:0,c:0},e:{r:0,c:7}}, {s:{r:1,c:0},e:{r:1,c:7}}, {s:{r:2,c:0},e:{r:2,c:7}}, {s:{r:4,c:0},e:{r:4,c:7}}, {s:{r:5,c:1},e:{r:5,c:4}}, {s:{r:6,c:1},e:{r:6,c:4}}, {s:{r:8,c:1},e:{r:8,c:4}}, {s:{r:9,c:1},e:{r:9,c:4}}];
    XLSX.utils.book_append_sheet(wb, wsPL, "packing_list_1");

    // ==========================================
    // 3. DECLARATION (BOOK 3 STYLE) - CALIBRI
    // ==========================================
    const cD = (v, b=false, a='left', sz=9) => c(v,b,a,true,sz, "Calibri"); 

    const declData = [
      // Row 0: Title
      [c("中华人民共和国海关出口货物报关单", true, 'center', false, 18, "Calibri")],
      
      // Row 1 (Header 1)
      [cD("境内发货人",false,'left',9), cD("",false,'left',9), cD("出境关别",false,'left',9), cD("",false,'left',9), cD("出口日期",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("申报日期",false,'left',9), cD("备案号",false,'left',9)],
      
      // Row 2 (Values 1)
      [cD("温州阿泰科机械科技有限公司 3303969097",true,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9)],
      
      // Row 3 (Header 2)
      [cD("境外收货人",false,'left',9), cD("",false,'left',9), cD("运输方式",false,'left',9), cD("",false,'left',9), cD("运输工具名称及航次号",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("提运单号",false,'left',9), cD("",false,'left',9)],
      
      // Row 4 (Values 2)
      [cD(client.name,true,'left',9), cD("",false,'left',9), cD("陆运",true,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9)],
      
      // Row 5 (Header 3)
      [cD("生产销售单位",false,'left',9), cD("",false,'left',9), cD("监管方式",false,'left',9), cD("",false,'left',9), cD("征免性质",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("许可证号",false,'left',9), cD("",false,'left',9)],
      
      // Row 6 (Values 3)
      [cD("温州阿泰科机械科技有限公司 3303969097",true,'left',9), cD("",false,'left',9), cD("一般贸易",true,'left',9), cD("",false,'left',9), cD("一般征免",true,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9)],
      
      // Row 7 (Header 4)
      [cD("合同协议号",false,'left',9), cD("",false,'left',9), cD("贸易国（地区）",false,'left',9), cD("",false,'left',9), cD("运抵国（地区）",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("指运港",false,'left',9), cD("离境口岸",false,'left',9)],
      
      // Row 8 (Values 4) - A9 = Invoice No from first sheet F6
      [cD(client.invoiceNo,true,'left',9), cD("",false,'left',9), cD("俄罗斯",true,'left',9), cD("",false,'left',9), cD("俄罗斯",true,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9), cD("",false,'left',9)],
      
      // Row 9 (Header 5)
      [cD("包装种类",false,'left',9), cD("",false,'left',9), cD("件数",false,'left',9), cD("毛重（千克）",false,'left',9), cD("净重(千克)",false,'left',9), cD("",false,'left',9), cD("成交方式",false,'left',9), cD("运费",false,'left',9), cD("保费",false,'left',9)],
      
      // Row 10 (Values 5)
      [
        cD("23",true,'left',9), cD("",false,'left',9), 
        cD(totalCasesCount > 0 ? totalCasesCount : results.length, true,'left',9),
        cD(totalGW.toFixed(2), true,'left',9),
        cD(totalNW.toFixed(2), true,'left',9),
        cD("",false,'left',9), cD("EXW",true,'left',9), cD("",false,'left',9), cD("100人名币",false,'left',9)
      ],
      
      // Row 11: Marks Header
      [cD("随附单证及编号",false,'left',9), cD("",false,'left',9), null, null, null, null, null, null, null],
      // Row 12: Marks Value
      [cD("",false,'left',9), cD("",false,'left',9), null, null, null, null, null, null, null],
      // Row 13: Marks 2
      [cD("标记唛码及备注",false,'left',9), cD("",false,'left',9), null, null, null, null, null, null, null],
      
      // Row 14: Table Header
      [cD("项号", true, 'center', 10), cD("商品编号", true, 'center', 10), cD("商品名称及规格型号", true, 'center', 10), 
       cD("数量及单位", true, 'center', 10), cD("单价/总价/币制", true, 'center', 10), cD("原产国（地区）", true, 'center', 10), 
       cD("最终目的国（地区）", true, 'center', 10), cD("境内货源地", true, 'center', 10), cD("征免", true, 'center', 10)]
    ];

    // ITEMS
    const declMap = new Map();
    results.forEach(r => {
      if (!declMap.has(r.hs_code)) declMap.set(r.hs_code, { hs: r.hs_code, qty: 0, amount: 0, gw: 0, nw: 0, name: "阀门配件（球和阀座）" });
      const item = declMap.get(r.hs_code);
      item.qty += r.qty; item.amount += r.amount;
    });

    Array.from(declMap.values()).forEach((d, i) => {
      const unitPrice = (d.amount / d.qty).toFixed(5);
      const totalAmountStr = d.amount.toFixed(2);
      
      declData.push([
        cD(i + 1, false, 'center', 10), cD(d.hs, false, 'center', 10), cD(d.name, false, 'left', 10),
        cD(d.qty, false, 'center', 10), 
        cD(`${unitPrice} / ${totalAmountStr} / CNY`, false, 'center', 10),
        cD("中国", false, 'center', 10), cD("俄罗斯", false, 'center', 10), cD("温州其他", false, 'center', 10), cD("一般征免", false, 'center', 10)
      ]);
    });

    const wsDecl = XLSX.utils.aoa_to_sheet(declData);
    wsDecl['!cols'] = [{wch:12}, {wch:25}, {wch:30}, {wch:12}, {wch:25}, {wch:12}, {wch:12}, {wch:12}, {wch:12}];
    
    // Merges for Layout
    wsDecl['!merges'] = [
        {s:{r:0,c:0},e:{r:0,c:8}}, // Title
        {s:{r:1,c:0},e:{r:1,c:1}}, {s:{r:2,c:0},e:{r:2,c:1}},
        {s:{r:3,c:0},e:{r:3,c:1}}, {s:{r:4,c:0},e:{r:4,c:1}},
        {s:{r:5,c:0},e:{r:5,c:1}}, {s:{r:6,c:0},e:{r:6,c:1}},
        {s:{r:7,c:0},e:{r:7,c:1}}, {s:{r:8,c:0},e:{r:8,c:1}},
        {s:{r:11,c:0},e:{r:11,c:8}}, {s:{r:12,c:0},e:{r:12,c:8}}, {s:{r:13,c:0},e:{r:13,c:8}}
    ];

    // Borders
    for (let R = 1; R <= 10; ++R) { 
      for (let C = 0; C <= 8; ++C) { 
        const ref = XLSX.utils.encode_cell({r:R, c:C}); 
        if(wsDecl[ref] && !wsDecl[ref].s.border) {
          wsDecl[ref].s.border = { top: {style:"thin"}, bottom: {style:"thin"}, left: {style:"thin"}, right: {style:"thin"} };
        }
      }
    }
    XLSX.utils.book_append_sheet(wb, wsDecl, "出口报关单_(1)");

    // 4. ELEMENTS
    const elementsData = [[c("申报要素", true, 'left', false, 12)], [], [c("商品编码：84819010")], [c("商品描述： 阀门用零件（用于管道，锅炉，罐，桶或类似品的）")], [c("申报要素：")], [c("\"\"")], [c("1. 品名： 阀门配件(球）")], [c("2.用途： 用于球阀的配件")], [c("3.品牌： 无品牌")], [c("4.型号： 无型号")], [c("5.功能： 控制球阀启闭")], [c("6.材质： 低温钢")], [c("7.出口享惠情况：出口货物不能确定在最终目的国(地区)享受优惠关税")], [c("8.品牌类型：无品牌")]];
    const wsElements = XLSX.utils.aoa_to_sheet(elementsData);
    wsElements['!cols'] = [{wch: 80}];
    XLSX.utils.book_append_sheet(wb, wsElements, "申报要素");

    XLSX.writeFile(wb, `Shipping_Docs_${client.invoiceNo}.xlsx`);
  };

  return (
    <div className="min-h-screen bg-gray-50 p-8 font-sans pb-16">
      <div className="max-w-6xl mx-auto space-y-8">
        <div className="flex items-center justify-between"><div><h1 className="text-3xl font-bold text-gray-900">Auto-Packer (Book 3 Style)</h1><p className="text-gray-500 mt-1">Date: {getCurrentDate()}</p></div><div className="bg-blue-100 text-blue-800 px-4 py-2 rounded-lg flex items-center gap-2"><Package size={20} /><span className="font-medium">V14.0</span></div></div>
        <div className="bg-white rounded-xl shadow-sm border border-gray-200 p-6"><h2 className="text-lg font-semibold mb-4 flex items-center gap-2 text-indigo-900"><User className="text-indigo-600" /> Client Info</h2><div className="grid grid-cols-1 md:grid-cols-2 gap-4"><div className="md:col-span-2"><label className="block text-xs font-medium text-gray-700 mb-1">Company</label><input type="text" className="w-full border rounded-md p-2 bg-gray-50" value={client.name} onChange={e => setClient({...client, name: e.target.value})} /></div><div className="md:col-span-2"><label className="block text-xs font-medium text-gray-700 mb-1">Address</label><textarea className="w-full border rounded-md p-2 bg-gray-50 h-20" value={client.address} onChange={e => setClient({...client, address: e.target.value})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Tel:</label><input type="text" className="w-full border rounded-md p-2 bg-gray-50" value={client.tel} onChange={e => setClient({...client, tel: e.target.value})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Invoice No:</label><input type="text" className="w-full border rounded-md p-2 bg-gray-50 font-bold" value={client.invoiceNo} onChange={e => setClient({...client, invoiceNo: e.target.value})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Contract No:</label><input type="text" className="w-full border rounded-md p-2 bg-gray-50" value={client.contractNo} onChange={e => setClient({...client, contractNo: e.target.value})} /></div></div></div>
        <div className="bg-white rounded-xl shadow-sm border border-gray-200 p-6"><h2 className="text-lg font-semibold mb-4 flex items-center gap-2"><Plus className="text-blue-600" /> Add Item</h2><div className="grid grid-cols-1 md:grid-cols-4 gap-4 mb-4"><div className="md:col-span-1"><label className="block text-xs font-medium text-gray-700 mb-1">PO No.</label><input type="text" className="w-full border rounded-md p-2" value={newItem.po_no} onChange={e => setNewItem({...newItem, po_no: e.target.value})} /></div><div className="md:col-span-2"><label className="block text-xs font-medium text-gray-700 mb-1">Description</label><input type="text" className="w-full border rounded-md p-2" value={newItem.desc} onChange={e => setNewItem({...newItem, desc: e.target.value})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Quantity</label><input type="number" className="w-full border rounded-md p-2" placeholder="0" value={newItem.qty === 0 ? '' : newItem.qty} onChange={e => setNewItem({...newItem, qty: Number(e.target.value)})} /></div></div><div className="grid grid-cols-2 md:grid-cols-6 gap-4"><div><label className="block text-xs font-medium text-gray-700 mb-1">OD (mm)</label><input type="number" className="w-full border rounded-md p-2 border-yellow-200" placeholder="0" value={newItem.od_mm === 0 ? '' : newItem.od_mm} onChange={e => setNewItem({...newItem, od_mm: Number(e.target.value)})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">ID (mm)</label><input type="number" className="w-full border rounded-md p-2 border-yellow-200" placeholder="0" value={newItem.id_mm === 0 ? '' : newItem.id_mm} onChange={e => setNewItem({...newItem, id_mm: Number(e.target.value)})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Height (mm)</label><input type="number" className="w-full border rounded-md p-2 border-yellow-200" placeholder="0" value={newItem.h_mm === 0 ? '' : newItem.h_mm} onChange={e => setNewItem({...newItem, h_mm: Number(e.target.value)})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Weight/pc</label><input type="number" step="0.01" className="w-full border rounded-md p-2" placeholder="0" value={newItem.weight_per_piece === 0 ? '' : newItem.weight_per_piece} onChange={e => setNewItem({...newItem, weight_per_piece: Number(e.target.value)})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Price</label><input type="number" step="0.01" className="w-full border rounded-md p-2" placeholder="0" value={newItem.unit_price === 0 ? '' : newItem.unit_price} onChange={e => setNewItem({...newItem, unit_price: Number(e.target.value)})} /></div><div><label className="block text-xs font-medium text-gray-700 mb-1">Material</label><input type="text" className="w-full border rounded-md p-2" value={newItem.material} onChange={e => setNewItem({...newItem, material: e.target.value})} /></div></div><button onClick={handleAddItem} className="mt-4 w-full bg-blue-600 hover:bg-blue-700 text-white font-medium py-2 rounded-lg transition-colors">Add to List</button></div>
        {items.length > 0 && (<div className="bg-white rounded-xl shadow-sm border border-gray-200 p-4"><div className="flex justify-between items-center mb-4"><h3 className="font-bold text-gray-700">Items List ({items.length})</h3><button onClick={calculatePacking} className="px-6 py-2 bg-green-600 hover:bg-green-700 text-white rounded-lg flex items-center gap-2"><Calculator size={18} /> Calculate & Preview</button></div><div className="space-y-2">{items.map(item => (<div key={item.id} className="grid grid-cols-12 gap-2 text-sm border-b py-2 items-center"><div className="col-span-4 font-medium truncate">{item.desc}</div><div className="col-span-3 text-gray-500">OD:{item.od_mm} H:{item.h_mm}</div><div className="col-span-2">x{item.qty}</div><div className="col-span-2">{(item.qty * item.weight_per_piece).toFixed(1)}kg</div><div className="col-span-1 text-right"><button onClick={() => handleDeleteItem(item.id)} className="text-red-500"><Trash2 size={16} /></button></div></div>))}</div></div>)}
        {results && (<div className="bg-indigo-50 border border-indigo-100 p-6 rounded-xl flex justify-between items-center animate-in fade-in"><div><h2 className="text-lg font-bold text-indigo-900">Ready</h2></div><button onClick={exportToExcel} className="px-6 py-3 bg-indigo-600 hover:bg-indigo-700 text-white font-bold rounded-lg flex items-center gap-2 shadow-md hover:scale-105 transition"><FileSpreadsheet size={20} /> Download Documents</button></div>)}
      </div>
      <div className="fixed bottom-4 left-4 text-xs text-gray-400 font-sans pointer-events-none">designed by Sergey Rakov <br /><a href="mailto:rakov_s@icloud.com" className="hover:text-gray-600 pointer-events-auto">rakov_s@icloud.com</a></div>
    </div>
  );
}