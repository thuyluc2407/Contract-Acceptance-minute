import React, { useState, useEffect, useRef, useMemo } from 'react';
import {
  FileText, Upload, Sparkles, CheckCircle2, AlertTriangle, XCircle,
  Download, Settings, Eye, SplitSquareHorizontal, MessageSquarePlus,
  Check, RefreshCw, Plus, Trash2, ShieldCheck, ArrowRight, Pin,
  Calculator, FileCheck, Printer, Code2, Key, Building2, Calendar,
  Search, Filter, ChevronDown, ChevronUp, FileSpreadsheet, Info,
  CheckSquare, Layers, FileWarning, HelpCircle, ExternalLink, Copy,
  Cloud, Share2, FolderPlus, Link2, CheckCircle, Users, Clock, FolderOpen
} from 'lucide-react';
import { initializeApp } from 'firebase/app';
import { getAuth, signInAnonymously, signInWithCustomToken, onAuthStateChanged } from 'firebase/auth';
import {
  getFirestore, doc, setDoc, deleteDoc, onSnapshot, collection, serverTimestamp
} from 'firebase/firestore';

// ============================================================================
// KHỞI TẠO HẠ TẦNG ĐỒNG BỘ HỒ SƠ TRỰC TUYẾN & CHIA SẺ LIÊN PHÒNG BAN
// ============================================================================
const firebaseConfig = typeof __firebase_config !== 'undefined' ? JSON.parse(__firebase_config) : null;
const firebaseApp = firebaseConfig ? initializeApp(firebaseConfig) : null;
const auth = firebaseApp ? getAuth(firebaseApp) : null;
const db = firebaseApp ? getFirestore(firebaseApp) : null;
const appId = typeof __app_id !== 'undefined' ? __app_id : 'default-app-id';

// ============================================================================
// TIỆN ÍCH ĐỌC SỐ TIỀN THÀNH CHỮ TIẾNG VIỆT CHUẨN KẾ TOÁN
// ============================================================================
const MANG_SO = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];

function docHangChuc(so, daydu) {
  let chuoi = '';
  const chuc = Math.floor(so / 10);
  const donvi = so % 10;
  if (chuc > 1) {
    chuoi = ' ' + MANG_SO[chuc] + ' mươi';
    if (donvi === 1) {
      chuoi += ' mốt';
    }
  } else if (chuc === 1) {
    chuoi = ' mười';
    if (donvi === 1) {
      chuoi += ' một';
    }
  } else if (daydu && donvi > 0) {
    chuoi = ' lẻ';
  }
  if (donvi === 5 && chuc >= 1) {
    chuoi += ' lăm';
  } else if (donvi > 1 || (donvi === 1 && chuc === 0)) {
    chuoi += ' ' + MANG_SO[donvi];
  }
  return chuoi;
}

function docBlock(so, daydu) {
  let chuoi = '';
  const tram = Math.floor(so / 100);
  so = so % 100;
  if (daydu || tram > 0) {
    chuoi = ' ' + MANG_SO[tram] + ' trăm';
    chuoi += docHangChuc(so, true);
  } else {
    chuoi = docHangChuc(so, false);
  }
  return chuoi;
}

function docHangTrieu(so, daydu) {
  let chuoi = '';
  const trieu = Math.floor(so / 1000000);
  so = so % 1000000;
  if (trieu > 0) {
    chuoi = docBlock(trieu, daydu) + ' triệu';
    daydu = true;
  }
  const nghin = Math.floor(so / 1000);
  so = so % 1000;
  if (nghin > 0) {
    chuoi += docBlock(nghin, daydu) + ' nghìn';
    daydu = true;
  }
  if (so > 0) {
    chuoi += docBlock(so, daydu);
  }
  return chuoi;
}

function numberToVietnameseWords(so) {
  if (so === null || so === undefined || isNaN(so)) return '';
  so = Math.round(Number(so));
  if (so === 0) return 'Không đồng chẵn';
  if (so < 0) return 'Âm ' + numberToVietnameseWords(Math.abs(so)).toLowerCase();

  let chuoi = '';
  let hauto = '';
  let ty = 0;
  do {
    ty = so % 1000000000;
    so = Math.floor(so / 1000000000);
    if (so > 0) {
      chuoi = docHangTrieu(ty, true) + hauto + chuoi;
    } else {
      chuoi = docHangTrieu(ty, false) + hauto + chuoi;
    }
    hauto = ' tỷ';
  } while (so > 0);

  chuoi = chuoi.trim();
  if (chuoi.length > 0) {
    chuoi = chuoi.charAt(0).toUpperCase() + chuoi.slice(1) + ' đồng chẵn';
  }
  return chuoi.replace(/\s+/g, ' ');
}

function normalizeWords(str) {
  if (!str) return '';
  return str
    .toLowerCase()
    .replace(/[.,\/#!$%\^&\*;:{}=\-_`~()]/g, '')
    .replace(/\bchẵn\b/g, '')
    .replace(/\bđồng\b/g, '')
    .replace(/\bvnđ\b/g, '')
    .replace(/\bvnd\b/g, '')
    .replace(/\bngàn\b/g, 'nghìn')
    .replace(/\blinh\b/g, 'lẻ')
    .replace(/\s+/g, ' ')
    .trim();
}

function formatVND(num) {
  if (num === null || num === undefined || isNaN(num)) return '0';
  return Number(num).toLocaleString('vi-VN');
}

function formatDateVN(isoDate) {
  if (!isoDate) return '.../.../2026';
  const parts = isoDate.split('-');
  if (parts.length !== 3) return isoDate;
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

// ============================================================================
// TẠO FILE .DOCX MẪU CHUẨN TRỰC TIẾP TRÊN TRÌNH DUYỆT BẰNG PIZZIP
// ============================================================================
function escapeXml(unsafe) {
  return String(unsafe)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function buildValidDocxBlob(PizZipLib, docType = 'contract', customDataForAudit = null) {
  const zip = new PizZipLib();

  const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

  const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

  const wordRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
</Relationships>`;

  const p = (text, bold = false, align = 'left', size = 24) => `
    <w:p>
      <w:pPr>
        <w:jc w:val="${align}"/>
        <w:spacing w:after="120" w:line="276" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>
          ${bold ? '<w:b/>' : ''}
          <w:sz w:val="${size}"/>
        </w:rPr>
        <w:t xml:space="preserve">${text}</w:t>
      </w:r>
    </w:p>`;

  let bodyContent = '';

  if (docType === 'contract') {
    bodyContent = `
      ${p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', true, 'center', 26)}
      ${p('Độc lập - Tự do - Hạnh phúc', true, 'center', 26)}
      ${p('-----------------------------------', false, 'center', 22)}
      ${p('HỢP ĐỒNG KINH TẾ CUNG CẤP THIẾT BỊ & DỊCH VỤ', true, 'center', 30)}
      ${p('Số: {so_hop_dong}', true, 'center', 24)}
      ${p('Căn cứ Bộ luật Dân sự số 91/2015/QH13 và Luật Thương mại số 36/2005/QH11;', false, 'left', 24)}
      ${p('Căn cứ Báo giá số {so_bao_gia} ngày {ngay_bao_gia} của Nhà cung cấp;', false, 'left', 24)}
      ${p('Hôm nay, ngày {ngay_ky}, tại Văn phòng Công ty, chúng tôi gồm có:', false, 'left', 24)}
      ${p('BÊN A (BÊN MUA): {ben_mua_ten}', true, 'left', 24)}
      ${p('Mã số thuế Bên A: {ben_mua_mst} | Đại diện: {ben_mua_dai_dien}', false, 'left', 24)}
      ${p('BÊN B (NHÀ CUNG CẤP): {ten_cong_ty}', true, 'left', 24)}
      ${p('Mã số thuế: {ma_so_thue}', false, 'left', 24)}
      ${p('Địa chỉ trụ sở: {dia_chi_ncc}', false, 'left', 24)}
      ${p('Đại diện hợp pháp: {dai_dien_ncc} - Chức vụ: {chuc_vu_ncc}', false, 'left', 24)}
      ${p('ĐIỀU 1. NỘI DUNG HÀNG HÓA & ĐƠN GIÁ CHI TIẾT', true, 'left', 25)}
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9360" w:type="dxa"/>
          <w:tblBorders>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tr>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>STT</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Tên hàng hóa / Quy cách</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>ĐVT</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Số lượng</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Đơn giá (VNĐ)</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Thành tiền (VNĐ)</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>{#bang_hang_hoa}{stt}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{ten_hang}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{dvt}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{so_luong}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{don_gia_fmt}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{thanh_tien_fmt}{/bang_hang_hoa}</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
      ${p('Cộng tiền hàng trước thuế: {gia_tri_truoc_thue} VNĐ', false, 'right', 24)}
      ${p('Thuế GTGT (VAT {thue_vat_phan_tram}%): {tien_thue_vat} VNĐ', false, 'right', 24)}
      ${p('TỔNG GIÁ TRỊ HỢP ĐỒNG SAU THUẾ: {gia_tri_hd} VNĐ', true, 'right', 25)}
      ${p('Số tiền viết bằng chữ: {so_tien_bang_chu}.', true, 'left', 24)}
      ${p('ĐIỀU 2. THỜI HẠN NGHIỆM THU & BẢO HÀNH', true, 'left', 25)}
      ${p('- Ngày bàn giao & nghiệm thu dự kiến: {ngay_nghiem_thu}.', false, 'left', 24)}
      ${p('- Điều khoản bảo hành & thanh toán: {dieu_khoan_bao_hanh}.', false, 'left', 24)}
      ${p('ĐẠI DIỆN BÊN A                                                  ĐẠI DIỆN BÊN B', true, 'center', 24)}
      ${p('(Ký, ghi rõ họ tên, đóng dấu)                                 (Ký, ghi rõ họ tên, đóng dấu)', false, 'center', 22)}
    `;
  } else if (docType === 'acceptance') {
    bodyContent = `
      ${p('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', true, 'center', 26)}
      ${p('Độc lập - Tự do - Hạnh phúc', true, 'center', 26)}
      ${p('-----------------------------------', false, 'center', 22)}
      ${p('BIÊN BẢN NGHIỆM THU BÀN GIAO & ĐỐI CHIẾU THANH LÝ', true, 'center', 28)}
      ${p('Căn cứ Hợp đồng Kinh tế số: {so_hop_dong} ký ngày {ngay_ky}', true, 'center', 24)}
      ${p('Hôm nay, ngày {ngay_nghiem_thu}, hai bên tiến hành nghiệm thu thực tế gồm:', false, 'left', 24)}
      ${p('1. BÊN NHẬN BÀN GIAO (BÊN A): {ben_mua_ten} (MST: {ben_mua_mst})', true, 'left', 24)}
      ${p('2. BÊN GIAO HÀNG (BÊN B): {ten_cong_ty} (MST: {ma_so_thue})', true, 'left', 24)}
      ${p('Địa chỉ Bên B: {dia_chi_ncc}', false, 'left', 24)}
      ${p('I. KHỐI LƯỢNG HÀNG HÓA ĐÃ NGHIỆM THU ĐẠT YÊU CẦU:', true, 'left', 24)}
      <w:tbl>
        <w:tblPr>
          <w:tblW w:w="9360" w:type="dxa"/>
          <w:tblBorders>
            <w:top w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:left w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:bottom w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:right w:val="single" w:sz="6" w:space="0" w:color="334155"/>
            <w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
            <w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
          </w:tblBorders>
        </w:tblPr>
        <w:tr>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>STT</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hạng mục nghiệm thu</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>ĐVT</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>SL Nghiệm thu</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Thành tiền (VNĐ)</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Kết luận</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>{#bang_hang_hoa}{stt}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{ten_hang}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{dvt}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{so_luong}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>{thanh_tien_fmt}</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Đạt 100%{/bang_hang_hoa}</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
      ${p('II. GIÁ TRỊ QUYẾT TOÁN NGHIỆM THU:', true, 'left', 24)}
      ${p('- Giá trị trước thuế GTGT: {gia_tri_truoc_thue} VNĐ | Thuế VAT ({thue_vat_phan_tram}%): {tien_thue_vat} VNĐ', false, 'left', 24)}
      ${p('- Tổng giá trị thanh toán: {gia_tri_hd} VNĐ (Bằng chữ: {so_tien_bang_chu})', true, 'left', 24)}
      ${p('- Cam kết bảo hành sau nghiệm thu: {dieu_khoan_bao_hanh}', false, 'left', 24)}
      ${p('ĐẠI DIỆN BÊN A                                                  ĐẠI DIỆN BÊN B', true, 'center', 24)}
    `;
  } else if (docType === 'audit_appendix' && customDataForAudit) {
    const { formData, auditResults, notes, auditScore } = customDataForAudit;
    const issuesXml = auditResults.map((item, idx) =>
      p(`${idx + 1}. [${escapeXml(item.severity.toUpperCase())}] ${escapeXml(item.title)} - ${escapeXml(item.message)}`, item.severity === 'error', 'left', 22)
    ).join('');
    const notesXml = notes.map((n, idx) =>
      p(`${idx + 1}. [${escapeXml(n.role)} - ${escapeXml(n.author)}] Trường "${escapeXml(n.fieldLabel)}" (${n.resolved ? 'Đã xử lý' : 'Chờ xử lý'}): ${escapeXml(n.content)} (${escapeXml(n.timestamp)})`, false, 'left', 22)
    ).join('');

    bodyContent = `
      ${p('PHỤ LỤC KIỂM TOÁN NỘI BỘ: ĐỐI CHIẾU BÁO GIÁ & LỊCH SỬ PHÊ DUYỆT', true, 'center', 28)}
      ${p(`Hồ sơ Hợp đồng số: ${escapeXml(formData.so_hop_dong)} | Đối chiếu Báo giá gốc số: ${escapeXml(formData.so_bao_gia)}`, true, 'center', 24)}
      ${p(`Nhà cung cấp: ${escapeXml(formData.ten_cong_ty)} (MST: ${escapeXml(formData.ma_so_thue)})`, false, 'left', 24)}
      ${p(`Điểm tín nhiệm kiểm toán (Audit Score): ${auditScore}/100 điểm | Thời gian xuất: ${new Date().toLocaleString('vi-VN')}`, true, 'left', 24)}
      ${p('I. KẾT QUẢ KIỂM TRA NỘI TẠI & ĐỐI CHIẾU CHÉO TỰ ĐỘNG:', true, 'left', 25)}
      ${issuesXml}
      ${p('II. NHẬT KÝ GHI CHÚ KIỂM DUYỆT LIÊN PHÒNG BAN (PIN NOTES):', true, 'left', 25)}
      ${notesXml || p('Không có ghi chú phát sinh.', false, 'left', 22)}
      ${p('XÁC NHẬN CỦA BỘ PHẬN MUA HÀNG          KẾ TOÁN KIỂM SOÁT          PHÁP CHẾ DUYỆT', true, 'center', 23)}
    `;
  }

  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${bodyContent}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1417"/>
    </w:sectPr>
  </w:body>
</w:document>`;

  zip.file('[Content_Types].xml', contentTypesXml);
  zip.folder('_rels').file('.rels', relsXml);
  const wordFolder = zip.folder('word');
  wordFolder.file('document.xml', documentXml);
  wordFolder.folder('_rels').file('document.xml.rels', wordRelsXml);

  return zip.generate({
    type: 'arraybuffer',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  });
}

// Quét mọi biến {placeholder} từ file .docx XML
function extractPlaceholdersFromDocxBuffer(PizZipLib, arrayBuffer) {
  try {
    const zip = new PizZipLib(arrayBuffer);
    const docXmlFile = zip.file('word/document.xml');
    if (!docXmlFile) return [];
    const xmlText = docXmlFile.asText();
    // Loại bỏ thẻ XML nằm xen giữa các ký tự trong Word (run splitting) để gom text
    const strippedText = xmlText.replace(/<[^>]+>/g, '');
    const regex = /\{([#\/]?[a-zA-Z0-9_]+)\}/g;
    const found = new Set();
    let match;
    while ((match = regex.exec(strippedText)) !== null) {
      found.add(match[1]);
    }
    return Array.from(found);
  } catch (err) {
    console.error('Lỗi quét biến .docx:', err);
    return [];
  }
}

// ============================================================================
// DỮ LIỆU MẶC ĐỊNH & KỊCH BẢN DEMO BÁO GIÁ CÓ LỖI ĐỂ TEST AUDIT
// ============================================================================
const STANDARD_FIELDS = new Set([
  'so_hop_dong', 'ngay_ky', 'ngay_nghiem_thu', 'so_bao_gia', 'ngay_bao_gia',
  'ben_mua_ten', 'ben_mua_mst', 'ben_mua_dai_dien',
  'ten_cong_ty', 'ma_so_thue', 'dia_chi_ncc', 'dai_dien_ncc', 'chuc_vu_ncc',
  'gia_tri_truoc_thue', 'thue_vat_phan_tram', 'tien_thue_vat', 'gia_tri_hd',
  'so_tien_bang_chu', 'dieu_khoan_bao_hanh',
  '#bang_hang_hoa', '/bang_hang_hoa', 'stt', 'ten_hang', 'dvt', 'so_luong', 'don_gia_fmt', 'thanh_tien_fmt'
]);

const DEMO_QUOTATION_WITH_ERROR = {
  ten_nha_cung_cap: 'CÔNG TY CỔ PHẦN GIẢI PHÁP CÔNG NGHỆ SỐ SAO VIỆT',
  ma_so_thue: '0108945623',
  dia_chi_ncc: 'Tầng 12, Tòa nhà Peakview, Số 36 Hoàng Cầu, Quận Đống Đa, TP. Hà Nội',
  so_bao_gia: 'BG-2026/1108-SV',
  ngay_bao_gia: '2026-11-28',
  danh_sach_hang_hoa: [
    {
      ten_hang: 'Máy chủ Rack Server Dell PowerEdge R750xs (2x Xeon Silver, 64GB RAM)',
      dvt: 'Bộ',
      so_luong: 2,
      don_gia: 85000000,
      thanh_tien: 170000000
    },
    {
      ten_hang: 'Thiết bị tường lửa Firewall Fortinet FortiGate 100F kèm License 1 năm',
      dvt: 'Chiếc',
      so_luong: 3,
      don_gia: 24500000,
      thanh_tien: 74000000
    },
    {
      ten_hang: 'Dịch vụ triển khai, cấu hình HA Cluster & chuyển giao vận hành tận nơi',
      dvt: 'Gói',
      so_luong: 1,
      don_gia: 15000000,
      thanh_tien: 15000000
    }
  ],
  tong_tien_truoc_thue: 259000000,
  thue_vat_phan_tram: 8,
  tien_thue_vat: 20720000,
  tong_tien_sau_thue: 279720000
};

const CLEAN_DEMO_QUOTATION = {
  ten_nha_cung_cap: 'CÔNG TY TNHH THIẾT BỊ CÔNG NGHIỆP BÁCH KHOA Á CHÂU',
  ma_so_thue: '0316548920',
  dia_chi_ncc: 'Số 145 Điện Biên Phủ, Phường Đa Kao, Quận 1, TP. Hồ Chí Minh',
  so_bao_gia: 'BG-BKAC/2026-095',
  ngay_bao_gia: '2026-12-01',
  danh_sach_hang_hoa: [
    {
      ten_hang: 'Hệ thống cảm biến IoT giám sát nhiệt độ kho lạnh chuẩn công nghiệp IP67',
      dvt: 'Bộ',
      so_luong: 10,
      don_gia: 6800000,
      thanh_tien: 68000000
    },
    {
      ten_hang: 'Bộ điều khiển trung tâm Gateway LoRaWAN công suất cao',
      dvt: 'Bộ',
      so_luong: 2,
      don_gia: 18500000,
      thanh_tien: 37000000
    },
    {
      ten_hang: 'Phần mềm Dashboard cảnh báo tức thời & tích hợp ERP (Bản quyền vĩnh viễn)',
      dvt: 'Gói',
      so_luong: 1,
      don_gia: 25000000,
      thanh_tien: 25000000
    }
  ],
  tong_tien_truoc_thue: 130000000,
  thue_vat_phan_tram: 8,
  tien_thue_vat: 10400000,
  tong_tien_sau_thue: 140400000
};

const INITIAL_FORM_DATA = {
  so_hop_dong: '108/2026/HĐKT-VNPT-SV',
  ngay_ky: '2026-12-02',
  ngay_nghiem_thu: '2026-12-15',
  so_bao_gia: 'BG-2026/1108-SV',
  ngay_bao_gia: '2026-11-28',
  ben_mua_ten: 'TẬP ĐOÀN ĐẦU TƯ & PHÁT TRIỂN HẠ TẦNG ĐẠI VIỆT',
  ben_mua_mst: '0101248596',
  ben_mua_dai_dien: 'Ông Nguyễn Minh Hoàng - Phó Tổng Giám đốc',
  ten_cong_ty: 'CÔNG TY CỔ PHẦN GIẢI PHÁP CÔNG NGHỆ SỐ SAO VIỆT',
  ma_so_thue: '0108945623',
  dia_chi_ncc: 'Tầng 12, Tòa nhà Peakview, Số 36 Hoàng Cầu, Quận Đống Đa, TP. Hà Nội',
  dai_dien_ncc: 'Bà Trần Thu Hà',
  chuc_vu_ncc: 'Giám đốc Kinh doanh',
  bang_hang_hoa: [
    {
      id: 'item-1',
      ten_hang: 'Máy chủ Rack Server Dell PowerEdge R750xs (2x Xeon Silver, 64GB RAM)',
      dvt: 'Bộ',
      so_luong: 2,
      don_gia: 85000000,
      thanh_tien: 170000000
    },
    {
      id: 'item-2',
      ten_hang: 'Thiết bị tường lửa Firewall Fortinet FortiGate 100F kèm License 1 năm',
      dvt: 'Chiếc',
      so_luong: 3,
      don_gia: 24500000,
      thanh_tien: 73500000
    },
    {
      id: 'item-3',
      ten_hang: 'Dịch vụ triển khai, cấu hình HA Cluster & chuyển giao vận hành tận nơi',
      dvt: 'Gói',
      so_luong: 1,
      don_gia: 15000000,
      thanh_tien: 15000000
    }
  ],
  gia_tri_truoc_thue: 258500000,
  thue_vat_phan_tram: 8,
  tien_thue_vat: 20680000,
  gia_tri_hd: 279180000,
  so_tien_bang_chu: 'Hai trăm bảy mươi chín triệu một trăm tám mươi nghìn đồng chẵn',
  dieu_khoan_bao_hanh: 'Bảo hành chính hãng 36 tháng tận nơi (Onsite 24/7). Thanh toán 100% trong vòng 15 ngày làm việc kể từ ngày ký Biên bản nghiệm thu và nhận đủ Hóa đơn GTGT hợp lệ.',
  custom_fields: {}
};

const INITIAL_PIN_NOTES = [
  {
    id: 'note-1',
    fieldKey: 'bang_hang_hoa_1',
    fieldLabel: 'Dòng hàng #2 - Thành tiền Firewall FortiGate',
    role: 'Kế toán',
    author: 'Lê Thanh Tâm (Kế toán trưởng)',
    content: 'Phát hiện Báo giá gốc của NCC nhân nhầm 3 x 24.500.000 = 74.000.000đ (thừa 500.000đ). Đã điều chỉnh lại trên Hợp đồng về đúng 73.500.000đ, đề nghị Mua hàng yêu cầu NCC xác nhận lại.',
    resolved: false,
    timestamp: '08:45 - 04/12/2026'
  },
  {
    id: 'note-2',
    fieldKey: 'dieu_khoan_bao_hanh',
    fieldLabel: 'Điều 2 - Bảo hành & Thanh toán',
    role: 'Pháp chế',
    author: 'Ls. Phạm Quốc Bảo (Trưởng phòng Pháp chế)',
    content: 'Đã bổ sung yêu cầu SLA hỗ trợ Onsite 24/7 và giữ điều kiện thanh toán sau khi có Biên bản nghiệm thu đạt 100%. Đủ điều kiện trình ký sau khi chốt lệch giá.',
    resolved: true,
    timestamp: '09:10 - 04/12/2026'
  }
];

const FIELD_OPTIONS_FOR_NOTES = [
  { key: 'so_hop_dong', label: 'Số Hợp đồng' },
  { key: 'ten_cong_ty', label: 'Tên Nhà cung cấp (Bên B)' },
  { key: 'ma_so_thue', label: 'Mã số thuế NCC' },
  { key: 'ngay_ky', label: 'Ngày ký & Ngày nghiệm thu' },
  { key: 'bang_hang_hoa_0', label: 'Dòng hàng #1' },
  { key: 'bang_hang_hoa_1', label: 'Dòng hàng #2' },
  { key: 'bang_hang_hoa_2', label: 'Dòng hàng #3' },
  { key: 'gia_tri_hd', label: 'Tổng giá trị Hợp đồng & VAT' },
  { key: 'so_tien_bang_chu', label: 'Số tiền viết bằng chữ' },
  { key: 'dieu_khoan_bao_hanh', label: 'Điều 2 - Bảo hành & Thanh toán' }
];

const ROLE_STYLES = {
  'Mua hàng': 'bg-sky-100 text-sky-800 border-sky-200',
  'Kế toán': 'bg-amber-100 text-amber-800 border-amber-200',
  'Pháp chế': 'bg-purple-100 text-purple-800 border-purple-200',
  'Giám đốc': 'bg-emerald-100 text-emerald-800 border-emerald-200'
};

export default function App() {
  const [docxReady, setDocxReady] = useState(false);
  const [libError, setLibError] = useState('');

  const [user, setUser] = useState(null);
  const [caseId, setCaseId] = useState(() => {
    const params = new URLSearchParams(window.location.search);
    return params.get('case') || '';
  });
  const [caseStatus, setCaseStatus] = useState('draft');
  const [cloudCases, setCloudCases] = useState([]);
  const [isSavingCloud, setIsSavingCloud] = useState(false);
  const [lastSyncedAt, setLastSyncedAt] = useState('');
  const [showCloudDriveModal, setShowCloudDriveModal] = useState(false);

  const [gdriveConfig, setGdriveConfig] = useState({
    clientId: '',
    accessToken: '',
    folderName: 'BPM_HopDong_NghiemThu_2026',
    folderId: '',
    connectedEmail: ''
  });
  const [isUploadingDrive, setIsUploadingDrive] = useState(false);
  const isRemoteUpdateRef = useRef(false);

  const [templateLibrary, setTemplateLibrary] = useState([]);
  const [selectedTemplateId, setSelectedTemplateId] = useState('');
  const [newTemplateCategoryName, setNewTemplateCategoryName] = useState('');
  const [newTemplateDescription, setNewTemplateDescription] = useState('');
  const [showAddTemplateInput, setShowAddTemplateInput] = useState(true);

  const [contractBuffer, setContractBuffer] = useState(null);
  const [acceptanceBuffer, setAcceptanceBuffer] = useState(null);
  const [contractTemplateName, setContractTemplateName] = useState('');
  const [acceptanceTemplateName, setAcceptanceTemplateName] = useState('');
  const [detectedPlaceholders, setDetectedPlaceholders] = useState([]);
  const [customPlaceholderKeys, setCustomPlaceholderKeys] = useState([]);

  const [formData, setFormData] = useState(INITIAL_FORM_DATA);
  const [autoCalcTotals, setAutoCalcTotals] = useState(true);
  const [highlightAutoFilled, setHighlightAutoFilled] = useState(true);
  const [recentlyFilledKeys, setRecentlyFilledKeys] = useState(new Set(['ten_cong_ty', 'ma_so_thue', 'so_bao_gia', 'gia_tri_hd']));

  const [baselineQuotation, setBaselineQuotation] = useState(DEMO_QUOTATION_WITH_ERROR);
  const [quotationFilePreview, setQuotationFilePreview] = useState({
    type: 'virtual_demo',
    name: 'Scan_BaoGia_SaoViet_BG1108_CoLoiCongNham.pdf',
    url: null,
    mimeType: 'application/pdf',
    base64: null
  });

  const [ocrState, setOcrState] = useState({
    loading: false,
    step: 0,
    message: '',
    error: ''
  });

  const [customApiKey, setCustomApiKey] = useState('');
  const [selectedModel, setSelectedModel] = useState('gemini-2.5-flash');
  const [showApiModal, setShowApiModal] = useState(false);
  const [showPrintAuditModal, setShowPrintAuditModal] = useState(false);
  const [toastMessage, setToastMessage] = useState(null);

  const [previewMode, setPreviewMode] = useState('contract');
  const [mobilePane, setMobilePane] = useState('middle');
  const [leftSectionOpen, setLeftSectionOpen] = useState({
    templates: true,
    audit: true,
    form: true
  });

  const [notes, setNotes] = useState(INITIAL_PIN_NOTES);
  const [noteFilter, setNoteFilter] = useState('all');
  const [selectedFieldFilter, setSelectedFieldFilter] = useState('all');
  const [newNote, setNewNote] = useState({
    fieldKey: 'gia_tri_hd',
    role: 'Kế toán',
    author: 'Nguyễn Thu Trang',
    content: ''
  });

  const fieldRefs = useRef({});
  const noteInputRef = useRef(null);

  const showToast = (msg, type = 'success') => {
    setToastMessage({ msg, type });
    setTimeout(() => setToastMessage(null), 4200);
  };

  // ============================================================================
  // KẾT NỐI XÁC THỰC & ĐỒNG BỘ HỒ SƠ TRỰC TUYẾN THỜI GIAN THỰC
  // ============================================================================
  useEffect(() => {
    if (!auth) return;
    const initAuth = async () => {
      try {
        if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch (err) {
        console.error('Lỗi xác thực phiên làm việc:', err);
      }
    };
    initAuth();
    const unsubscribe = onAuthStateChanged(auth, setUser);
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (!user || !db) return;
    const casesCol = collection(db, 'artifacts', appId, 'public', 'data', 'contract_cases');
    const unsub = onSnapshot(
      casesCol,
      (snapshot) => {
        const list = snapshot.docs.map((d) => ({ id: d.id, ...d.data() }));
        list.sort((a, b) => (b.updatedAtMs || 0) - (a.updatedAtMs || 0));
        setCloudCases(list);
      },
      (err) => console.error('Lỗi tải danh sách hồ sơ:', err)
    );
    return () => unsub();
  }, [user]);

  useEffect(() => {
    if (!user || !db) return;
    const tplCol = collection(db, 'artifacts', appId, 'public', 'data', 'company_templates');
    const unsub = onSnapshot(
      tplCol,
      (snapshot) => {
        const list = snapshot.docs.map((d) => ({ id: d.id, ...d.data() }));
        list.sort((a, b) => (a.createdAtMs || 0) - (b.createdAtMs || 0));
        setTemplateLibrary(list);
        if (list.length > 0) {
          setSelectedTemplateId((prev) => (prev && list.some((item) => item.id === prev) ? prev : list[0].id));
        }
      },
      (err) => console.error('Lỗi đồng bộ thư viện mẫu công ty:', err)
    );
    return () => unsub();
  }, [user]);

  useEffect(() => {
    if (!user || !db || !caseId) return;
    const caseDocRef = doc(db, 'artifacts', appId, 'public', 'data', 'contract_cases', caseId);
    const unsub = onSnapshot(
      caseDocRef,
      (snap) => {
        if (!snap.exists()) return;
        const data = snap.data();
        isRemoteUpdateRef.current = true;
        if (data.formData) setFormData(data.formData);
        if (data.baselineQuotation) setBaselineQuotation(data.baselineQuotation);
        if (Array.isArray(data.notes)) setNotes(data.notes);
        if (data.caseStatus) setCaseStatus(data.caseStatus);
        if (data.updatedAtText) setLastSyncedAt(data.updatedAtText);
        setTimeout(() => {
          isRemoteUpdateRef.current = false;
        }, 250);
      },
      (err) => console.error('Lỗi đồng bộ hồ sơ chi tiết:', err)
    );
    return () => unsub();
  }, [user, caseId]);

  const generateNewCaseCode = () => {
    const cleanSoHd = (formData.so_hop_dong || 'HD').replace(/[^a-zA-Z0-9]/g, '').slice(0, 10);
    const rand = Math.random().toString(36).substring(2, 6).toUpperCase();
    return `HS-${cleanSoHd || '2026'}-${rand}`;
  };

  const getShareableCaseUrl = (targetId) => {
    const url = new URL(window.location.href);
    if (targetId) {
      url.searchParams.set('case', targetId);
    }
    return url.toString();
  };

  const handleSaveAndShareOnline = async (nextStatus = null) => {
    if (!user || !db) {
      showToast('Hệ thống lưu trữ trực tuyến đang khởi tạo (hoặc chưa cấu hình Firebase), vui lòng kiểm tra lại!', 'error');
      return;
    }

    setIsSavingCloud(true);
    try {
      const activeCaseId = caseId || generateNewCaseCode();
      const statusToSave = nextStatus || caseStatus;
      const nowText = new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }) + ' - ' + new Date().toLocaleDateString('vi-VN');

      const payload = {
        caseId: activeCaseId,
        so_hop_dong: formData.so_hop_dong,
        ten_cong_ty: formData.ten_cong_ty,
        gia_tri_hd: formData.gia_tri_hd,
        auditScore,
        errorsCount: summaryCounts.errorsCount,
        caseStatus: statusToSave,
        formData,
        baselineQuotation,
        notes,
        updatedBy: user.uid,
        updatedAtText: nowText,
        updatedAtMs: Date.now(),
        serverUpdatedAt: serverTimestamp()
      };

      const caseDocRef = doc(db, 'artifacts', appId, 'public', 'data', 'contract_cases', activeCaseId);
      await setDoc(caseDocRef, payload, { merge: true });

      if (!caseId) {
        setCaseId(activeCaseId);
        const shareUrl = getShareableCaseUrl(activeCaseId);
        window.history.replaceState({}, '', shareUrl);
      }
      if (nextStatus) setCaseStatus(nextStatus);
      setLastSyncedAt(nowText);

      const link = getShareableCaseUrl(activeCaseId);
      await navigator.clipboard?.writeText(link).catch(() => {});
      showToast(
        `Đã lưu trực tuyến Mã hồ sơ "${activeCaseId}" & sao chép Link gửi duyệt vào Clipboard!`,
        'success'
      );
    } catch (err) {
      console.error('Lỗi lưu hồ sơ trực tuyến:', err);
      showToast(`Không thể lưu hồ sơ trực tuyến: ${err.message}`, 'error');
    } finally {
      setIsSavingCloud(false);
    }
  };

  const handleSwitchCase = (targetCaseId) => {
    setCaseId(targetCaseId);
    const shareUrl = getShareableCaseUrl(targetCaseId);
    window.history.replaceState({}, '', shareUrl);
    showToast(`Đã mở hồ sơ trực tuyến: ${targetCaseId}`, 'success');
  };

  // ============================================================================
  // KẾT NỐI GOOGLE DRIVE OAUTH 2.0, TẠO THƯ MỤC & ĐẨY TRỌN BỘ HỒ SƠ LÊN DRIVE
  // ============================================================================
  const connectGoogleDriveOAuth = async () => {
    if (!gdriveConfig.clientId.trim()) {
      showToast('Vui lòng nhập Google OAuth 2.0 Client ID để kết nối Google Drive cá nhân/công ty!', 'warning');
      return;
    }

    try {
      await new Promise((resolve, reject) => {
        const existing = document.querySelector('script[src="https://accounts.google.com/gsi/client"]');
        if (existing) return resolve();
        const s = document.createElement('script');
        s.src = 'https://accounts.google.com/gsi/client';
        s.async = true;
        s.onload = resolve;
        s.onerror = reject;
        document.head.appendChild(s);
      });

      if (!window.google?.accounts?.oauth2) {
        throw new Error('Không thể khởi tạo Google Identity Services.');
      }

      const tokenClient = window.google.accounts.oauth2.initTokenClient({
        client_id: gdriveConfig.clientId.trim(),
        scope: 'https://www.googleapis.com/auth/drive.file',
        callback: (tokenResponse) => {
          if (tokenResponse.error) {
            showToast(`Lỗi xác thực Google Drive: ${tokenResponse.error}`, 'error');
            return;
          }
          setGdriveConfig((prev) => ({
            ...prev,
            accessToken: tokenResponse.access_token,
            connectedEmail: 'Đã kết nối Google Drive'
          }));
          showToast('Kết nối thành công tới Google Drive của bạn!', 'success');
        }
      });

      tokenClient.requestAccessToken({ prompt: 'consent' });
    } catch (err) {
      showToast(`Lỗi kết nối Google Drive: ${err.message}`, 'error');
    }
  };

  const buildRenderedDocxBlob = (docType) => {
    if (docType === 'audit_appendix') {
      const auditBuf = buildValidDocxBlob(window.PizZip, 'audit_appendix', {
        formData,
        auditResults,
        notes,
        auditScore
      });
      return new Blob([auditBuf], {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      });
    }

    const sourceBuffer = docType === 'contract' ? contractBuffer : acceptanceBuffer;
    const activeBuffer = sourceBuffer || buildValidDocxBlob(window.PizZip, docType);
    const zip = new window.PizZip(activeBuffer);
    const doc = new window.docxtemplater(zip, { paragraphLoop: true, linebreaks: true });

    doc.render({
      ...formData,
      ...formData.custom_fields,
      ngay_ky: formatDateVN(formData.ngay_ky),
      ngay_nghiem_thu: formatDateVN(formData.ngay_nghiem_thu),
      ngay_bao_gia: formatDateVN(formData.ngay_bao_gia),
      gia_tri_truoc_thue: formatVND(formData.gia_tri_truoc_thue),
      tien_thue_vat: formatVND(formData.tien_thue_vat),
      gia_tri_hd: formatVND(formData.gia_tri_hd),
      bang_hang_hoa: formData.bang_hang_hoa.map((item, idx) => ({
        stt: idx + 1,
        ten_hang: item.ten_hang,
        dvt: item.dvt,
        so_luong: item.so_luong,
        don_gia: item.don_gia,
        thanh_tien: item.thanh_tien,
        don_gia_fmt: formatVND(item.don_gia),
        thanh_tien_fmt: formatVND(item.thanh_tien)
      }))
    });

    return doc.getZip().generate({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
  };

  // ============================================================================
  // XỬ LÝ CHỌN LOẠI MẪU HỢP ĐỒNG, UPLOAD MẪU .DOCX & FIX CỐ ĐỊNH CHO CÔNG TY
  // ============================================================================
  const arrayBufferToBase64 = (buffer) => {
    let binary = '';
    const bytes = new Uint8Array(buffer);
    for (let i = 0; i < bytes.byteLength; i++) {
      binary += String.fromCharCode(bytes[i]);
    }
    return window.btoa(binary);
  };

  const base64ToArrayBuffer = (base64) => {
    const binaryString = window.atob(base64);
    const len = binaryString.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binaryString.charCodeAt(i);
    }
    return bytes.buffer;
  };

  const handleSelectCompanyTemplate = (tplId) => {
    setSelectedTemplateId(tplId);
    const found = templateLibrary.find((t) => t.id === tplId);
    if (!found || !window.PizZip) return;

    const cBuf = found.contractBase64
      ? base64ToArrayBuffer(found.contractBase64)
      : buildValidDocxBlob(window.PizZip, 'contract');
    const aBuf = found.acceptanceBase64
      ? base64ToArrayBuffer(found.acceptanceBase64)
      : buildValidDocxBlob(window.PizZip, 'acceptance');

    setContractBuffer(cBuf);
    setAcceptanceBuffer(aBuf);
    setContractTemplateName(found.contractFileName || '');
    setAcceptanceTemplateName(found.acceptanceFileName || '');

    const p1 = extractPlaceholdersFromDocxBuffer(window.PizZip, cBuf);
    const p2 = extractPlaceholdersFromDocxBuffer(window.PizZip, aBuf);
    const merged = Array.from(new Set([...p1, ...p2]));
    setDetectedPlaceholders(merged);
    const extraKeys = merged.filter((k) => !STANDARD_FIELDS.has(k) && !k.startsWith('#') && !k.startsWith('/'));
    setCustomPlaceholderKeys(extraKeys);

    showToast(`Đã chọn bộ mẫu "${found.name}"`, 'success');
  };

  const handleCreateTemplateCategory = async () => {
    const cleanName = newTemplateCategoryName.trim();
    if (!cleanName) {
      showToast('Vui lòng nhập tên loại hợp đồng mới của công ty!', 'error');
      return;
    }
    const newId = `tpl-${Date.now()}`;
    const newTpl = {
      id: newId,
      name: cleanName,
      description: newTemplateDescription.trim() || 'Bộ mẫu Hợp đồng & Nghiệm thu do công ty tự tạo',
      contractFileName: '',
      acceptanceFileName: '',
      isFixed: false,
      createdAtMs: Date.now(),
      updatedAt: new Date().toLocaleDateString('vi-VN'),
      contractBase64: null,
      acceptanceBase64: null
    };
    setTemplateLibrary((prev) => [...prev, newTpl]);
    setSelectedTemplateId(newId);
    setContractBuffer(null);
    setAcceptanceBuffer(null);
    setContractTemplateName('');
    setAcceptanceTemplateName('');
    setNewTemplateCategoryName('');
    setNewTemplateDescription('');
    setShowAddTemplateInput(false);

    if (user && db) {
      try {
        const tplRef = doc(db, 'artifacts', appId, 'public', 'data', 'company_templates', newId);
        await setDoc(tplRef, newTpl, { merge: true });
      } catch (err) {
        console.error('Lỗi lưu danh mục mẫu:', err);
      }
    }

    showToast(`Đã tạo loại "${cleanName}". Bây giờ hãy upload 2 file .docx của công ty và nhấn "Fix cố định mẫu"!`, 'success');
  };

  const handleDeleteTemplateCategory = async (tplId) => {
    const target = templateLibrary.find((t) => t.id === tplId);
    if (!target) return;
    const remaining = templateLibrary.filter((t) => t.id !== tplId);
    setTemplateLibrary(remaining);
    if (selectedTemplateId === tplId) {
      const nextId = remaining.length > 0 ? remaining[0].id : '';
      setSelectedTemplateId(nextId);
      if (!nextId) {
        setContractBuffer(null);
        setAcceptanceBuffer(null);
        setContractTemplateName('');
        setAcceptanceTemplateName('');
        setShowAddTemplateInput(true);
      }
    }
    if (user && db) {
      try {
        const tplRef = doc(db, 'artifacts', appId, 'public', 'data', 'company_templates', tplId);
        await deleteDoc(tplRef);
      } catch (err) {
        console.error('Lỗi xóa loại mẫu:', err);
      }
    }
    showToast(`Đã xóa loại mẫu "${target.name}"`, 'success');
  };

  const handleUploadDocxTemplate = async (e, type) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (!file.name.endsWith('.docx')) {
      showToast('Vui lòng chọn đúng định dạng file Word (.docx)', 'error');
      return;
    }

    const buffer = await file.arrayBuffer();
    if (!window.PizZip) {
      showToast('Động cơ PizZip đang khởi tạo, vui lòng thử lại sau giây lát.', 'error');
      return;
    }

    const extracted = extractPlaceholdersFromDocxBuffer(window.PizZip, buffer);
    const base64Str = arrayBufferToBase64(buffer);

    if (type === 'contract') {
      setContractBuffer(buffer);
      setContractTemplateName(file.name);
      if (selectedTemplateId) {
        setTemplateLibrary((prev) =>
          prev.map((t) =>
            t.id === selectedTemplateId
              ? { ...t, contractFileName: file.name, contractBase64: base64Str, isFixed: false }
              : t
          )
        );
      }
    } else {
      setAcceptanceBuffer(buffer);
      setAcceptanceTemplateName(file.name);
      if (selectedTemplateId) {
        setTemplateLibrary((prev) =>
          prev.map((t) =>
            t.id === selectedTemplateId
              ? { ...t, acceptanceFileName: file.name, acceptanceBase64: base64Str, isFixed: false }
              : t
          )
        );
      }
    }

    setDetectedPlaceholders((prev) => {
      const merged = Array.from(new Set([...prev, ...extracted]));
      const extraKeys = merged.filter(
        (k) => !STANDARD_FIELDS.has(k) && !k.startsWith('#') && !k.startsWith('/')
      );
      setCustomPlaceholderKeys(extraKeys);
      return merged;
    });

    showToast(`Đã nạp mẫu "${file.name}" (${extracted.length} biến động). Nhấn "Fix cố định mẫu" để lưu dùng chung!`, 'success');
  };

  const handleFixCurrentTemplateToLibrary = async () => {
    if (!selectedTemplateId) {
      showToast('Vui lòng tạo hoặc chọn một loại Hợp đồng trước khi Fix cố định!', 'error');
      return;
    }
    const currentTpl = templateLibrary.find((t) => t.id === selectedTemplateId);
    if (!currentTpl) return;

    if (!contractTemplateName && !acceptanceTemplateName) {
      showToast('Vui lòng upload ít nhất 1 file .docx (Hợp đồng hoặc Biên bản nghiệm thu) trước khi Fix!', 'error');
      return;
    }

    const nowDate = new Date().toLocaleDateString('vi-VN');
    const updatedItem = {
      ...currentTpl,
      contractFileName: contractTemplateName,
      acceptanceFileName: acceptanceTemplateName,
      contractBase64: contractBuffer ? arrayBufferToBase64(contractBuffer) : currentTpl.contractBase64,
      acceptanceBase64: acceptanceBuffer ? arrayBufferToBase64(acceptanceBuffer) : currentTpl.acceptanceBase64,
      isFixed: true,
      updatedAt: nowDate
    };

    setTemplateLibrary((prev) => prev.map((t) => (t.id === selectedTemplateId ? updatedItem : t)));

    if (user && db) {
      try {
        const totalSize = (updatedItem.contractBase64?.length || 0) + (updatedItem.acceptanceBase64?.length || 0);
        if (totalSize > 850000) {
          showToast('File .docx mẫu hơi lớn (>600KB), đã cố định trong phiên làm việc hiện tại!', 'warning');
          return;
        }
        const tplRef = doc(db, 'artifacts', appId, 'public', 'data', 'company_templates', selectedTemplateId);
        await setDoc(tplRef, updatedItem, { merge: true });
        showToast(`Đã Fix cố định bộ mẫu "${updatedItem.name}" lên hệ thống dùng chung cho toàn công ty!`, 'success');
      } catch (err) {
        console.error('Lỗi lưu mẫu cố định:', err);
        showToast(`Đã cố định mẫu trong phiên hiện tại (${err.message})`, 'warning');
      }
    } else {
      showToast(`Đã Fix cố định bộ mẫu "${updatedItem.name}"!`, 'success');
    }
  };

  const ensureGoogleDriveFolder = async (accessToken, folderName) => {
    const q = encodeURIComponent(`name='${folderName}' and mimeType='application/vnd.google-apps.folder' and trashed=false`);
    const searchRes = await fetch(`https://www.googleapis.com/drive/v3/files?q=${q}&fields=files(id,name)`, {
      headers: { Authorization: `Bearer ${accessToken}` }
    });
    const searchData = await searchRes.json();
    if (searchData.files && searchData.files.length > 0) {
      return searchData.files[0].id;
    }

    const createRes = await fetch('https://www.googleapis.com/drive/v3/files', {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({
        name: folderName,
        mimeType: 'application/vnd.google-apps.folder'
      })
    });
    const folderData = await createRes.json();
    if (!folderData.id) {
      throw new Error(folderData.error?.message || 'Không thể tạo thư mục trên Google Drive.');
    }
    return folderData.id;
  };

  const uploadSingleFileToDrive = async (accessToken, folderId, fileName, blob) => {
    const metadata = {
      name: fileName,
      parents: [folderId]
    };
    const form = new FormData();
    form.append('metadata', new Blob([JSON.stringify(metadata)], { type: 'application/json' }));
    form.append('file', blob);

    const res = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,webViewLink', {
      method: 'POST',
      headers: { Authorization: `Bearer ${accessToken}` },
      body: form
    });
    const data = await res.json();
    if (!data.id) {
      throw new Error(data.error?.message || `Lỗi tải file ${fileName} lên Google Drive`);
    }
    return data;
  };

  const handlePushAllDocsToGoogleDrive = async () => {
    if (!gdriveConfig.accessToken) {
      showToast('Vui lòng kết nối tài khoản Google Drive trước khi đẩy hồ sơ!', 'warning');
      return;
    }

    setIsUploadingDrive(true);
    try {
      const targetFolderName = gdriveConfig.folderName.trim() || 'BPM_HopDong_NghiemThu_2026';
      const folderId = await ensureGoogleDriveFolder(gdriveConfig.accessToken, targetFolderName);
      setGdriveConfig((prev) => ({ ...prev, folderId }));

      const safeCode = formData.so_hop_dong.replace(/[^a-zA-Z0-9-_]/g, '_');
      const contractBlob = buildRenderedDocxBlob('contract');
      const acceptanceBlob = buildRenderedDocxBlob('acceptance');
      const auditBlob = buildRenderedDocxBlob('audit_appendix');

      await uploadSingleFileToDrive(gdriveConfig.accessToken, folderId, `1_Hop_Dong_Kinh_Te_${safeCode}.docx`, contractBlob);
      await uploadSingleFileToDrive(gdriveConfig.accessToken, folderId, `2_Bien_Ban_Nghiem_Thu_${safeCode}.docx`, acceptanceBlob);
      await uploadSingleFileToDrive(gdriveConfig.accessToken, folderId, `3_Phu_Luc_Kiem_Toan_Audit_${safeCode}.docx`, auditBlob);

      showToast(`Đã tạo thư mục "${targetFolderName}" & lưu trọn bộ 3 file .docx lên Google Drive!`, 'success');
    } catch (err) {
      console.error('Lỗi đẩy Google Drive:', err);
      showToast(`Lỗi Google Drive: ${err.message}`, 'error');
    } finally {
      setIsUploadingDrive(false);
    }
  };

  useEffect(() => {
    const loadScript = (src) =>
      new Promise((resolve, reject) => {
        const existing = document.querySelector(`script[src="${src}"]`);
        if (existing) {
          resolve();
          return;
        }
        const script = document.createElement('script');
        script.src = src;
        script.async = true;
        script.onload = resolve;
        script.onerror = reject;
        document.head.appendChild(script);
      });

    async function initDocxEngine() {
      try {
        await loadScript('https://cdn.jsdelivr.net/npm/pizzip@3.1.7/dist/pizzip.min.js');
        await loadScript('https://cdn.jsdelivr.net/npm/docxtemplater@3.50.0/build/docxtemplater.js');
        if (window.PizZip && window.docxtemplater) {
          const defaultContractBuf = buildValidDocxBlob(window.PizZip, 'contract');
          const defaultAcceptanceBuf = buildValidDocxBlob(window.PizZip, 'acceptance');
          setContractBuffer(defaultContractBuf);
          setAcceptanceBuffer(defaultAcceptanceBuf);

          const placeholdersContract = extractPlaceholdersFromDocxBuffer(window.PizZip, defaultContractBuf);
          const placeholdersAccept = extractPlaceholdersFromDocxBuffer(window.PizZip, defaultAcceptanceBuf);
          const merged = Array.from(new Set([...placeholdersContract, ...placeholdersAccept]));
          setDetectedPlaceholders(merged);
          setDocxReady(true);
        }
      } catch (e) {
        console.error(e);
        setLibError('Không thể tải thư viện xử lý .docx từ CDN. Vẫn có thể xem trước và in PDF bình thường.');
      }
    }
    initDocxEngine();
  }, []);

  // ============================================================================
  // XỬ LÝ TẢI BỘ MẪU CHUẨN DEMO
  // ============================================================================
  const downloadSampleDocxTemplate = (type) => {
    if (!window.PizZip) return;
    const buf = buildValidDocxBlob(window.PizZip, type);
    const blob = new Blob([buf], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download =
      type === 'contract'
        ? 'Mau_Hop_Dong_Chuan_BPM.docx'
        : 'Mau_Bien_Ban_Nghiem_Thu_Chuan_BPM.docx';
    a.click();
    URL.revokeObjectURL(url);
    showToast('Đã tải file .docx mẫu chuẩn! Bạn có thể sửa thêm biến {tuy_chinh} trong Word rồi upload lại.', 'success');
  };

  // ============================================================================
  // XỬ LÝ CẬP NHẬT DỮ LIỆU FORM & TỰ ĐỘNG ĐỒNG BỘ TOÁN HỌC
  // ============================================================================
  const recalculateFinancials = (items, vatPercent, keepManualTotal = false) => {
    const subtotal = items.reduce((sum, item) => sum + Number(item.thanh_tien || 0), 0);
    const vatAmount = Math.round((subtotal * Number(vatPercent || 0)) / 100);
    const grandTotal = subtotal + vatAmount;
    return {
      gia_tri_truoc_thue: subtotal,
      tien_thue_vat: vatAmount,
      gia_tri_hd: grandTotal,
      so_tien_bang_chu: keepManualTotal ? formData.so_tien_bang_chu : numberToVietnameseWords(grandTotal)
    };
  };

  const updateField = (key, value) => {
    setFormData((prev) => {
      const next = { ...prev, [key]: value };
      if (key === 'thue_vat_phan_tram' && autoCalcTotals) {
        const calc = recalculateFinancials(prev.bang_hang_hoa, value);
        return { ...next, ...calc };
      }
      return next;
    });
  };

  const updateLineItem = (index, field, rawVal) => {
    setFormData((prev) => {
      const updatedItems = prev.bang_hang_hoa.map((item, idx) => {
        if (idx !== index) return item;
        const nextItem = { ...item };
        if (field === 'so_luong' || field === 'don_gia' || field === 'thanh_tien') {
          const numeric = Number(String(rawVal).replace(/[^0-9.-]/g, '')) || 0;
          nextItem[field] = numeric;
          if ((field === 'so_luong' || field === 'don_gia') && autoCalcTotals) {
            nextItem.thanh_tien = Math.round(Number(nextItem.so_luong) * Number(nextItem.don_gia));
          }
        } else {
          nextItem[field] = rawVal;
        }
        return nextItem;
      });

      if (autoCalcTotals) {
        const calc = recalculateFinancials(updatedItems, prev.thue_vat_phan_tram);
        return { ...prev, bang_hang_hoa: updatedItems, ...calc };
      }
      return { ...prev, bang_hang_hoa: updatedItems };
    });
  };

  const addLineItem = () => {
    setFormData((prev) => {
      const updatedItems = [
        ...prev.bang_hang_hoa,
        {
          id: `item-${Date.now()}`,
          ten_hang: 'Hạng mục thiết bị / dịch vụ bổ sung',
          dvt: 'Bộ',
          so_luong: 1,
          don_gia: 0,
          thanh_tien: 0
        }
      ];
      return { ...prev, bang_hang_hoa: updatedItems };
    });
  };

  const removeLineItem = (index) => {
    setFormData((prev) => {
      if (prev.bang_hang_hoa.length <= 1) return prev;
      const updatedItems = prev.bang_hang_hoa.filter((_, idx) => idx !== index);
      if (autoCalcTotals) {
        const calc = recalculateFinancials(updatedItems, prev.thue_vat_phan_tram);
        return { ...prev, bang_hang_hoa: updatedItems, ...calc };
      }
      return { ...prev, bang_hang_hoa: updatedItems };
    });
  };

  // ============================================================================
  // TÍCH HỢP GEMINI API ĐỌC CHỨNG TỪ GỐC (AI OCR & STRUCTURED JSON EXTRACTION)
  // ============================================================================
  const applyExtractedQuotationToForm = (extracted, autoFixLineMath = false) => {
    setBaselineQuotation(extracted);

    const mappedItems = (extracted.danh_sach_hang_hoa || []).map((it, idx) => {
      const sl = Number(it.so_luong) || 0;
      const dg = Number(it.don_gia) || 0;
      const tt = autoFixLineMath ? Math.round(sl * dg) : (Number(it.thanh_tien) || Math.round(sl * dg));
      return {
        id: `ocr-${Date.now()}-${idx}`,
        ten_hang: it.ten_hang || '',
        dvt: it.dvt || 'Bộ',
        so_luong: sl,
        don_gia: dg,
        thanh_tien: tt
      };
    });

    const vatPct = Number(extracted.thue_vat_phan_tram ?? 8);
    const subtotal = autoFixLineMath
      ? mappedItems.reduce((s, i) => s + i.thanh_tien, 0)
      : Number(extracted.tong_tien_truoc_thue ?? mappedItems.reduce((s, i) => s + i.thanh_tien, 0));
    const vatAmt = autoFixLineMath
      ? Math.round((subtotal * vatPct) / 100)
      : Number(extracted.tien_thue_vat ?? Math.round((subtotal * vatPct) / 100));
    const totalAfterTax = autoFixLineMath
      ? subtotal + vatAmt
      : Number(extracted.tong_tien_sau_thue ?? subtotal + vatAmt);

    setFormData((prev) => ({
      ...prev,
      ten_cong_ty: extracted.ten_nha_cung_cap || prev.ten_cong_ty,
      ma_so_thue: extracted.ma_so_thue || prev.ma_so_thue,
      dia_chi_ncc: extracted.dia_chi_ncc || prev.dia_chi_ncc,
      so_bao_gia: extracted.so_bao_gia || prev.so_bao_gia,
      ngay_bao_gia: extracted.ngay_bao_gia || prev.ngay_bao_gia,
      bang_hang_hoa: mappedItems.length > 0 ? mappedItems : prev.bang_hang_hoa,
      gia_tri_truoc_thue: subtotal,
      thue_vat_phan_tram: vatPct,
      tien_thue_vat: vatAmt,
      gia_tri_hd: totalAfterTax,
      so_tien_bang_chu: numberToVietnameseWords(totalAfterTax)
    }));

    setRecentlyFilledKeys(
      new Set([
        'ten_cong_ty', 'ma_so_thue', 'dia_chi_ncc', 'so_bao_gia',
        'ngay_bao_gia', 'bang_hang_hoa', 'gia_tri_truoc_thue',
        'thue_vat_phan_tram', 'tien_thue_vat', 'gia_tri_hd', 'so_tien_bang_chu'
      ])
    );
    setHighlightAutoFilled(true);
  };

  const callGeminiWithBackoff = async (payload, modelToUse) => {
    const apiKey = customApiKey.trim() || '';
    const modelsFallback = [modelToUse, 'gemini-3-flash-preview', 'gemini-2.5-flash'];
    const uniqueModels = Array.from(new Set(modelsFallback));

    let lastErr = null;
    for (const modelName of uniqueModels) {
      const apiUrl = `https://generativelanguage.googleapis.com/v1beta/models/${modelName}:generateContent?key=${apiKey}`;
      let delay = 1000;
      for (let attempt = 0; attempt < 3; attempt++) {
        try {
          const response = await fetch(apiUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
          });
          if (response.ok) {
            return await response.json();
          }
          if (response.status === 429 || response.status >= 500) {
            await new Promise((r) => setTimeout(r, delay));
            delay *= 2;
            continue;
          }
          const errBody = await response.json().catch(() => ({}));
          lastErr = new Error(errBody?.error?.message || `HTTP ${response.status}`);
          break;
        } catch (err) {
          lastErr = err;
          await new Promise((r) => setTimeout(r, delay));
          delay *= 2;
        }
      }
    }
    throw lastErr || new Error('Không thể kết nối tới Gemini API.');
  };

  const handleQuotationFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const validTypes = ['image/jpeg', 'image/png', 'image/webp', 'application/pdf'];
    if (!validTypes.includes(file.type)) {
      showToast('Chỉ hỗ trợ ảnh chụp (.jpg, .png, .webp) hoặc file scan .pdf nhiều trang!', 'error');
      return;
    }

    const reader = new FileReader();
    reader.onload = async () => {
      const dataUrl = reader.result;
      const base64Data = dataUrl.split(',')[1];
      const previewUrl = URL.createObjectURL(file);

      setQuotationFilePreview({
        type: file.type === 'application/pdf' ? 'pdf' : 'image',
        name: file.name,
        url: previewUrl,
        mimeType: file.type,
        base64: base64Data
      });

      setOcrState({
        loading: true,
        step: 1,
        message: 'Bước 1/3: Đang số hóa chứng từ gốc & chuẩn bị luồng thị giác máy tính...',
        error: ''
      });

      try {
        await new Promise((r) => setTimeout(r, 550));
        setOcrState({
          loading: true,
          step: 2,
          message: 'Bước 2/3: Gemini AI đang đọc bảng giá, nhận diện pháp nhân & bóc tách JSON chuẩn hóa...',
          error: ''
        });

        const quotationSchema = {
          type: 'OBJECT',
          properties: {
            ten_nha_cung_cap: { type: 'STRING', description: 'Tên đầy đủ của công ty / nhà cung cấp phát hành báo giá' },
            ma_so_thue: { type: 'STRING', description: 'Mã số thuế của nhà cung cấp (10 hoặc 13 ký tự nếu có)' },
            dia_chi_ncc: { type: 'STRING', description: 'Địa chỉ trụ sở của nhà cung cấp' },
            so_bao_gia: { type: 'STRING', description: 'Số hiệu báo giá hoặc mã chứng từ' },
            ngay_bao_gia: { type: 'STRING', description: 'Ngày báo giá định dạng YYYY-MM-DD' },
            danh_sach_hang_hoa: {
              type: 'ARRAY',
              items: {
                type: 'OBJECT',
                properties: {
                  ten_hang: { type: 'STRING' },
                  dvt: { type: 'STRING' },
                  so_luong: { type: 'NUMBER' },
                  don_gia: { type: 'NUMBER' },
                  thanh_tien: { type: 'NUMBER' }
                },
                required: ['ten_hang', 'dvt', 'so_luong', 'don_gia', 'thanh_tien']
              }
            },
            tong_tien_truoc_thue: { type: 'NUMBER' },
            thue_vat_phan_tram: { type: 'NUMBER' },
            tien_thue_vat: { type: 'NUMBER' },
            tong_tien_sau_thue: { type: 'NUMBER' }
          },
          required: [
            'ten_nha_cung_cap', 'ma_so_thue', 'so_bao_gia', 'ngay_bao_gia',
            'danh_sach_hang_hoa', 'tong_tien_truoc_thue', 'thue_vat_phan_tram',
            'tien_thue_vat', 'tong_tien_sau_thue'
          ]
        };

        const promptText = `Bạn là chuyên gia kiểm toán chứng từ kế toán Việt Nam. Hãy đọc kỹ chứng từ Báo giá / Đề xuất mua hàng đính kèm (ảnh chụp hoặc PDF nhiều trang) và trích xuất chính xác 100% các con số thực tế in trên chứng từ sang JSON theo đúng Schema.
Lưu ý quan trọng:
- Giữ nguyên con số thực tế in trên báo giá (kể cả khi người lập báo giá cộng nhầm thành tiền hoặc tổng tiền, hãy bóc tách đúng con số ghi trên giấy để hệ thống kiểm toán phát hiện lỗi).
- Chuyển ngày báo giá về chuẩn YYYY-MM-DD (nếu thiếu năm thì mặc định 2026).
- Loại bỏ dấu chấm/phẩy phân cách hàng nghìn trong các trường NUMBER.`;

        const payload = {
          contents: [
            {
              role: 'user',
              parts: [
                { text: promptText },
                {
                  inlineData: {
                    mimeType: file.type,
                    data: base64Data
                  }
                }
              ]
            }
          ],
          generationConfig: {
            responseMimeType: 'application/json',
            responseSchema: quotationSchema
          }
        };

        const result = await callGeminiWithBackoff(payload, selectedModel);
        const jsonText = result?.candidates?.[0]?.content?.parts?.[0]?.text;
        if (!jsonText) {
          throw new Error('AI không trả về dữ liệu văn bản hợp lệ từ chứng từ này.');
        }

        const parsedData = JSON.parse(jsonText);

        setOcrState({
          loading: true,
          step: 3,
          message: 'Bước 3/3: Đang đồng bộ sang Hợp đồng, Biên bản nghiệm thu & chạy Đối chiếu chéo...',
          error: ''
        });
        await new Promise((r) => setTimeout(r, 600));

        applyExtractedQuotationToForm(parsedData, false);
        setOcrState({ loading: false, step: 0, message: '', error: '' });
        setPreviewMode('split');
        showToast('AI OCR đã bóc tách thành công Báo giá và tự động điền vào Hợp đồng & Biên bản nghiệm thu!', 'success');
      } catch (err) {
        console.error(err);
        setOcrState({
          loading: false,
          step: 0,
          message: '',
          error: `Lỗi gọi Gemini OCR: ${err.message}. Bạn có thể kiểm tra GEMINI_API_KEY trong mục Cài đặt API hoặc thử nút Báo giá mẫu.`
        });
        showToast(`Không thể trích xuất AI: ${err.message}`, 'error');
      }
    };
    reader.readAsDataURL(file);
  };

  const triggerSimulatedScenario = async (scenarioType) => {
    setOcrState({
      loading: true,
      step: 1,
      message: 'Bước 1/3: Đang nạp chứng từ Báo giá scan mẫu độ phân giải cao...',
      error: ''
    });
    await new Promise((r) => setTimeout(r, 450));
    setOcrState({
      loading: true,
      step: 2,
      message: 'Bước 2/3: AI đang bóc tách bảng hàng hóa JSON & lưu Baseline Quotation...',
      error: ''
    });
    await new Promise((r) => setTimeout(r, 550));
    setOcrState({
      loading: true,
      step: 3,
      message: 'Bước 3/3: Đang tính lại toán học từng dòng và đối chiếu chéo số liệu...',
      error: ''
    });
    await new Promise((r) => setTimeout(r, 450));

    if (scenarioType === 'error_demo') {
      setQuotationFilePreview({
        type: 'virtual_demo',
        name: 'Scan_BaoGia_SaoViet_BG1108_CoLoiCongNham.pdf',
        url: null,
        mimeType: 'application/pdf',
        base64: null
      });
      applyExtractedQuotationToForm(DEMO_QUOTATION_WITH_ERROR, true);
      showToast('Đã nạp Báo giá mẫu (Có lỗi cộng nhầm 500.000đ ở dòng #2) để kiểm thử Động cơ Audit!', 'warning');
    } else {
      setQuotationFilePreview({
        type: 'virtual_demo',
        name: 'Scan_BaoGia_BachKhoaAChau_Chuan100.pdf',
        url: null,
        mimeType: 'application/pdf',
        base64: null
      });
      applyExtractedQuotationToForm(CLEAN_DEMO_QUOTATION, false);
      showToast('Đã nạp Báo giá mẫu chuẩn khớp 100% số liệu!', 'success');
    }

    setOcrState({ loading: false, step: 0, message: '', error: '' });
  };

  // ============================================================================
  // ĐỘNG CƠ KIỂM TRA NỘI TẠI & ĐỐI CHIẾU CHÉO (VALIDATION & CROSS-CHECK ENGINE)
  // ============================================================================
  const { auditResults, fieldErrorMap, auditScore, summaryCounts } = useMemo(() => {
    const results = [];
    const errMap = {};

    const markError = (key, severity, msg) => {
      if (!errMap[key]) {
        errMap[key] = { severity, messages: [msg] };
      } else {
        if (severity === 'error') errMap[key].severity = 'error';
        errMap[key].messages.push(msg);
      }
    };

    const mstRegex = /^(\d{10}|\d{10}-\d{3})$/;
    const mstClean = String(formData.ma_so_thue || '').trim();
    if (!mstRegex.test(mstClean)) {
      const msg = `Mã số thuế "${mstClean || '(Trống)'}" sai chuẩn Tổng cục Thuế (phải gồm 10 số hoặc 13 số dạng XXXXXXXXXX-XXX).`;
      results.push({
        id: 'val-mst',
        category: 'Nội tại',
        severity: 'error',
        fieldKey: 'ma_so_thue',
        title: 'Sai định dạng Mã số thuế NCC',
        message: msg
      });
      markError('ma_so_thue', 'error', msg);
    } else {
      results.push({
        id: 'val-mst-ok',
        category: 'Nội tại',
        severity: 'pass',
        fieldKey: 'ma_so_thue',
        title: 'Định dạng Mã số thuế hợp lệ',
        message: `MST ${mstClean} đúng cấu trúc chuẩn doanh nghiệp Việt Nam.`
      });
    }

    const dBaoGia = formData.ngay_bao_gia ? new Date(formData.ngay_bao_gia) : null;
    const dKy = formData.ngay_ky ? new Date(formData.ngay_ky) : null;
    const dNghiemThu = formData.ngay_nghiem_thu ? new Date(formData.ngay_nghiem_thu) : null;

    let dateOk = true;
    if (dKy && dBaoGia && dKy < dBaoGia) {
      dateOk = false;
      const msg = `Ngày ký Hợp đồng (${formatDateVN(formData.ngay_ky)}) đang sớm hơn Ngày Báo giá (${formatDateVN(formData.ngay_bao_gia)}).`;
      results.push({
        id: 'val-date-1',
        category: 'Nội tại',
        severity: 'error',
        fieldKey: 'ngay_ky',
        title: 'Mâu thuẫn trình tự Ngày ký < Ngày báo giá',
        message: msg
      });
      markError('ngay_ky', 'error', msg);
    }
    if (dNghiemThu && dKy && dNghiemThu < dKy) {
      dateOk = false;
      const msg = `Ngày Nghiệm thu (${formatDateVN(formData.ngay_nghiem_thu)}) không được phép nhỏ hơn Ngày ký Hợp đồng (${formatDateVN(formData.ngay_ky)}).`;
      results.push({
        id: 'val-date-2',
        category: 'Nội tại',
        severity: 'error',
        fieldKey: 'ngay_nghiem_thu',
        title: 'Vi phạm logic Ngày nghiệm thu < Ngày ký HĐ',
        message: msg
      });
      markError('ngay_nghiem_thu', 'error', msg);
    }
    if (dateOk) {
      results.push({
        id: 'val-date-ok',
        category: 'Nội tại',
        severity: 'pass',
        fieldKey: 'ngay_ky',
        title: 'Logic chuỗi thời gian chứng từ hợp lệ',
        message: `Báo giá (${formatDateVN(formData.ngay_bao_gia)}) → Ký HĐ (${formatDateVN(formData.ngay_ky)}) → Nghiệm thu (${formatDateVN(formData.ngay_nghiem_thu)}).`
      });
    }

    const expectedWords = numberToVietnameseWords(formData.gia_tri_hd);
    const normExpected = normalizeWords(expectedWords);
    const normActual = normalizeWords(formData.so_tien_bang_chu);
    if (normExpected !== normActual) {
      const msg = `Chữ hiện tại không khớp với số ${formatVND(formData.gia_tri_hd)} VNĐ. Chuẩn kế toán phải là: "${expectedWords}".`;
      results.push({
        id: 'val-words',
        category: 'Nội tại',
        severity: 'error',
        fieldKey: 'so_tien_bang_chu',
        title: 'Lệch Số tiền bằng số và Số tiền bằng chữ',
        message: msg
      });
      markError('so_tien_bang_chu', 'error', msg);
    } else {
      results.push({
        id: 'val-words-ok',
        category: 'Nội tại',
        severity: 'pass',
        fieldKey: 'so_tien_bang_chu',
        title: 'Khớp 100% số tiền bằng số & bằng chữ',
        message: `"${formData.so_tien_bang_chu}"`
      });
    }

    let formMathOk = true;
    let calcFormSubtotal = 0;
    formData.bang_hang_hoa.forEach((item, idx) => {
      const expectedLineTotal = Math.round(Number(item.so_luong || 0) * Number(item.don_gia || 0));
      calcFormSubtotal += Number(item.thanh_tien || 0);
      if (expectedLineTotal !== Number(item.thanh_tien || 0)) {
        formMathOk = false;
        const msg = `Trên Hợp đồng dòng #${idx + 1}: ${item.so_luong} x ${formatVND(item.don_gia)} = ${formatVND(expectedLineTotal)}đ nhưng đang ghi ${formatVND(item.thanh_tien)}đ.`;
        results.push({
          id: `val-form-line-${idx}`,
          category: 'Toán học HĐ',
          severity: 'error',
          fieldKey: `bang_hang_hoa_${idx}`,
          title: `Sai phép nhân dòng hàng #${idx + 1} trên Hợp đồng`,
          message: msg
        });
        markError(`bang_hang_hoa_${idx}`, 'error', msg);
      }
    });

    const expectedVat = Math.round((calcFormSubtotal * Number(formData.thue_vat_phan_tram || 0)) / 100);
    const expectedGrandTotal = calcFormSubtotal + expectedVat;

    if (calcFormSubtotal !== Number(formData.gia_tri_truoc_thue)) {
      formMathOk = false;
      const msg = `Tổng cộng các dòng hàng (${formatVND(calcFormSubtotal)}đ) khác Giá trị trước thuế đang nhập (${formatVND(formData.gia_tri_truoc_thue)}đ).`;
      results.push({
        id: 'val-form-sub',
        category: 'Toán học HĐ',
        severity: 'error',
        fieldKey: 'gia_tri_truoc_thue',
        title: 'Sai tổng cộng trước thuế trên Hợp đồng',
        message: msg
      });
      markError('gia_tri_truoc_thue', 'error', msg);
    }

    if (Math.abs(expectedVat - Number(formData.tien_thue_vat)) > 1 || Number(formData.gia_tri_truoc_thue) + Number(formData.tien_thue_vat) !== Number(formData.gia_tri_hd)) {
      formMathOk = false;
      const msg = `Tổng thanh toán trên Hợp đồng (${formatVND(formData.gia_tri_hd)}đ) không khớp Trước thuế + VAT ${formData.thue_vat_phan_tram}% (${formatVND(expectedGrandTotal)}đ).`;
      results.push({
        id: 'val-form-grand',
        category: 'Toán học HĐ',
        severity: 'error',
        fieldKey: 'gia_tri_hd',
        title: 'Sai phép cộng VAT / Tổng giá trị Hợp đồng',
        message: msg
      });
      markError('gia_tri_hd', 'error', msg);
    }

    if (formMathOk) {
      results.push({
        id: 'val-form-math-ok',
        category: 'Toán học HĐ',
        severity: 'pass',
        fieldKey: 'gia_tri_hd',
        title: 'Toán học nội tại trên Hợp đồng chính xác',
        message: 'Tất cả phép nhân SL x Đơn giá và thuế GTGT trên Hợp đồng đều chính xác.'
      });
    }

    if (baselineQuotation) {
      let quoteMathHasError = false;
      let quoteTrueSubtotal = 0;
      (baselineQuotation.danh_sach_hang_hoa || []).forEach((qItem, idx) => {
        const trueLine = Math.round(Number(qItem.so_luong || 0) * Number(qItem.don_gia || 0));
        quoteTrueSubtotal += trueLine;
        if (trueLine !== Number(qItem.thanh_tien || 0)) {
          quoteMathHasError = true;
          const diff = Number(qItem.thanh_tien || 0) - trueLine;
          const msg = `CẢNH BÁO BÁO GIÁ GỐC NCC CỘNG NHẦM DÒNG #${idx + 1} ("${qItem.ten_hang}"): ${qItem.so_luong} x ${formatVND(qItem.don_gia)} = ${formatVND(trueLine)}đ, nhưng Báo giá NCC in ${formatVND(qItem.thanh_tien)}đ (Lệch ${diff > 0 ? '+' : ''}${formatVND(diff)}đ).`;
          results.push({
            id: `quote-math-line-${idx}`,
            category: 'Kiểm toán Báo giá',
            severity: 'warning',
            fieldKey: `bang_hang_hoa_${idx}`,
            title: `Phát hiện Báo giá gốc NCC nhân nhầm dòng #${idx + 1}`,
            message: msg
          });
          markError(`bang_hang_hoa_${idx}`, 'warning', msg);
        }
      });

      const quoteTrueVat = Math.round((quoteTrueSubtotal * Number(baselineQuotation.thue_vat_phan_tram || 0)) / 100);
      const quoteTrueTotal = quoteTrueSubtotal + quoteTrueVat;
      if (!quoteMathHasError && Math.abs(quoteTrueTotal - Number(baselineQuotation.tong_tien_sau_thue || 0)) > 1) {
        const msg = `Báo giá gốc của NCC ghi Tổng sau thuế ${formatVND(baselineQuotation.tong_tien_sau_thue)}đ nhưng cộng toán học thực tế phải là ${formatVND(quoteTrueTotal)}đ.`;
        results.push({
          id: 'quote-math-total',
          category: 'Kiểm toán Báo giá',
          severity: 'warning',
          fieldKey: 'gia_tri_hd',
          title: 'Báo giá gốc NCC cộng tổng / làm tròn thuế sai',
          message: msg
        });
        markError('gia_tri_hd', 'warning', msg);
      }

      if (
        String(formData.ten_cong_ty || '').trim().toLowerCase() !==
        String(baselineQuotation.ten_nha_cung_cap || '').trim().toLowerCase()
      ) {
        const msg = `Tên NCC trên Hợp đồng ("${formData.ten_cong_ty}") KHÁC với Báo giá gốc ("${baselineQuotation.ten_nha_cung_cap}").`;
        results.push({
          id: 'cross-name',
          category: 'Đối chiếu chéo',
          severity: 'error',
          fieldKey: 'ten_cong_ty',
          title: 'Sai lệch Tên pháp nhân Nhà cung cấp',
          message: msg
        });
        markError('ten_cong_ty', 'error', msg);
      } else {
        results.push({
          id: 'cross-name-ok',
          category: 'Đối chiếu chéo',
          severity: 'pass',
          fieldKey: 'ten_cong_ty',
          title: 'Khớp Tên pháp nhân Nhà cung cấp',
          message: formData.ten_cong_ty
        });
      }

      if (String(formData.ma_so_thue || '').trim() !== String(baselineQuotation.ma_so_thue || '').trim()) {
        const msg = `MST trên Hợp đồng (${formData.ma_so_thue}) lệch với MST trên Báo giá gốc (${baselineQuotation.ma_so_thue}).`;
        results.push({
          id: 'cross-mst',
          category: 'Đối chiếu chéo',
          severity: 'error',
          fieldKey: 'ma_so_thue',
          title: 'Lệch Mã số thuế so với Báo giá',
          message: msg
        });
        markError('ma_so_thue', 'error', msg);
      }

      if (String(formData.so_bao_gia || '').trim() !== String(baselineQuotation.so_bao_gia || '').trim()) {
        const msg = `Số báo giá căn cứ (${formData.so_bao_gia}) khác chứng từ gốc (${baselineQuotation.so_bao_gia}).`;
        results.push({
          id: 'cross-quoteno',
          category: 'Đối chiếu chéo',
          severity: 'warning',
          fieldKey: 'so_bao_gia',
          title: 'Khác số hiệu Báo giá tham chiếu',
          message: msg
        });
        markError('so_bao_gia', 'warning', msg);
      }

      const qItems = baselineQuotation.danh_sach_hang_hoa || [];
      if (formData.bang_hang_hoa.length !== qItems.length) {
        const msg = `Hợp đồng có ${formData.bang_hang_hoa.length} dòng hàng trong khi Báo giá gốc có ${qItems.length} dòng hàng.`;
        results.push({
          id: 'cross-line-count',
          category: 'Đối chiếu chéo',
          severity: 'warning',
          fieldKey: 'bang_hang_hoa_0',
          title: 'Chênh lệch số lượng hạng mục hàng hóa',
          message: msg
        });
      }

      formData.bang_hang_hoa.forEach((cItem, idx) => {
        const qItem = qItems[idx];
        if (!qItem) return;
        const diffs = [];
        if (String(cItem.ten_hang).trim() !== String(qItem.ten_hang).trim()) {
          diffs.push(`Tên hàng khác báo giá`);
        }
        if (Number(cItem.so_luong) !== Number(qItem.so_luong)) {
          diffs.push(`SL Hợp đồng (${cItem.so_luong}) ≠ Báo giá (${qItem.so_luong})`);
        }
        if (Number(cItem.don_gia) !== Number(qItem.don_gia)) {
          const d = Number(cItem.don_gia) - Number(qItem.don_gia);
          diffs.push(`Đơn giá lệch ${d > 0 ? '+' : ''}${formatVND(d)}đ (HĐ: ${formatVND(cItem.don_gia)}đ vs BG: ${formatVND(qItem.don_gia)}đ)`);
        }
        if (Number(cItem.thanh_tien) !== Number(qItem.thanh_tien)) {
          const d = Number(cItem.thanh_tien) - Number(qItem.thanh_tien);
          diffs.push(`Thành tiền lệch ${d > 0 ? '+' : ''}${formatVND(d)}đ (HĐ: ${formatVND(cItem.thanh_tien)}đ vs BG: ${formatVND(qItem.thanh_tien)}đ)`);
        }
        if (diffs.length > 0) {
          const msg = `Dòng #${idx + 1}: ${diffs.join(' | ')}.`;
          results.push({
            id: `cross-item-${idx}`,
            category: 'Đối chiếu chéo',
            severity: 'error',
            fieldKey: `bang_hang_hoa_${idx}`,
            title: `Lệch chi tiết hàng hóa dòng #${idx + 1} với Báo giá`,
            message: msg
          });
          markError(`bang_hang_hoa_${idx}`, 'error', msg);
        }
      });

      if (Number(formData.thue_vat_phan_tram) !== Number(baselineQuotation.thue_vat_phan_tram)) {
        const msg = `Thuế suất VAT trên Hợp đồng (${formData.thue_vat_phan_tram}%) khác với Báo giá gốc (${baselineQuotation.thue_vat_phan_tram}%).`;
        results.push({
          id: 'cross-vat',
          category: 'Đối chiếu chéo',
          severity: 'error',
          fieldKey: 'thue_vat_phan_tram',
          title: 'Sai lệch mức thuế suất % GTGT (VAT)',
          message: msg
        });
        markError('thue_vat_phan_tram', 'error', msg);
      }

      const totalDiff = Number(formData.gia_tri_hd) - Number(baselineQuotation.tong_tien_sau_thue);
      if (totalDiff !== 0) {
        const msg = `Tổng giá trị Hợp đồng (${formatVND(formData.gia_tri_hd)} VNĐ) đang lệch ${totalDiff > 0 ? '+' : ''}${formatVND(totalDiff)} VNĐ so với Tổng cộng trên Báo giá gốc (${formatVND(baselineQuotation.tong_tien_sau_thue)} VNĐ).`;
        results.push({
          id: 'cross-grand-total',
          category: 'Đối chiếu chéo',
          severity: 'error',
          fieldKey: 'gia_tri_hd',
          title: `Lệch Tổng thanh toán sau thuế (${totalDiff > 0 ? '+' : ''}${formatVND(totalDiff)} VNĐ)`,
          message: msg
        });
        markError('gia_tri_hd', 'error', msg);
      } else {
        results.push({
          id: 'cross-grand-ok',
          category: 'Đối chiếu chéo',
          severity: 'pass',
          fieldKey: 'gia_tri_hd',
          title: 'Khớp tuyệt đối Tổng giá trị sau thuế với Báo giá',
          message: `${formatVND(formData.gia_tri_hd)} VNĐ (Chênh lệch: 0 đồng).`
        });
      }
    }

    const errorsCount = results.filter((r) => r.severity === 'error').length;
    const warningsCount = results.filter((r) => r.severity === 'warning').length;
    const passCount = results.filter((r) => r.severity === 'pass').length;
    const rawScore = Math.max(0, 100 - errorsCount * 18 - warningsCount * 8);

    const order = { error: 0, warning: 1, pass: 2 };
    results.sort((a, b) => order[a.severity] - order[b.severity]);

    return {
      auditResults: results,
      fieldErrorMap: errMap,
      auditScore: rawScore,
      summaryCounts: { errorsCount, warningsCount, passCount }
    };
  }, [formData, baselineQuotation]);

  // ============================================================================
  // HỆ THỐNG PIN NOTES & ĐIỀU HƯỚNG NHẢY TỚI TRƯỜNG LỖI
  // ============================================================================
  const jumpToField = (fieldKey) => {
    setMobilePane('left');
    setLeftSectionOpen((p) => ({ ...p, form: true }));
    setTimeout(() => {
      const el = fieldRefs.current[fieldKey];
      if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'center' });
        el.focus?.();
      }
    }, 100);
  };

  const startPinNoteForField = (fieldKey, prefillText = '') => {
    setMobilePane('right');
    setNewNote((prev) => ({
      ...prev,
      fieldKey,
      content: prefillText || prev.content
    }));
    setTimeout(() => {
      noteInputRef.current?.focus();
    }, 120);
  };

  const handleAddPinNote = (e) => {
    e.preventDefault();
    if (!newNote.content.trim()) {
      showToast('Vui lòng nhập nội dung ghi chú kiểm duyệt!', 'error');
      return;
    }
    const labelObj = FIELD_OPTIONS_FOR_NOTES.find((f) => f.key === newNote.fieldKey);
    const created = {
      id: `note-${Date.now()}`,
      fieldKey: newNote.fieldKey,
      fieldLabel: labelObj ? labelObj.label : newNote.fieldKey,
      role: newNote.role,
      author: newNote.author.trim() || 'Chuyên viên Kiểm duyệt',
      content: newNote.content.trim(),
      resolved: false,
      timestamp: new Date().toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' }) + ' - ' + new Date().toLocaleDateString('vi-VN')
    };
    setNotes((prev) => [created, ...prev]);
    setNewNote((prev) => ({ ...prev, content: '' }));
    showToast(`Đã ghim Note vào "${created.fieldLabel}"`, 'success');
  };

  const toggleResolveNote = (id) => {
    setNotes((prev) =>
      prev.map((n) => (n.id === id ? { ...n, resolved: !n.resolved } : n))
    );
  };

  const deleteNote = (id) => {
    setNotes((prev) => prev.filter((n) => n.id !== id));
  };

  const notesByFieldCount = useMemo(() => {
    const counts = {};
    notes.forEach((n) => {
      counts[n.fieldKey] = (counts[n.fieldKey] || 0) + 1;
    });
    return counts;
  }, [notes]);

  const filteredNotes = useMemo(() => {
    return notes.filter((n) => {
      if (noteFilter === 'open' && n.resolved) return false;
      if (noteFilter === 'resolved' && !n.resolved) return false;
      if (selectedFieldFilter !== 'all' && n.fieldKey !== selectedFieldFilter) return false;
      return true;
    });
  }, [notes, noteFilter, selectedFieldFilter]);

  // ============================================================================
  // ĐỘNG CƠ XUẤT FILE .DOCX HOÀN CHỈNH (GIỮ NGUYÊN 100% ĐỊNH DẠNG MẪU) & PHỤ LỤC AUDIT
  // ============================================================================
  const exportRenderedDocx = (docType) => {
    if (!window.PizZip || !window.docxtemplater) {
      showToast('Thư viện xuất .docx đang tải, vui lòng thử lại sau giây lát.', 'error');
      return;
    }

    try {
      if (docType === 'audit_appendix') {
        const auditBuf = buildValidDocxBlob(window.PizZip, 'audit_appendix', {
          formData,
          auditResults,
          notes,
          auditScore
        });
        const blob = new Blob([auditBuf], {
          type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `Phu_Luc_Doi_Chieu_Audit_${formData.so_hop_dong.replace(/[^a-zA-Z0-9-_]/g, '_')}.docx`;
        a.click();
        URL.revokeObjectURL(url);
        showToast('Đã xuất Phụ lục Biên bản Kiểm tra Đối chiếu & Lịch sử Note (.docx)!', 'success');
        return;
      }

      const sourceBuffer = docType === 'contract' ? contractBuffer : acceptanceBuffer;
      const activeBuffer = sourceBuffer || buildValidDocxBlob(window.PizZip, docType);

      const zip = new window.PizZip(activeBuffer);
      const doc = new window.docxtemplater(zip, {
        paragraphLoop: true,
        linebreaks: true
      });

      const templatePayload = {
        ...formData,
        ...formData.custom_fields,
        ngay_ky: formatDateVN(formData.ngay_ky),
        ngay_nghiem_thu: formatDateVN(formData.ngay_nghiem_thu),
        ngay_bao_gia: formatDateVN(formData.ngay_bao_gia),
        gia_tri_truoc_thue: formatVND(formData.gia_tri_truoc_thue),
        tien_thue_vat: formatVND(formData.tien_thue_vat),
        gia_tri_hd: formatVND(formData.gia_tri_hd),
        bang_hang_hoa: formData.bang_hang_hoa.map((item, idx) => ({
          stt: idx + 1,
          ten_hang: item.ten_hang,
          dvt: item.dvt,
          so_luong: item.so_luong,
          don_gia: item.don_gia,
          thanh_tien: item.thanh_tien,
          don_gia_fmt: formatVND(item.don_gia),
          thanh_tien_fmt: formatVND(item.thanh_tien)
        }))
      };

      doc.render(templatePayload);

      const outBlob = doc.getZip().generate({
        type: 'blob',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      });

      const url = URL.createObjectURL(outBlob);
      const a = document.createElement('a');
      a.href = url;
      const safeCode = formData.so_hop_dong.replace(/[^a-zA-Z0-9-_]/g, '_');
      a.download =
        docType === 'contract'
          ? `Hop_Dong_Kinh_Te_${safeCode}.docx`
          : `Bien_Ban_Nghiem_Thu_${safeCode}.docx`;
      a.click();
      URL.revokeObjectURL(url);

      showToast(
        docType === 'contract'
          ? 'Đã xuất file Hợp đồng (.docx) giữ nguyên 100% định dạng mẫu!'
          : 'Đã xuất file Biên bản nghiệm thu (.docx) đồng bộ dữ liệu thành công!',
        'success'
      );
    } catch (error) {
      console.error('Lỗi xuất docx:', error);
      showToast(`Lỗi render mẫu .docx: ${error.message}`, 'error');
    }
  };

  const SmartValueSpan = ({ fieldKey, children, className = '' }) => {
    const errInfo = fieldErrorMap[fieldKey];
    const noteCount = notesByFieldCount[fieldKey] || 0;
    const isAutoFilled = highlightAutoFilled && recentlyFilledKeys.has(fieldKey);

    let bgClass = '';
    if (errInfo?.severity === 'error') {
      bgClass = 'bg-rose-100 text-rose-900 ring-1 ring-rose-400 px-1 rounded font-semibold cursor-pointer';
    } else if (errInfo?.severity === 'warning') {
      bgClass = 'bg-amber-100 text-amber-900 ring-1 ring-amber-400 px-1 rounded cursor-pointer';
    } else if (isAutoFilled) {
      bgClass = 'bg-yellow-100/90 text-slate-900 px-1 rounded transition-colors cursor-pointer hover:bg-yellow-200';
    } else {
      bgClass = 'hover:bg-slate-100 px-0.5 rounded cursor-pointer transition-colors';
    }

    const tooltip = errInfo ? errInfo.messages.join(' • ') : 'Nhấn để gắn Note kiểm duyệt vào mục này';

    return (
      <span
        onClick={() => {
          setSelectedFieldFilter(fieldKey === selectedFieldFilter ? 'all' : fieldKey);
          startPinNoteForField(fieldKey);
        }}
        title={tooltip}
        className={`inline-flex items-center gap-1 ${bgClass} ${className}`}
      >
        <span>{children}</span>
        {errInfo?.severity === 'error' && <AlertTriangle className="w-3.5 h-3.5 text-rose-600 inline shrink-0" />}
        {noteCount > 0 && (
          <span className="inline-flex items-center gap-0.5 px-1.5 py-0.2 bg-indigo-600 text-white text-[10px] font-bold rounded-full shadow-sm ml-0.5">
            <Pin className="w-2.5 h-2.5" />
            {noteCount}
          </span>
        )}
      </span>
    );
  };

  const renderDocumentPaper = (docType) => {
    const isContract = docType === 'contract';
    return (
      <div className="bg-white shadow-md border border-slate-200 rounded-lg p-6 sm:p-9 max-w-[820px] mx-auto text-slate-900 text-[13.5px] leading-relaxed font-serif">
        <div className="text-center mb-5">
          <p className="font-bold uppercase tracking-wide text-[14px]">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</p>
          <p className="font-bold text-[13.5px] underline underline-offset-4 decoration-slate-400">
            Độc lập - Tự do - Hạnh phúc
          </p>
        </div>

        <div className="text-center mb-6">
          <h2 className="text-[18px] font-bold uppercase text-slate-900 tracking-tight">
            {isContract
              ? 'HỢP ĐỒNG KINH TẾ CUNG CẤP THIẾT BỊ & DỊCH VỤ'
              : 'BIÊN BẢN NGHIỆM THU BÀN GIAO & ĐỐI CHIẾU THANH LÝ'}
          </h2>
          <p className="font-semibold text-[13.5px] mt-1">
            {isContract ? (
              <>
                Số: <SmartValueSpan fieldKey="so_hop_dong">{formData.so_hop_dong}</SmartValueSpan>
              </>
            ) : (
              <>
                Kèm theo Hợp đồng Kinh tế số:{' '}
                <SmartValueSpan fieldKey="so_hop_dong">{formData.so_hop_dong}</SmartValueSpan> ký ngày{' '}
                <SmartValueSpan fieldKey="ngay_ky">{formatDateVN(formData.ngay_ky)}</SmartValueSpan>
              </>
            )}
          </p>
        </div>

        <div className="space-y-1.5 mb-4 italic text-slate-700 text-[13px]">
          <p>- Căn cứ Bộ luật Dân sự số 91/2015/QH13 và Luật Thương mại số 36/2005/QH11;</p>
          <p>
            - Căn cứ Báo giá số <SmartValueSpan fieldKey="so_bao_gia">{formData.so_bao_gia}</SmartValueSpan> ngày{' '}
            <SmartValueSpan fieldKey="ngay_bao_gia">{formatDateVN(formData.ngay_bao_gia)}</SmartValueSpan> của Nhà cung cấp;
          </p>
        </div>

        <p className="mb-4">
          Hôm nay, ngày{' '}
          {isContract ? (
            <SmartValueSpan fieldKey="ngay_ky">{formatDateVN(formData.ngay_ky)}</SmartValueSpan>
          ) : (
            <SmartValueSpan fieldKey="ngay_nghiem_thu">{formatDateVN(formData.ngay_nghiem_thu)}</SmartValueSpan>
          )}
          , tại Văn phòng Công ty, chúng tôi gồm có đại diện có thẩm quyền của hai bên:
        </p>

        <div className="grid grid-cols-1 gap-3 mb-5 bg-slate-50/70 p-3.5 rounded border border-slate-200/80 font-sans text-[12.5px]">
          <div>
            <p className="font-bold text-slate-900 uppercase">
              BÊN A ({isContract ? 'BÊN MUA' : 'BÊN NHẬN BÀN GIAO'}): {formData.ben_mua_ten}
            </p>
            <p className="text-slate-700 mt-0.5">
              Mã số thuế: <span className="font-medium">{formData.ben_mua_mst}</span> • Người đại diện:{' '}
              <span className="font-medium">{formData.ben_mua_dai_dien}</span>
            </p>
          </div>
          <div className="border-t border-slate-200 pt-2.5">
            <p className="font-bold text-slate-900 uppercase">
              BÊN B ({isContract ? 'NHÀ CUNG CẤP' : 'BÊN BÀN GIAO'}):{' '}
              <SmartValueSpan fieldKey="ten_cong_ty">{formData.ten_cong_ty}</SmartValueSpan>
            </p>
            <p className="text-slate-700 mt-0.5">
              Mã số thuế: <SmartValueSpan fieldKey="ma_so_thue">{formData.ma_so_thue}</SmartValueSpan> • Đại diện:{' '}
              <span className="font-medium">
                {formData.dai_dien_ncc} ({formData.chuc_vu_ncc})
              </span>
            </p>
            <p className="text-slate-700 mt-0.5">
              Địa chỉ trụ sở: <SmartValueSpan fieldKey="dia_chi_ncc">{formData.dia_chi_ncc}</SmartValueSpan>
            </p>
          </div>
        </div>

        <p className="font-bold uppercase text-[13.5px] mb-2">
          {isContract
            ? 'ĐIỀU 1. DANH MỤC HÀNG HÓA, KHỐI LƯỢNG VÀ ĐƠN GIÁ HỢP ĐỒNG'
            : 'I. KHỐI LƯỢNG HÀNG HÓA & DỊCH VỤ ĐÃ NGHIỆM THU THỰC TẾ'}
        </p>

        <div className="overflow-x-auto mb-4 font-sans">
          <table className="w-full border-collapse border border-slate-300 text-[12px]">
            <thead>
              <tr className="bg-slate-800 text-white">
                <th className="border border-slate-400 px-2 py-2 text-center w-10">STT</th>
                <th className="border border-slate-400 px-2.5 py-2 text-left">Tên hàng hóa / Quy cách kỹ thuật</th>
                <th className="border border-slate-400 px-2 py-2 text-center w-14">ĐVT</th>
                <th className="border border-slate-400 px-2 py-2 text-right w-14">SL</th>
                <th className="border border-slate-400 px-2.5 py-2 text-right w-28">Đơn giá (VNĐ)</th>
                <th className="border border-slate-400 px-2.5 py-2 text-right w-32">Thành tiền (VNĐ)</th>
                {!isContract && <th className="border border-slate-400 px-2 py-2 text-center w-20">Đánh giá</th>}
              </tr>
            </thead>
            <tbody>
              {formData.bang_hang_hoa.map((item, idx) => {
                const rowKey = `bang_hang_hoa_${idx}`;
                const rowErr = fieldErrorMap[rowKey];
                return (
                  <tr
                    key={item.id || idx}
                    onClick={() => startPinNoteForField(rowKey)}
                    className={`cursor-pointer transition-colors ${
                      rowErr?.severity === 'error'
                        ? 'bg-rose-50/90 hover:bg-rose-100'
                        : rowErr?.severity === 'warning'
                        ? 'bg-amber-50/80 hover:bg-amber-100'
                        : highlightAutoFilled && recentlyFilledKeys.has('bang_hang_hoa')
                        ? 'bg-yellow-50/50 hover:bg-yellow-100/60'
                        : 'hover:bg-slate-50'
                    }`}
                  >
                    <td className="border border-slate-300 px-2 py-2 text-center font-medium">{idx + 1}</td>
                    <td className="border border-slate-300 px-2.5 py-2">
                      <div className="flex items-start justify-between gap-1">
                        <span>{item.ten_hang}</span>
                        {(notesByFieldCount[rowKey] || 0) > 0 && (
                          <span className="inline-flex items-center gap-0.5 px-1.5 py-0.5 bg-indigo-600 text-white text-[10px] font-bold rounded-full shrink-0">
                            <Pin className="w-2.5 h-2.5" />
                            {notesByFieldCount[rowKey]}
                          </span>
                        )}
                      </div>
                      {rowErr && (
                        <div className="text-[11px] text-rose-700 font-medium mt-1 flex items-center gap-1">
                          <AlertTriangle className="w-3 h-3 shrink-0" />
                          <span>{rowErr.messages[0]}</span>
                        </div>
                      )}
                    </td>
                    <td className="border border-slate-300 px-2 py-2 text-center">{item.dvt}</td>
                    <td className="border border-slate-300 px-2 py-2 text-right font-medium">{item.so_luong}</td>
                    <td className="border border-slate-300 px-2.5 py-2 text-right">{formatVND(item.don_gia)}</td>
                    <td className="border border-slate-300 px-2.5 py-2 text-right font-semibold">
                      {formatVND(item.thanh_tien)}
                    </td>
                    {!isContract && (
                      <td className="border border-slate-300 px-2 py-2 text-center">
                        <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 rounded text-[10px] font-bold">
                          Đạt 100%
                        </span>
                      </td>
                    )}
                  </tr>
                );
              })}
              <tr className="bg-slate-50 font-medium">
                <td colSpan={isContract ? 5 : 6} className="border border-slate-300 px-3 py-1.5 text-right">
                  Cộng tiền hàng trước thuế GTGT:
                </td>
                <td className="border border-slate-300 px-2.5 py-1.5 text-right font-semibold">
                  <SmartValueSpan fieldKey="gia_tri_truoc_thue">{formatVND(formData.gia_tri_truoc_thue)}</SmartValueSpan>
                </td>
              </tr>
              <tr className="bg-slate-50 font-medium">
                <td colSpan={isContract ? 5 : 6} className="border border-slate-300 px-3 py-1.5 text-right">
                  Thuế giá trị gia tăng (VAT{' '}
                  <SmartValueSpan fieldKey="thue_vat_phan_tram">{formData.thue_vat_phan_tram}%</SmartValueSpan>):
                </td>
                <td className="border border-slate-300 px-2.5 py-1.5 text-right font-semibold">
                  {formatVND(formData.tien_thue_vat)}
                </td>
              </tr>
              <tr className="bg-slate-100 font-bold text-slate-900 text-[13px]">
                <td colSpan={isContract ? 5 : 6} className="border border-slate-300 px-3 py-2 text-right uppercase">
                  {isContract ? 'TỔNG GIÁ TRỊ HỢP ĐỒNG SAU THUẾ:' : 'TỔNG GIÁ TRỊ QUYẾT TOÁN NGHIỆM THU:'}
                </td>
                <td className="border border-slate-300 px-2.5 py-2 text-right">
                  <SmartValueSpan fieldKey="gia_tri_hd">{formatVND(formData.gia_tri_hd)}</SmartValueSpan>
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        <p className="mb-4 font-semibold">
          Số tiền viết bằng chữ:{' '}
          <SmartValueSpan fieldKey="so_tien_bang_chu" className="italic">
            {formData.so_tien_bang_chu}
          </SmartValueSpan>
          .
        </p>

        <p className="font-bold uppercase text-[13.5px] mb-1.5">
          {isContract ? 'ĐIỀU 2. TIẾN ĐỘ NGHIỆM THU, BẢO HÀNH & THANH TOÁN' : 'II. KẾT LUẬN NGHIỆM THU & CAM KẾT BẢO HÀNH'}
        </p>
        <div className="space-y-1.5 mb-5 text-[13px]">
          <p>
            1. Thời điểm bàn giao và ký Biên bản nghiệm thu:{' '}
            <SmartValueSpan fieldKey="ngay_nghiem_thu">{formatDateVN(formData.ngay_nghiem_thu)}</SmartValueSpan>.
          </p>
          <p>
            2. Điều khoản bảo hành & thanh toán:{' '}
            <SmartValueSpan fieldKey="dieu_khoan_bao_hanh">{formData.dieu_khoan_bao_hanh}</SmartValueSpan>
          </p>
          {customPlaceholderKeys.length > 0 && (
            <div className="mt-2 pt-2 border-t border-dashed border-slate-300">
              <p className="font-semibold text-xs uppercase text-indigo-700 mb-1">
                Các trường thông tin mở rộng từ File mẫu .docx của bạn:
              </p>
              {customPlaceholderKeys.map((k) => (
                <p key={k} className="text-xs">
                  • <span className="font-medium">{`{${k}}`}:</span> {formData.custom_fields[k] || '(Chưa nhập)'}
                </p>
              ))}
            </div>
          )}
        </div>

        <div className="grid grid-cols-2 gap-6 pt-4 pb-8 text-center border-t border-slate-200 mt-6">
          <div>
            <p className="font-bold uppercase text-[13px]">ĐẠI DIỆN BÊN A</p>
            <p className="text-[11.5px] italic text-slate-500">(Ký, ghi rõ họ tên và đóng dấu)</p>
            <div className="h-16" />
            <p className="font-semibold text-[12.5px]">{formData.ben_mua_dai_dien}</p>
          </div>
          <div>
            <p className="font-bold uppercase text-[13px]">ĐẠI DIỆN BÊN B</p>
            <p className="text-[11.5px] italic text-slate-500">(Ký, ghi rõ họ tên và đóng dấu)</p>
            <div className="h-16" />
            <p className="font-semibold text-[12.5px]">{formData.dai_dien_ncc}</p>
          </div>
        </div>
      </div>
    );
  };

  const renderOriginalQuotationViewer = () => {
    if (quotationFilePreview.type === 'image' && quotationFilePreview.url) {
      return (
        <div className="bg-slate-900 rounded-lg p-3 border border-slate-700 flex flex-col items-center">
          <div className="w-full flex items-center justify-between text-xs text-slate-300 mb-2 px-1">
            <span className="font-medium truncate">Ảnh chụp chứng từ gốc: {quotationFilePreview.name}</span>
            <span className="px-2 py-0.5 bg-emerald-500/20 text-emerald-300 rounded">Đã quét Gemini Vision</span>
          </div>
          <img
            src={quotationFilePreview.url}
            alt="Chứng từ báo giá gốc"
            className="max-w-full h-auto rounded shadow-lg border border-slate-700"
          />
        </div>
      );
    }

    if (quotationFilePreview.type === 'pdf' && quotationFilePreview.url) {
      return (
        <div className="bg-slate-900 rounded-lg p-3 border border-slate-700 h-[680px] flex flex-col">
          <div className="w-full flex items-center justify-between text-xs text-slate-300 mb-2 px-1">
            <span className="font-medium truncate">File PDF Scan gốc: {quotationFilePreview.name}</span>
            <a
              href={quotationFilePreview.url}
              target="_blank"
              rel="noreferrer"
              className="inline-flex items-center gap-1 text-sky-400 hover:underline"
            >
              Mở tab mới <ExternalLink className="w-3 h-3" />
            </a>
          </div>
          <iframe
            src={quotationFilePreview.url}
            title="PDF Báo giá gốc"
            className="w-full flex-1 rounded bg-white"
          />
        </div>
      );
    }

    const q = baselineQuotation || DEMO_QUOTATION_WITH_ERROR;
    return (
      <div className="bg-[#fcfbf7] shadow-md border-2 border-amber-200/80 rounded-lg p-6 max-w-[780px] mx-auto relative overflow-hidden">
        <div className="absolute top-3 right-3 rotate-3 px-2.5 py-1 border-2 border-rose-600/70 text-rose-700 font-bold text-[10px] uppercase tracking-wider rounded bg-rose-50/80">
          Bản Scan Báo giá gốc NCC
        </div>

        <div className="border-b-2 border-slate-800 pb-3 mb-4">
          <p className="font-bold text-slate-900 text-sm uppercase">{q.ten_nha_cung_cap}</p>
          <p className="text-xs text-slate-600">MST: {q.ma_so_thue} • Đ/c: {q.dia_chi_ncc}</p>
        </div>

        <div className="text-center mb-4">
          <h3 className="text-base font-extrabold uppercase text-slate-900 tracking-wide">
            BẢNG BÁO GIÁ THIẾT BỊ & GIẢI PHÁP (QUOTATION)
          </h3>
          <p className="text-xs font-semibold text-slate-600 mt-0.5">
            Số báo giá: <span className="text-slate-900">{q.so_bao_gia}</span> | Ngày phát hành:{' '}
            <span className="text-slate-900">{formatDateVN(q.ngay_bao_gia)}</span>
          </p>
        </div>

        <table className="w-full border-collapse border border-slate-400 text-xs mb-4 bg-white">
          <thead>
            <tr className="bg-slate-200 text-slate-900">
              <th className="border border-slate-400 px-2 py-1.5 text-center w-9">TT</th>
              <th className="border border-slate-400 px-2 py-1.5 text-left">Mô tả hàng hóa / Dịch vụ trên Báo giá</th>
              <th className="border border-slate-400 px-2 py-1.5 text-center w-12">ĐVT</th>
              <th className="border border-slate-400 px-2 py-1.5 text-right w-12">SL</th>
              <th className="border border-slate-400 px-2 py-1.5 text-right w-24">Đơn giá</th>
              <th className="border border-slate-400 px-2 py-1.5 text-right w-28">Thành tiền</th>
            </tr>
          </thead>
          <tbody>
            {(q.danh_sach_hang_hoa || []).map((it, idx) => {
              const mathRight = Math.round(Number(it.so_luong) * Number(it.don_gia));
              const hasTypoInQuote = mathRight !== Number(it.thanh_tien);
              return (
                <tr key={idx} className={hasTypoInQuote ? 'bg-amber-100/80' : ''}>
                  <td className="border border-slate-400 px-2 py-1.5 text-center">{idx + 1}</td>
                  <td className="border border-slate-400 px-2 py-1.5">
                    {it.ten_hang}
                    {hasTypoInQuote && (
                      <span className="ml-1.5 inline-block px-1.5 py-0.2 bg-rose-600 text-white text-[10px] font-bold rounded">
                        NCC nhân nhầm trên giấy ({it.so_luong} x {formatVND(it.don_gia)} = {formatVND(mathRight)})
                      </span>
                    )}
                  </td>
                  <td className="border border-slate-400 px-2 py-1.5 text-center">{it.dvt}</td>
                  <td className="border border-slate-400 px-2 py-1.5 text-right">{it.so_luong}</td>
                  <td className="border border-slate-400 px-2 py-1.5 text-right">{formatVND(it.don_gia)}</td>
                  <td className="border border-slate-400 px-2 py-1.5 text-right font-bold">
                    {formatVND(it.thanh_tien)}
                  </td>
                </tr>
              );
            })}
            <tr>
              <td colSpan={5} className="border border-slate-400 px-2 py-1.5 text-right font-medium">
                Tổng tiền trước thuế (trên báo giá):
              </td>
              <td className="border border-slate-400 px-2 py-1.5 text-right font-semibold">
                {formatVND(q.tong_tien_truoc_thue)}
              </td>
            </tr>
            <tr>
              <td colSpan={5} className="border border-slate-400 px-2 py-1.5 text-right font-medium">
                Thuế VAT ({q.thue_vat_phan_tram}%):
              </td>
              <td className="border border-slate-400 px-2 py-1.5 text-right font-semibold">
                {formatVND(q.tien_thue_vat)}
              </td>
            </tr>
            <tr className="bg-amber-50 font-bold text-slate-900">
              <td colSpan={5} className="border border-slate-400 px-2 py-2 text-right uppercase">
                TỔNG CỘNG BÁO GIÁ SAU THUẾ:
              </td>
              <td className="border border-slate-400 px-2 py-2 text-right text-rose-800">
                {formatVND(q.tong_tien_sau_thue)}
              </td>
            </tr>
          </tbody>
        </table>

        <div className="flex items-center justify-between text-[11px] text-slate-600 italic mt-3">
          <span>Hiệu lực báo giá: 30 ngày kể từ ngày ký.</span>
          <span className="font-semibold not-italic text-slate-800">XÁC NHẬN CỦA NHÀ CUNG CẤP (Đã đóng dấu)</span>
        </div>
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-slate-100 text-slate-800 flex flex-col font-sans">
      <style>{`
        @media print {
          body * { visibility: hidden; }
          #printable-audit-sheet, #printable-audit-sheet * { visibility: visible; }
          #printable-audit-sheet {
            position: absolute;
            left: 0;
            top: 0;
            width: 100%;
            box-shadow: none !important;
            border: none !important;
          }
        }
      `}</style>

      {toastMessage && (
        <div className="fixed bottom-5 right-5 z-50 max-w-md animate-bounce">
          <div
            className={`flex items-center gap-2.5 px-4 py-3 rounded-lg shadow-xl border text-sm font-medium ${
              toastMessage.type === 'error'
                ? 'bg-rose-950 text-white border-rose-700'
                : toastMessage.type === 'warning'
                ? 'bg-amber-900 text-white border-amber-600'
                : 'bg-slate-900 text-white border-emerald-500/60'
            }`}
          >
            {toastMessage.type === 'error' ? (
              <XCircle className="w-4 h-4 text-rose-400 shrink-0" />
            ) : toastMessage.type === 'warning' ? (
              <AlertTriangle className="w-4 h-4 text-amber-400 shrink-0" />
            ) : (
              <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
            )}
            <span>{toastMessage.msg}</span>
          </div>
        </div>
      )}

      {/* HEADER ENTERPRISE NAVIGATION BAR */}
      <header className="bg-slate-900 text-white border-b border-slate-800 sticky top-0 z-30 shadow-sm">
        <div className="max-w-[1920px] mx-auto px-4 py-2.5 flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-3">
            <div className="w-9 h-9 rounded-lg bg-gradient-to-br from-indigo-500 to-sky-500 flex items-center justify-center shadow-inner">
              <ShieldCheck className="w-5 h-5 text-white" />
            </div>
            <div>
              <div className="flex items-center gap-2">
                <h1 className="font-bold text-sm sm:text-base tracking-tight text-white">
                  SmartContract & Quotation Audit BPM
                </h1>
                <span className="hidden md:inline-flex items-center px-2 py-0.5 rounded text-[10px] font-bold uppercase tracking-wider bg-indigo-500/20 text-indigo-300 border border-indigo-400/30">
                  Enterprise v3.2
                </span>
              </div>
              <p className="text-[11px] text-slate-400 hidden sm:block">
                Tự động hóa Hợp đồng & Nghiệm thu (.docx) • Gemini AI OCR Báo giá • Đối chiếu chéo Kế toán - Pháp chế
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div
              className={`flex items-center gap-2 px-3 py-1.5 rounded-lg border text-xs font-semibold ${
                summaryCounts.errorsCount > 0
                  ? 'bg-rose-500/15 border-rose-500/40 text-rose-200'
                  : summaryCounts.warningsCount > 0
                  ? 'bg-amber-500/15 border-amber-500/40 text-amber-200'
                  : 'bg-emerald-500/15 border-emerald-500/40 text-emerald-200'
              }`}
            >
              <span>Audit Score: {auditScore}/100</span>
              <span className="text-slate-500">|</span>
              <span className="text-rose-300">{summaryCounts.errorsCount} Lỗi</span>
              <span className="text-amber-300">{summaryCounts.warningsCount} Cảnh báo</span>
              <span className="text-emerald-300 hidden xl:inline">{summaryCounts.passCount} Đạt</span>
            </div>

            <button
              onClick={() => setShowApiModal(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-200 border border-slate-700 text-xs font-medium transition-colors"
            >
              <Settings className="w-3.5 h-3.5 text-sky-400" />
              <span className="hidden sm:inline">Cài đặt API</span>
            </button>

            <button
              onClick={() => setShowCloudDriveModal(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-sky-600 hover:bg-sky-500 text-white text-xs font-bold shadow-sm transition-colors"
            >
              <Cloud className="w-3.5 h-3.5" />
              <span>{caseId ? `Hồ sơ: ${caseId}` : 'Lưu & Gửi Link / Drive'}</span>
            </button>

            <button
              onClick={() => exportRenderedDocx('contract')}
              disabled={!docxReady}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 disabled:opacity-50 text-white text-xs font-semibold shadow-sm transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Xuất Hợp đồng (.docx)</span>
            </button>

            <button
              onClick={() => exportRenderedDocx('acceptance')}
              disabled={!docxReady}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white text-xs font-semibold shadow-sm transition-colors"
            >
              <FileCheck className="w-3.5 h-3.5" />
              <span className="hidden md:inline">Xuất BB Nghiệm thu (.docx)</span>
              <span className="md:hidden">BB Nghiệm thu</span>
            </button>

            <button
              onClick={() => setShowPrintAuditModal(true)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-500 text-white text-xs font-semibold shadow-sm transition-colors"
            >
              <Printer className="w-3.5 h-3.5" />
              <span className="hidden xl:inline">Phụ lục Đối chiếu & PDF</span>
              <span className="xl:hidden">Phụ lục Audit</span>
            </button>
          </div>
        </div>

        <div className="lg:hidden flex border-t border-slate-800 bg-slate-900/95">
          <button
            onClick={() => setMobilePane('left')}
            className={`flex-1 py-2 text-xs font-semibold border-b-2 ${
              mobilePane === 'left' ? 'border-sky-400 text-sky-300 bg-slate-800/60' : 'border-transparent text-slate-400'
            }`}
          >
            1. Nhập liệu & Audit ({summaryCounts.errorsCount})
          </button>
          <button
            onClick={() => setMobilePane('middle')}
            className={`flex-1 py-2 text-xs font-semibold border-b-2 ${
              mobilePane === 'middle' ? 'border-sky-400 text-sky-300 bg-slate-800/60' : 'border-transparent text-slate-400'
            }`}
          >
            2. Live Preview & So sánh
          </button>
          <button
            onClick={() => setMobilePane('right')}
            className={`flex-1 py-2 text-xs font-semibold border-b-2 ${
              mobilePane === 'right' ? 'border-sky-400 text-sky-300 bg-slate-800/60' : 'border-transparent text-slate-400'
            }`}
          >
            3. Note Duyệt ({notes.filter((n) => !n.resolved).length})
          </button>
        </div>
      </header>

      {/* OVERLAY HIỆU ỨNG TRẠNG THÁI AI OCR ĐA BƯỚC */}
      {ocrState.loading && (
        <div className="fixed inset-0 z-50 bg-slate-950/65 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-md w-full p-6 text-center">
            <div className="w-14 h-14 rounded-2xl bg-indigo-50 border border-indigo-100 flex items-center justify-center mx-auto mb-4">
              <Sparkles className="w-7 h-7 text-indigo-600 animate-pulse" />
            </div>
            <h3 className="text-base font-bold text-slate-900 mb-1">
              AI đang đọc bảng giá và đối chiếu số liệu...
            </h3>
            <p className="text-xs text-slate-600 mb-5">{ocrState.message}</p>

            <div className="space-y-2.5 text-left bg-slate-50 p-3.5 rounded-xl border border-slate-200 text-xs">
              {[
                { s: 1, label: 'Số hóa chứng từ gốc (Ảnh chụp / PDF nhiều trang)' },
                { s: 2, label: 'Gemini AI bóc tách JSON chuẩn hóa theo Schema kế toán' },
                { s: 3, label: 'Đồng bộ Hợp đồng - Nghiệm thu & Kiểm toán chéo tự động' }
              ].map((st) => (
                <div key={st.s} className="flex items-center gap-2.5">
                  {ocrState.step > st.s ? (
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                  ) : ocrState.step === st.s ? (
                    <RefreshCw className="w-4 h-4 text-indigo-600 animate-spin shrink-0" />
                  ) : (
                    <div className="w-4 h-4 rounded-full border border-slate-300 shrink-0" />
                  )}
                  <span className={ocrState.step >= st.s ? 'font-semibold text-slate-800' : 'text-slate-400'}>
                    {st.label}
                  </span>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      {libError && (
        <div className="bg-amber-50 border-b border-amber-200 px-4 py-1.5 text-xs text-amber-800 text-center">
          {libError}
        </div>
      )}

      {/* KHÔNG GIAN LÀM VIỆC 3 CỘT */}
      <main className="flex-1 max-w-[1920px] w-full mx-auto grid grid-cols-1 lg:grid-cols-12 gap-0 lg:divide-x lg:divide-slate-200 overflow-hidden">
        {/* CỘT 1 (TRÁI - 4/12) */}
        <section
          className={`${
            mobilePane === 'left' ? 'block' : 'hidden'
          } lg:block lg:col-span-4 bg-white lg:h-[calc(100vh-60px)] lg:overflow-y-auto p-4 space-y-4`}
        >
          {/* KHỐI 1A: MẪU .DOCX & AI OCR */}
          <div className="border border-slate-200 rounded-xl overflow-hidden shadow-sm">
            <button
              onClick={() => setLeftSectionOpen((p) => ({ ...p, templates: !p.templates }))}
              className="w-full flex items-center justify-between px-3.5 py-2.5 bg-slate-800 text-white text-xs font-bold uppercase tracking-wider"
            >
              <span className="flex items-center gap-2">
                <Layers className="w-4 h-4 text-sky-400" />
                1. Mẫu .docx Động & AI OCR Báo giá gốc
              </span>
              {leftSectionOpen.templates ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
            </button>

            {leftSectionOpen.templates && (
              <div className="p-3.5 space-y-3.5 bg-slate-50/60">
                <div className="bg-white p-3 rounded-xl border border-indigo-200/80 shadow-xs space-y-2.5">
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                      <CheckSquare className="w-3.5 h-3.5 text-indigo-600" />
                      Danh sách Loại Hợp đồng của Công ty ({templateLibrary.length}):
                    </label>
                    <button
                      type="button"
                      onClick={() => setShowAddTemplateInput((v) => !v)}
                      className="text-[11px] font-bold text-indigo-600 hover:text-indigo-800 inline-flex items-center gap-0.5"
                    >
                      <Plus className="w-3 h-3" />
                      {showAddTemplateInput ? 'Thu gọn' : 'Tạo loại mới'}
                    </button>
                  </div>

                  {(showAddTemplateInput || templateLibrary.length === 0) && (
                    <div className="p-2.5 rounded-lg bg-indigo-50/70 border border-indigo-200 space-y-2">
                      <div className="text-[11px] font-bold text-indigo-950">
                        + Tạo loại Hợp đồng & Nghiệm thu mới cho công ty:
                      </div>
                      <input
                        type="text"
                        value={newTemplateCategoryName}
                        onChange={(e) => setNewTemplateCategoryName(e.target.value)}
                        placeholder="Nhập tên loại HĐ (VD: Hợp đồng Nguyên tắc, HĐ Thuê dịch vụ...)"
                        className="w-full px-2.5 py-1.5 rounded-lg border border-indigo-300 bg-white text-xs font-medium outline-none focus:ring-2 focus:ring-indigo-500"
                      />
                      <div className="flex items-center gap-1.5">
                        <input
                          type="text"
                          value={newTemplateDescription}
                          onChange={(e) => setNewTemplateDescription(e.target.value)}
                          placeholder="Ghi chú phạm vi áp dụng (tùy chọn)..."
                          className="flex-1 px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white text-xs outline-none"
                        />
                        <button
                          type="button"
                          onClick={handleCreateTemplateCategory}
                          className="px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-bold shrink-0"
                        >
                          Tạo loại này
                        </button>
                      </div>
                    </div>
                  )}

                  {templateLibrary.length > 0 ? (
                    <>
                      <div className="flex items-center gap-1.5">
                        <select
                          value={selectedTemplateId}
                          onChange={(e) => handleSelectCompanyTemplate(e.target.value)}
                          className="flex-1 px-2.5 py-2 rounded-lg border border-slate-300 bg-slate-50 text-xs font-bold text-slate-900 focus:ring-2 focus:ring-indigo-500 outline-none"
                        >
                          {templateLibrary.map((tpl) => (
                            <option key={tpl.id} value={tpl.id}>
                              {tpl.name} {tpl.isFixed ? '✓ (Đã Fix cố định)' : '• (Chưa Fix file mẫu)'}
                            </option>
                          ))}
                        </select>
                        {selectedTemplateId && (
                          <button
                            type="button"
                            onClick={() => handleDeleteTemplateCategory(selectedTemplateId)}
                            className="p-2 rounded-lg border border-slate-200 hover:border-rose-300 hover:bg-rose-50 text-slate-500 hover:text-rose-600 transition-colors"
                            title="Xóa loại hợp đồng này"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>

                      {(() => {
                        const activeTpl = templateLibrary.find((t) => t.id === selectedTemplateId);
                        if (!activeTpl) return null;
                        return (
                          <div className="flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600 bg-slate-50 px-2.5 py-1.5 rounded-lg border border-slate-200">
                            <span className="truncate flex-1">{activeTpl.description}</span>
                            <span
                              className={`px-2 py-0.5 rounded-full text-[10px] font-bold shrink-0 ${
                                activeTpl.isFixed
                                  ? 'bg-emerald-100 text-emerald-800 border border-emerald-300'
                                  : 'bg-amber-100 text-amber-800 border border-amber-300'
                              }`}
                            >
                              {activeTpl.isFixed ? `Đã Fix (${activeTpl.updatedAt})` : 'Chưa Fix - Hãy up file .docx'}
                            </span>
                          </div>
                        );
                      })()}
                    </>
                  ) : (
                    <p className="text-[11px] text-slate-500 italic">
                      Chưa có loại hợp đồng nào trong danh sách. Hãy nhập tên loại hợp đồng ở khung trên để bắt đầu.
                    </p>
                  )}
                </div>

                <div>
                  <div className="flex items-center justify-between mb-1.5">
                    <span className="text-xs font-bold text-slate-700">
                      Upload file gốc .docx cho loại hợp đồng đang chọn:
                    </span>
                    <div className="flex items-center gap-1.5">
                      <button
                        type="button"
                        onClick={() => downloadSampleDocxTemplate('contract')}
                        className="text-[11px] font-semibold text-indigo-600 hover:text-indigo-800 underline"
                      >
                        Tải mẫu biến HĐ
                      </button>
                      <span className="text-slate-300">|</span>
                      <button
                        type="button"
                        onClick={() => downloadSampleDocxTemplate('acceptance')}
                        className="text-[11px] font-semibold text-emerald-700 hover:text-emerald-900 underline"
                      >
                        Tải mẫu biến NT
                      </button>
                    </div>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    <label className="flex flex-col justify-between p-2.5 rounded-lg border border-dashed border-slate-300 bg-white hover:border-indigo-500 cursor-pointer transition-colors">
                      <div className="flex items-center gap-2">
                        <FileText className="w-4 h-4 text-indigo-600 shrink-0" />
                        <span className="text-[11px] font-semibold text-slate-800 truncate">
                          Upload Mẫu Hợp đồng (.docx)
                        </span>
                      </div>
                      <span className="text-[10.5px] text-slate-500 truncate mt-1">
                        {contractTemplateName || 'Chưa chọn file .docx'}
                      </span>
                      <input
                        type="file"
                        accept=".docx"
                        onChange={(e) => handleUploadDocxTemplate(e, 'contract')}
                        className="hidden"
                      />
                    </label>

                    <label className="flex flex-col justify-between p-2.5 rounded-lg border border-dashed border-slate-300 bg-white hover:border-emerald-500 cursor-pointer transition-colors">
                      <div className="flex items-center gap-2">
                        <FileCheck className="w-4 h-4 text-emerald-600 shrink-0" />
                        <span className="text-[11px] font-semibold text-slate-800 truncate">
                          Upload Mẫu Nghiệm thu (.docx)
                        </span>
                      </div>
                      <span className="text-[10.5px] text-slate-500 truncate mt-1">
                        {acceptanceTemplateName || 'Chưa chọn file .docx'}
                      </span>
                      <input
                        type="file"
                        accept=".docx"
                        onChange={(e) => handleUploadDocxTemplate(e, 'acceptance')}
                        className="hidden"
                      />
                    </label>
                  </div>

                  <button
                    type="button"
                    onClick={handleFixCurrentTemplateToLibrary}
                    className="mt-2 w-full py-2 px-3 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-bold shadow-xs transition-colors flex items-center justify-center gap-1.5"
                  >
                    <Pin className="w-3.5 h-3.5 text-amber-400" />
                    <span>Fix & Lưu cố định bộ mẫu này cho toàn công ty</span>
                  </button>

                  {detectedPlaceholders.length > 0 && (
                    <div className="mt-2 flex flex-wrap items-center gap-1">
                      <span className="text-[10.5px] font-medium text-slate-500">
                        Đã nhận diện {detectedPlaceholders.length} biến XML:
                      </span>
                      {detectedPlaceholders.slice(0, 6).map((ph) => (
                        <span
                          key={ph}
                          className="px-1.5 py-0.2 bg-slate-200/80 text-slate-700 rounded text-[10px] font-mono"
                        >
                          {`{${ph}}`}
                        </span>
                      ))}
                      {detectedPlaceholders.length > 6 && (
                        <span className="text-[10px] text-slate-500">+{detectedPlaceholders.length - 6} biến khác</span>
                      )}
                    </div>
                  )}
                </div>

                <div className="pt-3 border-t border-slate-200">
                  <div className="flex items-center justify-between mb-1.5">
                    <span className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                      <Sparkles className="w-3.5 h-3.5 text-indigo-600" />
                      Chứng từ tham chiếu (Báo giá / Đề xuất mua hàng)
                    </span>
                  </div>

                  <label className="flex flex-col items-center justify-center p-3.5 rounded-xl border-2 border-dashed border-indigo-300 bg-indigo-50/50 hover:bg-indigo-50 cursor-pointer transition-all text-center">
                    <Upload className="w-5 h-5 text-indigo-600 mb-1" />
                    <span className="text-xs font-bold text-indigo-950">
                      Upload Ảnh chụp (.jpg, .png, .webp) hoặc PDF Báo giá nhiều trang
                    </span>
                    <span className="text-[11px] text-slate-600 mt-0.5">
                      Gemini AI sẽ tự động bóc tách JSON, điền vào Hợp đồng & kiểm tra cộng nhầm
                    </span>
                    <input
                      type="file"
                      accept=".jpg,.jpeg,.png,.webp,.pdf"
                      onChange={handleQuotationFileUpload}
                      className="hidden"
                    />
                  </label>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2 mt-2.5">
                    <button
                      type="button"
                      onClick={() => triggerSimulatedScenario('error_demo')}
                      className="flex items-center justify-center gap-1.5 px-2.5 py-2 rounded-lg bg-amber-50 hover:bg-amber-100 text-amber-900 border border-amber-300 text-[11px] font-semibold transition-colors"
                    >
                      <FileWarning className="w-3.5 h-3.5 text-amber-600 shrink-0" />
                      <span>Báo giá mẫu (Có lỗi cộng nhầm)</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => triggerSimulatedScenario('clean_demo')}
                      className="flex items-center justify-center gap-1.5 px-2.5 py-2 rounded-lg bg-emerald-50 hover:bg-emerald-100 text-emerald-900 border border-emerald-300 text-[11px] font-semibold transition-colors"
                    >
                      <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                      <span>Báo giá mẫu (Chuẩn khớp 100%)</span>
                    </button>
                  </div>

                  {ocrState.error && (
                    <div className="mt-2 p-2.5 rounded-lg bg-rose-50 border border-rose-200 text-[11px] text-rose-800">
                      {ocrState.error}
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>

          {/* KHỐI 1B: BẢNG CHECKLIST KIỂM TRA NỘI TẠI & ĐỐI CHIẾU CHÉO */}
          <div className="border border-slate-200 rounded-xl overflow-hidden shadow-sm">
            <button
              onClick={() => setLeftSectionOpen((p) => ({ ...p, audit: !p.audit }))}
              className="w-full flex items-center justify-between px-3.5 py-2.5 bg-slate-800 text-white text-xs font-bold uppercase tracking-wider"
            >
              <span className="flex items-center gap-2">
                <Calculator className="w-4 h-4 text-amber-400" />
                2. Checklist Đối chiếu chéo & Kiểm toán ({summaryCounts.errorsCount} Lỗi / {summaryCounts.warningsCount} Lưu ý)
              </span>
              {leftSectionOpen.audit ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
            </button>

            {leftSectionOpen.audit && (
              <div className="p-3 bg-white space-y-2 max-h-80 overflow-y-auto">
                <div className="grid grid-cols-3 gap-2 mb-2">
                  <div className="p-2 rounded-lg bg-rose-50 border border-rose-200 text-center">
                    <div className="text-base font-extrabold text-rose-700">{summaryCounts.errorsCount}</div>
                    <div className="text-[10.5px] font-semibold text-rose-800">Lỗi nghiêm trọng</div>
                  </div>
                  <div className="p-2 rounded-lg bg-amber-50 border border-amber-200 text-center">
                    <div className="text-base font-extrabold text-amber-700">{summaryCounts.warningsCount}</div>
                    <div className="text-[10.5px] font-semibold text-amber-800">Cảnh báo Báo giá</div>
                  </div>
                  <div className="p-2 rounded-lg bg-emerald-50 border border-emerald-200 text-center">
                    <div className="text-base font-extrabold text-emerald-700">{summaryCounts.passCount}</div>
                    <div className="text-[10.5px] font-semibold text-emerald-800">Hạng mục Đạt</div>
                  </div>
                </div>

                {auditResults.map((item) => (
                  <div
                    key={item.id}
                    className={`p-2.5 rounded-lg border text-xs transition-all ${
                      item.severity === 'error'
                        ? 'bg-rose-50/90 border-rose-200 text-rose-950'
                        : item.severity === 'warning'
                        ? 'bg-amber-50/90 border-amber-200 text-amber-950'
                        : 'bg-emerald-50/50 border-emerald-200/80 text-emerald-950'
                    }`}
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="flex items-start gap-2">
                        {item.severity === 'error' ? (
                          <XCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                        ) : item.severity === 'warning' ? (
                          <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                        ) : (
                          <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                        )}
                        <div>
                          <div className="font-bold flex flex-wrap items-center gap-1.5">
                            <span>{item.title}</span>
                            <span className="px-1.5 py-0.2 text-[9.5px] uppercase rounded bg-white/80 border border-current/20 font-semibold">
                              {item.category}
                            </span>
                          </div>
                          <p className="text-[11.5px] opacity-90 mt-0.5 leading-snug">{item.message}</p>
                        </div>
                      </div>
                    </div>

                    {item.severity !== 'pass' && (
                      <div className="flex items-center gap-2 mt-2 pl-6">
                        <button
                          type="button"
                          onClick={() => jumpToField(item.fieldKey)}
                          className="px-2 py-0.5 rounded bg-white hover:bg-slate-100 border border-slate-300 text-slate-800 text-[10.5px] font-semibold"
                        >
                          Nhảy tới ô sửa
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            startPinNoteForField(
                              item.fieldKey,
                              `Giải trình mục "${item.title}": Đã kiểm tra với NCC, thống nhất hướng xử lý...`
                            )
                          }
                          className="px-2 py-0.5 rounded bg-indigo-600 hover:bg-indigo-500 text-white text-[10.5px] font-semibold inline-flex items-center gap-1"
                        >
                          <Pin className="w-2.5 h-2.5" />
                          Gắn Note giải trình
                        </button>
                      </div>
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>

          {/* KHỐI 1C: FORM NHẬP LIỆU */}
          <div className="border border-slate-200 rounded-xl overflow-hidden shadow-sm">
            <button
              onClick={() => setLeftSectionOpen((p) => ({ ...p, form: !p.form }))}
              className="w-full flex items-center justify-between px-3.5 py-2.5 bg-slate-800 text-white text-xs font-bold uppercase tracking-wider"
            >
              <span className="flex items-center gap-2">
                <FileSpreadsheet className="w-4 h-4 text-emerald-400" />
                3. Dữ liệu Hợp đồng & Nghiệm thu (Đồng bộ thời gian thực)
              </span>
              {leftSectionOpen.form ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
            </button>

            {leftSectionOpen.form && (
              <div className="p-3.5 space-y-4 bg-white text-xs">
                <div className="space-y-2.5">
                  <div className="font-bold text-slate-800 uppercase text-[11px] tracking-wider flex items-center gap-1.5 border-b border-slate-100 pb-1">
                    <Calendar className="w-3.5 h-3.5 text-indigo-600" />
                    Số hiệu & Trình tự Thời gian
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Số Hợp đồng {`{so_hop_dong}`}</label>
                      <input
                        ref={(el) => (fieldRefs.current.so_hop_dong = el)}
                        type="text"
                        value={formData.so_hop_dong}
                        onChange={(e) => updateField('so_hop_dong', e.target.value)}
                        className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300 focus:ring-2 focus:ring-indigo-500 outline-none"
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1 flex items-center justify-between">
                        <span>Số Báo giá {`{so_bao_gia}`}</span>
                        {fieldErrorMap.so_bao_gia && (
                          <span className="text-[10px] text-amber-700 font-bold">Lệch BG</span>
                        )}
                      </label>
                      <input
                        ref={(el) => (fieldRefs.current.so_bao_gia = el)}
                        type="text"
                        value={formData.so_bao_gia}
                        onChange={(e) => updateField('so_bao_gia', e.target.value)}
                        className={`w-full px-2.5 py-1.5 rounded-lg border outline-none ${
                          fieldErrorMap.so_bao_gia
                            ? 'border-amber-500 bg-amber-50'
                            : 'border-slate-300 focus:ring-2 focus:ring-indigo-500'
                        }`}
                      />
                    </div>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-2">
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Ngày Báo giá</label>
                      <input
                        type="date"
                        value={formData.ngay_bao_gia}
                        onChange={(e) => updateField('ngay_bao_gia', e.target.value)}
                        className="w-full px-2 py-1.5 rounded-lg border border-slate-300"
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Ngày ký HĐ</label>
                      <input
                        ref={(el) => (fieldRefs.current.ngay_ky = el)}
                        type="date"
                        value={formData.ngay_ky}
                        onChange={(e) => updateField('ngay_ky', e.target.value)}
                        className={`w-full px-2 py-1.5 rounded-lg border ${
                          fieldErrorMap.ngay_ky ? 'border-rose-500 bg-rose-50 text-rose-900 font-semibold' : 'border-slate-300'
                        }`}
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Ngày Nghiệm thu</label>
                      <input
                        ref={(el) => (fieldRefs.current.ngay_nghiem_thu = el)}
                        type="date"
                        value={formData.ngay_nghiem_thu}
                        onChange={(e) => updateField('ngay_nghiem_thu', e.target.value)}
                        className={`w-full px-2 py-1.5 rounded-lg border ${
                          fieldErrorMap.ngay_nghiem_thu
                            ? 'border-rose-500 bg-rose-50 text-rose-900 font-semibold'
                            : 'border-slate-300'
                        }`}
                      />
                    </div>
                  </div>
                </div>

                <div className="space-y-2.5 pt-2 border-t border-slate-100">
                  <div className="font-bold text-slate-800 uppercase text-[11px] tracking-wider flex items-center gap-1.5">
                    <Building2 className="w-3.5 h-3.5 text-indigo-600" />
                    Pháp nhân Nhà cung cấp (Tự động đối chiếu Báo giá)
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1 flex items-center justify-between">
                      <span>Tên Công ty NCC {`{ten_cong_ty}`}</span>
                      {fieldErrorMap.ten_cong_ty && (
                        <span className="px-1.5 py-0.2 bg-rose-100 text-rose-700 rounded text-[10px] font-bold">
                          Lệch tên pháp nhân!
                        </span>
                      )}
                    </label>
                    <input
                      ref={(el) => (fieldRefs.current.ten_cong_ty = el)}
                      type="text"
                      value={formData.ten_cong_ty}
                      onChange={(e) => updateField('ten_cong_ty', e.target.value)}
                      className={`w-full px-2.5 py-1.5 rounded-lg border outline-none ${
                        fieldErrorMap.ten_cong_ty
                          ? 'border-rose-500 bg-rose-50 text-rose-900 font-semibold'
                          : 'border-slate-300 focus:ring-2 focus:ring-indigo-500'
                      }`}
                    />
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1 flex items-center justify-between">
                        <span>Mã số thuế {`{ma_so_thue}`}</span>
                        {fieldErrorMap.ma_so_thue && (
                          <span className="px-1.5 py-0.2 bg-rose-100 text-rose-700 rounded text-[10px] font-bold">
                            Lỗi MST
                          </span>
                        )}
                      </label>
                      <input
                        ref={(el) => (fieldRefs.current.ma_so_thue = el)}
                        type="text"
                        value={formData.ma_so_thue}
                        onChange={(e) => updateField('ma_so_thue', e.target.value)}
                        placeholder="VD: 0108945623"
                        className={`w-full px-2.5 py-1.5 rounded-lg border outline-none ${
                          fieldErrorMap.ma_so_thue
                            ? 'border-rose-500 bg-rose-50 text-rose-900 font-semibold'
                            : 'border-slate-300 focus:ring-2 focus:ring-indigo-500'
                        }`}
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Đại diện Bên B</label>
                      <input
                        type="text"
                        value={formData.dai_dien_ncc}
                        onChange={(e) => updateField('dai_dien_ncc', e.target.value)}
                        className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">Địa chỉ trụ sở NCC {`{dia_chi_ncc}`}</label>
                    <input
                      type="text"
                      value={formData.dia_chi_ncc}
                      onChange={(e) => updateField('dia_chi_ncc', e.target.value)}
                      className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300"
                    />
                  </div>
                </div>

                <div className="space-y-2.5 pt-2 border-t border-slate-100">
                  <div className="flex items-center justify-between">
                    <span className="font-bold text-slate-800 uppercase text-[11px] tracking-wider">
                      Bảng hàng hóa {`{#bang_hang_hoa}`}
                    </span>
                    <label className="inline-flex items-center gap-1.5 text-[11px] font-medium text-slate-600 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={autoCalcTotals}
                        onChange={(e) => setAutoCalcTotals(e.target.checked)}
                        className="rounded text-indigo-600"
                      />
                      Tự tính SL × Đơn giá
                    </label>
                  </div>

                  <div className="space-y-2.5">
                    {formData.bang_hang_hoa.map((item, idx) => {
                      const rowKey = `bang_hang_hoa_${idx}`;
                      const rowErr = fieldErrorMap[rowKey];
                      return (
                        <div
                          key={item.id || idx}
                          ref={(el) => (fieldRefs.current[rowKey] = el)}
                          className={`p-2.5 rounded-lg border space-y-2 ${
                            rowErr?.severity === 'error'
                              ? 'border-rose-400 bg-rose-50/60'
                              : rowErr?.severity === 'warning'
                              ? 'border-amber-400 bg-amber-50/60'
                              : 'border-slate-200 bg-slate-50/70'
                          }`}
                        >
                          <div className="flex items-center justify-between gap-2">
                            <span className="font-bold text-slate-800">Dòng #{idx + 1}</span>
                            <div className="flex items-center gap-1.5">
                              {rowErr && (
                                <span className="px-1.5 py-0.2 bg-rose-600 text-white rounded text-[10px] font-bold">
                                  Đang lệch Báo giá
                                </span>
                              )}
                              <button
                                type="button"
                                onClick={() => startPinNoteForField(rowKey)}
                                className="p-1 text-indigo-600 hover:bg-indigo-100 rounded"
                                title="Ghim Note vào dòng hàng này"
                              >
                                <Pin className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => removeLineItem(idx)}
                                className="p-1 text-slate-400 hover:text-rose-600 rounded"
                                title="Xóa dòng"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </div>

                          <input
                            type="text"
                            value={item.ten_hang}
                            onChange={(e) => updateLineItem(idx, 'ten_hang', e.target.value)}
                            placeholder="Tên hàng hóa / dịch vụ"
                            className="w-full px-2 py-1 rounded border border-slate-300 bg-white"
                          />

                          <div className="grid grid-cols-4 gap-1.5">
                            <div>
                              <label className="text-[10px] text-slate-500 block">ĐVT</label>
                              <input
                                type="text"
                                value={item.dvt}
                                onChange={(e) => updateLineItem(idx, 'dvt', e.target.value)}
                                className="w-full px-2 py-1 rounded border border-slate-300 bg-white"
                              />
                            </div>
                            <div>
                              <label className="text-[10px] text-slate-500 block">SL</label>
                              <input
                                type="number"
                                value={item.so_luong}
                                onChange={(e) => updateLineItem(idx, 'so_luong', e.target.value)}
                                className="w-full px-2 py-1 rounded border border-slate-300 bg-white text-right"
                              />
                            </div>
                            <div>
                              <label className="text-[10px] text-slate-500 block">Đơn giá</label>
                              <input
                                type="number"
                                value={item.don_gia}
                                onChange={(e) => updateLineItem(idx, 'don_gia', e.target.value)}
                                className="w-full px-2 py-1 rounded border border-slate-300 bg-white text-right"
                              />
                            </div>
                            <div>
                              <label className="text-[10px] text-slate-500 block">Thành tiền</label>
                              <input
                                type="number"
                                value={item.thanh_tien}
                                onChange={(e) => updateLineItem(idx, 'thanh_tien', e.target.value)}
                                className="w-full px-2 py-1 rounded border border-slate-300 bg-white text-right font-semibold"
                              />
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>

                  <button
                    type="button"
                    onClick={addLineItem}
                    className="w-full py-1.5 rounded-lg border border-dashed border-slate-300 hover:border-indigo-500 text-indigo-700 font-semibold inline-flex items-center justify-center gap-1 bg-slate-50"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Thêm dòng hàng hóa
                  </button>
                </div>

                <div className="space-y-2.5 pt-2 border-t border-slate-100">
                  <div className="grid grid-cols-3 gap-2">
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Trước thuế</label>
                      <input
                        ref={(el) => (fieldRefs.current.gia_tri_truoc_thue = el)}
                        type="number"
                        value={formData.gia_tri_truoc_thue}
                        onChange={(e) => updateField('gia_tri_truoc_thue', Number(e.target.value) || 0)}
                        className={`w-full px-2 py-1.5 rounded-lg border text-right font-medium ${
                          fieldErrorMap.gia_tri_truoc_thue ? 'border-rose-500 bg-rose-50' : 'border-slate-300'
                        }`}
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">% VAT</label>
                      <input
                        ref={(el) => (fieldRefs.current.thue_vat_phan_tram = el)}
                        type="number"
                        value={formData.thue_vat_phan_tram}
                        onChange={(e) => updateField('thue_vat_phan_tram', Number(e.target.value) || 0)}
                        className={`w-full px-2 py-1.5 rounded-lg border text-right font-medium ${
                          fieldErrorMap.thue_vat_phan_tram ? 'border-rose-500 bg-rose-50' : 'border-slate-300'
                        }`}
                      />
                    </div>
                    <div>
                      <label className="block font-semibold text-slate-700 mb-1">Tiền VAT</label>
                      <input
                        type="number"
                        value={formData.tien_thue_vat}
                        onChange={(e) => updateField('tien_thue_vat', Number(e.target.value) || 0)}
                        className="w-full px-2 py-1.5 rounded-lg border border-slate-300 text-right font-medium"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="block font-bold text-slate-800 mb-1 flex items-center justify-between">
                      <span>TỔNG GIÁ TRỊ HỢP ĐỒNG SAU THUẾ {`{gia_tri_hd}`}</span>
                      {fieldErrorMap.gia_tri_hd && (
                        <span className="px-1.5 py-0.2 bg-rose-600 text-white rounded text-[10px] font-bold">
                          Lệch so với Báo giá!
                        </span>
                      )}
                    </label>
                    <input
                      ref={(el) => (fieldRefs.current.gia_tri_hd = el)}
                      type="number"
                      value={formData.gia_tri_hd}
                      onChange={(e) => updateField('gia_tri_hd', Number(e.target.value) || 0)}
                      className={`w-full px-3 py-2 rounded-lg border text-right text-sm font-extrabold outline-none ${
                        fieldErrorMap.gia_tri_hd
                          ? 'border-rose-500 bg-rose-50 text-rose-900'
                          : 'border-slate-300 bg-slate-50 text-slate-900 focus:ring-2 focus:ring-indigo-500'
                      }`}
                    />
                  </div>

                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <label className="font-semibold text-slate-700">Số tiền bằng chữ {`{so_tien_bang_chu}`}</label>
                      <button
                        type="button"
                        onClick={() => updateField('so_tien_bang_chu', numberToVietnameseWords(formData.gia_tri_hd))}
                        className="text-[11px] font-semibold text-indigo-600 hover:underline inline-flex items-center gap-1"
                      >
                        <RefreshCw className="w-3 h-3" />
                        Đọc tự động chuẩn kế toán
                      </button>
                    </div>
                    <textarea
                      ref={(el) => (fieldRefs.current.so_tien_bang_chu = el)}
                      rows={2}
                      value={formData.so_tien_bang_chu}
                      onChange={(e) => updateField('so_tien_bang_chu', e.target.value)}
                      className={`w-full px-2.5 py-1.5 rounded-lg border outline-none ${
                        fieldErrorMap.so_tien_bang_chu
                          ? 'border-rose-500 bg-rose-50 text-rose-900 font-medium'
                          : 'border-slate-300 focus:ring-2 focus:ring-indigo-500'
                      }`}
                    />
                  </div>

                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Điều khoản Bảo hành & Thanh toán {`{dieu_khoan_bao_hanh}`}
                    </label>
                    <textarea
                      ref={(el) => (fieldRefs.current.dieu_khoan_bao_hanh = el)}
                      rows={2}
                      value={formData.dieu_khoan_bao_hanh}
                      onChange={(e) => updateField('dieu_khoan_bao_hanh', e.target.value)}
                      className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300"
                    />
                  </div>

                  {customPlaceholderKeys.length > 0 && (
                    <div className="pt-3 border-t border-dashed border-indigo-200 space-y-2">
                      <div className="font-bold text-indigo-800 text-[11px] uppercase">
                        Biến tùy chỉnh phát hiện từ file .docx của bạn:
                      </div>
                      {customPlaceholderKeys.map((cKey) => (
                        <div key={cKey}>
                          <label className="block font-semibold text-slate-700 mb-1">{`{${cKey}}`}</label>
                          <input
                            type="text"
                            value={formData.custom_fields[cKey] || ''}
                            onChange={(e) =>
                              setFormData((prev) => ({
                                ...prev,
                                custom_fields: { ...prev.custom_fields, [cKey]: e.target.value }
                              }))
                            }
                            placeholder={`Nhập giá trị cho {${cKey}}`}
                            className="w-full px-2.5 py-1.5 rounded-lg border border-indigo-300 bg-indigo-50/30"
                          />
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            )}
          </div>
        </section>

        {/* CỘT 2 (GIỮA - 5/12) */}
        <section
          className={`${
            mobilePane === 'middle' ? 'flex' : 'hidden'
          } lg:flex lg:col-span-5 flex-col bg-slate-200/75 lg:h-[calc(100vh-60px)] overflow-hidden`}
        >
          <div className="bg-white border-b border-slate-200 px-3.5 py-2.5 flex flex-wrap items-center justify-between gap-2 shrink-0">
            <div className="inline-flex rounded-lg bg-slate-100 p-1 border border-slate-200">
              <button
                type="button"
                onClick={() => setPreviewMode('contract')}
                className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-all ${
                  previewMode === 'contract' ? 'bg-slate-900 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Hợp đồng Kinh tế
              </button>
              <button
                type="button"
                onClick={() => setPreviewMode('acceptance')}
                className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-all ${
                  previewMode === 'acceptance'
                    ? 'bg-emerald-700 text-white shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                BB Nghiệm thu
              </button>
              <button
                type="button"
                onClick={() => setPreviewMode('quotation')}
                className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-all ${
                  previewMode === 'quotation' ? 'bg-amber-700 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Báo giá gốc
              </button>
              <button
                type="button"
                onClick={() => setPreviewMode('split')}
                className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-md text-xs font-semibold transition-all ${
                  previewMode === 'split' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <SplitSquareHorizontal className="w-3.5 h-3.5" />
                <span>Song song</span>
              </button>
            </div>

            <label className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={highlightAutoFilled}
                onChange={(e) => setHighlightAutoFilled(e.target.checked)}
                className="rounded text-amber-500"
              />
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-sm bg-yellow-200 border border-yellow-400 inline-block" />
                Highlight vùng tự điền
              </span>
            </label>
          </div>

          <div className="bg-slate-100 border-b border-slate-200 px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600 shrink-0">
            <div className="flex flex-wrap items-center gap-3">
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-full bg-yellow-300 border border-yellow-500" />
                Vừa tự điền từ AI
              </span>
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-full bg-rose-500" />
                Đang lệch Báo giá / Sai logic
              </span>
              <span className="inline-flex items-center gap-1">
                <span className="w-2.5 h-2.5 rounded-full bg-indigo-600" />
                Có ghim Note kiểm duyệt
              </span>
            </div>
            <span className="italic hidden sm:inline">Mẹo: Click vào bất kỳ số liệu nào trên văn bản để ghim Note</span>
          </div>

          <div className="flex-1 overflow-y-auto p-4 sm:p-5">
            {previewMode === 'contract' && renderDocumentPaper('contract')}
            {previewMode === 'acceptance' && renderDocumentPaper('acceptance')}
            {previewMode === 'quotation' && renderOriginalQuotationViewer()}
            {previewMode === 'split' && (
              <div className="space-y-5">
                <div>
                  <div className="text-xs font-bold uppercase tracking-wider text-amber-900 bg-amber-100 border border-amber-300 px-3 py-1.5 rounded-t-lg flex items-center justify-between">
                    <span>[A] Chứng từ Báo giá gốc của Nhà cung cấp (Baseline)</span>
                    <span>Số BG: {baselineQuotation?.so_bao_gia}</span>
                  </div>
                  {renderOriginalQuotationViewer()}
                </div>
                <div>
                  <div className="text-xs font-bold uppercase tracking-wider text-indigo-900 bg-indigo-100 border border-indigo-300 px-3 py-1.5 rounded-t-lg flex items-center justify-between">
                    <span>[B] Bản dự thảo Hợp đồng Kinh tế (Tự động bôi đỏ điểm lệch)</span>
                    <span>Số HĐ: {formData.so_hop_dong}</span>
                  </div>
                  {renderDocumentPaper('contract')}
                </div>
              </div>
            )}
          </div>
        </section>

        {/* CỘT 3 (PHẢI - 3/12) */}
        <section
          className={`${
            mobilePane === 'right' ? 'flex' : 'hidden'
          } lg:flex lg:col-span-3 flex-col bg-white lg:h-[calc(100vh-60px)] overflow-hidden`}
        >
          <div className="bg-slate-800 text-white px-4 py-2.5 flex items-center justify-between shrink-0">
            <div className="flex items-center gap-2">
              <Pin className="w-4 h-4 text-amber-400" />
              <span className="text-xs font-bold uppercase tracking-wider">
                Note Kiểm duyệt ({notes.filter((n) => !n.resolved).length} mở / {notes.length} tổng)
              </span>
            </div>
            {selectedFieldFilter !== 'all' && (
              <button
                type="button"
                onClick={() => setSelectedFieldFilter('all')}
                className="text-[10.5px] px-2 py-0.5 rounded bg-slate-700 hover:bg-slate-600 text-sky-300 font-semibold"
              >
                Bỏ lọc trường
              </button>
            )}
          </div>

          <form onSubmit={handleAddPinNote} className="p-3.5 bg-slate-50 border-b border-slate-200 space-y-2.5 shrink-0">
            <div className="flex items-center justify-between">
              <span className="text-[11px] font-bold uppercase text-slate-700 flex items-center gap-1.5">
                <MessageSquarePlus className="w-3.5 h-3.5 text-indigo-600" />
                Ghim ghi chú vào trường / điều khoản
              </span>
            </div>

            <div>
              <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                Trường thông tin / Điều khoản gắn Note:
              </label>
              <select
                value={newNote.fieldKey}
                onChange={(e) => setNewNote((p) => ({ ...p, fieldKey: e.target.value }))}
                className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-800 outline-none focus:ring-2 focus:ring-indigo-500"
              >
                {FIELD_OPTIONS_FOR_NOTES.map((opt) => (
                  <option key={opt.key} value={opt.key}>
                    {opt.label}
                  </option>
                ))}
                {formData.bang_hang_hoa.map((it, idx) => {
                  const key = `bang_hang_hoa_${idx}`;
                  const exists = FIELD_OPTIONS_FOR_NOTES.some((o) => o.key === key);
                  if (exists) return null;
                  return (
                    <option key={key} value={key}>
                      Dòng hàng #{idx + 1} ({it.ten_hang.slice(0, 28)}...)
                    </option>
                  );
                })}
              </select>
            </div>

            <div className="grid grid-cols-2 gap-2">
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">Bộ phận duyệt</label>
                <select
                  value={newNote.role}
                  onChange={(e) => setNewNote((p) => ({ ...p, role: e.target.value }))}
                  className="w-full px-2 py-1.5 rounded-lg border border-slate-300 bg-white text-xs font-medium"
                >
                  <option value="Mua hàng">Mua hàng</option>
                  <option value="Kế toán">Kế toán</option>
                  <option value="Pháp chế">Pháp chế</option>
                  <option value="Giám đốc">Giám đốc</option>
                </select>
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">Người ghi chú</label>
                <input
                  type="text"
                  value={newNote.author}
                  onChange={(e) => setNewNote((p) => ({ ...p, author: e.target.value }))}
                  placeholder="Họ tên người duyệt"
                  className="w-full px-2 py-1.5 rounded-lg border border-slate-300 bg-white text-xs"
                />
              </div>
            </div>

            <div>
              <textarea
                ref={noteInputRef}
                rows={2}
                value={newNote.content}
                onChange={(e) => setNewNote((p) => ({ ...p, content: e.target.value }))}
                placeholder='VD: "Đã check lại đơn giá với NCC, chấp nhận lệch 50k" hoặc "Bổ sung điều khoản bảo hành 12 tháng"...'
                className="w-full px-2.5 py-1.5 rounded-lg border border-slate-300 bg-white text-xs outline-none focus:ring-2 focus:ring-indigo-500"
              />
            </div>

            <button
              type="submit"
              className="w-full py-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-bold shadow-sm transition-colors flex items-center justify-center gap-1.5"
            >
              <Pin className="w-3.5 h-3.5" />
              Ghim Note kiểm duyệt
            </button>
          </form>

          <div className="px-3.5 py-2 bg-white border-b border-slate-200 flex items-center justify-between gap-1 shrink-0">
            <div className="flex items-center gap-1">
              {[
                { id: 'all', label: `Tất cả (${notes.length})` },
                { id: 'open', label: `Chờ xử lý (${notes.filter((n) => !n.resolved).length})` },
                { id: 'resolved', label: `Đã xử lý (${notes.filter((n) => n.resolved).length})` }
              ].map((tab) => (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setNoteFilter(tab.id)}
                  className={`px-2 py-1 rounded text-[11px] font-semibold transition-colors ${
                    noteFilter === tab.id
                      ? 'bg-slate-900 text-white'
                      : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </div>
          </div>

          <div className="flex-1 overflow-y-auto p-3.5 space-y-2.5 bg-slate-50/40">
            {filteredNotes.length === 0 ? (
              <div className="text-center py-8 px-4 text-slate-400 text-xs">
                <Pin className="w-7 h-7 mx-auto mb-2 opacity-40" />
                <p>Chưa có ghi chú nào trong mục lọc này.</p>
                <p className="mt-1 text-[11px]">Click vào bất kỳ trường dữ liệu nào ở văn bản giữa để gắn Note.</p>
              </div>
            ) : (
              filteredNotes.map((note) => (
                <div
                  key={note.id}
                  className={`p-3 rounded-xl border transition-all shadow-sm ${
                    note.resolved
                      ? 'bg-slate-50/80 border-slate-200 opacity-75'
                      : 'bg-white border-indigo-200/90 ring-1 ring-indigo-500/10'
                  }`}
                >
                  <div className="flex items-start justify-between gap-2 mb-1.5">
                    <span
                      className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${
                        ROLE_STYLES[note.role] || 'bg-slate-100 text-slate-700 border-slate-200'
                      }`}
                    >
                      {note.role}
                    </span>
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => toggleResolveNote(note.id)}
                        className={`px-2 py-0.5 rounded text-[10.5px] font-bold inline-flex items-center gap-1 border transition-colors ${
                          note.resolved
                            ? 'bg-emerald-100 text-emerald-800 border-emerald-300'
                            : 'bg-slate-100 hover:bg-emerald-50 text-slate-700 hover:text-emerald-700 border-slate-300'
                        }`}
                        title="Đánh dấu Đã xử lý (Resolved)"
                      >
                        <Check className="w-3 h-3" />
                        {note.resolved ? 'Đã xử lý' : 'Xong'}
                      </button>
                      <button
                        type="button"
                        onClick={() => deleteNote(note.id)}
                        className="p-1 text-slate-400 hover:text-rose-600 rounded"
                        title="Xóa Note"
                      >
                        <Trash2 className="w-3 h-3" />
                      </button>
                    </div>
                  </div>

                  <button
                    type="button"
                    onClick={() => jumpToField(note.fieldKey)}
                    className="text-[11px] font-bold text-indigo-700 hover:underline flex items-center gap-1 mb-1 text-left"
                  >
                    <Pin className="w-3 h-3 shrink-0" />
                    <span>{note.fieldLabel}</span>
                  </button>

                  <p className={`text-xs leading-relaxed ${note.resolved ? 'line-through text-slate-500' : 'text-slate-800'}`}>
                    {note.content}
                  </p>

                  <div className="mt-2 pt-1.5 border-t border-slate-100 flex items-center justify-between text-[10.5px] text-slate-500">
                    <span className="font-semibold text-slate-700">{note.author}</span>
                    <span>{note.timestamp}</span>
                  </div>
                </div>
              ))
            )}
          </div>
        </section>
      </main>

      {/* MODAL 1: CÀI ĐẶT GEMINI API */}
      {showApiModal && (
        <div className="fixed inset-0 z-50 bg-slate-950/65 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-2xl w-full overflow-hidden">
            <div className="bg-slate-900 text-white px-5 py-3.5 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Key className="w-4 h-4 text-sky-400" />
                <h3 className="font-bold text-sm">Cấu hình Gemini API & Kiến trúc Bảo mật Enterprise</h3>
              </div>
              <button
                type="button"
                onClick={() => setShowApiModal(false)}
                className="text-slate-400 hover:text-white text-xs font-bold px-2 py-1"
              >
                Đóng ✕
              </button>
            </div>

            <div className="p-5 space-y-4 text-xs text-slate-700 max-h-[80vh] overflow-y-auto">
              <div className="p-3 rounded-xl bg-sky-50 border border-sky-200 text-sky-950">
                <p className="font-bold mb-1">Chế độ chạy thử nghiệm (Client-side Sandbox):</p>
                <p>
                  Hệ thống sử dụng mặc định model <strong>gemini-2.5-flash</strong> với Structured JSON Outputs.
                  Khi chạy trên tên miền riêng (Vercel/Netlify), bạn nhập <code>GEMINI_API_KEY</code> tại đây để sử dụng AI OCR:
                </p>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-bold text-slate-800 mb-1">Model AI OCR & Extraction</label>
                  <select
                    value={selectedModel}
                    onChange={(e) => setSelectedModel(e.target.value)}
                    className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white font-semibold"
                  >
                    <option value="gemini-2.5-flash">gemini-2.5-flash (Khuyên dùng - Nhanh & Chuẩn JSON)</option>
                    <option value="gemini-2.5-pro">gemini-2.5-pro (Chứng từ phức tạp / Chữ viết tay)</option>
                  </select>
                </div>
                <div>
                  <label className="block font-bold text-slate-800 mb-1">GEMINI_API_KEY</label>
                  <input
                    type="password"
                    value={customApiKey}
                    onChange={(e) => setCustomApiKey(e.target.value)}
                    placeholder="AIzaSy..."
                    className="w-full px-3 py-2 rounded-lg border border-slate-300 font-mono"
                  />
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between mb-1">
                  <span className="font-bold text-slate-800 flex items-center gap-1.5">
                    <Code2 className="w-4 h-4 text-indigo-600" />
                    Kiến trúc lớp Backend API Proxy bảo mật (Node.js / Next.js Route Handler)
                  </span>
                </div>
                <pre className="bg-slate-900 text-slate-100 p-3 rounded-xl text-[11px] font-mono overflow-x-auto leading-relaxed">
{`// app/api/extract-quotation/route.ts (Bảo mật tuyệt đối GEMINI_API_KEY trên Server)
import { GoogleGenAI } from "@google/genai";

export async function POST(req: Request) {
  const { base64File, mimeType } = await req.json();
  const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

  const response = await ai.models.generateContent({
    model: "gemini-2.5-flash",
    contents: [
      { inlineData: { data: base64File, mimeType } },
      "Trích xuất chính xác báo giá sang JSON theo Schema kế toán."
    ],
    config: {
      responseMimeType: "application/json",
      responseSchema: { /* QuotationSchema */ }
    }
  });
  return Response.json(JSON.parse(response.text));
}`}
                </pre>
              </div>
            </div>

            <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  setShowApiModal(false);
                  showToast('Đã lưu cấu hình Gemini API!', 'success');
                }}
                className="px-4 py-2 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-bold"
              >
                Lưu cấu hình & Đóng
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 3: LƯU HỒ SƠ TRỰC TUYẾN & GOOGLE DRIVE */}
      {showCloudDriveModal && (
        <div className="fixed inset-0 z-50 bg-slate-950/65 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 max-w-3xl w-full overflow-hidden flex flex-col max-h-[92vh]">
            <div className="bg-slate-900 text-white px-5 py-3.5 flex items-center justify-between">
              <div className="flex items-center gap-2">
                <Cloud className="w-5 h-5 text-sky-400" />
                <div>
                  <h3 className="font-bold text-sm">Lưu trữ Trực tuyến, Chia sẻ Link Duyệt & Kết nối Google Drive</h3>
                  <p className="text-[11px] text-slate-400">
                    Đồng bộ hồ sơ theo thời gian thực giữa người soạn thảo và người phê duyệt • Tự động lưu thư mục Google Drive
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowCloudDriveModal(false)}
                className="text-slate-400 hover:text-white text-xs font-bold px-2 py-1"
              >
                Đóng ✕
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-5 text-xs text-slate-700">
              <div className="p-4 rounded-xl border border-sky-200 bg-sky-50/50 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-bold text-slate-900 text-sm flex items-center gap-2">
                    <Share2 className="w-4 h-4 text-sky-600" />
                    1. Lưu trực tuyến & Gửi đường link kiểm duyệt cho bạn
                  </div>
                  <span
                    className={`px-2.5 py-0.5 rounded-full text-[11px] font-bold border ${
                      caseStatus === 'approved'
                        ? 'bg-emerald-100 text-emerald-800 border-emerald-300'
                        : caseStatus === 'pending_review'
                        ? 'bg-amber-100 text-amber-800 border-amber-300'
                        : 'bg-slate-200 text-slate-700 border-slate-300'
                    }`}
                  >
                    {caseStatus === 'approved'
                      ? 'Đã phê duyệt trình ký'
                      : caseStatus === 'pending_review'
                      ? 'Đang chờ sếp / Kế toán duyệt'
                      : 'Bản nháp đang soạn'}
                  </span>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    disabled={isSavingCloud}
                    onClick={() => handleSaveAndShareOnline('pending_review')}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-sky-600 hover:bg-sky-500 disabled:opacity-50 text-white font-bold shadow-sm transition-colors"
                  >
                    <Link2 className="w-4 h-4" />
                    <span>{isSavingCloud ? 'Đang lưu...' : 'Lưu hồ sơ & Sao chép Link gửi duyệt'}</span>
                  </button>

                  <button
                    type="button"
                    disabled={isSavingCloud}
                    onClick={() => handleSaveAndShareOnline('approved')}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-bold shadow-sm transition-colors"
                  >
                    <CheckCircle className="w-4 h-4" />
                    <span>Xác nhận Phê duyệt Hồ sơ này</span>
                  </button>

                  {lastSyncedAt && (
                    <span className="text-[11px] text-slate-500 inline-flex items-center gap-1 ml-auto">
                      <Clock className="w-3.5 h-3.5" />
                      Đồng bộ lần cuối: {lastSyncedAt}
                    </span>
                  )}
                </div>

                {caseId && (
                  <div className="bg-white p-2.5 rounded-lg border border-sky-200 flex items-center justify-between gap-2">
                    <div className="truncate font-mono text-[11px] text-slate-700">
                      <strong className="text-sky-700">Link chia sẻ ({caseId}):</strong> {getShareableCaseUrl(caseId)}
                    </div>
                    <button
                      type="button"
                      onClick={() => {
                        navigator.clipboard?.writeText(getShareableCaseUrl(caseId));
                        showToast('Đã sao chép đường link hồ sơ!', 'success');
                      }}
                      className="px-2.5 py-1 rounded bg-slate-900 text-white text-[11px] font-semibold shrink-0 inline-flex items-center gap-1"
                    >
                      <Copy className="w-3 h-3" />
                      Copy Link
                    </button>
                  </div>
                )}

                {cloudCases.length > 0 && (
                  <div className="pt-2 border-t border-sky-200/80">
                    <p className="font-bold text-slate-700 mb-1.5 flex items-center gap-1.5">
                      <Users className="w-3.5 h-3.5 text-sky-700" />
                      Danh sách Hồ sơ Hợp đồng đã lưu trực tuyến ({cloudCases.length} hồ sơ):
                    </p>
                    <div className="max-h-36 overflow-y-auto space-y-1.5 pr-1">
                      {cloudCases.map((c) => (
                        <div
                          key={c.id}
                          className={`p-2 rounded-lg border flex items-center justify-between gap-2 bg-white ${
                            c.id === caseId ? 'border-sky-500 ring-1 ring-sky-400' : 'border-slate-200'
                          }`}
                        >
                          <div className="min-w-0">
                            <div className="font-bold text-slate-900 truncate">
                              [{c.id}] HĐ số: {c.so_hop_dong} — {c.ten_cong_ty}
                            </div>
                            <div className="text-[10.5px] text-slate-500">
                              Giá trị: {formatVND(c.gia_tri_hd)}đ • Audit: {c.auditScore}/100 ({c.errorsCount} lỗi) • Cập nhật:{' '}
                              {c.updatedAtText}
                            </div>
                          </div>
                          <button
                            type="button"
                            onClick={() => handleSwitchCase(c.id)}
                            className="px-2.5 py-1 rounded bg-indigo-50 hover:bg-indigo-100 text-indigo-700 font-bold text-[11px] shrink-0"
                          >
                            {c.id === caseId ? 'Đang mở' : 'Mở kiểm tra'}
                          </button>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </div>

              <div className="p-4 rounded-xl border border-emerald-200 bg-emerald-50/40 space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-bold text-slate-900 text-sm flex items-center gap-2">
                    <FolderPlus className="w-4 h-4 text-emerald-600" />
                    2. Tạo thư mục & Tự động lưu toàn bộ file .docx lên Google Drive của bạn
                  </div>
                  {gdriveConfig.accessToken && (
                    <span className="px-2 py-0.5 rounded bg-emerald-600 text-white text-[10.5px] font-bold">
                      {gdriveConfig.connectedEmail}
                    </span>
                  )}
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  <div>
                    <label className="block font-bold text-slate-800 mb-1">
                      Tên Thư mục trên Google Drive sẽ tạo / lưu vào:
                    </label>
                    <input
                      type="text"
                      value={gdriveConfig.folderName}
                      onChange={(e) => setGdriveConfig((p) => ({ ...p, folderName: e.target.value }))}
                      placeholder="VD: BPM_HopDong_NghiemThu_2026"
                      className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white font-semibold"
                    />
                  </div>
                  <div>
                    <label className="block font-bold text-slate-800 mb-1">
                      Google OAuth 2.0 Web Client ID (Google Cloud Console):
                    </label>
                    <input
                      type="text"
                      value={gdriveConfig.clientId}
                      onChange={(e) => setGdriveConfig((p) => ({ ...p, clientId: e.target.value }))}
                      placeholder="xxxxxxxxxxxx-xxxxxxxxxxxxxxxx.apps.googleusercontent.com"
                      className="w-full px-3 py-2 rounded-lg border border-slate-300 bg-white font-mono text-[11px]"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2 pt-1">
                  <button
                    type="button"
                    onClick={connectGoogleDriveOAuth}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-slate-900 hover:bg-slate-800 text-white font-bold transition-colors"
                  >
                    <FolderOpen className="w-4 h-4 text-amber-400" />
                    <span>{gdriveConfig.accessToken ? 'Cấp lại quyền Google Drive' : '1. Đăng nhập & Kết nối Google Drive'}</span>
                  </button>

                  <button
                    type="button"
                    disabled={isUploadingDrive || !gdriveConfig.accessToken}
                    onClick={handlePushAllDocsToGoogleDrive}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-lg bg-emerald-600 hover:bg-emerald-500 disabled:opacity-50 text-white font-bold shadow-sm transition-colors"
                  >
                    <Cloud className="w-4 h-4" />
                    <span>
                      {isUploadingDrive
                        ? 'Đang tạo thư mục & tải 3 file .docx lên Drive...'
                        : `2. Tạo thư mục & Lưu trọn bộ 3 file .docx vào Drive`}
                    </span>
                  </button>

                  {gdriveConfig.folderId && (
                    <a
                      href={`https://drive.google.com/drive/folders/${gdriveConfig.folderId}`}
                      target="_blank"
                      rel="noreferrer"
                      className="inline-flex items-center gap-1 px-3 py-2 rounded-lg bg-white border border-emerald-400 text-emerald-800 font-bold hover:bg-emerald-50"
                    >
                      <span>Mở thư mục trên Google Drive</span>
                      <ExternalLink className="w-3.5 h-3.5" />
                    </a>
                  )}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 2: PHỤ LỤC BIÊN BẢN KIỂM TRA ĐỐI CHIẾU & LỊCH SỬ NOTE DUYỆT */}
      {showPrintAuditModal && (
        <div className="fixed inset-0 z-50 bg-slate-950/70 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-slate-100 rounded-2xl shadow-2xl border border-slate-300 max-w-4xl w-full max-h-[92vh] flex flex-col overflow-hidden">
            <div className="bg-slate-900 text-white px-5 py-3.5 flex flex-wrap items-center justify-between gap-3 shrink-0">
              <div className="flex items-center gap-2">
                <ShieldCheck className="w-5 h-5 text-amber-400" />
                <div>
                  <h3 className="font-bold text-sm">
                    Phụ lục Biên bản Kiểm tra Đối chiếu & Lịch sử Note Duyệt Nội bộ
                  </h3>
                  <p className="text-[11px] text-slate-400">
                    Lưu trữ hồ sơ Kiểm toán mua sắm (Procurement Audit Trail) đính kèm trình ký
                  </p>
                </div>
              </div>

              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => exportRenderedDocx('audit_appendix')}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-bold"
                >
                  <Download className="w-3.5 h-3.5" />
                  Tải Phụ lục (.docx)
                </button>
                <button
                  type="button"
                  onClick={() => window.print()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold"
                >
                  <Printer className="w-3.5 h-3.5" />
                  In / Xuất PDF (A4)
                </button>
                <button
                  type="button"
                  onClick={() => setShowPrintAuditModal(false)}
                  className="px-2.5 py-1.5 rounded-lg bg-slate-800 hover:bg-slate-700 text-slate-300 text-xs font-bold"
                >
                  Đóng ✕
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-6">
              <div
                id="printable-audit-sheet"
                className="bg-white shadow-md border border-slate-200 rounded-xl p-8 max-w-[794px] mx-auto text-slate-900 text-xs leading-relaxed"
              >
                <div className="flex items-start justify-between border-b-2 border-slate-800 pb-4 mb-5">
                  <div>
                    <p className="font-extrabold text-sm uppercase text-slate-900">{formData.ben_mua_ten}</p>
                    <p className="text-[11px] text-slate-600">
                      Hệ thống Kiểm soát Nội bộ Tự động (SmartContract & Quotation Audit BPM)
                    </p>
                  </div>
                  <div className="text-right">
                    <span className="inline-block px-2.5 py-1 rounded bg-slate-900 text-white font-bold text-xs">
                      ĐIỂM TÍN NHIỆM AUDIT: {auditScore}/100
                    </span>
                    <p className="text-[10.5px] text-slate-500 mt-1">
                      Ngày kết xuất: {new Date().toLocaleString('vi-VN')}
                    </p>
                  </div>
                </div>

                <div className="text-center mb-5">
                  <h2 className="text-base font-extrabold uppercase tracking-wide text-slate-900">
                    PHỤ LỤC BIÊN BẢN KIỂM TRA ĐỐI CHIẾU CHÉO & LỊCH SỬ PHÊ DUYỆT
                  </h2>
                  <p className="text-xs font-semibold text-slate-600 mt-0.5">
                    Hồ sơ Hợp đồng số: <span className="text-slate-900">{formData.so_hop_dong}</span> | Đối chiếu Báo giá gốc số:{' '}
                    <span className="text-slate-900">{formData.so_bao_gia}</span>
                  </p>
                </div>

                <div className="grid grid-cols-2 gap-4 p-3.5 rounded-lg bg-slate-50 border border-slate-200 mb-5">
                  <div>
                    <p className="font-bold text-slate-700 uppercase text-[10.5px] mb-1">Dữ liệu trên Hợp đồng dự thảo</p>
                    <p><strong>Nhà cung cấp:</strong> {formData.ten_cong_ty}</p>
                    <p><strong>Mã số thuế:</strong> {formData.ma_so_thue}</p>
                    <p><strong>Tổng thanh toán HĐ:</strong> {formatVND(formData.gia_tri_hd)} VNĐ (VAT {formData.thue_vat_phan_tram}%)</p>
                  </div>
                  <div>
                    <p className="font-bold text-slate-700 uppercase text-[10.5px] mb-1">Dữ liệu trích xuất Báo giá gốc (AI OCR)</p>
                    <p><strong>Nhà cung cấp:</strong> {baselineQuotation?.ten_nha_cung_cap || 'Chưa nạp'}</p>
                    <p><strong>Mã số thuế:</strong> {baselineQuotation?.ma_so_thue || 'Chưa nạp'}</p>
                    <p><strong>Tổng trên Báo giá:</strong> {formatVND(baselineQuotation?.tong_tien_sau_thue || 0)} VNĐ (VAT {baselineQuotation?.thue_vat_phan_tram || 0}%)</p>
                  </div>
                </div>

                <h4 className="font-extrabold uppercase text-xs text-slate-900 mb-2">
                  I. KẾT QUẢ KIỂM TRA LOGIC NỘI TẠI & ĐỐI CHIẾU CHÉO BÁO GIÁ ({summaryCounts.errorsCount} Lỗi • {summaryCounts.warningsCount} Cảnh báo • {summaryCounts.passCount} Đạt)
                </h4>
                <table className="w-full border-collapse border border-slate-300 text-[11.5px] mb-6">
                  <thead>
                    <tr className="bg-slate-100 text-slate-900">
                      <th className="border border-slate-300 px-2 py-1.5 text-center w-10">STT</th>
                      <th className="border border-slate-300 px-2 py-1.5 text-left w-28">Phân loại</th>
                      <th className="border border-slate-300 px-2 py-1.5 text-center w-24">Trạng thái</th>
                      <th className="border border-slate-300 px-2.5 py-1.5 text-left">Chi tiết phát hiện kiểm toán</th>
                    </tr>
                  </thead>
                  <tbody>
                    {auditResults.map((r, i) => (
                      <tr key={r.id}>
                        <td className="border border-slate-300 px-2 py-1.5 text-center">{i + 1}</td>
                        <td className="border border-slate-300 px-2 py-1.5 font-medium">{r.category}</td>
                        <td className="border border-slate-300 px-2 py-1.5 text-center font-bold">
                          {r.severity === 'error' ? (
                            <span className="text-rose-700">LỖI LỆCH</span>
                          ) : r.severity === 'warning' ? (
                            <span className="text-amber-700">CẢNH BÁO</span>
                          ) : (
                            <span className="text-emerald-700">ĐẠT</span>
                          )}
                        </td>
                        <td className="border border-slate-300 px-2.5 py-1.5">
                          <strong>{r.title}:</strong> {r.message}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                <h4 className="font-extrabold uppercase text-xs text-slate-900 mb-2">
                  II. NHẬT KÝ GHI CHÚ KIỂM DUYỆT & GIẢI TRÌNH LIÊN PHÒNG BAN ({notes.length} Ghi chú)
                </h4>
                <table className="w-full border-collapse border border-slate-300 text-[11.5px] mb-6">
                  <thead>
                    <tr className="bg-slate-100 text-slate-900">
                      <th className="border border-slate-300 px-2 py-1.5 text-center w-10">STT</th>
                      <th className="border border-slate-300 px-2 py-1.5 text-left w-36">Bộ phận / Người duyệt</th>
                      <th className="border border-slate-300 px-2 py-1.5 text-left w-36">Mục gắn Note</th>
                      <th className="border border-slate-300 px-2.5 py-1.5 text-left">Nội dung ý kiến & Giải trình</th>
                      <th className="border border-slate-300 px-2 py-1.5 text-center w-24">Trạng thái</th>
                    </tr>
                  </thead>
                  <tbody>
                    {notes.map((n, idx) => (
                      <tr key={n.id}>
                        <td className="border border-slate-300 px-2 py-1.5 text-center">{idx + 1}</td>
                        <td className="border border-slate-300 px-2 py-1.5">
                          <strong>[{n.role}]</strong> {n.author}
                          <div className="text-[10px] text-slate-500">{n.timestamp}</div>
                        </td>
                        <td className="border border-slate-300 px-2 py-1.5 font-medium">{n.fieldLabel}</td>
                        <td className="border border-slate-300 px-2.5 py-1.5">{n.content}</td>
                        <td className="border border-slate-300 px-2 py-1.5 text-center font-bold">
                          {n.resolved ? (
                            <span className="text-emerald-700">Đã xử lý</span>
                          ) : (
                            <span className="text-amber-700">Chờ xử lý</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>

                <div className="grid grid-cols-3 gap-4 text-center pt-4 border-t border-slate-300">
                  <div>
                    <p className="font-bold uppercase text-[11px]">CHUYÊN VIÊN MUA HÀNG</p>
                    <p className="text-[10px] italic text-slate-500">(Ký xác nhận số liệu gốc)</p>
                    <div className="h-14" />
                  </div>
                  <div>
                    <p className="font-bold uppercase text-[11px]">KẾ TOÁN KIỂM SOÁT</p>
                    <p className="text-[10px] italic text-slate-500">(Ký xác nhận ngân sách & thuế)</p>
                    <div className="h-14" />
                  </div>
                  <div>
                    <p className="font-bold uppercase text-[11px]">PHÁP CHẾ PHÊ DUYỆT</p>
                    <p className="text-[10px] italic text-slate-500">(Đủ điều kiện trình Giám đốc ký)</p>
                    <div className="h-14" />
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
