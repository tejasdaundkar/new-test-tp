import { useState, useEffect } from 'react';
import { useParams, useNavigate } from 'react-router-dom';
import axios from 'axios';
import { Button } from '@/components/ui/button';
import { toast } from 'sonner';
import { Printer, Download, ArrowLeft, FileArchive } from 'lucide-react';

const API_URL = process.env.REACT_APP_BACKEND_URL + '/api';

// Column widths synced with backend template (in mm, converted to CSS)
const COLUMN_WIDTHS = {
  date: '18mm',
  description: '68mm',
  vehicle: '28mm',
  challan: '22mm',
  amount: '22mm',
  weight: '22mm'
};

const A4_WIDTH = '210mm';
const A4_HEIGHT = '297mm';
const PAGE_MARGIN = '10mm';
const ROW_HEIGHT = '6mm';
const ROWS_PER_PAGE = 35;

const InvoicePreview = () => {
  const { billNumber } = useParams();
  const navigate = useNavigate();
  const [invoice, setInvoice] = useState(null);
  const [company, setCompany] = useState(null);
  const [loading, setLoading] = useState(true);
  const [previewData, setPreviewData] = useState(null);

  useEffect(() => {
    fetchData();
  }, [billNumber]);

  const fetchData = async () => {
    try {
      const [invoiceRes, companyRes, previewRes] = await Promise.all([
        axios.get(`${API_URL}/invoices/${billNumber}`),
        axios.get(`${API_URL}/company-settings`),
        axios.get(`${API_URL}/invoices/${billNumber}/preview-data`),
      ]);
      setInvoice(invoiceRes.data);
      setCompany(companyRes.data);
      setPreviewData(previewRes.data);
    } catch (error) {
      toast.error('Failed to load invoice');
      console.error(error);
    } finally {
      setLoading(false);
    }
  };

  const handlePrint = () => {
    window.print();
  };

  const handleDownloadPDF = async () => {
    try {
      const response = await axios.get(`${API_URL}/invoices/${billNumber}/pdf`, {
        responseType: 'blob',
      });
      const url = window.URL.createObjectURL(new Blob([response.data]));
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', `Bill_${billNumber}.pdf`);
      document.body.appendChild(link);
      link.click();
      link.remove();
      toast.success('PDF downloaded successfully');
    } catch (error) {
      toast.error('Failed to download PDF');
      console.error(error);
    }
  };

  const handleDownloadExcel = async () => {
    try {
      const response = await axios.get(`${API_URL}/invoices/${billNumber}/excel`, {
        responseType: 'blob',
      });
      const url = window.URL.createObjectURL(new Blob([response.data]));
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', `Bill_${billNumber}.xlsx`);
      document.body.appendChild(link);
      link.click();
      link.remove();
      toast.success('Excel downloaded successfully');
    } catch (error) {
      toast.error('Failed to download Excel');
      console.error(error);
    }
  };

  const handleDownloadZIP = async () => {
    try {
      const response = await axios.get(`${API_URL}/invoices/${billNumber}/zip`, {
        responseType: 'blob',
      });
      const url = window.URL.createObjectURL(new Blob([response.data]));
      const link = document.createElement('a');
      link.href = url;
      link.setAttribute('download', `Bill_${billNumber}.zip`);
      document.body.appendChild(link);
      link.click();
      link.remove();
      toast.success('ZIP downloaded successfully');
    } catch (error) {
      toast.error('Failed to download ZIP');
      console.error(error);
    }
  };

  const formatDate = (dateStr) => {
    if (!dateStr) return '';
    try {
      const date = new Date(dateStr);
      const day = String(date.getDate()).padStart(2, '0');
      const month = String(date.getMonth() + 1).padStart(2, '0');
      const year = date.getFullYear();
      return `${day}-${month}-${year}`;
    } catch {
      return dateStr;
    }
  };

  const formatAmount = (amount) => Math.round(amount || 0).toString();

  if (loading) {
    return (
      <div className="flex items-center justify-center h-64">
        <p className="font-body text-slate-600">Loading invoice...</p>
      </div>
    );
  }

  if (!invoice || !company || !previewData) {
    return (
      <div className="flex items-center justify-center h-64">
        <p className="font-body text-slate-600">Invoice not found</p>
      </div>
    );
  }

  const { regular_pages, dispatch_pages, grand_total, total_pages, rows_per_page } = previewData;
  const billDate = invoice.bill_date || new Date().toISOString();

  // Render a single page
  const renderPage = (pageRows, pageNum, isLastDataPage = false) => {
    const rowsToRender = pageRows || [];
    const emptyRowsNeeded = Math.max(0, (rows_per_page || ROWS_PER_PAGE) - rowsToRender.length);
    
    return (
      <div
        key={`page-${pageNum}`}
        className="invoice-page bg-white mx-auto mb-6 print:mb-0 print:shadow-none"
        style={{
          width: A4_WIDTH,
          minHeight: A4_HEIGHT,
          padding: PAGE_MARGIN,
          boxSizing: 'border-box',
          position: 'relative',
          border: '2px solid #000',
          pageBreakAfter: 'always',
          pageBreakInside: 'avoid'
        }}
        data-testid={`invoice-page-${pageNum}`}
      >
        {/* Header Section */}
        <div style={{ border: '1px solid #000', padding: '3mm', marginBottom: '2mm', position: 'relative' }}>
          <div style={{ position: 'absolute', top: '3mm', right: '3mm', fontSize: '8pt' }}>
            Mobile: {company.mobile}
          </div>
          <div style={{ textAlign: 'center', marginBottom: '1mm' }}>
            <h1 style={{ fontSize: '14pt', fontWeight: 'bold', margin: 0 }}>{company.company_name}</h1>
            <p style={{ fontSize: '8pt', color: '#333', margin: 0 }}>{company.company_address}</p>
          </div>
          
          <div style={{ display: 'flex', gap: '2mm', marginTop: '2mm' }}>
            <div style={{ flex: 1, border: '1px solid #000', padding: '2mm' }}>
              <div style={{ fontWeight: 'bold', fontSize: '9pt' }}>TO, {company.client_name}</div>
              <div style={{ fontSize: '8pt', color: '#333' }}>{company.client_address}</div>
            </div>
            <div style={{ width: '30mm', border: '1px solid #000', padding: '2mm' }}>
              <div style={{ fontWeight: 'bold', fontSize: '9pt' }}>No. {invoice.bill_number}</div>
              <div style={{ fontSize: '8pt', color: '#333' }}>Date: {formatDate(billDate)}</div>
            </div>
          </div>
        </div>

        {/* Table */}
        <table style={{ 
          width: '100%', 
          borderCollapse: 'collapse', 
          tableLayout: 'fixed',
          border: '2px solid #000'
        }}>
          <thead>
            <tr style={{ backgroundColor: '#e2e8f0', height: '7mm' }}>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.date }}>Date</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.description }}>Description</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.vehicle }}>Vehicle No</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.challan }}>Ch.No</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.amount, textAlign: 'right' }}>Amount</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.weight }}>Weight</th>
            </tr>
          </thead>
          <tbody>
            {rowsToRender.map((row, idx) => {
              if (row.type === 'trip') {
                const trip = row.data;
                const desc = `${trip.from_location} TO ${trip.to_location}`;
                return (
                  <tr key={`row-${idx}`} style={{ height: ROW_HEIGHT }}>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt' }}>{formatDate(trip.date)}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', whiteSpace: 'pre-wrap', wordWrap: 'break-word' }}>{desc}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt' }}>{trip.vehicle}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', whiteSpace: 'pre-wrap', wordWrap: 'break-word' }}>{trip.challan_number || ''}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', textAlign: 'right' }}>{formatAmount(trip.base_rent)}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt' }}>{trip.weight}</td>
                  </tr>
                );
              } else if (row.type === 'extra') {
                const extra = row.data;
                return (
                  <tr key={`row-${idx}`} style={{ height: ROW_HEIGHT }}>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}></td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontStyle: 'italic' }}>{extra.description}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}></td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}></td>
                    <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', textAlign: 'right' }}>{formatAmount(extra.amount)}</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}></td>
                  </tr>
                );
              } else {
                // Blank row
                return (
                  <tr key={`row-${idx}`} style={{ height: ROW_HEIGHT }}>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                    <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                  </tr>
                );
              }
            })}
            {/* Fill remaining rows */}
            {Array.from({ length: emptyRowsNeeded }).map((_, idx) => (
              <tr key={`empty-${idx}`} style={{ height: ROW_HEIGHT }}>
                <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
                <td style={{ border: '1px solid #000', padding: '1mm' }}>&nbsp;</td>
              </tr>
            ))}
          </tbody>
        </table>

        {/* Footer */}
        <div style={{ 
          position: 'absolute', 
          bottom: '13mm', 
          left: PAGE_MARGIN, 
          right: PAGE_MARGIN,
          display: 'flex',
          justifyContent: 'space-between',
          fontSize: '8pt'
        }}>
          <div style={{ color: '#666' }}>Page {pageNum} of {total_pages}</div>
          <div style={{ textAlign: 'right' }}>
            <div>For</div>
            <div style={{ fontWeight: 'bold' }}>{company.company_name}</div>
          </div>
        </div>
      </div>
    );
  };

  // Render total page
  const renderTotalPage = () => {
    return (
      <div
        key="total-page"
        className="invoice-page bg-white mx-auto print:shadow-none"
        style={{
          width: A4_WIDTH,
          minHeight: A4_HEIGHT,
          padding: PAGE_MARGIN,
          boxSizing: 'border-box',
          position: 'relative',
          border: '2px solid #000',
          pageBreakInside: 'avoid'
        }}
        data-testid="invoice-total-page"
      >
        {/* Header Section */}
        <div style={{ border: '1px solid #000', padding: '3mm', marginBottom: '2mm', position: 'relative' }}>
          <div style={{ position: 'absolute', top: '3mm', right: '3mm', fontSize: '8pt' }}>
            Mobile: {company.mobile}
          </div>
          <div style={{ textAlign: 'center', marginBottom: '1mm' }}>
            <h1 style={{ fontSize: '14pt', fontWeight: 'bold', margin: 0 }}>{company.company_name}</h1>
            <p style={{ fontSize: '8pt', color: '#333', margin: 0 }}>{company.company_address}</p>
          </div>
          
          <div style={{ display: 'flex', gap: '2mm', marginTop: '2mm' }}>
            <div style={{ flex: 1, border: '1px solid #000', padding: '2mm' }}>
              <div style={{ fontWeight: 'bold', fontSize: '9pt' }}>TO, {company.client_name}</div>
              <div style={{ fontSize: '8pt', color: '#333' }}>{company.client_address}</div>
            </div>
            <div style={{ width: '30mm', border: '1px solid #000', padding: '2mm' }}>
              <div style={{ fontWeight: 'bold', fontSize: '9pt' }}>No. {invoice.bill_number}</div>
              <div style={{ fontSize: '8pt', color: '#333' }}>Date: {formatDate(billDate)}</div>
            </div>
          </div>
        </div>

        {/* Total Table */}
        <table style={{ 
          width: '100%', 
          borderCollapse: 'collapse', 
          tableLayout: 'fixed',
          border: '2px solid #000'
        }}>
          <thead>
            <tr style={{ backgroundColor: '#e2e8f0', height: '7mm' }}>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.date }}>Date</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.description }}>Description</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.vehicle }}>Vehicle No</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.challan }}>Ch.No</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.amount, textAlign: 'right' }}>Amount</th>
              <th style={{ border: '1px solid #000', padding: '1mm', fontSize: '8pt', fontWeight: 'bold', width: COLUMN_WIDTHS.weight }}>Weight</th>
            </tr>
          </thead>
          <tbody>
            <tr style={{ backgroundColor: '#e2e8f0' }}>
              <td colSpan="4" style={{ border: '1px solid #000', padding: '1mm', fontSize: '9pt', fontWeight: 'bold', textAlign: 'right' }}>TOTAL</td>
              <td style={{ border: '1px solid #000', padding: '1mm', fontSize: '9pt', fontWeight: 'bold', textAlign: 'right' }}>{formatAmount(grand_total)}</td>
              <td style={{ border: '1px solid #000', padding: '1mm' }}></td>
            </tr>
          </tbody>
        </table>

        {/* Footer */}
        <div style={{ 
          position: 'absolute', 
          bottom: '13mm', 
          left: PAGE_MARGIN, 
          right: PAGE_MARGIN,
          display: 'flex',
          justifyContent: 'space-between',
          fontSize: '8pt'
        }}>
          <div style={{ color: '#666' }}>Page {total_pages} of {total_pages}</div>
          <div style={{ textAlign: 'right' }}>
            <div>For</div>
            <div style={{ fontWeight: 'bold' }}>{company.company_name}</div>
          </div>
        </div>
      </div>
    );
  };

  // Build all pages
  let currentPageNum = 1;
  const allPageElements = [];

  // Regular trip pages
  for (const pageRows of regular_pages) {
    allPageElements.push(renderPage(pageRows, currentPageNum));
    currentPageNum++;
  }

  // Dispatch trip pages
  for (const pageRows of dispatch_pages) {
    allPageElements.push(renderPage(pageRows, currentPageNum));
    currentPageNum++;
  }

  // Total page
  allPageElements.push(renderTotalPage());

  return (
    <div data-testid="invoice-preview-page">
      <style>{`
        @media print {
          body { background: white; margin: 0; padding: 0; }
          .no-print { display: none !important; }
          .invoice-page { 
            page-break-after: always;
            margin: 0 !important;
            box-shadow: none !important;
          }
          .invoice-page:last-child {
            page-break-after: auto;
          }
          @page { 
            size: A4 portrait;
            margin: 0;
          }
        }
      `}</style>

      {/* Action Buttons */}
      <div className="no-print mb-6 flex items-center gap-3 flex-wrap">
        <Button 
          variant="outline" 
          onClick={() => navigate('/invoices')}
          data-testid="back-to-invoices-button"
        >
          <ArrowLeft className="h-4 w-4 mr-2" />
          Back
        </Button>
        <Button 
          onClick={handlePrint} 
          className="bg-blue-700 hover:bg-blue-800"
          data-testid="print-invoice-button"
        >
          <Printer className="h-4 w-4 mr-2" />
          Print
        </Button>
        <Button 
          onClick={handleDownloadPDF} 
          className="bg-green-700 hover:bg-green-800"
          data-testid="download-pdf-button"
        >
          <Download className="h-4 w-4 mr-2" />
          PDF
        </Button>
        <Button 
          onClick={handleDownloadExcel} 
          variant="outline"
          data-testid="download-excel-button"
        >
          <Download className="h-4 w-4 mr-2" />
          Excel
        </Button>
        <Button 
          onClick={handleDownloadZIP} 
          variant="outline"
          data-testid="download-zip-button"
        >
          <FileArchive className="h-4 w-4 mr-2" />
          ZIP (Per Page)
        </Button>
      </div>

      {/* Render all pages */}
      {allPageElements}
    </div>
  );
};

export default InvoicePreview;
