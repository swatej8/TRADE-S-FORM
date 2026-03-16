import React, { useState } from 'react';
import { 
  Building2, FileText, ShieldCheck, 
  Briefcase, Users, Calculator, MapPin, Save, Database
} from 'lucide-react';
import * as XLSX from 'xlsx';
import './index.css';

const GOOGLE_SHEET_WEB_APP_URL = "https://script.google.com/macros/s/AKfycbxPTm-iBXGKf5TJcuxsMKJStAcXW6-GAYty_lmajyc37rU26BNZwm2e_0VPX1AiHsk/exec";

export default function App() {
  const [lang, setLang] = useState('mr'); // Default to Marathi
  const [searchTerm, setSearchTerm] = useState('');
  
  const [formData, setFormData] = useState({
    wardNo: '',
    propNo: '',
    partNo: '',
    plotNo: '',
    wingGalaNo: '',
    commEstablishNo: '',
    propDesc: '',
    tradeName: '',
    owner: '',
    mobile: '',
    address: '',
    gstNo: '',
    panNo: '',
    aadharNo: '',
    shopActNo: '',
    hasLicense: 'नाही',
    licenseNo: '',
    licenseFrom: '',
    licenseTo: '',
    businessStartDate: '',
    constPermission: 'नाही',
    occCertificate: 'नाही',
    occNo: '',
    fireSafety: 'नाही',
    firstAid: 'नाही',
    tradeNature: '',
    tradeStyle: 'किरकोळ विक्री',
    tradeType: 'मालक',
    rentAmount: '',
    tradeStatus: 'कायम',
    hasMachine: 'नाही',
    elecBill: 'नाही',
    hasAdvt: 'नाही',
    hasBoard: 'नाही',
    boardSize: '',
    boardNo: '',
    totalWorkers: 0,
    femaleWorkers: 0,
    maleWorkers: 0,
    
    tradeNoSelection: '',
    tradeCategorySelection: '',
    fee: '',

    surveyor: '',
    assistant: '',
    remarks: ''
  });

  const [tradeData, setTradeData] = useState([]);
  const [location, setLocation] = useState({ lat: null, lng: null });
  const [locStatus, setLocStatus] = useState("लोकेशन प्राप्त नाही");
  const [isLocating, setIsLocating] = useState(false);
  const [isSubmitting, setIsSubmitting] = useState(false);
  const [isFetchingRates, setIsFetchingRates] = useState(false);

  const t = {
    mr: {
      title: "अकोला महानगरपालिका, अकोला",
      subTitle: "ट्रेड लायसेन्स सर्व्हे विभाग",
      masterData: "मास्टर डेटा सेटअप",
      loadCloud: "क्लाउडवरून दर मिळवा",
      uploadExcel: "एक्सेल फाईल अपलोड करा",
      ready: "रेकॉर्ड्स तयार आहेत",
      section1: "१. मालमत्ता व मालकाची माहिती",
      wardNo: "वॉर्ड क्र. *",
      propNo: "मालमत्ता क्र. *",
      partNo: "भाग क्र.",
      plotNo: "प्लॉट क्र.",
      wingGalaNo: "विंग-गाळा/दुकान क्र.",
      commEstablishNo: "व्यवसाय स्थापना क्र.",
      propDesc: "मालमत्तेचे वर्णन",
      shopName: "दुकानाचे नाव *",
      ownerName: "मालकाचे नाव",
      mobile: "मोबाईल नंबर",
      address: "पत्ता",
      section2: "२. वैयक्तिक व कायदेशीर कागदपत्रे",
      gst: "GST क्र.",
      pan: "PAN कार्ड क्र.",
      aadhar: "आधार कार्ड क्र.",
      shopAct: "Shop Act लायसेन्स क्र.",
      hasLicense: "ट्रेड लायसेन्स आहे का?",
      licenseNo: "लायसेन्स क्रमांक",
      validityFrom: "परवाना कालावधी पासून",
      validityTo: "परवाना कालावधी पर्यंत",
      businessStartDate: "व्यवसाय प्रारंभ दिनांक",
      section3: "३. बांधकाम व सुरक्षा परवानग्या",
      constPerm: "बांधकाम परवानगी?",
      occCert: "भोगवटा प्रमाणपत्र?",
      occNo: "प्रमाणपत्र क्रमांक",
      fire: "अग्निशमन उपकरणे?",
      firstAid: "प्रथमोपचार पेटी?",
      section4: "४. व्यावसायिक तपशील",
      nature: "व्यवसायाचे स्वरूप",
      style: "व्यवसाय शैली",
      wholesale: "ठोक विक्री",
      retail: "किरकोळ विक्री",
      agent: "साठा व्यापारी",
      type: "व्यवसाय प्रकार",
      owner: "मालक",
      partner: "भागीदार",
      renter: "भाडेकरी",
      rent: "भाडे (रुपये)",
      status: "व्यवसाय स्थिती",
      permanent: "कायम",
      temporary: "तात्पुरता",
      machine: "मशिनरी आहे का?",
      elec: "वीज बिल आहे का?",
      advt: "जाहिरात (Advt)?",
      board: "जाहिरात बोर्ड आहे का?",
      boardSize: "बोर्ड साईज",
      boardNo: "बोर्ड नंबर",
      section5: "५. कामगार संख्या",
      total: "एकूण कामगार संख्या",
      female: "स्त्री कामगार",
      male: "पुरुष कामगार",
      section6: "६. अंतिम तपशील",
      tradeNo: "ट्रेड क्रमांक *",
      category: "व्यवसायाचा मुख्य प्रकार *",
      searchHint: "कॅटेगरी शोधण्यासाठी येथे टाईप करा...",
      fee: "लायसेन्स फी (लागू दर)",
      surveyor: "सर्वेक्षक नाव",
      assistant: "मदतनीस नाव",
      remarks: "शेरा (Remarks)",
      save: "Google Sheet वर सेव्ह करा",
      gps: "GPS लोकेशन मिळवा",
      yes: "हो",
      no: "नाही"
    },
    en: {
      title: "Akola Municipal Corporation",
      subTitle: "Trade License Survey Dept",
      masterData: "Master Data Setup",
      loadCloud: "Fetch Live Rates",
      uploadExcel: "Upload Rate Matrix",
      ready: "records ready",
      section1: "1. Property & Owner Details",
      wardNo: "Ward No *",
      propNo: "Property No *",
      partNo: "Part No",
      plotNo: "Plot No",
      wingGalaNo: "Wing/Gala/Shop No",
      commEstablishNo: "Comm. Establish No",
      propDesc: "Property Description",
      shopName: "Shop Name *",
      ownerName: "Owner Name",
      mobile: "Mobile Number",
      address: "Address",
      section2: "2. Personal & Legal Docs",
      gst: "GST No.",
      pan: "PAN Card No.",
      aadhar: "Aadhar Card No.",
      shopAct: "Shop Act No.",
      hasLicense: "Has Trade License?",
      licenseNo: "License No.",
      validityFrom: "Validity From",
      validityTo: "Validity To",
      businessStartDate: "Business Start Date",
      section3: "3. Construction & Safety",
      constPerm: "Const. Permission?",
      occCert: "Occ. Certificate?",
      occNo: "Certificate No.",
      fire: "Fire Safety Eq.?",
      firstAid: "First Aid Kit?",
      section4: "4. Business Details",
      nature: "Nature of Business",
      style: "Business Style",
      wholesale: "Wholesale",
      retail: "Retail",
      agent: "Agent/Stockist",
      type: "Business Type",
      owner: "Owner",
      partner: "Partner",
      renter: "Renter",
      rent: "Rent (INR)",
      status: "Business Status",
      permanent: "Permanent",
      temporary: "Temporary",
      machine: "Has Machinery?",
      elec: "Has Elec Bill?",
      advt: "Advertisement?",
      board: "Has Advt Board?",
      boardSize: "Board Size",
      boardNo: "Board No.",
      section5: "5. Labors / Staff",
      total: "Total Workers",
      female: "Female Workers",
      male: "Male Workers",
      section6: "6. Final Details",
      tradeNo: "Trade No *",
      category: "Trade Category *",
      searchHint: "Type to search category...",
      fee: "Applied License Fee",
      surveyor: "Surveyor Name",
      assistant: "Assistant Name",
      remarks: "Remarks",
      save: "Save to Google Sheet",
      gps: "Fetch GPS Location",
      yes: "Yes",
      no: "No"
    }
  };

  const filteredCategories = tradeData.filter(t => 
    t.category.toLowerCase().includes(searchTerm.toLowerCase())
  );

  const handleInputChange = (e) => {
    const { name, value } = e.target;
    setFormData(prev => ({ ...prev, [name]: value }));
  };

  const handleExcelUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        
        if (wb.SheetNames.length > 1) {
          const wsname = wb.SheetNames[1];
          const ws = wb.Sheets[wsname];
          const data = XLSX.utils.sheet_to_json(ws);
          
          const processed = data.map(row => {
              const keys = Object.keys(row);
              const tradeNoKey = keys.find(k => k.toLowerCase().includes('trade no'));
              const catKey = keys.find(k => k.toLowerCase().includes('category') || k.toLowerCase().includes('description'));
              const rateKey = keys.find(k => k.toLowerCase().includes('new rate'));

              return {
                  tradeNo: tradeNoKey && row[tradeNoKey] ? row[tradeNoKey].toString().trim() : '',
                  category: catKey && row[catKey] ? row[catKey].toString().trim() : '',
                  rate: rateKey && row[rateKey] ? row[rateKey].toString().trim() : ''
              };
          }).filter(item => item.tradeNo && item.category); 
          
          setTradeData(processed);
          alert(`✅ Master Data Loaded successfully! Configured ${processed.length} trade records from Sheet 2.`);
        } else {
          alert("The uploaded Excel file does not have a Sheet 2.");
        }
      } catch (err) {
        alert("Failed to read Excel file! Make sure it's valid.");
        console.error(err);
      }
    };
    reader.readAsBinaryString(file);
  };

  const handleTradeSelection = (e) => {
    const { name, value } = e.target;
    
    if (name === "tradeNoSelection") {
      const match = tradeData.find(t => t.tradeNo === value);
      if (match) {
        setFormData(prev => ({
          ...prev,
          tradeNoSelection: match.tradeNo,
          tradeCategorySelection: match.category,
          fee: match.rate
        }));
      } else {
        setFormData(prev => ({ ...prev, tradeNoSelection: value, tradeCategorySelection: '', fee: '' }));
      }
    } else if (name === "tradeCategorySelection") {
      const match = tradeData.find(t => t.category === value);
      if (match) {
         setFormData(prev => ({
          ...prev,
          tradeNoSelection: match.tradeNo,
          tradeCategorySelection: match.category,
          fee: match.rate
         }));
      } else {
         setFormData(prev => ({ ...prev, tradeCategorySelection: value, tradeNoSelection: '', fee: '' }));
      }
    }
  };

  const getLocation = () => {
    if (!navigator.geolocation) {
      alert("तुमचे डिव्हाइस लोकेशन ट्रॅकिंगला सपोर्ट करत नाही.");
      return;
    }
    setIsLocating(true);
    setLocStatus("⏳ शोधत आहे...");
    
    navigator.geolocation.getCurrentPosition(
      (pos) => {
        setLocation({ lat: pos.coords.latitude, lng: pos.coords.longitude });
        setLocStatus(`✅ लोकेशन मिळाले: ${pos.coords.latitude.toFixed(5)}, ${pos.coords.longitude.toFixed(5)}`);
        setIsLocating(false);
      },
      (err) => {
        alert("लोकेशन परमिशन द्या!");
        setLocStatus("❌ लोकेशन परवानगी नाकारली");
        setIsLocating(false);
      },
      { enableHighAccuracy: true, timeout: 10000, maximumAge: 0 }
    );
  };

  const validateForm = () => {
    if (!formData.propNo) return "कृपया Property Number (मालमत्ता क्र.) भरा.";
    if (!formData.tradeName) return "कृपया दुकानाचे नाव भरा.";
    if (!formData.tradeNoSelection || !formData.tradeCategorySelection) return "कृपया व्यवसायाचा प्रकार आणि ट्रेड क्रमांक निवडा.";
    if (!formData.fee) return "फी रक्कम आढळली नाही.";
    
    return null;
  };

  const fetchLiveRates = async () => {
    try {
      setIsFetchingRates(true);
      const res = await fetch(GOOGLE_SHEET_WEB_APP_URL);
      const data = await res.json();
      
      if (Array.isArray(data)) {
        const processed = data.map(row => {
            const keys = Object.keys(row);
            const tradeNoKey = keys.find(k => k.toLowerCase().includes('trade no'));
            const catKey = keys.find(k => k.toLowerCase().includes('category') || k.toLowerCase().includes('description') || k.toLowerCase().includes('trade name'));
            const rateKey = keys.find(k => k.toLowerCase().includes('new rate') || k.toLowerCase().includes('rate'));

            return {
                tradeNo: tradeNoKey && row[tradeNoKey] ? row[tradeNoKey].toString().trim() : '',
                category: catKey && row[catKey] ? row[catKey].toString().trim() : '',
                rate: rateKey && row[rateKey] ? row[rateKey].toString().trim() : ''
            };
        }).filter(item => item.tradeNo && item.category); 
        
        setTradeData(processed);
        alert(`✅ Live Rates Loaded! Configured ${processed.length} trade records from Cloud.`);
      } else if (data && data.error) {
        alert("Google Script Error: " + data.error);
      } else {
        alert("The cloud did not return a valid list.");
      }
    } catch (e) {
      alert("❌ Could not fetch live rates.");
      console.error(e);
    } finally {
      setIsFetchingRates(false);
    }
  };

  const saveData = async () => {
    const errorMsg = validateForm();
    if (errorMsg) {
      alert(errorMsg);
      return;
    }

    setIsSubmitting(true);

    const payload = {
      ...formData,
      tradeNo: formData.tradeNoSelection,
      tradeCategory: formData.tradeCategorySelection,
      rate: formData.fee,
      lat: location.lat || "",
      lng: location.lng || "",
      licenseNo: formData.licenseNo || "NA",
      occNo: formData.occNo || "NA",
      boardSize: formData.boardSize || "NA",
      boardNo: formData.boardNo || "NA"
    };

    try {
      await fetch(GOOGLE_SHEET_WEB_APP_URL, {
        method: "POST",
        mode: "no-cors",
        body: JSON.stringify(payload),
        headers: { "Content-Type": "application/json" }
      });
      alert("✅ माहिती यशस्वीरित्या सेव्ह झाली!");
      window.location.reload(); 
    } catch (e) {
      alert("❌ एरर आली! कृपया पुन्हा प्रयत्न करा.");
      console.error(e);
      setIsSubmitting(false);
    }
  };

  return (
    <div className="app-wrapper">
      <div className="lang-switcher">
        <button onClick={() => setLang(lang === 'mr' ? 'en' : 'mr')} className="lang-btn">
          {lang === 'mr' ? 'English' : 'मराठी'}
        </button>
      </div>
      <div className="logo-container">
        <img src="/amc_logo.png" className="amc-logo" alt="AMC Logo" />
        <div className="header-title">{t[lang].title}<br/><span>{t[lang].subTitle}</span></div>
      </div>

      <div className="container">

        <div className="section-title" style={{ background: '#f59e0b', color: '#1f2937' }}>
          <Database size={18} />
           {t[lang].masterData}
        </div>
        <div className="form-group" style={{ background: '#fef3c7', padding: '15px', borderRadius: '8px', border: '1px solid #fcd34d' }}>
          <label style={{ color: '#92400e', marginTop: 0 }}>{lang === 'mr' ? 'दर मैट्रिक्स लोड करा' : 'Load Rate Matrix'}</label>
          <div style={{ display: 'flex', gap: '10px', marginTop: '10px', marginBottom: '15px', flexWrap: 'wrap' }}>
            <button 
              type="button" 
              onClick={fetchLiveRates} 
              disabled={isFetchingRates}
              className="cloud-btn"
            >
              ☁️ {isFetchingRates ? (lang === 'mr' ? "शोधत आहे..." : "Fetching...") : t[lang].loadCloud}
            </button>
          </div>
          <div style={{ padding: '10px 0', borderTop: '1px solid #fcd34d' }}>
            <label style={{ color: '#92400e', fontSize: '12px', marginTop: 0 }}>{t[lang].uploadExcel}</label>
            <input type="file" accept=".xlsx, .xls" onChange={handleExcelUpload} style={{ background: '#fff', fontSize: '12px' }} />
          </div>
          
          {tradeData.length === 0 && (
             <small style={{ marginTop: '5px', display: 'block', color: '#b45309' }}>
               {lang === 'mr' ? "कृपया दर लोड करा (Sheet 2)." : "Please load rates to populate dropdowns."}
             </small>
          )}
          {tradeData.length > 0 && (
             <small style={{ marginTop: '5px', display: 'block', color: 'green', fontWeight: 'bold' }}>
               ✅ {tradeData.length} {t[lang].ready}.
             </small>
          )}
        </div>

        <div className="section-title">
          <Building2 size={18} />
          {t[lang].section1}
        </div>
        
        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].wardNo}</label>
            <input type="text" name="wardNo" value={formData.wardNo} onChange={handleInputChange} />
          </div>
          <div className="form-group">
            <label>{t[lang].propNo}</label>
            <input type="text" name="propNo" value={formData.propNo} onChange={handleInputChange} />
          </div>
        </div>

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].partNo}</label>
            <input type="text" name="partNo" value={formData.partNo} onChange={handleInputChange} />
          </div>
          <div className="form-group">
            <label>{t[lang].plotNo}</label>
            <input type="text" name="plotNo" value={formData.plotNo} onChange={handleInputChange} />
          </div>
        </div>

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].wingGalaNo}</label>
            <input type="text" name="wingGalaNo" value={formData.wingGalaNo} onChange={handleInputChange} />
          </div>
          <div className="form-group">
            <label>{t[lang].commEstablishNo}</label>
            <input type="text" name="commEstablishNo" value={formData.commEstablishNo} onChange={handleInputChange} />
          </div>
        </div>

        <div className="form-group">
          <label>{t[lang].propDesc}</label>
          <textarea name="propDesc" value={formData.propDesc} onChange={handleInputChange} rows="2" />
        </div>

        <div className="form-group">
          <label>{t[lang].shopName}</label>
          <input type="text" name="tradeName" value={formData.tradeName} onChange={handleInputChange} />
        </div>

        <div className="form-group">
          <label>{t[lang].ownerName}</label>
          <input type="text" name="owner" value={formData.owner} onChange={handleInputChange} />
        </div>

        <div className="form-group">
          <label>{t[lang].mobile}</label>
          <input type="tel" name="mobile" value={formData.mobile} onChange={handleInputChange} maxLength="10" />
        </div>

        <div className="form-group">
          <label>{t[lang].address}</label>
          <textarea name="address" value={formData.address} onChange={handleInputChange} rows="2" />
        </div>

        <div className="section-title">
          <FileText size={18} />
          {t[lang].section2}
        </div>
        
        <div className="form-group">
          <label>{t[lang].gst}</label>
          <input type="text" name="gstNo" value={formData.gstNo} onChange={handleInputChange} />
        </div>

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].pan}</label>
            <input type="text" name="panNo" value={formData.panNo} onChange={handleInputChange} maxLength="10" />
          </div>
          <div className="form-group">
            <label>{t[lang].aadhar}</label>
            <input type="text" name="aadharNo" value={formData.aadharNo} onChange={handleInputChange} maxLength="12" />
          </div>
        </div>

        <div className="form-group">
          <label>{t[lang].shopAct}</label>
          <input type="text" name="shopActNo" value={formData.shopActNo} onChange={handleInputChange} />
        </div>

        <div className="form-group">
          <label>{t[lang].hasLicense}</label>
          <select name="hasLicense" value={formData.hasLicense} onChange={handleInputChange}>
            <option value="नाही">{t[lang].no}</option>
            <option value="हो">{t[lang].yes}</option>
          </select>
        </div>

        {formData.hasLicense === 'हो' && (
          <div className="conditional-div">
            <div className="form-group">
              <label>{t[lang].licenseNo}</label>
              <input type="text" name="licenseNo" value={formData.licenseNo} onChange={handleInputChange} />
            </div>
            <div className="grid-2">
              <div className="form-group">
                <label>{t[lang].validityFrom}</label>
                <input type="date" name="licenseFrom" value={formData.licenseFrom} onChange={handleInputChange} />
              </div>
              <div className="form-group">
                <label>{t[lang].validityTo}</label>
                <input type="date" name="licenseTo" value={formData.licenseTo} onChange={handleInputChange} />
              </div>
            </div>
          </div>
        )}

        <div className="form-group">
          <label>{t[lang].businessStartDate}</label>
          <input type="date" name="businessStartDate" value={formData.businessStartDate} onChange={handleInputChange} />
        </div>

        <div className="section-title">
          <ShieldCheck size={18} />
          {t[lang].section3}
        </div>
        
        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].constPerm}</label>
            <select name="constPermission" value={formData.constPermission} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
          <div className="form-group">
            <label>{t[lang].occCert}</label>
            <select name="occCertificate" value={formData.occCertificate} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
        </div>

        {formData.occCertificate === 'हो' && (
          <div className="conditional-div">
            <label>{t[lang].occNo}</label>
            <input type="text" name="occNo" value={formData.occNo} onChange={handleInputChange} />
          </div>
        )}

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].fire}</label>
            <select name="fireSafety" value={formData.fireSafety} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
          <div className="form-group">
            <label>{t[lang].firstAid}</label>
            <select name="firstAid" value={formData.firstAid} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
        </div>

        <div className="section-title">
          <Briefcase size={18} />
          {t[lang].section4}
        </div>
        
        <div className="form-group">
          <label>{t[lang].nature}</label>
          <input type="text" name="tradeNature" value={formData.tradeNature} onChange={handleInputChange} placeholder="उदा. किराणा, कपडे इ." />
        </div>

        <div className="form-group">
          <label>{t[lang].style}</label>
          <div className="style-grid">
            <label className="radio-label">
              <input type="radio" name="tradeStyle" value="ठोक विक्री" checked={formData.tradeStyle === 'ठोक विक्री'} onChange={handleInputChange} /> {t[lang].wholesale}
            </label>
            <label className="radio-label">
              <input type="radio" name="tradeStyle" value="किरकोळ विक्री" checked={formData.tradeStyle === 'किरकोळ विक्री'} onChange={handleInputChange} /> {t[lang].retail}
            </label>
            <label className="radio-label">
              <input type="radio" name="tradeStyle" value="साठा व्यापारी" checked={formData.tradeStyle === 'साठा व्यापारी'} onChange={handleInputChange} /> {t[lang].agent}
            </label>
          </div>
        </div>

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].type}</label>
            <select name="tradeType" value={formData.tradeType} onChange={handleInputChange}>
              <option value="मालक">{t[lang].owner}</option>
              <option value="भागीदार">{t[lang].partner}</option>
              <option value="भाडेकरी">{t[lang].renter}</option>
            </select>
          </div>
          <div className="form-group">
            <label>{t[lang].status}</label>
            <select name="tradeStatus" value={formData.tradeStatus} onChange={handleInputChange}>
              <option value="कायम">{t[lang].permanent}</option>
              <option value="तात्पुरता">{t[lang].temporary}</option>
            </select>
          </div>
        </div>

        {formData.tradeType === 'भाडेकरी' && (
           <div className="conditional-div">
             <label>{t[lang].rent}</label>
             <input type="number" name="rentAmount" value={formData.rentAmount} onChange={handleInputChange} />
           </div>
        )}

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].machine}</label>
            <select name="hasMachine" value={formData.hasMachine} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
          <div className="form-group">
            <label>{t[lang].elec}</label>
            <select name="elecBill" value={formData.elecBill} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
        </div>

        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].advt}</label>
            <select name="hasAdvt" value={formData.hasAdvt} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
          <div className="form-group">
            <label>{t[lang].board}</label>
            <select name="hasBoard" value={formData.hasBoard} onChange={handleInputChange}>
              <option value="नाही">{t[lang].no}</option>
              <option value="हो">{t[lang].yes}</option>
            </select>
          </div>
        </div>

        {formData.hasBoard === 'हो' && (
          <div className="conditional-div">
            <div className="grid-2">
              <div className="form-group" style={{ margin: 0 }}>
                <label>{t[lang].boardSize}</label>
                <input type="text" name="boardSize" value={formData.boardSize} onChange={handleInputChange} />
              </div>
              <div className="form-group" style={{ margin: 0 }}>
                <label>{t[lang].boardNo}</label>
                <input type="text" name="boardNo" value={formData.boardNo} onChange={handleInputChange} />
              </div>
            </div>
          </div>
        )}

        <div className="section-title">
          <Users size={18} />
          {t[lang].section5}
        </div>
        
        <div className="form-group">
          <label>{t[lang].total}</label>
          <input type="number" name="totalWorkers" value={formData.totalWorkers} onChange={handleInputChange} min="0" />
        </div>
        
        <div className="grid-2">
          <div className="form-group">
            <label>{t[lang].female}</label>
            <input type="number" name="femaleWorkers" value={formData.femaleWorkers} onChange={handleInputChange} min="0" />
          </div>
          <div className="form-group">
            <label>{t[lang].male}</label>
            <input type="number" name="maleWorkers" value={formData.maleWorkers} onChange={handleInputChange} min="0" />
          </div>
        </div>

        <div className="section-title">
          <Calculator size={18} />
          {t[lang].section6}
        </div>
        
        <div className="form-group">
          <label>{t[lang].tradeNo}</label>
          <select 
            name="tradeNoSelection" 
            value={formData.tradeNoSelection} 
            onChange={handleTradeSelection}
            disabled={tradeData.length === 0}
          >
            <option value="">-- {lang === 'mr' ? 'निवडा' : 'Select'} --</option>
            {tradeData.map((t, idx) => (
              <option key={`no-${idx}`} value={t.tradeNo}>{t.tradeNo}</option>
            ))}
          </select>
        </div>

        <div className="form-group">
          <label>{t[lang].category}</label>
          <div className="searchable-category">
            <input 
              type="text" 
              placeholder={t[lang].searchHint} 
              className="cat-search"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
            />
            <select 
              name="tradeCategorySelection" 
              value={formData.tradeCategorySelection} 
              onChange={handleTradeSelection}
              disabled={tradeData.length === 0}
              size="5"
              className="cat-select"
            >
              <option value="">-- {lang === 'mr' ? 'कॅटेगरी निवडा' : 'Select Category'} --</option>
              {filteredCategories.map((item, idx) => (
                <option key={`fcat-${idx}`} value={item.category}>{item.category}</option>
              ))}
            </select>
          </div>
        </div>

        <div className="form-group">
          <label>{t[lang].fee}</label>
          <input 
            type="text" 
            className="fee-box" 
            readOnly 
            value={formData.fee ? `₹ ${formData.fee}` : "₹ 0"} 
          />
        </div>

        <div className="form-group">
          <label>{t[lang].surveyor}</label>
          <input type="text" name="surveyor" value={formData.surveyor} onChange={handleInputChange} />
        </div>
        
        <div className="form-group">
          <label>{t[lang].assistant}</label>
          <input type="text" name="assistant" value={formData.assistant} onChange={handleInputChange} />
        </div>

        <div className="form-group">
          <label>{t[lang].remarks}</label>
          <textarea name="remarks" value={formData.remarks} onChange={handleInputChange} rows="2" />
        </div>

        <div className="action-buttons">
          <button type="button" className="btn btn-loc" onClick={getLocation} disabled={isLocating}>
            <MapPin size={20} />
            {isLocating ? "⌛" : t[lang].gps}
          </button>
          <div className="loc-status">{locStatus}</div>

          <button type="button" className="btn btn-save" onClick={saveData} disabled={isSubmitting}>
            <Save size={20} />
            {isSubmitting ? "⌛" : t[lang].save}
          </button>
        </div>
      </div>
    </div>
  );
}
