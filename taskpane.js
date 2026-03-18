// PhishGuard Outlook Add-in v2.9.35
// Full detection engine ported from browser extension to Office.js API

'use strict';

// ── State ──────────────────────────────────────────────────────────────────────
var vtApiKey = '';
var aiApiKey = '';
var intelCache = {};
var vtCache = {};
var whitelist = {};
var settings = { checkVT: true, checkDomain: true };
var curEmail = null;
var currentScore = null;
var claudeVerdict = null;
var reportText = '';
var reportFilename = 'phishguard-report';
var claudeResult = '';
var rptMatchIdx = -1;
var rptMatches = [];

// ── Colours / labels ───────────────────────────────────────────────────────────
var RC = { clean:'#22c55e', low:'#84cc16', medium:'#f59e0b', high:'#f97316', critical:'#ef4444' };
var RL = { clean:'CLEAN', low:'LOW RISK', medium:'MODERATE', high:'HIGH RISK', critical:'CRITICAL' };

// ── DOM helpers ────────────────────────────────────────────────────────────────
function el(tag, cls, txt) {
  var e = document.createElement(tag);
  if (cls) e.className = cls;
  if (txt != null) e.textContent = txt;
  return e;
}
function escHtml(s) {
  return String(s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}

// ── Storage (localStorage as Office add-in storage) ───────────────────────────
function lsGet(k, def) { try { var v = localStorage.getItem('pg_'+k); return v !== null ? v : def; } catch(e) { return def; } }
function lsSet(k, v) { try { localStorage.setItem('pg_'+k, v); } catch(e) {} }
function lsGetJSON(k, def) { try { var v = localStorage.getItem('pg_'+k); return v ? JSON.parse(v) : def; } catch(e) { return def; } }
function lsSetJSON(k, v) { try { localStorage.setItem('pg_'+k, JSON.stringify(v)); } catch(e) {} }

function loadSettings() {
  vtApiKey = lsGet('vtKey', '');
  aiApiKey = lsGet('aiKey', '');
  whitelist = lsGetJSON('whitelist', {});
  settings.checkVT = lsGet('checkVT', '1') === '1';
  settings.checkDomain = lsGet('checkDomain', '1') === '1';
}

// ── Whitelist ──────────────────────────────────────────────────────────────────
function normE(e) { return String(e).toLowerCase().trim(); }
function addWL(e)    { whitelist[normE(e)] = 1; lsSetJSON('whitelist', whitelist); }
function removeWL(e) { delete whitelist[normE(e)]; lsSetJSON('whitelist', whitelist); }
function isWL(email) {
  if (!email) return false;
  var e = normE(email), d = e.indexOf('@') > -1 ? e.split('@')[1] : e;
  return !!(whitelist[e] || whitelist[d] || whitelist['@'+d]);
}

// ── Domain helpers ─────────────────────────────────────────────────────────────
var EMAIL_RE = /^[\w.+\-]+@[\w.\-]+\.\w{2,}$/;
function parseDomain(s) {
  try {
    if (s.indexOf('@') > -1) return s.split('@')[1].toLowerCase().trim();
    return new URL(s.indexOf('http')===0?s:'https://'+s).hostname.toLowerCase().replace(/^www\./,'');
  } catch(e) { return s.toLowerCase().trim(); }
}
function rootDomain(d) {
  var cc=['co.uk','co.nz','co.za','co.jp','com.au','com.br','com.mx','org.uk'], parts=d.split('.');
  for (var i=0;i<cc.length;i++) if(d.slice(-(cc[i].length+1))==='.'+cc[i]) return parts.slice(-3).join('.');
  return parts.length>=2?parts.slice(-2).join('.'):d;
}
function lev(a,b) {
  if(Math.abs(a.length-b.length)>3) return 99;
  var dp=[],i,j;
  for(i=0;i<=a.length;i++){dp[i]=[];for(j=0;j<=b.length;j++)dp[i][j]=i||j;}
  for(i=1;i<=a.length;i++) for(j=1;j<=b.length;j++) dp[i][j]=a[i-1]===b[j-1]?dp[i-1][j-1]:1+Math.min(dp[i-1][j],dp[i][j-1],dp[i-1][j-1]);
  return dp[a.length][b.length];
}
function isPunycode(d) { return /xn--/i.test(d); }

// ── Brands list ────────────────────────────────────────────────────────────────
var BRANDS = {
  paypal:['paypal.com','paypal.be','paypal.co.uk','paypal.de','paypal.fr','paypal.nl'],
  amazon:['amazon.com','amazon.co.uk','amazon.de','amazon.fr','amazon.nl','amazon.es','amazon.it','amazon.com.au','amazon.ca'],
  microsoft:['microsoft.com','outlook.com','office.com','office365.com','live.com','hotmail.com','msn.com','azure.com','microsoftonline.com','sharepoint.com'],
  apple:['apple.com','icloud.com','me.com','mac.com'],
  google:['google.com','gmail.com','googlemail.com','google.be','google.co.uk','google.de','google.fr','google.nl'],
  facebook:['facebook.com','fb.com','meta.com'],
  netflix:['netflix.com'],
  linkedin:['linkedin.com'],
  twitter:['twitter.com','x.com'],
  dropbox:['dropbox.com'],
  docusign:['docusign.com','docusign.net'],
  dhl:['dhl.com','dhl.be','dhl.de','dhl.co.uk','dhl.fr','dhl.nl'],
  fedex:['fedex.com'],
  ups:['ups.com'],
  bpost:['bpost.be'],
  postnl:['postnl.nl','postnl.be'],
  belfius:['belfius.be'],
  ing:['ing.be','ing.com','ing.nl','ing.de'],
  kbc:['kbc.be','kbc.com'],
  bnpparibas:['bnpparibasfortis.be','bnpparibas.com','fintro.be'],
  argenta:['argenta.be'],
  beobank:['beobank.be'],
  crelan:['crelan.be'],
  axa:['axa.be','axa.com'],
  ebay:['ebay.com','ebay.be','ebay.co.uk','ebay.de','ebay.fr','ebay.nl'],
  steam:['steampowered.com','steamcommunity.com'],
  spotify:['spotify.com'],
  wise:['wise.com','transferwise.com'],
  revolut:['revolut.com'],
  bol:['bol.com'],
  zalando:['zalando.be','zalando.nl','zalando.de','zalando.co.uk'],
  coolblue:['coolblue.be','coolblue.nl'],
  proximus:['proximus.be','proximus.com'],
  telenet:['telenet.be'],
  voo:['voo.be'],
  orange:['orange.be'],
  base:['base.be'],
  nmbs:['nmbs.be','b-rail.be','sncb.be'],
  de_lijn:['delijn.be'],
  mivb:['mivb.be','stib.brussels'],
  nationale_loterij:['nationale-loterij.be','loterie-nationale.be'],
  immoweb:['immoweb.be'],
  vdab:['vdab.be'],
  fod_financien:['financien.belgium.be','myminfin.be'],
  itsme:['itsme.be','itsme-id.com'],
  stripe:['stripe.com'],
  shopify:['shopify.com','myshopify.com'],
  zoom:['zoom.us','zoom.com'],
  adobe:['adobe.com','adobelogin.com','acrobat.com'],
  wetransfer:['wetransfer.com'],
  whatsapp:['whatsapp.com','whatsapp.net'],
  binance:['binance.com'],
  coinbase:['coinbase.com'],
  mediamarkt:['mediamarkt.be','mediamarkt.nl','mediamarkt.de'],
  fnac:['fnac.be','fnac.com','fnac.fr'],
  decathlon:['decathlon.be','decathlon.com','decathlon.nl'],
  lidl:['lidl.be','lidl.nl','lidl.de'],
  delhaize:['delhaize.be'],
  colruyt:['colruyt.be'],
  carrefour:['carrefour.be','carrefour.com','carrefour.fr'],
  engie:['engie.be','engie.com'],
  action:['action.com','action.be']
};
function isLegit(sr,brand){var d=BRANDS[brand]||[];for(var i=0;i<d.length;i++)if(rootDomain(d[i])===sr)return true;return false;}
function brandMatch(text, brand) {
  var re = new RegExp('(?<![a-z0-9])'+brand.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')+'(?![a-z0-9])','i');
  return re.test(text);
}

// ── Platform domain filter ─────────────────────────────────────────────────────
var PLATFORM_DOMAINS = {
  'outlook.com':1,'live.com':1,'office.com':1,'office365.com':1,'microsoft.com':1,
  'google.com':1,'gmail.com':1,'googlemail.com':1,'googleapis.com':1,
  'yahoo.com':1,'proton.me':1,'protonmail.com':1,
  'cloudflare.com':1,'cloudfront.net':1,'amazonaws.com':1,'sendgrid.net':1,
  'mailchimp.com':1,'list-manage.com':1,'mailgun.org':1,'mandrillapp.com':1,
  'facebook.com':1,'linkedin.com':1,'twitter.com':1,'x.com':1,'t.co':1
};
function isPlatformDomain(rd) { return !!PLATFORM_DOMAINS[rd]; }

// ── Dangerous file extensions ──────────────────────────────────────────────────
var DANGER_EXT = /\.(exe|bat|cmd|scr|ps1|psm1|vbs|vbe|js|jse|hta|jar|msi|msp|lnk|iso|img|pif|com|dll|reg)$/i;
var SUSPICIOUS_EXT = /\.(docm|xlsm|pptm|dotm|xltm|xlam|doc|xls|ppt|pub|accdb|wbk)$/i;

// ── Analysis engine ────────────────────────────────────────────────────────────
function analyze(email) {
  var findings = [];
  if (isWL(email.fromEmail)) return { findings:[], score:0, risk:'clean', whitelisted:true };

  var sd = email.fromEmail ? parseDomain(email.fromEmail) : '';
  var sr = sd ? rootDomain(sd) : '';
  var auth = email.auth || {};

  // 1. Display name hides different email
  if (email.fromDisplay && email.fromEmail) {
    var ein = email.fromDisplay.match(/[\w.+\-]+@[\w.\-]+\.\w+/);
    if (ein && ein[0].toLowerCase() !== email.fromEmail.toLowerCase())
      findings.push({sev:'critical',cat:'Sender Spoofing',title:'Display name hides real sender',detail:'Shows "'+ein[0]+'" but actually from "'+email.fromEmail+'"'});
  }

  // 2. Reply-To differs
  if (email.replyTo && email.fromEmail) {
    var rtd = parseDomain(email.replyTo), frd = parseDomain(email.fromEmail);
    if (rootDomain(rtd) !== rootDomain(frd))
      findings.push({sev:'high',cat:'Reply-To Mismatch',title:'Reply-To is on a different domain',detail:'From: '+frd+' → Reply-To: '+rtd});
  }

  // 3. Return-Path mismatch
  if (email.returnPath && email.fromEmail) {
    var rpd = parseDomain(email.returnPath);
    if (rpd && rootDomain(rpd) !== rootDomain(parseDomain(email.fromEmail)) && rootDomain(rpd) !== sr)
      findings.push({sev:'medium',cat:'Return-Path Mismatch',title:'Return-Path domain differs from sender',detail:'Sender: '+sr+' → Return-Path: '+rootDomain(rpd)});
  }

  // 4. SPF fail
  var spf = (auth.spf||'').toLowerCase();
  if (spf.indexOf('fail')>-1 && spf.indexOf('softfail')===-1)
    findings.push({sev:'high',cat:'Authentication',title:'SPF authentication failed',detail:'SPF: '+auth.spf});
  else if (spf.indexOf('softfail')>-1)
    findings.push({sev:'medium',cat:'Authentication',title:'SPF soft fail',detail:'SPF: '+auth.spf});
  else if (spf.indexOf('none')>-1||spf.indexOf('neutral')>-1)
    findings.push({sev:'low',cat:'Authentication',title:'No SPF record found',detail:'SPF: '+auth.spf});

  // 5. DKIM fail
  var dkim = (auth.dkim||'').toLowerCase();
  if (dkim.indexOf('fail')>-1)
    findings.push({sev:'high',cat:'Authentication',title:'DKIM signature verification failed',detail:'DKIM: '+auth.dkim});
  else if (dkim.indexOf('none')>-1||!auth.dkim)
    findings.push({sev:'medium',cat:'Authentication',title:'No DKIM signature found'});

  // 6. DMARC fail
  var dmarc = (auth.dmarc||'').toLowerCase();
  if (dmarc.indexOf('fail')>-1)
    findings.push({sev:'high',cat:'Authentication',title:'DMARC authentication failed',detail:'DMARC: '+auth.dmarc});
  else if (dmarc.indexOf('none')>-1||!auth.dmarc)
    findings.push({sev:'low',cat:'Authentication',title:'No DMARC policy found',detail:'Sender domain has no DMARC policy'});

  // 7. DKIM domain mismatch
  if (email.dkimDomain && sr && rootDomain(email.dkimDomain) !== sr)
    findings.push({sev:'medium',cat:'Authentication',title:'DKIM signed by different domain',detail:'DKIM by: '+email.dkimDomain+' | From: '+sr});

  // 8. Brand impersonation check
  var subj = (email.subject||'').toLowerCase();
  var body = (email.bodyText||'').toLowerCase();
  var senderText = ((email.fromDisplay||'')+' '+(email.fromEmail||'')).toLowerCase();
  var allText = senderText+' '+subj+' '+body.substring(0,2000);

  Object.keys(BRANDS).forEach(function(brand) {
    if (!brandMatch(allText, brand.replace(/_/g,' '))) return;
    if (isLegit(sr, brand)) return;
    var brandName = brand.replace(/_/g,' ');
    // Check if brand appears in subject/body but sender domain is not legit
    if (brandMatch(subj+' '+senderText, brand.replace(/_/g,' ')))
      findings.push({sev:'critical',cat:'Brand Impersonation',title:'Impersonating '+brandName,detail:'Email claims to be from '+brandName+' but sender domain "'+sr+'" is not a legitimate '+brandName+' domain'});
  });

  // 9. Typosquat / lookalike domain
  if (sr) {
    Object.keys(BRANDS).forEach(function(brand) {
      var domains = BRANDS[brand];
      domains.forEach(function(d) {
        var rd = rootDomain(d);
        if (rd === sr) return;
        if (lev(sr, rd) <= 2 && sr !== rd)
          findings.push({sev:'high',cat:'Lookalike Domain',title:'Domain looks like '+rd,detail:'Sender domain "'+sr+'" is very similar to legitimate "'+rd+'"'});
      });
    });
  }

  // 10. Punycode / homoglyph domain
  if (sr && isPunycode(sr))
    findings.push({sev:'high',cat:'Suspicious Sender',title:'Punycode/homoglyph domain detected',detail:'Domain: '+sr+' — may visually mimic a legitimate domain'});

  // 11. Link analysis
  var links = email.links || [];
  var linkDomains = {};
  links.forEach(function(l) {
    try { var d = rootDomain(parseDomain(l.href)); if(d) linkDomains[d]=(linkDomains[d]||0)+1; } catch(e) {}
  });
  var linkDomainList = Object.keys(linkDomains).filter(function(d){ return !isPlatformDomain(d); });

  if (linkDomainList.length > 0 && sr) {
    var allSameDomain = linkDomainList.every(function(d){ return d === linkDomainList[0]; });
    if (allSameDomain && linkDomainList[0] !== sr && linkDomainList.length > 0)
      findings.push({sev:'high',cat:'Suspicious Link',title:'All links go to a single external domain',detail:'Every link points to "'+linkDomainList[0]+'" — sender is "'+sr+'"'});
    else if (linkDomainList.length > 3)
      findings.push({sev:'medium',cat:'Suspicious Link',title:'Links redirect through multiple external domains'});
  }

  if (linkDomainList.length > 0 && sr && linkDomainList[0] !== sr)
    findings.push({sev:'medium',cat:'Suspicious Sender',title:'Unknown sender domain, all links redirect through different unknown domain',detail:'From: '+sr+' → Links: '+linkDomainList.slice(0,2).join(', ')});

  // 12. Tracking pixels
  var trackingCount = (email.bodyHtml||'').match(/<img[^>]+(?:width=["']?1["']?|height=["']?1["']?|style=["'][^"']*(?:width:\s*1|height:\s*1))[^>]*>/gi)||[];
  if (trackingCount.length > 0)
    findings.push({sev:'low',cat:'Privacy',title:trackingCount.length+' tracking pixel'+(trackingCount.length>1?'s':'')+' detected',detail:'Sender can see when/where you opened this email'});

  // 13. Urgency language
  var urgencyWords = ['urgent','immediately','account suspended','verify now','click here now','limited time','expires today','24 hours','48 hours','action required','unusual activity','security alert','unauthorized access','login attempt'];
  var urgencyFound = urgencyWords.filter(function(w){ return (subj+' '+body.substring(0,1000)).indexOf(w)>-1; });
  if (urgencyFound.length >= 2)
    findings.push({sev:'medium',cat:'Social Engineering',title:'Urgency language detected',detail:'Keywords: '+urgencyFound.slice(0,3).join(', ')});

  // 14. Dangerous attachments
  (email.attachments||[]).forEach(function(att) {
    if (DANGER_EXT.test(att.name))
      findings.push({sev:'critical',cat:'Dangerous Attachment',title:'Executable attachment: '+att.name,detail:'File type can execute malicious code'});
    else if (SUSPICIOUS_EXT.test(att.name))
      findings.push({sev:'high',cat:'Suspicious Attachment',title:'Macro-enabled Office file: '+att.name,detail:'May contain malicious macros'});
  });

  // 15. Free hosting / firebase links
  var freeHosts = ['firebaseapp.com','web.app','pages.dev','netlify.app','vercel.app','glitch.me','repl.co','onrender.com'];
  links.forEach(function(l) {
    freeHosts.forEach(function(fh) {
      if (l.href.indexOf(fh)>-1)
        findings.push({sev:'high',cat:'Suspicious Link',title:'Link hosted on free hosting platform',detail:l.href.substring(0,80)});
    });
  });

  // Calculate score
  var W = {critical:40,high:20,medium:10,low:5,info:0};
  var score = 0;
  findings.forEach(function(f){ score += W[f.sev]||0; });
  score = Math.min(score, 100);

  var risk = score===0?'clean':score<20?'low':score<40?'medium':score<60?'high':'critical';
  return { findings:findings, score:score, risk:risk };
}

// ── RDAP domain lookup (direct fetch, no background SW needed) ─────────────────
function vcardName(ent){try{var v=ent.vcardArray&&ent.vcardArray[1]?ent.vcardArray[1]:[];for(var i=0;i<v.length;i++){if(v[i][0]==='fn'&&v[i][3])return String(v[i][3]).trim();if(v[i][0]==='org'&&v[i][3]){var o=v[i][3];return String(Array.isArray(o)?o[0]:o).trim();}}}catch(e){}return'';}
function vcardCountry(ent){try{var v=ent.vcardArray&&ent.vcardArray[1]?ent.vcardArray[1]:[];for(var i=0;i<v.length;i++){if(v[i][0]==='adr'&&v[i][3]){var a=v[i][3];if(Array.isArray(a))return String(a[a.length-1]).trim();}}}catch(e){}return'';}

function parseRdapDomain(data, info) {
  (data.events||[]).forEach(function(ev) {
    var ea=(ev.eventAction||'').toLowerCase();
    if(!info.regDate&&(ea==='registration'||ea==='registered'||ea.indexOf('creat')>-1))info.regDate=ev.eventDate?ev.eventDate.substring(0,10):null;
    if(!info.expDate&&(ea==='expiration'||ea.indexOf('expir')>-1))info.expDate=ev.eventDate?ev.eventDate.substring(0,10):null;
  });
  if(info.regDate)info.ageDays=Math.floor((Date.now()-new Date(info.regDate).getTime())/86400000);
  info.domainStatus=(data.status||[]).join(', ');
  (data.entities||[]).forEach(function(ent) {
    var name=vcardName(ent),country=vcardCountry(ent);
    (ent.roles||[]).forEach(function(role) {
      role=role.toLowerCase();
      if(role==='registrar'&&!info.registrar)info.registrar=name||ent.handle||'';
      if((role==='registrant'||role==='administrative')&&!info.registrant){info.registrant=name||'';if(country)info.regCountry=country;}
    });
    if(!info.regCountry&&country)info.regCountry=country;
    (ent.entities||[]).forEach(function(ne){var nn=vcardName(ne);(ne.roles||[]).forEach(function(r){if(r.toLowerCase()==='registrar'&&!info.registrar)info.registrar=nn||ne.handle||'';});});
  });
  if(!info.regCountry&&data.country)info.regCountry=data.country;
}
function parseRdapIp(data, info) {
  info.ipCountry=data.country||'';
  (data.entities||[]).forEach(function(ent){(ent.roles||[]).forEach(function(r){if((r==='registrant'||r==='technical')&&!info.ipOrg)info.ipOrg=vcardName(ent)||'';});});
}

function lookupDomain(domain, onUpdate) {
  var rd = rootDomain(domain);
  if (intelCache[rd] && intelCache[rd].complete) { onUpdate(intelCache[rd]); return; }
  if (intelCache[rd] && intelCache[rd].loading) { intelCache[rd]._cbs = intelCache[rd]._cbs||[]; intelCache[rd]._cbs.push(onUpdate); return; }
  intelCache[rd] = { domain:rd, loading:true, _cbs:[] };
  var info = intelCache[rd];

  // Direct RDAP fetch (Office add-ins can make cross-origin requests)
  fetch('https://rdap.org/domain/'+rd)
    .then(function(r){ return r.ok ? r.json() : null; })
    .then(function(data) {
      if (data) parseRdapDomain(data, info);
      // Now get IPs via DNS
      return fetch('https://dns.google/resolve?name='+rd+'&type=A').then(function(r){ return r.ok?r.json():null; });
    })
    .then(function(dns) {
      if (dns && dns.Answer) {
        info.ips = dns.Answer.filter(function(a){return a.type===1;}).map(function(a){return a.data;});
        if (info.ips.length > 0) {
          return fetch('https://rdap.org/ip/'+info.ips[0]).then(function(r){ return r.ok?r.json():null; });
        }
      }
      return null;
    })
    .then(function(ipData) {
      if (ipData) parseRdapIp(ipData, info);
      info.loading = false; info.complete = true;
      onUpdate(info);
      (info._cbs||[]).forEach(function(cb){cb(info);}); info._cbs = [];
    })
    .catch(function() {
      info.loading = false; info.complete = true;
      onUpdate(info);
      (info._cbs||[]).forEach(function(cb){cb(info);}); info._cbs = [];
    });
}

function formatAge(d) {
  if(d===null||d===undefined)return'—';
  if(d<1)return'today';if(d<30)return d+' days';
  if(d<365)return Math.floor(d/30)+' months';
  return(d/365).toFixed(1)+' years';
}
function ageClass(d) {
  if(d===null||d===undefined)return'';
  if(d<30)return'danger';if(d<180)return'warn';return'ok';
}

// ── VT lookup (direct fetch, Office add-ins allow cross-origin) ────────────────
function vtLookupUrl(url, cb) {
  if (!vtApiKey) { cb({status:'no_key'}); return; }
  var urlb64 = btoa(url).replace(/=/g,'');
  if (vtCache['url:'+urlb64]) { cb(vtCache['url:'+urlb64]); return; }
  fetch('https://www.virustotal.com/api/v3/urls/'+urlb64, { headers:{'x-apikey':vtApiKey} })
    .then(function(r){ return r.ok?r.json():null; })
    .then(function(data) {
      if (!data) { cb({status:'error'}); return; }
      var stats=(data.data&&data.data.attributes&&data.data.attributes.last_analysis_stats)||{};
      var result={malicious:stats.malicious||0,suspicious:stats.suspicious||0,
        total:(stats.malicious||0)+(stats.suspicious||0)+(stats.undetected||0),
        status:((stats.malicious||0)>0?'malicious':((stats.suspicious||0)>0?'suspicious':'clean'))};
      vtCache['url:'+urlb64]=result; cb(result);
    })
    .catch(function(){ cb({status:'error'}); });
}

// ── Office.js email extraction ─────────────────────────────────────────────────
function extractEmailFromOffice(callback) {
  var item = Office.context.mailbox.item;
  if (!item) { callback(null); return; }

  var email = {
    platform: 'Outlook Desktop',
    subject: item.subject || '',
    fromEmail: '',
    fromDisplay: '',
    replyTo: '',
    returnPath: '',
    dkimDomain: '',
    auth: { spf:'', dkim:'', dmarc:'' },
    attachments: [],
    links: [],
    bodyHtml: '',
    bodyText: '',
    rawHeaders: ''
  };

  // Sender
  if (item.from) {
    email.fromEmail = (item.from.emailAddress || '').toLowerCase();
    email.fromDisplay = item.from.displayName || '';
  }

  // Attachments
  (item.attachments || []).forEach(function(att) {
    email.attachments.push({
      name: att.name || '',
      ext: (att.name||'').split('.').pop().toLowerCase(),
      size: att.size || 0,
      contentType: att.contentType || ''
    });
  });

  // Body HTML for link extraction + tracking pixel detection
  item.body.getAsync(Office.CoercionType.Html, function(bodyResult) {
    if (bodyResult.status === Office.AsyncResultStatus.Succeeded) {
      email.bodyHtml = bodyResult.value || '';
      // Extract links from HTML
      email.links = extractLinksFromHtml(email.bodyHtml);
      // Plain text approximation
      email.bodyText = email.bodyHtml.replace(/<[^>]+>/g,' ').substring(0,3000);
    }

    // Internet headers (SPF, DKIM, DMARC, Reply-To, Return-Path)
    if (item.internetHeaders) {
      item.internetHeaders.getAsync(['Authentication-Results','DKIM-Signature','Reply-To','Return-Path','Received-SPF'], function(hdrResult) {
        if (hdrResult.status === Office.AsyncResultStatus.Succeeded) {
          var hdrs = hdrResult.value || {};

          // Authentication-Results parsing
          var authHeader = (hdrs['Authentication-Results']||'').toLowerCase();
          if (authHeader) {
            email.rawHeaders += 'Authentication-Results: '+hdrs['Authentication-Results']+'\n';
            // SPF
            var spfM = authHeader.match(/spf=(\S+)/);
            if (spfM) email.auth.spf = spfM[1];
            // DKIM
            var dkimM = authHeader.match(/dkim=(\S+)/);
            if (dkimM) {
              email.auth.dkim = dkimM[1];
              var dkimDomM = authHeader.match(/dkim=\S+[^;]*d=([^;\s]+)/);
              if (dkimDomM) email.dkimDomain = dkimDomM[1].toLowerCase().trim();
            }
            // DMARC
            var dmarcM = authHeader.match(/dmarc=(\S+)/);
            if (dmarcM) email.auth.dmarc = dmarcM[1];
          }

          // DKIM-Signature domain
          var dkimSig = hdrs['DKIM-Signature']||'';
          if (dkimSig && !email.dkimDomain) {
            var dsM = dkimSig.match(/d=([^;\s]+)/);
            if (dsM) email.dkimDomain = dsM[1].toLowerCase().trim();
          }

          // Reply-To
          var rt = hdrs['Reply-To']||'';
          if (rt) {
            var rtM = rt.match(/[\w.+\-]+@[\w.\-]+\.\w{2,}/);
            if (rtM) email.replyTo = rtM[0].toLowerCase();
            email.rawHeaders += 'Reply-To: '+rt+'\n';
          }

          // Return-Path
          var rp = hdrs['Return-Path']||'';
          if (rp) {
            var rpM = rp.match(/[\w.+\-]+@[\w.\-]+\.\w{2,}/);
            if (rpM) email.returnPath = rpM[0].toLowerCase();
            email.rawHeaders += 'Return-Path: '+rp+'\n';
          }
        }
        callback(email);
      });
    } else {
      callback(email);
    }
  });
}

function extractLinksFromHtml(html) {
  var links = [], seen = {};
  var re = /href=["']([^"']+)["']/gi, m;
  while ((m = re.exec(html)) !== null) {
    var href = m[1];
    if (!href || href.indexOf('mailto:')===0 || href.indexOf('#')===0) continue;
    // Unwrap Outlook safelinks
    try {
      if (/safelinks\.protection\.outlook\.com/i.test(href)) {
        var u = new URL(href);
        var orig = u.searchParams.get('url') || u.searchParams.get('URL');
        if (orig) href = decodeURIComponent(orig);
      }
    } catch(e) {}
    if (!seen[href]) { seen[href]=1; links.push({href:href}); }
  }
  return links;
}

// ── Report text builder ────────────────────────────────────────────────────────
function buildReportText(email) {
  var result = currentScore;
  var auth = email.auth || {};
  var emailDomains = {};
  if(email.fromEmail){var p=email.fromEmail.split('@');if(p[1])emailDomains[p[1].toLowerCase()]=1;}
  if(email.replyTo){var p2=email.replyTo.split('@');if(p2[1])emailDomains[p2[1].toLowerCase()]=1;}
  if(email.returnPath){var p3=email.returnPath.split('@');if(p3[1])emailDomains[p3[1].toLowerCase()]=1;}

  var intelLines = ['\n=== Domain Intelligence ==='];
  Object.keys(intelCache).forEach(function(d){
    if(Object.keys(emailDomains).length && !emailDomains[d]) return;
    var info = intelCache[d]; if(!info) return;
    intelLines.push('\n['+d+']');
    if(info.regDate)    intelLines.push('Created   : '+info.regDate);
    if(info.expDate)    intelLines.push('Expires   : '+info.expDate);
    if(info.ageDays!=null) intelLines.push('Age       : '+formatAge(info.ageDays));
    if(info.registrar)  intelLines.push('Registrar : '+info.registrar);
    if(info.registrant) intelLines.push('Registrant: '+info.registrant);
    if(info.regCountry) intelLines.push('Country   : '+info.regCountry);
    if(info.ips&&info.ips.length) intelLines.push('IP(s)     : '+info.ips.join(', '));
    if(info.ipCountry)  intelLines.push('IP Country: '+info.ipCountry);
    if(info.ipOrg)      intelLines.push('IP Org    : '+info.ipOrg);
    if(info.asn)        intelLines.push('ASN       : '+info.asn);
    if(info.domainStatus) intelLines.push('Status    : '+info.domainStatus);
  });

  var W = {critical:40,high:20,medium:10,low:5};
  var SEV_ORDER = ['critical','high','medium','low','info'];
  var findingsReport;
  if(result && result.findings && result.findings.length){
    var sorted = result.findings.slice().sort(function(a,b){return SEV_ORDER.indexOf(a.sev)-SEV_ORDER.indexOf(b.sev);});
    var sevCounts = {}; SEV_ORDER.forEach(function(s){sevCounts[s]=0;});
    sorted.forEach(function(f){sevCounts[f.sev]=(sevCounts[f.sev]||0)+1;});
    var summaryParts = []; SEV_ORDER.forEach(function(s){if(sevCounts[s]) summaryParts.push(sevCounts[s]+' '+s);});
    findingsReport = '=== Risk Assessment ===\n'
      +'Score    : '+(result.score||0)+'/100\n'
      +'Level    : '+(result.risk||'clean').toUpperCase()+'\n'
      +'Findings : '+sorted.length+' ('+summaryParts.join(', ')+')'+'\n\n'
      +'=== Findings ('+sorted.length+') ===\n';
    sorted.forEach(function(f,i){
      findingsReport += '\n['+(i+1)+'] ['+f.sev.toUpperCase()+'] '+f.cat+'\n'
        +'     '+f.title+'\n'
        +(f.detail ? '     '+f.detail+'\n' : '')
        +'     Score contribution: +'+(W[f.sev]||0)+'\n';
    });
    findingsReport += '\n';
  } else {
    findingsReport = '=== Risk Assessment ===\nScore    : 0/100\nLevel    : CLEAN\nFindings : None\n\n';
  }

  var claudeBlock = '';
  if (claudeVerdict) {
    claudeBlock = '=== Claude AI Assessment ===\n'
      + 'Verdict        : ' + claudeVerdict.verdict + '\n'
      + (claudeVerdict.summary     ? 'Summary        : ' + claudeVerdict.summary + '\n' : '')
      + (claudeVerdict.indicators  ? 'Key Indicators :\n' + claudeVerdict.indicators + '\n' : '')
      + (claudeVerdict.recommendation ? 'Recommendation : ' + claudeVerdict.recommendation + '\n' : '')
      + (claudeVerdict.confidence  ? 'Confidence     : ' + claudeVerdict.confidence + '\n' : '')
      + '\n';
  }

  return claudeBlock
    + '=== PhishGuard Analysis Report ===\n'
    + 'Generated: '+new Date().toISOString().replace('T',' ').substring(0,19)+' UTC\n'
    + 'Platform : '+email.platform+'\n\n'
    + findingsReport
    + '=== Email Headers ===\n'
    + 'From       : '+(email.fromDisplay ? email.fromDisplay+' <'+email.fromEmail+'>' : email.fromEmail||'—')+'\n'
    + 'Subject    : '+(email.subject||'—')+'\n'
    + 'Reply-To   : '+(email.replyTo||'—')+'\n'
    + 'Return-Path: '+(email.returnPath||'—')+'\n'
    + 'DKIM by    : '+(email.dkimDomain||'(not found)')+'\n\n'
    + '=== Authentication ===\n'
    + 'SPF   : '+(auth.spf  ||'(not visible)')+'\n'
    + 'DKIM  : '+(auth.dkim ||'(not visible)')+'\n'
    + 'DMARC : '+(auth.dmarc||'(not visible)')+'\n'
    + intelLines.join('\n')+'\n\n'
    + '=== Raw Headers Found ===\n'+(email.rawHeaders||'(none)')+'\n\n'
    + '=== How to get full raw headers ===\n'
    + '  Outlook Desktop: File → Properties → Internet headers\n'
    + '  Outlook on Web : ··· → View message source\n';
}

// ── UI rendering ───────────────────────────────────────────────────────────────
function renderResult(email, result) {
  var body = document.getElementById('pgBody');
  body.innerHTML = '';

  if (result.whitelisted) {
    var wb = el('div','pg-sbox');
    wb.innerHTML = '<div class="pg-slabel">Whitelisted</div><div class="pg-semail">'+escHtml(email.fromEmail)+'</div>';
    body.appendChild(wb);
    body.appendChild(makeWlBtn(email));
    body.appendChild(makeReportBtn());
    renderWlSection(body);
    return;
  }

  var section = el('div','pg-section');

  // Risk meter
  var rc = RC[result.risk]||'#22c55e';
  var meter = el('div','pg-meter');
  var rl = el('div','pg-risk-label', RL[result.risk]||'CLEAN'); rl.style.color = rc;
  var barBg = el('div','pg-bar-bg');
  var bar = el('div','pg-bar'); bar.style.width = result.score+'%'; bar.style.background = rc;
  barBg.appendChild(bar);
  meter.appendChild(rl); meter.appendChild(barBg);
  meter.appendChild(el('div','pg-score','Score: '+result.score+'/100'));
  section.appendChild(meter);

  // Sender box
  var sbox = el('div','pg-sbox');
  sbox.appendChild(el('div','pg-slabel','From'));
  if (email.fromDisplay) sbox.appendChild(el('div','pg-sname',email.fromDisplay));
  sbox.appendChild(el('div','pg-semail',email.fromEmail||'—'));
  if (email.subject) sbox.appendChild(el('div','pg-ssubj',email.subject.substring(0,80)+(email.subject.length>80?'…':'')));
  section.appendChild(sbox);

  section.appendChild(makeWlBtn(email));

  // Claude AI box
  var aiBox = el('div','pg-ai-box');
  aiBox.style.display = 'none';
  if (claudeVerdict) { aiBox.style.display=''; renderClaudeVerdictInBox(aiBox); }
  section.appendChild(aiBox);

  // Buttons
  var btnWrap = el('div','');
  btnWrap.style.cssText = 'margin:0 12px 3px;display:flex;flex-direction:column;gap:4px;';
  var reportBtn = el('button','pg-hbtn','📋 View PhishGuard Report');
  reportBtn.onclick = function(){ openReport(email); };
  var claudeBtn = el('button','pg-hbtn ai','🤖 Ask Claude');
  claudeBtn.onclick = function(){ runSidebarClaude(email, aiBox); };
  btnWrap.appendChild(reportBtn);
  btnWrap.appendChild(claudeBtn);
  section.appendChild(btnWrap);
  body.appendChild(section);

  // Findings
  if (result.findings.length === 0) {
    body.appendChild(el('div','pg-nf','✓ No phishing indicators detected'));
  } else {
    body.appendChild(el('div','pg-sec-title',result.findings.length+' Finding'+(result.findings.length!==1?'s':'')));
    var ord = {critical:0,high:1,medium:2,low:3,info:4};
    result.findings.slice().sort(function(a,b){return(ord[a.sev]||5)-(ord[b.sev]||5);}).forEach(function(f){
      body.appendChild(renderFinding(f));
    });
  }

  // Attachments
  if (email.attachments && email.attachments.length > 0) {
    body.appendChild(el('div','pg-divider'));
    body.appendChild(el('div','pg-sec-title','Attachments'));
    email.attachments.forEach(function(att) {
      var card = el('div','pg-att');
      var row = el('div','pg-att-row');
      var name = el('div','pg-att-name',att.name);
      var pill = el('div','pg-att-status pg-att-unknown','—');
      if (DANGER_EXT.test(att.name)) { pill.className='pg-att-status pg-att-danger'; pill.textContent='DANGER'; }
      else if (SUSPICIOUS_EXT.test(att.name)) { pill.className='pg-att-status pg-att-warn'; pill.textContent='Suspicious'; }
      else if (vtApiKey && settings.checkVT) {
        pill.className='pg-att-status pg-att-scanning'; pill.textContent='⟳ VT…';
        // VT URL check for links near the attachment name (best effort in add-in context)
        pill.className='pg-att-status pg-att-unknown'; pill.textContent='No VT hash';
      } else {
        pill.className='pg-att-status pg-att-unknown'; pill.textContent='Unknown';
      }
      row.appendChild(name); row.appendChild(pill);
      card.appendChild(row);
      body.appendChild(card);
    });
  }

  // Links VT scan
  if (vtApiKey && settings.checkVT && email.links && email.links.length > 0) {
    body.appendChild(el('div','pg-divider'));
    body.appendChild(el('div','pg-sec-title','Link VT Scan'));
    var seen = {};
    email.links.slice(0,5).forEach(function(l) {
      var rd = ''; try { rd = rootDomain(parseDomain(l.href)); } catch(e){}
      if (!rd || isPlatformDomain(rd) || seen[rd]) return;
      seen[rd]=1;
      var card = el('div','pg-att');
      var row = el('div','pg-att-row');
      var name = el('div','pg-att-name',rd);
      var pill = el('div','pg-att-status pg-att-scanning','⟳ VT…');
      row.appendChild(name); row.appendChild(pill); card.appendChild(row);
      body.appendChild(card);
      vtLookupUrl(l.href, function(vt) {
        if (vt.status==='malicious'||vt.malicious>0) { pill.className='pg-att-status pg-att-danger'; pill.textContent='Malicious ('+vt.malicious+')'; }
        else if (vt.status==='suspicious'||vt.suspicious>0) { pill.className='pg-att-status pg-att-warn'; pill.textContent='Suspicious ('+vt.suspicious+')'; }
        else if (vt.status==='clean') { pill.className='pg-att-status pg-att-clean'; pill.textContent='Clean'; }
        else if (vt.status==='no_key') { pill.className='pg-att-status pg-att-unknown'; pill.textContent='No key'; }
        else { pill.className='pg-att-status pg-att-unknown'; pill.textContent='Not in VT'; }
      });
    });
  }

  // Domain intelligence
  if (settings.checkDomain && email.fromEmail) {
    body.appendChild(el('div','pg-divider'));
    var intelHeader = el('div','pg-sec-title','Domain Intelligence');
    var intelNote = el('div','');
    intelNote.style.cssText='font-size:9px;color:#30363d;padding:0 12px 3px;word-break:break-all;';
    intelNote.textContent='from: '+email.fromEmail;
    body.appendChild(intelHeader);
    body.appendChild(intelNote);

    var domainsToLookup = {};
    if (email.fromEmail) { var d1=email.fromEmail.split('@')[1]; if(d1)domainsToLookup[d1.toLowerCase()]='sender'; }
    if (email.replyTo) { var d2=email.replyTo.split('@')[1]; if(d2&&!domainsToLookup[d2.toLowerCase()])domainsToLookup[d2.toLowerCase()]='reply-to'; }
    if (email.dkimDomain) { if(!domainsToLookup[email.dkimDomain.toLowerCase()])domainsToLookup[email.dkimDomain.toLowerCase()]='dkim'; }
    // Add first non-platform link domain
    (email.links||[]).forEach(function(l){
      var rd=''; try{rd=rootDomain(parseDomain(l.href));}catch(e){}
      if(rd&&!isPlatformDomain(rd)&&!domainsToLookup[rd])domainsToLookup[rd]='link';
    });

    Object.keys(domainsToLookup).forEach(function(domain) {
      var card = renderIntelCard(domain, domainsToLookup[domain], body);
      lookupDomain(domain, function(info) { updateIntelCard(card, info); });
    });
  }

  renderWlSection(body);

  body.appendChild(el('div','pg-footer','PhishGuard v2.9.35'));
}

function renderFinding(f) {
  var div = el('div','pg-finding pg-f-'+f.sev);
  var hdr = el('div','pg-fhdr');
  var badge = el('span','pg-badge pg-b-'+f.sev, f.sev.toUpperCase());
  var cat = el('span','pg-cat',f.cat);
  hdr.appendChild(badge); hdr.appendChild(cat);
  div.appendChild(hdr);
  div.appendChild(el('div','pg-ftitle',f.title));
  if (f.detail) div.appendChild(el('div','pg-fdetail',f.detail));
  return div;
}

function renderIntelCard(domain, type, body) {
  var card = el('div','pg-intel-card open');
  var hdr = el('div','pg-intel-hdr');
  hdr.appendChild(el('span','pg-intel-domain',domain));
  hdr.appendChild(el('span','pg-intel-type',type));
  hdr.appendChild(el('span','pg-intel-arrow','▶'));
  hdr.onclick = function(){ card.classList.toggle('open'); };
  var cardBody = el('div','pg-intel-body');
  addIntelRow(cardBody,'created','…');
  addIntelRow(cardBody,'expires','…');
  addIntelRow(cardBody,'age','…');
  addIntelRow(cardBody,'registrar','…');
  addIntelRow(cardBody,'ip','…');
  addIntelRow(cardBody,'ip-country','…');
  addIntelRow(cardBody,'ip-org','…');
  card.appendChild(hdr); card.appendChild(cardBody);
  body.appendChild(card);
  return card;
}

function addIntelRow(parent, field, val) {
  var row = el('div','pg-intel-row'); row.setAttribute('data-field',field);
  row.appendChild(el('div','pg-intel-key',field));
  row.appendChild(el('div','pg-intel-val',val));
  parent.appendChild(row);
}

function updateIntelCard(card, info) {
  function setRow(field, val, cls) {
    var row = card.querySelector('[data-field="'+field+'"]');
    if (!row) return;
    var v = row.querySelector('.pg-intel-val');
    if (v) { v.textContent = val; v.className = 'pg-intel-val'+(cls?' '+cls:''); }
  }
  setRow('created', info.regDate||'—');
  setRow('expires', info.expDate||'—');
  setRow('age', info.ageDays!=null?formatAge(info.ageDays):'—', ageClass(info.ageDays));
  setRow('registrar', info.registrar||'—');
  setRow('ip', info.ips&&info.ips.length?info.ips.join(', '):'—');
  setRow('ip-country', info.ipCountry||'—');
  setRow('ip-org', info.ipOrg||'—');
}

function makeWlBtn(email) {
  var isWled = isWL(email.fromEmail);
  var btn = el('button', 'pg-wlbtn'+(isWled?' active':''), isWled?'✓ Whitelisted sender':'＋ Whitelist sender');
  btn.onclick = function() {
    if (isWL(email.fromEmail)) { removeWL(email.fromEmail); btn.textContent='＋ Whitelist sender'; btn.classList.remove('active'); }
    else { addWL(email.fromEmail); btn.textContent='✓ Whitelisted sender'; btn.classList.add('active'); }
  };
  return btn;
}

function makeReportBtn() {
  var btn = el('button','pg-hbtn','📋 View PhishGuard Report');
  btn.onclick = function(){ if(curEmail) openReport(curEmail); };
  return btn;
}

function renderWlSection(body) {
  var entries = Object.keys(whitelist);
  if (entries.length === 0) return;
  body.appendChild(el('div','pg-divider'));
  body.appendChild(el('div','pg-sec-title','Whitelist'));
  var sec = el('div','pg-wlsection');
  entries.forEach(function(e) {
    var row = el('div','pg-wlentry');
    row.appendChild(el('span','',e));
    var rm = el('button','pg-wlremove','✕');
    rm.onclick = function(){ removeWL(e); if(curEmail&&currentScore) renderResult(curEmail, currentScore); };
    row.appendChild(rm); sec.appendChild(row);
  });
  body.appendChild(sec);
}

// ── Claude sidebar analysis ────────────────────────────────────────────────────
function extractClaudeSection(text, heading) {
  var headings = ['VERDICT','SUMMARY','KEY INDICATORS','RECOMMENDATION','CONFIDENCE'];
  var idx = headings.indexOf(heading);
  var nextHeadings = headings.slice(idx+1).map(function(h){return h+'[:\\s]';});
  var re = new RegExp(heading+'[:\\s]*([\\s\\S]*?)(?='+nextHeadings.join('|')+'|$)','i');
  var m = text.match(re);
  return m ? m[1].trim() : '';
}

function renderClaudeVerdictInBox(box) {
  if (!claudeVerdict) return;
  box.innerHTML = '';
  var v = claudeVerdict.verdict;
  var cls = v==='PHISHING'?'phishing':v==='SUSPICIOUS'||v==='SPAM'?'suspicious':v==='LEGITIMATE'?'legitimate':'unknown';
  box.appendChild(el('div','pg-ai-verdict '+cls,'🤖 '+v));
  if (claudeVerdict.summary) { box.appendChild(el('div','pg-ai-label','Summary')); box.appendChild(el('div','pg-ai-summary',claudeVerdict.summary)); }
  if (claudeVerdict.indicators) { box.appendChild(el('div','pg-ai-label','Key Indicators')); box.appendChild(el('div','pg-ai-summary',claudeVerdict.indicators)); }
  if (claudeVerdict.recommendation) { box.appendChild(el('div','pg-ai-label','Recommendation')); box.appendChild(el('div','pg-ai-summary',claudeVerdict.recommendation)); }
  if (claudeVerdict.confidence) { box.appendChild(el('div','pg-ai-label','Confidence')); box.appendChild(el('div','pg-ai-summary',claudeVerdict.confidence)); }
}

function runSidebarClaude(email, aiBox) {
  if (!aiApiKey) { alert('Set your Claude API key in Settings (⚙) first.'); return; }
  aiBox.style.display = '';
  aiBox.innerHTML = '<div class="pg-ai-running">⟳ Asking Claude…</div>';
  var rt = buildReportText(email);
  var prompt = 'You are a forensic email security analyst. Analyse the following PhishGuard report and provide a concise expert assessment.\n\nRespond in this exact structure:\n\nVERDICT: [PHISHING / SUSPICIOUS / LEGITIMATE / UNKNOWN]\n\nSUMMARY:\n(2-3 sentences)\n\nKEY INDICATORS:\n- (list red flags or trust signals)\n\nRECOMMENDATION:\n(one clear sentence)\n\nCONFIDENCE: [HIGH / MEDIUM / LOW] — (reason)\n\n--- BEGIN REPORT ---\n'+rt+'\n--- END REPORT ---';

  fetch('https://api.anthropic.com/v1/messages', {
    method:'POST',
    headers:{ 'Content-Type':'application/json', 'x-api-key':aiApiKey, 'anthropic-version':'2023-06-01', 'anthropic-dangerous-direct-browser-access':'true' },
    body:JSON.stringify({ model:'claude-sonnet-4-20250514', max_tokens:600, messages:[{role:'user',content:prompt}] })
  })
  .then(function(r){ return r.json(); })
  .then(function(data) {
    var text = data.content&&data.content[0] ? data.content[0].text : '';
    if (!text) { aiBox.innerHTML='<div class="pg-ai-running">✗ Empty response</div>'; return; }
    var verdictM = text.match(/VERDICT[:\s]+([^\n]+)/i);
    var v = verdictM ? verdictM[1].trim().toUpperCase() : 'UNKNOWN';
    if(v.indexOf('PHISHING')>=0)v='PHISHING';
    else if(v.indexOf('SUSPICIOUS')>=0)v='SUSPICIOUS';
    else if(v.indexOf('SPAM')>=0)v='SPAM';
    else if(v.indexOf('LEGITIMATE')>=0)v='LEGITIMATE';
    claudeVerdict = {
      verdict: v,
      summary: extractClaudeSection(text,'SUMMARY'),
      indicators: extractClaudeSection(text,'KEY INDICATORS'),
      recommendation: extractClaudeSection(text,'RECOMMENDATION'),
      confidence: extractClaudeSection(text,'CONFIDENCE')
    };
    renderClaudeVerdictInBox(aiBox);
  })
  .catch(function(e){ aiBox.innerHTML='<div class="pg-ai-running">✗ '+escHtml(String(e))+'</div>'; });
}

// ── Report modal ───────────────────────────────────────────────────────────────
function openReport(email) {
  reportText = buildReportText(email);
  reportFilename = (email.subject||'report').replace(/[^\w\s-]/g,'').trim().replace(/\s+/g,'-').substring(0,50)||'phishguard-report';
  var pre = document.getElementById('rptPre');
  pre.textContent = reportText;
  document.getElementById('reportModal').classList.add('open');
  // Pre-fill API key if available
  var keyEl = document.getElementById('pg-apikey');
  if (keyEl && aiApiKey) keyEl.value = aiApiKey;
}

function closeReport() {
  document.getElementById('reportModal').classList.remove('open');
}

// ── Report Claude analysis ─────────────────────────────────────────────────────
async function runReportClaude() {
  var keyEl = document.getElementById('pg-apikey');
  var key = (keyEl ? keyEl.value.trim() : '') || aiApiKey;
  if (!key) { document.getElementById('pg-claude-status').textContent='⚠ Enter your Anthropic API key above.'; return; }
  if (!reportText) { document.getElementById('pg-claude-status').textContent='⚠ No report data.'; return; }

  var btn = document.getElementById('pg-analyse-btn');
  btn.disabled = true; btn.textContent = '⟳ Analysing…';
  document.getElementById('pg-add-report-btn').style.display = 'none';
  claudeResult = '';

  var statusEl = document.getElementById('pg-claude-status');
  var respEl = document.getElementById('pg-cp-response');
  statusEl.style.display = 'none'; respEl.style.display = 'block';
  respEl.innerHTML = '<div id="rpt-stream-out" style="white-space:pre-wrap;font-size:11px;line-height:1.7;color:#c9d1d9"></div><span style="display:inline-block;width:7px;height:11px;background:#c9d1d9;animation:blink .7s step-end infinite;vertical-align:text-bottom;margin-left:2px" id="rpt-cur"></span>';

  var prompt = 'You are a forensic email security analyst. Analyse the following PhishGuard report and provide a concise expert assessment.\n\nRespond in this exact structure:\n\nVERDICT: [PHISHING / SUSPICIOUS / LEGITIMATE / UNKNOWN]\n\nSUMMARY:\n(2-3 sentences: what this email is, who it pretends to be, what the attacker wants)\n\nKEY INDICATORS:\n- (list the most important red flags or trust signals, one per line)\n\nRECOMMENDATION:\n(one clear sentence: what the recipient should do)\n\nCONFIDENCE: [HIGH / MEDIUM / LOW] — (one-line reason)\n\n--- BEGIN REPORT ---\n'+reportText+'\n--- END REPORT ---';

  try {
    var response = await fetch('https://api.anthropic.com/v1/messages', {
      method:'POST',
      headers:{ 'Content-Type':'application/json', 'x-api-key':key, 'anthropic-version':'2023-06-01', 'anthropic-dangerous-direct-browser-access':'true' },
      body:JSON.stringify({ model:'claude-sonnet-4-20250514', max_tokens:800, stream:true, messages:[{role:'user',content:prompt}] })
    });

    if (!response.ok) {
      var err = await response.json().catch(function(){return{};});
      statusEl.style.display=''; statusEl.textContent='✗ API error: '+((err.error&&err.error.message)||'HTTP '+response.status);
      respEl.style.display='none'; btn.disabled=false; btn.textContent='✦ Analyse with Claude'; return;
    }

    var reader = response.body.getReader(), decoder = new TextDecoder(), buf='';
    var out = document.getElementById('rpt-stream-out');
    while (true) {
      var chunk = await reader.read(); if (chunk.done) break;
      buf += decoder.decode(chunk.value,{stream:true});
      var lines = buf.split('\n'); buf = lines.pop();
      for (var i=0;i<lines.length;i++) {
        var line = lines[i].trim();
        if (!line.startsWith('data: ')) continue;
        var json = line.slice(6); if (json==='[DONE]') continue;
        try { var ev=JSON.parse(json); if(ev.type==='content_block_delta'&&ev.delta&&ev.delta.text){claudeResult+=ev.delta.text;out.textContent=claudeResult;} } catch(e){}
      }
    }

    var cur = document.getElementById('rpt-cur'); if(cur)cur.remove();
    renderReportClaudeResult(claudeResult);
    btn.disabled=false; btn.textContent='✦ Re-analyse';
    document.getElementById('pg-add-report-btn').style.display='';

  } catch(e) {
    statusEl.style.display=''; statusEl.textContent='✗ Request failed: '+e.message;
    respEl.style.display='none'; btn.disabled=false; btn.textContent='✦ Analyse with Claude';
  }
}

function renderReportClaudeResult(text) {
  var respEl = document.getElementById('pg-cp-response');
  var verdict = (text.match(/VERDICT\s*:\s*(.+)/i)||[])[1]||'UNKNOWN';
  verdict = verdict.trim().toUpperCase();
  var vClass = verdict.indexOf('PHISH')>-1?'phishing':verdict.indexOf('SUSP')>-1?'suspicious':verdict.indexOf('LEGIT')>-1?'legitimate':'unknown';
  function exSec(h){var re=new RegExp(h+'\\s*:?\\s*\\n([\\s\\S]*?)(?=\\n[A-Z ]{3,}[:\\s]|$)','i');var m=text.match(re);return m?m[1].trim():'';}
  var summary=exSec('SUMMARY'), indicators=exSec('KEY INDICATORS'), rec=exSec('RECOMMENDATION'), conf=exSec('CONFIDENCE');
  var html='<div class="pg-cp-section"><span class="verdict-badge verdict-'+vClass+'">'+escHtml(verdict)+'</span>';
  if(summary)html+='<div style="color:#c9d1d9;font-size:11px;line-height:1.65">'+escHtml(summary)+'</div></div>';
  if(indicators){html+='<div class="pg-cp-section"><h3>Key Indicators</h3>';indicators.split('\n').filter(function(l){return l.trim();}).forEach(function(l){l=l.replace(/^[-•*]\s*/,'');html+='<div style="padding:2px 0 2px 10px;border-left:2px solid #30363d;margin-bottom:3px;color:#c9d1d9">'+escHtml(l)+'</div>';});html+='</div>';}
  if(rec)html+='<div class="pg-cp-section"><h3>Recommendation</h3><div style="color:#c9d1d9;font-size:11px">'+escHtml(rec)+'</div></div>';
  if(conf)html+='<div class="pg-cp-section"><h3>Confidence</h3><div style="color:#8b949e;font-size:11px">'+escHtml(conf)+'</div></div>';
  respEl.innerHTML=html;
}

function addClaudeToReport() {
  if (!claudeResult) return;
  reportText = reportText + '\n\n'+'='.repeat(50)+'\n=== Claude AI Analysis ===\n'+'='.repeat(50)+'\n\n'+claudeResult;
  document.getElementById('rptPre').textContent = reportText;
  var btn = document.getElementById('pg-add-report-btn');
  btn.textContent='✓ Added'; btn.disabled=true;
  setTimeout(function(){btn.textContent='＋ Add to report';btn.disabled=false;},2000);
}

// ── Report search ──────────────────────────────────────────────────────────────
function doRptSearch(q) {
  var pre = document.getElementById('rptPre');
  var status = document.getElementById('rptSearchStatus');
  rptMatchIdx=-1; rptMatches=[];
  if(!q.trim()){pre.textContent=reportText;status.textContent='';return;}
  try {
    var re=new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi'), count=0;
    pre.innerHTML=escHtml(reportText).replace(re,function(m){var id='m'+count++;rptMatches.push(id);return'<span class="rpt-hl" id="'+id+'">'+escHtml(m)+'</span>';});
    status.textContent=count?(rptMatchIdx=0,'1 / '+count):'No matches';
    if(count){rptMatchIdx=0;scrollRptMatch(0);}
  } catch(e){pre.textContent=reportText;status.textContent='';}
}
function scrollRptMatch(idx){
  document.querySelectorAll('.rpt-hl-cur').forEach(function(e){e.className='rpt-hl';});
  var el=document.getElementById('m'+idx);
  if(el){el.className='rpt-hl-cur';el.scrollIntoView({block:'center',behavior:'smooth'});}
  document.getElementById('rptSearchStatus').textContent=rptMatches.length?(idx+1)+' / '+rptMatches.length:'No matches';
}

// ── Settings panel ─────────────────────────────────────────────────────────────
function openSettings() {
  document.getElementById('pgBody').style.display='none';
  document.getElementById('pg-settings').classList.add('open');
  document.getElementById('vtKeyInput').value = vtApiKey ? '••••••••' : '';
  document.getElementById('aiKeyInput').value = aiApiKey ? '••••••••' : '';
  document.getElementById('chkVT').checked = settings.checkVT;
  document.getElementById('chkIntel').checked = settings.checkDomain;
}
function closeSettings() {
  document.getElementById('pgBody').style.display='';
  document.getElementById('pg-settings').classList.remove('open');
}

// ── Main scan ──────────────────────────────────────────────────────────────────
function scanEmail() {
  var body = document.getElementById('pgBody');
  body.innerHTML = '<div class="pg-scanning">⟳ Scanning email…</div>';
  intelCache = {}; claudeVerdict = null;

  extractEmailFromOffice(function(email) {
    if (!email) {
      body.innerHTML = '<div class="pg-idle">⚠ Could not read email data.</div>';
      return;
    }
    curEmail = email;
    currentScore = analyze(email);
    renderResult(email, currentScore);
  });
}

// ── Office.js init ─────────────────────────────────────────────────────────────
Office.onReady(function(info) {
  if (info.host !== Office.HostType.Outlook) return;
  loadSettings();

  // Add blink keyframe
  var style = document.createElement('style');
  style.textContent = '@keyframes blink{0%,100%{opacity:1}50%{opacity:0}}.rpt-hl{background:rgba(245,166,35,.38);border-radius:2px;padding:0 1px}.rpt-hl-cur{background:rgba(245,166,35,.75);border-radius:2px;padding:0 1px}';
  document.head.appendChild(style);

  // Wire up gear button
  document.getElementById('gearBtn').onclick = openSettings;
  document.getElementById('backBtn').onclick = closeSettings;

  // Settings save
  document.getElementById('vtSaveBtn').onclick = function() {
    var v = document.getElementById('vtKeyInput').value.trim();
    if (v && v.indexOf('•')===-1) { vtApiKey=v; lsSet('vtKey',v); }
    document.getElementById('vtMsg').textContent = '✓ Saved';
    setTimeout(function(){document.getElementById('vtMsg').textContent='';},2000);
  };
  document.getElementById('vtClearBtn').onclick = function() {
    vtApiKey=''; lsSet('vtKey',''); document.getElementById('vtKeyInput').value='';
    document.getElementById('vtMsg').textContent = '✓ Cleared';
    setTimeout(function(){document.getElementById('vtMsg').textContent='';},2000);
  };
  document.getElementById('aiSaveBtn').onclick = function() {
    var v = document.getElementById('aiKeyInput').value.trim();
    if (v && v.indexOf('•')===-1) { aiApiKey=v; lsSet('aiKey',v); }
    document.getElementById('aiMsg').textContent = '✓ Saved';
    setTimeout(function(){document.getElementById('aiMsg').textContent='';},2000);
  };
  document.getElementById('aiClearBtn').onclick = function() {
    aiApiKey=''; lsSet('aiKey',''); document.getElementById('aiKeyInput').value='';
    document.getElementById('aiMsg').textContent = '✓ Cleared';
    setTimeout(function(){document.getElementById('aiMsg').textContent='';},2000);
  };
  document.getElementById('chkVT').onchange = function() { settings.checkVT=this.checked; lsSet('checkVT',this.checked?'1':'0'); };
  document.getElementById('chkIntel').onchange = function() { settings.checkDomain=this.checked; lsSet('checkDomain',this.checked?'1':'0'); };

  // Report modal buttons
  document.getElementById('rptCloseBtn').onclick = closeReport;
  document.getElementById('rptCopyBtn').onclick = function() {
    navigator.clipboard.writeText(reportText).then(function(){
      var b=document.getElementById('rptCopyBtn');var t=b.textContent;b.textContent='✓ Copied!';
      setTimeout(function(){b.textContent=t;},1600);
    });
  };
  document.getElementById('rptDlBtn').onclick = function() {
    var a=document.createElement('a');
    a.href='data:text/plain;charset=utf-8,'+encodeURIComponent(reportText);
    a.download=reportFilename+'.txt'; document.body.appendChild(a); a.click(); document.body.removeChild(a);
  };
  document.getElementById('rptAiBtn').onclick = function() {
    document.getElementById('pgClaudePanel').classList.toggle('hidden');
  };
  document.getElementById('pgCpClose').onclick = function() {
    document.getElementById('pgClaudePanel').classList.add('hidden');
  };
  document.getElementById('pg-save-key').onclick = function() {
    var v=document.getElementById('pg-apikey').value.trim();
    if(v&&v.indexOf('•')===-1){aiApiKey=v;lsSet('aiKey',v);}
    var b=document.getElementById('pg-save-key');b.textContent='✓';
    setTimeout(function(){b.textContent='Save';},1500);
  };
  document.getElementById('pg-analyse-btn').onclick = function() { runReportClaude(); };
  document.getElementById('pg-add-report-btn').onclick = function() { addClaudeToReport(); };

  // Report search
  document.getElementById('rptSearch').oninput = function() { doRptSearch(this.value); };
  document.getElementById('rptSearch').onkeydown = function(e) {
    if(!rptMatches.length)return;
    if(e.key==='Enter'||e.key==='F3'){e.preventDefault();rptMatchIdx=e.shiftKey?(rptMatchIdx-1+rptMatches.length)%rptMatches.length:(rptMatchIdx+1)%rptMatches.length;scrollRptMatch(rptMatchIdx);}
  };

  // Auto-scan when add-in opens / email changes
  scanEmail();

  // Listen for item selection changes (when user clicks another email)
  if (Office.context.mailbox.addHandlerAsync) {
    Office.context.mailbox.addHandlerAsync(
      Office.EventType.ItemChanged,
      function() {
        intelCache = {}; claudeVerdict = null;
        scanEmail();
      }
    );
  }
});
