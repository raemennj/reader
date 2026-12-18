/* Independent study highlights, Big Book pp. 1–164.
 * Fingerprints identify selected paragraphs in the reader's corrected Fourth Edition
 * source. No literary text is duplicated; a changed paragraph fails closed.
 * The selections are editorial, not official AA classifications. */
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.AAHigherPowerPassages = api;
})(typeof window === "object" ? window : globalThis, function () {
  "use strict";
  const byPage = {
    9: ["e35f4ad0:281","c4381eb4:49"],
    10: ["4980637f:113","a29528dc:574","6a253d05:62","35432fad:682","21a60fb6:222"],
    11: ["8141510:419","c148789b:154","e6a0c03b:329","73f85ac0:48"],
    12: ["bf623025:73","8807fc6a:514","d7bb730b:111","b29bb5f3:155","f9a2af0e:298","390d57b9:199","cdf88561:251"],
    13: ["cb0d5bb3:97","2b0209fd:377","7e9bbc3d:341","f5939540:391","ed928fc:257"],
    14: ["f1ef1200:83","97fc04c1:163","f0c39be5:402","147680ff:225","97e1c91c:316"],
    15: ["90676e7a:269","93fe5234:673"],
    25: ["cac8783c:627","5aa0db63:453","ce380348:431"],
    26: ["47a02eac:75"],
    27: ["545063a8:761","25ac3065:304"],
    28: ["b7ae2904:261","7f2b8e1a:707","bf493fc:317","d6ff17b8:206"],
    29: ["6fde35c6:77","65c38268:270"],
    35: ["ff78298a:637"],
    42: ["e8af30f7:552","db164bb2:105"],
    43: ["a9b3832:279","8e8e2da5:236"],
    44: ["5ae5db25:428","22418b5b:290","8b15eb84:459","21762da7:106"],
    45: ["3b5389a5:377","1b3869c9:189","3a856a84:641","850a97b4:409"],
    46: ["f359540d:597","f2367d3b:378","e9c9527c:663"],
    47: ["270eb02:636","94fa332a:402","d353440a:511","2005ca61:52"],
    48: ["35a43562:673","cc53545e:148","152061b1:459","6c739f8b:336","7baa0fed:54"],
    49: ["4da2e73a:727","9f74a66b:273","54f05194:655"],
    50: ["9198a83d:367","f9fb3d:401","62cd8ab5:313","2df7638f:573"],
    51: ["99796dc6:447","b3da23e5:666","d76780cc:570"],
    52: ["e8c10839:117","4ecd7296:460","6a87defd:543","e295e9b2:181","1ea49bf8:316"],
    53: ["5b04bec6:102","7ef6793d:614","ebccae50:242","75dbf399:565","d5590157:155"],
    54: ["3900b280:276","f4f8bfcc:747","96a59bf5:531","e9ec4e5f:105"],
    55: ["d558eadf:93","c5e3c50:261","5c534568:359","f9f131f9:342","5e200617:316"],
    56: ["fea09892:497","aa86aef8:38","824f1802:449"],
    57: ["ac2289f9:166","f94e041f:181","6948c511:52"],
    59: ["a0fe3cd2:126","4ec1c829:120","c138c034:82","d71e4f5d:95","2ed13e03:183"],
    60: ["568d1b82:165","3cc6563d:388","6c586696:47","21880d3c:182","c441533:431"],
    62: ["92d9fc1d:403","d6a77588:628","f0770358:389"],
    63: ["47e39eed:621","bbee9201:507","3fd9680b:440","d9e49027:105"],
    64: ["ef06b930:330","d6ee8c2d:462","4f2cbc42:267","c7651ac4:569"],
    66: ["790f6b64:540","286f5e48:185","324c1bd8:411","d90b36ee:94"],
    67: ["c7d7f015:371","109306cb:251","31ccac78:536"],
    68: ["baee2e8:403","fbbc63e8:360","113f3e82:485"],
    69: ["dc223889:292","efd5da5a:353","889f0104:374","33bd472a:51"],
    70: ["c4eb7d0c:178","7e80c354:509","a59fdd57:382","d81816ed:484","fbe5a03:52"],
    71: ["57c2cf50:341"],
    72: ["525c28c4:647","da3e2157:688"],
    75: ["1d5af6e0:366","9cc46b10:580","24b68bee:576"],
    76: ["83ccf470:341","daa31cda:353","33a6dd3d:640","94a53132:318"],
    77: ["8a325253:728","6af0fc04:687","823b2431:257"],
    79: ["a9d8727c:441","9f18c010:550"],
    80: ["ac4a4ee8:221","a2d1e5ec:538"],
    83: ["a192f670:512","cc3e1ed3:402","c990cfc1:248"],
    84: ["dd8464aa:570","db9ddbd0:166","fafdb163:713"],
    85: ["4506aaa4:572","7a4d56c6:363","b2cf842c:100"],
    86: ["29ccaa46:205","66d1448e:668","41055082:456","f1a02664:306"],
    87: ["34e71880:454","eff09be8:499","c4bed012:533","5a3d2c74:150"],
    88: ["852e179a:350","fc5342cd:101","535c1b00:138"],
    89: ["31d322d4:345","ea57ba8d:338"],
    93: ["14755783:508","1596eca3:310","3006ff4b:848"],
    94: ["e7944c28:108","d5709c98:1061","41f98987:451"],
    95: ["bf1f9a89:753","db3f5715:297","d1068a3f:337"],
    96: ["876f3c4e:390"],
    97: ["d9053a81:962","da127fa7:388"],
    98: ["5328cae:573","ac675f0:152","8bc65f49:580"],
    100: ["61c19f89:194","32843132:416"],
    102: ["cee07ee5:401","80dd3fee:742","574a91e9:306"],
    116: ["d6a40706:576","ade9dad2:490","ad0ee921:425"],
    117: ["fcbc32f6:215","ae07c0e:372","ae60a9ad:351"],
    120: ["db2d24e9:251","63cbcc07:598"],
    124: ["61e1295f:367","e4489179:636"],
    128: ["1c3927fd:739","12645858:603","b80aa97f:261"],
    129: ["bf830016:326","d6a3b834:519","33df8dfa:453"],
    130: ["36ff9c11:271","25373c73:626","1dbc6250:447"],
    131: ["c403757f:566","e728a121:199"],
    132: ["db64871e:592"],
    133: ["731c6500:461"],
    134: ["c7acf708:461","5d506cfb:328"],
    135: ["c89da737:247","6a52d009:491","d8a4ea0b:388"],
    155: ["2e12409e:655","4634858f:262"],
    156: ["dbb48a19:54","d8e7c0b1:365","d9d6c234:229","bec2757a:279"],
    157: ["4ca98cf7:109","650f12ce:52"],
    158: ["3bba1ad:152","803ec388:242","4c460f4f:308","db547fe5:306","f638c15f:205","f6a6970a:472"],
    159: ["612de715:215","7ac9caba:852"],
    161: ["81fc73d:330","3fc19904:385","65bc42d0:714"],
    162: ["2570672c:374","73f18adb:612","92fc1a9a:47"],
    163: ["a5422356:96","7c369bc4:316","1c0df3e5:262"],
    164: ["9653344b:182","76ffa228:261","546c6910:482","c0484893:303"]
  };
  function fingerprint(text) {
    const normalized = String(text || "").normalize("NFKC").replace(/\u00ad/g, "").replace(/\s+/g, " ").trim();
    let h = 2166136261;
    for (let i = 0; i < normalized.length; i++) h = Math.imul(h ^ normalized.charCodeAt(i), 16777619);
    return (h >>> 0).toString(16) + ":" + normalized.length;
  }
  function matches(sourceId, page, text) {
    if (sourceId !== "bbook" || !Number.isInteger(page) || page < 1 || page > 164) return false;
    return Boolean(byPage[page]?.includes(fingerprint(text)));
  }
  function apply(sourceId, paragraphs, enabled) {
    for (const paragraph of paragraphs) {
      const page = Number(paragraph.dataset.printPage);
      paragraph.classList.toggle("higher-power-passage", Boolean(enabled && matches(sourceId, page, paragraph.textContent)));
    }
  }
  return { matches, apply };
});
