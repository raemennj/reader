/* Independent study highlights: exact prescriptive spans, Big Book pp. 1–164.
 * Page-scoped fingerprints protect UTF-16 offsets against changed source text.
 * No literary text is duplicated. These are editorial selections, not AA classifications. */
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.AAHigherPowerPassages = api;
})(typeof window === "object" ? window : globalThis, function () {
  "use strict";
  const byPage = {
    12: {"d7bb730b:111":[[61,111]],"f9a2af0e:298":[[0,134]]},
    13: {"f5939540:391":[[0,64],[114,229],[230,318]]},
    14: {"97e1c91c:316":[[51,100],[101,179]]},
    28: {"727acc41:710":[[506,557]],"bf493fc:317":[[106,241]]},
    46: {"f2367d3b:378":[[151,246]],"e9c9527c:663":[[91,200]]},
    47: {"270eb02:636":[[0,76],[156,280],[580,636]],"94fa332a:402":[[52,147]]},
    48: {"35a43562:673":[[378,462]]},
    49: {"54f05194:655":[[52,105]]},
    50: {"f9fb3d:401":[[340,401]]},
    52: {"6a87defd:543":[[41,117]]},
    55: {"f9f131f9:342":[[216,323]],"5e200617:316":[[61,165]]},
    59: {"c138c034:82":[[3,82]],"d71e4f5d:95":[[3,95]],"2ed13e03:183":[[4,183]]},
    60: {"568d1b82:165":[[79,165]],"903554b4:389":[[207,271]],"6c586696:47":[[4,47]]},
    62: {"f0770358:389":[[45,72],[144,177]]},
    63: {"bbee9201:507":[[80,384],[385,507]],"3fd9680b:440":[[30,137],[138,211],[212,320]]},
    64: {"9d656db4:332":[[177,254]]},
    67: {"2ca08d98:372":[[107,227],[294,372]]},
    68: {"fbbc63e8:360":[[80,123],[253,308]],"8b3b5127:486":[[365,448]]},
    69: {"dd087e79:354":[[141,204]],"ffbf5edc:376":[[262,333]]},
    70: {"790fd959:384":[[21,162]]},
    72: {"525c28c4:647":[[460,551]]},
    75: {"b7a4a051:581":[[0,103]],"e2ad8984:578":[[0,104],[105,171]]},
    76: {"2305c78c:343":[[121,258],[259,343]],"ff70d161:354":[[41,319]],"9b7a3f74:641":[[0,83],[295,363],[491,548]]},
    77: {"5d26179c:731":[[116,211]]},
    79: {"3228c44f:442":[[204,322]]},
    83: {"c2575111:513":[[365,513]],"9b4eb873:404":[[0,55],[56,164]]},
    84: {"9ec75f30:714":[[397,672]]},
    85: {"3f82efa5:573":[[278,368],[370,426]],"b2cf842c:100":[[0,43]]},
    86: {"52bf418e:670":[[0,58],[59,437],[568,670]],"5d543f75:459":[[0,238]],"f1a02664:306":[[104,218]]},
    87: {"eff09be8:499":[[0,406]],"c3af402d:534":[[197,341],[456,534]],"5a3d2c74:150":[[0,102]]},
    88: {"852e179a:350":[[18,85]]},
    89: {"31d322d4:345":[[193,232]]},
    93: {"e4751f0:509":[[127,204],[205,509]],"1596eca3:310":[[48,103]],"21e0ce77:850":[[385,477],[478,543]]},
    94: {"816e7939:1062":[[0,161]]},
    95: {"71369d0b:757":[[485,650]],"db3f5715:297":[[119,297]],"d1068a3f:337":[[92,135]]},
    98: {"ac675f0:152":[[115,152]],"2d330484:583":[[241,303]]},
    100: {"a99befdf:417":[[0,80],[279,316]]},
    102: {"cee07ee5:401":[[238,327]]},
    116: {"ad0ee921:425":[[227,307]]},
    117: {"e2d3f06f:353":[[80,180]]},
    120: {"db2d24e9:251":[[66,148]],"deff75bf:600":[[538,600]]},
    130: {"3083255d:628":[[260,397]],"5aafdf19:448":[[21,167]]},
    131: {"6acd7bba:569":[[445,569]]},
    132: {"3ac13a9d:595":[[543,595]]},
    133: {"899c4ea7:462":[[314,462]]},
    164: {"c7cd26c5:262":[[166,204]],"a6e9b3ae:484":[[127,219],[337,387]],"c0484893:303":[[0,172]]}
  };
  // Requests, prayer instructions and their accompanying words, including
  // the continuous passage across pp. 87–88. Editorial selections only.
  const prayers = {
    13: {"2b0209fd:377":[[0,90]],"f5939540:391":[[114,229]]},
    59: {"4ec1c829:120":[[65,120]],"f1cbe18c:47":[[3,47]],"2ed13e03:183":[[4,183]]},
    63: {"bbee9201:507":[[27,384]]},
    67: {"2ca08d98:372":[[107,372]]},
    68: {"8b3b5127:486":[[365,448]]},
    69: {"dd087e79:354":[[141,204]],"ffbf5edc:376":[[262,333]]},
    70: {"790fd959:384":[[21,162]]},
    75: {"e2ad8984:578":[[105,171]]},
    76: {"2305c78c:343":[[259,343]],"ff70d161:354":[[0,319]],"9b7a3f74:641":[[491,548]]},
    79: {"3228c44f:442":[[110,322]]},
    80: {"41b8d475:222":[[151,168]]},
    82: {"b8894f36:514":[[233,310]]},
    83: {"c2575111:513":[[365,513]]},
    84: {"9ec75f30:714":[[397,520]]},
    85: {"3f82efa5:573":[[278,426]]},
    86: {"52bf418e:670":[[568,670]],"5d543f75:459":[[96,238]],"f1a02664:306":[[104,172]]},
    87: {"eff09be8:499":[[0,290]],"5a3d2c74:150":[[0,150]]},
    88: {"852e179a:350":[[0,85]]},
    164: {"a6e9b3ae:484":[[127,219]],"aa6dcfca:42":[[0,42]]}
  };
  function fingerprint(text) {
    let h = 2166136261;
    for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 16777619);
    return (h >>> 0).toString(16) + ":" + text.length;
  }
  function ranges(sourceId, page, text, selections = byPage) {
    if (sourceId !== "bbook" || !Number.isInteger(page) || page < 1 || page > 164 || typeof text !== "string") return [];
    return (selections[page]?.[fingerprint(text)] || []).map(([start,end]) => ({start,end}));
  }
  // Lists render their number separately; match the original full text, then
  // translate only the selected intervals into the displayed body.
  function marks(input, options = {}, enabled = true, prayer = false) {
    if (!enabled) return [];
    const original = options.higherPowerText ?? input;
    const offset = options.higherPowerOffset ?? 0;
    if (typeof original !== "string" || !Number.isInteger(offset) || offset < 0 || original.slice(offset) !== input) return [];
    return ranges(options.sourceId, options.printedPage, original, prayer ? prayers : byPage)
      .filter(range => range.end > offset && range.end <= original.length)
      .map(range => ({
        start: Math.max(0, range.start - offset), end: range.end - offset,
        className: prayer ? "prayer-passage" : "higher-power-passage", priority: 1
      }));
  }
  return { ranges, marks, prayerMarks: (input, options, enabled) => marks(input, options, enabled, true) };
});
