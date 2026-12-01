/* Orders Placed — the default master.
 *
 * Built from the `ops` and `ops nm1` tabs of the working file, with the
 * decisions taken when the rules were reviewed:
 *
 *  - `Source` is a preference, not an either/or. Every Group that Proj vs SO
 *    can answer is set to "Proj vs SO": it takes SO Qty, matched through
 *    `pvsMap` (the `ops nm1` tab), and falls back to its fill-rate rule only
 *    for a month Proj vs SO cannot answer. A Group listed under both Item Group
 *    and item_parent counts a row once if it matches either. The stray
 *    "Roasted & Flavoured Makhana" written against Walnut, Mexican Peri Peri
 *    Snack Mix and Seed Mix in `ops` is ignored.
 *  - Groups set to "Fill Rate" sum Stock Qty in KGS from the fill rate. Filled
 *    columns must all match; a comma-separated cell matches any of its values.
 *    Only the pack-size rows stay here: Proj vs SO carries no pack size at all.
 *  - Whatever no Group claims lands in a residual row, "Others (not in any
 *    Group)", which the page adds last and counts in the Grand Total. It is
 *    computed, not listed here: a label nobody has thought of yet still shows
 *    up in it.
 *  - Makhana Roasted covers all Roasted & Flavoured Makhana, and Cashewnut
 *    Roasted includes the 50 g packs. The size rows are reported on top, not
 *    carved out — Grand Total is a plain sum of the rows, as in the history.
 *  - "Cashewnut" is an Item Group value in the fill rate (NEW MIS has "Cashew"),
 *    so the cashew rows filter on Item Group rather than NEW MIS ITEM GROUP.
 *  - "Roasted & Flavoured Cashew" is a NEW MIS ITEM GROUP value, so the 50 g
 *    row filters on that column rather than Parent Item.
 *  - Groups with no rule output 0, as the history does.
 *  - Proj vs SO's `Item Group` column uses the fill rate's NEW MIS ITEM GROUP
 *    vocabulary (Healthy Desserts, Other Seeds, Gifting Range, Trail Mixes …),
 *    not the fill rate's own Item Group vocabulary. Map against that.
 *
 * Edits made on the page are kept in that browser and can be exported as an
 * .xlsx. Change this file to change the default for everyone.
 */
(function (root) {
  "use strict";

  const PVS = "Proj vs SO";
  const FR = "Fill Rate";
  const RFM = "Roasted & Flavoured Makhana";

  const g = (group, source, rule = {}) => ({
    group,
    source,
    itemGroup: rule.itemGroup || "",
    newMis: rule.newMis || "",
    parentItem: rule.parentItem || "",
    itemName: rule.itemName || "",
  });

  const groups = [
    g("Seeds", PVS, { newMis: "Other Seeds, Chia Seeds, Seed Mix" }),
    g("Tropical Savoury Snack Mix", PVS, { parentItem: "Tropical Savoury Snack Mix, Tropical Savoury Mix" }),
    g("Berry Mix", PVS),
    g("Almonds", PVS, { newMis: "Almonds, Roasted Almonds" }),
    g("Apricot", PVS, { newMis: "Apricots" }),
    g("Cashewnut Retail", PVS, { itemGroup: "Cashewnut", parentItem: "Premium W320 Cashew, Popular W400 Cashew, Premium W240 cashew" }),
    g("Cashewnut Roasted", PVS, { itemGroup: "Cashewnut", parentItem: "Roasted and Salted Cashew, Roasted and Salted Cashew - Airlines, Roasted Thai Chilli Cashew" }),
    g("Dates", PVS),
    g("Desserts", PVS, { itemGroup: "Desserts" }),
    g("Dry Fruit Combo", PVS),
    g("Dried Fruits", PVS, { itemGroup: "Dried Fruits" }),
    g("Fig", PVS, { newMis: "Figs" }),
    g("Gifting", PVS),
    g("Nut Mix", PVS, { parentItem: "Protein Nut Mix - Airlines, Nut Mix - Airlines" }),
    g("Makhana Retail", PVS, { newMis: "Makhana Raw" }),
    g("Makhana Roasted", PVS, { newMis: RFM }),
    g("Makhana Roasted 16 g", FR, { newMis: RFM, itemName: "16 g" }),
    g("Makhana Roasted 51 g", FR, { newMis: RFM, itemName: "51 g" }),
    g("Munchies", PVS),
    g("Premium Panchmeva", PVS, { parentItem: "Premium Panchmewa Superfood, Premium Panchmewa Superfood - Airlines, Premium Panchmewa Superfood - IRCTC" }),
    g("Premium Nuts", FR),
    g("Raisins", PVS),
    g("Satva Mix", PVS),
    g("Trail mix", PVS),
    g("Makhana Roasted 20 g", FR, { newMis: RFM, itemName: "20 g" }),
    g("Makhana Roasted 55 g", FR, { newMis: RFM, itemName: "55 g" }),
    g("Pistachio", PVS),
    g("Cashewnut Roasted 50 g", FR, { newMis: "Roasted & Flavoured Cashew", itemName: "50 g" }),
    g("Dry Fruit Mix Combo 18 g", FR),
    g("Oudh Paan Snack Mix", FR),
    g("Walnut", PVS),
    g("Mexican Peri Peri Snack Mix", PVS),
    g("Seed Mix", PVS),
    g("Makhana Pasta", FR),
    g("Makhana Roasted 14 g", FR, { newMis: RFM, itemName: "14 g" }),
    g("Makhana Roasted 57 g", FR, { newMis: RFM, itemName: "57 g" }),
    // The snack mixes that have no row of their own. Proj vs SO files them
    // under Savoury Mixes and the fill rate under Dry Fruit Mix, both beside
    // items belonging to other Groups, so they are matched by Parent Item.
    g("Other Snack Mixes", PVS, { parentItem: "Smokey BBQ Party Mix, Smokey BBQ Party Mix - Airlines, Fruit and Nut Mix, Sweet and Salty Mix, Falhari Mix, Protein Snack Mix Peri Peri, Protein Snack Mix Salt & Vinegar" }),
  ];

  const m = (column, value, group = value) => ({ column, value, group });

  const pvsMap = [
    m("Item Group", "Berry Mix"),
    m("Item Group", "Almonds"),
    // Roasted Almonds is an Item Group of its own in Proj vs SO (Smokey Almonds,
    // Roasted and Salted Almonds); the fill rate files it inside Item Group
    // "Almonds". Both belong to the Almonds row.
    m("Item Group", "Roasted Almonds", "Almonds"),
    m("Item Group", "Dates"),
    m("Item Group", "Munchies"),
    m("Item Group", "Raisins"),
    m("Item Group", "Pistachio"),
    m("Item Group", "Walnut"),
    m("Item Group", "Seed Mix"),
    m("Item Group", "Apricots", "Apricot"),
    m("Item Group", "Figs", "Fig"),
    m("Item Group", "Cashew", "Cashewnut Retail"),
    m("Item Group", "Roasted & Flavoured Cashew", "Cashewnut Roasted"),
    m("Item Group", "Makhana Raw", "Makhana Retail"),
    m("Item Group", "Roasted & Flavoured Makhana", "Makhana Roasted"),
    // Seeds is the whole seed range: Other Seeds, Chia Seeds and Seed Mix, plus
    // the roasted seed snacks, which Proj vs SO files under Savoury Mixes but
    // the fill rate files under Item Group "Seeds" along with the rest. Seed Mix
    // keeps its own row as well, so it is inside Seeds and under it, the way the
    // pack-size rows sit inside their parent.
    m("Item Group", "Other Seeds", "Seeds"),
    m("Item Group", "Chia Seeds", "Seeds"),
    m("Item Group", "Seed Mix", "Seeds"),
    // Item Group "Healthy Desserts" plus "Date Melts" is exactly the fill rate's
    // Item Group "Desserts": the fill rate files both under NEW MIS ITEM GROUP.
    m("Item Group", "Healthy Desserts", "Desserts"),
    m("Item Group", "Date Melts", "Desserts"),
    // Gifting is "Gifting Range" in the Proj vs SO Item Group column, the same
    // label the fill rate carries in NEW MIS ITEM GROUP. The item_parent column
    // has a stray one-row "Gifting" (1 kg), which is what this used to match.
    m("Item Group", "Gifting Range", "Gifting"),
    // Item Group "Dried Fruits" in the fill rate is cranberries and the Masala
    // Cranberry packs (plus a few apricot and fig lines cross-tagged into it).
    // Proj vs SO splits them, so the Group takes all three labels.
    m("Item Group", "Cranberries", "Dried Fruits"),
    m("item_parent", "Berry Mix"),
    m("item_parent", "Dry Fruit Combo"),
    m("item_parent", "Satva Mix"),
    m("item_parent", "Trail mix"),
    m("item_parent", "Mexican Peri Peri Snack Mix"),
    m("item_parent", "Seed Mix"),
    m("item_parent", "Tropical Savoury Mix", "Tropical Savoury Snack Mix"),
    m("item_parent", "Roasted & Salted Pumpkin Seeds", "Seeds"),
    m("item_parent", "Salted Edamame", "Seeds"),
    m("item_parent", "Roasted Edamame Garlic & Soy", "Seeds"),
    m("item_parent", "Smokey BBQ Party Mix", "Other Snack Mixes"),
    m("item_parent", "Smokey BBQ Party Mix - Airlines", "Other Snack Mixes"),
    m("item_parent", "Fruit and Nut Mix", "Other Snack Mixes"),
    m("item_parent", "Sweet and Salty Mix", "Other Snack Mixes"),
    m("item_parent", "Falhari Mix", "Other Snack Mixes"),
    m("item_parent", "Protein Snack Mix Peri Peri", "Other Snack Mixes"),
    m("item_parent", "Protein Snack Mix Salt & Vinegar", "Other Snack Mixes"),
    m("item_parent", "Masala Cranberry", "Dried Fruits"),
    m("item_parent", "Masala Cranberry - Airlines", "Dried Fruits"),
    m("item_parent", "Protein Nut Mix - Airlines", "Nut Mix"),
    m("item_parent", "Nut Mix - Airlines", "Nut Mix"),
    m("item_parent", "Premium Panchmewa Superfood", "Premium Panchmeva"),
    m("item_parent", "Premium Panchmewa Superfood - Airlines", "Premium Panchmeva"),
    m("item_parent", "Premium Panchmewa Superfood - IRCTC", "Premium Panchmeva"),
  ];

  const DEFAULT_MASTER = { groups, pvsMap };

  if (typeof module === "object" && module.exports) module.exports = DEFAULT_MASTER;
  else root.ORDERS_DEFAULT_MASTER = DEFAULT_MASTER;
})(typeof self !== "undefined" ? self : this);
