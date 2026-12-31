/**
 * Product details of a web page: title, price, currency and picture.
 * ApiClay takes the fields from the page, and this file reads them into one clear answer.
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ApiClayProduct = factory();
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  function isBlank(value) {
    return value === "" || value === null || value === undefined;
  }

  function metaField(css) {
    return { css: css, attr: "content" };
  }

  // Most shops describe a product in JSON-LD. The meta tags are for the others.
  var FIELDS = {
    source: "html",
    embedded: { script: "ld+json:Product" },
    fields: {
      // A product with sizes can be a "ProductGroup". It is read from these blocks.
      ld_blocks: { css: "script[type=\"application/ld+json\"]", all: true },
      name: { path: "name" },
      image: { path: "image" },
      offers: { path: "offers" },
      og_title: metaField("meta[property=\"og:title\"]"),
      h1: { css: "h1" },
      og_image: metaField("meta[property=\"og:image\"]"),
      meta_price: metaField("meta[property=\"product:price:amount\"], meta[property=\"og:price:amount\"], meta[itemprop=\"price\"]"),
      meta_currency: metaField("meta[property=\"product:price:currency\"], meta[property=\"og:price:currency\"], meta[itemprop=\"priceCurrency\"]")
    }
  };

  function asList(value) {
    return isBlank(value) ? [] : Array.isArray(value) ? value : [value];
  }

  function isRecord(value) {
    return value !== null && typeof value === "object" && !Array.isArray(value);
  }

  function plainText(value) {
    if (typeof value !== "string") return "";
    var names = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'", nbsp: " " };
    return value.replace(/<[^>]*>/g, " ").replace(/&(?:#(\d+)|#x([0-9a-f]+)|([a-z]+));/gi, function (all, dec, hex, name) {
      if (name) return names[name.toLowerCase()] || all;
      var code = dec ? parseInt(dec, 10) : parseInt(hex, 16);
      return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : all;
    }).replace(/\s+/g, " ").trim();
  }

  function firstText(values) {
    for (var i = 0; i < values.length; i++) {
      var text = plainText(values[i]);
      if (text) return text;
    }
    return "";
  }

  function fullAddress(link, pageUrl) {
    var text = plainText(link);
    if (!text || /^https?:\/\//i.test(text)) return text;
    var page = /^(https?:)(\/\/[^\/?#]+)([^?#]*)/i.exec(pageUrl);
    if (/^[a-z][a-z0-9+.-]*:/i.test(text) || !page) return "";
    if (text.indexOf("//") === 0) return page[1] + text;
    if (text.charAt(0) === "/") return page[1] + page[2] + text;
    return page[1] + page[2] + (page[3].replace(/[^\/]*$/, "") || "/") + text;
  }

  function findProductGroup(value, depth) {
    if (value === null || typeof value !== "object" || depth > 4) return null;
    if (Array.isArray(value)) {
      for (var i = 0; i < value.length; i++) {
        var hit = findProductGroup(value[i], depth + 1);
        if (hit) return hit;
      }
      return null;
    }
    if (asList(value["@type"]).indexOf("ProductGroup") !== -1) return value;
    return value["@graph"] ? findProductGroup(value["@graph"], depth + 1) : null;
  }

  /** One clear price from 12.5, "$1,299.00", "1.299,00 €" or "Rs. 1,299". Null when it has two meanings, like "1.299". */
  function readPrice(value) {
    if (typeof value === "number") return isFinite(value) && value > 0 ? value : null;
    if (typeof value !== "string" || value.length > 500) return null;
    var found = value.replace(/[\u00a0\u202f']/g, " ").match(/\d(?:[\d.,]|\s(?=\d{3}(?:\D|$)))*/g);
    if (!found || found.length !== 1) return null;
    var text = found[0].replace(/\s/g, "").replace(/[.,]+$/, "");
    var dot = text.lastIndexOf(".");
    var comma = text.lastIndexOf(",");
    if (dot !== -1 && comma !== -1) {
      text = dot > comma ? text.replace(/,/g, "") : text.replace(/\./g, "").replace(",", ".");
    } else if (comma !== -1) {
      text = /,\d{3}$/.test(text) ? text.replace(/,/g, "") : text.replace(",", ".");
    } else if (text.split(".").length > 2) {
      text = text.replace(/\./g, "");
    } else if (/^\d{1,3}\.\d{3}$/.test(text)) {
      return null;
    }
    var number = Number(text);
    return isFinite(number) && number > 0 ? number : null;
  }

  function readProduct(read, pageUrl) {
    var data = isRecord(read) ? read : {};
    var name = data.name;
    var images = asList(data.image);
    var offers = asList(data.offers);
    if (!name) {
      var blocks = asList(data.ld_blocks).slice(0, 20);
      for (var i = 0; i < blocks.length; i++) {
        var block = blocks[i];
        try {
          if (typeof block === "string") block = JSON.parse(block);
        } catch (e) {
          continue;
        }
        var group = findProductGroup(block, 0);
        if (!group) continue;
        var variants = asList(group.hasVariant).filter(isRecord);
        name = group.name;
        images = asList(group.image);
        offers = asList(group.offers);
        variants.forEach(function (variant) {
          offers = offers.concat(asList(variant.offers));
          if (!group.image) images = images.concat(asList(variant.image));
        });
        break;
      }
    }
    offers = offers.filter(isRecord);
    offers.slice().forEach(function (offer) { offers = offers.concat(asList(offer.offers).filter(isRecord)); });

    var price = null;
    var currency = "";
    var written = "";
    for (var j = 0; j < offers.length && price === null; j++) {
      var spec = asList(offers[j].priceSpecification).filter(isRecord)[0] || {};
      var raw = [offers[j].price, offers[j].lowPrice, spec.price].filter(function (one) { return !isBlank(one); })[0];
      if (raw === undefined) continue;
      written = String(raw);
      price = readPrice(raw);
      currency = firstText([offers[j].priceCurrency, spec.priceCurrency]);
    }
    if (price === null && !isBlank(data.meta_price)) {
      written = String(data.meta_price);
      price = readPrice(data.meta_price);
      currency = firstText([data.meta_currency]) || currency;
    }
    var picture = images.concat(asList(data.og_image)).map(function (one) {
      return fullAddress(isRecord(one) ? one.contentUrl || one.url : one, pageUrl);
    }).filter(Boolean)[0] || "";
    var title = firstText([name, data.og_title, data.h1]);
    if (!title) throw new Error("No product was found on this page.");
    return {
      title: title, price: price, currency: price === null ? "" : currency.toUpperCase().slice(0, 3), image: picture,
      note: price !== null ? "" : written ? "Unclear price: " + written.slice(0, 40) : "No price found"
    };
  }

  return { FIELDS: FIELDS, readPrice: readPrice, readProduct: readProduct };
});
