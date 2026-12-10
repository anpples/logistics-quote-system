(function (root) {
  "use strict";

  // 亚塔通 2701：客户提供的单渠道费率截图，重量按截图的整克区间。
  var yatatongTransit = "8–12 个工作日";
  var yatatong = {
    key: "ytt_us_2701",
    company: "亚塔通",
    name: "美国标准专线保健品（2701）",
    fullName: "美国标准专线保健品",
    productCode: "2701",
    cargoType: "保健品",
    rates: [
      [0.05, 0.1, 119, 25],
      [0.101, 0.2, 119, 24],
      [0.201, 0.453, 128, 22],
      [0.454, 0.7, 128, 20],
      [0.701, 1.5, 128, 16],
      [1.501, 2, 128, 16],
      [2.001, 10, 128, 12],
    ].map(function (tier, index) {
      return {
        country: "美国",
        zone: "",
        transitTime: yatatongTransit,
        minKg: tier[0],
        maxKg: tier[1],
        incrementKg: 0,
        minimumWeightKg: 0,
        pricePerKg: tier[2],
        registrationFee: tier[3],
        sourceSheet: "亚塔通2701费率截图",
        sourceRow: index + 1,
      };
    }),
  };

  function withYatatong(channels) {
    if (!channels.some(function (channel) { return channel.key === yatatong.key; })) {
      return channels.concat(yatatong);
    }
    // A shared snapshot may still contain the initial, unconfirmed transit time.
    return channels.map(function (channel) {
      if (channel.key !== yatatong.key) return channel;
      return Object.assign({}, channel, {
        rates: channel.rates.map(function (rate) {
          return !rate.transitTime || rate.transitTime === "待承运商确认"
            ? Object.assign({}, rate, { transitTime: yatatongTransit })
            : rate;
        }),
      });
    });
  }

  var fallbackChannels = withYatatong(root.LOGISTICS_CHANNELS || []);

  function setChannels(channels) {
    root.LOGISTICS_CHANNELS = channels;
    root.YUNTU_CHANNELS = channels;
    return channels;
  }

  function validChannels(channels) {
    return (
      Array.isArray(channels) &&
      channels.length > 0 &&
      channels.every(function (channel) {
        return (
          channel &&
          typeof channel.key === "string" &&
          typeof channel.company === "string" &&
          Array.isArray(channel.rates)
        );
      })
    );
  }

  async function loadCurrentPrices() {
    var canUseApi = location.protocol === "http:" || location.protocol === "https:";
    if (!canUseApi) {
      root.LOGISTICS_PRICE_META = {
        source: "embedded",
        label: "本地内置价格",
      };
      return setChannels(fallbackChannels);
    }

    try {
      var response = await fetch("/api/prices", { cache: "no-store" });
      if (!response.ok) {
        throw new Error("价格接口暂不可用");
      }
      var payload = await response.json();
      if (!validChannels(payload.channels)) {
        throw new Error("共享价格数据结构异常");
      }
      var channels = setChannels(withYatatong(payload.channels));
      root.LOGISTICS_PRICE_META = {
        source: payload.source || "shared",
        label:
          payload.source === "cloud"
            ? "云端共享价格"
            : "本机当前价格",
        updatedAt: payload.updatedAt || "",
        activeVersionId: payload.activeVersionId || "",
        sourceFile: payload.sourceFile || "",
        companyVersions: payload.companyVersions || {},
        channelCount: channels.length,
        rateCount: channels.reduce(function (sum, channel) {
          return sum + channel.rates.length;
        }, 0),
      };
      return channels;
    } catch (error) {
      setChannels(fallbackChannels);
      root.LOGISTICS_PRICE_META = {
        source: "embedded-fallback",
        label: "内置价格（共享数据暂不可用）",
        warning: error.message,
      };
      return fallbackChannels;
    }
  }

  root.LOGISTICS_DATA_READY = loadCurrentPrices();
})(typeof globalThis !== "undefined" ? globalThis : this);
