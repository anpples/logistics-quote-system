(function () {
  "use strict";

  var serverRequired = document.getElementById("server-required");
  var cloudUpdateInfo = document.getElementById("cloud-update-info");
  var updateLive = document.getElementById("update-live");
  var fileInput = document.getElementById("price-file");
  var fileLabel = document.getElementById("file-picker-label");
  var previewButton = document.getElementById("preview-update");
  var applyButton = document.getElementById("apply-update");
  var statusBox = document.getElementById("update-status");
  var previewPanel = document.getElementById("preview-panel");
  var publishCloudButton = document.getElementById("publish-cloud-prices");
  var cloudSyncDescription = document.getElementById("cloud-sync-description");
  var localCloudSyncPanel = document.getElementById("local-cloud-sync-panel");
  var versionHistorySection = document.getElementById("version-history-section");
  var stagedToken = "";
  var stagedCloudChannels = null;
  var stagedUpdatedCompany = "";
  var activeVersionId = "";
  var runtimeMode = "file";
  var cloudHasPublishedPrices = true;

  function node(tag, className, text) {
    var element = document.createElement(tag);
    if (className) {
      element.className = className;
    }
    if (text !== undefined) {
      element.textContent = text;
    }
    return element;
  }

  function showStatus(message, type) {
    statusBox.className = "update-status " + (type || "");
    statusBox.textContent = message;
    statusBox.hidden = false;
  }

  function clearStatus() {
    statusBox.hidden = true;
    statusBox.textContent = "";
  }

  function fieldLabel(field) {
    return {
      pricePerKg: "公斤单价",
      registrationFee: "挂号费",
      incrementKg: "进位制",
      minimumWeightKg: "最低计费重",
      transitTime: "参考时效",
    }[field] || field;
  }

  function formatValue(value, field) {
    if (field === "pricePerKg" || field === "registrationFee") {
      return "¥" + Number(value).toFixed(2);
    }
    if (field === "incrementKg" || field === "minimumWeightKg") {
      return value + " kg";
    }
    return String(value);
  }

  var reviewPanel = node("section", "import-review");
  reviewPanel.hidden = true;
  previewPanel.before(reviewPanel);
  var settings, stagedReview, approved, busy = false;
  function resetSettings() {
    settings = {sheets: Object.create(null), fields: Object.create(null), skip: []};
    reviewPanel.replaceChildren();
    reviewPanel.hidden = true;
  }
  resetSettings();

  function invalidate() {
    stagedToken = "";
    stagedCloudChannels = null;
    stagedUpdatedCompany = "";
    stagedReview = null;
    approved = null;
    applyButton.disabled = true;
    previewPanel.hidden = true;
  }
  function dirty() {
    invalidate();
    reviewPanel.querySelectorAll(".import-ack").forEach(function(el) { el.remove(); });
    showStatus("匹配或保留范围已改动。请重新检查，旧预览已失效。", "");
  }
  function listPicker(parent, label, options, value, onChange) {
    var wrap = node("label", "import-picker");
    wrap.appendChild(node("span", "", label));
    var select = document.createElement("select");
    options.forEach(function (entry) {
      select.appendChild(new Option(entry[1], String(entry[0])));
    });
    select.value = String(value);
    select.addEventListener("change", function () {
      onChange(select.value);
      dirty();
    });
    wrap.appendChild(select);
    parent.appendChild(wrap);
  }
  function section(parent, title, open) {
    var el = node("details", "import-section");
    el.open = !!open;
    el.appendChild(node("summary", "", title));
    parent.appendChild(el);
    return el;
  }
  function renderReview(review) {
    reviewPanel.replaceChildren();
    reviewPanel.hidden = !review;
    if (!review) return;
    stagedReview = review;
    var held = review.retained;
    var problems = review.problems;
    reviewPanel.appendChild(node("h3", "", (review.carrier || "未识别物流商") + " · 导入核对"));
    reviewPanel.appendChild(node("p", "import-intro",
      "参与比价 " + review.accepted.length + " 条渠道，保留原价 " + held.length + " 条。仅确认后才会写入共享价格。"));
    if (problems.length || held.length || review.notices.length || review.manual.length) {
      var alert = node("div", "import-alert");
      problems.forEach(function (p) { alert.appendChild(node("p", "", p.sheet + " · " + p.reason)); });
      held.forEach(function (c) {
        alert.appendChild(node("p", "", c.name + " · " + c.reason + "，保留原价 " + (c.date || "（日期未知）")));
      });
      review.notices.forEach(function (t) { alert.appendChild(node("p", "", t)); });
      if (review.manual.length) alert.appendChild(node("p", "", "已人工匹配：" + review.manual.join("、")));
      reviewPanel.appendChild(alert);
    }
    if (!review.carrier) {
      listPicker(reviewPanel, "请选择文件对应的物流商", [["","请选择"]].concat(review.carriers.map(function(n){return [n,n];})),
        "", function(n){ resetSettings(); settings.carrier = n; previewButton.click(); });
    }
    if (review.sheets.length) {
      var missing = section(reviewPanel, "工作表匹配 · " + review.sheets.length + " 张", true);
      missing.appendChild(node("p","","仅当原渠道改名时指定对应页。未指定的旧渠道继续沿用原价。"));
      review.sheets.forEach(function (s) {
        listPicker(missing, s.name, [["","不替换"]].concat(s.options.map(function(n){return [n,n];})),
          settings.sheets[s.name] || "", function(v){settings.sheets[s.name] = v;});
      });
    }
    if (review.changes.length) {
      var rows = section(reviewPanel, "新旧渠道对照与保留选项", true);
      rows.appendChild(node("p","","按渠道对比生效日、费率档数、国家及重量覆盖。取消勾选可跳过本次更新。"));
      review.changes.forEach(function(c) {
        var label = node("label", "import-delta");
        var tick = document.createElement("input");
        tick.type = "checkbox"; tick.checked = !c.skip;
        tick.addEventListener("change", function() {
          settings.skip = settings.skip.filter(function(k){return k!==c.key;});
          if (!tick.checked) settings.skip.push(c.key);
          dirty();
        });
        label.appendChild(tick);
        label.appendChild(node("strong","",c.name));
        label.appendChild(node("span","",(c.oldDate || (c.oldCount?"日期未知":"新增"))+" → "+c.newDate));
        label.appendChild(node("span","",c.oldCount+" → "+c.newCount+" 档"));
        rows.appendChild(label);
        var notes = [];
        if (c.older) notes.push("生效日早于现用版本");
        if (c.tiers) notes.push(c.tiers+" 个国家或分区的重量档变化");
        if (c.added.length) notes.push("新增 " + c.added.join("、"));
        if (c.lost.length) notes.push("不再覆盖 " + c.lost.join("、"));
        if (c.reduced.length) notes.push("重量或分区覆盖缩小 " + c.reduced.join("、"));
        if (c.layoutChanged) notes.push("表头或字段位置变化");
        if (notes.length) rows.appendChild(node("p",c.older||c.lost.length||c.reduced.length?"import-risk":"import-notes",notes.join(" · ")));
      });
    }
    if (review.layouts.length) {
      var mapping=section(reviewPanel,"查看表头与手动匹配字段",problems.length>0);
      mapping.appendChild(node("p","","列名后显示示例值。选择列前请确认重量单位为 kg、金额为人民币。修改表头行后请先重新检查。本次匹配仅用于当前文件。"));
      review.layouts.forEach(function(l) {
        var sub=section(mapping,l.sheet+" · 第 "+l.row+" 行"+(l.issue?" · 待核对":""),!!l.issue);
        if(l.issue)sub.appendChild(node("p","import-risk",l.issue));
        var grid=node("div","import-grid");
        function fields() { return settings.fields[l.id] || (settings.fields[l.id]={columns:{}}); }
        if(l.rows.length>1) listPicker(grid,"表头行",l.rows,l.row,function(v){
          settings.fields[l.id]={row:Number(v),columns:{}};
          grid.querySelectorAll("select").forEach(function(s,i){if(i)s.disabled=true;});
        });
        l.fields.forEach(function(f){
          listPicker(grid,f[1],[[0,"请选择对应列"]].concat(l.choices),f[2],function(v){
            if (Number(v)) fields().columns[f[0]]=Number(v);
            else delete fields().columns[f[0]];
          });
        });
        sub.appendChild(grid);
      });
    }
    var controls=node("div","import-controls");
    function action(label,handler) {
      var btn=node("button","",label); btn.type="button"; btn.addEventListener("click",handler); controls.appendChild(btn);
    }
    action("重新检查并生成预览",function(){previewButton.click();});
    action("恢复自动识别",function(){ resetSettings(); invalidate(); previewButton.click(); });
    reviewPanel.appendChild(controls);
    if (review.ack && !applyButton.disabled && review.accepted.length) {
      var ack=node("label","import-ack");
      approved=document.createElement("input");
      approved.type="checkbox";
      var box=approved;
      applyButton.disabled=true;
      box.addEventListener("change",function(){ if(approved===box && stagedToken && !busy) applyButton.disabled=!box.checked; });
      ack.append(box,document.createTextNode("我已核对以上提示及保留范围，同意仅更新选中的渠道。"));
      reviewPanel.appendChild(ack);
    }
  }

  function renderPreview(data) {
    stagedToken = data.token;
    document.getElementById("preview-file-name").textContent =
      data.updatedCompany + " · " + data.filename + (data.review && data.review.ack ? " · 请核对上方提示" : " · 已通过结构检查");
    var stats = document.getElementById("preview-stats");
    stats.replaceChildren();
    [
      ["新增", data.summary.added, "added"],
      ["变更", data.summary.changed, "changed"],
      ["删除", data.summary.removed, "removed"],
      ["未变化", data.summary.unchanged, "same"],
    ].forEach(function (item) {
      var card = node("div", "stat-card " + item[2]);
      card.appendChild(node("span", "", item[0]));
      card.appendChild(node("strong", "", String(item[1])));
      stats.appendChild(card);
    });

    var channelChecks = document.getElementById("channel-checks");
    channelChecks.replaceChildren();
    if (Array.isArray(data.channels)) {
      var incomingKeys = new Set(data.channels.map(function (channel) {
        return channel.key;
      }));
      var removedChannels = window.Pricing.CHANNELS.filter(function (channel) {
        return channel.company === data.updatedCompany &&
          !incomingKeys.has(channel.key);
      }).map(function (channel) { return channel.name; });
      if (removedChannels.length) {
        channelChecks.appendChild(node(
          "p",
          "channel-warning",
          "新价表没有以下旧渠道，确认启用后将停止为其报价：" +
            removedChannels.join("、")
        ));
      }
    }
    data.channelSummaries.forEach(function (channel) {
      var item = node("div", "channel-check");
      item.appendChild(node("strong", "", channel.name));
      item.appendChild(
        node(
          "span",
          "",
          (channel.effectiveDate || "未提供生效日期") +
            " · " +
            channel.countryCount +
            "个国家/地区 · " +
            channel.rateCount +
            "条费率"
        )
      );
      channelChecks.appendChild(item);
    });

    var totalChanges =
      data.summary.added + data.summary.changed + data.summary.removed;
    var noChanges = document.getElementById("no-price-changes");
    var companyState = ((window.LOGISTICS_PRICE_META || {}).companyVersions || {})[data.updatedCompany] || {};
    var metaChanges = data.review && data.review.changes.some(function(c) {
      return !c.skip && (c.oldDate !== c.newDate || c.layoutChanged || (data.review.snapshots[c.key] && !(companyState.layouts || {})[c.key]));
    });
    noChanges.hidden = totalChanges !== 0;
    var needsInitialCloudPublish =
      runtimeMode === "cloud" && !cloudHasPublishedPrices;
    noChanges.textContent = needsInitialCloudPublish
      ? "新文件与内置价格完全一致。请确认发布，完成云端价格初始化。"
      : "新文件与当前价格完全一致，无需更新。";
    if (metaChanges && totalChanges === 0) {
      noChanges.textContent = "费率未变化。确认后仅同步生效日或表头记录，供下次对照。";
    }
    applyButton.disabled = totalChanges === 0 && !needsInitialCloudPublish && !metaChanges;

    var changeList = document.getElementById("change-list");
    changeList.replaceChildren();
    data.details.forEach(function (change) {
      var row = node("article", "change-row");
      var identity = node("div", "change-identity");
      identity.appendChild(node("span", "change-type " + change.type, change.type));
      var name = node("div");
      name.appendChild(node("strong", "", change.channel + " · " + change.country));
      name.appendChild(
        node("small", "", (change.zone ? change.zone + " · " : "") + change.tier)
      );
      identity.appendChild(name);
      row.appendChild(identity);
      if (change.differences.length) {
        var differences = node("div", "difference-list");
        change.differences.forEach(function (difference) {
          differences.appendChild(
            node(
              "span",
              "",
              fieldLabel(difference.field) +
                "：" +
                formatValue(difference.old, difference.field) +
                " → " +
                formatValue(difference.new, difference.field)
            )
          );
        });
        row.appendChild(differences);
      }
      changeList.appendChild(row);
    });
    if (data.detailsTruncated) {
      changeList.appendChild(
        node("p", "change-truncated", "变更较多，当前仅展示前200条明细。")
      );
    }
    previewPanel.hidden = false;
  }

  async function readError(response) {
    try {
      var payload = await response.json();
      if (payload.errors && payload.errors.length) {
        return payload.errors.join("；");
      }
      return payload.error || "操作失败";
    } catch (_error) {
      return "操作失败";
    }
  }

  async function loadVersions() {
    var list = document.getElementById("version-list");
    var statusList = document.getElementById("company-status-list");
    try {
      var response = await fetch("/api/versions", { cache: "no-store" });
      if (!response.ok) {
        throw new Error(await readError(response));
      }
      var data = await response.json();
      activeVersionId = data.activeVersionId;
      var currentCompanyVersions = {};
      statusList.replaceChildren();
      data.companyStatuses.forEach(function (status) {
        currentCompanyVersions[status.company] = status.versionId;
        var card = node("article", "company-status-card");
        var heading = node("div", "company-status-card-heading");
        heading.appendChild(
          node(
            "strong",
            "",
            status.company +
              (status.parentCompany ? "（隶属" + status.parentCompany + "）" : "")
          )
        );
        heading.appendChild(node("span", "current-version-badge", "使用中"));
        card.appendChild(heading);
        card.appendChild(node("p", "company-source-file", status.sourceFile));
        var applied = status.appliedAt ? new Date(status.appliedAt) : null;
        card.appendChild(
          node(
            "span",
            "",
            status.channelCount +
              "个渠道 · " +
              status.rateCount +
              "条费率 · 生效日 " +
              status.effectiveDates.join("、") +
              (applied ? " · 启用于 " + applied.toLocaleString("zh-CN") : "")
          )
        );
        statusList.appendChild(card);
      });

      list.replaceChildren();
      data.versions.forEach(function (version) {
        var item = node("article", "version-row");
        var info = node("div");
        var companies = version.changedCompanies.length
          ? version.changedCompanies.join("、")
          : "历史价格";
        var title = node("strong", "", companies + " · " + version.action + "记录");
        info.appendChild(title);
        var applied = new Date(version.appliedAt);
        info.appendChild(
          node(
            "span",
            "",
            version.sourceFile +
              " · " +
              applied.toLocaleString("zh-CN") +
              (version.id === activeVersionId ? " · 最近一次系统操作" : "")
          )
        );
        if (version.companySummaries.length) {
          info.appendChild(
            node(
              "small",
              "version-company-summary",
              version.companySummaries
                .map(function (summary) {
                  return (
                    summary.company +
                    "：" +
                    summary.channelCount +
                    "个渠道 / " +
                    summary.rateCount +
                    "条费率"
                  );
                })
                .join("；")
            )
          );
        }
        item.appendChild(info);
        var actions = node("div", "version-actions");
        version.companySummaries.forEach(function (summary) {
          if (currentCompanyVersions[summary.company] === version.id) {
            actions.appendChild(
              node("span", "company-in-use-badge", summary.company + "使用中")
            );
            return;
          }
          var button = node(
            "button",
            "rollback-button",
            "恢复" + summary.company + "价格"
          );
          button.type = "button";
          button.dataset.versionId = version.id;
          button.dataset.company = summary.company;
          actions.appendChild(button);
        });
        item.appendChild(actions);
        list.appendChild(item);
      });
    } catch (error) {
      list.replaceChildren(node("p", "version-loading", error.message));
    }
  }

  function loadCloudCurrentPrices() {
    var statusList = document.getElementById("company-status-list");
    var grouped = {};
    window.Pricing.CHANNELS.forEach(function (channel) {
      if (!grouped[channel.company]) {
        grouped[channel.company] = [];
      }
      grouped[channel.company].push(channel);
    });
    var meta = window.LOGISTICS_PRICE_META || {};
    var companyVersions = meta.companyVersions || {};
    activeVersionId = meta.activeVersionId || "";
    statusList.replaceChildren();
    Object.keys(grouped).forEach(function (company) {
      var channels = grouped[company];
      var companyMeta = companyVersions[company] || {};
      var effectiveDates = channels
        .map(function (channel) { return channel.effectiveDate; })
        .filter(function (date, index, dates) { return dates.indexOf(date) === index; });
      var card = node("article", "company-status-card");
      var heading = node("div", "company-status-card-heading");
      heading.appendChild(node("strong", "", company));
      heading.appendChild(node("span", "current-version-badge", "使用中"));
      card.appendChild(heading);
      card.appendChild(
        node("p", "company-source-file", companyMeta.sourceFile || "初始价格快照")
      );
      var applied = companyMeta.updatedAt ? new Date(companyMeta.updatedAt) : null;
      card.appendChild(
        node(
          "span",
          "",
          channels.length +
            "个渠道 · " +
            channels.reduce(function (sum, channel) { return sum + channel.rates.length; }, 0) +
            "条费率 · 生效日 " +
            effectiveDates.join("、") +
            (applied ? " · 启用于 " + applied.toLocaleString("zh-CN") : "")
        )
      );
      if (companyMeta.held && companyMeta.held.length) {
        card.appendChild(node("p","channel-warning","仍使用旧价：" + channels.filter(function(c){
          return companyMeta.held.includes(c.key);
        }).map(function(c){return c.name;}).join("、")));
      }
      statusList.appendChild(card);
    });
  }

  document.querySelectorAll(".mode-button").forEach(function (button) {
    button.addEventListener("click", function () {
      document.querySelectorAll(".mode-button").forEach(function (item) {
        item.classList.toggle("active", item === button);
      });
      document.querySelectorAll(".app-view").forEach(function (view) {
        view.hidden = view.id !== button.dataset.view;
      });
    });
  });

  fileInput.addEventListener("change", function () {
    clearStatus();
    resetSettings();
    invalidate();
    stagedCloudChannels = null;
    stagedUpdatedCompany = "";
    var file = fileInput.files[0];
    fileLabel.textContent = file ? file.name : "选择 .xlsx 文件";
    previewButton.disabled = !file;
  });

  previewButton.addEventListener("click", async function () {
    var file = fileInput.files[0];
    if (!file || busy) {
      return;
    }
    clearStatus();
    invalidate();
    busy = true;
    fileInput.disabled = true;
    reviewPanel.inert = true;
    previewButton.disabled = true;
    previewButton.firstChild.textContent = "正在检查价格表… ";
    try {
      var preview;
      if (runtimeMode === "cloud") {
        preview = await window.WebPriceImporter.preview(
          file,
          window.Pricing.CHANNELS,
          function (message) { showStatus(message, ""); }, settings
        );
        stagedCloudChannels = preview.channels;
        stagedUpdatedCompany = preview.updatedCompany;
      } else {
        var response = await fetch("/api/import-preview", {
          method: "POST",
          headers: {
            "Content-Type":
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "X-File-Name": encodeURIComponent(file.name),
          },
          body: file,
        });
        if (!response.ok) {
          throw new Error(await readError(response));
        }
        preview = await response.json();
      }
      if (runtimeMode === "cloud" && !preview.review) throw new Error("页面版本已更新，请刷新后重新导入");
      renderPreview(preview);
      renderReview(preview.review);
      if (preview.review && !preview.review.accepted.length) {
        invalidate();
        showStatus("尚未选择可更新的渠道。请在下方核对匹配结果，现有价格保持不变。","error");
        return;
      }
      if (preview.review && preview.review.ack) {
        showStatus("请先核对下方的保留渠道、覆盖变化或手动匹配。确认前不会更改共享价格。","");
        return;
      }
      showStatus("检查通过。请查看下方差异，确认前不会更新价格。", "success");
    } catch (error) {
      previewPanel.hidden = true;
      showStatus(error.message, "error");
    } finally {
      reviewPanel.inert = false;
      busy = false;
      fileInput.disabled = false;
      previewButton.disabled = false;
      previewButton.firstChild.textContent = "检查并生成差异预览 ";
    }
  });

  applyButton.addEventListener("click", async function () {
    if (!stagedToken || busy || applyButton.disabled || (approved && !approved.checked)) {
      return;
    }
    var confirmation = runtimeMode === "cloud"
      ? "确认启用预览中的新价格吗？启用后所有同事刷新网页都会使用该版本。"
      : "确认启用预览中的新价格吗？当前版本会保留，可稍后恢复。";
    if (stagedReview) confirmation += "\n参与更新 " + stagedReview.accepted.length + " 条，保留原价 " + stagedReview.retained.length + " 条。";
    if (!window.confirm(confirmation)) {
      return;
    }
    applyButton.disabled = true;
    busy = fileInput.disabled = previewButton.disabled = reviewPanel.inert = true;
    applyButton.textContent = "正在启用…";
    try {
      var response;
      if (runtimeMode === "cloud") {
        if (!stagedCloudChannels) {
          throw new Error("更新预览已失效，请重新选择文件");
        }
        response = await fetch("/api/prices", {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            baseVersionId: activeVersionId,
            sourceFile: fileInput.files[0].name,
            updatedCompany: stagedUpdatedCompany,
            channels: stagedCloudChannels,
            scope: stagedReview && {keys:stagedReview.accepted, layouts:stagedReview.snapshots,
              held:stagedReview.retained.map(function(c){return c.key;})},
          }),
        });
      } else {
        response = await fetch("/api/import-apply", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ token: stagedToken }),
        });
      }
      if (!response.ok) {
        throw new Error(await readError(response));
      }
      showStatus("新价格已启用，页面即将刷新。", "success");
      setTimeout(function () {
        location.reload();
      }, 900);
    } catch (error) {
      showStatus(error.message, "error");
      busy = fileInput.disabled = previewButton.disabled = reviewPanel.inert = false;
      applyButton.disabled = false;
      applyButton.textContent = "确认启用新价格";
    }
  });

  document.getElementById("version-list").addEventListener("click", async function (event) {
    var button = event.target.closest(".rollback-button");
    if (!button) {
      return;
    }
    var company = button.dataset.company;
    if (
      !window.confirm(
        "确认恢复" + company + "的这个旧价格吗？其他物流公司的价格不会改变。"
      )
    ) {
      return;
    }
    button.disabled = true;
    button.textContent = "正在恢复…";
    try {
      var response = await fetch("/api/rollback", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          versionId: button.dataset.versionId,
          company: company,
        }),
      });
      if (!response.ok) {
        throw new Error(await readError(response));
      }
      location.reload();
    } catch (error) {
      showStatus(error.message, "error");
      button.disabled = false;
      button.textContent = "恢复" + company + "价格";
    }
  });

  publishCloudButton.addEventListener("click", async function () {
    if (publishCloudButton.disabled) {
      return;
    }
    if (!window.confirm("确认把本机当前价格同步到公司共享网页吗？")) {
      return;
    }
    publishCloudButton.disabled = true;
    publishCloudButton.textContent = "正在同步…";
    try {
      var response = await fetch("/api/cloud-publish", { method: "POST" });
      if (!response.ok) {
        throw new Error(await readError(response));
      }
      var result = await response.json();
      showStatus(
        "云端同步成功：" + result.channelCount + "个渠道、" + result.rateCount + "条费率。",
        "success"
      );
      publishCloudButton.textContent = "已同步，可再次发布";
    } catch (error) {
      showStatus(error.message, "error");
      publishCloudButton.textContent = "重新同步当前价格";
    } finally {
      publishCloudButton.disabled = false;
    }
  });

  async function initializeRuntime() {
    serverRequired.hidden = true;
    cloudUpdateInfo.hidden = true;
    updateLive.hidden = true;
    try {
      var response = await fetch("/api/status", { cache: "no-store" });
      if (!response.ok) {
        throw new Error("价格维护服务未启动");
      }
      var status = await response.json();
      if (status.mode === "cloud") {
        runtimeMode = "cloud";
        cloudHasPublishedPrices = Boolean(status.hasPublishedPrices);
        if (!status.storageReady || !status.supportsExcelImport) {
          cloudUpdateInfo.hidden = false;
          cloudUpdateInfo.querySelector("p").textContent =
            "共享价格存储尚未连接，完成Cloudflare数据绑定后即可在线上传价格表。";
          return;
        }
        updateLive.hidden = false;
        localCloudSyncPanel.hidden = true;
        versionHistorySection.hidden = true;
        document.getElementById("upload-processing-note").textContent =
          "文件只在当前浏览器中解析，不会上传原始Excel；确认后仅更新共享费率。";
        loadCloudCurrentPrices();
        return;
      }
      if (status.mode !== "local" || !status.supportsExcelImport) {
        throw new Error("当前服务不支持Excel价格更新");
      }
      updateLive.hidden = false;
      runtimeMode = "local";
      localCloudSyncPanel.hidden = false;
      versionHistorySection.hidden = false;
      if (status.cloudSync && status.cloudSync.configured) {
        publishCloudButton.disabled = false;
        publishCloudButton.textContent = "同步当前价格到公司网页";
        cloudSyncDescription.textContent =
          "已连接 " + status.cloudSync.siteUrl + "。确认Excel更新后，点击右侧按钮即可让所有同事使用新价格。";
      } else {
        publishCloudButton.disabled = true;
        publishCloudButton.textContent = "尚未连接公司网页";
      }
      loadVersions();
    } catch (error) {
      serverRequired.hidden = false;
      serverRequired.querySelector("strong").textContent = "价格更新功能尚未启动";
      serverRequired.querySelector("p").innerHTML =
        "请关闭当前文件页面，在项目文件夹中双击 <code>start.command</code>，再打开终端窗口显示的网址。";
    }
  }

  initializeRuntime();
})();
