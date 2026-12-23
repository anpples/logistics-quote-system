(function (root) {
  "use strict";

  var PYODIDE_VERSION = "0.27.7";
  var PYODIDE_LOCAL_BASE = "vendor/pyodide/";
  var PYODIDE_CDN_BASE =
    "https://cdn.jsdelivr.net/pyodide/v" + PYODIDE_VERSION + "/full/";
  var MAX_UPLOAD_BYTES = 50 * 1024 * 1024;
  var runtimePromise = null;

  function loadScript(source) {
    return new Promise(function (resolve, reject) {
      var script = document.createElement("script");
      script.src = source;
      script.onload = function () {
        script.remove();
        resolve();
      };
      script.onerror = function () {
        script.remove();
        reject(new Error("Excel解析引擎下载失败，请检查网络后重试"));
      };
      document.head.appendChild(script);
    });
  }

  async function initializeRuntime(base) {
    await loadScript(base + "pyodide.js");
    if (typeof root.loadPyodide !== "function") {
      throw new Error("Excel解析引擎脚本未正确加载");
    }
    return root.loadPyodide({ indexURL: base });
  }

  async function loadRuntime(onProgress) {
    if (runtimePromise) {
      return runtimePromise;
    }
    runtimePromise = (async function () {
      if (onProgress) {
        onProgress("首次使用正在加载Excel解析引擎，请稍候…");
      }
      var pyodide;
      try {
        pyodide = await initializeRuntime(PYODIDE_LOCAL_BASE);
      } catch (localError) {
        try {
          pyodide = await initializeRuntime(PYODIDE_CDN_BASE);
        } catch (fallbackError) {
          console.warn("Excel解析引擎初始化失败", localError, fallbackError);
          throw new Error("Excel解析引擎初始化失败，请检查网络后重试");
        }
      }
      var sourceResponse = await fetch("importer.py", { cache: "no-store" });
      if (!sourceResponse.ok) {
        throw new Error("无法读取物流价格表解析规则");
      }
      await pyodide.runPythonAsync(await sourceResponse.text());
      return pyodide;
    })();
    try {
      return await runtimePromise;
    } catch (error) {
      runtimePromise = null;
      throw error;
    }
  }

  async function preview(file, currentChannels, onProgress) {
    if (!file || !file.name.toLowerCase().endsWith(".xlsx")) {
      throw new Error("只支持 .xlsx 文件");
    }
    if (file.size <= 0 || file.size > MAX_UPLOAD_BYTES) {
      throw new Error("文件为空或超过50MB，已拒绝读取");
    }
    var pyodide = await loadRuntime(onProgress);
    if (onProgress) {
      onProgress("正在识别物流公司、渠道和价格档位…");
    }
    var bytes = new Uint8Array(await file.arrayBuffer());
    pyodide.FS.writeFile("/tmp/logistics-price.xlsx", bytes);
    pyodide.FS.writeFile(
      "/tmp/current-prices.json",
      new TextEncoder().encode(JSON.stringify(currentChannels))
    );
    var resultText = await pyodide.runPythonAsync(`
import json
import traceback

def _web_price_preview():
    stage = "读取新价格表"
    try:
        with open("/tmp/logistics-price.xlsx", "rb") as handle:
            incoming = parse_price_workbook(handle.read())
        stage = "读取当前共享价格"
        with open("/tmp/current-prices.json", "r", encoding="utf-8") as handle:
            current = json.load(handle)
        if not incoming:
            raise ImportValidationError(["未读取到有效渠道，未更新价格"])
        company = incoming[0]["company"]
        stage = company + "渠道校验"
        old_company = [channel for channel in current if channel.get("company") == company]
        other_keys = {channel.get("key") for channel in current if channel.get("company") != company}
        keys = [channel.get("key") for channel in incoming]
        if len(set(keys)) != len(keys) or other_keys.intersection(keys):
            raise ImportValidationError([company + "渠道代码重复或与其他物流商冲突，已停止更新"])
        stage = company + "差异预览"
        comparison = compare_channels(old_company, incoming)
        # Preserve untouched carriers verbatim; the server still validates the full snapshot.
        merged = merge_company_channels(current, incoming)
        return json.dumps({
            "ok": True,
            "updatedCompany": incoming[0]["company"],
            "channels": merged,
            **comparison,
        }, ensure_ascii=False, separators=(",", ":"))
    except ImportValidationError as exc:
        return json.dumps({"ok": False, "errors": exc.errors}, ensure_ascii=False)
    except Exception as exc:
        traceback.print_exc()
        return json.dumps({
            "ok": False,
            "errors": [stage + "失败（" + type(exc).__name__ + "），请将此提示发给维护人员"],
        }, ensure_ascii=False)

_web_price_preview()
`);
    var result = JSON.parse(resultText);
    if (!result.ok) {
      throw new Error((result.errors || ["价格表检查未通过"]).join("；"));
    }
    return {
      token: "browser-" + Date.now(),
      filename: file.name,
      updatedCompany: result.updatedCompany,
      channels: result.channels,
      summary: result.summary,
      details: result.details,
      detailsTruncated: result.detailsTruncated,
      channelSummaries: result.channelSummaries,
    };
  }

  root.WebPriceImporter = {
    preview: preview,
  };
})(typeof globalThis !== "undefined" ? globalThis : this);
