// 仅维护静态读音表时运行。输入限定为基本汉字区，不读取任何名单。
ObjC.import("Foundation");
(function () {
  "use strict";
  var groups = Object.create(null), start, i, chars, readings, source;
  for (start = 0x4e00; start <= 0x9fff; start += 256) {
    chars = [];
    for (i = 0; i < 256; i++) chars.push(String.fromCharCode(start + i));
    readings = $.NSString.stringWithString(chars.join("|"))
      .stringByApplyingTransformReverse($.NSStringTransformMandarinToLatin, false)
      .decomposedStringWithCanonicalMapping.js.replace(/u\u0308/g, "v")
      .replace(/[\u0300-\u036f]/g, "").split("|");
    if (readings.length !== chars.length) throw new Error("拼音分隔异常");
    readings.forEach(function (sound, index) {
      if (/^[a-z]+$/.test(sound)) groups[sound] = (groups[sound] || "") + chars[index];
    });
  }
  source = "// 由 tools/build_pinyin.js 使用 macOS MandarinToLatin 生成。\n" +
    "(function (root) {\n  \"use strict\";\n  root.TablePinyin = " +
    JSON.stringify(groups, Object.keys(groups).sort(), 2).replace(/\n/g, "\n  ") +
    ";\n})(typeof window !== \"undefined\" ? window : this);\n";
  if (!$.NSString.stringWithString(source).writeToFileAtomicallyEncodingError(
    "addin/js/pinyin.js", true, $.NSUTF8StringEncoding, null)) throw new Error("无法写入读音表");
})();
