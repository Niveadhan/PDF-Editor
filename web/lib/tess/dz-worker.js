/* Worker wrapper: serves bundled OCR language data to tesseract without network fetches */
(function () {
  var realFetch = self.fetch ? self.fetch.bind(self) : null;
  self.fetch = function (url, opts) {
    var m = /\/([a-z_]+)\.traineddata(\.gz)?$/.exec(String(url));
    if (m) {
      try {
        if (!self.__TESS || !self.__TESS[m[1]]) importScripts('lang-' + m[1] + '.js');
        var b64 = self.__TESS[m[1]], bin = atob(b64), u8 = new Uint8Array(bin.length);
        for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
        delete self.__TESS[m[1]];
        return Promise.resolve(new Response(u8, { status: 200 }));
      } catch (e) {
        return Promise.reject(e);
      }
    }
    return realFetch ? realFetch(url, opts) : Promise.reject(new Error('fetch unavailable'));
  };
  importScripts('worker.min.js');
})();
