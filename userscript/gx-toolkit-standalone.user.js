// ==UserScript==
// @name         SP Storage Dashboard (Graph Explorer)
// @namespace    https://github.com/lekmedev/sp-storage-dashboard
// @version      8.6.3
// @description  Quét dung lượng SharePoint theo phòng ban trên Graph Explorer: JSON batching, auto-retry 429/401, luôn kèm Thùng rác, so sánh mốc cũ (dán A4:E24), xuất Excel giữ nguyên chart + xuất All User ARS & Deprovision qua menu sổ xuống. Bản STANDALONE — mọi module nhúng sẵn, không cần @require.
// @downloadURL  https://p.8biz.net/raw/gx-toolkit.user.js
// @updateURL    https://p.8biz.net/raw/gx-toolkit.user.js
// @match        https://developer.microsoft.com/en-us/graph/graph-explorer*
// @match        https://developer.microsoft.com/graph/graph-explorer*
// @grant        none
// @run-at       document-start
// ==/UserScript==

/* =========================================================================
   MODULE NHÚNG SẴN (bản standalone — không cần @require)
   1. JSZip 3.10.1   2. gx-style (window.GX_STYLES)
   3. gx-template (window.GX_TEMPLATE_B64)   4. gx-html (window.GX_HTML)
   5. gx-ars (window.GX_ARS — xuất All User ARS + Deprovision)
   Sinh tự động bằng tools/build-userscript.py — đừng sửa tay file này.
   ========================================================================= */


/* ============================ jszip.min.js ============================ */

/*!

JSZip v3.10.1 - A JavaScript class for generating and reading zip files
<http://stuartk.com/jszip>

(c) 2009-2016 Stuart Knightley <stuart [at] stuartk.com>
Dual licenced under the MIT license or GPLv3. See https://raw.github.com/Stuk/jszip/main/LICENSE.markdown.

JSZip uses the library pako released under the MIT license :
https://github.com/nodeca/pako/blob/main/LICENSE
*/

!function(e){if("object"==typeof exports&&"undefined"!=typeof module)module.exports=e();else if("function"==typeof define&&define.amd)define([],e);else{("undefined"!=typeof window?window:"undefined"!=typeof global?global:"undefined"!=typeof self?self:this).JSZip=e()}}(function(){return function s(a,o,h){function u(r,e){if(!o[r]){if(!a[r]){var t="function"==typeof require&&require;if(!e&&t)return t(r,!0);if(l)return l(r,!0);var n=new Error("Cannot find module '"+r+"'");throw n.code="MODULE_NOT_FOUND",n}var i=o[r]={exports:{}};a[r][0].call(i.exports,function(e){var t=a[r][1][e];return u(t||e)},i,i.exports,s,a,o,h)}return o[r].exports}for(var l="function"==typeof require&&require,e=0;e<h.length;e++)u(h[e]);return u}({1:[function(e,t,r){"use strict";var d=e("./utils"),c=e("./support"),p="ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/=";r.encode=function(e){for(var t,r,n,i,s,a,o,h=[],u=0,l=e.length,f=l,c="string"!==d.getTypeOf(e);u<e.length;)f=l-u,n=c?(t=e[u++],r=u<l?e[u++]:0,u<l?e[u++]:0):(t=e.charCodeAt(u++),r=u<l?e.charCodeAt(u++):0,u<l?e.charCodeAt(u++):0),i=t>>2,s=(3&t)<<4|r>>4,a=1<f?(15&r)<<2|n>>6:64,o=2<f?63&n:64,h.push(p.charAt(i)+p.charAt(s)+p.charAt(a)+p.charAt(o));return h.join("")},r.decode=function(e){var t,r,n,i,s,a,o=0,h=0,u="data:";if(e.substr(0,u.length)===u)throw new Error("Invalid base64 input, it looks like a data url.");var l,f=3*(e=e.replace(/[^A-Za-z0-9+/=]/g,"")).length/4;if(e.charAt(e.length-1)===p.charAt(64)&&f--,e.charAt(e.length-2)===p.charAt(64)&&f--,f%1!=0)throw new Error("Invalid base64 input, bad content length.");for(l=c.uint8array?new Uint8Array(0|f):new Array(0|f);o<e.length;)t=p.indexOf(e.charAt(o++))<<2|(i=p.indexOf(e.charAt(o++)))>>4,r=(15&i)<<4|(s=p.indexOf(e.charAt(o++)))>>2,n=(3&s)<<6|(a=p.indexOf(e.charAt(o++))),l[h++]=t,64!==s&&(l[h++]=r),64!==a&&(l[h++]=n);return l}},{"./support":30,"./utils":32}],2:[function(e,t,r){"use strict";var n=e("./external"),i=e("./stream/DataWorker"),s=e("./stream/Crc32Probe"),a=e("./stream/DataLengthProbe");function o(e,t,r,n,i){this.compressedSize=e,this.uncompressedSize=t,this.crc32=r,this.compression=n,this.compressedContent=i}o.prototype={getContentWorker:function(){var e=new i(n.Promise.resolve(this.compressedContent)).pipe(this.compression.uncompressWorker()).pipe(new a("data_length")),t=this;return e.on("end",function(){if(this.streamInfo.data_length!==t.uncompressedSize)throw new Error("Bug : uncompressed data size mismatch")}),e},getCompressedWorker:function(){return new i(n.Promise.resolve(this.compressedContent)).withStreamInfo("compressedSize",this.compressedSize).withStreamInfo("uncompressedSize",this.uncompressedSize).withStreamInfo("crc32",this.crc32).withStreamInfo("compression",this.compression)}},o.createWorkerFrom=function(e,t,r){return e.pipe(new s).pipe(new a("uncompressedSize")).pipe(t.compressWorker(r)).pipe(new a("compressedSize")).withStreamInfo("compression",t)},t.exports=o},{"./external":6,"./stream/Crc32Probe":25,"./stream/DataLengthProbe":26,"./stream/DataWorker":27}],3:[function(e,t,r){"use strict";var n=e("./stream/GenericWorker");r.STORE={magic:"\0\0",compressWorker:function(){return new n("STORE compression")},uncompressWorker:function(){return new n("STORE decompression")}},r.DEFLATE=e("./flate")},{"./flate":7,"./stream/GenericWorker":28}],4:[function(e,t,r){"use strict";var n=e("./utils");var o=function(){for(var e,t=[],r=0;r<256;r++){e=r;for(var n=0;n<8;n++)e=1&e?3988292384^e>>>1:e>>>1;t[r]=e}return t}();t.exports=function(e,t){return void 0!==e&&e.length?"string"!==n.getTypeOf(e)?function(e,t,r,n){var i=o,s=n+r;e^=-1;for(var a=n;a<s;a++)e=e>>>8^i[255&(e^t[a])];return-1^e}(0|t,e,e.length,0):function(e,t,r,n){var i=o,s=n+r;e^=-1;for(var a=n;a<s;a++)e=e>>>8^i[255&(e^t.charCodeAt(a))];return-1^e}(0|t,e,e.length,0):0}},{"./utils":32}],5:[function(e,t,r){"use strict";r.base64=!1,r.binary=!1,r.dir=!1,r.createFolders=!0,r.date=null,r.compression=null,r.compressionOptions=null,r.comment=null,r.unixPermissions=null,r.dosPermissions=null},{}],6:[function(e,t,r){"use strict";var n=null;n="undefined"!=typeof Promise?Promise:e("lie"),t.exports={Promise:n}},{lie:37}],7:[function(e,t,r){"use strict";var n="undefined"!=typeof Uint8Array&&"undefined"!=typeof Uint16Array&&"undefined"!=typeof Uint32Array,i=e("pako"),s=e("./utils"),a=e("./stream/GenericWorker"),o=n?"uint8array":"array";function h(e,t){a.call(this,"FlateWorker/"+e),this._pako=null,this._pakoAction=e,this._pakoOptions=t,this.meta={}}r.magic="\b\0",s.inherits(h,a),h.prototype.processChunk=function(e){this.meta=e.meta,null===this._pako&&this._createPako(),this._pako.push(s.transformTo(o,e.data),!1)},h.prototype.flush=function(){a.prototype.flush.call(this),null===this._pako&&this._createPako(),this._pako.push([],!0)},h.prototype.cleanUp=function(){a.prototype.cleanUp.call(this),this._pako=null},h.prototype._createPako=function(){this._pako=new i[this._pakoAction]({raw:!0,level:this._pakoOptions.level||-1});var t=this;this._pako.onData=function(e){t.push({data:e,meta:t.meta})}},r.compressWorker=function(e){return new h("Deflate",e)},r.uncompressWorker=function(){return new h("Inflate",{})}},{"./stream/GenericWorker":28,"./utils":32,pako:38}],8:[function(e,t,r){"use strict";function A(e,t){var r,n="";for(r=0;r<t;r++)n+=String.fromCharCode(255&e),e>>>=8;return n}function n(e,t,r,n,i,s){var a,o,h=e.file,u=e.compression,l=s!==O.utf8encode,f=I.transformTo("string",s(h.name)),c=I.transformTo("string",O.utf8encode(h.name)),d=h.comment,p=I.transformTo("string",s(d)),m=I.transformTo("string",O.utf8encode(d)),_=c.length!==h.name.length,g=m.length!==d.length,b="",v="",y="",w=h.dir,k=h.date,x={crc32:0,compressedSize:0,uncompressedSize:0};t&&!r||(x.crc32=e.crc32,x.compressedSize=e.compressedSize,x.uncompressedSize=e.uncompressedSize);var S=0;t&&(S|=8),l||!_&&!g||(S|=2048);var z=0,C=0;w&&(z|=16),"UNIX"===i?(C=798,z|=function(e,t){var r=e;return e||(r=t?16893:33204),(65535&r)<<16}(h.unixPermissions,w)):(C=20,z|=function(e){return 63&(e||0)}(h.dosPermissions)),a=k.getUTCHours(),a<<=6,a|=k.getUTCMinutes(),a<<=5,a|=k.getUTCSeconds()/2,o=k.getUTCFullYear()-1980,o<<=4,o|=k.getUTCMonth()+1,o<<=5,o|=k.getUTCDate(),_&&(v=A(1,1)+A(B(f),4)+c,b+="up"+A(v.length,2)+v),g&&(y=A(1,1)+A(B(p),4)+m,b+="uc"+A(y.length,2)+y);var E="";return E+="\n\0",E+=A(S,2),E+=u.magic,E+=A(a,2),E+=A(o,2),E+=A(x.crc32,4),E+=A(x.compressedSize,4),E+=A(x.uncompressedSize,4),E+=A(f.length,2),E+=A(b.length,2),{fileRecord:R.LOCAL_FILE_HEADER+E+f+b,dirRecord:R.CENTRAL_FILE_HEADER+A(C,2)+E+A(p.length,2)+"\0\0\0\0"+A(z,4)+A(n,4)+f+b+p}}var I=e("../utils"),i=e("../stream/GenericWorker"),O=e("../utf8"),B=e("../crc32"),R=e("../signature");function s(e,t,r,n){i.call(this,"ZipFileWorker"),this.bytesWritten=0,this.zipComment=t,this.zipPlatform=r,this.encodeFileName=n,this.streamFiles=e,this.accumulate=!1,this.contentBuffer=[],this.dirRecords=[],this.currentSourceOffset=0,this.entriesCount=0,this.currentFile=null,this._sources=[]}I.inherits(s,i),s.prototype.push=function(e){var t=e.meta.percent||0,r=this.entriesCount,n=this._sources.length;this.accumulate?this.contentBuffer.push(e):(this.bytesWritten+=e.data.length,i.prototype.push.call(this,{data:e.data,meta:{currentFile:this.currentFile,percent:r?(t+100*(r-n-1))/r:100}}))},s.prototype.openedSource=function(e){this.currentSourceOffset=this.bytesWritten,this.currentFile=e.file.name;var t=this.streamFiles&&!e.file.dir;if(t){var r=n(e,t,!1,this.currentSourceOffset,this.zipPlatform,this.encodeFileName);this.push({data:r.fileRecord,meta:{percent:0}})}else this.accumulate=!0},s.prototype.closedSource=function(e){this.accumulate=!1;var t=this.streamFiles&&!e.file.dir,r=n(e,t,!0,this.currentSourceOffset,this.zipPlatform,this.encodeFileName);if(this.dirRecords.push(r.dirRecord),t)this.push({data:function(e){return R.DATA_DESCRIPTOR+A(e.crc32,4)+A(e.compressedSize,4)+A(e.uncompressedSize,4)}(e),meta:{percent:100}});else for(this.push({data:r.fileRecord,meta:{percent:0}});this.contentBuffer.length;)this.push(this.contentBuffer.shift());this.currentFile=null},s.prototype.flush=function(){for(var e=this.bytesWritten,t=0;t<this.dirRecords.length;t++)this.push({data:this.dirRecords[t],meta:{percent:100}});var r=this.bytesWritten-e,n=function(e,t,r,n,i){var s=I.transformTo("string",i(n));return R.CENTRAL_DIRECTORY_END+"\0\0\0\0"+A(e,2)+A(e,2)+A(t,4)+A(r,4)+A(s.length,2)+s}(this.dirRecords.length,r,e,this.zipComment,this.encodeFileName);this.push({data:n,meta:{percent:100}})},s.prototype.prepareNextSource=function(){this.previous=this._sources.shift(),this.openedSource(this.previous.streamInfo),this.isPaused?this.previous.pause():this.previous.resume()},s.prototype.registerPrevious=function(e){this._sources.push(e);var t=this;return e.on("data",function(e){t.processChunk(e)}),e.on("end",function(){t.closedSource(t.previous.streamInfo),t._sources.length?t.prepareNextSource():t.end()}),e.on("error",function(e){t.error(e)}),this},s.prototype.resume=function(){return!!i.prototype.resume.call(this)&&(!this.previous&&this._sources.length?(this.prepareNextSource(),!0):this.previous||this._sources.length||this.generatedError?void 0:(this.end(),!0))},s.prototype.error=function(e){var t=this._sources;if(!i.prototype.error.call(this,e))return!1;for(var r=0;r<t.length;r++)try{t[r].error(e)}catch(e){}return!0},s.prototype.lock=function(){i.prototype.lock.call(this);for(var e=this._sources,t=0;t<e.length;t++)e[t].lock()},t.exports=s},{"../crc32":4,"../signature":23,"../stream/GenericWorker":28,"../utf8":31,"../utils":32}],9:[function(e,t,r){"use strict";var u=e("../compressions"),n=e("./ZipFileWorker");r.generateWorker=function(e,a,t){var o=new n(a.streamFiles,t,a.platform,a.encodeFileName),h=0;try{e.forEach(function(e,t){h++;var r=function(e,t){var r=e||t,n=u[r];if(!n)throw new Error(r+" is not a valid compression method !");return n}(t.options.compression,a.compression),n=t.options.compressionOptions||a.compressionOptions||{},i=t.dir,s=t.date;t._compressWorker(r,n).withStreamInfo("file",{name:e,dir:i,date:s,comment:t.comment||"",unixPermissions:t.unixPermissions,dosPermissions:t.dosPermissions}).pipe(o)}),o.entriesCount=h}catch(e){o.error(e)}return o}},{"../compressions":3,"./ZipFileWorker":8}],10:[function(e,t,r){"use strict";function n(){if(!(this instanceof n))return new n;if(arguments.length)throw new Error("The constructor with parameters has been removed in JSZip 3.0, please check the upgrade guide.");this.files=Object.create(null),this.comment=null,this.root="",this.clone=function(){var e=new n;for(var t in this)"function"!=typeof this[t]&&(e[t]=this[t]);return e}}(n.prototype=e("./object")).loadAsync=e("./load"),n.support=e("./support"),n.defaults=e("./defaults"),n.version="3.10.1",n.loadAsync=function(e,t){return(new n).loadAsync(e,t)},n.external=e("./external"),t.exports=n},{"./defaults":5,"./external":6,"./load":11,"./object":15,"./support":30}],11:[function(e,t,r){"use strict";var u=e("./utils"),i=e("./external"),n=e("./utf8"),s=e("./zipEntries"),a=e("./stream/Crc32Probe"),l=e("./nodejsUtils");function f(n){return new i.Promise(function(e,t){var r=n.decompressed.getContentWorker().pipe(new a);r.on("error",function(e){t(e)}).on("end",function(){r.streamInfo.crc32!==n.decompressed.crc32?t(new Error("Corrupted zip : CRC32 mismatch")):e()}).resume()})}t.exports=function(e,o){var h=this;return o=u.extend(o||{},{base64:!1,checkCRC32:!1,optimizedBinaryString:!1,createFolders:!1,decodeFileName:n.utf8decode}),l.isNode&&l.isStream(e)?i.Promise.reject(new Error("JSZip can't accept a stream when loading a zip file.")):u.prepareContent("the loaded zip file",e,!0,o.optimizedBinaryString,o.base64).then(function(e){var t=new s(o);return t.load(e),t}).then(function(e){var t=[i.Promise.resolve(e)],r=e.files;if(o.checkCRC32)for(var n=0;n<r.length;n++)t.push(f(r[n]));return i.Promise.all(t)}).then(function(e){for(var t=e.shift(),r=t.files,n=0;n<r.length;n++){var i=r[n],s=i.fileNameStr,a=u.resolve(i.fileNameStr);h.file(a,i.decompressed,{binary:!0,optimizedBinaryString:!0,date:i.date,dir:i.dir,comment:i.fileCommentStr.length?i.fileCommentStr:null,unixPermissions:i.unixPermissions,dosPermissions:i.dosPermissions,createFolders:o.createFolders}),i.dir||(h.file(a).unsafeOriginalName=s)}return t.zipComment.length&&(h.comment=t.zipComment),h})}},{"./external":6,"./nodejsUtils":14,"./stream/Crc32Probe":25,"./utf8":31,"./utils":32,"./zipEntries":33}],12:[function(e,t,r){"use strict";var n=e("../utils"),i=e("../stream/GenericWorker");function s(e,t){i.call(this,"Nodejs stream input adapter for "+e),this._upstreamEnded=!1,this._bindStream(t)}n.inherits(s,i),s.prototype._bindStream=function(e){var t=this;(this._stream=e).pause(),e.on("data",function(e){t.push({data:e,meta:{percent:0}})}).on("error",function(e){t.isPaused?this.generatedError=e:t.error(e)}).on("end",function(){t.isPaused?t._upstreamEnded=!0:t.end()})},s.prototype.pause=function(){return!!i.prototype.pause.call(this)&&(this._stream.pause(),!0)},s.prototype.resume=function(){return!!i.prototype.resume.call(this)&&(this._upstreamEnded?this.end():this._stream.resume(),!0)},t.exports=s},{"../stream/GenericWorker":28,"../utils":32}],13:[function(e,t,r){"use strict";var i=e("readable-stream").Readable;function n(e,t,r){i.call(this,t),this._helper=e;var n=this;e.on("data",function(e,t){n.push(e)||n._helper.pause(),r&&r(t)}).on("error",function(e){n.emit("error",e)}).on("end",function(){n.push(null)})}e("../utils").inherits(n,i),n.prototype._read=function(){this._helper.resume()},t.exports=n},{"../utils":32,"readable-stream":16}],14:[function(e,t,r){"use strict";t.exports={isNode:"undefined"!=typeof Buffer,newBufferFrom:function(e,t){if(Buffer.from&&Buffer.from!==Uint8Array.from)return Buffer.from(e,t);if("number"==typeof e)throw new Error('The "data" argument must not be a number');return new Buffer(e,t)},allocBuffer:function(e){if(Buffer.alloc)return Buffer.alloc(e);var t=new Buffer(e);return t.fill(0),t},isBuffer:function(e){return Buffer.isBuffer(e)},isStream:function(e){return e&&"function"==typeof e.on&&"function"==typeof e.pause&&"function"==typeof e.resume}}},{}],15:[function(e,t,r){"use strict";function s(e,t,r){var n,i=u.getTypeOf(t),s=u.extend(r||{},f);s.date=s.date||new Date,null!==s.compression&&(s.compression=s.compression.toUpperCase()),"string"==typeof s.unixPermissions&&(s.unixPermissions=parseInt(s.unixPermissions,8)),s.unixPermissions&&16384&s.unixPermissions&&(s.dir=!0),s.dosPermissions&&16&s.dosPermissions&&(s.dir=!0),s.dir&&(e=g(e)),s.createFolders&&(n=_(e))&&b.call(this,n,!0);var a="string"===i&&!1===s.binary&&!1===s.base64;r&&void 0!==r.binary||(s.binary=!a),(t instanceof c&&0===t.uncompressedSize||s.dir||!t||0===t.length)&&(s.base64=!1,s.binary=!0,t="",s.compression="STORE",i="string");var o=null;o=t instanceof c||t instanceof l?t:p.isNode&&p.isStream(t)?new m(e,t):u.prepareContent(e,t,s.binary,s.optimizedBinaryString,s.base64);var h=new d(e,o,s);this.files[e]=h}var i=e("./utf8"),u=e("./utils"),l=e("./stream/GenericWorker"),a=e("./stream/StreamHelper"),f=e("./defaults"),c=e("./compressedObject"),d=e("./zipObject"),o=e("./generate"),p=e("./nodejsUtils"),m=e("./nodejs/NodejsStreamInputAdapter"),_=function(e){"/"===e.slice(-1)&&(e=e.substring(0,e.length-1));var t=e.lastIndexOf("/");return 0<t?e.substring(0,t):""},g=function(e){return"/"!==e.slice(-1)&&(e+="/"),e},b=function(e,t){return t=void 0!==t?t:f.createFolders,e=g(e),this.files[e]||s.call(this,e,null,{dir:!0,createFolders:t}),this.files[e]};function h(e){return"[object RegExp]"===Object.prototype.toString.call(e)}var n={load:function(){throw new Error("This method has been removed in JSZip 3.0, please check the upgrade guide.")},forEach:function(e){var t,r,n;for(t in this.files)n=this.files[t],(r=t.slice(this.root.length,t.length))&&t.slice(0,this.root.length)===this.root&&e(r,n)},filter:function(r){var n=[];return this.forEach(function(e,t){r(e,t)&&n.push(t)}),n},file:function(e,t,r){if(1!==arguments.length)return e=this.root+e,s.call(this,e,t,r),this;if(h(e)){var n=e;return this.filter(function(e,t){return!t.dir&&n.test(e)})}var i=this.files[this.root+e];return i&&!i.dir?i:null},folder:function(r){if(!r)return this;if(h(r))return this.filter(function(e,t){return t.dir&&r.test(e)});var e=this.root+r,t=b.call(this,e),n=this.clone();return n.root=t.name,n},remove:function(r){r=this.root+r;var e=this.files[r];if(e||("/"!==r.slice(-1)&&(r+="/"),e=this.files[r]),e&&!e.dir)delete this.files[r];else for(var t=this.filter(function(e,t){return t.name.slice(0,r.length)===r}),n=0;n<t.length;n++)delete this.files[t[n].name];return this},generate:function(){throw new Error("This method has been removed in JSZip 3.0, please check the upgrade guide.")},generateInternalStream:function(e){var t,r={};try{if((r=u.extend(e||{},{streamFiles:!1,compression:"STORE",compressionOptions:null,type:"",platform:"DOS",comment:null,mimeType:"application/zip",encodeFileName:i.utf8encode})).type=r.type.toLowerCase(),r.compression=r.compression.toUpperCase(),"binarystring"===r.type&&(r.type="string"),!r.type)throw new Error("No output type specified.");u.checkSupport(r.type),"darwin"!==r.platform&&"freebsd"!==r.platform&&"linux"!==r.platform&&"sunos"!==r.platform||(r.platform="UNIX"),"win32"===r.platform&&(r.platform="DOS");var n=r.comment||this.comment||"";t=o.generateWorker(this,r,n)}catch(e){(t=new l("error")).error(e)}return new a(t,r.type||"string",r.mimeType)},generateAsync:function(e,t){return this.generateInternalStream(e).accumulate(t)},generateNodeStream:function(e,t){return(e=e||{}).type||(e.type="nodebuffer"),this.generateInternalStream(e).toNodejsStream(t)}};t.exports=n},{"./compressedObject":2,"./defaults":5,"./generate":9,"./nodejs/NodejsStreamInputAdapter":12,"./nodejsUtils":14,"./stream/GenericWorker":28,"./stream/StreamHelper":29,"./utf8":31,"./utils":32,"./zipObject":35}],16:[function(e,t,r){"use strict";t.exports=e("stream")},{stream:void 0}],17:[function(e,t,r){"use strict";var n=e("./DataReader");function i(e){n.call(this,e);for(var t=0;t<this.data.length;t++)e[t]=255&e[t]}e("../utils").inherits(i,n),i.prototype.byteAt=function(e){return this.data[this.zero+e]},i.prototype.lastIndexOfSignature=function(e){for(var t=e.charCodeAt(0),r=e.charCodeAt(1),n=e.charCodeAt(2),i=e.charCodeAt(3),s=this.length-4;0<=s;--s)if(this.data[s]===t&&this.data[s+1]===r&&this.data[s+2]===n&&this.data[s+3]===i)return s-this.zero;return-1},i.prototype.readAndCheckSignature=function(e){var t=e.charCodeAt(0),r=e.charCodeAt(1),n=e.charCodeAt(2),i=e.charCodeAt(3),s=this.readData(4);return t===s[0]&&r===s[1]&&n===s[2]&&i===s[3]},i.prototype.readData=function(e){if(this.checkOffset(e),0===e)return[];var t=this.data.slice(this.zero+this.index,this.zero+this.index+e);return this.index+=e,t},t.exports=i},{"../utils":32,"./DataReader":18}],18:[function(e,t,r){"use strict";var n=e("../utils");function i(e){this.data=e,this.length=e.length,this.index=0,this.zero=0}i.prototype={checkOffset:function(e){this.checkIndex(this.index+e)},checkIndex:function(e){if(this.length<this.zero+e||e<0)throw new Error("End of data reached (data length = "+this.length+", asked index = "+e+"). Corrupted zip ?")},setIndex:function(e){this.checkIndex(e),this.index=e},skip:function(e){this.setIndex(this.index+e)},byteAt:function(){},readInt:function(e){var t,r=0;for(this.checkOffset(e),t=this.index+e-1;t>=this.index;t--)r=(r<<8)+this.byteAt(t);return this.index+=e,r},readString:function(e){return n.transformTo("string",this.readData(e))},readData:function(){},lastIndexOfSignature:function(){},readAndCheckSignature:function(){},readDate:function(){var e=this.readInt(4);return new Date(Date.UTC(1980+(e>>25&127),(e>>21&15)-1,e>>16&31,e>>11&31,e>>5&63,(31&e)<<1))}},t.exports=i},{"../utils":32}],19:[function(e,t,r){"use strict";var n=e("./Uint8ArrayReader");function i(e){n.call(this,e)}e("../utils").inherits(i,n),i.prototype.readData=function(e){this.checkOffset(e);var t=this.data.slice(this.zero+this.index,this.zero+this.index+e);return this.index+=e,t},t.exports=i},{"../utils":32,"./Uint8ArrayReader":21}],20:[function(e,t,r){"use strict";var n=e("./DataReader");function i(e){n.call(this,e)}e("../utils").inherits(i,n),i.prototype.byteAt=function(e){return this.data.charCodeAt(this.zero+e)},i.prototype.lastIndexOfSignature=function(e){return this.data.lastIndexOf(e)-this.zero},i.prototype.readAndCheckSignature=function(e){return e===this.readData(4)},i.prototype.readData=function(e){this.checkOffset(e);var t=this.data.slice(this.zero+this.index,this.zero+this.index+e);return this.index+=e,t},t.exports=i},{"../utils":32,"./DataReader":18}],21:[function(e,t,r){"use strict";var n=e("./ArrayReader");function i(e){n.call(this,e)}e("../utils").inherits(i,n),i.prototype.readData=function(e){if(this.checkOffset(e),0===e)return new Uint8Array(0);var t=this.data.subarray(this.zero+this.index,this.zero+this.index+e);return this.index+=e,t},t.exports=i},{"../utils":32,"./ArrayReader":17}],22:[function(e,t,r){"use strict";var n=e("../utils"),i=e("../support"),s=e("./ArrayReader"),a=e("./StringReader"),o=e("./NodeBufferReader"),h=e("./Uint8ArrayReader");t.exports=function(e){var t=n.getTypeOf(e);return n.checkSupport(t),"string"!==t||i.uint8array?"nodebuffer"===t?new o(e):i.uint8array?new h(n.transformTo("uint8array",e)):new s(n.transformTo("array",e)):new a(e)}},{"../support":30,"../utils":32,"./ArrayReader":17,"./NodeBufferReader":19,"./StringReader":20,"./Uint8ArrayReader":21}],23:[function(e,t,r){"use strict";r.LOCAL_FILE_HEADER="PK",r.CENTRAL_FILE_HEADER="PK",r.CENTRAL_DIRECTORY_END="PK",r.ZIP64_CENTRAL_DIRECTORY_LOCATOR="PK",r.ZIP64_CENTRAL_DIRECTORY_END="PK",r.DATA_DESCRIPTOR="PK\b"},{}],24:[function(e,t,r){"use strict";var n=e("./GenericWorker"),i=e("../utils");function s(e){n.call(this,"ConvertWorker to "+e),this.destType=e}i.inherits(s,n),s.prototype.processChunk=function(e){this.push({data:i.transformTo(this.destType,e.data),meta:e.meta})},t.exports=s},{"../utils":32,"./GenericWorker":28}],25:[function(e,t,r){"use strict";var n=e("./GenericWorker"),i=e("../crc32");function s(){n.call(this,"Crc32Probe"),this.withStreamInfo("crc32",0)}e("../utils").inherits(s,n),s.prototype.processChunk=function(e){this.streamInfo.crc32=i(e.data,this.streamInfo.crc32||0),this.push(e)},t.exports=s},{"../crc32":4,"../utils":32,"./GenericWorker":28}],26:[function(e,t,r){"use strict";var n=e("../utils"),i=e("./GenericWorker");function s(e){i.call(this,"DataLengthProbe for "+e),this.propName=e,this.withStreamInfo(e,0)}n.inherits(s,i),s.prototype.processChunk=function(e){if(e){var t=this.streamInfo[this.propName]||0;this.streamInfo[this.propName]=t+e.data.length}i.prototype.processChunk.call(this,e)},t.exports=s},{"../utils":32,"./GenericWorker":28}],27:[function(e,t,r){"use strict";var n=e("../utils"),i=e("./GenericWorker");function s(e){i.call(this,"DataWorker");var t=this;this.dataIsReady=!1,this.index=0,this.max=0,this.data=null,this.type="",this._tickScheduled=!1,e.then(function(e){t.dataIsReady=!0,t.data=e,t.max=e&&e.length||0,t.type=n.getTypeOf(e),t.isPaused||t._tickAndRepeat()},function(e){t.error(e)})}n.inherits(s,i),s.prototype.cleanUp=function(){i.prototype.cleanUp.call(this),this.data=null},s.prototype.resume=function(){return!!i.prototype.resume.call(this)&&(!this._tickScheduled&&this.dataIsReady&&(this._tickScheduled=!0,n.delay(this._tickAndRepeat,[],this)),!0)},s.prototype._tickAndRepeat=function(){this._tickScheduled=!1,this.isPaused||this.isFinished||(this._tick(),this.isFinished||(n.delay(this._tickAndRepeat,[],this),this._tickScheduled=!0))},s.prototype._tick=function(){if(this.isPaused||this.isFinished)return!1;var e=null,t=Math.min(this.max,this.index+16384);if(this.index>=this.max)return this.end();switch(this.type){case"string":e=this.data.substring(this.index,t);break;case"uint8array":e=this.data.subarray(this.index,t);break;case"array":case"nodebuffer":e=this.data.slice(this.index,t)}return this.index=t,this.push({data:e,meta:{percent:this.max?this.index/this.max*100:0}})},t.exports=s},{"../utils":32,"./GenericWorker":28}],28:[function(e,t,r){"use strict";function n(e){this.name=e||"default",this.streamInfo={},this.generatedError=null,this.extraStreamInfo={},this.isPaused=!0,this.isFinished=!1,this.isLocked=!1,this._listeners={data:[],end:[],error:[]},this.previous=null}n.prototype={push:function(e){this.emit("data",e)},end:function(){if(this.isFinished)return!1;this.flush();try{this.emit("end"),this.cleanUp(),this.isFinished=!0}catch(e){this.emit("error",e)}return!0},error:function(e){return!this.isFinished&&(this.isPaused?this.generatedError=e:(this.isFinished=!0,this.emit("error",e),this.previous&&this.previous.error(e),this.cleanUp()),!0)},on:function(e,t){return this._listeners[e].push(t),this},cleanUp:function(){this.streamInfo=this.generatedError=this.extraStreamInfo=null,this._listeners=[]},emit:function(e,t){if(this._listeners[e])for(var r=0;r<this._listeners[e].length;r++)this._listeners[e][r].call(this,t)},pipe:function(e){return e.registerPrevious(this)},registerPrevious:function(e){if(this.isLocked)throw new Error("The stream '"+this+"' has already been used.");this.streamInfo=e.streamInfo,this.mergeStreamInfo(),this.previous=e;var t=this;return e.on("data",function(e){t.processChunk(e)}),e.on("end",function(){t.end()}),e.on("error",function(e){t.error(e)}),this},pause:function(){return!this.isPaused&&!this.isFinished&&(this.isPaused=!0,this.previous&&this.previous.pause(),!0)},resume:function(){if(!this.isPaused||this.isFinished)return!1;var e=this.isPaused=!1;return this.generatedError&&(this.error(this.generatedError),e=!0),this.previous&&this.previous.resume(),!e},flush:function(){},processChunk:function(e){this.push(e)},withStreamInfo:function(e,t){return this.extraStreamInfo[e]=t,this.mergeStreamInfo(),this},mergeStreamInfo:function(){for(var e in this.extraStreamInfo)Object.prototype.hasOwnProperty.call(this.extraStreamInfo,e)&&(this.streamInfo[e]=this.extraStreamInfo[e])},lock:function(){if(this.isLocked)throw new Error("The stream '"+this+"' has already been used.");this.isLocked=!0,this.previous&&this.previous.lock()},toString:function(){var e="Worker "+this.name;return this.previous?this.previous+" -> "+e:e}},t.exports=n},{}],29:[function(e,t,r){"use strict";var h=e("../utils"),i=e("./ConvertWorker"),s=e("./GenericWorker"),u=e("../base64"),n=e("../support"),a=e("../external"),o=null;if(n.nodestream)try{o=e("../nodejs/NodejsStreamOutputAdapter")}catch(e){}function l(e,o){return new a.Promise(function(t,r){var n=[],i=e._internalType,s=e._outputType,a=e._mimeType;e.on("data",function(e,t){n.push(e),o&&o(t)}).on("error",function(e){n=[],r(e)}).on("end",function(){try{var e=function(e,t,r){switch(e){case"blob":return h.newBlob(h.transformTo("arraybuffer",t),r);case"base64":return u.encode(t);default:return h.transformTo(e,t)}}(s,function(e,t){var r,n=0,i=null,s=0;for(r=0;r<t.length;r++)s+=t[r].length;switch(e){case"string":return t.join("");case"array":return Array.prototype.concat.apply([],t);case"uint8array":for(i=new Uint8Array(s),r=0;r<t.length;r++)i.set(t[r],n),n+=t[r].length;return i;case"nodebuffer":return Buffer.concat(t);default:throw new Error("concat : unsupported type '"+e+"'")}}(i,n),a);t(e)}catch(e){r(e)}n=[]}).resume()})}function f(e,t,r){var n=t;switch(t){case"blob":case"arraybuffer":n="uint8array";break;case"base64":n="string"}try{this._internalType=n,this._outputType=t,this._mimeType=r,h.checkSupport(n),this._worker=e.pipe(new i(n)),e.lock()}catch(e){this._worker=new s("error"),this._worker.error(e)}}f.prototype={accumulate:function(e){return l(this,e)},on:function(e,t){var r=this;return"data"===e?this._worker.on(e,function(e){t.call(r,e.data,e.meta)}):this._worker.on(e,function(){h.delay(t,arguments,r)}),this},resume:function(){return h.delay(this._worker.resume,[],this._worker),this},pause:function(){return this._worker.pause(),this},toNodejsStream:function(e){if(h.checkSupport("nodestream"),"nodebuffer"!==this._outputType)throw new Error(this._outputType+" is not supported by this method");return new o(this,{objectMode:"nodebuffer"!==this._outputType},e)}},t.exports=f},{"../base64":1,"../external":6,"../nodejs/NodejsStreamOutputAdapter":13,"../support":30,"../utils":32,"./ConvertWorker":24,"./GenericWorker":28}],30:[function(e,t,r){"use strict";if(r.base64=!0,r.array=!0,r.string=!0,r.arraybuffer="undefined"!=typeof ArrayBuffer&&"undefined"!=typeof Uint8Array,r.nodebuffer="undefined"!=typeof Buffer,r.uint8array="undefined"!=typeof Uint8Array,"undefined"==typeof ArrayBuffer)r.blob=!1;else{var n=new ArrayBuffer(0);try{r.blob=0===new Blob([n],{type:"application/zip"}).size}catch(e){try{var i=new(self.BlobBuilder||self.WebKitBlobBuilder||self.MozBlobBuilder||self.MSBlobBuilder);i.append(n),r.blob=0===i.getBlob("application/zip").size}catch(e){r.blob=!1}}}try{r.nodestream=!!e("readable-stream").Readable}catch(e){r.nodestream=!1}},{"readable-stream":16}],31:[function(e,t,s){"use strict";for(var o=e("./utils"),h=e("./support"),r=e("./nodejsUtils"),n=e("./stream/GenericWorker"),u=new Array(256),i=0;i<256;i++)u[i]=252<=i?6:248<=i?5:240<=i?4:224<=i?3:192<=i?2:1;u[254]=u[254]=1;function a(){n.call(this,"utf-8 decode"),this.leftOver=null}function l(){n.call(this,"utf-8 encode")}s.utf8encode=function(e){return h.nodebuffer?r.newBufferFrom(e,"utf-8"):function(e){var t,r,n,i,s,a=e.length,o=0;for(i=0;i<a;i++)55296==(64512&(r=e.charCodeAt(i)))&&i+1<a&&56320==(64512&(n=e.charCodeAt(i+1)))&&(r=65536+(r-55296<<10)+(n-56320),i++),o+=r<128?1:r<2048?2:r<65536?3:4;for(t=h.uint8array?new Uint8Array(o):new Array(o),i=s=0;s<o;i++)55296==(64512&(r=e.charCodeAt(i)))&&i+1<a&&56320==(64512&(n=e.charCodeAt(i+1)))&&(r=65536+(r-55296<<10)+(n-56320),i++),r<128?t[s++]=r:(r<2048?t[s++]=192|r>>>6:(r<65536?t[s++]=224|r>>>12:(t[s++]=240|r>>>18,t[s++]=128|r>>>12&63),t[s++]=128|r>>>6&63),t[s++]=128|63&r);return t}(e)},s.utf8decode=function(e){return h.nodebuffer?o.transformTo("nodebuffer",e).toString("utf-8"):function(e){var t,r,n,i,s=e.length,a=new Array(2*s);for(t=r=0;t<s;)if((n=e[t++])<128)a[r++]=n;else if(4<(i=u[n]))a[r++]=65533,t+=i-1;else{for(n&=2===i?31:3===i?15:7;1<i&&t<s;)n=n<<6|63&e[t++],i--;1<i?a[r++]=65533:n<65536?a[r++]=n:(n-=65536,a[r++]=55296|n>>10&1023,a[r++]=56320|1023&n)}return a.length!==r&&(a.subarray?a=a.subarray(0,r):a.length=r),o.applyFromCharCode(a)}(e=o.transformTo(h.uint8array?"uint8array":"array",e))},o.inherits(a,n),a.prototype.processChunk=function(e){var t=o.transformTo(h.uint8array?"uint8array":"array",e.data);if(this.leftOver&&this.leftOver.length){if(h.uint8array){var r=t;(t=new Uint8Array(r.length+this.leftOver.length)).set(this.leftOver,0),t.set(r,this.leftOver.length)}else t=this.leftOver.concat(t);this.leftOver=null}var n=function(e,t){var r;for((t=t||e.length)>e.length&&(t=e.length),r=t-1;0<=r&&128==(192&e[r]);)r--;return r<0?t:0===r?t:r+u[e[r]]>t?r:t}(t),i=t;n!==t.length&&(h.uint8array?(i=t.subarray(0,n),this.leftOver=t.subarray(n,t.length)):(i=t.slice(0,n),this.leftOver=t.slice(n,t.length))),this.push({data:s.utf8decode(i),meta:e.meta})},a.prototype.flush=function(){this.leftOver&&this.leftOver.length&&(this.push({data:s.utf8decode(this.leftOver),meta:{}}),this.leftOver=null)},s.Utf8DecodeWorker=a,o.inherits(l,n),l.prototype.processChunk=function(e){this.push({data:s.utf8encode(e.data),meta:e.meta})},s.Utf8EncodeWorker=l},{"./nodejsUtils":14,"./stream/GenericWorker":28,"./support":30,"./utils":32}],32:[function(e,t,a){"use strict";var o=e("./support"),h=e("./base64"),r=e("./nodejsUtils"),u=e("./external");function n(e){return e}function l(e,t){for(var r=0;r<e.length;++r)t[r]=255&e.charCodeAt(r);return t}e("setimmediate"),a.newBlob=function(t,r){a.checkSupport("blob");try{return new Blob([t],{type:r})}catch(e){try{var n=new(self.BlobBuilder||self.WebKitBlobBuilder||self.MozBlobBuilder||self.MSBlobBuilder);return n.append(t),n.getBlob(r)}catch(e){throw new Error("Bug : can't construct the Blob.")}}};var i={stringifyByChunk:function(e,t,r){var n=[],i=0,s=e.length;if(s<=r)return String.fromCharCode.apply(null,e);for(;i<s;)"array"===t||"nodebuffer"===t?n.push(String.fromCharCode.apply(null,e.slice(i,Math.min(i+r,s)))):n.push(String.fromCharCode.apply(null,e.subarray(i,Math.min(i+r,s)))),i+=r;return n.join("")},stringifyByChar:function(e){for(var t="",r=0;r<e.length;r++)t+=String.fromCharCode(e[r]);return t},applyCanBeUsed:{uint8array:function(){try{return o.uint8array&&1===String.fromCharCode.apply(null,new Uint8Array(1)).length}catch(e){return!1}}(),nodebuffer:function(){try{return o.nodebuffer&&1===String.fromCharCode.apply(null,r.allocBuffer(1)).length}catch(e){return!1}}()}};function s(e){var t=65536,r=a.getTypeOf(e),n=!0;if("uint8array"===r?n=i.applyCanBeUsed.uint8array:"nodebuffer"===r&&(n=i.applyCanBeUsed.nodebuffer),n)for(;1<t;)try{return i.stringifyByChunk(e,r,t)}catch(e){t=Math.floor(t/2)}return i.stringifyByChar(e)}function f(e,t){for(var r=0;r<e.length;r++)t[r]=e[r];return t}a.applyFromCharCode=s;var c={};c.string={string:n,array:function(e){return l(e,new Array(e.length))},arraybuffer:function(e){return c.string.uint8array(e).buffer},uint8array:function(e){return l(e,new Uint8Array(e.length))},nodebuffer:function(e){return l(e,r.allocBuffer(e.length))}},c.array={string:s,array:n,arraybuffer:function(e){return new Uint8Array(e).buffer},uint8array:function(e){return new Uint8Array(e)},nodebuffer:function(e){return r.newBufferFrom(e)}},c.arraybuffer={string:function(e){return s(new Uint8Array(e))},array:function(e){return f(new Uint8Array(e),new Array(e.byteLength))},arraybuffer:n,uint8array:function(e){return new Uint8Array(e)},nodebuffer:function(e){return r.newBufferFrom(new Uint8Array(e))}},c.uint8array={string:s,array:function(e){return f(e,new Array(e.length))},arraybuffer:function(e){return e.buffer},uint8array:n,nodebuffer:function(e){return r.newBufferFrom(e)}},c.nodebuffer={string:s,array:function(e){return f(e,new Array(e.length))},arraybuffer:function(e){return c.nodebuffer.uint8array(e).buffer},uint8array:function(e){return f(e,new Uint8Array(e.length))},nodebuffer:n},a.transformTo=function(e,t){if(t=t||"",!e)return t;a.checkSupport(e);var r=a.getTypeOf(t);return c[r][e](t)},a.resolve=function(e){for(var t=e.split("/"),r=[],n=0;n<t.length;n++){var i=t[n];"."===i||""===i&&0!==n&&n!==t.length-1||(".."===i?r.pop():r.push(i))}return r.join("/")},a.getTypeOf=function(e){return"string"==typeof e?"string":"[object Array]"===Object.prototype.toString.call(e)?"array":o.nodebuffer&&r.isBuffer(e)?"nodebuffer":o.uint8array&&e instanceof Uint8Array?"uint8array":o.arraybuffer&&e instanceof ArrayBuffer?"arraybuffer":void 0},a.checkSupport=function(e){if(!o[e.toLowerCase()])throw new Error(e+" is not supported by this platform")},a.MAX_VALUE_16BITS=65535,a.MAX_VALUE_32BITS=-1,a.pretty=function(e){var t,r,n="";for(r=0;r<(e||"").length;r++)n+="\\x"+((t=e.charCodeAt(r))<16?"0":"")+t.toString(16).toUpperCase();return n},a.delay=function(e,t,r){setImmediate(function(){e.apply(r||null,t||[])})},a.inherits=function(e,t){function r(){}r.prototype=t.prototype,e.prototype=new r},a.extend=function(){var e,t,r={};for(e=0;e<arguments.length;e++)for(t in arguments[e])Object.prototype.hasOwnProperty.call(arguments[e],t)&&void 0===r[t]&&(r[t]=arguments[e][t]);return r},a.prepareContent=function(r,e,n,i,s){return u.Promise.resolve(e).then(function(n){return o.blob&&(n instanceof Blob||-1!==["[object File]","[object Blob]"].indexOf(Object.prototype.toString.call(n)))&&"undefined"!=typeof FileReader?new u.Promise(function(t,r){var e=new FileReader;e.onload=function(e){t(e.target.result)},e.onerror=function(e){r(e.target.error)},e.readAsArrayBuffer(n)}):n}).then(function(e){var t=a.getTypeOf(e);return t?("arraybuffer"===t?e=a.transformTo("uint8array",e):"string"===t&&(s?e=h.decode(e):n&&!0!==i&&(e=function(e){return l(e,o.uint8array?new Uint8Array(e.length):new Array(e.length))}(e))),e):u.Promise.reject(new Error("Can't read the data of '"+r+"'. Is it in a supported JavaScript type (String, Blob, ArrayBuffer, etc) ?"))})}},{"./base64":1,"./external":6,"./nodejsUtils":14,"./support":30,setimmediate:54}],33:[function(e,t,r){"use strict";var n=e("./reader/readerFor"),i=e("./utils"),s=e("./signature"),a=e("./zipEntry"),o=e("./support");function h(e){this.files=[],this.loadOptions=e}h.prototype={checkSignature:function(e){if(!this.reader.readAndCheckSignature(e)){this.reader.index-=4;var t=this.reader.readString(4);throw new Error("Corrupted zip or bug: unexpected signature ("+i.pretty(t)+", expected "+i.pretty(e)+")")}},isSignature:function(e,t){var r=this.reader.index;this.reader.setIndex(e);var n=this.reader.readString(4)===t;return this.reader.setIndex(r),n},readBlockEndOfCentral:function(){this.diskNumber=this.reader.readInt(2),this.diskWithCentralDirStart=this.reader.readInt(2),this.centralDirRecordsOnThisDisk=this.reader.readInt(2),this.centralDirRecords=this.reader.readInt(2),this.centralDirSize=this.reader.readInt(4),this.centralDirOffset=this.reader.readInt(4),this.zipCommentLength=this.reader.readInt(2);var e=this.reader.readData(this.zipCommentLength),t=o.uint8array?"uint8array":"array",r=i.transformTo(t,e);this.zipComment=this.loadOptions.decodeFileName(r)},readBlockZip64EndOfCentral:function(){this.zip64EndOfCentralSize=this.reader.readInt(8),this.reader.skip(4),this.diskNumber=this.reader.readInt(4),this.diskWithCentralDirStart=this.reader.readInt(4),this.centralDirRecordsOnThisDisk=this.reader.readInt(8),this.centralDirRecords=this.reader.readInt(8),this.centralDirSize=this.reader.readInt(8),this.centralDirOffset=this.reader.readInt(8),this.zip64ExtensibleData={};for(var e,t,r,n=this.zip64EndOfCentralSize-44;0<n;)e=this.reader.readInt(2),t=this.reader.readInt(4),r=this.reader.readData(t),this.zip64ExtensibleData[e]={id:e,length:t,value:r}},readBlockZip64EndOfCentralLocator:function(){if(this.diskWithZip64CentralDirStart=this.reader.readInt(4),this.relativeOffsetEndOfZip64CentralDir=this.reader.readInt(8),this.disksCount=this.reader.readInt(4),1<this.disksCount)throw new Error("Multi-volumes zip are not supported")},readLocalFiles:function(){var e,t;for(e=0;e<this.files.length;e++)t=this.files[e],this.reader.setIndex(t.localHeaderOffset),this.checkSignature(s.LOCAL_FILE_HEADER),t.readLocalPart(this.reader),t.handleUTF8(),t.processAttributes()},readCentralDir:function(){var e;for(this.reader.setIndex(this.centralDirOffset);this.reader.readAndCheckSignature(s.CENTRAL_FILE_HEADER);)(e=new a({zip64:this.zip64},this.loadOptions)).readCentralPart(this.reader),this.files.push(e);if(this.centralDirRecords!==this.files.length&&0!==this.centralDirRecords&&0===this.files.length)throw new Error("Corrupted zip or bug: expected "+this.centralDirRecords+" records in central dir, got "+this.files.length)},readEndOfCentral:function(){var e=this.reader.lastIndexOfSignature(s.CENTRAL_DIRECTORY_END);if(e<0)throw!this.isSignature(0,s.LOCAL_FILE_HEADER)?new Error("Can't find end of central directory : is this a zip file ? If it is, see https://stuk.github.io/jszip/documentation/howto/read_zip.html"):new Error("Corrupted zip: can't find end of central directory");this.reader.setIndex(e);var t=e;if(this.checkSignature(s.CENTRAL_DIRECTORY_END),this.readBlockEndOfCentral(),this.diskNumber===i.MAX_VALUE_16BITS||this.diskWithCentralDirStart===i.MAX_VALUE_16BITS||this.centralDirRecordsOnThisDisk===i.MAX_VALUE_16BITS||this.centralDirRecords===i.MAX_VALUE_16BITS||this.centralDirSize===i.MAX_VALUE_32BITS||this.centralDirOffset===i.MAX_VALUE_32BITS){if(this.zip64=!0,(e=this.reader.lastIndexOfSignature(s.ZIP64_CENTRAL_DIRECTORY_LOCATOR))<0)throw new Error("Corrupted zip: can't find the ZIP64 end of central directory locator");if(this.reader.setIndex(e),this.checkSignature(s.ZIP64_CENTRAL_DIRECTORY_LOCATOR),this.readBlockZip64EndOfCentralLocator(),!this.isSignature(this.relativeOffsetEndOfZip64CentralDir,s.ZIP64_CENTRAL_DIRECTORY_END)&&(this.relativeOffsetEndOfZip64CentralDir=this.reader.lastIndexOfSignature(s.ZIP64_CENTRAL_DIRECTORY_END),this.relativeOffsetEndOfZip64CentralDir<0))throw new Error("Corrupted zip: can't find the ZIP64 end of central directory");this.reader.setIndex(this.relativeOffsetEndOfZip64CentralDir),this.checkSignature(s.ZIP64_CENTRAL_DIRECTORY_END),this.readBlockZip64EndOfCentral()}var r=this.centralDirOffset+this.centralDirSize;this.zip64&&(r+=20,r+=12+this.zip64EndOfCentralSize);var n=t-r;if(0<n)this.isSignature(t,s.CENTRAL_FILE_HEADER)||(this.reader.zero=n);else if(n<0)throw new Error("Corrupted zip: missing "+Math.abs(n)+" bytes.")},prepareReader:function(e){this.reader=n(e)},load:function(e){this.prepareReader(e),this.readEndOfCentral(),this.readCentralDir(),this.readLocalFiles()}},t.exports=h},{"./reader/readerFor":22,"./signature":23,"./support":30,"./utils":32,"./zipEntry":34}],34:[function(e,t,r){"use strict";var n=e("./reader/readerFor"),s=e("./utils"),i=e("./compressedObject"),a=e("./crc32"),o=e("./utf8"),h=e("./compressions"),u=e("./support");function l(e,t){this.options=e,this.loadOptions=t}l.prototype={isEncrypted:function(){return 1==(1&this.bitFlag)},useUTF8:function(){return 2048==(2048&this.bitFlag)},readLocalPart:function(e){var t,r;if(e.skip(22),this.fileNameLength=e.readInt(2),r=e.readInt(2),this.fileName=e.readData(this.fileNameLength),e.skip(r),-1===this.compressedSize||-1===this.uncompressedSize)throw new Error("Bug or corrupted zip : didn't get enough information from the central directory (compressedSize === -1 || uncompressedSize === -1)");if(null===(t=function(e){for(var t in h)if(Object.prototype.hasOwnProperty.call(h,t)&&h[t].magic===e)return h[t];return null}(this.compressionMethod)))throw new Error("Corrupted zip : compression "+s.pretty(this.compressionMethod)+" unknown (inner file : "+s.transformTo("string",this.fileName)+")");this.decompressed=new i(this.compressedSize,this.uncompressedSize,this.crc32,t,e.readData(this.compressedSize))},readCentralPart:function(e){this.versionMadeBy=e.readInt(2),e.skip(2),this.bitFlag=e.readInt(2),this.compressionMethod=e.readString(2),this.date=e.readDate(),this.crc32=e.readInt(4),this.compressedSize=e.readInt(4),this.uncompressedSize=e.readInt(4);var t=e.readInt(2);if(this.extraFieldsLength=e.readInt(2),this.fileCommentLength=e.readInt(2),this.diskNumberStart=e.readInt(2),this.internalFileAttributes=e.readInt(2),this.externalFileAttributes=e.readInt(4),this.localHeaderOffset=e.readInt(4),this.isEncrypted())throw new Error("Encrypted zip are not supported");e.skip(t),this.readExtraFields(e),this.parseZIP64ExtraField(e),this.fileComment=e.readData(this.fileCommentLength)},processAttributes:function(){this.unixPermissions=null,this.dosPermissions=null;var e=this.versionMadeBy>>8;this.dir=!!(16&this.externalFileAttributes),0==e&&(this.dosPermissions=63&this.externalFileAttributes),3==e&&(this.unixPermissions=this.externalFileAttributes>>16&65535),this.dir||"/"!==this.fileNameStr.slice(-1)||(this.dir=!0)},parseZIP64ExtraField:function(){if(this.extraFields[1]){var e=n(this.extraFields[1].value);this.uncompressedSize===s.MAX_VALUE_32BITS&&(this.uncompressedSize=e.readInt(8)),this.compressedSize===s.MAX_VALUE_32BITS&&(this.compressedSize=e.readInt(8)),this.localHeaderOffset===s.MAX_VALUE_32BITS&&(this.localHeaderOffset=e.readInt(8)),this.diskNumberStart===s.MAX_VALUE_32BITS&&(this.diskNumberStart=e.readInt(4))}},readExtraFields:function(e){var t,r,n,i=e.index+this.extraFieldsLength;for(this.extraFields||(this.extraFields={});e.index+4<i;)t=e.readInt(2),r=e.readInt(2),n=e.readData(r),this.extraFields[t]={id:t,length:r,value:n};e.setIndex(i)},handleUTF8:function(){var e=u.uint8array?"uint8array":"array";if(this.useUTF8())this.fileNameStr=o.utf8decode(this.fileName),this.fileCommentStr=o.utf8decode(this.fileComment);else{var t=this.findExtraFieldUnicodePath();if(null!==t)this.fileNameStr=t;else{var r=s.transformTo(e,this.fileName);this.fileNameStr=this.loadOptions.decodeFileName(r)}var n=this.findExtraFieldUnicodeComment();if(null!==n)this.fileCommentStr=n;else{var i=s.transformTo(e,this.fileComment);this.fileCommentStr=this.loadOptions.decodeFileName(i)}}},findExtraFieldUnicodePath:function(){var e=this.extraFields[28789];if(e){var t=n(e.value);return 1!==t.readInt(1)?null:a(this.fileName)!==t.readInt(4)?null:o.utf8decode(t.readData(e.length-5))}return null},findExtraFieldUnicodeComment:function(){var e=this.extraFields[25461];if(e){var t=n(e.value);return 1!==t.readInt(1)?null:a(this.fileComment)!==t.readInt(4)?null:o.utf8decode(t.readData(e.length-5))}return null}},t.exports=l},{"./compressedObject":2,"./compressions":3,"./crc32":4,"./reader/readerFor":22,"./support":30,"./utf8":31,"./utils":32}],35:[function(e,t,r){"use strict";function n(e,t,r){this.name=e,this.dir=r.dir,this.date=r.date,this.comment=r.comment,this.unixPermissions=r.unixPermissions,this.dosPermissions=r.dosPermissions,this._data=t,this._dataBinary=r.binary,this.options={compression:r.compression,compressionOptions:r.compressionOptions}}var s=e("./stream/StreamHelper"),i=e("./stream/DataWorker"),a=e("./utf8"),o=e("./compressedObject"),h=e("./stream/GenericWorker");n.prototype={internalStream:function(e){var t=null,r="string";try{if(!e)throw new Error("No output type specified.");var n="string"===(r=e.toLowerCase())||"text"===r;"binarystring"!==r&&"text"!==r||(r="string"),t=this._decompressWorker();var i=!this._dataBinary;i&&!n&&(t=t.pipe(new a.Utf8EncodeWorker)),!i&&n&&(t=t.pipe(new a.Utf8DecodeWorker))}catch(e){(t=new h("error")).error(e)}return new s(t,r,"")},async:function(e,t){return this.internalStream(e).accumulate(t)},nodeStream:function(e,t){return this.internalStream(e||"nodebuffer").toNodejsStream(t)},_compressWorker:function(e,t){if(this._data instanceof o&&this._data.compression.magic===e.magic)return this._data.getCompressedWorker();var r=this._decompressWorker();return this._dataBinary||(r=r.pipe(new a.Utf8EncodeWorker)),o.createWorkerFrom(r,e,t)},_decompressWorker:function(){return this._data instanceof o?this._data.getContentWorker():this._data instanceof h?this._data:new i(this._data)}};for(var u=["asText","asBinary","asNodeBuffer","asUint8Array","asArrayBuffer"],l=function(){throw new Error("This method has been removed in JSZip 3.0, please check the upgrade guide.")},f=0;f<u.length;f++)n.prototype[u[f]]=l;t.exports=n},{"./compressedObject":2,"./stream/DataWorker":27,"./stream/GenericWorker":28,"./stream/StreamHelper":29,"./utf8":31}],36:[function(e,l,t){(function(t){"use strict";var r,n,e=t.MutationObserver||t.WebKitMutationObserver;if(e){var i=0,s=new e(u),a=t.document.createTextNode("");s.observe(a,{characterData:!0}),r=function(){a.data=i=++i%2}}else if(t.setImmediate||void 0===t.MessageChannel)r="document"in t&&"onreadystatechange"in t.document.createElement("script")?function(){var e=t.document.createElement("script");e.onreadystatechange=function(){u(),e.onreadystatechange=null,e.parentNode.removeChild(e),e=null},t.document.documentElement.appendChild(e)}:function(){setTimeout(u,0)};else{var o=new t.MessageChannel;o.port1.onmessage=u,r=function(){o.port2.postMessage(0)}}var h=[];function u(){var e,t;n=!0;for(var r=h.length;r;){for(t=h,h=[],e=-1;++e<r;)t[e]();r=h.length}n=!1}l.exports=function(e){1!==h.push(e)||n||r()}}).call(this,"undefined"!=typeof global?global:"undefined"!=typeof self?self:"undefined"!=typeof window?window:{})},{}],37:[function(e,t,r){"use strict";var i=e("immediate");function u(){}var l={},s=["REJECTED"],a=["FULFILLED"],n=["PENDING"];function o(e){if("function"!=typeof e)throw new TypeError("resolver must be a function");this.state=n,this.queue=[],this.outcome=void 0,e!==u&&d(this,e)}function h(e,t,r){this.promise=e,"function"==typeof t&&(this.onFulfilled=t,this.callFulfilled=this.otherCallFulfilled),"function"==typeof r&&(this.onRejected=r,this.callRejected=this.otherCallRejected)}function f(t,r,n){i(function(){var e;try{e=r(n)}catch(e){return l.reject(t,e)}e===t?l.reject(t,new TypeError("Cannot resolve promise with itself")):l.resolve(t,e)})}function c(e){var t=e&&e.then;if(e&&("object"==typeof e||"function"==typeof e)&&"function"==typeof t)return function(){t.apply(e,arguments)}}function d(t,e){var r=!1;function n(e){r||(r=!0,l.reject(t,e))}function i(e){r||(r=!0,l.resolve(t,e))}var s=p(function(){e(i,n)});"error"===s.status&&n(s.value)}function p(e,t){var r={};try{r.value=e(t),r.status="success"}catch(e){r.status="error",r.value=e}return r}(t.exports=o).prototype.finally=function(t){if("function"!=typeof t)return this;var r=this.constructor;return this.then(function(e){return r.resolve(t()).then(function(){return e})},function(e){return r.resolve(t()).then(function(){throw e})})},o.prototype.catch=function(e){return this.then(null,e)},o.prototype.then=function(e,t){if("function"!=typeof e&&this.state===a||"function"!=typeof t&&this.state===s)return this;var r=new this.constructor(u);this.state!==n?f(r,this.state===a?e:t,this.outcome):this.queue.push(new h(r,e,t));return r},h.prototype.callFulfilled=function(e){l.resolve(this.promise,e)},h.prototype.otherCallFulfilled=function(e){f(this.promise,this.onFulfilled,e)},h.prototype.callRejected=function(e){l.reject(this.promise,e)},h.prototype.otherCallRejected=function(e){f(this.promise,this.onRejected,e)},l.resolve=function(e,t){var r=p(c,t);if("error"===r.status)return l.reject(e,r.value);var n=r.value;if(n)d(e,n);else{e.state=a,e.outcome=t;for(var i=-1,s=e.queue.length;++i<s;)e.queue[i].callFulfilled(t)}return e},l.reject=function(e,t){e.state=s,e.outcome=t;for(var r=-1,n=e.queue.length;++r<n;)e.queue[r].callRejected(t);return e},o.resolve=function(e){if(e instanceof this)return e;return l.resolve(new this(u),e)},o.reject=function(e){var t=new this(u);return l.reject(t,e)},o.all=function(e){var r=this;if("[object Array]"!==Object.prototype.toString.call(e))return this.reject(new TypeError("must be an array"));var n=e.length,i=!1;if(!n)return this.resolve([]);var s=new Array(n),a=0,t=-1,o=new this(u);for(;++t<n;)h(e[t],t);return o;function h(e,t){r.resolve(e).then(function(e){s[t]=e,++a!==n||i||(i=!0,l.resolve(o,s))},function(e){i||(i=!0,l.reject(o,e))})}},o.race=function(e){var t=this;if("[object Array]"!==Object.prototype.toString.call(e))return this.reject(new TypeError("must be an array"));var r=e.length,n=!1;if(!r)return this.resolve([]);var i=-1,s=new this(u);for(;++i<r;)a=e[i],t.resolve(a).then(function(e){n||(n=!0,l.resolve(s,e))},function(e){n||(n=!0,l.reject(s,e))});var a;return s}},{immediate:36}],38:[function(e,t,r){"use strict";var n={};(0,e("./lib/utils/common").assign)(n,e("./lib/deflate"),e("./lib/inflate"),e("./lib/zlib/constants")),t.exports=n},{"./lib/deflate":39,"./lib/inflate":40,"./lib/utils/common":41,"./lib/zlib/constants":44}],39:[function(e,t,r){"use strict";var a=e("./zlib/deflate"),o=e("./utils/common"),h=e("./utils/strings"),i=e("./zlib/messages"),s=e("./zlib/zstream"),u=Object.prototype.toString,l=0,f=-1,c=0,d=8;function p(e){if(!(this instanceof p))return new p(e);this.options=o.assign({level:f,method:d,chunkSize:16384,windowBits:15,memLevel:8,strategy:c,to:""},e||{});var t=this.options;t.raw&&0<t.windowBits?t.windowBits=-t.windowBits:t.gzip&&0<t.windowBits&&t.windowBits<16&&(t.windowBits+=16),this.err=0,this.msg="",this.ended=!1,this.chunks=[],this.strm=new s,this.strm.avail_out=0;var r=a.deflateInit2(this.strm,t.level,t.method,t.windowBits,t.memLevel,t.strategy);if(r!==l)throw new Error(i[r]);if(t.header&&a.deflateSetHeader(this.strm,t.header),t.dictionary){var n;if(n="string"==typeof t.dictionary?h.string2buf(t.dictionary):"[object ArrayBuffer]"===u.call(t.dictionary)?new Uint8Array(t.dictionary):t.dictionary,(r=a.deflateSetDictionary(this.strm,n))!==l)throw new Error(i[r]);this._dict_set=!0}}function n(e,t){var r=new p(t);if(r.push(e,!0),r.err)throw r.msg||i[r.err];return r.result}p.prototype.push=function(e,t){var r,n,i=this.strm,s=this.options.chunkSize;if(this.ended)return!1;n=t===~~t?t:!0===t?4:0,"string"==typeof e?i.input=h.string2buf(e):"[object ArrayBuffer]"===u.call(e)?i.input=new Uint8Array(e):i.input=e,i.next_in=0,i.avail_in=i.input.length;do{if(0===i.avail_out&&(i.output=new o.Buf8(s),i.next_out=0,i.avail_out=s),1!==(r=a.deflate(i,n))&&r!==l)return this.onEnd(r),!(this.ended=!0);0!==i.avail_out&&(0!==i.avail_in||4!==n&&2!==n)||("string"===this.options.to?this.onData(h.buf2binstring(o.shrinkBuf(i.output,i.next_out))):this.onData(o.shrinkBuf(i.output,i.next_out)))}while((0<i.avail_in||0===i.avail_out)&&1!==r);return 4===n?(r=a.deflateEnd(this.strm),this.onEnd(r),this.ended=!0,r===l):2!==n||(this.onEnd(l),!(i.avail_out=0))},p.prototype.onData=function(e){this.chunks.push(e)},p.prototype.onEnd=function(e){e===l&&("string"===this.options.to?this.result=this.chunks.join(""):this.result=o.flattenChunks(this.chunks)),this.chunks=[],this.err=e,this.msg=this.strm.msg},r.Deflate=p,r.deflate=n,r.deflateRaw=function(e,t){return(t=t||{}).raw=!0,n(e,t)},r.gzip=function(e,t){return(t=t||{}).gzip=!0,n(e,t)}},{"./utils/common":41,"./utils/strings":42,"./zlib/deflate":46,"./zlib/messages":51,"./zlib/zstream":53}],40:[function(e,t,r){"use strict";var c=e("./zlib/inflate"),d=e("./utils/common"),p=e("./utils/strings"),m=e("./zlib/constants"),n=e("./zlib/messages"),i=e("./zlib/zstream"),s=e("./zlib/gzheader"),_=Object.prototype.toString;function a(e){if(!(this instanceof a))return new a(e);this.options=d.assign({chunkSize:16384,windowBits:0,to:""},e||{});var t=this.options;t.raw&&0<=t.windowBits&&t.windowBits<16&&(t.windowBits=-t.windowBits,0===t.windowBits&&(t.windowBits=-15)),!(0<=t.windowBits&&t.windowBits<16)||e&&e.windowBits||(t.windowBits+=32),15<t.windowBits&&t.windowBits<48&&0==(15&t.windowBits)&&(t.windowBits|=15),this.err=0,this.msg="",this.ended=!1,this.chunks=[],this.strm=new i,this.strm.avail_out=0;var r=c.inflateInit2(this.strm,t.windowBits);if(r!==m.Z_OK)throw new Error(n[r]);this.header=new s,c.inflateGetHeader(this.strm,this.header)}function o(e,t){var r=new a(t);if(r.push(e,!0),r.err)throw r.msg||n[r.err];return r.result}a.prototype.push=function(e,t){var r,n,i,s,a,o,h=this.strm,u=this.options.chunkSize,l=this.options.dictionary,f=!1;if(this.ended)return!1;n=t===~~t?t:!0===t?m.Z_FINISH:m.Z_NO_FLUSH,"string"==typeof e?h.input=p.binstring2buf(e):"[object ArrayBuffer]"===_.call(e)?h.input=new Uint8Array(e):h.input=e,h.next_in=0,h.avail_in=h.input.length;do{if(0===h.avail_out&&(h.output=new d.Buf8(u),h.next_out=0,h.avail_out=u),(r=c.inflate(h,m.Z_NO_FLUSH))===m.Z_NEED_DICT&&l&&(o="string"==typeof l?p.string2buf(l):"[object ArrayBuffer]"===_.call(l)?new Uint8Array(l):l,r=c.inflateSetDictionary(this.strm,o)),r===m.Z_BUF_ERROR&&!0===f&&(r=m.Z_OK,f=!1),r!==m.Z_STREAM_END&&r!==m.Z_OK)return this.onEnd(r),!(this.ended=!0);h.next_out&&(0!==h.avail_out&&r!==m.Z_STREAM_END&&(0!==h.avail_in||n!==m.Z_FINISH&&n!==m.Z_SYNC_FLUSH)||("string"===this.options.to?(i=p.utf8border(h.output,h.next_out),s=h.next_out-i,a=p.buf2string(h.output,i),h.next_out=s,h.avail_out=u-s,s&&d.arraySet(h.output,h.output,i,s,0),this.onData(a)):this.onData(d.shrinkBuf(h.output,h.next_out)))),0===h.avail_in&&0===h.avail_out&&(f=!0)}while((0<h.avail_in||0===h.avail_out)&&r!==m.Z_STREAM_END);return r===m.Z_STREAM_END&&(n=m.Z_FINISH),n===m.Z_FINISH?(r=c.inflateEnd(this.strm),this.onEnd(r),this.ended=!0,r===m.Z_OK):n!==m.Z_SYNC_FLUSH||(this.onEnd(m.Z_OK),!(h.avail_out=0))},a.prototype.onData=function(e){this.chunks.push(e)},a.prototype.onEnd=function(e){e===m.Z_OK&&("string"===this.options.to?this.result=this.chunks.join(""):this.result=d.flattenChunks(this.chunks)),this.chunks=[],this.err=e,this.msg=this.strm.msg},r.Inflate=a,r.inflate=o,r.inflateRaw=function(e,t){return(t=t||{}).raw=!0,o(e,t)},r.ungzip=o},{"./utils/common":41,"./utils/strings":42,"./zlib/constants":44,"./zlib/gzheader":47,"./zlib/inflate":49,"./zlib/messages":51,"./zlib/zstream":53}],41:[function(e,t,r){"use strict";var n="undefined"!=typeof Uint8Array&&"undefined"!=typeof Uint16Array&&"undefined"!=typeof Int32Array;r.assign=function(e){for(var t=Array.prototype.slice.call(arguments,1);t.length;){var r=t.shift();if(r){if("object"!=typeof r)throw new TypeError(r+"must be non-object");for(var n in r)r.hasOwnProperty(n)&&(e[n]=r[n])}}return e},r.shrinkBuf=function(e,t){return e.length===t?e:e.subarray?e.subarray(0,t):(e.length=t,e)};var i={arraySet:function(e,t,r,n,i){if(t.subarray&&e.subarray)e.set(t.subarray(r,r+n),i);else for(var s=0;s<n;s++)e[i+s]=t[r+s]},flattenChunks:function(e){var t,r,n,i,s,a;for(t=n=0,r=e.length;t<r;t++)n+=e[t].length;for(a=new Uint8Array(n),t=i=0,r=e.length;t<r;t++)s=e[t],a.set(s,i),i+=s.length;return a}},s={arraySet:function(e,t,r,n,i){for(var s=0;s<n;s++)e[i+s]=t[r+s]},flattenChunks:function(e){return[].concat.apply([],e)}};r.setTyped=function(e){e?(r.Buf8=Uint8Array,r.Buf16=Uint16Array,r.Buf32=Int32Array,r.assign(r,i)):(r.Buf8=Array,r.Buf16=Array,r.Buf32=Array,r.assign(r,s))},r.setTyped(n)},{}],42:[function(e,t,r){"use strict";var h=e("./common"),i=!0,s=!0;try{String.fromCharCode.apply(null,[0])}catch(e){i=!1}try{String.fromCharCode.apply(null,new Uint8Array(1))}catch(e){s=!1}for(var u=new h.Buf8(256),n=0;n<256;n++)u[n]=252<=n?6:248<=n?5:240<=n?4:224<=n?3:192<=n?2:1;function l(e,t){if(t<65537&&(e.subarray&&s||!e.subarray&&i))return String.fromCharCode.apply(null,h.shrinkBuf(e,t));for(var r="",n=0;n<t;n++)r+=String.fromCharCode(e[n]);return r}u[254]=u[254]=1,r.string2buf=function(e){var t,r,n,i,s,a=e.length,o=0;for(i=0;i<a;i++)55296==(64512&(r=e.charCodeAt(i)))&&i+1<a&&56320==(64512&(n=e.charCodeAt(i+1)))&&(r=65536+(r-55296<<10)+(n-56320),i++),o+=r<128?1:r<2048?2:r<65536?3:4;for(t=new h.Buf8(o),i=s=0;s<o;i++)55296==(64512&(r=e.charCodeAt(i)))&&i+1<a&&56320==(64512&(n=e.charCodeAt(i+1)))&&(r=65536+(r-55296<<10)+(n-56320),i++),r<128?t[s++]=r:(r<2048?t[s++]=192|r>>>6:(r<65536?t[s++]=224|r>>>12:(t[s++]=240|r>>>18,t[s++]=128|r>>>12&63),t[s++]=128|r>>>6&63),t[s++]=128|63&r);return t},r.buf2binstring=function(e){return l(e,e.length)},r.binstring2buf=function(e){for(var t=new h.Buf8(e.length),r=0,n=t.length;r<n;r++)t[r]=e.charCodeAt(r);return t},r.buf2string=function(e,t){var r,n,i,s,a=t||e.length,o=new Array(2*a);for(r=n=0;r<a;)if((i=e[r++])<128)o[n++]=i;else if(4<(s=u[i]))o[n++]=65533,r+=s-1;else{for(i&=2===s?31:3===s?15:7;1<s&&r<a;)i=i<<6|63&e[r++],s--;1<s?o[n++]=65533:i<65536?o[n++]=i:(i-=65536,o[n++]=55296|i>>10&1023,o[n++]=56320|1023&i)}return l(o,n)},r.utf8border=function(e,t){var r;for((t=t||e.length)>e.length&&(t=e.length),r=t-1;0<=r&&128==(192&e[r]);)r--;return r<0?t:0===r?t:r+u[e[r]]>t?r:t}},{"./common":41}],43:[function(e,t,r){"use strict";t.exports=function(e,t,r,n){for(var i=65535&e|0,s=e>>>16&65535|0,a=0;0!==r;){for(r-=a=2e3<r?2e3:r;s=s+(i=i+t[n++]|0)|0,--a;);i%=65521,s%=65521}return i|s<<16|0}},{}],44:[function(e,t,r){"use strict";t.exports={Z_NO_FLUSH:0,Z_PARTIAL_FLUSH:1,Z_SYNC_FLUSH:2,Z_FULL_FLUSH:3,Z_FINISH:4,Z_BLOCK:5,Z_TREES:6,Z_OK:0,Z_STREAM_END:1,Z_NEED_DICT:2,Z_ERRNO:-1,Z_STREAM_ERROR:-2,Z_DATA_ERROR:-3,Z_BUF_ERROR:-5,Z_NO_COMPRESSION:0,Z_BEST_SPEED:1,Z_BEST_COMPRESSION:9,Z_DEFAULT_COMPRESSION:-1,Z_FILTERED:1,Z_HUFFMAN_ONLY:2,Z_RLE:3,Z_FIXED:4,Z_DEFAULT_STRATEGY:0,Z_BINARY:0,Z_TEXT:1,Z_UNKNOWN:2,Z_DEFLATED:8}},{}],45:[function(e,t,r){"use strict";var o=function(){for(var e,t=[],r=0;r<256;r++){e=r;for(var n=0;n<8;n++)e=1&e?3988292384^e>>>1:e>>>1;t[r]=e}return t}();t.exports=function(e,t,r,n){var i=o,s=n+r;e^=-1;for(var a=n;a<s;a++)e=e>>>8^i[255&(e^t[a])];return-1^e}},{}],46:[function(e,t,r){"use strict";var h,c=e("../utils/common"),u=e("./trees"),d=e("./adler32"),p=e("./crc32"),n=e("./messages"),l=0,f=4,m=0,_=-2,g=-1,b=4,i=2,v=8,y=9,s=286,a=30,o=19,w=2*s+1,k=15,x=3,S=258,z=S+x+1,C=42,E=113,A=1,I=2,O=3,B=4;function R(e,t){return e.msg=n[t],t}function T(e){return(e<<1)-(4<e?9:0)}function D(e){for(var t=e.length;0<=--t;)e[t]=0}function F(e){var t=e.state,r=t.pending;r>e.avail_out&&(r=e.avail_out),0!==r&&(c.arraySet(e.output,t.pending_buf,t.pending_out,r,e.next_out),e.next_out+=r,t.pending_out+=r,e.total_out+=r,e.avail_out-=r,t.pending-=r,0===t.pending&&(t.pending_out=0))}function N(e,t){u._tr_flush_block(e,0<=e.block_start?e.block_start:-1,e.strstart-e.block_start,t),e.block_start=e.strstart,F(e.strm)}function U(e,t){e.pending_buf[e.pending++]=t}function P(e,t){e.pending_buf[e.pending++]=t>>>8&255,e.pending_buf[e.pending++]=255&t}function L(e,t){var r,n,i=e.max_chain_length,s=e.strstart,a=e.prev_length,o=e.nice_match,h=e.strstart>e.w_size-z?e.strstart-(e.w_size-z):0,u=e.window,l=e.w_mask,f=e.prev,c=e.strstart+S,d=u[s+a-1],p=u[s+a];e.prev_length>=e.good_match&&(i>>=2),o>e.lookahead&&(o=e.lookahead);do{if(u[(r=t)+a]===p&&u[r+a-1]===d&&u[r]===u[s]&&u[++r]===u[s+1]){s+=2,r++;do{}while(u[++s]===u[++r]&&u[++s]===u[++r]&&u[++s]===u[++r]&&u[++s]===u[++r]&&u[++s]===u[++r]&&u[++s]===u[++r]&&u[++s]===u[++r]&&u[++s]===u[++r]&&s<c);if(n=S-(c-s),s=c-S,a<n){if(e.match_start=t,o<=(a=n))break;d=u[s+a-1],p=u[s+a]}}}while((t=f[t&l])>h&&0!=--i);return a<=e.lookahead?a:e.lookahead}function j(e){var t,r,n,i,s,a,o,h,u,l,f=e.w_size;do{if(i=e.window_size-e.lookahead-e.strstart,e.strstart>=f+(f-z)){for(c.arraySet(e.window,e.window,f,f,0),e.match_start-=f,e.strstart-=f,e.block_start-=f,t=r=e.hash_size;n=e.head[--t],e.head[t]=f<=n?n-f:0,--r;);for(t=r=f;n=e.prev[--t],e.prev[t]=f<=n?n-f:0,--r;);i+=f}if(0===e.strm.avail_in)break;if(a=e.strm,o=e.window,h=e.strstart+e.lookahead,u=i,l=void 0,l=a.avail_in,u<l&&(l=u),r=0===l?0:(a.avail_in-=l,c.arraySet(o,a.input,a.next_in,l,h),1===a.state.wrap?a.adler=d(a.adler,o,l,h):2===a.state.wrap&&(a.adler=p(a.adler,o,l,h)),a.next_in+=l,a.total_in+=l,l),e.lookahead+=r,e.lookahead+e.insert>=x)for(s=e.strstart-e.insert,e.ins_h=e.window[s],e.ins_h=(e.ins_h<<e.hash_shift^e.window[s+1])&e.hash_mask;e.insert&&(e.ins_h=(e.ins_h<<e.hash_shift^e.window[s+x-1])&e.hash_mask,e.prev[s&e.w_mask]=e.head[e.ins_h],e.head[e.ins_h]=s,s++,e.insert--,!(e.lookahead+e.insert<x)););}while(e.lookahead<z&&0!==e.strm.avail_in)}function Z(e,t){for(var r,n;;){if(e.lookahead<z){if(j(e),e.lookahead<z&&t===l)return A;if(0===e.lookahead)break}if(r=0,e.lookahead>=x&&(e.ins_h=(e.ins_h<<e.hash_shift^e.window[e.strstart+x-1])&e.hash_mask,r=e.prev[e.strstart&e.w_mask]=e.head[e.ins_h],e.head[e.ins_h]=e.strstart),0!==r&&e.strstart-r<=e.w_size-z&&(e.match_length=L(e,r)),e.match_length>=x)if(n=u._tr_tally(e,e.strstart-e.match_start,e.match_length-x),e.lookahead-=e.match_length,e.match_length<=e.max_lazy_match&&e.lookahead>=x){for(e.match_length--;e.strstart++,e.ins_h=(e.ins_h<<e.hash_shift^e.window[e.strstart+x-1])&e.hash_mask,r=e.prev[e.strstart&e.w_mask]=e.head[e.ins_h],e.head[e.ins_h]=e.strstart,0!=--e.match_length;);e.strstart++}else e.strstart+=e.match_length,e.match_length=0,e.ins_h=e.window[e.strstart],e.ins_h=(e.ins_h<<e.hash_shift^e.window[e.strstart+1])&e.hash_mask;else n=u._tr_tally(e,0,e.window[e.strstart]),e.lookahead--,e.strstart++;if(n&&(N(e,!1),0===e.strm.avail_out))return A}return e.insert=e.strstart<x-1?e.strstart:x-1,t===f?(N(e,!0),0===e.strm.avail_out?O:B):e.last_lit&&(N(e,!1),0===e.strm.avail_out)?A:I}function W(e,t){for(var r,n,i;;){if(e.lookahead<z){if(j(e),e.lookahead<z&&t===l)return A;if(0===e.lookahead)break}if(r=0,e.lookahead>=x&&(e.ins_h=(e.ins_h<<e.hash_shift^e.window[e.strstart+x-1])&e.hash_mask,r=e.prev[e.strstart&e.w_mask]=e.head[e.ins_h],e.head[e.ins_h]=e.strstart),e.prev_length=e.match_length,e.prev_match=e.match_start,e.match_length=x-1,0!==r&&e.prev_length<e.max_lazy_match&&e.strstart-r<=e.w_size-z&&(e.match_length=L(e,r),e.match_length<=5&&(1===e.strategy||e.match_length===x&&4096<e.strstart-e.match_start)&&(e.match_length=x-1)),e.prev_length>=x&&e.match_length<=e.prev_length){for(i=e.strstart+e.lookahead-x,n=u._tr_tally(e,e.strstart-1-e.prev_match,e.prev_length-x),e.lookahead-=e.prev_length-1,e.prev_length-=2;++e.strstart<=i&&(e.ins_h=(e.ins_h<<e.hash_shift^e.window[e.strstart+x-1])&e.hash_mask,r=e.prev[e.strstart&e.w_mask]=e.head[e.ins_h],e.head[e.ins_h]=e.strstart),0!=--e.prev_length;);if(e.match_available=0,e.match_length=x-1,e.strstart++,n&&(N(e,!1),0===e.strm.avail_out))return A}else if(e.match_available){if((n=u._tr_tally(e,0,e.window[e.strstart-1]))&&N(e,!1),e.strstart++,e.lookahead--,0===e.strm.avail_out)return A}else e.match_available=1,e.strstart++,e.lookahead--}return e.match_available&&(n=u._tr_tally(e,0,e.window[e.strstart-1]),e.match_available=0),e.insert=e.strstart<x-1?e.strstart:x-1,t===f?(N(e,!0),0===e.strm.avail_out?O:B):e.last_lit&&(N(e,!1),0===e.strm.avail_out)?A:I}function M(e,t,r,n,i){this.good_length=e,this.max_lazy=t,this.nice_length=r,this.max_chain=n,this.func=i}function H(){this.strm=null,this.status=0,this.pending_buf=null,this.pending_buf_size=0,this.pending_out=0,this.pending=0,this.wrap=0,this.gzhead=null,this.gzindex=0,this.method=v,this.last_flush=-1,this.w_size=0,this.w_bits=0,this.w_mask=0,this.window=null,this.window_size=0,this.prev=null,this.head=null,this.ins_h=0,this.hash_size=0,this.hash_bits=0,this.hash_mask=0,this.hash_shift=0,this.block_start=0,this.match_length=0,this.prev_match=0,this.match_available=0,this.strstart=0,this.match_start=0,this.lookahead=0,this.prev_length=0,this.max_chain_length=0,this.max_lazy_match=0,this.level=0,this.strategy=0,this.good_match=0,this.nice_match=0,this.dyn_ltree=new c.Buf16(2*w),this.dyn_dtree=new c.Buf16(2*(2*a+1)),this.bl_tree=new c.Buf16(2*(2*o+1)),D(this.dyn_ltree),D(this.dyn_dtree),D(this.bl_tree),this.l_desc=null,this.d_desc=null,this.bl_desc=null,this.bl_count=new c.Buf16(k+1),this.heap=new c.Buf16(2*s+1),D(this.heap),this.heap_len=0,this.heap_max=0,this.depth=new c.Buf16(2*s+1),D(this.depth),this.l_buf=0,this.lit_bufsize=0,this.last_lit=0,this.d_buf=0,this.opt_len=0,this.static_len=0,this.matches=0,this.insert=0,this.bi_buf=0,this.bi_valid=0}function G(e){var t;return e&&e.state?(e.total_in=e.total_out=0,e.data_type=i,(t=e.state).pending=0,t.pending_out=0,t.wrap<0&&(t.wrap=-t.wrap),t.status=t.wrap?C:E,e.adler=2===t.wrap?0:1,t.last_flush=l,u._tr_init(t),m):R(e,_)}function K(e){var t=G(e);return t===m&&function(e){e.window_size=2*e.w_size,D(e.head),e.max_lazy_match=h[e.level].max_lazy,e.good_match=h[e.level].good_length,e.nice_match=h[e.level].nice_length,e.max_chain_length=h[e.level].max_chain,e.strstart=0,e.block_start=0,e.lookahead=0,e.insert=0,e.match_length=e.prev_length=x-1,e.match_available=0,e.ins_h=0}(e.state),t}function Y(e,t,r,n,i,s){if(!e)return _;var a=1;if(t===g&&(t=6),n<0?(a=0,n=-n):15<n&&(a=2,n-=16),i<1||y<i||r!==v||n<8||15<n||t<0||9<t||s<0||b<s)return R(e,_);8===n&&(n=9);var o=new H;return(e.state=o).strm=e,o.wrap=a,o.gzhead=null,o.w_bits=n,o.w_size=1<<o.w_bits,o.w_mask=o.w_size-1,o.hash_bits=i+7,o.hash_size=1<<o.hash_bits,o.hash_mask=o.hash_size-1,o.hash_shift=~~((o.hash_bits+x-1)/x),o.window=new c.Buf8(2*o.w_size),o.head=new c.Buf16(o.hash_size),o.prev=new c.Buf16(o.w_size),o.lit_bufsize=1<<i+6,o.pending_buf_size=4*o.lit_bufsize,o.pending_buf=new c.Buf8(o.pending_buf_size),o.d_buf=1*o.lit_bufsize,o.l_buf=3*o.lit_bufsize,o.level=t,o.strategy=s,o.method=r,K(e)}h=[new M(0,0,0,0,function(e,t){var r=65535;for(r>e.pending_buf_size-5&&(r=e.pending_buf_size-5);;){if(e.lookahead<=1){if(j(e),0===e.lookahead&&t===l)return A;if(0===e.lookahead)break}e.strstart+=e.lookahead,e.lookahead=0;var n=e.block_start+r;if((0===e.strstart||e.strstart>=n)&&(e.lookahead=e.strstart-n,e.strstart=n,N(e,!1),0===e.strm.avail_out))return A;if(e.strstart-e.block_start>=e.w_size-z&&(N(e,!1),0===e.strm.avail_out))return A}return e.insert=0,t===f?(N(e,!0),0===e.strm.avail_out?O:B):(e.strstart>e.block_start&&(N(e,!1),e.strm.avail_out),A)}),new M(4,4,8,4,Z),new M(4,5,16,8,Z),new M(4,6,32,32,Z),new M(4,4,16,16,W),new M(8,16,32,32,W),new M(8,16,128,128,W),new M(8,32,128,256,W),new M(32,128,258,1024,W),new M(32,258,258,4096,W)],r.deflateInit=function(e,t){return Y(e,t,v,15,8,0)},r.deflateInit2=Y,r.deflateReset=K,r.deflateResetKeep=G,r.deflateSetHeader=function(e,t){return e&&e.state?2!==e.state.wrap?_:(e.state.gzhead=t,m):_},r.deflate=function(e,t){var r,n,i,s;if(!e||!e.state||5<t||t<0)return e?R(e,_):_;if(n=e.state,!e.output||!e.input&&0!==e.avail_in||666===n.status&&t!==f)return R(e,0===e.avail_out?-5:_);if(n.strm=e,r=n.last_flush,n.last_flush=t,n.status===C)if(2===n.wrap)e.adler=0,U(n,31),U(n,139),U(n,8),n.gzhead?(U(n,(n.gzhead.text?1:0)+(n.gzhead.hcrc?2:0)+(n.gzhead.extra?4:0)+(n.gzhead.name?8:0)+(n.gzhead.comment?16:0)),U(n,255&n.gzhead.time),U(n,n.gzhead.time>>8&255),U(n,n.gzhead.time>>16&255),U(n,n.gzhead.time>>24&255),U(n,9===n.level?2:2<=n.strategy||n.level<2?4:0),U(n,255&n.gzhead.os),n.gzhead.extra&&n.gzhead.extra.length&&(U(n,255&n.gzhead.extra.length),U(n,n.gzhead.extra.length>>8&255)),n.gzhead.hcrc&&(e.adler=p(e.adler,n.pending_buf,n.pending,0)),n.gzindex=0,n.status=69):(U(n,0),U(n,0),U(n,0),U(n,0),U(n,0),U(n,9===n.level?2:2<=n.strategy||n.level<2?4:0),U(n,3),n.status=E);else{var a=v+(n.w_bits-8<<4)<<8;a|=(2<=n.strategy||n.level<2?0:n.level<6?1:6===n.level?2:3)<<6,0!==n.strstart&&(a|=32),a+=31-a%31,n.status=E,P(n,a),0!==n.strstart&&(P(n,e.adler>>>16),P(n,65535&e.adler)),e.adler=1}if(69===n.status)if(n.gzhead.extra){for(i=n.pending;n.gzindex<(65535&n.gzhead.extra.length)&&(n.pending!==n.pending_buf_size||(n.gzhead.hcrc&&n.pending>i&&(e.adler=p(e.adler,n.pending_buf,n.pending-i,i)),F(e),i=n.pending,n.pending!==n.pending_buf_size));)U(n,255&n.gzhead.extra[n.gzindex]),n.gzindex++;n.gzhead.hcrc&&n.pending>i&&(e.adler=p(e.adler,n.pending_buf,n.pending-i,i)),n.gzindex===n.gzhead.extra.length&&(n.gzindex=0,n.status=73)}else n.status=73;if(73===n.status)if(n.gzhead.name){i=n.pending;do{if(n.pending===n.pending_buf_size&&(n.gzhead.hcrc&&n.pending>i&&(e.adler=p(e.adler,n.pending_buf,n.pending-i,i)),F(e),i=n.pending,n.pending===n.pending_buf_size)){s=1;break}s=n.gzindex<n.gzhead.name.length?255&n.gzhead.name.charCodeAt(n.gzindex++):0,U(n,s)}while(0!==s);n.gzhead.hcrc&&n.pending>i&&(e.adler=p(e.adler,n.pending_buf,n.pending-i,i)),0===s&&(n.gzindex=0,n.status=91)}else n.status=91;if(91===n.status)if(n.gzhead.comment){i=n.pending;do{if(n.pending===n.pending_buf_size&&(n.gzhead.hcrc&&n.pending>i&&(e.adler=p(e.adler,n.pending_buf,n.pending-i,i)),F(e),i=n.pending,n.pending===n.pending_buf_size)){s=1;break}s=n.gzindex<n.gzhead.comment.length?255&n.gzhead.comment.charCodeAt(n.gzindex++):0,U(n,s)}while(0!==s);n.gzhead.hcrc&&n.pending>i&&(e.adler=p(e.adler,n.pending_buf,n.pending-i,i)),0===s&&(n.status=103)}else n.status=103;if(103===n.status&&(n.gzhead.hcrc?(n.pending+2>n.pending_buf_size&&F(e),n.pending+2<=n.pending_buf_size&&(U(n,255&e.adler),U(n,e.adler>>8&255),e.adler=0,n.status=E)):n.status=E),0!==n.pending){if(F(e),0===e.avail_out)return n.last_flush=-1,m}else if(0===e.avail_in&&T(t)<=T(r)&&t!==f)return R(e,-5);if(666===n.status&&0!==e.avail_in)return R(e,-5);if(0!==e.avail_in||0!==n.lookahead||t!==l&&666!==n.status){var o=2===n.strategy?function(e,t){for(var r;;){if(0===e.lookahead&&(j(e),0===e.lookahead)){if(t===l)return A;break}if(e.match_length=0,r=u._tr_tally(e,0,e.window[e.strstart]),e.lookahead--,e.strstart++,r&&(N(e,!1),0===e.strm.avail_out))return A}return e.insert=0,t===f?(N(e,!0),0===e.strm.avail_out?O:B):e.last_lit&&(N(e,!1),0===e.strm.avail_out)?A:I}(n,t):3===n.strategy?function(e,t){for(var r,n,i,s,a=e.window;;){if(e.lookahead<=S){if(j(e),e.lookahead<=S&&t===l)return A;if(0===e.lookahead)break}if(e.match_length=0,e.lookahead>=x&&0<e.strstart&&(n=a[i=e.strstart-1])===a[++i]&&n===a[++i]&&n===a[++i]){s=e.strstart+S;do{}while(n===a[++i]&&n===a[++i]&&n===a[++i]&&n===a[++i]&&n===a[++i]&&n===a[++i]&&n===a[++i]&&n===a[++i]&&i<s);e.match_length=S-(s-i),e.match_length>e.lookahead&&(e.match_length=e.lookahead)}if(e.match_length>=x?(r=u._tr_tally(e,1,e.match_length-x),e.lookahead-=e.match_length,e.strstart+=e.match_length,e.match_length=0):(r=u._tr_tally(e,0,e.window[e.strstart]),e.lookahead--,e.strstart++),r&&(N(e,!1),0===e.strm.avail_out))return A}return e.insert=0,t===f?(N(e,!0),0===e.strm.avail_out?O:B):e.last_lit&&(N(e,!1),0===e.strm.avail_out)?A:I}(n,t):h[n.level].func(n,t);if(o!==O&&o!==B||(n.status=666),o===A||o===O)return 0===e.avail_out&&(n.last_flush=-1),m;if(o===I&&(1===t?u._tr_align(n):5!==t&&(u._tr_stored_block(n,0,0,!1),3===t&&(D(n.head),0===n.lookahead&&(n.strstart=0,n.block_start=0,n.insert=0))),F(e),0===e.avail_out))return n.last_flush=-1,m}return t!==f?m:n.wrap<=0?1:(2===n.wrap?(U(n,255&e.adler),U(n,e.adler>>8&255),U(n,e.adler>>16&255),U(n,e.adler>>24&255),U(n,255&e.total_in),U(n,e.total_in>>8&255),U(n,e.total_in>>16&255),U(n,e.total_in>>24&255)):(P(n,e.adler>>>16),P(n,65535&e.adler)),F(e),0<n.wrap&&(n.wrap=-n.wrap),0!==n.pending?m:1)},r.deflateEnd=function(e){var t;return e&&e.state?(t=e.state.status)!==C&&69!==t&&73!==t&&91!==t&&103!==t&&t!==E&&666!==t?R(e,_):(e.state=null,t===E?R(e,-3):m):_},r.deflateSetDictionary=function(e,t){var r,n,i,s,a,o,h,u,l=t.length;if(!e||!e.state)return _;if(2===(s=(r=e.state).wrap)||1===s&&r.status!==C||r.lookahead)return _;for(1===s&&(e.adler=d(e.adler,t,l,0)),r.wrap=0,l>=r.w_size&&(0===s&&(D(r.head),r.strstart=0,r.block_start=0,r.insert=0),u=new c.Buf8(r.w_size),c.arraySet(u,t,l-r.w_size,r.w_size,0),t=u,l=r.w_size),a=e.avail_in,o=e.next_in,h=e.input,e.avail_in=l,e.next_in=0,e.input=t,j(r);r.lookahead>=x;){for(n=r.strstart,i=r.lookahead-(x-1);r.ins_h=(r.ins_h<<r.hash_shift^r.window[n+x-1])&r.hash_mask,r.prev[n&r.w_mask]=r.head[r.ins_h],r.head[r.ins_h]=n,n++,--i;);r.strstart=n,r.lookahead=x-1,j(r)}return r.strstart+=r.lookahead,r.block_start=r.strstart,r.insert=r.lookahead,r.lookahead=0,r.match_length=r.prev_length=x-1,r.match_available=0,e.next_in=o,e.input=h,e.avail_in=a,r.wrap=s,m},r.deflateInfo="pako deflate (from Nodeca project)"},{"../utils/common":41,"./adler32":43,"./crc32":45,"./messages":51,"./trees":52}],47:[function(e,t,r){"use strict";t.exports=function(){this.text=0,this.time=0,this.xflags=0,this.os=0,this.extra=null,this.extra_len=0,this.name="",this.comment="",this.hcrc=0,this.done=!1}},{}],48:[function(e,t,r){"use strict";t.exports=function(e,t){var r,n,i,s,a,o,h,u,l,f,c,d,p,m,_,g,b,v,y,w,k,x,S,z,C;r=e.state,n=e.next_in,z=e.input,i=n+(e.avail_in-5),s=e.next_out,C=e.output,a=s-(t-e.avail_out),o=s+(e.avail_out-257),h=r.dmax,u=r.wsize,l=r.whave,f=r.wnext,c=r.window,d=r.hold,p=r.bits,m=r.lencode,_=r.distcode,g=(1<<r.lenbits)-1,b=(1<<r.distbits)-1;e:do{p<15&&(d+=z[n++]<<p,p+=8,d+=z[n++]<<p,p+=8),v=m[d&g];t:for(;;){if(d>>>=y=v>>>24,p-=y,0===(y=v>>>16&255))C[s++]=65535&v;else{if(!(16&y)){if(0==(64&y)){v=m[(65535&v)+(d&(1<<y)-1)];continue t}if(32&y){r.mode=12;break e}e.msg="invalid literal/length code",r.mode=30;break e}w=65535&v,(y&=15)&&(p<y&&(d+=z[n++]<<p,p+=8),w+=d&(1<<y)-1,d>>>=y,p-=y),p<15&&(d+=z[n++]<<p,p+=8,d+=z[n++]<<p,p+=8),v=_[d&b];r:for(;;){if(d>>>=y=v>>>24,p-=y,!(16&(y=v>>>16&255))){if(0==(64&y)){v=_[(65535&v)+(d&(1<<y)-1)];continue r}e.msg="invalid distance code",r.mode=30;break e}if(k=65535&v,p<(y&=15)&&(d+=z[n++]<<p,(p+=8)<y&&(d+=z[n++]<<p,p+=8)),h<(k+=d&(1<<y)-1)){e.msg="invalid distance too far back",r.mode=30;break e}if(d>>>=y,p-=y,(y=s-a)<k){if(l<(y=k-y)&&r.sane){e.msg="invalid distance too far back",r.mode=30;break e}if(S=c,(x=0)===f){if(x+=u-y,y<w){for(w-=y;C[s++]=c[x++],--y;);x=s-k,S=C}}else if(f<y){if(x+=u+f-y,(y-=f)<w){for(w-=y;C[s++]=c[x++],--y;);if(x=0,f<w){for(w-=y=f;C[s++]=c[x++],--y;);x=s-k,S=C}}}else if(x+=f-y,y<w){for(w-=y;C[s++]=c[x++],--y;);x=s-k,S=C}for(;2<w;)C[s++]=S[x++],C[s++]=S[x++],C[s++]=S[x++],w-=3;w&&(C[s++]=S[x++],1<w&&(C[s++]=S[x++]))}else{for(x=s-k;C[s++]=C[x++],C[s++]=C[x++],C[s++]=C[x++],2<(w-=3););w&&(C[s++]=C[x++],1<w&&(C[s++]=C[x++]))}break}}break}}while(n<i&&s<o);n-=w=p>>3,d&=(1<<(p-=w<<3))-1,e.next_in=n,e.next_out=s,e.avail_in=n<i?i-n+5:5-(n-i),e.avail_out=s<o?o-s+257:257-(s-o),r.hold=d,r.bits=p}},{}],49:[function(e,t,r){"use strict";var I=e("../utils/common"),O=e("./adler32"),B=e("./crc32"),R=e("./inffast"),T=e("./inftrees"),D=1,F=2,N=0,U=-2,P=1,n=852,i=592;function L(e){return(e>>>24&255)+(e>>>8&65280)+((65280&e)<<8)+((255&e)<<24)}function s(){this.mode=0,this.last=!1,this.wrap=0,this.havedict=!1,this.flags=0,this.dmax=0,this.check=0,this.total=0,this.head=null,this.wbits=0,this.wsize=0,this.whave=0,this.wnext=0,this.window=null,this.hold=0,this.bits=0,this.length=0,this.offset=0,this.extra=0,this.lencode=null,this.distcode=null,this.lenbits=0,this.distbits=0,this.ncode=0,this.nlen=0,this.ndist=0,this.have=0,this.next=null,this.lens=new I.Buf16(320),this.work=new I.Buf16(288),this.lendyn=null,this.distdyn=null,this.sane=0,this.back=0,this.was=0}function a(e){var t;return e&&e.state?(t=e.state,e.total_in=e.total_out=t.total=0,e.msg="",t.wrap&&(e.adler=1&t.wrap),t.mode=P,t.last=0,t.havedict=0,t.dmax=32768,t.head=null,t.hold=0,t.bits=0,t.lencode=t.lendyn=new I.Buf32(n),t.distcode=t.distdyn=new I.Buf32(i),t.sane=1,t.back=-1,N):U}function o(e){var t;return e&&e.state?((t=e.state).wsize=0,t.whave=0,t.wnext=0,a(e)):U}function h(e,t){var r,n;return e&&e.state?(n=e.state,t<0?(r=0,t=-t):(r=1+(t>>4),t<48&&(t&=15)),t&&(t<8||15<t)?U:(null!==n.window&&n.wbits!==t&&(n.window=null),n.wrap=r,n.wbits=t,o(e))):U}function u(e,t){var r,n;return e?(n=new s,(e.state=n).window=null,(r=h(e,t))!==N&&(e.state=null),r):U}var l,f,c=!0;function j(e){if(c){var t;for(l=new I.Buf32(512),f=new I.Buf32(32),t=0;t<144;)e.lens[t++]=8;for(;t<256;)e.lens[t++]=9;for(;t<280;)e.lens[t++]=7;for(;t<288;)e.lens[t++]=8;for(T(D,e.lens,0,288,l,0,e.work,{bits:9}),t=0;t<32;)e.lens[t++]=5;T(F,e.lens,0,32,f,0,e.work,{bits:5}),c=!1}e.lencode=l,e.lenbits=9,e.distcode=f,e.distbits=5}function Z(e,t,r,n){var i,s=e.state;return null===s.window&&(s.wsize=1<<s.wbits,s.wnext=0,s.whave=0,s.window=new I.Buf8(s.wsize)),n>=s.wsize?(I.arraySet(s.window,t,r-s.wsize,s.wsize,0),s.wnext=0,s.whave=s.wsize):(n<(i=s.wsize-s.wnext)&&(i=n),I.arraySet(s.window,t,r-n,i,s.wnext),(n-=i)?(I.arraySet(s.window,t,r-n,n,0),s.wnext=n,s.whave=s.wsize):(s.wnext+=i,s.wnext===s.wsize&&(s.wnext=0),s.whave<s.wsize&&(s.whave+=i))),0}r.inflateReset=o,r.inflateReset2=h,r.inflateResetKeep=a,r.inflateInit=function(e){return u(e,15)},r.inflateInit2=u,r.inflate=function(e,t){var r,n,i,s,a,o,h,u,l,f,c,d,p,m,_,g,b,v,y,w,k,x,S,z,C=0,E=new I.Buf8(4),A=[16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15];if(!e||!e.state||!e.output||!e.input&&0!==e.avail_in)return U;12===(r=e.state).mode&&(r.mode=13),a=e.next_out,i=e.output,h=e.avail_out,s=e.next_in,n=e.input,o=e.avail_in,u=r.hold,l=r.bits,f=o,c=h,x=N;e:for(;;)switch(r.mode){case P:if(0===r.wrap){r.mode=13;break}for(;l<16;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(2&r.wrap&&35615===u){E[r.check=0]=255&u,E[1]=u>>>8&255,r.check=B(r.check,E,2,0),l=u=0,r.mode=2;break}if(r.flags=0,r.head&&(r.head.done=!1),!(1&r.wrap)||(((255&u)<<8)+(u>>8))%31){e.msg="incorrect header check",r.mode=30;break}if(8!=(15&u)){e.msg="unknown compression method",r.mode=30;break}if(l-=4,k=8+(15&(u>>>=4)),0===r.wbits)r.wbits=k;else if(k>r.wbits){e.msg="invalid window size",r.mode=30;break}r.dmax=1<<k,e.adler=r.check=1,r.mode=512&u?10:12,l=u=0;break;case 2:for(;l<16;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(r.flags=u,8!=(255&r.flags)){e.msg="unknown compression method",r.mode=30;break}if(57344&r.flags){e.msg="unknown header flags set",r.mode=30;break}r.head&&(r.head.text=u>>8&1),512&r.flags&&(E[0]=255&u,E[1]=u>>>8&255,r.check=B(r.check,E,2,0)),l=u=0,r.mode=3;case 3:for(;l<32;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}r.head&&(r.head.time=u),512&r.flags&&(E[0]=255&u,E[1]=u>>>8&255,E[2]=u>>>16&255,E[3]=u>>>24&255,r.check=B(r.check,E,4,0)),l=u=0,r.mode=4;case 4:for(;l<16;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}r.head&&(r.head.xflags=255&u,r.head.os=u>>8),512&r.flags&&(E[0]=255&u,E[1]=u>>>8&255,r.check=B(r.check,E,2,0)),l=u=0,r.mode=5;case 5:if(1024&r.flags){for(;l<16;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}r.length=u,r.head&&(r.head.extra_len=u),512&r.flags&&(E[0]=255&u,E[1]=u>>>8&255,r.check=B(r.check,E,2,0)),l=u=0}else r.head&&(r.head.extra=null);r.mode=6;case 6:if(1024&r.flags&&(o<(d=r.length)&&(d=o),d&&(r.head&&(k=r.head.extra_len-r.length,r.head.extra||(r.head.extra=new Array(r.head.extra_len)),I.arraySet(r.head.extra,n,s,d,k)),512&r.flags&&(r.check=B(r.check,n,d,s)),o-=d,s+=d,r.length-=d),r.length))break e;r.length=0,r.mode=7;case 7:if(2048&r.flags){if(0===o)break e;for(d=0;k=n[s+d++],r.head&&k&&r.length<65536&&(r.head.name+=String.fromCharCode(k)),k&&d<o;);if(512&r.flags&&(r.check=B(r.check,n,d,s)),o-=d,s+=d,k)break e}else r.head&&(r.head.name=null);r.length=0,r.mode=8;case 8:if(4096&r.flags){if(0===o)break e;for(d=0;k=n[s+d++],r.head&&k&&r.length<65536&&(r.head.comment+=String.fromCharCode(k)),k&&d<o;);if(512&r.flags&&(r.check=B(r.check,n,d,s)),o-=d,s+=d,k)break e}else r.head&&(r.head.comment=null);r.mode=9;case 9:if(512&r.flags){for(;l<16;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(u!==(65535&r.check)){e.msg="header crc mismatch",r.mode=30;break}l=u=0}r.head&&(r.head.hcrc=r.flags>>9&1,r.head.done=!0),e.adler=r.check=0,r.mode=12;break;case 10:for(;l<32;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}e.adler=r.check=L(u),l=u=0,r.mode=11;case 11:if(0===r.havedict)return e.next_out=a,e.avail_out=h,e.next_in=s,e.avail_in=o,r.hold=u,r.bits=l,2;e.adler=r.check=1,r.mode=12;case 12:if(5===t||6===t)break e;case 13:if(r.last){u>>>=7&l,l-=7&l,r.mode=27;break}for(;l<3;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}switch(r.last=1&u,l-=1,3&(u>>>=1)){case 0:r.mode=14;break;case 1:if(j(r),r.mode=20,6!==t)break;u>>>=2,l-=2;break e;case 2:r.mode=17;break;case 3:e.msg="invalid block type",r.mode=30}u>>>=2,l-=2;break;case 14:for(u>>>=7&l,l-=7&l;l<32;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if((65535&u)!=(u>>>16^65535)){e.msg="invalid stored block lengths",r.mode=30;break}if(r.length=65535&u,l=u=0,r.mode=15,6===t)break e;case 15:r.mode=16;case 16:if(d=r.length){if(o<d&&(d=o),h<d&&(d=h),0===d)break e;I.arraySet(i,n,s,d,a),o-=d,s+=d,h-=d,a+=d,r.length-=d;break}r.mode=12;break;case 17:for(;l<14;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(r.nlen=257+(31&u),u>>>=5,l-=5,r.ndist=1+(31&u),u>>>=5,l-=5,r.ncode=4+(15&u),u>>>=4,l-=4,286<r.nlen||30<r.ndist){e.msg="too many length or distance symbols",r.mode=30;break}r.have=0,r.mode=18;case 18:for(;r.have<r.ncode;){for(;l<3;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}r.lens[A[r.have++]]=7&u,u>>>=3,l-=3}for(;r.have<19;)r.lens[A[r.have++]]=0;if(r.lencode=r.lendyn,r.lenbits=7,S={bits:r.lenbits},x=T(0,r.lens,0,19,r.lencode,0,r.work,S),r.lenbits=S.bits,x){e.msg="invalid code lengths set",r.mode=30;break}r.have=0,r.mode=19;case 19:for(;r.have<r.nlen+r.ndist;){for(;g=(C=r.lencode[u&(1<<r.lenbits)-1])>>>16&255,b=65535&C,!((_=C>>>24)<=l);){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(b<16)u>>>=_,l-=_,r.lens[r.have++]=b;else{if(16===b){for(z=_+2;l<z;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(u>>>=_,l-=_,0===r.have){e.msg="invalid bit length repeat",r.mode=30;break}k=r.lens[r.have-1],d=3+(3&u),u>>>=2,l-=2}else if(17===b){for(z=_+3;l<z;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}l-=_,k=0,d=3+(7&(u>>>=_)),u>>>=3,l-=3}else{for(z=_+7;l<z;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}l-=_,k=0,d=11+(127&(u>>>=_)),u>>>=7,l-=7}if(r.have+d>r.nlen+r.ndist){e.msg="invalid bit length repeat",r.mode=30;break}for(;d--;)r.lens[r.have++]=k}}if(30===r.mode)break;if(0===r.lens[256]){e.msg="invalid code -- missing end-of-block",r.mode=30;break}if(r.lenbits=9,S={bits:r.lenbits},x=T(D,r.lens,0,r.nlen,r.lencode,0,r.work,S),r.lenbits=S.bits,x){e.msg="invalid literal/lengths set",r.mode=30;break}if(r.distbits=6,r.distcode=r.distdyn,S={bits:r.distbits},x=T(F,r.lens,r.nlen,r.ndist,r.distcode,0,r.work,S),r.distbits=S.bits,x){e.msg="invalid distances set",r.mode=30;break}if(r.mode=20,6===t)break e;case 20:r.mode=21;case 21:if(6<=o&&258<=h){e.next_out=a,e.avail_out=h,e.next_in=s,e.avail_in=o,r.hold=u,r.bits=l,R(e,c),a=e.next_out,i=e.output,h=e.avail_out,s=e.next_in,n=e.input,o=e.avail_in,u=r.hold,l=r.bits,12===r.mode&&(r.back=-1);break}for(r.back=0;g=(C=r.lencode[u&(1<<r.lenbits)-1])>>>16&255,b=65535&C,!((_=C>>>24)<=l);){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(g&&0==(240&g)){for(v=_,y=g,w=b;g=(C=r.lencode[w+((u&(1<<v+y)-1)>>v)])>>>16&255,b=65535&C,!(v+(_=C>>>24)<=l);){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}u>>>=v,l-=v,r.back+=v}if(u>>>=_,l-=_,r.back+=_,r.length=b,0===g){r.mode=26;break}if(32&g){r.back=-1,r.mode=12;break}if(64&g){e.msg="invalid literal/length code",r.mode=30;break}r.extra=15&g,r.mode=22;case 22:if(r.extra){for(z=r.extra;l<z;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}r.length+=u&(1<<r.extra)-1,u>>>=r.extra,l-=r.extra,r.back+=r.extra}r.was=r.length,r.mode=23;case 23:for(;g=(C=r.distcode[u&(1<<r.distbits)-1])>>>16&255,b=65535&C,!((_=C>>>24)<=l);){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(0==(240&g)){for(v=_,y=g,w=b;g=(C=r.distcode[w+((u&(1<<v+y)-1)>>v)])>>>16&255,b=65535&C,!(v+(_=C>>>24)<=l);){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}u>>>=v,l-=v,r.back+=v}if(u>>>=_,l-=_,r.back+=_,64&g){e.msg="invalid distance code",r.mode=30;break}r.offset=b,r.extra=15&g,r.mode=24;case 24:if(r.extra){for(z=r.extra;l<z;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}r.offset+=u&(1<<r.extra)-1,u>>>=r.extra,l-=r.extra,r.back+=r.extra}if(r.offset>r.dmax){e.msg="invalid distance too far back",r.mode=30;break}r.mode=25;case 25:if(0===h)break e;if(d=c-h,r.offset>d){if((d=r.offset-d)>r.whave&&r.sane){e.msg="invalid distance too far back",r.mode=30;break}p=d>r.wnext?(d-=r.wnext,r.wsize-d):r.wnext-d,d>r.length&&(d=r.length),m=r.window}else m=i,p=a-r.offset,d=r.length;for(h<d&&(d=h),h-=d,r.length-=d;i[a++]=m[p++],--d;);0===r.length&&(r.mode=21);break;case 26:if(0===h)break e;i[a++]=r.length,h--,r.mode=21;break;case 27:if(r.wrap){for(;l<32;){if(0===o)break e;o--,u|=n[s++]<<l,l+=8}if(c-=h,e.total_out+=c,r.total+=c,c&&(e.adler=r.check=r.flags?B(r.check,i,c,a-c):O(r.check,i,c,a-c)),c=h,(r.flags?u:L(u))!==r.check){e.msg="incorrect data check",r.mode=30;break}l=u=0}r.mode=28;case 28:if(r.wrap&&r.flags){for(;l<32;){if(0===o)break e;o--,u+=n[s++]<<l,l+=8}if(u!==(4294967295&r.total)){e.msg="incorrect length check",r.mode=30;break}l=u=0}r.mode=29;case 29:x=1;break e;case 30:x=-3;break e;case 31:return-4;case 32:default:return U}return e.next_out=a,e.avail_out=h,e.next_in=s,e.avail_in=o,r.hold=u,r.bits=l,(r.wsize||c!==e.avail_out&&r.mode<30&&(r.mode<27||4!==t))&&Z(e,e.output,e.next_out,c-e.avail_out)?(r.mode=31,-4):(f-=e.avail_in,c-=e.avail_out,e.total_in+=f,e.total_out+=c,r.total+=c,r.wrap&&c&&(e.adler=r.check=r.flags?B(r.check,i,c,e.next_out-c):O(r.check,i,c,e.next_out-c)),e.data_type=r.bits+(r.last?64:0)+(12===r.mode?128:0)+(20===r.mode||15===r.mode?256:0),(0==f&&0===c||4===t)&&x===N&&(x=-5),x)},r.inflateEnd=function(e){if(!e||!e.state)return U;var t=e.state;return t.window&&(t.window=null),e.state=null,N},r.inflateGetHeader=function(e,t){var r;return e&&e.state?0==(2&(r=e.state).wrap)?U:((r.head=t).done=!1,N):U},r.inflateSetDictionary=function(e,t){var r,n=t.length;return e&&e.state?0!==(r=e.state).wrap&&11!==r.mode?U:11===r.mode&&O(1,t,n,0)!==r.check?-3:Z(e,t,n,n)?(r.mode=31,-4):(r.havedict=1,N):U},r.inflateInfo="pako inflate (from Nodeca project)"},{"../utils/common":41,"./adler32":43,"./crc32":45,"./inffast":48,"./inftrees":50}],50:[function(e,t,r){"use strict";var D=e("../utils/common"),F=[3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258,0,0],N=[16,16,16,16,16,16,16,16,17,17,17,17,18,18,18,18,19,19,19,19,20,20,20,20,21,21,21,21,16,72,78],U=[1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577,0,0],P=[16,16,16,16,17,17,18,18,19,19,20,20,21,21,22,22,23,23,24,24,25,25,26,26,27,27,28,28,29,29,64,64];t.exports=function(e,t,r,n,i,s,a,o){var h,u,l,f,c,d,p,m,_,g=o.bits,b=0,v=0,y=0,w=0,k=0,x=0,S=0,z=0,C=0,E=0,A=null,I=0,O=new D.Buf16(16),B=new D.Buf16(16),R=null,T=0;for(b=0;b<=15;b++)O[b]=0;for(v=0;v<n;v++)O[t[r+v]]++;for(k=g,w=15;1<=w&&0===O[w];w--);if(w<k&&(k=w),0===w)return i[s++]=20971520,i[s++]=20971520,o.bits=1,0;for(y=1;y<w&&0===O[y];y++);for(k<y&&(k=y),b=z=1;b<=15;b++)if(z<<=1,(z-=O[b])<0)return-1;if(0<z&&(0===e||1!==w))return-1;for(B[1]=0,b=1;b<15;b++)B[b+1]=B[b]+O[b];for(v=0;v<n;v++)0!==t[r+v]&&(a[B[t[r+v]]++]=v);if(d=0===e?(A=R=a,19):1===e?(A=F,I-=257,R=N,T-=257,256):(A=U,R=P,-1),b=y,c=s,S=v=E=0,l=-1,f=(C=1<<(x=k))-1,1===e&&852<C||2===e&&592<C)return 1;for(;;){for(p=b-S,_=a[v]<d?(m=0,a[v]):a[v]>d?(m=R[T+a[v]],A[I+a[v]]):(m=96,0),h=1<<b-S,y=u=1<<x;i[c+(E>>S)+(u-=h)]=p<<24|m<<16|_|0,0!==u;);for(h=1<<b-1;E&h;)h>>=1;if(0!==h?(E&=h-1,E+=h):E=0,v++,0==--O[b]){if(b===w)break;b=t[r+a[v]]}if(k<b&&(E&f)!==l){for(0===S&&(S=k),c+=y,z=1<<(x=b-S);x+S<w&&!((z-=O[x+S])<=0);)x++,z<<=1;if(C+=1<<x,1===e&&852<C||2===e&&592<C)return 1;i[l=E&f]=k<<24|x<<16|c-s|0}}return 0!==E&&(i[c+E]=b-S<<24|64<<16|0),o.bits=k,0}},{"../utils/common":41}],51:[function(e,t,r){"use strict";t.exports={2:"need dictionary",1:"stream end",0:"","-1":"file error","-2":"stream error","-3":"data error","-4":"insufficient memory","-5":"buffer error","-6":"incompatible version"}},{}],52:[function(e,t,r){"use strict";var i=e("../utils/common"),o=0,h=1;function n(e){for(var t=e.length;0<=--t;)e[t]=0}var s=0,a=29,u=256,l=u+1+a,f=30,c=19,_=2*l+1,g=15,d=16,p=7,m=256,b=16,v=17,y=18,w=[0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0],k=[0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13],x=[0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,2,3,7],S=[16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15],z=new Array(2*(l+2));n(z);var C=new Array(2*f);n(C);var E=new Array(512);n(E);var A=new Array(256);n(A);var I=new Array(a);n(I);var O,B,R,T=new Array(f);function D(e,t,r,n,i){this.static_tree=e,this.extra_bits=t,this.extra_base=r,this.elems=n,this.max_length=i,this.has_stree=e&&e.length}function F(e,t){this.dyn_tree=e,this.max_code=0,this.stat_desc=t}function N(e){return e<256?E[e]:E[256+(e>>>7)]}function U(e,t){e.pending_buf[e.pending++]=255&t,e.pending_buf[e.pending++]=t>>>8&255}function P(e,t,r){e.bi_valid>d-r?(e.bi_buf|=t<<e.bi_valid&65535,U(e,e.bi_buf),e.bi_buf=t>>d-e.bi_valid,e.bi_valid+=r-d):(e.bi_buf|=t<<e.bi_valid&65535,e.bi_valid+=r)}function L(e,t,r){P(e,r[2*t],r[2*t+1])}function j(e,t){for(var r=0;r|=1&e,e>>>=1,r<<=1,0<--t;);return r>>>1}function Z(e,t,r){var n,i,s=new Array(g+1),a=0;for(n=1;n<=g;n++)s[n]=a=a+r[n-1]<<1;for(i=0;i<=t;i++){var o=e[2*i+1];0!==o&&(e[2*i]=j(s[o]++,o))}}function W(e){var t;for(t=0;t<l;t++)e.dyn_ltree[2*t]=0;for(t=0;t<f;t++)e.dyn_dtree[2*t]=0;for(t=0;t<c;t++)e.bl_tree[2*t]=0;e.dyn_ltree[2*m]=1,e.opt_len=e.static_len=0,e.last_lit=e.matches=0}function M(e){8<e.bi_valid?U(e,e.bi_buf):0<e.bi_valid&&(e.pending_buf[e.pending++]=e.bi_buf),e.bi_buf=0,e.bi_valid=0}function H(e,t,r,n){var i=2*t,s=2*r;return e[i]<e[s]||e[i]===e[s]&&n[t]<=n[r]}function G(e,t,r){for(var n=e.heap[r],i=r<<1;i<=e.heap_len&&(i<e.heap_len&&H(t,e.heap[i+1],e.heap[i],e.depth)&&i++,!H(t,n,e.heap[i],e.depth));)e.heap[r]=e.heap[i],r=i,i<<=1;e.heap[r]=n}function K(e,t,r){var n,i,s,a,o=0;if(0!==e.last_lit)for(;n=e.pending_buf[e.d_buf+2*o]<<8|e.pending_buf[e.d_buf+2*o+1],i=e.pending_buf[e.l_buf+o],o++,0===n?L(e,i,t):(L(e,(s=A[i])+u+1,t),0!==(a=w[s])&&P(e,i-=I[s],a),L(e,s=N(--n),r),0!==(a=k[s])&&P(e,n-=T[s],a)),o<e.last_lit;);L(e,m,t)}function Y(e,t){var r,n,i,s=t.dyn_tree,a=t.stat_desc.static_tree,o=t.stat_desc.has_stree,h=t.stat_desc.elems,u=-1;for(e.heap_len=0,e.heap_max=_,r=0;r<h;r++)0!==s[2*r]?(e.heap[++e.heap_len]=u=r,e.depth[r]=0):s[2*r+1]=0;for(;e.heap_len<2;)s[2*(i=e.heap[++e.heap_len]=u<2?++u:0)]=1,e.depth[i]=0,e.opt_len--,o&&(e.static_len-=a[2*i+1]);for(t.max_code=u,r=e.heap_len>>1;1<=r;r--)G(e,s,r);for(i=h;r=e.heap[1],e.heap[1]=e.heap[e.heap_len--],G(e,s,1),n=e.heap[1],e.heap[--e.heap_max]=r,e.heap[--e.heap_max]=n,s[2*i]=s[2*r]+s[2*n],e.depth[i]=(e.depth[r]>=e.depth[n]?e.depth[r]:e.depth[n])+1,s[2*r+1]=s[2*n+1]=i,e.heap[1]=i++,G(e,s,1),2<=e.heap_len;);e.heap[--e.heap_max]=e.heap[1],function(e,t){var r,n,i,s,a,o,h=t.dyn_tree,u=t.max_code,l=t.stat_desc.static_tree,f=t.stat_desc.has_stree,c=t.stat_desc.extra_bits,d=t.stat_desc.extra_base,p=t.stat_desc.max_length,m=0;for(s=0;s<=g;s++)e.bl_count[s]=0;for(h[2*e.heap[e.heap_max]+1]=0,r=e.heap_max+1;r<_;r++)p<(s=h[2*h[2*(n=e.heap[r])+1]+1]+1)&&(s=p,m++),h[2*n+1]=s,u<n||(e.bl_count[s]++,a=0,d<=n&&(a=c[n-d]),o=h[2*n],e.opt_len+=o*(s+a),f&&(e.static_len+=o*(l[2*n+1]+a)));if(0!==m){do{for(s=p-1;0===e.bl_count[s];)s--;e.bl_count[s]--,e.bl_count[s+1]+=2,e.bl_count[p]--,m-=2}while(0<m);for(s=p;0!==s;s--)for(n=e.bl_count[s];0!==n;)u<(i=e.heap[--r])||(h[2*i+1]!==s&&(e.opt_len+=(s-h[2*i+1])*h[2*i],h[2*i+1]=s),n--)}}(e,t),Z(s,u,e.bl_count)}function X(e,t,r){var n,i,s=-1,a=t[1],o=0,h=7,u=4;for(0===a&&(h=138,u=3),t[2*(r+1)+1]=65535,n=0;n<=r;n++)i=a,a=t[2*(n+1)+1],++o<h&&i===a||(o<u?e.bl_tree[2*i]+=o:0!==i?(i!==s&&e.bl_tree[2*i]++,e.bl_tree[2*b]++):o<=10?e.bl_tree[2*v]++:e.bl_tree[2*y]++,s=i,u=(o=0)===a?(h=138,3):i===a?(h=6,3):(h=7,4))}function V(e,t,r){var n,i,s=-1,a=t[1],o=0,h=7,u=4;for(0===a&&(h=138,u=3),n=0;n<=r;n++)if(i=a,a=t[2*(n+1)+1],!(++o<h&&i===a)){if(o<u)for(;L(e,i,e.bl_tree),0!=--o;);else 0!==i?(i!==s&&(L(e,i,e.bl_tree),o--),L(e,b,e.bl_tree),P(e,o-3,2)):o<=10?(L(e,v,e.bl_tree),P(e,o-3,3)):(L(e,y,e.bl_tree),P(e,o-11,7));s=i,u=(o=0)===a?(h=138,3):i===a?(h=6,3):(h=7,4)}}n(T);var q=!1;function J(e,t,r,n){P(e,(s<<1)+(n?1:0),3),function(e,t,r,n){M(e),n&&(U(e,r),U(e,~r)),i.arraySet(e.pending_buf,e.window,t,r,e.pending),e.pending+=r}(e,t,r,!0)}r._tr_init=function(e){q||(function(){var e,t,r,n,i,s=new Array(g+1);for(n=r=0;n<a-1;n++)for(I[n]=r,e=0;e<1<<w[n];e++)A[r++]=n;for(A[r-1]=n,n=i=0;n<16;n++)for(T[n]=i,e=0;e<1<<k[n];e++)E[i++]=n;for(i>>=7;n<f;n++)for(T[n]=i<<7,e=0;e<1<<k[n]-7;e++)E[256+i++]=n;for(t=0;t<=g;t++)s[t]=0;for(e=0;e<=143;)z[2*e+1]=8,e++,s[8]++;for(;e<=255;)z[2*e+1]=9,e++,s[9]++;for(;e<=279;)z[2*e+1]=7,e++,s[7]++;for(;e<=287;)z[2*e+1]=8,e++,s[8]++;for(Z(z,l+1,s),e=0;e<f;e++)C[2*e+1]=5,C[2*e]=j(e,5);O=new D(z,w,u+1,l,g),B=new D(C,k,0,f,g),R=new D(new Array(0),x,0,c,p)}(),q=!0),e.l_desc=new F(e.dyn_ltree,O),e.d_desc=new F(e.dyn_dtree,B),e.bl_desc=new F(e.bl_tree,R),e.bi_buf=0,e.bi_valid=0,W(e)},r._tr_stored_block=J,r._tr_flush_block=function(e,t,r,n){var i,s,a=0;0<e.level?(2===e.strm.data_type&&(e.strm.data_type=function(e){var t,r=4093624447;for(t=0;t<=31;t++,r>>>=1)if(1&r&&0!==e.dyn_ltree[2*t])return o;if(0!==e.dyn_ltree[18]||0!==e.dyn_ltree[20]||0!==e.dyn_ltree[26])return h;for(t=32;t<u;t++)if(0!==e.dyn_ltree[2*t])return h;return o}(e)),Y(e,e.l_desc),Y(e,e.d_desc),a=function(e){var t;for(X(e,e.dyn_ltree,e.l_desc.max_code),X(e,e.dyn_dtree,e.d_desc.max_code),Y(e,e.bl_desc),t=c-1;3<=t&&0===e.bl_tree[2*S[t]+1];t--);return e.opt_len+=3*(t+1)+5+5+4,t}(e),i=e.opt_len+3+7>>>3,(s=e.static_len+3+7>>>3)<=i&&(i=s)):i=s=r+5,r+4<=i&&-1!==t?J(e,t,r,n):4===e.strategy||s===i?(P(e,2+(n?1:0),3),K(e,z,C)):(P(e,4+(n?1:0),3),function(e,t,r,n){var i;for(P(e,t-257,5),P(e,r-1,5),P(e,n-4,4),i=0;i<n;i++)P(e,e.bl_tree[2*S[i]+1],3);V(e,e.dyn_ltree,t-1),V(e,e.dyn_dtree,r-1)}(e,e.l_desc.max_code+1,e.d_desc.max_code+1,a+1),K(e,e.dyn_ltree,e.dyn_dtree)),W(e),n&&M(e)},r._tr_tally=function(e,t,r){return e.pending_buf[e.d_buf+2*e.last_lit]=t>>>8&255,e.pending_buf[e.d_buf+2*e.last_lit+1]=255&t,e.pending_buf[e.l_buf+e.last_lit]=255&r,e.last_lit++,0===t?e.dyn_ltree[2*r]++:(e.matches++,t--,e.dyn_ltree[2*(A[r]+u+1)]++,e.dyn_dtree[2*N(t)]++),e.last_lit===e.lit_bufsize-1},r._tr_align=function(e){P(e,2,3),L(e,m,z),function(e){16===e.bi_valid?(U(e,e.bi_buf),e.bi_buf=0,e.bi_valid=0):8<=e.bi_valid&&(e.pending_buf[e.pending++]=255&e.bi_buf,e.bi_buf>>=8,e.bi_valid-=8)}(e)}},{"../utils/common":41}],53:[function(e,t,r){"use strict";t.exports=function(){this.input=null,this.next_in=0,this.avail_in=0,this.total_in=0,this.output=null,this.next_out=0,this.avail_out=0,this.total_out=0,this.msg="",this.state=null,this.data_type=2,this.adler=0}},{}],54:[function(e,t,r){(function(e){!function(r,n){"use strict";if(!r.setImmediate){var i,s,t,a,o=1,h={},u=!1,l=r.document,e=Object.getPrototypeOf&&Object.getPrototypeOf(r);e=e&&e.setTimeout?e:r,i="[object process]"==={}.toString.call(r.process)?function(e){process.nextTick(function(){c(e)})}:function(){if(r.postMessage&&!r.importScripts){var e=!0,t=r.onmessage;return r.onmessage=function(){e=!1},r.postMessage("","*"),r.onmessage=t,e}}()?(a="setImmediate$"+Math.random()+"$",r.addEventListener?r.addEventListener("message",d,!1):r.attachEvent("onmessage",d),function(e){r.postMessage(a+e,"*")}):r.MessageChannel?((t=new MessageChannel).port1.onmessage=function(e){c(e.data)},function(e){t.port2.postMessage(e)}):l&&"onreadystatechange"in l.createElement("script")?(s=l.documentElement,function(e){var t=l.createElement("script");t.onreadystatechange=function(){c(e),t.onreadystatechange=null,s.removeChild(t),t=null},s.appendChild(t)}):function(e){setTimeout(c,0,e)},e.setImmediate=function(e){"function"!=typeof e&&(e=new Function(""+e));for(var t=new Array(arguments.length-1),r=0;r<t.length;r++)t[r]=arguments[r+1];var n={callback:e,args:t};return h[o]=n,i(o),o++},e.clearImmediate=f}function f(e){delete h[e]}function c(e){if(u)setTimeout(c,0,e);else{var t=h[e];if(t){u=!0;try{!function(e){var t=e.callback,r=e.args;switch(r.length){case 0:t();break;case 1:t(r[0]);break;case 2:t(r[0],r[1]);break;case 3:t(r[0],r[1],r[2]);break;default:t.apply(n,r)}}(t)}finally{f(e),u=!1}}}}function d(e){e.source===r&&"string"==typeof e.data&&0===e.data.indexOf(a)&&c(+e.data.slice(a.length))}}("undefined"==typeof self?void 0===e?this:e:self)}).call(this,"undefined"!=typeof global?global:"undefined"!=typeof self?self:"undefined"!=typeof window?window:{})},{}]},{},[10])(10)});


/* ============================ gx-style.js ============================ */

// gx-style.js — CSS tĩnh cho Graph Explorer Toolkit
// Nguồn: v8.5.4 — gồm BASE_CSS + tree connector lines (v8.5.2) + tinh chỉnh offset (v8.5.4)
// Dùng String.raw để giữ nguyên mọi backslash escape trong CSS.
// Nạp qua content script (extension) hoặc @require (userscript); main script đọc window.GX_STYLES.

window.GX_STYLES = String.raw`
/* ============================================================
   BASE — StyleManager.BASE_CSS
   ============================================================ */
.sp-tree-toggle {
    cursor: pointer !important;
    width: 16px;
    height: 16px;
    flex-shrink: 0;
    text-align: center;
    font-size: 11px;
    color: #6c757d;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    transition: transform 0.2s cubic-bezier(0.4, 0, 0.2, 1), color 0.2s ease;
    transform-origin: center center;
    transform: rotate(0deg);
    padding: 0;
}
.sp-tree-toggle:hover {
    background: #eef2f7;
    border-radius: 4px;
    color: #0f6cbd;
}
.sp-tree-toggle.sp-tree-toggle-expanded {
    color: #0f6cbd;
    transform: rotate(90deg);
}
#gx-toolbar-anchor { display: inline-flex; }
.gx-panel { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background:#f9fbfd; }
.gx-panel * { box-sizing: border-box; }
.disabledbtn { opacity: 0.6; cursor: not-allowed; }
.gx-panel { display:none; position:fixed; bottom:20px; right:20px; width:650px; height:580px;
    background:#fff; z-index:99999; border-radius:8px; border:1px solid #eaeaea;
    box-shadow: 0 10px 25px rgba(0,0,0,0.15); flex-direction: column;
    min-width: 400px; min-height: 350px; max-width: 95vw; max-height: 92vh; }
.gx-panel-header { display:flex; justify-content:space-between; align-items:center; padding:10px 16px;
    background-color:#0f6cbd; color:#fff; flex-shrink: 0; user-select: none; }
.gx-panel-title { display:flex; align-items:center; gap:10px; font-size:14px; font-weight:600; }
.gx-panel-actions { display:flex; align-items:center; gap:4px; }
.gx-panel-btn-min { cursor:pointer; font-size:16px; opacity:0.8; width:28px; height:28px;
    display:flex; align-items:center; justify-content:center; border-radius:4px; transition: all 0.2s; }
.gx-panel-btn-min:hover { opacity:1; background: rgba(255,255,255,0.2); }
.gx-panel-body { padding:20px; flex-grow: 1; overflow-y: auto; position: relative; }
.gx-minibar { position:fixed; bottom:20px; right:20px; height:40px; background:#0f6cbd; color:#fff;
    display:flex; align-items:center; gap:12px; padding:0 14px; border-radius:20px; z-index:99999;
    cursor:pointer; font-size:13px; font-weight:600; }
.gx-mini-dot { width:8px; height:8px; background:#52c41a; border-radius:50%; box-shadow: 0 0 8px #52c41a; }
.gx-mini-status { font-weight:400; opacity:0.9; max-width:150px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; }
.gx-split-btn-container { position: relative; display: inline-flex; vertical-align: middle; margin-left: 8px; }
.gx-btn-main { border-top-right-radius: 0 !important; border-bottom-right-radius: 0 !important; border-right: none !important; background-color: var(--control-accent-color, #0f6cbd) !important; color: #fff !important; }
.gx-btn-main:hover { background-color: var(--control-accent-color-hover, #106ebe) !important; }
.gx-btn-dropdown-toggle { padding-left: 10px !important; padding-right: 10px !important; border-top-left-radius: 0 !important; border-bottom-left-radius: 0 !important; position: relative; display: flex; align-items: center; justify-content: center; background-color: var(--control-accent-color, #0f6cbd) !important; color: #fff !important; }
.gx-btn-dropdown-toggle:hover { background-color: var(--control-accent-color-hover, #106ebe) !important; }
.gx-btn-dropdown-toggle::before { content: ""; position: absolute; left: 0; top: 25%; height: 50%; width: 1px; background: rgba(255,255,255,0.3); }
.gx-toolbar-btn { display:inline-flex; align-items:center; gap:6px; font-weight:600; color: #fff; }
.gx-toolbar-setting { font-size:15px; cursor:pointer; margin-left:4px; display:inline-flex; align-items:center; justify-content:center; background-color: var(--control-accent-color, #0f6cbd) !important; color:#fff !important; border-radius: 4px !important; width: 32px; height: 32px; padding: 0 !important; }
.gx-toolbar-setting:hover { background-color: var(--control-accent-color-hover, #106ebe) !important; }
.gx-dropdown-menu { position: absolute; top: calc(100% + 4px); right: 0; z-index: 1000; display: none; min-width: 264px; padding: 6px; margin: 0; font-size: 13px; text-align: left; list-style: none; background-color: #fff; background-clip: padding-box; border: 1px solid #e3e8ef; border-radius: 10px; box-shadow: 0 12px 28px rgba(15,23,42,.14); }
.gx-dropdown-menu.show { display: block; }
.gx-dropdown-item { display: flex; align-items: center; gap: 10px; width: 100%; padding: 8px 10px; clear: both; font-weight: 400; color: #333; text-align: left; white-space: normal; background: none; border: none; border-radius: 8px; cursor: pointer; transition: background .15s ease; }
.gx-dropdown-item:hover { background-color: #f3f8fd; }
.gx-dd-badge { width: 32px; height: 32px; border-radius: 9px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 15px; background: linear-gradient(135deg,#fff4e4,#ffe6c7); box-shadow: inset 0 0 0 1px #ffd9ab; }
.gx-dd-text { display: flex; flex-direction: column; gap: 1px; min-width: 0; }
.gx-dd-title { font-size: 13px; font-weight: 600; color: #2b303a; line-height: 1.25; }
.gx-dd-desc { font-size: 11px; color: #8a93a3; line-height: 1.3; }
.gx-dropdown-item:hover .gx-dd-title { color: #0f6cbd; }
.gx-loading { display:flex; flex-direction:column; align-items:center; justify-content:center; gap:16px; padding:40px 0; color:#555; font-size:14px; }
.gx-spinner { width:32px; height:32px; border:3px solid #e3f3eb; border-top-color:#0f6cbd; border-radius:50%; animation: gx-spin 0.8s linear infinite; }
@keyframes gx-spin { to { transform: rotate(360deg); } }
.gx-error { display:flex; gap:12px; align-items:flex-start; padding:16px; background:#fdf3f3; border:1px solid #fbd6d6; border-radius:8px; }
.gx-error-title { font-weight:600; color:#c0392b; font-size:14px; }
.gx-error-desc { font-size:12px; color:#6c757d; }
.gx-progress-overlay { position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.4); z-index: 100000; display: flex; align-items: center; justify-content: center; }
.gx-progress-box { background: #fff; padding: 24px; border-radius: 8px; width: 420px; box-shadow: 0 4px 12px rgba(0,0,0,0.2); text-align: center; }
.gx-progress-title { font-weight: 600; font-size: 15px; margin-bottom: 12px; color: #2b303a; white-space: pre-line; }
.gx-progress-bar-bg { background: #eef2f7; height: 10px; border-radius: 5px; overflow: hidden; margin-bottom: 16px; }
.gx-progress-bar-fill { height: 100%; background: #0f6cbd; width: 0%; transition: width 0.1s ease; }
.gx-progress-btn-cancel { background: #fdf3f3; color: #c0392b; border: 1px solid #fbd6d6; padding: 6px 16px; border-radius: 6px; cursor: pointer; font-size: 13px; font-weight: 600; }
.gx-progress-btn-cancel:hover { background: #fbd6d6; }
.gx-prompt-box { background:#fff; border-radius:10px; width:580px; max-width:92vw; padding:18px 18px 14px; box-shadow:0 12px 32px rgba(0,0,0,.25); }
.gx-prompt-title { font-size:14px; font-weight:700; color:#2b303a; margin-bottom:4px; }
.gx-prompt-hint { font-size:12px; color:#6c757d; margin-bottom:10px; line-height:1.5; white-space:pre-line; }
.gx-prompt-textarea { width:100%; height:230px; resize:vertical; font-family:Consolas, "Cascadia Mono", monospace; font-size:12px; line-height:1.5; padding:10px 12px; border:1px solid #dbe4ee; border-radius:8px; outline:none; color:#2b303a; background:#fbfcfe; box-sizing:border-box; }
.gx-prompt-textarea:focus { border-color:#0f6cbd; box-shadow:0 0 0 3px rgba(15,108,189,.12); }
.gx-prompt-actions { display:flex; justify-content:flex-end; gap:10px; margin-top:12px; }
.gx-prompt-cancel { padding:7px 16px; border-radius:6px; border:1px solid #dbe4ee; background:#fff; color:#5b6676; font-size:13px; font-weight:600; cursor:pointer; }
.gx-prompt-cancel:hover { background:#f4f7fb; }
.gx-prompt-ok { padding:7px 16px; border-radius:6px; border:none; background:#0f6cbd; color:#fff; font-size:13px; font-weight:600; cursor:pointer; }
.gx-prompt-ok:hover { background:#106ebe; }
.gx-resizable-handle { position: absolute; background: transparent; z-index: 10000; }
.gx-handle-top { top: -3px; left: 0; width: 100%; height: 6px; cursor: n-resize; }
.gx-handle-left { top: 0; left: -3px; width: 6px; height: 100%; cursor: w-resize; }
.gx-handle-topleft { top: -4px; left: -4px; width: 8px; height: 8px; cursor: nw-resize; }
.sp-tree-row-wrapper-link { display: inline-flex; align-items: center; gap: 6px; text-decoration: none; color: inherit; max-width: calc(100% - 180px); }
.sp-tree-row-wrapper-link:hover .sp-tree-name { color: #0f6cbd; text-decoration: underline; }
.sp-tree-folder-arrow-link { text-decoration: none; color: #0f6cbd; font-size: 11px; margin-left: 6px; display: inline-flex; align-items: center; justify-content: center; width: 18px; height: 18px; border-radius: 4px; opacity: 0.3; transition: all 0.15s; }
.sp-tree-row:hover .sp-tree-folder-arrow-link { opacity: 1; background: #e0ebf7; }
.sp-tree-folder-arrow-link:hover { color: #0058ff; transform: scale(1.1); }

/* ============================================================
   SP FEATURE — StorageAnalyzerFeature.get styles() (.sp-*)
   ============================================================ */
.sp-view { display: flex; flex-direction: column; height: 100%; width: 100%; }
.sp-list-container { flex-grow: 1; overflow-y:auto; display:flex; flex-direction:column; gap:8px; padding-right: 4px; }
.sp-list-container::-webkit-scrollbar { width:5px; }
.sp-list-container::-webkit-scrollbar-thumb { background:#ddd; border-radius:10px; }
.sp-loading-text { white-space: pre-line; text-align: center; line-height: 1.45; }
.sp-card-row { display:flex; align-items:center; justify-content:space-between; padding:11px 14px; background:#fff; border:1px solid #eaeaea; border-radius:8px; }
.sp-card-row.sp-row-trash { position: relative; background: linear-gradient(135deg, #fffdf8 0%, #fff4e4 100%); border: 1px solid #ffdcb0; }
.sp-card-row.sp-row-trash::before { content: ""; position: absolute; left: 0; top: 0; bottom: 0; width: 4px; background: linear-gradient(180deg, #ffb25e, #ff8a3d); }
.sp-trash-icon { width: 32px; height: 32px; border-radius: 9px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 15px; background: linear-gradient(135deg,#ffe9cd,#ffd9a8); box-shadow: inset 0 0 0 1px rgba(255,138,61,.28); }
.sp-trash-title { font-size: 13px; font-weight: 600; color: #8a4b0f; line-height: 1.25; }
.sp-trash-sub { font-size: 11px; color: #b07a45; margin-top: 1px; }
.sp-card-info { display:flex; align-items:center; gap:10px; min-width:0; max-width: calc(100% - 140px); }
.sp-drive-icon { flex-shrink:0; }
.sp-drive-name { font-size:13px; font-weight:500; color:#2b303a; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; text-decoration:none; }
.sp-drive-link-anchor { text-decoration: none; display: inline-flex; align-items: center; gap: 8px; color: inherit; min-width: 0; width: 100%; }
.sp-drive-link-anchor:hover .sp-drive-name { color: #0f6cbd; text-decoration: underline; }
.sp-badge-size { font-size:13px; font-weight:600; color:#0f6cbd; background:#e6f4ea; padding:4px 10px; border-radius:6px; }
.sp-card-row.sp-row-trash .sp-badge-size { color: #b25e09; background: #ffe9cf; box-shadow: inset 0 0 0 1px #ffcf9d; }
.sp-footer { display:none; align-items:center; justify-content:space-between; margin-top:16px; padding-top:12px; border-top:1px solid #eee; flex-shrink: 0; }
.sp-total-label { font-size:13px; color:#6c757d; }
.sp-total-value { font-size:18px; font-weight:700; color:#0f6cbd; }
.sp-footer-actions { display: inline-flex; position: relative; }
.sp-copy-btn { display:inline-flex; align-items:center; gap:8px; padding:10px 18px; background:#0f6cbd; color:#fff; border:none; border-top-left-radius:8px; border-bottom-left-radius:8px; font-size:13px; font-weight:600; cursor:pointer; border-right: 1px solid rgba(255,255,255,0.2); }
.sp-copy-btn.sp-copy-success { background:#1e9e54; }
.sp-copy-dropdown-toggle { background:#0f6cbd; color:#fff; border:none; padding:0 10px; border-top-right-radius:8px; border-bottom-right-radius:8px; cursor:pointer; font-size:11px; display:flex; align-items:center; justify-content:center; }
.sp-copy-dropdown-menu { position: absolute; bottom: 100%; right: 0; background: #fff; border: 1px solid #eaeaea; border-radius: 6px; box-shadow: 0 -4px 12px rgba(0,0,0,0.1); min-width: 190px; padding: 4px 0; display: none; z-index: 1001; margin-bottom: 4px; }
.sp-copy-dropdown-menu.show { display: block; }
.sp-copy-dropdown-item { width: 100%; text-align: left; padding: 8px 14px; background: none; border: none; cursor: pointer; font-size: 13px; color: #333; }
.sp-copy-dropdown-item:hover { background: #f5f5f5; color: #0f6cbd; }
.sp-card-actions { display:flex; align-items:center; gap:8px; flex-shrink:0; }
.sp-tree-open-btn { border:none; background:#eef2f7; color:#0f6cbd; border-radius:6px; cursor:pointer; font-size:13px; padding:5px 8px; line-height:1; }
.sp-tree-open-btn:hover { background:#e1e9f5; }
.sp-view-tree { display:none; }
.sp-tree-loading { display:none; }
.sp-tree-header { display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:12px; flex-shrink: 0; flex-wrap:wrap; }
.sp-back-btn { background:none; border:none; color:#0f6cbd; font-weight:600; cursor:pointer; font-size:13px; padding:4px 0; flex-shrink:0; }
.sp-back-btn:hover { text-decoration:underline; }
.sp-tree-drive-name { font-weight:600; font-size:13.5px; color:#2b303a; text-align:right; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width: 60%; }
.sp-tree-container { flex-grow: 1; overflow-y:auto; overflow-x:auto; border: 1px solid #f0f0f0; border-radius: 6px; background: #fff; }
.sp-tree-container::-webkit-scrollbar { width:5px; height:6px; }
.sp-tree-container::-webkit-scrollbar-thumb { background:#ddd; border-radius:10px; }
.sp-tree-wrapper-inner { display: inline-block; min-width: 100%; width: max-content; padding: 6px; }
.sp-tree-row { display:flex; align-items:center; gap:6px; padding:6px 8px; padding-left:calc(var(--sp-depth) * 18px + 6px); border-radius:4px; white-space: nowrap; width: 100%; }
.sp-tree-row:hover { background:#f3f6fb; }
.sp-tree-icon { flex-shrink:0; font-size:13px; }
.sp-tree-name { font-size:13px; color:#2b303a; white-space: nowrap; }
.sp-tree-size { margin-left: auto; font-size:12px; color:#0f6cbd; font-weight:600; width:90px; text-align:right; flex-shrink: 0; }
.sp-tree-bar-wrap { width:60px; height:6px; background:#eef2f7; border-radius:3px; overflow:hidden; flex-shrink:0; margin-left: 10px; }
.sp-tree-bar { height:100%; background:#0f6cbd; border-radius:3px; }
.sp-tree-modified { font-size:11px; color:#8a93a3; width:108px; text-align:right; flex-shrink:0; margin-left:10px; white-space:nowrap; }
.col-hidden-date .sp-tree-modified { display:none !important; }
.col-hidden-size .sp-tree-size { display:none !important; }
.col-hidden-bar .sp-tree-bar-wrap { display:none !important; }
.sp-col-chips { display:flex; gap:5px; flex-shrink:0; margin-left:8px; }
.sp-col-chip { display:inline-flex; align-items:center; gap:4px; padding:2px 9px; font-size:11px; font-weight:600;
    border:1px solid #dbe4ee; background:#fff; color:#5b6676; border-radius:999px; cursor:pointer;
    transition:all .15s ease; user-select:none; white-space:nowrap; }
.sp-col-chip:hover { border-color:#0f6cbd; color:#0f6cbd; background:#f3f8fd; }
.sp-col-chip.active { background:#e6f1fa; border-color:#0f6cbd; color:#0f6cbd; }
.sp-toolbar-sep { width:1px; height:18px; background:#dbe4ee; flex-shrink:0; align-self:center; margin:0 2px; }
.sp-sort-group { display:inline-flex; align-items:center; gap:2px; flex-shrink:0;
    background:#f4f7fb; border:1px solid #dbe4ee; border-radius:9px; padding:2px; }
.sp-sort-chip { display:inline-flex; align-items:center; gap:5px; padding:3px 11px; font-size:11px; font-weight:600;
    color:#5b6676; background:transparent; border:none; border-radius:7px; cursor:pointer;
    transition:background .18s ease, color .18s ease, box-shadow .18s ease; user-select:none; white-space:nowrap; }
.sp-sort-chip:hover { color:#0f6cbd; background:#e8f1fa; }
.sp-sort-chip.active { background:#0f6cbd; color:#fff; box-shadow:0 2px 6px rgba(15,108,189,.35); }
.sp-sort-dir { display:inline-block; min-width:9px; text-align:center; font-size:10.5px; line-height:1;
    transform-origin:center; transition:transform .18s ease, opacity .18s ease; }
.sp-tree-node-loading { display:flex; align-items:center; gap:8px; padding:6px 8px 6px calc(var(--sp-depth) * 18px + 26px); color:#6c757d; font-size:12px; }
.sp-tree-node-loading .gx-spinner { width:16px; height:16px; border-width:2px; }

/* ============================================================
   TREE CONNECTOR LINES — đường nối cha ↔ con trong Tree view
   Thêm ở v8.5.1+ · thuần CSS, KHÔNG cần sửa main.user.js
   ------------------------------------------------------------
   Hình học: mỗi cấp thụt 18px (khớp padding-left của .sp-tree-row)
     depth d  → đường dọc của chính node tại x = d*18 - 3
     con của d → đường dọc tại x = (d+1)*18 - 3 = d*18 + 15
   .sp-tree-row cao cố định 30px => tâm dòng = 15px
   ============================================================ */
.sp-tree-row {
    height: 30px;
    padding-top: 0;
    padding-bottom: 0;
    position: relative;
}
.sp-tree-node { position: relative; }

/* 1. Đường dọc của chính node: nửa trên (khúc cua) + nửa dưới (nối sibling sau) */
.sp-tree-node::before,
.sp-tree-node::after {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px - 5px);
    width: 0;
    border-left: 1px solid #dbe3ec;
    pointer-events: none;
}
.sp-tree-node::before { top: 0; height: 15px; }
.sp-tree-node::after { top: 15px; bottom: 0; display: none; }
.sp-tree-node:not(:last-child)::after,
.sp-tree-node:has(> .sp-tree-node)::after,
.sp-tree-node:has(> .sp-tree-node-loading)::after { display: block; }

/* 2. Tick ngang: từ đường dọc vào mép nội dung dòng (x = d*18 - 3, dài 9px) */
.sp-tree-row::before {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px - 4px);
    top: 15px;
    width: 9px;
    height: 1px;
    background: #dbe3ec;
    pointer-events: none;
}

/* 3. Đoạn dọc 15px nối tâm dòng cha xuống đáy dòng (nơi con bắt đầu vẽ) */
.sp-tree-node:has(> .sp-tree-node) > .sp-tree-row::after,
.sp-tree-node:has(> .sp-tree-node-loading) > .sp-tree-row::after {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px + 12.5px);
    top: 18px;
    bottom: 0;
    width: 0;
    border-left: 1px solid #dbe3ec;
    pointer-events: none;
}

/* 4. Node gốc (depth 0) không cần đường nối */
.sp-tree-node[style*="--sp-depth:0"]::before,
.sp-tree-node[style*="--sp-depth:0"]::after,
.sp-tree-node[style*="--sp-depth:0"] > .sp-tree-row::before,
.sp-tree-node[style*="--sp-depth:0"] > .sp-tree-row::after { display: none; }

/* 5. Dòng "Đang tải..." của folder đang mở: khúc cua nối vào thân dọc của cha */
.sp-tree-node-loading {
    position: relative;
    padding-left: calc(var(--sp-depth) * 18px + 25px);
}
.sp-tree-node-loading::before {
    content: "";
    position: absolute;
    left: calc(var(--sp-depth) * 18px + 12.5px);
    top: 0;
    bottom: 50%;
    width: 12.5px;
    border-left: 1px solid #dbe3ec;
    border-bottom: 1px solid #dbe3ec;
    border-bottom-left-radius: 3px;
    pointer-events: none;
}

/* 6. Hover: đường nối đậm hơn một chút, không tranh sáng với nội dung */
.sp-tree-row:hover::before { background: #c9d6e4; }

/* 7. Fallback cho trình duyệt chưa hỗ trợ :has() (Chrome <105):
      luôn vẽ thân dọc, chỉ bỏ ở node cuối — chấp nhận hở nhẹ ở folder cuối đang mở */
@supports not selector(:has(*)) {
    .sp-tree-node::after { display: block; }
    .sp-tree-node:last-child::after { display: none; }
}
`;


/* ============================ gx-template.js ============================ */

// gx-template.js — base64 file Excel mẫu (chart/style gốc), tách nguyên văn từ v8.3.1
// Nạp qua @require; main script đọc window.GX_TEMPLATE_B64.

window.GX_TEMPLATE_B64 = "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";


/* ============================ gx-html.js ============================ */

// gx-html.js — HTML tĩnh cho Graph Explorer Toolkit, tách nguyên văn từ v8.3.1
// renderBody(feature): skeleton panel (.sp-loading / .sp-loading-text / .sp-result / .sp-footer)
// renderError(title, desc, icon): khối lỗi .gx-error
// Nạp qua @require; main script gọi window.GX_HTML.renderBody(this).

window.GX_HTML = {
    renderBody(feature) {
        return `<div class="sp-view sp-view-list">
    <div class="gx-loading sp-loading" style="display:none;">
        <div class="gx-spinner"></div>
        <span class="sp-loading-text">Đang chuẩn bị...</span>
    </div>
    <div class="sp-result" style="flex-grow: 1; display: flex; flex-direction: column; overflow: hidden;">
        <div style="padding: 30px; text-align:center; color:#666; font-size:13px;">Bấm nút "Tính Dung Lượng SP" ở trên để bắt đầu lấy thông tin.</div>
    </div>
    <div class="sp-footer">
        <div><span class="sp-total-label">Tổng cộng:</span> <span class="sp-total-value">0 GB</span></div>
        <div class="sp-footer-actions">
            <button class="sp-copy-btn">📋 Copy Dữ Liệu</button>
            <button class="sp-copy-dropdown-toggle">▼</button>
            <div class="sp-copy-dropdown-menu">
                <button class="sp-copy-dropdown-item" data-export="excel" title="Xuất toàn bộ cấu trúc sang Excel">📊 Xuất dữ liệu Excel (.xlsx)</button>
            </div>
        </div>
    </div>
</div>

<div class="sp-view sp-view-tree">
    <div class="sp-tree-header">
        <button class="sp-back-btn">← Quay lại danh sách Drive</button>
        <div class="sp-tree-drive-name"></div>
        <div class="sp-col-chips" style="display:none" title="Bấm để ẩn/hiện cột cho gọn màn hình">
            <span class="sp-col-chip" data-col="date">📅 Ngày</span>
            <span class="sp-col-chip" data-col="size">💾 Dung lượng</span>
            <span class="sp-col-chip" data-col="bar">📊 Bar</span>
        </div>
        <div class="sp-toolbar-sep"></div>
        <div class="sp-sort-group" title="Sắp xếp theo — bấm lại để đảo chiều tăng/giảm">
            <button type="button" class="sp-sort-chip" data-key="size">⇅ Dung lượng<span class="sp-sort-dir"></span></button>
            <button type="button" class="sp-sort-chip" data-key="date">⇅ Ngày<span class="sp-sort-dir"></span></button>
        </div>
    </div>
    <div class="gx-loading sp-tree-loading">
        <div class="gx-spinner"></div>
        <span>Đang tải cấu trúc thư mục...</span>
    </div>
    <div class="sp-tree-container">
        <div class="sp-tree-wrapper-inner"></div>
    </div>
</div>`;
    },

    renderError(title, desc, icon) {
        return `<div class="gx-error">
    <div class="gx-error-icon">${icon}</div>
    <div>
        <div class="gx-error-title">${title}</div>
        <div class="gx-error-desc">${desc}</div>
    </div>
</div>`;
    }
};


/* ============================ gx-ars.js ============================ */

// gx-ars.js — ARS & Deprovision Exporter (port nguyên văn từ userscript v5.1 của Marshal)
// Nguồn: userscript/ars-export-v5.1.user.js
// Sinh tự động bằng tools/port-ars-module.py — đừng sửa tay, sửa bản gốc (hoặc UI_PATCHES) rồi chạy lại.
// Định nghĩa: window.GX_ARS = { run(setText, win), writeLoadingPage(win), emptyDataset(), escapeHtml() }
// Nạp TRƯỚC main.js. main.js mở tab viewer rồi gọi GX_ARS.run() từ item "Xuất ARS"
// trong dropdown của nút quét SharePoint. Bản gốc tự tạo nút nổi ở góc phải — bỏ, UI do toolkit lo.

(function () {
    'use strict';

    const DEPT_EXT = "extension_cfc1948e5ec34b9c91caada0b4132301_businessCategory";

    /*************************************************
     * 1. Token Extractor
     *************************************************/
    let capturedToken = null;

    function getTokenFromMsalStorage() {
        const storages = [sessionStorage, localStorage];
        for (const storage of storages) {
            for (let i = 0; i < storage.length; i++) {
                const key = storage.key(i);
                if (key && (key.includes("accesstoken") || key.includes("token")) && key.includes("graph.microsoft.com")) {
                    try {
                        const item = JSON.parse(storage.getItem(key));
                        if (item && item.secret) return item.secret;
                    } catch (e) {}
                }
            }
        }
        return null;
    }

    const patchFetchScript = document.createElement("script");
    patchFetchScript.textContent = `
        (function() {
            const origFetch = window.fetch;
            window.fetch = async function(...args) {
                const [url, options = {}] = args;
                const headers = options.headers;
                let auth = null;
                if (headers instanceof Headers) auth = headers.get("authorization");
                else if (headers && typeof headers === "object") auth = headers.authorization || headers.Authorization;
                if (auth) {
                    const urlStr = typeof url === "string" ? url : (url && url.url) || "";
                    if (urlStr.includes("graph.microsoft.com")) {
                        window.postMessage({ type: "GE_CAPTURED_TOKEN", token: auth.replace(/^Bearer\\s+/i, "") }, "*");
                    }
                }
                return origFetch.apply(this, args);
            };
        })();
    `;
    (document.head || document.documentElement).appendChild(patchFetchScript);
    patchFetchScript.remove();

    window.addEventListener("message", (event) => {
        if (event.data && event.data.type === "GE_CAPTURED_TOKEN") {
            capturedToken = event.data.token;
        }
    });

    async function triggerSilentMeQuery() {
        const cached = getTokenFromMsalStorage();
        if (cached) { capturedToken = cached; return cached; }

        const runBtn = document.querySelector('button[aria-label="Run query"], button[title="Run query"]')
            || Array.from(document.querySelectorAll("button")).find(b => b.innerText && b.innerText.trim().toLowerCase() === "run query");
        if (runBtn) {
            runBtn.click();
            for (let i = 0; i < 20; i++) {
                await new Promise(r => setTimeout(r, 200));
                const t = capturedToken || getTokenFromMsalStorage();
                if (t) { capturedToken = t; return t; }
            }
        }
        return capturedToken || getTokenFromMsalStorage();
    }

    async function ensureToken() {
        // Ưu tiên token toolkit (main.js) đã bắt được — khỏi bắn thêm query /me
        if (window.GX_HOST && typeof window.GX_HOST.ensureToken === "function") {
            try {
                const hostToken = await window.GX_HOST.ensureToken();
                if (hostToken) { capturedToken = hostToken; return hostToken; }
            } catch (e) { /* rơi xuống cách tự bắt token */ }
        }
        const token = await triggerSilentMeQuery();
        if (token) { capturedToken = token; return token; }
        return null;
    }

    /*************************************************
     * 2. Helpers
     *************************************************/
    function formatVietnamDateTime(utc) {
        if (!utc) return "";
        const d = new Date(utc);
        if (isNaN(d.getTime())) return "";
        return new Intl.DateTimeFormat("en-GB", {
            timeZone: "Asia/Ho_Chi_Minh", year: "numeric", month: "2-digit", day: "2-digit",
            hour: "2-digit", minute: "2-digit", second: "2-digit", hour12: false
        }).format(d).replace(/,/g, "");
    }

    function checkLicenses(user) {
        const ext6 = user.onPremisesExtensionAttributes?.extensionAttribute6 || "";
        const tags = ext6.split(",").map(x => x.trim().toLowerCase());
        const hasStandard = tags.includes("e1htlnominative") || tags.includes("e1htlgeneric");
        const hasAdvance = tags.includes("e3htlnominative");
        return {
            hasAnyO365: (hasStandard || hasAdvance) ? "x" : "",
            isStandard: hasStandard ? "x" : "",
            isAdvance: hasAdvance ? "x" : ""
        };
    }

    function isDeprovisionedAccount(user) {
        const dn = (user.onPremisesDistinguishedName || "").toLowerCase();
        return dn.includes("deprovisioned by ars") || dn.includes("ou=_deprovisionedaccounts");
    }

    function hasValidImAddresses(user) {
        return Array.isArray(user.imAddresses) && user.imAddresses.length > 0;
    }

    function getDepartment(user) {
        const raw = user[DEPT_EXT];
        if (Array.isArray(raw)) {
            const joined = raw.filter(Boolean).map(x => String(x).trim()).filter(Boolean).join(", ");
            return joined || "(Chưa có bộ phận)";
        }
        const s = (raw || "").toString().trim();
        return s || "(Chưa có bộ phận)";
    }

    function calculateStatistics(users) {
        let countMail = 0, countStandard = 0, countAdvance = 0, countAnyO365 = 0;
        for (const u of users) {
            const hasMail = (u.mail || "").trim() && !(u.mail || "").toLowerCase().includes("accor.onmicrosoft.com");
            const lic = checkLicenses(u);
            if (hasMail) countMail++;
            if (lic.isStandard === "x") countStandard++;
            if (lic.isAdvance === "x") countAdvance++;
            if (lic.hasAnyO365 === "x") countAnyO365++;
        }
        return { total: users.length, hasMail: countMail, noMail: users.length - countMail,
                 isStandard: countStandard, isAdvance: countAdvance, hasAnyO365: countAnyO365 };
    }

    async function fetchAllPages(initialUrl, token, onProgress) {
        let all = [], url = initialUrl;
        while (url) {
            const response = await fetch(url, {
                headers: { "Authorization": `Bearer ${token}`, "ConsistencyLevel": "eventual" }
            });
            const data = await response.json();
            if (!response.ok || data.error) throw new Error(data.error ? data.error.message : "Graph API request failed");
            if (Array.isArray(data.value)) all.push(...data.value);
            if (onProgress) onProgress(all.length);
            url = data["@odata.nextLink"] || null;
        }
        return all;
    }

    /*************************************************
     * 3. Extraction pipeline
     *************************************************/
    async function extractUsers(exportType, onProgress) {
        const token = await ensureToken();
        if (!token) throw new Error("Chưa đăng nhập! Hãy đăng nhập tài khoản trên Graph Explorer trước.");

        const filter = exportType === "ars"
            ? `onPremisesExtensionAttributes/extensionAttribute3 eq 'HB4V5' and accountEnabled eq true`
            : `onPremisesExtensionAttributes/extensionAttribute3 eq 'HB4V5' and accountEnabled eq false`;

        const select = exportType === "deprovision"
            ? `displayName,userPrincipalName,mail,jobTitle,${DEPT_EXT},imAddresses,createdDateTime,signInSessionsValidFromDateTime,onPremisesExtensionAttributes,onPremisesDistinguishedName`
            : `displayName,userPrincipalName,mail,jobTitle,${DEPT_EXT},imAddresses,createdDateTime,onPremisesExtensionAttributes,onPremisesDistinguishedName`;

        const url = `https://graph.microsoft.com/v1.0/users?$filter=${encodeURIComponent(filter)}&$count=true&$select=${encodeURIComponent(select)}`;

        let all = await fetchAllPages(url, token, onProgress);

        if (exportType === "ars") {
            all = all.filter(u => hasValidImAddresses(u) && !isDeprovisionedAccount(u));
            all.sort((a, b) => {
                const da = a.createdDateTime ? new Date(a.createdDateTime).getTime() : Infinity;
                const db = b.createdDateTime ? new Date(b.createdDateTime).getTime() : Infinity;
                return da - db;
            });
        } else {
            all = all.filter(u => isDeprovisionedAccount(u));
            all.sort((a, b) => {
                const ta = a.signInSessionsValidFromDateTime ? new Date(a.signInSessionsValidFromDateTime).getTime() : Infinity;
                const tb = b.signInSessionsValidFromDateTime ? new Date(b.signInSessionsValidFromDateTime).getTime() : Infinity;
                if (ta === tb) {
                    const ca = a.createdDateTime ? new Date(a.createdDateTime).getTime() : Infinity;
                    const cb = b.createdDateTime ? new Date(b.createdDateTime).getTime() : Infinity;
                    return ca - cb;
                }
                return ta - tb;
            });
        }
        return all;
    }

    function emptyDataset() {
        return { headers: [], rows: [], stats: { total: 0, hasMail: 0, noMail: 0, isStandard: 0, isAdvance: 0, hasAnyO365: 0 } };
    }

    function buildDataset(users, exportType) {
        const headers = [
            "Display Name", "User Principal Name", "Mail",
            "Job Title", "Bộ phận (Business Category)",
            "Created DateTime (VN)",
            "Có License o365", "O365 Standard", "O365 Advance"
        ];
        if (exportType === "deprovision") headers.push("Ngày Deprovision (VN)");

        const rows = users.map(u => {
            const { hasAnyO365, isStandard, isAdvance } = checkLicenses(u);
            const row = {
                "Display Name": u.displayName || "",
                "User Principal Name": u.userPrincipalName || "",
                "Mail": u.mail || "",
                "Job Title": u.jobTitle || "",
                "Bộ phận (Business Category)": getDepartment(u),
                "Created DateTime (VN)": formatVietnamDateTime(u.createdDateTime),
                "Có License o365": hasAnyO365,
                "O365 Standard": isStandard,
                "O365 Advance": isAdvance
            };
            if (exportType === "deprovision") {
                row["Ngày Deprovision (VN)"] = formatVietnamDateTime(u.signInSessionsValidFromDateTime);
            }
            return row;
        });

        return { headers, rows, stats: calculateStatistics(users) };
    }

    /*************************************************
     * 4. Viewer window opener
     *************************************************/
    function writeLoadingPage(win) {
        try {
            win.document.open();
            win.document.write('<!DOCTYPE html><html><head><meta charset="utf-8"><title>Đang tải…</title></head><body style="margin:0;background:#1b1b1f;color:rgba(235,235,245,.6);font-family:Inter,-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;display:flex;align-items:center;justify-content:center;height:100vh;font-size:14px;letter-spacing:.01em;">Đang tải dữ liệu từ Graph Explorer…</body></html>');
            win.document.close();
        } catch (e) { console.error(e); }
    }

    function writeViewerToWindow(win, payload) {
        const html = buildViewerHtml(payload);
        win.document.open();
        win.document.write(html);
        win.document.close();
    }

    function escapeHtml(s) {
        return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    }

    /*************************************************
     * 5. Viewer HTML
     *************************************************/
    function buildViewerHtml(payload) {
        const json = JSON.stringify(payload).replace(/</g, "\\u003c");
        return [
            "<!DOCTYPE html>",
            "<html lang=\"vi\">",
            "<head>",
            "<meta charset=\"utf-8\">",
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">",
            "<title>ARS &amp; Deprovision — Data Viewer</title>",
            '<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js" async onerror="window.__XLSX_FAILED=true"><\/script>',
            "<style>",
            VIEWER_CSS,
            "</style>",
            '<script>try{if(localStorage.getItem("ars-viewer-theme")!=="light")document.documentElement.classList.add("dark")}catch(e){document.documentElement.classList.add("dark")}<\/script>',
            "</head>",
            "<body>",
            "<header class=\"VPNav\">",
            "  <div class=\"VPNavBar\">",
            "    <a class=\"VPNavBar-title\" href=\"#top\">",
            "      <span class=\"VPLogo\" aria-hidden=\"true\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.2\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M4 4.5l8 15 8-15\"/></svg></span>",
            "      <span class=\"VPNavBar-title-text\">ARS <span class=\"VPNavBar-amp\">&amp;</span> Deprovision</span>",
            "      <span class=\"VPBadge\">viewer</span>",
            "    </a>",
            "    <nav class=\"VPNavBar-links\" aria-label=\"Điều hướng\">",
            "      <a class=\"VPNavBar-link\" href=\"#overview\">Tổng quan</a>",
            "      <a class=\"VPNavBar-link active\" href=\"#data\">Dữ liệu</a>",
            "    </nav>",
            "    <div class=\"VPNavBar-actions\">",
            "      <button id=\"btn-layout\" class=\"VPNavIconBtn\" type=\"button\" aria-pressed=\"false\"",
            "        title=\"Thanh bên: ngang / dọc (Ctrl+B)\" aria-label=\"Đổi bố cục thanh bên\">",
            "        <svg class=\"ico-top\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"",
            "          stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><rect x=\"3\" y=\"4\" width=\"18\" height=\"16\" rx=\"2\"/><path d=\"M3 9h18\"/></svg>",
            "        <svg class=\"ico-side\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"",
            "          stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><rect x=\"3\" y=\"4\" width=\"18\" height=\"16\" rx=\"2\"/><path d=\"M9 4v16\"/></svg>",
            "      </button>",
            "      <button id=\"theme-toggle\" class=\"VPSwitch\" type=\"button\" role=\"switch\" aria-checked=\"false\" aria-label=\"Chuyển giao diện sáng / tối\">",
            "        <span class=\"VPSwitch-check\">",
            "          <span class=\"VPSwitch-icon VPSwitch-icon--sun\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\"><circle cx=\"12\" cy=\"12\" r=\"4\"/><path d=\"M12 2v2M12 20v2M2 12h2M20 12h2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M19.1 4.9l-1.4 1.4M6.3 17.7l-1.4 1.4\"/></svg></span>",
            "          <span class=\"VPSwitch-icon VPSwitch-icon--moon\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linejoin=\"round\"><path d=\"M21 12.8A9 9 0 1111.2 3a7 7 0 009.8 9.8z\"/></svg></span>",
            "        </span>",
            "      </button>",
            "      <button id=\"btn-export\" class=\"VPButton VPButton-brand\" type=\"button\">Xuất Excel</button>",
            "    </div>",
            "  </div>",
            "</header>",
            "<div class=\"VPLayout\" id=\"top\">",
            "  <aside class=\"VPSidebar\">",
            "    <nav class=\"VPSidebar-nav\" aria-label=\"Bộ dữ liệu và bộ lọc\">",
            "      <div class=\"VPSidebar-group\">",
            "        <p class=\"VPSidebar-group-title\">Bộ dữ liệu</p>",
            "        <div class=\"VPSidebar-items\" id=\"tabs\" role=\"tablist\" aria-label=\"Datasets\"></div>",
            "      </div>",
            "      <div class=\"VPSidebar-group\">",
            "        <div class=\"VPFilters\" id=\"filters\"></div>",
            "      </div>",
            "    </nav>",
            "  </aside>",
            "  <main class=\"VPContent\">",
            "    <div class=\"VPPage\">",
            "      <section id=\"overview\">",
            "        <h1 class=\"VPPage-title\">Danh sách tài khoản</h1>",
            "        <p class=\"VPPage-lead\">Dữ liệu Active User &amp; Deprovision User lấy trực tiếp từ Microsoft Graph Explorer, kèm tìm kiếm, bộ lọc, sắp xếp và xuất Excel 3 sheet.</p>",
            "        <div class=\"VPStats\" id=\"stats\">",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Tổng tài khoản</span><span class=\"VPStat-value\" id=\"stat-total\">0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Đang hiển thị</span><span class=\"VPStat-value\" id=\"stat-matching\">0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Có Mail</span><span class=\"VPStat-value\" id=\"stat-mail\">0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Standard / Advance</span><span class=\"VPStat-value\" id=\"stat-lic\">0 / 0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Ngày xuất</span><span class=\"VPStat-value VPStat-value--sm\" id=\"stat-time\">—</span></div>",
            "        </div>",
            "      </section>",
            "      <section id=\"data\">",
            "        <h2 class=\"VPPage-h2\">Tra cứu</h2>",
            "        <div class=\"VPSearch\">",
            "          <span class=\"VPSearch-icon\" aria-hidden=\"true\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\"><circle cx=\"11\" cy=\"11\" r=\"7\"/><path d=\"M20 20l-3.6-3.6\"/></svg></span>",
            "          <label for=\"search\" class=\"sr-only\">Tìm kiếm tất cả các cột</label>",
            "          <input id=\"search\" type=\"search\" placeholder=\"Tìm kiếm tên, UPN, mail, bộ phận…\" autocomplete=\"off\" spellcheck=\"false\">",
            "          <kbd class=\"VPSearch-kbd\">Ctrl K</kbd>",
            "        </div>",
            "        <section id=\"empty-state\" class=\"VPEmpty\" hidden>",
            "          <div class=\"VPCustomBlock VPCustomBlock--warning\">",
            "            <p class=\"VPCustomBlock-title\">Chưa có dữ liệu nhân viên</p>",
            "            <p class=\"VPCustomBlock-body\">Bấm mũi tên ▼ cạnh nút quét SharePoint rồi chọn Xuất ARS.</p>",
            "          </div>",
            "        </section>",
            "        <section id=\"table-section\" class=\"VPTableCard\" hidden>",
            "          <div class=\"VPTableBar\">",
            "            <button id=\"btn-columns\" class=\"VPButton VPButton-alt\" type=\"button\"",
            "              aria-haspopup=\"true\" aria-expanded=\"false\" title=\"Ẩn / hiện cột của bảng\">Cột</button>",
            "          </div>",
            "          <div class=\"VPTableScroll\">",
            "            <table id=\"data-table\"><thead id=\"thead\"></thead><tbody id=\"tbody\"></tbody></table>",
            "          </div>",
            "        </section>",
            "      </section>",
            "    </div>",
            "  </main>",
            "</div>",
            "            <div id=\"cols-menu\" class=\"VPColsMenu\" role=\"menu\" aria-label=\"Ẩn/hiện cột\"></div>",
            "<div id=\"toast\" class=\"VPToast\" role=\"status\" aria-live=\"polite\" hidden></div>",
            '<script id="payload" type="application/json">' + json + '<\/script>',
            "<script>",
            VIEWER_JS,
            '<\/script>',
            "</body>",
            "</html>",
        ].join('\n');
    }

    /*************************************************
     * 6. Combined export handler
     *************************************************/
    async function handleExportAll(setText, win) {
        setText("⏳ Đang kiểm tra token…");
        const token = await ensureToken();
        if (!token) throw new Error("Chưa đăng nhập! Hãy đăng nhập tài khoản trên Graph Explorer trước.");

        const errors = [];
        let arsDs = null, deproDs = null;

        try {
            setText("⏳ Đang tải Active User…");
            const ars = await extractUsers("ars", n => setText(`⏳ ARS: ${n} users…`));
            arsDs = buildDataset(ars, "ars");
        } catch (e) {
            console.error("ARS export failed:", e);
            errors.push({ type: "ars", message: e.message || String(e) });
        }

        try {
            setText("⏳ Đang tải Deprovision User…");
            const depro = await extractUsers("deprovision", n => setText(`⏳ Deprovision: ${n} users…`));
            deproDs = buildDataset(depro, "deprovision");
        } catch (e) {
            console.error("Deprovision export failed:", e);
            errors.push({ type: "deprovision", message: e.message || String(e) });
        }

        if (!arsDs && !deproDs) {
            throw new Error(errors.map(e => e.message).join(" | ") || "Không tải được dữ liệu.");
        }

        setText("⏳ Đang mở viewer…");
        const payload = {
            exportType: "combined",
            datasets: {
                ars: arsDs || emptyDataset(),
                deprovision: deproDs || emptyDataset()
            },
            errors,
            extractedAt: Date.now()
        };
        writeViewerToWindow(win, payload);
        return {
            arsCount: arsDs ? arsDs.rows.length : 0,
            deproCount: deproDs ? deproDs.rows.length : 0
        };
    }


    /*************************************************
     * 7. Viewer CSS (dark mode mặc định)
     *************************************************/
    const VIEWER_CSS = [
        ":root{",
        "  --vp-font-family-base:\"Inter var\",\"Inter\",-apple-system,BlinkMacSystemFont,\"Segoe UI\",Roboto,\"Helvetica Neue\",Arial,\"Noto Sans\",sans-serif;",
        "  --vp-font-family-mono:ui-monospace,SFMono-Regular,Menlo,Monaco,Consolas,\"Liberation Mono\",\"Courier New\",monospace;",
        "  --vp-nav-height:64px;",
        "  --vp-sidebar-width:272px;",
        "  --vp-layout-max-width:1440px;",
        "  --vp-c-white:#ffffff;",
        "  --vp-c-bg:#ffffff;",
        "  --vp-c-bg-alt:#f6f6f7;",
        "  --vp-c-bg-soft:#f6f6f7;",
        "  --vp-c-bg-elv:#ffffff;",
        "  --vp-c-text-1:#213547;",
        "  --vp-c-text-2:rgba(60,60,67,.78);",
        "  --vp-c-text-3:rgba(60,60,67,.56);",
        "  --vp-c-divider:#e2e2e3;",
        "  --vp-c-border:#c2c2c4;",
        "  --vp-c-gutter:#e2e2e3;",
        "  --vp-c-brand-1:#3451b2;",
        "  --vp-c-brand-2:#3a5ccc;",
        "  --vp-c-brand-3:#5672cd;",
        "  --vp-c-brand-soft:rgba(100,126,234,.14);",
        "  --vp-c-danger-1:#d5393e;",
        "  --vp-c-danger-soft:rgba(244,63,94,.14);",
        "  --vp-c-warning-1:#a15c00;",
        "  --vp-c-warning-soft:rgba(234,179,8,.14);",
        "  --vp-button-brand-bg:#3451b2;",
        "  --vp-button-brand-hover-bg:#3a5ccc;",
        "  --vp-button-brand-text:#ffffff;",
        "  --vp-shadow-1:0 1px 2px rgba(0,0,0,.04),0 1px 2px rgba(0,0,0,.06);",
        "  --vp-shadow-2:0 3px 12px rgba(0,0,0,.07),0 1px 4px rgba(0,0,0,.07);",
        "  --vp-shadow-3:0 12px 32px rgba(0,0,0,.1),0 2px 6px rgba(0,0,0,.08);",
        "  --vp-nav-bg:rgba(255,255,255,.82);",
        "}",
        "html.dark{",
        "  --vp-c-bg:#1b1b1f;",
        "  --vp-c-bg-alt:#161618;",
        "  --vp-c-bg-soft:#202127;",
        "  --vp-c-bg-elv:#202127;",
        "  --vp-c-text-1:rgba(255,255,245,.86);",
        "  --vp-c-text-2:rgba(235,235,245,.6);",
        "  --vp-c-text-3:rgba(235,235,245,.52);",
        "  --vp-c-divider:#2e2e32;",
        "  --vp-c-border:#3c3f44;",
        "  --vp-c-gutter:#000000;",
        "  --vp-c-brand-1:#a8b1ff;",
        "  --vp-c-brand-2:#5c73e7;",
        "  --vp-c-brand-3:#3e63dd;",
        "  --vp-c-brand-soft:rgba(100,126,234,.16);",
        "  --vp-c-danger-1:#f66f7e;",
        "  --vp-c-danger-soft:rgba(244,63,94,.16);",
        "  --vp-c-warning-1:#e2b340;",
        "  --vp-c-warning-soft:rgba(234,179,8,.16);",
        "  --vp-button-brand-bg:#3e63dd;",
        "  --vp-button-brand-hover-bg:#5c73e7;",
        "  --vp-button-brand-text:#ffffff;",
        "  --vp-shadow-2:0 3px 12px rgba(0,0,0,.4),0 1px 4px rgba(0,0,0,.3);",
        "  --vp-shadow-3:0 12px 32px rgba(0,0,0,.5),0 2px 6px rgba(0,0,0,.4);",
        "  --vp-nav-bg:rgba(27,27,31,.82);",
        "  color-scheme:dark;",
        "}",
        "*{box-sizing:border-box}",
        "html,body{margin:0;padding:0}",
        "html{scroll-behavior:smooth;scroll-padding-top:calc(var(--vp-nav-height) + 16px)}",
        "body{font-family:var(--vp-font-family-base);font-size:15px;line-height:1.6;color:var(--vp-c-text-1);background:var(--vp-c-bg);-webkit-font-smoothing:antialiased;-moz-osx-font-smoothing:grayscale}",
        "a{color:var(--vp-c-brand-1);text-decoration:none}",
        "a:hover{color:var(--vp-c-brand-2)}",
        ".sr-only{position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap;border:0}",
        "",
        "/* ---------- nav bar ---------- */",
        ".VPNav{position:sticky;top:0;z-index:30;height:var(--vp-nav-height);background:var(--vp-nav-bg);backdrop-filter:saturate(180%) blur(12px);-webkit-backdrop-filter:saturate(180%) blur(12px);border-bottom:1px solid var(--vp-c-divider)}",
        ".VPNavBar{max-width:var(--vp-layout-max-width);height:100%;margin:0 auto;padding:0 32px;display:flex;align-items:center;gap:16px}",
        ".VPNavBar-title{display:flex;align-items:center;gap:10px;font-size:15px;font-weight:600;color:var(--vp-c-text-1);letter-spacing:-.01em}",
        ".VPNavBar-title:hover{color:var(--vp-c-text-1)}",
        ".VPLogo{display:inline-flex;align-items:center;justify-content:center;width:26px;height:26px;border-radius:7px;background:var(--vp-c-brand-soft);color:var(--vp-c-brand-1)}",
        ".VPLogo svg{width:16px;height:16px;display:block}",
        ".VPNavBar-amp{color:var(--vp-c-brand-1);font-weight:500;padding:0 1px}",
        ".VPBadge{display:inline-flex;align-items:center;height:20px;padding:0 8px;border-radius:10px;font-size:11px;font-weight:600;letter-spacing:.02em;background:var(--vp-c-brand-soft);color:var(--vp-c-brand-1)}",
        ".VPNavBar-links{display:flex;align-items:center;gap:4px;margin-left:12px}",
        ".VPNavBar-link{padding:6px 10px;border-radius:8px;font-size:14px;font-weight:500;color:var(--vp-c-text-2);transition:color .2s,background-color .2s}",
        ".VPNavBar-link:hover{color:var(--vp-c-text-1);background:var(--vp-c-bg-soft)}",
        ".VPNavBar-link.active{color:var(--vp-c-text-1)}",
        ".VPNavBar-actions{margin-left:auto;display:flex;align-items:center;gap:12px}",
        "",
        "/* ---------- buttons ---------- */",
        ".VPButton{display:inline-flex;align-items:center;justify-content:center;height:38px;padding:0 20px;border-radius:20px;border:1px solid transparent;font-family:inherit;font-size:14px;font-weight:600;line-height:1;cursor:pointer;white-space:nowrap;transition:background-color .2s,border-color .2s,color .2s,opacity .2s}",
        ".VPButton:disabled{opacity:.55;cursor:default}",
        ".VPButton-brand{background:var(--vp-button-brand-bg);border-color:var(--vp-button-brand-bg);color:var(--vp-button-brand-text);box-shadow:var(--vp-shadow-1)}",
        ".VPButton-brand:hover:not(:disabled){background:var(--vp-button-brand-hover-bg);border-color:var(--vp-button-brand-hover-bg)}",
        ".VPButton-alt{background:var(--vp-c-bg-alt);border-color:var(--vp-c-divider);color:var(--vp-c-text-1)}",
        ".VPButton-alt:hover:not(:disabled){border-color:var(--vp-c-border);background:var(--vp-c-bg-soft)}",
        "",
        "/* ---------- appearance switch ---------- */",
        ".VPSwitch{position:relative;width:40px;height:22px;padding:0;border:1px solid var(--vp-c-divider);border-radius:11px;background:var(--vp-c-bg-alt);cursor:pointer;transition:border-color .25s,background-color .25s}",
        ".VPSwitch:hover{border-color:var(--vp-c-border)}",
        ".VPSwitch-check{position:absolute;top:1px;left:1px;width:18px;height:18px;border-radius:50%;background:#ffffff;box-shadow:0 1px 3px rgba(0,0,0,.25);display:flex;align-items:center;justify-content:center;transition:transform .25s cubic-bezier(.4,0,.2,1)}",
        "html.dark .VPSwitch-check{transform:translateX(18px)}",
        ".VPSwitch-icon{position:absolute;display:flex;align-items:center;justify-content:center;color:#4b4b52;transition:opacity .2s}",
        ".VPSwitch-icon svg{width:12px;height:12px;display:block}",
        ".VPSwitch-icon--moon{opacity:0}",
        "html.dark .VPSwitch-icon--sun{opacity:0}",
        "html.dark .VPSwitch-icon--moon{opacity:1}",
        "",
        "/* ---------- layout ---------- */",
        ".VPLayout{max-width:var(--vp-layout-max-width);margin:0 auto;display:flex;align-items:flex-start}",
        ".VPSidebar{position:sticky;top:var(--vp-nav-height);width:var(--vp-sidebar-width);flex:0 0 var(--vp-sidebar-width);height:calc(100vh - var(--vp-nav-height));overflow-y:auto;padding:32px 24px 48px 32px;border-right:1px solid var(--vp-c-divider)}",
        ".VPSidebar-nav{display:flex;flex-direction:column;gap:28px}",
        ".VPSidebar-group-head{display:flex;align-items:center;justify-content:space-between;gap:8px}",
        ".VPSidebar-group-title{margin:0 0 8px;padding:0 12px;font-size:12px;font-weight:700;letter-spacing:.02em;text-transform:uppercase;color:var(--vp-c-text-2)}",
        ".VPSidebar-group-head .VPSidebar-group-title{margin-bottom:0}",
        ".VPSidebar-reset{border:none;background:none;padding:0 12px 0 0;font-family:inherit;font-size:12px;font-weight:600;color:var(--vp-c-brand-1);cursor:pointer}",
        ".VPSidebar-reset:hover{color:var(--vp-c-brand-2);text-decoration:underline}",
        ".VPSidebar-items{display:flex;flex-direction:column;gap:2px;margin-top:8px}",
        ".VPSidebar-item{display:flex;align-items:center;justify-content:space-between;gap:8px;width:100%;padding:7px 12px;border:none;border-radius:8px;background:none;font-family:inherit;font-size:14px;font-weight:500;line-height:1.5;color:var(--vp-c-text-2);text-align:left;cursor:pointer;transition:color .2s,background-color .2s}",
        ".VPSidebar-item:hover{color:var(--vp-c-text-1);background:var(--vp-c-bg-soft)}",
        ".VPSidebar-item.active{color:var(--vp-c-brand-1);background:var(--vp-c-brand-soft);font-weight:600}",
        ".VPSidebar-item.errored{color:var(--vp-c-danger-1)}",
        ".VPSidebar-badge{flex:0 0 auto;min-width:22px;padding:1px 7px;border-radius:10px;background:var(--vp-c-bg-soft);color:var(--vp-c-text-3);font-size:11px;font-weight:600;font-variant-numeric:tabular-nums;text-align:center}",
        ".VPSidebar-item:hover .VPSidebar-badge{background:var(--vp-c-bg-alt);color:var(--vp-c-text-2)}",
        ".VPSidebar-item.active .VPSidebar-badge{background:var(--vp-c-bg-elv);color:var(--vp-c-brand-1)}",
        ".VPSidebar-item.errored .VPSidebar-badge{background:var(--vp-c-danger-soft);color:var(--vp-c-danger-1)}",
        ".VPSidebar-note{margin:8px 0 0;padding:0 12px;font-size:12.5px;line-height:1.6;color:var(--vp-c-text-2)}",
        ".VPFilters{display:flex;flex-direction:column;gap:14px;margin-top:10px;padding:0 4px}",
        ".VPFilter{display:flex;flex-direction:column;gap:5px}",
        ".VPFilter-label{padding:0 8px;font-size:12px;font-weight:500;color:var(--vp-c-text-2)}",
        ".VPFilter-control{width:100%;height:34px;padding:0 10px;font-family:inherit;font-size:13px;color:var(--vp-c-text-1);background:var(--vp-c-bg-alt);border:1px solid var(--vp-c-divider);border-radius:8px;outline:none;transition:border-color .2s,box-shadow .2s;appearance:none}",
        "select.VPFilter-control{background-image:linear-gradient(45deg,transparent 50%,var(--vp-c-text-3) 50%),linear-gradient(135deg,var(--vp-c-text-3) 50%,transparent 50%);background-position:calc(100% - 15px) 15px,calc(100% - 10px) 15px;background-size:5px 5px,5px 5px;background-repeat:no-repeat;padding-right:26px}",
        ".VPFilter-control:focus{border-color:var(--vp-c-brand-1);box-shadow:0 0 0 3px var(--vp-c-brand-soft)}",
        "",
        "/* ---------- content ---------- */",
        ".VPContent{flex:1 1 auto;min-width:0}",
        ".VPPage{max-width:none;padding:40px 48px 96px}",
        ".VPPage-title{margin:0 0 10px;font-size:32px;line-height:1.25;font-weight:600;letter-spacing:-.02em;color:var(--vp-c-text-1)}",
        ".VPPage-lead{margin:0 0 28px;max-width:44em;font-size:16px;line-height:1.7;color:var(--vp-c-text-2)}",
        ".VPPage-h2{margin:40px 0 16px;padding-top:24px;border-top:1px solid var(--vp-c-divider);font-size:20px;line-height:1.4;font-weight:600;letter-spacing:-.01em;color:var(--vp-c-text-1)}",
        ".VPStats{display:grid;grid-template-columns:repeat(auto-fit,minmax(168px,1fr));gap:12px}",
        ".VPStat{display:flex;flex-direction:column;justify-content:space-between;gap:10px;min-height:96px;padding:18px 20px;border-radius:12px;border:1px solid var(--vp-c-bg-soft);background:var(--vp-c-bg-soft)}",
        ".VPStat-label{font-size:12px;font-weight:600;letter-spacing:.02em;text-transform:uppercase;color:var(--vp-c-text-2)}",
        ".VPStat-value{font-size:26px;line-height:1.2;font-weight:600;font-variant-numeric:tabular-nums;letter-spacing:-.01em;color:var(--vp-c-text-1)}",
        ".VPStat-value--sm{font-size:14px;line-height:1.4;font-weight:500;color:var(--vp-c-text-2)}",
        "",
        "/* ---------- search ---------- */",
        ".VPSearch{position:relative;display:flex;align-items:center;margin:0 0 20px}",
        ".VPSearch-icon{position:absolute;left:14px;display:flex;color:var(--vp-c-text-3);pointer-events:none}",
        ".VPSearch-icon svg{width:15px;height:15px;display:block}",
        ".VPSearch input{width:100%;height:44px;padding:0 72px 0 40px;font-family:inherit;font-size:14px;color:var(--vp-c-text-1);background:var(--vp-c-bg-alt);border:1px solid var(--vp-c-divider);border-radius:10px;outline:none;transition:border-color .2s,box-shadow .2s}",
        ".VPSearch input::placeholder{color:var(--vp-c-text-3)}",
        ".VPSearch input:focus{border-color:var(--vp-c-brand-1);box-shadow:0 0 0 3px var(--vp-c-brand-soft)}",
        ".VPSearch-kbd{position:absolute;right:12px;display:inline-flex;align-items:center;height:22px;padding:0 7px;border:1px solid var(--vp-c-divider);border-radius:6px;background:var(--vp-c-bg-elv);font-family:var(--vp-font-family-mono);font-size:11px;color:var(--vp-c-text-3);pointer-events:none}",
        "",
        "/* ---------- table ---------- */",
        ".VPTableCard{border:1px solid var(--vp-c-divider);border-radius:12px;background:var(--vp-c-bg);overflow:hidden;box-shadow:var(--vp-shadow-1)}",
        ".VPTableScroll{overflow:auto;max-height:calc(100vh - 300px);min-height:240px}",
        "table{width:100%;border-collapse:collapse;font-size:14px}",
        "thead th{position:sticky;top:0;z-index:2;padding:10px 14px;background:var(--vp-c-bg-soft);border-bottom:1px solid var(--vp-c-divider);text-align:left;font-size:12px;font-weight:600;letter-spacing:.01em;color:var(--vp-c-text-2);white-space:normal;min-width:112px;max-width:220px;line-height:1.4;cursor:pointer;user-select:none;transition:color .2s,background-color .2s}",
        "thead th:hover{color:var(--vp-c-text-1);background:var(--vp-c-bg-alt)}",
        "thead th[aria-sort]{color:var(--vp-c-brand-1)}",
        "thead th .sort-indicator{margin-left:6px;font-size:9px;color:var(--vp-c-brand-1)}",
        "thead th .sort-hint{margin-left:6px;font-size:10px;color:var(--vp-c-text-3);opacity:.6;transition:opacity .2s}",
        "thead th:hover .sort-hint{opacity:1;color:var(--vp-c-text-2)}",
        "tbody td{padding:10px 14px;border-bottom:1px solid var(--vp-c-divider);white-space:nowrap;vertical-align:top;color:var(--vp-c-text-1)}",
        "tbody tr{transition:background-color .15s}",
        "tbody tr:hover{background:var(--vp-c-bg-soft)}",
        "tbody tr:last-child td{border-bottom:none}",
        "td.is-empty{color:var(--vp-c-text-3)}",
        ".no-matches{padding:48px 20px;text-align:center;font-size:14px;color:var(--vp-c-text-2)}",
        "",
        "/* ---------- custom blocks ---------- */",
        ".VPEmpty{margin-top:4px}",
        ".VPCustomBlock{padding:16px 20px;border-radius:8px;border:1px solid transparent;background:var(--vp-c-bg-soft)}",
        ".VPCustomBlock--warning{border-color:var(--vp-c-warning-1);background:var(--vp-c-warning-soft)}",
        ".VPCustomBlock-title{margin:0 0 4px;font-size:15px;font-weight:600;color:var(--vp-c-text-1)}",
        ".VPCustomBlock-body{margin:0;font-size:14px;line-height:1.6;color:var(--vp-c-text-2)}",
        ".VPFooter{margin-top:56px;padding-top:24px;border-top:1px solid var(--vp-c-divider)}",
        ".VPFooter-line{margin:0;font-size:13px;color:var(--vp-c-text-2)}",
        ".VPFooter-muted{margin-top:4px;color:var(--vp-c-text-3)}",
        "",
        "/* ---------- scrollbars ---------- */",
        ".VPTableScroll,.VPSidebar{scrollbar-width:thin;scrollbar-color:var(--vp-c-border) transparent}",
        ".VPTableScroll::-webkit-scrollbar,.VPSidebar::-webkit-scrollbar{width:8px;height:8px}",
        ".VPTableScroll::-webkit-scrollbar-track,.VPSidebar::-webkit-scrollbar-track{background:transparent}",
        ".VPTableScroll::-webkit-scrollbar-thumb,.VPSidebar::-webkit-scrollbar-thumb{background:var(--vp-c-divider);border-radius:8px}",
        ".VPTableScroll::-webkit-scrollbar-thumb:hover,.VPSidebar::-webkit-scrollbar-thumb:hover{background:var(--vp-c-border)}",
        "",
        "/* ---------- toast ---------- */",
        ".VPToast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);z-index:60;padding:10px 18px;border-radius:10px;border:1px solid var(--vp-c-divider);background:var(--vp-c-bg-elv);color:var(--vp-c-text-1);font-size:13px;font-weight:500;box-shadow:var(--vp-shadow-3)}",
        "",
        "        /* ---------- layout: sidebar ngang trên (mặc định) / dọc ---------- */",
        "        .VPLayout{flex-direction:column;align-items:stretch}",
        "        .VPSidebar{position:static;width:auto;flex:0 0 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:14px 32px;overflow:visible}",
        "        .VPSidebar-nav{flex-direction:row;flex-wrap:wrap;align-items:flex-start;gap:28px}",
        "        .VPSidebar-items{flex-direction:row;flex-wrap:wrap;margin-top:0}",
        "        .VPSidebar-item{width:auto}",
        "        .VPFilters{flex-direction:row;flex-wrap:wrap;gap:14px;margin-top:0}",
        "        .VPFilter{flex:0 1 200px;min-width:160px}",
        "        .VPPage{padding-top:24px}",
        "        .VPTableScroll{max-height:calc(100vh - 250px)}",
        "        html.layout-side .VPLayout{flex-direction:row;align-items:flex-start}",
        "        html.layout-side .VPSidebar{position:sticky;top:var(--vp-nav-height);width:var(--vp-sidebar-width);flex:0 0 var(--vp-sidebar-width);height:calc(100vh - var(--vp-nav-height));overflow-y:auto;padding:32px 24px 48px 32px;border-right:1px solid var(--vp-c-divider);border-bottom:none}",
        "        html.layout-side .VPSidebar-nav{flex-direction:column;align-items:stretch;gap:28px}",
        "        html.layout-side .VPSidebar-items{flex-direction:column;margin-top:8px}",
        "        html.layout-side .VPSidebar-item{width:100%}",
        "        html.layout-side .VPFilters{flex-direction:column;gap:14px}",
        "        html.layout-side .VPFilter{flex:1 1 auto}",
        "        html.layout-side .VPPage{padding-top:40px}",
        "        html.layout-side .VPTableScroll{max-height:calc(100vh - 300px)}",
        "        /* ---------- nút đổi layout + popover cột ---------- */",
        "        .VPNavIconBtn{width:32px;height:32px;display:inline-flex;align-items:center;justify-content:center;border:1px solid var(--vp-c-divider);border-radius:8px;background:transparent;color:var(--vp-c-text-2);cursor:pointer;transition:color .2s,border-color .2s,background-color .2s}",
        "        .VPNavIconBtn:hover{color:var(--vp-c-text-1);border-color:var(--vp-c-border);background:var(--vp-c-bg-alt)}",
        "        .VPNavIconBtn svg{width:16px;height:16px}",
        "        .VPNavIconBtn .ico-side{display:none}",
        "        html.layout-side .VPNavIconBtn .ico-top{display:none}",
        "        html.layout-side .VPNavIconBtn .ico-side{display:block}",
        "        .VPTableBar{display:flex;justify-content:flex-end;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid var(--vp-c-divider)}",
        "        .VPTableBar .VPButton{height:30px;padding:0 12px;border-radius:8px;font-size:13px}",
        "        .VPColsMenu{position:fixed;z-index:60;min-width:250px;max-height:60vh;overflow:auto;padding:6px;border:1px solid var(--vp-c-divider);border-radius:10px;background:var(--vp-c-bg-elv);box-shadow:var(--vp-shadow-3);display:none}",
        "        .VPColsMenu.show{display:block}",
        "        .VPColsItem{display:flex;align-items:center;gap:8px;padding:6px 8px;border-radius:6px;font-size:13px;color:var(--vp-c-text-1);cursor:pointer}",
        "        .VPColsItem:hover{background:var(--vp-c-bg-soft)}",
        "        .VPColsItem input{accent-color:var(--vp-c-brand-1);margin:0}",
        "        .VPColsFoot{display:flex;gap:6px;margin-top:4px;padding-top:6px;border-top:1px solid var(--vp-c-divider)}",
        "        .VPColsAction{flex:1;padding:6px 8px;border:none;border-radius:6px;background:none;font-family:inherit;font-size:12px;font-weight:600;color:var(--vp-c-brand-1);cursor:pointer}",
        "        .VPColsAction:hover{background:var(--vp-c-brand-soft)}",
        "        .is-col-hidden{display:none!important}",
        "        table.is-fit{table-layout:fixed;width:100%}",
        "        table.is-fit th,table.is-fit td{max-width:none;overflow:hidden;text-overflow:ellipsis}",
        "        @media(max-width:960px){",
        "          html.layout-side .VPLayout{flex-direction:column;align-items:stretch}",
        "          html.layout-side .VPSidebar{position:static;width:auto;flex:0 0 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:20px 20px 16px;overflow:visible}",
        "          html.layout-side .VPSidebar-nav{flex-direction:row;flex-wrap:wrap;gap:18px}",
        "          html.layout-side .VPSidebar-items{flex-direction:row;margin-top:0}",
        "          html.layout-side .VPSidebar-item{width:auto}",
        "          html.layout-side .VPFilters{flex-direction:row}",
        "          .VPNavIconBtn{display:none}",
        "        }",
        "@media(max-width:960px){",
        "  .VPNavBar{padding:0 20px}",
        "  .VPNavBar-links{display:none}",
        "  .VPSidebar{position:static;width:auto;flex:1 1 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:20px 20px 16px;overflow:visible}",
        "  .VPSidebar-nav{gap:18px}",
        "  .VPSidebar-items{flex-direction:row;flex-wrap:wrap}",
        "  .VPSidebar-item{width:auto}",
        "  .VPSidebar-group--note{display:none}",
        "  .VPFilters{flex-direction:row;flex-wrap:wrap;padding:0}",
        "  .VPFilter{flex:1 1 160px}",
        "  .VPLayout{flex-direction:column;align-items:stretch}",
        "  .VPPage{max-width:none;padding:28px 20px 72px}",
        "  .VPPage-title{font-size:26px}",
        "  .VPTableScroll{max-height:calc(100vh - 380px)}",
        "}",
        "@media(max-width:640px){",
        "  .VPNavBar-title-text{font-size:14px}",
        "  .VPBadge{display:none}",
        "  .VPStats{grid-template-columns:repeat(auto-fit,minmax(140px,1fr))}",
        "  .VPStat{padding:14px 16px}",
        "  .VPStat-value{font-size:22px}",
        "  .VPSearch-kbd{display:none}",
        "  .VPSearch input{padding-right:16px}",
        "}"
    ].join('\n');

    /*************************************************
     * 9. Viewer JS (per-tab, Excel 2 sheet, no pagination, no banner)
     *************************************************/
    const VIEWER_JS = [
        "(function () {",
        "  \"use strict\";",
        "  var PAYLOAD = JSON.parse(document.getElementById(\"payload\").textContent);",
        "  var MAX_SELECT = 60;",
        "  var THEME_KEY = \"ars-viewer-theme\";",
        "  var tabStates = {};",
        "  var activeTab = \"ars\";",
        "  var state = null;",
        "  var view = [];",
        "  var els = {};",
        "  var searchTimer = null;",
        "",
        "  document.addEventListener(\"DOMContentLoaded\", init);",
        "",
        "  function createTabState(key, dataset, error) {",
        "    dataset = dataset || {};",
        "    return {",
        "      key: key,",
        "      headers: dataset.headers || [],",
        "      rows: dataset.rows || [],",
        "      stats: dataset.stats || { total: 0, hasMail: 0, noMail: 0, isStandard: 0, isAdvance: 0, hasAnyO365: 0 },",
        "      search: \"\",",
        "      filters: {},",
        "      filterDefs: [],",
        "      sortHeader: null,",
        "      sortDir: 1,",
        "      error: error || null",
        "    };",
        "  }",
        "",
        "  /* ---------- layout thanh bên: ngang (mặc định) / dọc ---------- */",
        "  var LAYOUT_KEY = \"ars-viewer-layout\";",
        "  ",
        "  function initLayout() {",
        "    var mode = \"top\";",
        "    try { if (localStorage.getItem(LAYOUT_KEY) === \"side\") mode = \"side\"; } catch (e) {}",
        "    applyLayout(mode);",
        "    if (els.layoutBtn) {",
        "      els.layoutBtn.addEventListener(\"click\", function () {",
        "        applyLayout(document.documentElement.classList.contains(\"layout-side\") ? \"top\" : \"side\");",
        "      });",
        "    }",
        "    document.addEventListener(\"keydown\", function (ev) {",
        "      if (!(ev.ctrlKey || ev.metaKey) || ev.altKey) return;",
        "      if (ev.key !== \"b\" && ev.key !== \"B\") return;",
        "      ev.preventDefault();",
        "      applyLayout(document.documentElement.classList.contains(\"layout-side\") ? \"top\" : \"side\");",
        "    });",
        "  }",
        "  ",
        "  function applyLayout(mode) {",
        "    var side = mode === \"side\";",
        "    document.documentElement.classList.toggle(\"layout-side\", side);",
        "    if (els.layoutBtn) {",
        "      els.layoutBtn.setAttribute(\"aria-pressed\", side ? \"true\" : \"false\");",
        "      els.layoutBtn.title = side",
        "        ? \"Thanh bên: dọc — bấm để chuyển ngang (Ctrl+B)\"",
        "        : \"Thanh bên: ngang — bấm để chuyển dọc (Ctrl+B)\";",
        "    }",
        "    try { localStorage.setItem(LAYOUT_KEY, side ? \"side\" : \"top\"); } catch (e) {}",
        "  }",
        "  ",
        "  /* ---------- ẩn / hiện cột của bảng ---------- */",
        "  var COLS_KEY = \"ars-viewer-hidden-cols\";",
        "  var hiddenCols = loadHiddenCols();",
        "  ",
        "  function loadHiddenCols() {",
        "    try {",
        "      var raw = localStorage.getItem(COLS_KEY);",
        "      var obj = raw ? JSON.parse(raw) : {};",
        "      return {",
        "        ars: Array.isArray(obj.ars) ? obj.ars : [],",
        "        deprovision: Array.isArray(obj.deprovision) ? obj.deprovision : []",
        "      };",
        "    } catch (e) {",
        "      return { ars: [], deprovision: [] };",
        "    }",
        "  }",
        "  ",
        "  function saveHiddenCols() {",
        "    try { localStorage.setItem(COLS_KEY, JSON.stringify(hiddenCols)); } catch (e) {}",
        "  }",
        "  ",
        "  function hiddenForCurrent() {",
        "    var key = (state && state.key) || \"ars\";",
        "    if (!hiddenCols[key]) hiddenCols[key] = [];",
        "    return hiddenCols[key];",
        "  }",
        "  ",
        "  function applyColumnVisibility() {",
        "    if (!state || !els.thead || !els.tbody) return;",
        "    var hidden = hiddenForCurrent();",
        "    var ths = els.thead.querySelectorAll(\"th\");",
        "    for (var i = 0; i < ths.length; i++) {",
        "      ths[i].classList.toggle(\"is-col-hidden\", hidden.indexOf(state.headers[i]) !== -1);",
        "    }",
        "    var trs = els.tbody.querySelectorAll(\"tr\");",
        "    for (var r = 0; r < trs.length; r++) {",
        "      var cells = trs[r].children;",
        "      for (var c = 0; c < cells.length; c++) {",
        "        cells[c].classList.toggle(\"is-col-hidden\", hidden.indexOf(state.headers[c]) !== -1);",
        "      }",
        "    }",
        "  }",
        "  ",
        "  function initColumns() {",
        "    if (els.colsBtn) {",
        "      els.colsBtn.addEventListener(\"click\", function (ev) {",
        "        ev.stopPropagation();",
        "        var open = !els.colsMenu.classList.contains(\"show\");",
        "        els.colsMenu.classList.toggle(\"show\", open);",
        "        els.colsBtn.setAttribute(\"aria-expanded\", open ? \"true\" : \"false\");",
        "        if (open) positionColsMenu();",
        "      });",
        "    }",
        "    if (els.colsMenu) {",
        "      els.colsMenu.addEventListener(\"click\", function (ev) { ev.stopPropagation(); });",
        "    }",
        "    document.addEventListener(\"click\", function () { closeColsMenu(); });",
        "    document.addEventListener(\"keydown\", function (ev) { if (ev.key === \"Escape\") closeColsMenu(); });",
        "    window.addEventListener(\"resize\", function () { closeColsMenu(); });",
        "    try { if (localStorage.getItem(\"ars-viewer-fit\") === \"1\" && els.table) els.table.classList.add(\"is-fit\"); } catch (e) {}",
        "  }",
        "  ",
        "  function positionColsMenu() {",
        "    if (!els.colsBtn || !els.colsMenu) return;",
        "    var r = els.colsBtn.getBoundingClientRect();",
        "    els.colsMenu.style.top = \"0px\";",
        "    var h = els.colsMenu.offsetHeight || 0;",
        "    var top = r.bottom + 6;",
        "    if (top + h > window.innerHeight - 12) top = Math.max(12, r.top - h - 6);",
        "    els.colsMenu.style.top = Math.round(top) + \"px\";",
        "    els.colsMenu.style.right = Math.max(12, Math.round(window.innerWidth - r.right)) + \"px\";",
        "    els.colsMenu.style.maxHeight = Math.max(160, Math.round(window.innerHeight - 24)) + \"px\";",
        "  }",
        "  ",
        "  function closeColsMenu() {",
        "    if (els.colsMenu) els.colsMenu.classList.remove(\"show\");",
        "    if (els.colsBtn) els.colsBtn.setAttribute(\"aria-expanded\", \"false\");",
        "  }",
        "  ",
        "  function renderColsMenu() {",
        "    if (!els.colsMenu || !state) return;",
        "    var menu = els.colsMenu;",
        "    menu.textContent = \"\";",
        "    var headers = state.headers || [];",
        "    var hidden = hiddenForCurrent();",
        "  ",
        "    headers.forEach(function (header) {",
        "      var item = document.createElement(\"label\");",
        "      item.className = \"VPColsItem\";",
        "      var cb = document.createElement(\"input\");",
        "      cb.type = \"checkbox\";",
        "      cb.checked = hidden.indexOf(header) === -1;",
        "      cb.addEventListener(\"change\", function () {",
        "        var cur = hiddenForCurrent().slice();",
        "        var at = cur.indexOf(header);",
        "        if (cb.checked) {",
        "          if (at !== -1) cur.splice(at, 1);",
        "        } else {",
        "          if (cur.length >= headers.length - 1) {",
        "            cb.checked = true;",
        "            showToast(\"Phải giữ ít nhất 1 cột.\");",
        "            return;",
        "          }",
        "          if (at === -1) cur.push(header);",
        "        }",
        "        hiddenCols[state.key] = cur;",
        "        saveHiddenCols();",
        "        applyColumnVisibility();",
        "        syncColsMenuState();",
        "      });",
        "      var text = document.createElement(\"span\");",
        "      text.textContent = header;",
        "      item.appendChild(cb);",
        "      item.appendChild(text);",
        "      menu.appendChild(item);",
        "    });",
        "  ",
        "    var foot = document.createElement(\"div\");",
        "    foot.className = \"VPColsFoot\";",
        "    var all = document.createElement(\"button\");",
        "    all.type = \"button\";",
        "    all.className = \"VPColsAction\";",
        "    all.textContent = \"Hiện tất cả\";",
        "    all.addEventListener(\"click\", function () {",
        "      hiddenCols[state.key] = [];",
        "      saveHiddenCols();",
        "      applyColumnVisibility();",
        "      syncColsMenuState();",
        "    });",
        "    var fit = document.createElement(\"button\");",
        "    fit.type = \"button\";",
        "    fit.className = \"VPColsAction\";",
        "    fit.textContent = \"Vừa màn hình\";",
        "    fit.addEventListener(\"click\", function () {",
        "      var on = !els.table.classList.contains(\"is-fit\");",
        "      els.table.classList.toggle(\"is-fit\", on);",
        "      try { localStorage.setItem(\"ars-viewer-fit\", on ? \"1\" : \"0\"); } catch (e) {}",
        "      showToast(on ? \"Bảng thu theo khung.\" : \"Bảng trả về chiều rộng cột mặc định.\");",
        "    });",
        "    foot.appendChild(all);",
        "    foot.appendChild(fit);",
        "    menu.appendChild(foot);",
        "  ",
        "    syncColsMenuState();",
        "  }",
        "  ",
        "  function syncColsMenuState() {",
        "    if (!els.colsBtn || !state) return;",
        "    var hiddenCount = hiddenForCurrent().length;",
        "    els.colsBtn.textContent = hiddenCount ? \"Cột (\" + hiddenCount + \" ẩn)\" : \"Cột\";",
        "  }",
        "  ",
        "  function init() {",
        "    els = {",
        "      statTotal: document.getElementById(\"stat-total\"),",
        "      statMatching: document.getElementById(\"stat-matching\"),",
        "      statMail: document.getElementById(\"stat-mail\"),",
        "      statLic: document.getElementById(\"stat-lic\"),",
        "      statTime: document.getElementById(\"stat-time\"),",
        "      search: document.getElementById(\"search\"),",
        "      filters: document.getElementById(\"filters\"),",
        "      filtersReset: document.getElementById(\"filters-reset\"),",
        "      tabs: document.getElementById(\"tabs\"),",
        "      emptyState: document.getElementById(\"empty-state\"),",
        "      tableSection: document.getElementById(\"table-section\"),",
        "      thead: document.getElementById(\"thead\"),",
        "      tbody: document.getElementById(\"tbody\"),",
        "      exportBtn: document.getElementById(\"btn-export\"),",
        "      themeToggle: document.getElementById(\"theme-toggle\"),",
        "      layoutBtn: document.getElementById(\"btn-layout\"),",
        "      colsBtn: document.getElementById(\"btn-columns\"),",
        "      colsMenu: document.getElementById(\"cols-menu\"),",
        "      table: document.getElementById(\"data-table\"),",
        "      toast: document.getElementById(\"toast\")",
        "    };",
        "",
        "    initTheme();",
        "    initLayout();",
        "    initColumns();",
        "    bindShortcuts();",
        "",
        "    var navLinks = document.querySelectorAll(\".VPNavBar-link\");",
        "    for (var n = 0; n < navLinks.length; n++) {",
        "      navLinks[n].addEventListener(\"click\", function () {",
        "        for (var m = 0; m < navLinks.length; m++) navLinks[m].classList.remove(\"active\");",
        "        this.classList.add(\"active\");",
        "      });",
        "    }",
        "",
        "    var errorsByType = {};",
        "    (PAYLOAD.errors || []).forEach(function (e) { errorsByType[e.type] = e.message; });",
        "    tabStates.ars = createTabState(\"ars\", PAYLOAD.datasets && PAYLOAD.datasets.ars, errorsByType.ars);",
        "    tabStates.deprovision = createTabState(\"deprovision\", PAYLOAD.datasets && PAYLOAD.datasets.deprovision, errorsByType.deprovision);",
        "",
        "    if (tabStates.ars.error && !tabStates.deprovision.error) activeTab = \"deprovision\";",
        "    else activeTab = \"ars\";",
        "",
        "    els.search.addEventListener(\"input\", function () {",
        "      state.search = els.search.value;",
        "      scheduleRecompute();",
        "    });",
        "    els.exportBtn.addEventListener(\"click\", exportExcel);",
        "    if (els.filtersReset) {",
        "      els.filtersReset.addEventListener(\"click\", function () {",
        "        state.filters = {};",
        "        state.search = \"\";",
        "        els.search.value = \"\";",
        "        renderFilters();",
        "        recompute();",
        "      });",
        "    }",
        "",
        "    renderTabs();",
        "",
        "    var hasAny = tabStates.ars.headers.length || tabStates.deprovision.headers.length;",
        "    if (!hasAny) { showEmpty(); return; }",
        "",
        "    els.emptyState.hidden = true;",
        "    els.tableSection.hidden = false;",
        "    switchTab(activeTab);",
        "  }",
        "",
        "  /* ---------- appearance ---------- */",
        "",
        "  function initTheme() {",
        "    if (els.themeToggle) {",
        "      els.themeToggle.setAttribute(\"aria-checked\", document.documentElement.classList.contains(\"dark\") ? \"true\" : \"false\");",
        "      els.themeToggle.addEventListener(\"click\", function () {",
        "        var dark = !document.documentElement.classList.contains(\"dark\");",
        "        document.documentElement.classList.toggle(\"dark\", dark);",
        "        els.themeToggle.setAttribute(\"aria-checked\", dark ? \"true\" : \"false\");",
        "        try { localStorage.setItem(THEME_KEY, dark ? \"dark\" : \"light\"); } catch (e) {}",
        "      });",
        "    }",
        "  }",
        "",
        "  function bindShortcuts() {",
        "    document.addEventListener(\"keydown\", function (ev) {",
        "      var typing = /^(input|textarea|select)$/i.test((ev.target && ev.target.tagName) || \"\");",
        "      if ((ev.ctrlKey || ev.metaKey) && (ev.key === \"k\" || ev.key === \"K\")) {",
        "        ev.preventDefault();",
        "        els.search.focus();",
        "        els.search.select();",
        "      } else if (ev.key === \"/\" && !typing && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {",
        "        ev.preventDefault();",
        "        els.search.focus();",
        "      } else if (ev.key === \"Escape\" && ev.target === els.search) {",
        "        els.search.value = \"\";",
        "        state.search = \"\";",
        "        recompute();",
        "      }",
        "    });",
        "  }",
        "",
        "  function switchTab(key) {",
        "    if (!tabStates[key]) return;",
        "    activeTab = key;",
        "    state = tabStates[key];",
        "    if (!state.filterDefs.length && state.headers.length) {",
        "      state.filterDefs = buildFilterDefs();",
        "    }",
        "    els.search.value = state.search;",
        "    renderFilters();",
        "    renderTabs();",
        "    recompute();",
        "    renderColsMenu();",
        "  }",
        "",
        "  function renderTabs() {",
        "    els.tabs.textContent = \"\";",
        "    var defs = [",
        "      { key: \"ars\", label: \"Active User\" },",
        "      { key: \"deprovision\", label: \"Deprovision User\" }",
        "    ];",
        "    defs.forEach(function (t) {",
        "      var ts = tabStates[t.key];",
        "      var btn = document.createElement(\"button\");",
        "      btn.type = \"button\";",
        "      btn.className = \"VPSidebar-item\";",
        "      if (activeTab === t.key) btn.classList.add(\"active\");",
        "      if (ts && ts.error) btn.classList.add(\"errored\");",
        "      btn.setAttribute(\"role\", \"tab\");",
        "      btn.setAttribute(\"aria-selected\", activeTab === t.key ? \"true\" : \"false\");",
        "      var label = document.createElement(\"span\");",
        "      label.textContent = t.label;",
        "      btn.appendChild(label);",
        "      var badge = document.createElement(\"span\");",
        "      badge.className = \"VPSidebar-badge\";",
        "      if (ts && ts.error) badge.textContent = \"!\";",
        "      else badge.textContent = (ts ? ts.rows.length : 0).toLocaleString();",
        "      btn.appendChild(badge);",
        "      btn.addEventListener(\"click\", function () { switchTab(t.key); });",
        "      els.tabs.appendChild(btn);",
        "    });",
        "  }",
        "",
        "  function buildFilterDefs() {",
        "    var defs = [];",
        "    var hints = [",
        "      { label: \"License O365\", match: /^có license o365$/i },",
        "    ];",
        "    var used = {};",
        "    for (var h = 0; h < hints.length; h++) {",
        "      var def = null;",
        "      for (var i = 0; i < state.headers.length; i++) {",
        "        var header = state.headers[i];",
        "        if (used[header]) continue;",
        "        if (hints[h].match.test(header)) { def = makeFilterDef(header, hints[h].label); used[header] = true; break; }",
        "      }",
        "      if (def) defs.push(def);",
        "    }",
        "    if (!defs.length) {",
        "      var candidates = [];",
        "      for (var j = 0; j < state.headers.length; j++) {",
        "        var hh = state.headers[j];",
        "        var uniq = uniqueValues(hh);",
        "        if (uniq.length > 1 && uniq.length <= 40) candidates.push({ h: hh, n: uniq.length });",
        "      }",
        "      candidates.sort(function (a, b) { return a.n - b.n; });",
        "      for (var k = 0; k < Math.min(2, candidates.length); k++) defs.push(makeFilterDef(candidates[k].h, candidates[k].h));",
        "    }",
        "    return defs;",
        "  }",
        "",
        "  function makeFilterDef(header, label) {",
        "    var uniq = uniqueValues(header);",
        "    var mode = uniq.length <= MAX_SELECT ? \"select\" : \"text\";",
        "    return { header: header, label: label, mode: mode, options: mode === \"select\" ? uniq : [] };",
        "  }",
        "",
        "  function uniqueValues(header) {",
        "    var set = {};",
        "    for (var i = 0; i < state.rows.length; i++) {",
        "      var v = state.rows[i][header];",
        "      v = (v === null || v === undefined) ? \"\" : String(v).trim();",
        "      if (v) set[v] = true;",
        "    }",
        "    return Object.keys(set).sort(function (a, b) {",
        "      return a.localeCompare(b, undefined, { numeric: true, sensitivity: \"base\" });",
        "    });",
        "  }",
        "",
        "  function renderFilters() {",
        "    var st = state;",
        "    els.filters.textContent = \"\";",
        "    for (var i = 0; i < st.filterDefs.length; i++) {",
        "      var def = st.filterDefs[i];",
        "      var wrap = document.createElement(\"div\"); wrap.className = \"VPFilter\";",
        "      var id = \"filter-\" + def.header.toLowerCase().replace(/[^a-z0-9]+/g, \"-\");",
        "      var label = document.createElement(\"label\");",
        "      label.className = \"VPFilter-label\"; label.htmlFor = id; label.textContent = def.label;",
        "      var control;",
        "      if (def.mode === \"select\") {",
        "        control = document.createElement(\"select\");",
        "        control.className = \"VPFilter-control\"; control.id = id;",
        "        var optAll = document.createElement(\"option\"); optAll.value = \"\"; optAll.textContent = \"Tất cả\"; control.appendChild(optAll);",
        "        for (var j = 0; j < def.options.length; j++) {",
        "          var o = document.createElement(\"option\"); o.value = def.options[j]; o.textContent = def.options[j]; control.appendChild(o);",
        "        }",
        "        control.value = st.filters[def.header] || \"\";",
        "        (function (h, stRef) {",
        "          control.addEventListener(\"change\", function () {",
        "            stRef.filters[h] = control.value;",
        "            if (stRef === state) recompute();",
        "          });",
        "        })(def.header, st);",
        "      } else {",
        "        control = document.createElement(\"input\");",
        "        control.type = \"search\"; control.className = \"VPFilter-control\"; control.id = id;",
        "        control.placeholder = \"Chứa…\";",
        "        control.value = st.filters[def.header] || \"\";",
        "        (function (h, stRef) {",
        "          control.addEventListener(\"input\", function () {",
        "            stRef.filters[h] = control.value;",
        "            if (stRef === state) scheduleRecompute();",
        "          });",
        "        })(def.header, st);",
        "      }",
        "      wrap.appendChild(label); wrap.appendChild(control);",
        "      els.filters.appendChild(wrap);",
        "    }",
        "    syncResetVisibility();",
        "  }",
        "",
        "  function syncResetVisibility() {",
        "    if (!els.filtersReset) return;",
        "    var anyFilter = false;",
        "    for (var k in state.filters) { if (state.filters[k]) { anyFilter = true; break; } }",
        "    els.filtersReset.hidden = !(anyFilter || (state.search && state.search.trim()));",
        "  }",
        "",
        "  function scheduleRecompute() {",
        "    clearTimeout(searchTimer);",
        "    searchTimer = setTimeout(function () { recompute(); }, 160);",
        "  }",
        "",
        "  function recompute() {",
        "    var terms = foldAccents(state.search).split(/\\s+/).filter(Boolean);",
        "    view = state.rows.filter(function (row) { return matchesFilters(row) && matchesSearch(row, terms); });",
        "    if (state.sortHeader) view = sortRows(view);",
        "    syncResetVisibility();",
        "    renderStats(); renderTable(); applyColumnVisibility(); syncColsMenuState();",
        "  }",
        "",
        "  function matchesFilters(row) {",
        "    for (var i = 0; i < state.filterDefs.length; i++) {",
        "      var def = state.filterDefs[i];",
        "      var wanted = state.filters[def.header];",
        "      if (!wanted) continue;",
        "      var v = row[def.header];",
        "      var cell = (v === null || v === undefined) ? \"\" : String(v);",
        "      if (def.mode === \"select\") { if (cell.trim() !== wanted) return false; }",
        "      else { if (cell.toLowerCase().indexOf(wanted.toLowerCase()) === -1) return false; }",
        "    }",
        "    return true;",
        "  }",
        "",
        "  function foldAccents(s) {",
        "    try {",
        "      return String(s).normalize(\"NFD\").replace(/[\\u0300-\\u036f]/g, \"\").replace(/\\u0111/g, \"d\").replace(/\\u0110/g, \"D\").toLowerCase();",
        "    } catch (e) {",
        "      return String(s).toLowerCase();",
        "    }",
        "  }",
        "",
        "  function matchesSearch(row, terms) {",
        "    if (!terms.length) return true;",
        "    var hay = \"\";",
        "    for (var i = 0; i < state.headers.length; i++) {",
        "      var v = row[state.headers[i]];",
        "      hay += ((v === null || v === undefined) ? \"\" : String(v)) + \" \";",
        "    }",
        "    hay = foldAccents(hay);",
        "    for (var j = 0; j < terms.length; j++) if (hay.indexOf(terms[j]) === -1) return false;",
        "    return true;",
        "  }",
        "",
        "  function compareValues(a, b) {",
        "    var da = parseDateVN(a), db = parseDateVN(b);",
        "    if (da && db) return da - db;",
        "    var an = Number(a), bn = Number(b);",
        "    if (a !== \"\" && b !== \"\" && !isNaN(an) && !isNaN(bn)) return an - bn;",
        "    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: \"base\" });",
        "  }",
        "",
        "  function parseDateVN(s) {",
        "    if (!s) return null;",
        "    var m = String(s).match(/^(\\d{2})\\/(\\d{2})\\/(\\d{4})(?:,?\\s+(\\d{2}):(\\d{2}):(\\d{2}))?$/);",
        "    if (!m) return null;",
        "    return Date.UTC(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10),",
        "      parseInt(m[4] || \"0\", 10), parseInt(m[5] || \"0\", 10), parseInt(m[6] || \"0\", 10));",
        "  }",
        "",
        "  function sortRows(rows) {",
        "    var h = state.sortHeader, dir = state.sortDir;",
        "    return rows.slice().sort(function (a, b) {",
        "      var av = a[h], bv = b[h];",
        "      av = (av === null || av === undefined) ? \"\" : String(av).trim();",
        "      bv = (bv === null || bv === undefined) ? \"\" : String(bv).trim();",
        "      if (av === \"\" && bv === \"\") return 0;",
        "      if (av === \"\") return 1;",
        "      if (bv === \"\") return -1;",
        "      return compareValues(av, bv) * dir;",
        "    });",
        "  }",
        "",
        "  function renderStats() {",
        "    els.statTotal.textContent = state.rows.length.toLocaleString();",
        "    var matchingText = view.length.toLocaleString();",
        "    if (view.length !== state.rows.length) matchingText += \" / \" + state.rows.length.toLocaleString();",
        "    els.statMatching.textContent = matchingText;",
        "    var s = state.stats || {};",
        "    els.statMail.textContent = (s.hasMail || 0).toLocaleString();",
        "    els.statLic.textContent = (s.isStandard || 0) + \" / \" + (s.isAdvance || 0);",
        "    var t = PAYLOAD.extractedAt || Date.now();",
        "    els.statTime.textContent = new Intl.DateTimeFormat(\"vi-VN\", { dateStyle: \"short\", timeStyle: \"medium\" }).format(new Date(t));",
        "  }",
        "",
        "  function renderTable() {",
        "    els.thead.textContent = \"\"; els.tbody.textContent = \"\";",
        "",
        "    if (state.error) {",
        "      var errRow = document.createElement(\"tr\");",
        "      var errTd = document.createElement(\"td\");",
        "      errTd.colSpan = Math.max(1, state.headers.length || 1);",
        "      errTd.className = \"no-matches\";",
        "      errTd.style.color = \"var(--vp-c-danger-1)\";",
        "      errTd.textContent = \"⚠ Không tải được dữ liệu: \" + state.error;",
        "      errRow.appendChild(errTd);",
        "      els.tbody.appendChild(errRow);",
        "      return;",
        "    }",
        "",
        "    var tr = document.createElement(\"tr\");",
        "    for (var i = 0; i < state.headers.length; i++) {",
        "      (function (header) {",
        "        var th = document.createElement(\"th\");",
        "        th.scope = \"col\"; th.textContent = header;",
        "        if (state.sortHeader === header) {",
        "          th.setAttribute(\"aria-sort\", state.sortDir === 1 ? \"ascending\" : \"descending\");",
        "          var ind = document.createElement(\"span\"); ind.className = \"sort-indicator\";",
        "          ind.textContent = state.sortDir === 1 ? \"▲\" : \"▼\"; th.appendChild(ind);",
        "        } else {",
        "          var hint = document.createElement(\"span\"); hint.className = \"sort-hint\";",
        "          hint.setAttribute(\"aria-hidden\", \"true\");",
        "          hint.textContent = \"\\u21c5\"; th.appendChild(hint);",
        "        }",
        "        th.addEventListener(\"click\", function () {",
        "          if (state.sortHeader === header) state.sortDir = state.sortDir === 1 ? -1 : 1;",
        "          else { state.sortHeader = header; state.sortDir = 1; }",
        "          recompute();",
        "        });",
        "        tr.appendChild(th);",
        "      })(state.headers[i]);",
        "    }",
        "    els.thead.appendChild(tr);",
        "",
        "    if (!view.length) {",
        "      var tr2 = document.createElement(\"tr\");",
        "      var td = document.createElement(\"td\");",
        "      td.colSpan = Math.max(1, state.headers.length); td.className = \"no-matches\";",
        "      td.textContent = \"Không có bản ghi nào khớp với tìm kiếm / bộ lọc hiện tại.\";",
        "      tr2.appendChild(td); els.tbody.appendChild(tr2); return;",
        "    }",
        "",
        "    var frag = document.createDocumentFragment();",
        "    for (var r = 0; r < view.length; r++) {",
        "      var row = view[r];",
        "      var trr = document.createElement(\"tr\");",
        "      for (var c = 0; c < state.headers.length; c++) {",
        "        var cell = row[state.headers[c]];",
        "        var text = (cell === null || cell === undefined) ? \"\" : String(cell);",
        "        var tdc = document.createElement(\"td\");",
        "        tdc.textContent = text === \"\" ? \"\\u2014\" : text;",
        "        if (text === \"\") tdc.className = \"is-empty\";",
        "        else if (text.length > 60) tdc.title = text;",
        "        trr.appendChild(tdc);",
        "      }",
        "      frag.appendChild(trr);",
        "    }",
        "    els.tbody.appendChild(frag);",
        "  }",
        "",
        "  /* ---------- Excel export (Summary + 2 data sheets, autofilter + freeze) ---------- */",
        "  function buildSummaryAoa() {",
        "    var ars = (tabStates.ars && tabStates.ars.stats) || {};",
        "    var depro = (tabStates.deprovision && tabStates.deprovision.stats) || {};",
        "    var aoa = [];",
        "    aoa.push([\"=== SUMMARY ===\"]);",
        "    aoa.push([]);",
        "    aoa.push([\"\", \"Active User\", \"Deprovision User\"]);",
        "    var rows = [",
        "      [\"Tổng số tài khoản\", \"total\"],",
        "      [\"Có Email\", \"hasMail\"],",
        "      [\"Không Email\", \"noMail\"],",
        "      [\"Có License O365\", \"hasAnyO365\"],",
        "      [\"O365 Standard\", \"isStandard\"],",
        "      [\"O365 Advance\", \"isAdvance\"]",
        "    ];",
        "    rows.forEach(function (pair) {",
        "      aoa.push([pair[0], ars[pair[1]] || 0, depro[pair[1]] || 0]);",
        "    });",
        "    aoa.push([]);",
        "    aoa.push([\"Ngày xuất\", new Date(PAYLOAD.extractedAt || Date.now()).toLocaleString(\"vi-VN\")]);",
        "    var errs = PAYLOAD.errors || [];",
        "    if (errs.length) {",
        "      aoa.push([]);",
        "      aoa.push([\"=== LỖI ===\"]);",
        "      errs.forEach(function (e) {",
        "        aoa.push([e.type === \"ars\" ? \"Active User\" : \"Deprovision User\", e.message]);",
        "      });",
        "    }",
        "    return aoa;",
        "  }",
        "",
        "  function buildDataAoa(tabState) {",
        "    var aoa = [];",
        "    if (tabState.error) {",
        "      aoa.push([\"Lỗi tải dữ liệu: \" + tabState.error]);",
        "      return aoa;",
        "    }",
        "    if (!tabState.headers.length) return aoa;",
        "    aoa.push(tabState.headers.slice());",
        "    for (var i = 0; i < tabState.rows.length; i++) {",
        "      var r = tabState.rows[i];",
        "      var row = [];",
        "      for (var j = 0; j < tabState.headers.length; j++) {",
        "        var v = r[tabState.headers[j]];",
        "        row.push(v === null || v === undefined ? \"\" : String(v));",
        "      }",
        "      aoa.push(row);",
        "    }",
        "    return aoa;",
        "  }",
        "",
        "  function applySheetFeatures(ws, tabState) {",
        "    if (tabState.error || !tabState.headers.length) return;",
        "    var nCols = tabState.headers.length;",
        "    var nRows = tabState.rows.length + 1;",
        "    var lastCol = XLSX.utils.encode_col(nCols - 1);",
        "    ws[\"!autofilter\"] = { ref: \"A1:\" + lastCol + nRows };",
        "    ws[\"!freeze\"] = { xSplit: 0, ySplit: 1 };",
        "    ws[\"!cols\"] = tabState.headers.map(function (h) {",
        "      return { wch: Math.max(12, Math.min(40, String(h).length + 2)) };",
        "    });",
        "  }",
        "",
        "  function escXml(s) {",
        "    return String(s).replace(/&/g, \"&amp;\").replace(/</g, \"&lt;\").replace(/>/g, \"&gt;\").replace(/\"/g, \"&quot;\");",
        "  }",
        "",
        "  function exportExcelFallback(datasets) {",
        "    var xml = \"<?xml version=\\\"1.0\\\" encoding=\\\"UTF-8\\\"?>\\n\";",
        "    xml += \"<?mso-application progid=\\\"Excel.Sheet\\\"?>\\n\";",
        "    xml += \"<Workbook xmlns=\\\"urn:schemas-microsoft-com:office:spreadsheet\\\" \";",
        "    xml += \"xmlns:o=\\\"urn:schemas-microsoft-com:office:office\\\" \";",
        "    xml += \"xmlns:x=\\\"urn:schemas-microsoft-com:office:excel\\\" \";",
        "    xml += \"xmlns:ss=\\\"urn:schemas-microsoft-com:office:spreadsheet\\\">\\n\";",
        "",
        "    var summaryAoa = buildSummaryAoa();",
        "    xml += \"<Worksheet ss:Name=\\\"Summary\\\"><Table>\\n\";",
        "    summaryAoa.forEach(function (row) {",
        "      xml += \"<Row>\";",
        "      row.forEach(function (cell) {",
        "        xml += \"<Cell><Data ss:Type=\\\"String\\\">\" + escXml(cell) + \"</Data></Cell>\";",
        "      });",
        "      xml += \"</Row>\\n\";",
        "    });",
        "    xml += \"</Table></Worksheet>\\n\";",
        "",
        "    datasets.forEach(function (ds) {",
        "      var ts = ds.data;",
        "      var aoa = buildDataAoa(ts);",
        "      xml += \"<Worksheet ss:Name=\\\"\" + escXml(ds.name) + \"\\\"><Table>\\n\";",
        "      aoa.forEach(function (row) {",
        "        xml += \"<Row>\";",
        "        row.forEach(function (cell) {",
        "          xml += \"<Cell><Data ss:Type=\\\"String\\\">\" + escXml(cell) + \"</Data></Cell>\";",
        "        });",
        "        xml += \"</Row>\\n\";",
        "      });",
        "      xml += \"</Table>\\n\";",
        "",
        "      if (!ts.error && ts.headers.length) {",
        "        var nCols = ts.headers.length;",
        "        xml += \"<WorksheetOptions xmlns=\\\"urn:schemas-microsoft-com:office:excel\\\">\";",
        "        xml += \"<FreezePanes/><FrozenNoSplit/>\";",
        "        xml += \"<SplitHorizontal>1</SplitHorizontal>\";",
        "        xml += \"<TopRowBottomPane>1</TopRowBottomPane>\";",
        "        xml += \"<ActivePane>2</ActivePane>\";",
        "        xml += \"<Panes><Pane><Number>3</Number></Pane><Pane><Number>2</Number></Pane></Panes>\";",
        "        xml += \"</WorksheetOptions>\\n\";",
        "        xml += \"<AutoFilter x:Range=\\\"R1C1:R1C\" + nCols + \"\\\" xmlns=\\\"urn:schemas-microsoft-com:office:excel\\\"/>\\n\";",
        "      }",
        "",
        "      xml += \"</Worksheet>\\n\";",
        "    });",
        "",
        "    xml += \"</Workbook>\";",
        "    var blob = new Blob([xml], { type: \"application/vnd.ms-excel\" });",
        "    var url = URL.createObjectURL(blob);",
        "    var stamp = new Date().toISOString().replace(/[:T]/g, \"-\").slice(0, 19);",
        "    var a = document.createElement(\"a\");",
        "    a.href = url; a.download = \"employees_combined_\" + stamp + \".xls\";",
        "    document.body.appendChild(a); a.click(); a.remove();",
        "    setTimeout(function () { URL.revokeObjectURL(url); }, 1500);",
        "    showToast(\"Đã xuất Excel 3 sheet (Summary + 2 data, .xls dự phòng).\");",
        "  }",
        "",
        "  async function exportBothSheets() {",
        "    var hasXLSX = !!window.XLSX && !window.__XLSX_FAILED;",
        "    if (!hasXLSX && !window.__XLSX_FAILED) {",
        "      for (var i = 0; i < 10 && !window.XLSX && !window.__XLSX_FAILED; i++) {",
        "        await new Promise(function (r) { setTimeout(r, 200); });",
        "      }",
        "      hasXLSX = !!window.XLSX && !window.__XLSX_FAILED;",
        "    }",
        "    var datasets = [",
        "      { name: \"Active User\", data: tabStates.ars },",
        "      { name: \"Deprovision User\", data: tabStates.deprovision }",
        "    ];",
        "    if (hasXLSX) {",
        "      var wb = XLSX.utils.book_new();",
        "",
        "      var summaryWs = XLSX.utils.aoa_to_sheet(buildSummaryAoa());",
        "      summaryWs[\"!cols\"] = [{ wch: 30 }, { wch: 18 }, { wch: 20 }];",
        "      XLSX.utils.book_append_sheet(wb, summaryWs, \"Summary\");",
        "",
        "      datasets.forEach(function (ds) {",
        "        var aoa = buildDataAoa(ds.data);",
        "        var ws = XLSX.utils.aoa_to_sheet(aoa);",
        "        applySheetFeatures(ws, ds.data);",
        "        XLSX.utils.book_append_sheet(wb, ws, ds.name);",
        "      });",
        "",
        "      var stamp = new Date().toISOString().replace(/[:T]/g, \"-\").slice(0, 19);",
        "      XLSX.writeFile(wb, \"employees_combined_\" + stamp + \".xlsx\");",
        "      showToast(\"Đã xuất Excel 3 sheet (.xlsx).\");",
        "    } else {",
        "      exportExcelFallback(datasets);",
        "    }",
        "  }",
        "",
        "  async function exportExcel() {",
        "    els.exportBtn.disabled = true;",
        "    els.exportBtn.textContent = \"Đang xuất…\";",
        "    try {",
        "      await exportBothSheets();",
        "    } catch (e) {",
        "      console.error(e);",
        "      showToast(\"Lỗi xuất Excel: \" + (e.message || e));",
        "    } finally {",
        "      els.exportBtn.disabled = false;",
        "      els.exportBtn.textContent = \"Xuất Excel\";",
        "    }",
        "  }",
        "",
        "  function showEmpty() {",
        "    els.emptyState.hidden = false;",
        "    els.tableSection.hidden = true;",
        "    els.statTotal.textContent = \"0\";",
        "    els.statMatching.textContent = \"0\";",
        "  }",
        "",
        "  var toastTimer = null;",
        "  function showToast(msg) {",
        "    els.toast.textContent = msg;",
        "    els.toast.hidden = false;",
        "    clearTimeout(toastTimer);",
        "    toastTimer = setTimeout(function () { els.toast.hidden = true; }, 2600);",
        "  }",
        "})();"
    ].join('\n');


    /*************************************************
     * 8. PUBLIC API — toolkit gọi khi bấm "Xuất ARS"
     *************************************************/
    window.GX_ARS = {
        run: handleExportAll,        // (setText, win) -> { arsCount, deproCount }
        writeLoadingPage,
        emptyDataset,
        escapeHtml
    };

})();


/* ============================ main.js ============================ */

// ==UserScript==
// @name         Test 851 -- Final Graph Explorer Toolkit (Modular - Fluent Storage with Advanced Link & Clean UI)  json batching
// @namespace    http://tampermonkey.net/
// @version      8.6.0
// @description  Bộ công cụ mở rộng cho Microsoft Graph Explorer - JSON Batching, auto-retry 429/401, luôn quét kèm Thùng rác, so sánh mốc cũ (dán vùng A4:E24 từ file Excel cũ), xuất báo cáo Excel giữ nguyên chart/style theo mẫu và xuất All User ARS + Deprovision qua menu sổ xuống.
// @match        https://developer.microsoft.com/en-us/graph/graph-explorer*
// @match        https://developer.microsoft.com/graph/graph-explorer*
// @grant        none
// @run-at       document-start
// @require      https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js
// @require      https://p.8biz.net/raw/gx-style?v=852
// @require      https://p.8biz.net/raw/gx-template
// @require      https://p.8biz.net/raw/gx-html
// ==/UserScript==

(function () {
    'use strict';

    // =====================================================================
    // 0a. SELF-CHECK — các file gist @require có nạp được không?
    // =====================================================================
    const missing = [];
    if (!window.GX_STYLES) missing.push("GX_STYLES");
    if (!window.GX_HTML) missing.push("GX_HTML");
    if (!window.GX_TEMPLATE_B64) missing.push("GX_TEMPLATE_B64");
    if (missing.length) console.warn("[GX Toolkit] Thiếu @require:", missing);

    // =====================================================================
    // 0. CẤU HÌNH CHUNG
    // =====================================================================
    const DEFAULT_SITE_URL = "https://accor.sharepoint.com/sites/HB4V5_SPOF";

    // =====================================================================
    // 0b. DRIVE LOẠI TRỪ — không quét, không tính vào báo cáo
    //   - Khớp TÊN drive (không phân biệt hoa/thường, bỏ khoảng trắng đầu/cuối).
    //   - Hỗ trợ wildcard ở cuối: "DPT-*" bỏ mọi drive bắt đầu bằng "DPT-".
    //   - Mục đích: bỏ các library hệ thống (Site Assets, Form Templates,
    //     _catalogs, Style Library...) để số drive cần quét vừa đúng 1 batch 20.
    // =====================================================================
    const EXCLUDE_DRIVES = [
        "DPT-HOD",
        "DPT-CC",
        "DPT-CR",
        "DPT-AC",
        "DPT-Reception",
        "DPT-EL",
    ];

    // Mốc cũ được nhập trực tiếp từ vùng A4:E24 của file Excel cũ khi bấm "Xuất báo cáo Excel".

    // =====================================================================
    // 1. TOKEN MANAGER
    // =====================================================================
    const TokenManager = (() => {
        let token = null;
        const originalFetch = window.fetch.bind(window);

        window.fetch = async function (...args) {
            const [url, options = {}] = args;
            const headers = options.headers;
            let auth = null;

            if (headers instanceof Headers) {
                auth = headers.get("authorization") || headers.get("Authorization");
            } else if (headers && typeof headers === "object") {
                auth = headers.authorization || headers.Authorization;
            }

            if (auth && typeof url === "string" && url.includes("graph.microsoft.com")) {
                token = auth.replace(/^Bearer\s+/i, "");
            }

            return originalFetch.apply(this, args);
        };

        return {
            originalFetch,
            getToken: () => token,
            hasToken: () => !!token,
            invalidate() { token = null; },
            async ensureToken() {
                if (!token) {
                    try { await originalFetch("https://graph.microsoft.com/v1.0/me"); } catch (e) { /* ignore */ }
                }
                return token;
            }
        };
    })();

    // Token dùng chung: module phụ (gx-ars.js) lấy token qua đây thay vì tự bắt lần 2.
    window.GX_HOST = {
        ensureToken: () => TokenManager.ensureToken(),
        hasToken: () => TokenManager.hasToken()
    };

    // =====================================================================
    // 2. CONFIG STORE
    // =====================================================================
    const ConfigStore = {
        get(key, defaultValue) {
            const value = localStorage.getItem(key);
            return value === null || value === "" ? defaultValue : value;
        },
        set(key, value) {
            localStorage.setItem(key, value);
        }
    };

    // =====================================================================
    // 2b. MỐC DUNG LƯỢNG — CŨ (dán vùng A4:E24) + MỚI (vừa quét)
    //   - MỐC CŨ : người dùng mở file Excel báo cáo cũ, chọn A4:E24, copy rồi
    //     dán vào hộp thoại khi bấm "Xuất báo cáo Excel". Tool đọc CỘT D
    //     (Data At) làm số liệu mốc cũ; tên drive lấy ở cột B (hoặc A).
    //   - MỐC MỚI : dựng từ kết quả quét hiện tại, chỉ giữ trong RAM phiên.
    // Hợp đồng 1 mốc: { id, scannedAt, scannedDate, scannedTime,
    //   total, drives:{CODE:gb}, recycle:{count,gb} }
    // =====================================================================

    const SnapshotManager = {
        remoteSnapshot: null,   // mốc cũ (dán từ vùng A4:E24 của file Excel cũ)
        currentSnapshot: null,  // mốc mới vừa quét trong phiên này

        // "17:29 07/09" -> { date:"07/09/2026", time:"17:29" }
        parseStamp(stamp, fallbackYear) {
            const m = String(stamp || "").match(/(\d{1,2}):(\d{2})\s+(\d{1,2})\/(\d{1,2})/);
            const now = new Date();
            const yr = fallbackYear || now.getFullYear();
            const pad = (n) => String(n).padStart(2, "0");
            if (!m) {
                return {
                    date: pad(now.getDate()) + "/" + pad(now.getMonth() + 1) + "/" + yr,
                    time: pad(now.getHours()) + ":" + pad(now.getMinutes())
                };
            }
            return {
                time: pad(parseInt(m[1], 10)) + ":" + m[2],
                date: pad(parseInt(m[3], 10)) + "/" + pad(parseInt(m[4], 10)) + "/" + yr
            };
        },

        idOf(date, time) {
            const p = String(date).split("/");
            if (p.length !== 3) return String(Date.now());
            return p[2] + "-" + p[1] + "-" + p[0] + "T" + (time || "00:00");
        },

        // driveSizes: [{name, gb}]  (tên drive trên SharePoint = mã, vd "DPT-HR")
        build(driveSizes, stamp, recycleCount, recycleGb) {
            const { date, time } = this.parseStamp(stamp);
            const drives = {};
            let total = 0;
            for (const d of driveSizes) {
                drives[String(d.name).toUpperCase()] = Number(Number(d.gb).toFixed(2));
                total += Number(d.gb);
            }
            return {
                id: this.idOf(date, time),
                scannedAt: date + " " + time,
                scannedDate: date,
                scannedTime: time,
                total: Number(total.toFixed(2)),
                drives: drives,
                recycle: (recycleGb != null ? { count: recycleCount || 0, gb: Number(Number(recycleGb).toFixed(2)) } : null)
            };
        },

        // Giá trị GB của 1 mã drive trong mốc; RECYCLE đọc từ nhánh recycle
        valueOf(snap, code) {
            if (snap && snap.drives && snap.drives[code] != null) return snap.drives[code];
            if (snap && code === "RECYCLE" && snap.recycle && snap.recycle.gb != null) return snap.recycle.gb;
            return 0;
        },

        // Suy năm cho mốc chỉ có DD/MM: nếu vượt ngày hôm nay thì coi là năm trước
        inferYear(day, month) {
            const now = new Date();
            const y = now.getFullYear();
            if (month > now.getMonth() + 1 || (month === now.getMonth() + 1 && day > now.getDate())) return y - 1;
            return y;
        },

        // Chuẩn hoá số kiểu Excel: 1,234.56 | 1.234,56 | 1 234,56 | 0.67
        parseNumber(raw) {
            let s = String(raw == null ? "" : raw).replace(/\u00A0/g, " ").replace(/[^\d.,\-]/g, "").trim();
            if (!s) return NaN;
            const hasDot = s.indexOf(".") !== -1;
            const hasComma = s.indexOf(",") !== -1;
            if (hasDot && hasComma) {
                const dec = s.lastIndexOf(".") > s.lastIndexOf(",") ? "." : ",";
                const thou = dec === "." ? "," : ".";
                s = s.split(thou).join("");
                if (dec === ",") s = s.replace(",", ".");
            } else if (hasComma) {
                s = /^\d{1,3}(,\d{3})+$/.test(s) ? s.split(",").join("") : s.replace(",", ".");
            } else if (hasDot) {
                s = /^\d{1,3}(\.\d{3})+$/.test(s) ? s.split(".").join("") : s;
            }
            const v = parseFloat(s);
            return Number.isFinite(v) ? v : NaN;
        },

        // Tách bảng TSV dán từ Excel (ô nhiều dòng nằm trong ngoặc kép)
        parseTsvRows(text) {
            const rows = [];
            let row = [];
            let field = "";
            let inQuotes = false;
            const s = String(text || "");
            for (let i = 0; i < s.length; i++) {
                const ch = s[i];
                if (inQuotes) {
                    if (ch === '"') {
                        if (s[i + 1] === '"') { field += '"'; i++; }
                        else inQuotes = false;
                    } else {
                        field += ch;
                    }
                } else if (ch === '"') {
                    inQuotes = true;
                } else if (ch === "\t") {
                    row.push(field); field = "";
                } else if (ch === "\n") {
                    row.push(field); rows.push(row); row = []; field = "";
                } else if (ch !== "\r") {
                    field += ch;
                }
            }
            if (field !== "" || row.length) { row.push(field); rows.push(row); }
            return rows;
        },

        // Vùng A4:E24 copy từ file Excel cũ -> mốc cũ. Mặc định lấy CỘT D.
        fromReportRange(text) {
            const rows = this.parseTsvRows(text).filter(r => r.some(c => String(c).trim() !== ""));
            if (!rows.length) throw new Error("Không có dữ liệu trong vùng dán.");

            const norm = (v) => String(v || "").replace(/\s+/g, " ").trim().toUpperCase();
            const codeByName = {};
            for (const d of DriveLabels.list) {
                codeByName[norm(d.code)] = d.code;
                codeByName[norm(d.driveLabel)] = d.code;
            }

            let header = null;
            for (const r of rows) {
                if (r.some(c => /data\s*at/i.test(c))) { header = r; break; }
            }

            let date = "";
            let time = "";
            if (header) {
                const src = [header[3], header[2], header[4], header.join(" | ")]
                    .filter(c => String(c || "").trim() !== "").join(" | ");
                const m = src.match(/(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?(?:\s+(\d{1,2}):(\d{2}))?/);
                if (m) {
                    const pad = (n) => String(n).padStart(2, "0");
                    const day = parseInt(m[1], 10);
                    const mon = parseInt(m[2], 10);
                    let yr = m[3] ? parseInt(m[3], 10) : this.inferYear(day, mon);
                    if (yr < 100) yr += 2000;
                    date = pad(day) + "/" + pad(mon) + "/" + yr;
                    time = m[4] ? pad(parseInt(m[4], 10)) + ":" + m[5] : "00:00";
                }
            }
            if (!date) {
                const now = new Date();
                const pad = (n) => String(n).padStart(2, "0");
                date = pad(now.getDate()) + "/" + pad(now.getMonth() + 1) + "/" + now.getFullYear();
                time = "00:00";
            }

            const drives = {};
            let recycle = null;
            let idx = 0;
            for (const r of rows) {
                if (r === header) continue;
                if (r.length < 2) continue;

                const cols = r.map(c => String(c).trim());
                let name;
                let rawVal;
                if (cols.length >= 4) { name = cols[1] || cols[0]; rawVal = cols[3]; }
                else if (cols.length === 3) { name = cols[0]; rawVal = cols[2]; }
                else { name = cols[0]; rawVal = cols[1]; }

                const val = this.parseNumber(rawVal);
                if (!name || !Number.isFinite(val)) continue;
                if (/^(TOTAL|TỔNG)/i.test(name)) continue;

                let code = codeByName[norm(name)] || codeByName[norm(cols[0])];
                if (!code && DriveLabels.list[idx]) code = DriveLabels.list[idx].code;
                idx++;
                if (!code) continue;

                if (code === "RECYCLE") {
                    recycle = { count: 0, gb: Number(val.toFixed(2)) };
                    continue;
                }
                drives[code] = Number(val.toFixed(2));
            }

            if (!Object.keys(drives).length && !recycle) {
                throw new Error("Không tìm thấy số liệu ở cột D. Hãy chọn đúng vùng A4:E24 của file báo cáo cũ.");
            }

            let total = recycle ? recycle.gb : 0;
            for (const k in drives) total += drives[k];

            return {
                id: this.idOf(date, time),
                scannedAt: date + " " + time,
                scannedDate: date,
                scannedTime: time,
                total: Number(total.toFixed(2)),
                drives: drives,
                recycle: recycle
            };
        }
    };

    // Tra nhãn hiển thị ("PEOPLE & CULTURE") từ mã drive, dùng bảng của dashboard
    const DriveLabels = {
        list: [
            { row: 5,  code: "FORUM",     managedBy: "ALL Departments",   driveLabel: "Forum" },
            { row: 6, code: "DPT-HR",    managedBy: "PEOPLE & CULTURE",  driveLabel: "DPT-HR" },
            { row: 7, code: "DPT-FB",    managedBy: "FOOD & BEVERAGE",   driveLabel: "DPT-FB" },
            { row: 8, code: "DPT-PU",    managedBy: "PURCHASING",        driveLabel: "DPT-PU" },
            { row: 9, code: "DPT-RE",    managedBy: "RESERVATION",       driveLabel: "DPT-RE" },
            { row: 10, code: "DPT-FO",    managedBy: "FRONT OFFICE",      driveLabel: "DPT-FO" },
            { row: 11, code: "DPT-TE",    managedBy: "ENGINEERING",       driveLabel: "DPT-TE" },
            { row: 12, code: "DPT-HK",    managedBy: "HOUSEKEEPING",      driveLabel: "DPT-HK" },
            { row: 13, code: "DPT-SE",    managedBy: "SECURITY",          driveLabel: "DPT-SE" },
            { row: 14, code: "DPT-RM",    managedBy: "REVENUE",           driveLabel: "DPT-RM" },
            { row: 15, code: "DPT-GM",    managedBy: "GENERAL MANAGER",   driveLabel: "DPT-GM" },
            { row: 16, code: "DPT-SM",    managedBy: "SALES & MARKETING", driveLabel: "DPT-SM" },
            { row: 17, code: "DPT-KC",    managedBy: "KITCHEN",           driveLabel: "DPT-KC" },
            { row: 18, code: "DPT-TH",    managedBy: "RECREATION",        driveLabel: "DPT-TH" },
            { row: 19, code: "DPT-EXCOM", managedBy: "EXCOM TEAM",        driveLabel: "DPT-EXCOM" },
            { row: 20, code: "DPT-GL",    managedBy: "FINANCE",           driveLabel: "DPT-GL" },
            { row: 21, code: "DPT-DU",    managedBy: "EXECUTIVE OFFICE",  driveLabel: "DPT-DU" },
            { row: 22, code: "DPT-OP",    managedBy: "FRONT OFFICE",      driveLabel: "DPT-OP" },
            { row: 23, code: "RECYCLE",   managedBy: "Recycle Bin",       driveLabel: "Recycle Bin" }
        ]
    };

    // =====================================================================
    // 2c. EXCEL BUILDER — giữ nguyên chart/style bằng cách vá XML của mẫu
    // Chuyển từ sharepoint-dashboard, bỏ phần DOM.
    // =====================================================================
  function b64ToUint8(b64){
    const bin = atob(b64);
    const arr = new Uint8Array(bin.length);
    for(let i=0;i<bin.length;i++) arr[i] = bin.charCodeAt(i);
    return arr;
  }
  function escXml(s){
    return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
  }
  function unescXml(s){
    return String(s).replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&amp;/g,"&");
  }
  function setNumericCell(xml, ref, value){
    const re = new RegExp('(<c r="'+ref+'"[^>]*>)<v>[^<]*</v>');
    if(!re.test(xml)) throw new Error("Không tìm thấy ô " + ref + " trong file.");
    return xml.replace(re, "$1<v>"+value+"</v>");
  }
  function getNumericCell(xml, ref){
    const re = new RegExp('<c r="'+ref+'"[^>]*><v>([^<]*)</v>');
    const m = xml.match(re);
    return m ? parseFloat(m[1]) : null;
  }
  function setTextCell(xml, ref, text){
    const re = new RegExp('(<c r="'+ref+'"[^>]*><is><t[^>]*>)([^<]*)(</t></is></c>)');
    if(!re.test(xml)) throw new Error("Không tìm thấy ô " + ref + " trong file.");
    return xml.replace(re, (m,p1,p2,p3)=> p1 + escXml(text) + p3);
  }
  function getTextCell(xml, ref){
    const re = new RegExp('<c r="'+ref+'"[^>]*><is><t[^>]*>([^<]*)</t></is></c>');
    const m = xml.match(re);
    return m ? unescXml(m[1]) : null;
  }
  function getCustomProperty(xml, name){
    const re = new RegExp('<property name="'+name+'"[^>]*>\\s*<vt:lpwstr[^>]*>([\\s\\S]*?)</vt:lpwstr>');
    const m = xml.match(re);
    return m ? unescXml(m[1]) : null;
  }
  function shortDate(ddmmyyyy){
    const parts = ddmmyyyy.split("/");
    return parts[0] + "/" + parts[1];
  }

  async function findSummarySheetPath(zip){
    const wbXml = await zip.file("xl/workbook.xml").async("string");
    const sheetMatch = wbXml.match(/<sheet[^>]*name="(Summary[^"]*)"[^>]*r:id="(rId\d+)"/);
    if(!sheetMatch) throw new Error("Không tìm thấy sheet Summary trong file.");
    const rId = sheetMatch[2];
    const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
    const relRe = new RegExp('<Relationship[^>]*Id="'+rId+'"[^>]*Target="([^"]*)"');
    const relMatch = relsXml.match(relRe) || relsXml.match(new RegExp('<Relationship[^>]*Target="([^"]*)"[^>]*Id="'+rId+'"'));
    if(!relMatch) throw new Error("Không tìm thấy đường dẫn sheet Summary.");
    let target = relMatch[1];
    if(target.startsWith("/")) target = target.slice(1);
    else target = "xl/" + target;
    return target;
  }

    const ExcelBuilder = {
        // from: mốc CŨ (dán từ file Excel cũ); to: mốc MỚI (vừa quét trong phiên)
        async buildBlob(from, to) {
            if (!from || !to) throw new Error("Chưa đủ mốc để so sánh (cần mốc cũ + mốc mới vừa quét).");

            if (!window.GX_TEMPLATE_B64) throw new Error("Không tải được gx-template.js");
            const zip = await JSZip.loadAsync(b64ToUint8(window.GX_TEMPLATE_B64));
            const sheetPath = await findSummarySheetPath(zip);
            let xml = await zip.file(sheetPath).async("string");

            // Ghi số 2 mốc vào cột C (mốc cũ — so sánh) và D (mốc mới — hiện tại)
            for (const d of DriveLabels.list) {
                xml = setNumericCell(xml, "C" + d.row, SnapshotManager.valueOf(from, d.code));
                xml = setNumericCell(xml, "D" + d.row, SnapshotManager.valueOf(to, d.code));
            }
            xml = setTextCell(xml, "C4", " Data At " + shortDate(from.scannedDate));
            xml = setTextCell(xml, "D4", "Data At\nat " + shortDate(to.scannedDate) + " " + to.scannedTime);
            xml = setTextCell(xml, "E4", "Data at " + shortDate(to.scannedDate) + "\n(\u0394 vs " + shortDate(from.scannedDate) + ")");
            xml = setTextCell(xml, "A2", "Updated: " + to.scannedDate + " " + to.scannedTime);

            // (9a) Template ẩn sẵn cột D -> mở ra để báo cáo thấy cả mốc cũ/mới
            xml = this.unhideColumn(xml, 4);
            // (9b) Cột E: không thay đổi chỉ hiện "–", không lặp lại số GB
            xml = this.patchDeltaFormulas(xml);

            zip.file(sheetPath, xml);

            // (9c) Đổi tên tab Summary theo ngày quét mới + đồng bộ ref trong chart
            const wbPath = "xl/workbook.xml";
            let wbXml = await zip.file(wbPath).async("string");
            const chartPath = "xl/charts/chart1.xml";
            let chartXml = await zip.file(chartPath).async("string");

            const nameMatch = wbXml.match(/<sheet\b[^>]*\bname="(Summary[^"]*)"[^>]*>/);
            if (nameMatch) {
                const oldName = nameMatch[1];
                const newName = "Summary_" + to.scannedDate.replace(/\//g, "_");
                wbXml = wbXml.split('name="' + oldName + '"').join('name="' + newName + '"');
                chartXml = chartXml.split(oldName + "!").join(newName + "!");
            }
            zip.file(wbPath, wbXml);

            // (9d) Chart: title, legend và cache số liệu theo 2 mốc
            chartXml = this.patchChart(chartXml, from, to);
            zip.file(chartPath, chartXml);

            // (9e) Chart neo F..N; khi hiện cột D chart bị đẩy phải -> thu hẹp 1 cột
            const drawPath = "xl/drawings/drawing1.xml";
            let drawXml = await zip.file(drawPath).async("string");
            drawXml = drawXml.replace(
                /<to><col>13<\/col><colOff>512280<\/colOff><row>15<\/row><rowOff>79920<\/rowOff><\/to>/,
                "<to><col>12</col><colOff>512280</colOff><row>15</row><rowOff>79920</rowOff></to>"
            );
            zip.file(drawPath, drawXml);

            const blob = await zip.generateAsync({
                type: "blob",
                mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            });
            return { blob: blob, from: from, to: to };
        },

        // Bỏ hidden="1" của 1 cột (min=max=colIndex)
        unhideColumn(xml, colIndex) {
            const re = new RegExp('<col\\b[^>]*\\bmin="' + colIndex + '"[^>]*\\bmax="' + colIndex + '"[^>]*>', "g");
            return xml.replace(re, tag => tag.replace(/\s+hidden="1"/, "").replace(/\bwidth="[^"]*"/, 'width="10"'));
        },

        // E5:E24: có thay đổi -> số GB + ▲/▼ diff; không đổi -> chỉ "–"
        patchDeltaFormulas(xml) {
            return xml.replace(/<c r="E(\d+)"([^>]*)><f>[\s\S]*?<\/f>/g, (m, row, attrs) => {
                const r = parseInt(row, 10);
                if (r < 5 || r > 24) return m;
                const f =
                    'IF(NOT(ISNUMBER(C' + r + ')),"NO-DATA",' +
                    'IF(D' + r + '-C' + r + '&gt;0,TEXT(D' + r + ',"#,##0.00")&amp;"   "&amp;"&#9650; "&amp;TEXT(D' + r + '-C' + r + ',"0.00"),' +
                    'IF(D' + r + '-C' + r + '&lt;0,TEXT(D' + r + ',"#,##0.00")&amp;"   "&amp;"&#9660; "&amp;TEXT(C' + r + '-D' + r + ',"0.00"),' +
                    '"&#8211;")))';
                return '<c r="E' + row + '"' + attrs + '><f>' + f + '</f>';
            });
        },

        // Đồng bộ title/legend/cache của chart 1 theo 2 mốc
        patchChart(xml, from, to) {
            const oldShort = shortDate(from.scannedDate);
            const newShort = shortDate(to.scannedDate);

            xml = xml.replace(/<a:t>Department Storage:[^<]*<\/a:t>/,
                "<a:t>Department Storage: " + oldShort + " vs " + newShort + " (GB)</a:t>");

            let sIdx = 0;
            xml = xml.replace(/"Data at \d{1,2}\/\d{1,2}"/g,
                () => '"Data at ' + (sIdx++ === 0 ? oldShort : newShort) + '"');
            let vIdx = 0;
            xml = xml.replace(/<v>Data at \d{1,2}\/\d{1,2}<\/v>/g,
                () => "<v>Data at " + (vIdx++ === 0 ? oldShort : newShort) + "</v>");

            const codes = DriveLabels.list.filter(d => d.row <= 22);
            const buildCache = (snap) => {
                let pts = "";
                for (let i = 0; i < codes.length; i++) {
                    pts += '<pt idx="' + i + '"><v>' + SnapshotManager.valueOf(snap, codes[i].code) + "</v></pt>";
                }
                return '<numCache><formatCode>#,##0.00</formatCode><ptCount val="' + codes.length + '"/>' + pts + "</numCache>";
            };
            let n = 0;
            xml = xml.replace(/<numCache>[\s\S]*?<\/numCache>/g, () => buildCache(n++ === 0 ? from : to));
            return xml;
        },

        // Đọc lịch sử đã nhúng trong một file .xlsx do tool xuất trước đó
        async readSnapshots(arrayBuffer) {
            const zip = await JSZip.loadAsync(arrayBuffer);
            let customXml;
            try { customXml = await zip.file("docProps/custom.xml").async("string"); }
            catch (e) { return []; }
            const raw = getCustomProperty(customXml, "DashboardSnapshots");
            if (raw) {
                try {
                    const parsed = JSON.parse(raw);
                    if (parsed && Array.isArray(parsed.snapshots)) return parsed.snapshots;
                } catch (e) { /* ignore */ }
            }
            // tương thích file cũ dùng khoá DashboardState
            const legacy = getCustomProperty(customXml, "DashboardState");
            if (legacy) {
                try {
                    const p = JSON.parse(legacy);
                    const out = [];
                    if (p && p.baselineDate) out.push({ id: SnapshotManager.idOf(p.baselineDate, "00:00"), scannedAt: p.baselineDate + " 00:00", scannedDate: p.baselineDate, scannedTime: "00:00", total: 0, drives: p.baseline || {}, recycle: null });
                    if (p && p.currentDate) out.push({ id: SnapshotManager.idOf(p.currentDate, p.currentTime || "00:00"), scannedAt: p.currentDate + " " + (p.currentTime || "00:00"), scannedDate: p.currentDate, scannedTime: p.currentTime || "00:00", total: 0, drives: p.current || {}, recycle: null });
                    return out;
                } catch (e) { /* ignore */ }
            }
            return [];
        },

        download(blob, filename) {
            const url = URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.href = url; a.download = filename;
            document.body.appendChild(a); a.click(); document.body.removeChild(a);
            URL.revokeObjectURL(url);
        }
    };

    // =====================================================================
    // 3. UTILS
    // =====================================================================
    const Utils = {
        formatDateTime() {
            const now = new Date();
            const pad = (num) => String(num).padStart(2, "0");
            return `${pad(now.getHours())}:${pad(now.getMinutes())} ${pad(now.getDate())}/${pad(now.getMonth() + 1)}`;
        },
        bytesToGB(bytes) {
            return bytes / Math.pow(1024, 3);
        },
        isSystemItem(name) {
            return /^_\$.*\$_$/.test(name) || /^_\$.*/.test(name);
        },
        formatBytes(bytes) {
            const value = Number(bytes) || 0;
            if (value <= 0) return "0 B";
            const units = ["B", "KB", "MB", "GB", "TB"];
            let i = 0;
            let v = value;
            while (v >= 1024 && i < units.length - 1) {
                v /= 1024;
                i++;
            }
            return `${v.toFixed(i === 0 ? 0 : 2)} ${units[i]}`;
        },
        escapeHtml(str) {
            return String(str)
                .replace(/&/g, "&amp;")
                .replace(/</g, "&lt;")
                .replace(/>/g, "&gt;")
                .replace(/"/g, "&quot;")
                .replace(/'/g, "&#039;");
        },
        formatIsoToVN(isoString) {
            if (!isoString) return "";
            try {
                const date = new Date(isoString);
                const pad = (n) => String(n).padStart(2, '0');
                return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
            } catch (e) {
                return isoString;
            }
        }
    };

    // =====================================================================
    // 4. GRAPH API (Bổ sung JSON Batching)
    // =====================================================================
    const GraphAPI = {
        MAX_RETRIES: 3,
        TOKEN_EXPIRED_MSG: 'Token đã hết hạn hoặc chưa hợp lệ (401).\n👉 Vui lòng bấm nút "Access token" trên thanh công cụ Graph Explorer (hoặc chạy thử 1 truy vấn bất kỳ) để lấy token mới, sau đó quét lại.',

        // GET kèm auto-retry khi bị throttle (429/503) và phát hiện token hết hạn (401)
        async request(url, options = {}, attempt = 0) {
            const token = TokenManager.getToken();
            const headers = Object.assign({ Authorization: `Bearer ${token}` }, options.headers || {});

            let res;
            try {
                res = await TokenManager.originalFetch(url, Object.assign({}, options, { headers }));
            } catch (err) {
                if (err && err.name === "AbortError") throw new Error("TaskAborted");
                throw err;
            }

            if (res.status === 401) {
                TokenManager.invalidate();
                throw new Error(this.TOKEN_EXPIRED_MSG);
            }

            if ((res.status === 429 || res.status === 503) && attempt < this.MAX_RETRIES) {
                const waitSec = parseInt(res.headers.get("Retry-After"), 10);
                const delayMs = (Number.isFinite(waitSec) && waitSec > 0 ? waitSec : Math.pow(2, attempt) * 2) * 1000;
                await new Promise(resolve => setTimeout(resolve, delayMs));
                return this.request(url, options, attempt + 1);
            }

            return res;
        },

        // Hàm xử lý JSON Batching nâng cao cho MS Graph (Tối đa 20 requests/batch)
        async batchRequest(requests, options = {}) {
            const token = TokenManager.getToken();
            const url = "https://graph.microsoft.com/v1.0/$batch";
            const init = Object.assign({}, options, {
                method: "POST",
                headers: {
                    "Authorization": `Bearer ${token}`,
                    "Content-Type": "application/json"
                },
                body: JSON.stringify({ requests })
            });

            let res;
            try {
                res = await TokenManager.originalFetch(url, init);
            } catch (err) {
                if (err && err.name === "AbortError") throw new Error("TaskAborted");
                throw err;
            }

            if (res.status === 401) {
                TokenManager.invalidate();
                throw new Error(this.TOKEN_EXPIRED_MSG);
            }
            return res;
        },

        async resolveSiteId(siteUrl) {
            const url = new URL(siteUrl);
            const hostname = url.hostname;
            const path = url.pathname.replace(/\/$/, "");
            const graphUrl = `https://graph.microsoft.com/v1.0/sites/${hostname}:${path}`;

            const res = await this.request(graphUrl);
            if (!res.ok) throw new Error("Không tìm thấy Site-ID.");
            return await res.json();
        },

        async getDrives(siteId) {
            const url = `https://graph.microsoft.com/v1.0/sites/${siteId}/drives?\$select=name,id,webUrl`;
            const res = await this.request(url);
            if (!res.ok) {
                throw new Error(res.status === 403
                    ? "Tài khoản không có quyền truy cập Site này (403)."
                    : `Không tải được danh sách Drive (HTTP ${res.status}).`);
            }
            const data = await res.json();
            return (data.value || []).filter(d => !/^_\$.*/.test(d.name));
        },

        // Lấy nốt các trang tiếp theo khi response của Batch trả về @odata.nextLink
        async followPaging(firstBody) {
            let items = firstBody.value || [];
            let url = firstBody["@odata.nextLink"] || null;
            while (url) {
                const res = await this.request(url);
                if (!res.ok) break;
                const data = await res.json();
                items = items.concat(data.value || []);
                url = data["@odata.nextLink"] || null;
            }
            return items;
        },

        async getFolderChildren(driveId, itemId, abortSignal = null) {
            let results = [];
            let url = `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${itemId}/children?\$select=id,name,size,folder,webUrl,lastModifiedDateTime&\$top=200`;
            const options = abortSignal ? { signal: abortSignal } : {};

            while (url) {
                const res = await this.request(url, options);
                if (!res.ok) throw new Error("Không thể tải dữ liệu thư mục.");
                const data = await res.json();
                results = results.concat(data.value || []);
                url = data["@odata.nextLink"] || null;
            }
            return results;
        }
    };

    // =====================================================================
    // 5. STYLE MANAGER
    // =====================================================================
    const StyleManager = {
        // BASE_CSS đã tách sang gist gx-style.js (window.GX_STYLES)

        inject(features) {
            if (document.getElementById("gx-toolkit-styles")) return;
            const extraCss = features.map(f => (typeof f.styles === "string" ? f.styles : "")).join("\n");
            const style = document.createElement("style");
            style.id = "gx-toolkit-styles";
            style.textContent = (window.GX_STYLES || "") + "\n" + extraCss;
            document.head.appendChild(style);
        }
    };

    // =====================================================================
    // 6. PANEL HOST
    // =====================================================================
    // Mũi tên sổ xuống của nửa phải nút (xoay 180° khi menu mở — xem .styles của feature)
    const GX_CHEVRON_SVG = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" ' +
        'stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" ' +
        'aria-hidden="true"><polyline points="6 9 12 15 18 9"></polyline></svg>';

    class PanelHost {
        constructor(feature) {
            this.feature = feature;
            this.panelEl = null;
            this.minibarEl = null;
            this.toolbarContainer = null;
        }

        mount(anchorBtn) {
            this._createToolbarButton(anchorBtn);
            this._createPanel();
            this._injectResizeHandles();
            this._createMinibar();
            this._bindCommonEvents();
            this._initResizeLogic();

            if (typeof this.feature.bindEvents === "function") {
                this.feature.bindEvents(this.panelEl, this.minibarEl, this);
            }
        }

        _createToolbarButton(anchorBtn) {
            const container = document.createElement("div");
            container.className = "gx-split-btn-container";

            const mainBtn = document.createElement("button");
            mainBtn.type = "button";
            // KHÔNG clone class của Graph Explorer (fui-Tab: display:grid, min-width:96px,
            // padding:6px) — 2 nửa sẽ lệch nhau. Style tự chứa trong .styles của feature.
            mainBtn.className = "gx-btn-main";
            mainBtn.style.margin = "0";
            mainBtn.title = this.feature.buttonLabel;
            mainBtn.innerHTML = '<span class="gx-toolbar-btn" style="margin:0;">' +
                (this.feature.icon || "") +
                "<span>" + this.feature.buttonLabel + "</span></span>";

            container.appendChild(mainBtn);

            // Nửa phải của nút: mũi tên sổ xuống (▼) + menu các hành động phụ.
            const items = Array.isArray(this.feature.dropdownItems) ? this.feature.dropdownItems : [];
            if (items.length) {
                const toggle = document.createElement("button");
                toggle.type = "button";
                toggle.className = "gx-btn-dropdown-toggle";
                toggle.style.margin = "0";
                toggle.setAttribute("aria-haspopup", "menu");
                toggle.setAttribute("aria-expanded", "false");
                toggle.setAttribute("aria-label", "Tuỳ chọn khác");
                toggle.title = "Tuỳ chọn khác";
                toggle.innerHTML = GX_CHEVRON_SVG;

                const menu = document.createElement("div");
                menu.className = "gx-dropdown-menu";
                menu.setAttribute("role", "menu");
                menu.innerHTML = items.map((it, idx) => {
                    const badge = it.icon ? `<span class="gx-dd-badge">${it.icon}</span>` : "";
                    const desc = it.desc ? `<span class="gx-dd-desc">${it.desc}</span>` : "";
                    return `<button type="button" class="gx-dropdown-item" role="menuitem" data-idx="${idx}">` +
                        badge +
                        '<span class="gx-dd-text">' +
                        `<span class="gx-dd-title">${it.title}</span>` +
                        desc +
                        "</span></button>";
                }).join("");

                container.appendChild(toggle);
                container.appendChild(menu);
                this.dropdownToggle = toggle;
                this.dropdownMenu = menu;
            }

            anchorBtn.insertAdjacentElement("afterend", container);
            this.toolbarContainer = container;
            this.mainBtn = mainBtn;
        }

        _createPanel() {
            const panel = document.createElement("div");
            panel.id = `gx-panel-${this.feature.id}`;
            panel.className = "gx-panel";
            panel.innerHTML = `
                <div class="gx-panel-header">
                    <div class="gx-panel-title">${this.feature.title}</div>
                    <div class="gx-panel-actions">
                        <span class="gx-panel-btn-min" data-action="minimize" title="Thu nhỏ">—</span>
                    </div>
                </div>
                <div class="gx-panel-body">
                    ${this.feature.renderBody()}
                </div>
            `;
            document.body.appendChild(panel);
            this.panelEl = panel;
        }

        _injectResizeHandles() {
            const hTop = document.createElement("div");
            hTop.className = "gx-resizable-handle gx-handle-top";
            const hLeft = document.createElement("div");
            hLeft.className = "gx-resizable-handle gx-handle-left";
            const hTopLeft = document.createElement("div");
            hTopLeft.className = "gx-resizable-handle gx-handle-topleft";

            this.panelEl.appendChild(hTop);
            this.panelEl.appendChild(hLeft);
            this.panelEl.appendChild(hTopLeft);
        }

        _createMinibar() {
            const minibar = document.createElement("div");
            minibar.id = `gx-minibar-${this.feature.id}`;
            minibar.className = "gx-minibar";
            minibar.style.display = "none";
            minibar.innerHTML = `
                <div class="gx-mini-dot"></div>
                <span>${this.feature.shortTitle || this.feature.title}:</span>
                <span class="gx-mini-status">${this.feature.currentStatus || ""}</span>
            `;
            document.body.appendChild(minibar);
            this.minibarEl = minibar;
        }

        _bindCommonEvents() {
            this.mainBtn.addEventListener("click", (e) => {
                e.preventDefault();
                this.show();
                if (typeof this.feature.onShow === "function") {
                    this.feature.onShow(this.panelEl, this.minibarEl, this);
                }
            });

            this.panelEl.querySelector('[data-action="minimize"]').onclick = () => this.minimize();
            this.minibarEl.onclick = () => this.show();

            // Menu sổ xuống của nút quét: mở/đóng, chọn item, đóng khi bấm ra ngoài / Esc.
            if (this.dropdownToggle && this.dropdownMenu) {
                const menu = this.dropdownMenu;
                const toggle = this.dropdownToggle;
                const setOpen = (open) => {
                    menu.classList.toggle("show", open);
                    toggle.setAttribute("aria-expanded", open ? "true" : "false");
                };
                this.setDropdownOpen = setOpen;

                toggle.addEventListener("click", (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    setOpen(!menu.classList.contains("show"));
                });

                menu.addEventListener("click", (e) => {
                    const itemEl = e.target.closest(".gx-dropdown-item");
                    if (!itemEl) return;
                    const item = (this.feature.dropdownItems || [])[Number(itemEl.dataset.idx)];
                    setOpen(false);
                    if (item && typeof item.action === "function") {
                        item.action.call(this.feature, this);
                    }
                });

                document.addEventListener("click", (e) => {
                    if (!this.toolbarContainer.contains(e.target)) setOpen(false);
                });

                document.addEventListener("keydown", (e) => {
                    if (e.key === "Escape") setOpen(false);
                });
            }
        }

        _initResizeLogic() {
            const panel = this.panelEl;
            let isResizing = false;
            let currentHandle = null;
            let startWidth, startHeight, startX, startY;

            panel.addEventListener("mousedown", (e) => {
                const handle = e.target.closest(".gx-resizable-handle");
                if (!handle) return;

                isResizing = true;
                currentHandle = handle;
                startWidth = panel.offsetWidth;
                startHeight = panel.offsetHeight;
                startX = e.clientX;
                startY = e.clientY;

                document.body.style.userSelect = "none";
                e.preventDefault();
            });

            document.addEventListener("mousemove", (e) => {
                if (!isResizing) return;
                const dx = e.clientX - startX;
                const dy = e.clientY - startY;

                if (currentHandle.classList.contains("gx-handle-left") || currentHandle.classList.contains("gx-handle-topleft")) {
                    panel.style.width = `${startWidth - dx}px`;
                }
                if (currentHandle.classList.contains("gx-handle-top") || currentHandle.classList.contains("gx-handle-topleft")) {
                    panel.style.height = `${startHeight - dy}px`;
                }
            });

            document.addEventListener("mouseup", () => {
                if (isResizing) {
                    isResizing = false;
                    currentHandle = null;
                    document.body.style.userSelect = "";
                }
            });
        }

        show() {
            this.panelEl.style.display = "flex";
            this.minibarEl.style.display = "none";
        }

        minimize() {
            this.panelEl.style.display = "none";
            this.minibarEl.style.display = "flex";
        }

        updateMiniStatus(text) {
            const el = this.minibarEl.querySelector(".gx-mini-status");
            if (el) el.textContent = text;
        }
    }

    // =====================================================================
    // 7. FEATURE: SharePoint Storage Analyzer (Tích hợp JSON Batching)
    // =====================================================================
    class StorageAnalyzerFeature {
        constructor() {
            this.id = "sp-storage-analyzer";
            this.title = "📊 Dung Lượng SharePoint";
            this.shortTitle = "Dung lượng SP";
            this.buttonLabel = "Tính Dung Lượng SP";
            this.icon = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21.21 15.89A10 10 0 1 1 8 2.83"></path><path d="M22 12A10 10 0 0 0 12 2v10z"></path></svg>`;

            // Menu sổ xuống cạnh nút quét. Thêm hành động mới = thêm 1 item ở đây.
            this.dropdownItems = [
                {
                    icon: "👥",
                    title: "Xuất ARS",
                    desc: "All User ARS + Deprovision → tab viewer, xuất Excel",
                    action: (host) => this.exportArsWorkflow(host)
                }
            ];

            this.lastDriveSizes = [];
            this.lastTotalGb = 0;
            this.scanTimestamp = "";
            this.currentStatus = "Chờ quét...";

            this.currentView = "list";
            this.activeDriveId = null;
            this.activeDriveName = "";
            this.driveTrees = {};

            this.recycleBinCount = 0;
            this.recycleBinTotalBytes = 0;
            this.siteFullId = null;
            this.isRecycleBinScanned = false;
            this.excludedDrives = [];   // tên các drive bị EXCLUDE_DRIVES loại ở lần quét này

            // Trạng thái ẩn/hiện cột của Tree view (lưu localStorage)
            this.hiddenCols = this.loadColumnPrefs();

            // Trạng thái sắp xếp Tree view: "size" | "date" và "desc" | "asc"
            const sortPrefs = this.loadSortPrefs();
            this.sortKey = sortPrefs.key;
            this.sortDir = sortPrefs.dir;
        }

        // Tên drive có nằm trong EXCLUDE_DRIVES không (hỗ trợ "ABC*")
        isExcludedDrive(name) {
            const n = String(name || "").trim().toUpperCase();
            if (!n) return false;
            return EXCLUDE_DRIVES.some(raw => {
                const pat = String(raw || "").trim().toUpperCase();
                if (!pat) return false;
                return pat.endsWith("*") ? n.startsWith(pat.slice(0, -1)) : n === pat;
            });
        }

        loadColumnPrefs() {
            try {
                const raw = JSON.parse(ConfigStore.get("sp_tree_hidden_cols", "{}"));
                return {
                    date: !!raw.date,
                    size: !!raw.size,
                    bar: !!raw.bar
                };
            } catch (e) {
                return { date: false, size: false, bar: false };
            }
        }

        saveColumnPrefs() {
            ConfigStore.set("sp_tree_hidden_cols", JSON.stringify(this.hiddenCols));
        }

        loadSortPrefs() {
            try {
                const raw = JSON.parse(ConfigStore.get("sp_tree_sort", "{}"));
                return {
                    key: raw.key === "date" ? "date" : "size",
                    dir: raw.dir === "asc" ? "asc" : "desc"
                };
            } catch (e) {
                return { key: "size", dir: "desc" };
            }
        }

        saveSortPrefs() {
            ConfigStore.set("sp_tree_sort", JSON.stringify({ key: this.sortKey, dir: this.sortDir }));
        }

        // Sắp xếp node theo chế độ đang chọn; item không có ngày luôn nằm cuối
        sortNodes(nodes) {
            const mul = this.sortDir === "asc" ? 1 : -1;
            return [...nodes].sort((a, b) => {
                if (this.sortKey === "date") {
                    const ta = Date.parse(a.modifiedRaw || "");
                    const tb = Date.parse(b.modifiedRaw || "");
                    const aMissing = Number.isNaN(ta);
                    const bMissing = Number.isNaN(tb);
                    if (aMissing && bMissing) return b.size - a.size;
                    if (aMissing) return 1;
                    if (bMissing) return -1;
                    if (ta !== tb) return (ta - tb) * mul;
                }
                return (a.size - b.size) * mul;
            });
        }

        applyColumnVisibility(treeViewEl) {
            if (!treeViewEl) return;
            treeViewEl.classList.toggle("col-hidden-date", this.hiddenCols.date);
            treeViewEl.classList.toggle("col-hidden-size", this.hiddenCols.size);
            treeViewEl.classList.toggle("col-hidden-bar", this.hiddenCols.bar);
            /*
            treeViewEl.querySelectorAll(".sp-col-chip").forEach(chip => {
                chip.classList.toggle("active", !this.hiddenCols[chip.dataset.col]);
            });
            */
            treeViewEl.querySelectorAll(".sp-sort-chip").forEach(chip => {
                const isActive = this.sortKey === chip.dataset.key;
                chip.classList.toggle("active", isActive);
                const arrow = chip.querySelector(".sp-sort-dir");
                if (arrow) arrow.textContent = isActive ? (this.sortDir === "asc" ? "↑" : "↓") : "";
            });
        }

        get styles() {
            // CSS .sp-* đã tách sang gist gx-style.js (gộp trong window.GX_STYLES).
            // Chỉ bổ sung chỉnh sửa cho UI mới: nút tách + nút xuất báo cáo.
            return [
                // Split button tự chứa: 2 nửa cùng chiều cao, cùng viền, cùng bo góc ngoài.
                ".gx-split-btn-container { display: inline-flex; align-items: stretch; vertical-align: middle; margin-left: 8px; }",
                ".gx-split-btn-container > button { box-sizing: border-box; height: 32px; margin: 0 !important; padding: 0 12px !important; display: inline-flex; align-items: center; justify-content: center; gap: 6px; font-family: inherit; font-size: 14px; font-weight: 600; line-height: 1; color: #fff !important; background: var(--control-accent-color, #0f6cbd) !important; border: 1px solid var(--control-accent-color, #0f6cbd) !important; cursor: pointer; }",
                ".gx-split-btn-container > button:hover { background: var(--control-accent-color-hover, #106ebe) !important; border-color: var(--control-accent-color-hover, #106ebe) !important; }",
                ".gx-btn-main { border-radius: 4px 0 0 4px !important; border-right: 0 !important; min-width: 0 !important; }",
                ".gx-split-btn-container > .gx-btn-dropdown-toggle { width: 30px; min-width: 30px !important; padding: 0 !important; border-left: 0 !important; border-radius: 0 4px 4px 0 !important; }",
                ".gx-btn-dropdown-toggle svg { display: block; }",
                ".gx-split-btn-container .gx-dropdown-menu { left: 0; right: auto; }",
                ".gx-dropdown-item .gx-dd-desc { color: #5b6472; }",
                ".gx-btn-dropdown-toggle svg { transition: transform .15s ease; }",
                ".gx-btn-dropdown-toggle[aria-expanded=\"true\"] svg { transform: rotate(180deg); }",
                ".sp-footer-actions .sp-copy-btn { border-radius: 8px !important; }",
                ".sp-footer-actions .sp-export-btn { margin-left: 8px; background: #1e9e54 !important; }",
                ".sp-footer-actions .sp-export-btn:hover { background: #178a48 !important; }"
            ].join("\n");
        }

        renderBody() {
            if (!window.GX_HTML || typeof window.GX_HTML.renderBody !== "function") {
                return '<div class="gx-error">Không tải được gx-html.js</div>';
            }
            // `this` chính là instance feature (class này không có property .feature)
            return window.GX_HTML.renderBody(this);
        }

        renderError(title, desc, icon) {
            if (!window.GX_HTML || typeof window.GX_HTML.renderError !== "function") {
                return '<div class="gx-error">Không tải được gx-html.js</div>';
            }
            return window.GX_HTML.renderError(title, desc, icon);
        }

        renderModernList(container) {
            const visualSorted = [...this.lastDriveSizes].sort((a, b) => b.gb - a.gb);
            let html = `<div class="sp-list-container">`;

            visualSorted.forEach(item => {
                const driveUrl = item.webUrl || "#";
                html += `
                    <div class="sp-card-row" data-drive-id="${Utils.escapeHtml(item.id)}" data-drive-name="${Utils.escapeHtml(item.name)}">
                        <div class="sp-card-info">
                            <a href="${driveUrl}" target="_blank" rel="noopener noreferrer" class="sp-drive-link-anchor" title="Mở Drive trên SharePoint (Tab mới)">
                                <div class="sp-drive-icon">📁</div>
                                <div class="sp-drive-name">${Utils.escapeHtml(item.name)}</div>
                            </a>
                        </div>
                        <div class="sp-card-actions">
                            <div class="sp-badge-size">${item.gb.toFixed(2)} GB</div>
                            <button class="sp-tree-open-btn" title="Xem cấu trúc thư mục">🌳</button>
                        </div>
                    </div>
                `;
            });

            if (this.isRecycleBinScanned) {
                const binGb = Utils.bytesToGB(this.recycleBinTotalBytes);
                const binCount = this.recycleBinCount;
                const share = this.lastTotalGb > 0 ? ((binGb / this.lastTotalGb) * 100) : 0;
                const sub = binCount === 0
                    ? "Thùng rác đang trống"
                    : `${binCount} mục trong thùng rác`;
                html += `
                    <div class="sp-card-row sp-row-trash">
                        <div class="sp-card-info">
                            <div class="sp-trash-icon">🗑️</div>
                            <div>
                                <div class="sp-trash-title">Recycle Bin</div>
                                <div class="sp-trash-sub">${sub}</div>
                            </div>
                        </div>
                        <div class="sp-card-actions">
                            <div class="sp-badge-size">${binGb.toFixed(2)} GB</div>
                        </div>
                    </div>
                `;
            }

            html += `</div>`;
            container.innerHTML = html;
        }

        onShow(panelEl, minibarEl, host) {
            this.startAnalyzing(panelEl, minibarEl, host);
        }

        bindEvents(panelEl, minibarEl, host) {
            // (g) Guard null: element nào thiếu thì bỏ qua listener thay vì crash
            const bind = (el, ev, fn) => { if (el) el.addEventListener(ev, fn); };

            // HTML footer do gx-html.js cung cấp: bỏ nút ▼ + menu xuất cũ
            panelEl.querySelectorAll(".sp-copy-dropdown-toggle, .sp-copy-dropdown-menu")
                .forEach(el => el.remove());

            const copyBtn = panelEl.querySelector(".sp-copy-btn");
            const footerActions = panelEl.querySelector(".sp-footer-actions");

            // Nút xuất báo cáo: nằm trong footer nên chỉ hiện sau khi quét xong
            let exportBtn = panelEl.querySelector(".sp-export-btn");
            if (footerActions && !exportBtn) {
                exportBtn = document.createElement("button");
                exportBtn.className = "sp-copy-btn sp-export-btn";
                exportBtn.textContent = "📊 Xuất báo cáo Excel";
                footerActions.appendChild(exportBtn);
            }

            bind(copyBtn, "click", () => {
                this.copyResultsToClipboard(panelEl);
            });

            bind(exportBtn, "click", () => {
                this.exportReportWorkflow();
            });

            bind(panelEl.querySelector(".sp-result"), "click", (e) => {
                const btn = e.target.closest(".sp-tree-open-btn");
                if (!btn) return;
                const row = btn.closest(".sp-card-row");
                this.openTreeView(panelEl, row.dataset.driveId, row.dataset.driveName);
            });

            bind(panelEl.querySelector(".sp-back-btn"), "click", () => {
                this.showListView(panelEl);
            });

            bind(panelEl.querySelector(".sp-tree-container"), "click", (e) => {
                const toggle = e.target.closest(".sp-tree-toggle");
                if (toggle) {
                    e.preventDefault();
                    e.stopPropagation();

                    const nodeEl = e.target.closest(".sp-tree-node");
                    if (nodeEl && nodeEl.classList.contains("sp-tree-folder")) {
                        toggle.classList.toggle("sp-tree-toggle-expanded");

                        setTimeout(() => {
                            this.toggleNode(panelEl, nodeEl.dataset.itemId);
                        }, 180);
                    }
                    return;
                }
            });

            // Chip ẩn/hiện cột trong Tree view
            /*panelEl.querySelector(".sp-col-chips").addEventListener("click", (e) => {
                const chip = e.target.closest(".sp-col-chip");
                if (!chip) return;
                const col = chip.dataset.col;
                if (!(col in this.hiddenCols)) return;

                this.hiddenCols[col] = !this.hiddenCols[col];
                this.saveColumnPrefs();
                this.applyColumnVisibility(panelEl.querySelector(".sp-view-tree"));
            });
            */
            // Nhóm sắp xếp: bấm chip đang bật -> đảo chiều ↑/↓; bấm chip kia -> chuyển cột (mặc định giảm dần)
            bind(panelEl.querySelector(".sp-sort-group"), "click", (e) => {
                const chip = e.target.closest(".sp-sort-chip");
                if (!chip) return;

                if (this.sortKey === chip.dataset.key) {
                    this.sortDir = this.sortDir === "desc" ? "asc" : "desc";
                } else {
                    this.sortKey = chip.dataset.key;
                    this.sortDir = "desc";
                }

                this.saveSortPrefs();
                const treeViewEl = panelEl.querySelector(".sp-view-tree");
                this.applyColumnVisibility(treeViewEl);

                // Re-render ngay từ dữ liệu đã cache trong driveTrees (không gọi lại API)
                const tree = this.driveTrees[this.activeDriveId];
                if (tree && this.currentView === "tree") {
                    this.renderTree(treeViewEl.querySelector(".sp-tree-wrapper-inner"), tree.rootNodes);
                }
            });
        }

        // ===== XUẤT ARS (module gx-ars.js) =====
        // Mở tab viewer rồi lấy All User ARS + Deprovision User qua Graph, đổ vào viewer
        // (search / filter / sort / xuất Excel 3 sheet). Chỉ đọc, không đụng SharePoint.
        async exportArsWorkflow(host) {
            if (!window.GX_ARS || typeof window.GX_ARS.run !== "function") {
                alert("Thiếu module ARS (gx-ars.js). Cài lại bản toolkit mới rồi thử lại.");
                return;
            }

            let win;
            try {
                win = window.open("about:blank", "_blank");
                if (!win) throw new Error("Trình duyệt chặn popup. Cho phép popup từ trang này.");
            } catch (e) {
                alert(e.message || String(e));
                return;
            }
            window.GX_ARS.writeLoadingPage(win);

            const toggle = host && host.dropdownToggle;
            const setStatus = (text) => {
                this.currentStatus = text;
                if (host) host.updateMiniStatus(text);
                if (toggle) toggle.title = text;
            };

            if (toggle) { toggle.disabled = true; toggle.style.opacity = "0.7"; }
            try {
                setStatus("⏳ Đang xuất ARS…");
                const res = await window.GX_ARS.run(setStatus, win);
                setStatus(`✓ ARS ${res.arsCount} · Deprovision ${res.deproCount}`);
            } catch (err) {
                console.error("[GX Toolkit] Xuất ARS lỗi:", err);
                const msg = err && err.message ? err.message : String(err);
                setStatus("✗ " + msg);
                try {
                    win.document.body.innerHTML =
                        '<div style="margin:0;padding:40px;background:#1b1b1f;color:#f66f7e;' +
                        'font-family:-apple-system,sans-serif;font-size:14px;min-height:100vh;box-sizing:border-box;' +
                        'white-space:pre-wrap;">✗ Lỗi: ' + window.GX_ARS.escapeHtml(msg) + "</div>";
                } catch (_) { /* tab viewer đã bị đóng */ }
            } finally {
                if (toggle) { toggle.disabled = false; toggle.style.opacity = "1"; }
            }
        }

        // ===== XUẤT BÁO CÁO EXCEL =====
        // Quét xong -> bấm "Xuất báo cáo Excel" -> dán vùng A4:E24 của file cũ
        // -> lấy cột D làm mốc cũ -> vá vào file mẫu và tải về.
        async exportReportWorkflow() {
            if (!this.lastDriveSizes || this.lastDriveSizes.length === 0) {
                alert("Chưa có dữ liệu quét. Hãy bấm 'Tính Dung Lượng SP' trước.");
                return;
            }

            const pasted = await this.promptMultiline(
                "Nhập mốc quét CŨ",
                "Mở file Excel báo cáo cũ -> chọn vùng A4:E24 -> Ctrl+C -> dán vào đây (Ctrl+V).\n" +
                "Tool sẽ lấy số liệu ở cột D (Data At) làm mốc cũ để so sánh.",
                "",
                "Xuất báo cáo"
            );
            if (pasted === null) return;
            if (!pasted.trim()) {
                alert("Chưa dán dữ liệu vùng A4:E24.");
                return;
            }

            let from;
            try {
                from = SnapshotManager.fromReportRange(pasted);
            } catch (e) {
                alert("Không đọc được vùng A4:E24:\n" + e.message);
                return;
            }

            SnapshotManager.remoteSnapshot = from;
            this.renderSnapshotBar(document.querySelector(".gx-panel"));

            const to = SnapshotManager.currentSnapshot || SnapshotManager.build(
                this.lastDriveSizes,
                this.scanTimestamp,
                this.recycleBinCount,
                Utils.bytesToGB(this.recycleBinTotalBytes)
            );

            // Drive bị loại trừ mà vẫn có dòng trong báo cáo: giữ số liệu mốc cũ
            // để cột D không tụt về 0 (báo cáo không bị "giảm ảo")
            for (const d of DriveLabels.list) {
                if (to.drives[d.code] != null) continue;
                const excluded = this.isExcludedDrive(d.code) || this.isExcludedDrive(d.driveLabel);
                if (excluded && from.drives[d.code] != null) {
                    to.drives[d.code] = from.drives[d.code];
                }
            }

            const progress = this.showProgressModal("Đang tạo báo cáo Excel...", () => {});
            try {
                progress.update(30, "Đang vá số liệu vào file mẫu...");
                const result = await ExcelBuilder.buildBlob(from, to);
                progress.update(90, "Đang đóng gói file...");

                const fname = "SharePoint_Storage_Dashboard_" + to.scannedDate.split("/").join("") + ".xlsx";
                ExcelBuilder.download(result.blob, fname);
                progress.close();

                let delta = 0;
                for (const d of DriveLabels.list) {
                    delta += SnapshotManager.valueOf(to, d.code) - SnapshotManager.valueOf(from, d.code);
                }
                const dir = delta > 0.004
                    ? ("tăng " + delta.toFixed(2))
                    : (delta < -0.004 ? ("giảm " + (-delta).toFixed(2)) : "không đổi");
                alert("Đã xuất " + fname + "\n\nSo sánh: " + from.scannedAt + " -> " + to.scannedAt +
                    "\nTổng chênh lệch: " + dir + " GB");
            } catch (e) {
                progress.close();
                alert("Xuất báo cáo thất bại: " + e.message);
            }
        }

        // Hộp dán nội dung nhiều dòng (textarea) — prompt() của trình duyệt chỉ 1 dòng
        promptMultiline(title, hint, prefill, okLabel) {
            return new Promise((resolve) => {
                const overlay = document.createElement("div");
                overlay.className = "gx-progress-overlay";
                overlay.innerHTML =
                    '<div class="gx-prompt-box">' +
                        '<div class="gx-prompt-title">' + Utils.escapeHtml(title) + '</div>' +
                        '<div class="gx-prompt-hint">' + Utils.escapeHtml(hint || "") + '</div>' +
                        '<textarea class="gx-prompt-textarea" spellcheck="false" placeholder="Dán vùng A4:E24 vào đây... (Ctrl+V)"></textarea>' +
                        '<div class="gx-prompt-actions">' +
                            '<button class="gx-prompt-cancel">Huỷ</button>' +
                            '<button class="gx-prompt-ok">' + Utils.escapeHtml(okLabel || "OK") + '</button>' +
                        '</div>' +
                    '</div>';
                document.body.appendChild(overlay);

                const ta = overlay.querySelector(".gx-prompt-textarea");
                ta.value = prefill || "";
                ta.focus();
                if (prefill) ta.select();

                const done = (val) => { overlay.remove(); resolve(val); };
                overlay.querySelector(".gx-prompt-cancel").onclick = () => done(null);
                overlay.querySelector(".gx-prompt-ok").onclick = () => done(ta.value);
                overlay.addEventListener("mousedown", (e) => { if (e.target === overlay) done(null); });
                ta.addEventListener("keydown", (e) => {
                    if (e.key === "Escape") { e.preventDefault(); done(null); }
                    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); done(ta.value); }
                });
            });
        }


        // Thanh hiển thị trạng thái mốc so sánh trong panel
        renderSnapshotBar(panelEl) {
            try {
                const host = panelEl || document;
                let bar = host.querySelector(".sp-snap-bar");
                if (!bar) {
                    bar = document.createElement("div");
                    bar.className = "sp-snap-bar";
                    bar.style.cssText = "font-size:12px;color:#6c757d;padding:6px 2px 2px;";
                    const target = host.querySelector(".sp-result") || host;
                    if (target && target.parentNode) target.parentNode.insertBefore(bar, target);
                }
                const oldS = SnapshotManager.remoteSnapshot;
                const cur = SnapshotManager.currentSnapshot;
                //bar.textContent = "Mốc cũ: " + (oldS ? oldS.scannedAt : "chưa có") +
                    //" — Mốc mới: " + (cur ? cur.scannedAt : "chưa quét");
            } catch (e) { /* panel may not be ready */ }
        }

        // Quét site theo JSON Batching; LUÔN quét kèm Thùng rác
        async startAnalyzing(panelEl, minibarEl, host) {
            const includeRecycleBin = true;
            const loadingEl = panelEl.querySelector(".sp-loading");
            const loadingText = panelEl.querySelector(".sp-loading-text");
            const resultEl = panelEl.querySelector(".sp-result");
            const footerEl = panelEl.querySelector(".sp-footer");

            if (!loadingEl || !loadingText || !resultEl || !footerEl) {
                console.error("[GX Toolkit] renderBody() thiếu element");
                return;
            }

            loadingEl.style.display = "flex";
            resultEl.innerHTML = "";
            footerEl.style.display = "none";

            this.lastDriveSizes = [];
            this.scanTimestamp = "";
            // Chỉ xoá dữ liệu rác khi thực sự quét rác; nếu không, giữ lại để
            // panel không hiển thị "undefined items" khi chỉ quét drive.
            if (includeRecycleBin) {
                this.recycleBinCount = 0;
                this.recycleBinTotalBytes = 0;
            }
            this.isRecycleBinScanned = includeRecycleBin;

            const updateStatus = (text) => {
                loadingText.textContent = text;
                this.currentStatus = text;
                host.updateMiniStatus(text);
            };

            if (!TokenManager.hasToken()) {
                updateStatus("Đang kết nối Microsoft Graph...");
                await TokenManager.ensureToken();
            }

            if (!TokenManager.hasToken()) {
                loadingEl.style.display = "none";
                resultEl.innerHTML = this.renderError(
                    "Yêu cầu đăng nhập",
                    'Vui lòng bấm nút "Access token" hoặc chạy thử 1 truy vấn bất kỳ trên Graph Explorer để kích hoạt.',
                    "⚠️"
                );
                updateStatus("Lỗi: Chưa có token");
                return;
            }

            try {
                const siteUrl = ConfigStore.get("sp_site_url", DEFAULT_SITE_URL);
                updateStatus(`Đang kết nối: ${siteUrl}...`);

                const site = await GraphAPI.resolveSiteId(siteUrl);
                this.siteFullId = site.id;

                const allDrives = await GraphAPI.getDrives(this.siteFullId);
                const drives = allDrives.filter(d => !this.isExcludedDrive(d.name));
                this.excludedDrives = allDrives
                    .filter(d => this.isExcludedDrive(d.name))
                    .map(d => d.name);
                if (this.excludedDrives.length) {
                    console.info("[GX Toolkit] Bỏ qua drive theo EXCLUDE_DRIVES:", this.excludedDrives);
                }
                let driveSizes = [];
                let totalBytes = 0;

                // ÁP DỤNG JSON BATCHING: Chia nhỏ mảng thành từng cụm tối đa 20 items
                const BATCH_SIZE = 20;
                for (let i = 0; i < drives.length; i += BATCH_SIZE) {
                    const chunk = drives.slice(i, i + BATCH_SIZE);

                    const buildBatchRequests = (driveList) => driveList.map((d) => ({
                        id: d.id,
                        method: "GET",
                        url: `/drives/${d.id}/root/children?\$select=name,size&\$top=200`
                    }));

                    updateStatus(`Quét Batch ổ đĩa (${i + 1} - ${Math.min(i + BATCH_SIZE, drives.length)} / ${drives.length})`
                        + (this.excludedDrives.length ? `\nBỏ qua ${this.excludedDrives.length} drive theo EXCLUDE_DRIVES` : ""));

                    // Gửi batch, tự retry các nhánh đĩa bị throttle (429/503) bên trong batch
                    let pendingDrives = chunk;
                    let pass = 0;

                    while (pendingDrives.length > 0 && pass <= GraphAPI.MAX_RETRIES) {
                        const batchRes = await GraphAPI.batchRequest(buildBatchRequests(pendingDrives));
                        if (!batchRes.ok) throw new Error(`Gặp sự cố khi gửi dữ liệu Batch (HTTP ${batchRes.status}).`);

                        const batchData = await batchRes.json();
                        const throttled = [];

                        for (const response of batchData.responses) {
                            const driveObj = pendingDrives.find(d => d.id === response.id);
                            if (!driveObj) continue;

                            if (response.status === 200) {
                                // Hỗ trợ phân trang: response của batch có thể trả @odata.nextLink nếu >200 item gốc
                                const items = await GraphAPI.followPaging(response.body);
                                let used = 0;
                                for (const item of items) {
                                    if (Utils.isSystemItem(item.name)) continue;
                                    used += item.size || 0;
                                }
                                if (used > 0) {
                                    driveSizes.push({ id: driveObj.id, name: driveObj.name, gb: Utils.bytesToGB(used), bytes: used, webUrl: driveObj.webUrl });
                                    totalBytes += used;
                                }
                            } else if ((response.status === 429 || response.status === 503) && pass < GraphAPI.MAX_RETRIES) {
                                throttled.push(driveObj);
                            } else {
                                console.error(`Thất bại tại nhánh đĩa ${driveObj.name}. Mã trạng thái: ${response.status}`);
                            }
                        }

                        pendingDrives = throttled;
                        if (throttled.length > 0) {
                            pass++;
                            updateStatus(`⏳ ${throttled.length} drive bị giới hạn tốc độ, chờ 3s rồi thử lại...`);
                            await new Promise(resolve => setTimeout(resolve, 3000));
                        }
                    }
                }

                this.lastDriveSizes = driveSizes;
                this.scanTimestamp = Utils.formatDateTime();

                // Luôn quét Thùng rác; lỗi ở bước này không làm hỏng kết quả quét Drive
                updateStatus("Đang quét Thùng rác...");
                try {
                    // Chỉ lấy size (field duy nhất cần dùng) + $top tối đa phổ biến của Graph
                    let binUrl = "https://graph.microsoft.com/beta/sites/" + this.siteFullId +
                        "/recycleBin/items?$select=size&$top=999";

                    while (binUrl) {
                        let res = await GraphAPI.request(binUrl);
                        // Nếu tenant không nhận $top=999 thì hạ về 200 (mức an toàn phổ biến)
                        if (!res.ok && res.status === 400 && binUrl.indexOf("$top=999") !== -1) {
                            binUrl = binUrl.replace("$top=999", "$top=200");
                            res = await GraphAPI.request(binUrl);
                        }
                        if (!res.ok) {
                            console.error("Không thể lấy trang dữ liệu rác kế tiếp.");
                            break;
                        }
                        const data = await res.json();
                        const items = data.value || [];

                        this.recycleBinCount += items.length;

                        for (const item of items) {
                            this.recycleBinTotalBytes += item.size || 0;
                        }

                        updateStatus("Đang quét Thùng rác:\nĐã tìm thấy " + this.recycleBinCount +
                            " mục (~ " + Utils.formatBytes(this.recycleBinTotalBytes) + ")");
                        binUrl = data["@odata.nextLink"] || null;
                    }
                } catch (e) {
                    console.warn("[GX Toolkit] Không quét được Thùng rác:", e);
                    updateStatus("Không quét được Thùng rác — vẫn xuất báo cáo phần Drive.");
                }

                totalBytes += this.recycleBinTotalBytes;

                this.lastTotalGb = Utils.bytesToGB(totalBytes);

                loadingEl.style.display = "none";
                this.renderModernList(resultEl);
                footerEl.style.display = "flex";
                footerEl.querySelector(".sp-total-label").textContent = "Tổng cộng (đã gồm Thùng rác):";
                footerEl.querySelector(".sp-total-value").textContent = `${this.lastTotalGb.toFixed(2)} GB`;
                updateStatus("Đã quét xong (gồm Thùng rác)!"
                    + (this.excludedDrives.length ? ` · bỏ qua ${this.excludedDrives.length} drive` : ""));

                // Giữ kết quả quét thành mốc MỚI trong phiên (không chặn UI nếu lỗi)
                this.stashCurrentSnapshot(updateStatus, includeRecycleBin);

            } catch (error) {
                loadingEl.style.display = "none";
                resultEl.innerHTML = this.renderError("Xảy ra lỗi", error.message, "❌");
                updateStatus("Lỗi kết nối dữ liệu");
            }
        }

        // Dựng mốc MỚI từ kết quả quét vừa xong, chỉ giữ trong RAM phiên này
        stashCurrentSnapshot(updateStatus, includeRecycleBin) {
            try {
                const recycleGb = includeRecycleBin ? Utils.bytesToGB(this.recycleBinTotalBytes) : null;
                const snap = SnapshotManager.build(
                    this.lastDriveSizes,
                    this.scanTimestamp,
                    this.recycleBinCount,
                    recycleGb
                );
                SnapshotManager.currentSnapshot = snap;
                this.renderSnapshotBar(document.querySelector(".gx-panel"));
                /*const oldS = SnapshotManager.remoteSnapshot;
                updateStatus("Mốc mới: " + snap.scannedAt + "." + (oldS
                    ? " So với mốc cũ " + oldS.scannedAt + " — bấm 'Xuất báo cáo Excel' để xuất lại."
                    : " Bấm 'Xuất báo cáo Excel' để nhập mốc cũ và xuất báo cáo."));*/
            } catch (err) {
                console.error("stashCurrentSnapshot", err);
                updateStatus(`Quét xong nhưng dựng mốc mới thất bại: ${err.message}`);
            }
        }

        copyResultsToClipboard(panelEl) {
            if (!this.lastDriveSizes.length) return;
            const excelSorted = [...this.lastDriveSizes].sort((a, b) => a.name.localeCompare(b.name, "vi"));
            let text = `Scanned At: ${this.scanTimestamp}\n`;
            text += "Tên Drive\tDung lượng (GB)\n";
            excelSorted.forEach(item => {
                text += `${item.name}\t${item.gb.toFixed(2)}\n`;
            });

            if (this.isRecycleBinScanned) {
                text += `Recycle Bin (Thùng rác)\t${Utils.bytesToGB(this.recycleBinTotalBytes).toFixed(2)}\n`;
            }

            text += `TỔNG CỘNG\t${this.lastTotalGb.toFixed(2)}\n`;

            const btn = panelEl.querySelector(".sp-copy-btn");
            const original = btn.innerHTML;

            navigator.clipboard.writeText(text).then(() => {
                btn.innerHTML = "✅ Đã copy bảng TSV!";
                btn.classList.add("sp-copy-success");
                setTimeout(() => {
                    btn.innerHTML = original;
                    btn.classList.remove("sp-copy-success");
                }, 2500);
            }).catch(err => {
                alert("Không thể copy.");
            });
        }

        showListView(panelEl) {
            panelEl.querySelector(".sp-view-list").style.display = "flex";
            panelEl.querySelector(".sp-view-tree").style.display = "none";
            this.currentView = "list";
        }

        async openTreeView(panelEl, driveId, driveName) {
            this.currentView = "tree";
            this.activeDriveId = driveId;
            this.activeDriveName = driveName;

            const listView = panelEl.querySelector(".sp-view-list");
            const treeView = panelEl.querySelector(".sp-view-tree");
            const treeContainerInner = treeView.querySelector(".sp-tree-wrapper-inner");
            const treeLoading = treeView.querySelector(".sp-tree-loading");

            listView.style.display = "none";
            treeView.style.display = "flex";
            treeView.querySelector(".sp-tree-drive-name").textContent = driveName;
            this.applyColumnVisibility(treeView);

            if (this.driveTrees[driveId]) {
                treeLoading.style.display = "none";
                this.renderTree(treeContainerInner, this.driveTrees[driveId].rootNodes);
                return;
            }

            treeContainerInner.innerHTML = "";
            treeLoading.style.display = "flex";

            try {
                const items = await GraphAPI.getFolderChildren(driveId, "root");
                const rootNodes = this.mapItemsToNodes(items);
                this.driveTrees[driveId] = { driveName, rootNodes };
                treeLoading.style.display = "none";
                this.renderTree(treeContainerInner, rootNodes);
            } catch (error) {
                treeLoading.style.display = "none";
                treeContainerInner.innerHTML = this.renderError("Xảy ra lỗi", error.message, "❌");
            }
        }

        mapItemsToNodes(items) {
            return items
                .filter(item => !Utils.isSystemItem(item.name))
                .map(item => ({
                    id: item.id,
                    name: item.name,
                    type: item.folder ? "folder" : "file",
                    size: item.size || 0,
                    modified: Utils.formatIsoToVN(item.lastModifiedDateTime),
                    modifiedRaw: item.lastModifiedDateTime || "",
                    webUrl: item.webUrl || "#",
                    loaded: false,
                    expanded: false,
                    children: null
                }));
        }

        findNodeById(nodes, id) {
            for (const node of nodes) {
                if (node.id === id) return node;
                if (node.children) {
                    const found = this.findNodeById(node.children, id);
                    if (found) return found;
                }
            }
            return null;
        }

        async toggleNode(panelEl, itemId) {
            const tree = this.driveTrees[this.activeDriveId];
            if (!tree) return;
            const node = this.findNodeById(tree.rootNodes, itemId);
            if (!node || node.type !== "folder") return;

            const treeContainerInner = panelEl.querySelector(".sp-tree-wrapper-inner");

            if (node.expanded) {
                node.expanded = false;
                this.renderTree(treeContainerInner, tree.rootNodes);
                return;
            }

            if (node.loaded) {
                node.expanded = true;
                this.renderTree(treeContainerInner, tree.rootNodes);
                return;
            }

            node.expanded = true;
            this.renderTree(treeContainerInner, tree.rootNodes);

            try {
                const items = await GraphAPI.getFolderChildren(this.activeDriveId, node.id);
                node.children = this.mapItemsToNodes(items);
                node.loaded = true;
            } catch (error) {
                node.expanded = false;
                alert("Không thể tải thư mục: " + error.message);
            }
            this.renderTree(treeContainerInner, tree.rootNodes);
        }

        renderTree(container, rootNodes) {
            container.innerHTML = this.renderNodes(rootNodes, 0);
        }

        renderNodes(nodes, depth) {
            if (!nodes || nodes.length === 0) return "";
            const sorted = this.sortNodes(nodes);
            const maxSize = nodes.reduce((max, n) => Math.max(max, n.size || 0), 0);

            let html = "";
            sorted.forEach(node => {
                const isFolder = node.type === "folder";
                const percent = maxSize > 0 ? Math.min(100, (node.size / maxSize) * 100) : 0;
                const toggleClass = node.expanded ? "sp-tree-toggle-expanded" : "";
                const toggleIcon = isFolder ? "▶" : "";
                const escapedUrl = Utils.escapeHtml(node.webUrl);

                html += `
                    <div class="sp-tree-node ${isFolder ? "sp-tree-folder" : "sp-tree-file"}" data-item-id="${node.id}" style="--sp-depth:${depth}">
                        <div class="sp-tree-row">
                            <span class="sp-tree-toggle ${toggleClass}">${toggleIcon}</span>
                `;

                if (isFolder) {
                    html += `
                        <a href="${escapedUrl}" target="_blank" rel="noopener noreferrer" class="sp-tree-row-wrapper-link" title="Mở thư mục trên SharePoint (Tab mới)">
                            <span class="sp-tree-icon">📁</span>
                            <span class="sp-tree-name">${Utils.escapeHtml(node.name)}</span>
                        </a>
                    `;
                } else {
                    html += `
                        <a href="${escapedUrl}" target="_blank" rel="noopener noreferrer" class="sp-tree-row-wrapper-link" title="Mở file trên SharePoint (Tab mới)">
                            <span class="sp-tree-icon">📄</span>
                            <span class="sp-tree-name">${Utils.escapeHtml(node.name)}</span>
                        </a>
                    `;
                }

                html += `
                            <span class="sp-tree-size">${Utils.formatBytes(node.size)}</span>
                            <div class="sp-tree-bar-wrap"><div class="sp-tree-bar" style="width:${percent}%"></div></div>
                            <span class="sp-tree-modified" title="Sửa lần cuối: ${node.modified || "—"}">${node.modified || ""}</span>
                        </div>
                `;

                if (isFolder && node.expanded) {
                    if (node.loaded) {
                        html += this.renderNodes(node.children, depth + 1);
                    } else {
                        html += `
                            <div class="sp-tree-node-loading" style="--sp-depth:${depth}">
                                <div class="gx-spinner"></div>
                                <span>Đang tải...</span>
                            </div>
                        `;
                    }
                }
                html += `</div>`;
            });
            return html;
        }

        showProgressModal(title, cancelCallback) {
            const overlay = document.createElement("div");
            overlay.className = "gx-progress-overlay";
            overlay.innerHTML = `
                <div class="gx-progress-box">
                    <div class="gx-progress-title">${title}</div>
                    <div class="gx-progress-bar-bg"><div class="gx-progress-bar-fill"></div></div>
                    <div class="gx-progress-text" style="font-size:12px;color:#666;margin-bottom:16px;white-space:pre-line;">Khởi chạy tác vụ...</div>
                    <button class="gx-progress-btn-cancel">Hủy bỏ</button>
                </div>
            `;
            document.body.appendChild(overlay);

            overlay.querySelector(".gx-progress-btn-cancel").onclick = () => {
                cancelCallback();
                overlay.remove();
            };

            return {
                update(percent, text) {
                    overlay.querySelector(".gx-progress-bar-fill").style.width = `${percent}%`;
                    overlay.querySelector(".gx-progress-text").textContent = text;
                },
                close() { overlay.remove(); }
            };
        }

    }

    // =====================================================================
    // 8. ĐĂNG KÝ VÀ KHỞI CHẠY TOOLKIT
    // =====================================================================
    const FEATURES = [
        new StorageAnalyzerFeature()
    ];

    function findAccessTokenButton() {
        return [...document.querySelectorAll("button")].find(btn => {
            const text = (btn.textContent || btn.innerText || "").trim();
            return text.toLowerCase().includes("access token");
        });
    }

    function createCustomUI() {
        if (!window.GX_STYLES || !window.GX_HTML) {
            console.error("[GX Toolkit] Không mount: thiếu gx-style.js hoặc gx-html.js");
            return;
        }
        if (document.getElementById("gx-toolkit-mounted")) return;
        const sourceBtn = findAccessTokenButton();
        if (!sourceBtn) return;

        StyleManager.inject(FEATURES);

        FEATURES.forEach(feature => {
            const host = new PanelHost(feature);
            host.mount(sourceBtn);
        });

        const marker = document.createElement("span");
        marker.id = "gx-toolkit-mounted";
        marker.style.display = "none";
        sourceBtn.insertAdjacentElement("afterend", marker);
    }

    const observer = new MutationObserver(() => {
        // Đã mount xong thì ngừng quan sát để không đốt CPU trên SPA nặng
        if (document.getElementById("gx-toolkit-mounted")) {
            observer.disconnect();
            return;
        }
        createCustomUI();
    });
    observer.observe(document.documentElement, { childList: true, subtree: true });
})();
