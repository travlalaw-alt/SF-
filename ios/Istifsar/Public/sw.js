/**
 * Copyright 2018 Google Inc. All Rights Reserved.
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *     http://www.apache.org/licenses/LICENSE-2.0
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

// If the loader is already loaded, just stop.
if (!self.define) {
  let registry = {};

  // Used for `eval` and `importScripts` where we can't get script URL by other means.
  // In both cases, it's safe to use a global var because those functions are synchronous.
  let nextDefineUri;

  const singleRequire = (uri, parentUri) => {
    uri = new URL(uri + ".js", parentUri).href;
    return registry[uri] || (
      
        new Promise(resolve => {
          if ("document" in self) {
            const script = document.createElement("script");
            script.src = uri;
            script.onload = resolve;
            document.head.appendChild(script);
          } else {
            nextDefineUri = uri;
            importScripts(uri);
            resolve();
          }
        })
      
      .then(() => {
        let promise = registry[uri];
        if (!promise) {
          throw new Error(`Module ${uri} didn’t register its module`);
        }
        return promise;
      })
    );
  };

  self.define = (depsNames, factory) => {
    const uri = nextDefineUri || ("document" in self ? document.currentScript.src : "") || location.href;
    if (registry[uri]) {
      // Module is already loading or loaded.
      return;
    }
    let exports = {};
    const require = depUri => singleRequire(depUri, uri);
    const specialDeps = {
      module: { uri },
      exports,
      require
    };
    registry[uri] = Promise.all(depsNames.map(
      depName => specialDeps[depName] || require(depName)
    )).then(deps => {
      factory(...deps);
      return exports;
    });
  };
}
define(['./workbox-7e5eb42b'], (function (workbox) { 'use strict';

  self.skipWaiting();
  workbox.clientsClaim();
  /**
   * The precacheAndRoute() method efficiently caches and responds to
   * requests for URLs in the manifest.
   * See https://goo.gl/S9QRab
   */
  workbox.precacheAndRoute([{
    "url": "pwa-maskable-512x512.png",
    "revision": "4e4ad643863fa482533d18d90e38bf7a"
  }, {
    "url": "index.html",
    "revision": "9086b24c2aa3e7479955c0a874160810"
  }, {
    "url": "icon-512.png",
    "revision": "f84ff7c6727fc7ca756c26cc777b3458"
  }, {
    "url": "icon-192.png",
    "revision": "5f5c42dbc0d090c6f69319f0b514e289"
  }, {
    "url": "favicon.svg",
    "revision": "9613c1fe402dfc6e51f908590707c083"
  }, {
    "url": "apple-touch-icon.png",
    "revision": "6fa2fb3e502f777ceb106dab1930f064"
  }, {
    "url": "assets/workbox-window.prod.es5-Bd17z0YL.js",
    "revision": null
  }, {
    "url": "assets/index-DonFsyyZ.css",
    "revision": null
  }, {
    "url": "assets/index-BC8oov-O.js",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-700-normal-C7GcWn11.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-700-normal-BSbyEp0V.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-600-normal-DjDAeNQD.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-600-normal-DT29Q8HW.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-500-normal-eJxPnL1P.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-500-normal-Ck_W4G78.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-400-normal-BpLfq-63.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-ext-400-normal-BeVLg08x.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-700-normal-Cl4F7CZR.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-700-normal-BzSf6GNr.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-600-normal-KrqB56Mw.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-600-normal-Dk5eISD_.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-500-normal-Cd6jVIg7.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-500-normal-BletK1Hp.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-400-normal-CFZh1unN.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-latin-400-normal-Bo5KPYvw.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-700-normal-DrtBj6UE.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-700-normal-9rXc6cUL.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-600-normal-MJZ0liF5.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-600-normal-0pRdybE_.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-500-normal-DPXcppbm.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-500-normal-C4MQITzh.woff2",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-400-normal-EA1o-u_Q.woff",
    "revision": null
  }, {
    "url": "assets/ibm-plex-sans-arabic-arabic-400-normal-CyU-ddYS.woff2",
    "revision": null
  }, {
    "url": "apple-touch-icon.png",
    "revision": "6fa2fb3e502f777ceb106dab1930f064"
  }, {
    "url": "favicon.svg",
    "revision": "9613c1fe402dfc6e51f908590707c083"
  }, {
    "url": "icon-192.png",
    "revision": "5f5c42dbc0d090c6f69319f0b514e289"
  }, {
    "url": "icon-512.png",
    "revision": "f84ff7c6727fc7ca756c26cc777b3458"
  }, {
    "url": "pwa-maskable-512x512.png",
    "revision": "4e4ad643863fa482533d18d90e38bf7a"
  }, {
    "url": "manifest.webmanifest",
    "revision": "449b630c14de8c748171700454b38cac"
  }], {});
  workbox.cleanupOutdatedCaches();
  workbox.registerRoute(new workbox.NavigationRoute(workbox.createHandlerBoundToURL("index.html"), {
    denylist: [/^\/api\//]
  }));

}));
