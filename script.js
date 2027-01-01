/* HTMLを書き換えずに見た目を補助するスクリプト。外部への通信はありません。 */
(function () {
  "use strict";

  function init() {
    var title = document.querySelector("h1");
    if (title) title.classList.add("ds-title");
    wrapLooseText();
    markLinkItems();
    wrapTables();
    buildToc();
    buildTopButton();
    paintBrowserBar();
  }

  /* タグで囲まれていないベタ書き文章を、段落と同じ余白になるようまとめる */
  function wrapLooseText() {
    var INLINE = /^(A|ABBR|B|BIG|BR|CITE|CODE|DEL|EM|FONT|I|IMG|INS|KBD|MARK|Q|RUBY|S|SMALL|SPAN|STRONG|SUB|SUP|TIME|U|WBR)$/;

    document.querySelectorAll("body, main, article, section").forEach(function (box) {
      var run = [];

      function flush() {
        var hasText = run.some(function (n) {
          return n.nodeType !== Node.COMMENT_NODE && n.textContent.trim() !== "";
        });
        if (hasText) {
          var div = document.createElement("div");
          div.className = "ds-text";
          box.insertBefore(div, run[0]);
          run.forEach(function (n) { div.appendChild(n); });
        }
        run = [];
      }

      Array.from(box.childNodes).forEach(function (node) {
        var inline = node.nodeType !== Node.ELEMENT_NODE || INLINE.test(node.tagName);
        if (inline) run.push(node);
        else flush();
      });
      flush();
    });
  }

  /* リンクだけが入った箇条書きは、行全体を押せるようにする */
  function markLinkItems() {
    document.querySelectorAll("ul > li").forEach(function (li) {
      if (li.closest("footer, nav") || li.children.length !== 1) return;
      var a = li.firstElementChild;
      if (a.tagName === "A" && a.textContent.trim() &&
          a.textContent.trim() === li.textContent.trim()) {
        li.classList.add("ds-link");
      }
    });
  }

  /* 幅の広い表は、表だけ横スクロールさせる */
  function wrapTables() {
    document.querySelectorAll("table").forEach(function (table) {
      if (table.parentElement.closest("table")) return;
      var div = document.createElement("div");
      div.className = "ds-table";
      table.before(div);
      div.appendChild(table);
    });
  }

  /* 大きな見出しが3つ以上あれば目次を作る。h1が複数あるときは、h1を章として載せる */
  function buildToc() {
    var heads = Array.from(document.querySelectorAll("h1, h2, h3")).filter(function (h) {
      return !h.closest("footer, nav, aside") && h.textContent.trim();
    });
    var hasChapters = heads.filter(function (h) { return h.tagName === "H1"; }).length > 1;
    if (!hasChapters) heads = heads.filter(function (h) { return h.tagName !== "H1"; });
    if (heads.filter(function (h) { return h.tagName !== "H3"; }).length < 3) return;

    var toc = document.createElement("details");
    toc.className = "ds-toc";
    var summary = document.createElement("summary");
    summary.textContent = "目次";
    var nav = document.createElement("nav");
    nav.setAttribute("aria-label", "目次");
    toc.append(summary, nav);

    var links = heads.map(function (h, i) {
      if (!h.id) {
        var id = "section-" + (i + 1);
        while (document.getElementById(id)) id += "-x";
        h.id = id;
      }
      var a = document.createElement("a");
      a.href = "#" + encodeURIComponent(h.id);
      a.textContent = h.textContent.trim();
      var depth = Number(h.tagName.charAt(1)) - (hasChapters ? 1 : 2);
      if (depth > 0) a.className = depth === 1 ? "ds-sub" : "ds-sub2";
      else if (hasChapters) a.className = "ds-chapter";
      nav.appendChild(a);
      return a;
    });

    var h1 = document.querySelector("h1");
    var home = h1 && (h1.closest("header") || h1);
    var outer = home;
    while (outer && !/^(BODY|MAIN)$/.test(outer.parentElement.tagName)) outer = outer.parentElement;
    if (home) home.after(toc);
    else document.body.prepend(toc);
    document.documentElement.classList.add("ds-has-toc");

    /* 広い画面では開いたまま、狭い画面では閉じておく */
    var wide = window.matchMedia("(min-width: 78rem)");
    function fit() {
      toc.open = wide.matches;
      summary.tabIndex = wide.matches ? -1 : 0;
      /* h1がsectionなどの中にあるときは、外側へ出してページの最後まで追従させる */
      if (outer === home) return;
      toc.style.marginTop = "";
      if (wide.matches) {
        outer.before(toc);
        toc.style.marginTop =
          home.getBoundingClientRect().bottom - outer.getBoundingClientRect().top + 40 + "px";
      } else {
        home.after(toc);
      }
    }
    fit();
    wide.addEventListener("change", fit);
    nav.addEventListener("click", function (e) {
      if (e.target.closest("a") && !wide.matches) toc.open = false;
    });

    /* いま読んでいる見出しに印を付ける */
    onScroll(function () {
      var now = -1;
      heads.forEach(function (h, i) {
        if (h.getBoundingClientRect().top <= window.innerHeight * 0.3) now = i;
      });
      links.forEach(function (a, i) {
        if (i === now) a.setAttribute("aria-current", "location");
        else a.removeAttribute("aria-current");
      });
    });
  }

  function buildTopButton() {
    var button = document.createElement("button");
    button.type = "button";
    button.className = "ds-top";
    button.setAttribute("aria-label", "ページの先頭へ戻る");
    button.innerHTML =
      '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" ' +
      'stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
      '<path d="M12 19V5M6 11l6-6 6 6"/></svg>';
    button.addEventListener("click", function () { window.scrollTo(0, 0); });
    document.body.appendChild(button);
    onScroll(function () {
      button.classList.toggle("is-shown", window.scrollY > 600);
    });
  }

  /* スマホのブラウザ上部の色を、ライト・ダークそれぞれの帯の色に揃える */
  function paintBrowserBar() {
    var h1 = document.querySelector("h1");
    if (!h1 || document.querySelector('meta[name="theme-color"]')) return;
    var meta = document.createElement("meta");
    meta.name = "theme-color";
    document.head.appendChild(meta);
    function paint() {
      var color = getComputedStyle(h1).backgroundColor;
      if (color === "rgba(0, 0, 0, 0)") color = getComputedStyle(document.documentElement).backgroundColor;
      meta.content = color;
    }
    paint();
    window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", paint);
    new MutationObserver(paint).observe(document.documentElement, { attributeFilter: ["data-theme"] });
  }

  /* スクロール時の処理を1フレームに1回へまとめる */
  function onScroll(fn) {
    var waiting = false;
    function run() { waiting = false; fn(); }
    function request() {
      if (!waiting) { waiting = true; requestAnimationFrame(run); }
    }
    window.addEventListener("scroll", request, { passive: true });
    window.addEventListener("resize", request);
    fn();
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
