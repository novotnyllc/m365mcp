// The theme loads Mermaid from a public CDN unless a global exists. This one loads the copy on this site, and only for pages with a diagram.
{
  const source = new URL("vendor/mermaid-tiny-12.4.1.js", document.currentScript.src).href;
  let config, loading;
  window.mermaid = {
    initialize(options) { config = options; },
    async render(...args) {
      loading ??= new Promise((resolve, reject) => {
        const script = document.createElement("script");
        script.onload = () => { window.mermaid.initialize(config); resolve(window.mermaid); };
        script.onerror = reject;
        script.src = source;
        document.head.append(script);
      });
      const result = await (await loading).render(...args);
      // Keep text readable on a phone. The diagram scrolls inside its own box.
      const width = Number(/viewBox="[-\d.]+ [-\d.]+ ([\d.]+)/.exec(result.svg)?.[1] ?? 0);
      return { ...result, svg: result.svg.replace("max-width:", `min-width: ${Math.round(width * 0.66)}px; max-width:`) };
    },
  };
}

// Names for controls that the theme leaves without one, or gives the same one.
document$.subscribe(() => requestAnimationFrame(() => {
  document.getElementById("__toc")?.setAttribute("aria-label", "On this page");
  document.querySelectorAll(".md-code__nav").forEach((nav, i) => nav.setAttribute("aria-label", "Code block " + (i + 1)));
}));
