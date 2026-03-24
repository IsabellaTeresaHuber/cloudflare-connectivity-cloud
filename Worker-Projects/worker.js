export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const parts = url.hostname.split('.');

    // LOGIK 1: Die Partner-Maschine (Speziell für ConnectivityCloud)
    // Erkennt URLs wie: partnername.connectivitycloud.isabellateresahuber.de
    if (parts.length >= 4 && parts[1].toLowerCase() === 'connectivitycloud') {
      const partner = parts[0].toUpperCase(); // "SVA", "BECHTLE", etc.
      const project = parts[1].toLowerCase(); // "connectivitycloud"
      
      // Nur ein Beispiel, wie der Pfad dann aussehen müsste:
      const targetPath = `/connectivitycloud/English${url.pathname === '/' ? '/index.html' : url.pathname}`;
      const response = await env.ASSETS.fetch(new Request(new URL(targetPath, url.origin), request));

      // Hier passiert die Live-Anpassung nur für diesen Ordner
      if (response.status === 200 && response.headers.get("content-type")?.includes("text/html")) {
        return new HTMLRewriter()
          .on(".partner-name", { // Ersetzt alles mit class="partner-name"
            element(e) { e.setInnerContent(partner); }
          })
          .on("h1", { // Optional: Setzt den Partner in die Hauptüberschrift
            element(e) { e.setInnerContent(`Cloudflare & ${partner}: Connectivity Cloud`); }
          })
          .transform(response);
      }
      return response;
    }

    // LOGIK 2: Dein bisheriges System (Mama, MSSP)
    // Bleibt exakt so, wie es aktuell ist.
    if (parts.length >= 3 && parts[0] !== 'www') {
      const folder = parts[0].toLowerCase();
      const targetPath = `/${folder}${url.pathname === '/' ? '/index.html' : url.pathname}`;
      return env.ASSETS.fetch(new Request(new URL(targetPath, url.origin), request));
    }

    return env.ASSETS.fetch(request);
  }
};