/** What the app says about itself and which features it has. */
export default async function hello() {
  const { host, platform, version } = Office.context.diagnostics;
  const sets = {
    Word: ['WordApi', '1.9', 'WordApiDesktop', '1.4'],
    Excel: ['ExcelApi', '1.20', 'ExcelApiDesktop', '1.1'],
    PowerPoint: ['PowerPointApi', '1.10', 'PowerPointApi', '1.9'],
  }[host.toString() as 'Word' | 'Excel' | 'PowerPoint'];
  const has = Office.context.requirements.isSetSupported;
  return {
    host,
    platform,
    version,
    browser: navigator.userAgent,
    url: Office.context.document.url,
    sets: sets && {
      [`${sets[0]} ${sets[1]}`]: has(sets[0], sets[1]),
      [`${sets[2]} ${sets[3]}`]: has(sets[2], sets[3]),
    },
  };
}
