// Translation helpers for DupliCheck
let translationStartTime = 0;

const supportedLanguages = [
    { code: 'en', name: 'Inglés' },
    { code: 'es', name: 'Español' },
    { code: 'fr', name: 'Francés' },
    { code: 'de', name: 'Alemán' },
    { code: 'pt', name: 'Portugués' },
    { code: 'it', name: 'Italiano' },
    { code: 'nl', name: 'Neerlandés' },
    { code: 'ru', name: 'Ruso' },
    { code: 'zh', name: 'Chino' },
    { code: 'ja', name: 'Japonés' },
    { code: 'ko', name: 'Coreano' },
    { code: 'ar', name: 'Árabe' },
    { code: 'hi', name: 'Hindi' },
    { code: 'sv', name: 'Sueco' },
    { code: 'tr', name: 'Turco' },
    { code: 'pl', name: 'Polaco' },
    { code: 'vi', name: 'Vietnamita' },
    { code: 'id', name: 'Indonesio' },
    { code: 'th', name: 'Tailandés' },
    { code: 'uk', name: 'Ucraniano' },
    { code: 'el', name: 'Griego' },
    { code: 'cs', name: 'Checo' },
    { code: 'hu', name: 'Húngaro' }
];

function detectSourceLanguage(texts) {
    const sample = texts.filter(t => t.trim()).join(' ').slice(0, 2000).toLowerCase();
    const scores = {};
    const langPatterns = {
        es: /\b(el|la|los|las|de|del|en|por|para|con|sin|y|e|o|a|que|es|un|una|se|no|lo|le|su|al|como|más|pero|entre|todo|era|son|han|hay|dos|tan|puede|así|después|aunque|tanto|esa|eso|esos|está|estar|estado|están|vez|según|bien|contra|hasta|durante|parte|otra|otro|nuestra|nuestro|propia|propio|tampoco|valor|varios|sobre|ella|ellas|ellos|nos|os|les)\b/gi,
        en: /\b(the|of|and|to|a|in|is|it|you|that|he|was|for|on|are|as|with|his|they|at|be|this|from|or|by|one|have|not|but|what|all|were|we|when|can|said|there|which|do|their|each|how|up|out|them|then|she|many|some|so|these|would|other|into|has|more|her|two|like|him|see|time|could|no|than|after|first|way|been|who|its|now|people|most|very|just|also|over|new|between|should|may|down|our|such|used|good|about|even|much|because|than|before|through|those|think|still|does|own|here|there)\b/gi,
        fr: /\b(le|la|les|de|du|des|en|un|une|sur|pour|avec|dans|par|est|que|qui|pas|nous|vous|ils|elles|son|ses|leur|leurs|ce|cet|cette|ces|mais|donc|car|ni|ou|où|sont|fait|faire|être|avoir|était|été|comme|plus|tout|tous|toute|toutes|aussi|très|peut|peu|sans|chez|depuis|pendant|alors|bien|mal)\b/gi,
        pt: /\b(o|a|os|as|de|do|da|dos|das|em|no|na|nos|nas|um|uma|para|por|com|sem|e|ou|que|é|são|não|se|ele|ela|eles|elas|seu|sua|seus|suas|este|esta|estes|estas|esse|essa|isso|mais|mas|como|era|ser|tem|têm|havia|foi|foram|será|pode|muito|bem|ruim|sobre|entre|depois|antes|durante|através|contra|desde|até|já|ainda|tudo|todos|todas|também|assim|quando|onde|como|porque|pelo|pela)\b/gi
    };
    for (const [lang, pattern] of Object.entries(langPatterns)) {
        const matches = sample.match(pattern);
        scores[lang] = matches ? matches.length : 0;
    }
    const sorted = Object.entries(scores).sort((a, b) => b[1] - a[1]);
    return sorted[0][1] > 0 ? sorted[0][0] : 'en';
}

function populateLanguageOptions() {
    languageSelect.innerHTML = supportedLanguages
        .map(lang => `<option value="${lang.code}">${lang.name}</option>`)
        .join('');
    languageSelect.value = currentTargetLanguage;
}

function updateTranslationUI() {
    const offline = !navigator.onLine;
    translateBtn.disabled = paragraphs.length === 0 || offline;
    restoreLanguageBtn.disabled = !isTranslatedVersion;
    languageStatus.textContent = offline
        ? 'Sin conexión: la traducción requiere internet'
        : isTranslatedVersion
            ? `Idioma actual: ${supportedLanguages.find(l => l.code === currentTargetLanguage)?.name || currentTargetLanguage}`
            : 'Idioma actual: Original';
}

function setTranslationProgress(done, total) {
    if (!translationProgress || !translationProgressBar || !translationProgressText) return;
    const pct = total > 0 ? Math.round((done / total) * 100) : 0;
    translationProgress.style.display = 'block';
    translationProgressBar.style.width = pct + '%';
    translationProgressText.textContent = `${done}/${total} (${pct}%)`;

    const remaining = Math.max(0, total - done);
    const translatedLabel = `${done} de ${total} traducidos`;
    const remainingLabel = remaining === 0 ? 'Completado' : `${remaining} faltantes`;

    if (loadingSubText) {
        loadingSubText.textContent = `${translatedLabel} · ${remainingLabel}`;
        loadingSubText.style.display = 'block';
    }

    if (translationStartTime > 0) {
        const elapsed = (Date.now() - translationStartTime) / 1000;
        const rate = elapsed > 0 ? done / elapsed : 0;
        const etaSec = rate > 0 ? Math.round(remaining / rate) : null;
        translationETA.textContent = etaSec !== null ? `ETA: ${formatSeconds(etaSec)}` : 'ETA: --:--';
        translationSpeed.textContent = `Vel: ${rate.toFixed(2)} p/s`;
        if (loadingSubText && remaining > 0) {
            loadingSubText.textContent = `${translatedLabel} · ${remainingLabel} · ETA ${formatSeconds(etaSec ?? 0)}`;
        }
    }

    if (done >= total) {
        setTimeout(() => {
            translationProgress.style.display = 'none';
            translationProgressBar.style.width = '0%';
            translationETA.textContent = 'ETA: 00:00';
            translationSpeed.textContent = 'Vel: 0.00 p/s';
            translationStartTime = 0;
            if (loadingSubText) {
                loadingSubText.textContent = '';
                loadingSubText.style.display = 'none';
            }
        }, 800);
    }
}

function formatSeconds(sec) {
    if (sec == null) return '--:--';
    const s = Number(sec);
    const mm = Math.floor(s / 60);
    const ss = Math.floor(s % 60);
    return `${String(mm).padStart(2, '0')}:${String(ss).padStart(2, '0')}`;
}

async function translateDocument() {
    if (paragraphs.length === 0) return;
    if (!navigator.onLine) {
        alert('Necesitas conexión a internet para traducir el documento.');
        return;
    }

    const target = languageSelect.value;
    if (!target) return;

    showLoading(`Traduciendo documento a ${languageSelect.options[languageSelect.selectedIndex].text}...`, 'Preparando traducción...');
    try {
        const textBlocks = paragraphs.map(p => p.originalText || p.text);
        const source = detectSourceLanguage(textBlocks);
        const total = textBlocks.length;
        translationStartTime = Date.now();
        setTranslationProgress(0, total);
        const { translations, failures } = await fetchTranslatedText(textBlocks, source, target, (done, tot) => {
            setTranslationProgress(done, tot);
        });

        if (!translations || translations.length !== textBlocks.length) {
            throw new Error('No se pudo obtener texto traducido correctamente.');
        }

        paragraphs = paragraphs.map((p, idx) => ({
            ...p,
            text: translations[idx] || p.text
        }));

        if (failures.length > 0) {
            alert(`Traducción completada con ${failures.length} párrafos sin traducir; se mantuvo el texto original en esos casos.`);
        }

        isTranslatedVersion = true;
        currentTargetLanguage = target;
        analyzeAndRender();
        updateTranslationUI();
    } catch (err) {
        console.error(err);
        alert('Error al traducir el documento: ' + err.message);
    } finally {
        hideLoading();
    }
}

async function fetchTranslatedText(textBlocks, source, target, onProgress) {
    const total = textBlocks.length;
    const translated = new Array(total).fill(null);
    const failures = [];
    let nextIndex = 0;
    const concurrency = 3;

    async function worker() {
        while (nextIndex < total) {
            const idx = nextIndex++;
            const block = textBlocks[idx];
            const trimmed = block.trim();

            if (!trimmed) {
                translated[idx] = '';
                onProgress?.(translated.filter(v => v !== null).length, total);
                continue;
            }

            try {
                translated[idx] = await translateParagraph(trimmed, source, target);
            } catch (err) {
                console.warn(`Párrafo ${idx} no se pudo traducir:`, err);
                translated[idx] = block;
                failures.push(idx);
            }

            onProgress?.(translated.filter(v => v !== null).length, total);
        }
    }

    await Promise.all(Array.from({ length: Math.min(concurrency, total) }, worker));
    return { translations: translated, failures };
}

const MAX_TRANSLATION_CHARS = 450;

function splitTextForTranslation(text, maxLength = MAX_TRANSLATION_CHARS) {
    const chunks = [];
    let start = 0;

    while (start < text.length) {
        let end = Math.min(text.length, start + maxLength);
        if (end === text.length) {
            chunks.push(text.slice(start).trim());
            break;
        }

        const slice = text.slice(start, end);
        const boundary = Math.max(
            slice.lastIndexOf('. '),
            slice.lastIndexOf('? '),
            slice.lastIndexOf('! '),
            slice.lastIndexOf('\n'),
            slice.lastIndexOf('; '),
            slice.lastIndexOf(', '),
            slice.lastIndexOf(' ')
        );

        if (boundary > Math.floor(maxLength * 0.4)) {
            end = start + boundary + 1;
        }

        chunks.push(text.slice(start, end).trim());
        start = end;
        while (start < text.length && text[start] === ' ') start++;
    }

    return chunks;
}

async function translateParagraph(text, source, target) {
    const chunks = text.length > MAX_TRANSLATION_CHARS ? splitTextForTranslation(text) : [text];
    const translatedChunks = [];

    for (const chunk of chunks) {
        translatedChunks.push(await translateChunk(chunk, source, target));
    }

    return translatedChunks.join(' ').replace(/\s+/g, ' ').trim();
}

async function translateChunk(chunkText, source, target) {
    function timeoutFetch(url, options = {}, timeout = 12000) {
        return new Promise((resolve, reject) => {
            const controller = ('AbortController' in window) ? new AbortController() : null;
            if (controller) options.signal = controller.signal;
            const timer = setTimeout(() => {
                controller?.abort();
                reject(new Error('Timeout de traducción'));
            }, timeout);

            fetch(url, options).then(res => {
                clearTimeout(timer);
                resolve(res);
            }).catch(err => {
                clearTimeout(timer);
                reject(err);
            });
        });
    }

    const endpoints = [
        {
            type: 'libretranslate',
            name: 'LibreTranslate',
            request: async () => {
                const url = 'https://translate.argosopentech.com/translate';
                const response = await timeoutFetch(url, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ q: chunkText, source: 'auto', target, format: 'text' })
                }, 12000);
                if (!response.ok) {
                    throw new Error(`LibreTranslate ${response.status}`);
                }
                return response.json();
            }
        },
        {
            type: 'mymemory',
            name: 'MyMemory',
            request: async () => {
                const url = `https://api.mymemory.translated.net/get?q=${encodeURIComponent(chunkText)}&langpair=${source}|${encodeURIComponent(target)}`;
                const response = await timeoutFetch(url, { mode: 'cors' }, 12000);
                if (!response.ok) {
                    throw new Error(`MyMemory ${response.status}`);
                }
                return response.json();
            }
        },
        {
            type: 'google',
            name: 'Google Translate (Direct)',
            request: async () => {
                const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=auto&tl=${target}&dt=t&q=${encodeURIComponent(chunkText)}`;
                const response = await timeoutFetch(url, { mode: 'cors' }, 10000);
                if (!response.ok) {
                    throw new Error(`Google Translate ${response.status}`);
                }
                return response.json();
            }
        },
        {
            type: 'google',
            name: 'Google Translate (Proxy)',
            request: async () => {
                const googleUrl = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=auto&tl=${target}&dt=t&q=${encodeURIComponent(chunkText)}`;
                const proxyUrl = `https://api.allorigins.win/raw?url=${encodeURIComponent(googleUrl)}`;
                const response = await timeoutFetch(proxyUrl, { mode: 'cors' }, 12000);
                if (!response.ok) {
                    throw new Error(`AllOrigins proxy ${response.status}`);
                }
                return response.json();
            }
        }
    ];

    for (const endpoint of endpoints) {
        try {
            const result = await endpoint.request();
            const parsed = parseTranslationResult(endpoint.type, result);
            if (parsed && parsed.length > 0) {
                return parsed.join('\n\n');
            }
        } catch (fetchError) {
            console.warn(`El endpoint de traducción falló (${endpoint.name}):`, fetchError);
            continue;
        }
    }

    throw new Error('No se pudo conectar a ningún servicio de traducción disponible.');
}

function parseTranslationResult(type, result) {
    if (!result) return null;
    if (type === 'libretranslate' && result.translatedText) {
        return [result.translatedText];
    }
    if (type === 'mymemory' && result.responseData?.translatedText) {
        const text = result.responseData.translatedText;
        if (result.responseStatus && result.responseStatus >= 400) return null;
        if (/INVALID LANGUAGE PAIR|INVALID SOURCE LANGUAGE/i.test(text)) return null;
        return [text];
    }
    if (type === 'google' && Array.isArray(result) && Array.isArray(result[0])) {
        return result[0].map(item => item[0]).filter(Boolean);
    }
    return null;
}

function restoreDocumentLanguage() {
    if (paragraphs.length === 0) return;
    paragraphs = paragraphs.map(p => ({
        ...p,
        text: p.originalText || p.text
    }));
    isTranslatedVersion = false;
    analyzeAndRender();
    updateTranslationUI();
}

window.addEventListener('online', updateTranslationUI);
window.addEventListener('offline', updateTranslationUI);
