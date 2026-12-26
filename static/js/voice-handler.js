// static/js/voice-handler.js

// Bezpečné vložení textu do DOM (ochrana proti XSS)
function escapeHtml(value) {
    return String(value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

const voiceButton = document.getElementById('voice-button');
const voiceResult = document.getElementById('voice-result');
const loadingIndicator = document.getElementById('loading-indicator');

let recognition;
let isListening = false;
let mediaRecorder = null;
let mediaStream = null;
let recordedChunks = [];
let recordingTimer = null;
const MAX_RECORDING_MS = 60000; // hlasový příkaz; chrání free limit Groqu

// Záložní rozpoznávání v prohlížeči (Web Speech API, hlavně Chrome).
// Primární cesta je nahrávka přes MediaRecorder -> Groq Whisper na serveru,
// která funguje i v prohlížečích bez Web Speech API.
try {
    window.SpeechRecognition = window.SpeechRecognition || webkitSpeechRecognition;
    recognition = new window.SpeechRecognition();
    recognition.continuous = false;
    recognition.interimResults = false;
    recognition.lang = 'cs-CZ';
    recognition.maxAlternatives = 1;

    recognition.onstart = () => {
        isListening = true;
        voiceButton.classList.add('active');
        if (!voiceResult.textContent.includes('prohlížeči')) {
            voiceResult.textContent = 'Naslouchám...';
        }
        loadingIndicator.style.display = 'inline-block';
    };

    recognition.onend = () => {
        isListening = false;
        voiceButton.classList.remove('active');
        loadingIndicator.style.display = 'none';
    };

    recognition.onresult = (event) => {
        const transcript = event.results[0][0].transcript.trim();
        voiceResult.textContent = `Rozpoznáno: ${transcript}`;
        sendVoiceCommandToServer(transcript);
    };

    recognition.onerror = (event) => {
        console.error('Chyba při hlasovém rozpoznávání:', event.error);
        voiceResult.textContent = `Chyba: ${event.error}`;
        isListening = false;
        voiceButton.classList.remove('active');
        loadingIndicator.style.display = 'none';
    };
} catch (error) {
    recognition = null;
    console.info('Web Speech API není podporováno, použije se nahrávka přes Groq Whisper.');
}

function canRecordAudio() {
    return !!(navigator.mediaDevices && navigator.mediaDevices.getUserMedia && window.MediaRecorder);
}

function pickRecordingMimeType() {
    const candidates = ['audio/webm;codecs=opus', 'audio/webm', 'audio/mp4', 'audio/ogg;codecs=opus', 'audio/ogg'];
    return candidates.find((type) => MediaRecorder.isTypeSupported(type)) || '';
}

function extensionForMimeType(mimeType) {
    if (mimeType.includes('mp4')) return 'm4a';
    if (mimeType.includes('ogg')) return 'ogg';
    if (mimeType.includes('wav')) return 'wav';
    return 'webm';
}

function stopRecordingTracks() {
    if (recordingTimer) {
        clearTimeout(recordingTimer);
        recordingTimer = null;
    }
    if (mediaStream) {
        mediaStream.getTracks().forEach((track) => track.stop());
        mediaStream = null;
    }
}

async function startGroqRecording() {
    try {
        mediaStream = await navigator.mediaDevices.getUserMedia({ audio: true });
    } catch (error) {
        console.error('Mikrofon není dostupný:', error);
        if (recognition) {
            voiceResult.textContent = 'Mikrofon pro nahrávku není dostupný, zkouším rozpoznávání v prohlížeči...';
            recognition.start();
        } else {
            voiceResult.textContent = 'Mikrofon není dostupný. Povolte prosím přístup k mikrofonu.';
        }
        return;
    }

    const mimeType = pickRecordingMimeType();
    recordedChunks = [];
    mediaRecorder = mimeType ? new MediaRecorder(mediaStream, { mimeType }) : new MediaRecorder(mediaStream);
    mediaRecorder.ondataavailable = (event) => {
        if (event.data && event.data.size > 0) recordedChunks.push(event.data);
    };
    mediaRecorder.onstop = () => {
        const type = mediaRecorder.mimeType || mimeType || 'audio/webm';
        const blob = new Blob(recordedChunks, { type });
        stopRecordingTracks();
        mediaRecorder = null;
        isListening = false;
        voiceButton.classList.remove('active');
        if (blob.size === 0) {
            voiceResult.textContent = 'Nahrávka je prázdná, zkuste to prosím znovu.';
            loadingIndicator.style.display = 'none';
            return;
        }
        sendAudioToServer(blob, type);
    };
    mediaRecorder.start();
    isListening = true;
    voiceButton.classList.add('active');
    loadingIndicator.style.display = 'inline-block';
    voiceResult.textContent = 'Nahrávám... mluvte a pak klikněte znovu pro odeslání.';
    recordingTimer = setTimeout(() => {
        if (mediaRecorder && mediaRecorder.state === 'recording') mediaRecorder.stop();
    }, MAX_RECORDING_MS);
}

function fallbackToBrowserRecognition(message) {
    if (!recognition) return false;
    voiceResult.textContent = `${message} Zkouším rozpoznávání v prohlížeči – mluvte znovu...`;
    try {
        recognition.start();
        return true;
    } catch (error) {
        return false;
    }
}

function sendAudioToServer(blob, mimeType) {
    loadingIndicator.style.display = 'inline-block';
    voiceResult.textContent = 'Přepisuji nahrávku přes Groq Whisper...';

    const formData = new FormData();
    formData.append('audio', blob, `hlasovy-prikaz.${extensionForMimeType(mimeType)}`);
    const csrfToken = document.querySelector('meta[name="csrf-token"]')?.content;

    fetch('/voice-transcribe', {
        method: 'POST',
        headers: {
            'X-Requested-With': 'XMLHttpRequest',
            ...(csrfToken ? { 'X-CSRFToken': csrfToken } : {})
        },
        body: formData
    })
    .then(async (response) => {
        const data = await response.json().catch(() => ({}));
        if (!data.success && ['groq_not_configured', 'rate_limited', 'groq_unavailable'].includes(data.code)) {
            if (fallbackToBrowserRecognition(data.error || 'Groq Whisper není dostupný.')) return null;
        }
        return data;
    })
    .then((data) => {
        if (!data) return;
        if (data.success && data.dry_run) {
            displayVoicePreview(data);
        } else if (data.success) {
            displaySuccessResult(data);
            handleVoiceAction(data);
        } else {
            displayErrorResult(data);
        }
    })
    .catch((error) => {
        console.error('Chyba při odesílání nahrávky:', error);
        if (!fallbackToBrowserRecognition('Nepodařilo se odeslat nahrávku na server.')) {
            voiceResult.textContent = 'Nepodařilo se odeslat nahrávku na server.';
        }
    })
    .finally(() => {
        if (!isListening) loadingIndicator.style.display = 'none';
    });
}

// Funkce pro spuštění/nastavení hlasového vstupu
voiceButton.addEventListener('click', () => {
    if (mediaRecorder && mediaRecorder.state === 'recording') {
        mediaRecorder.stop();
    } else if (isListening && recognition) {
        recognition.stop();
    } else if (canRecordAudio()) {
        startGroqRecording();
    } else if (recognition) {
        recognition.start();
    } else {
        voiceResult.textContent = 'Hlasové ovládání není v tomto prohlížeči podporováno.';
    }
});

// Funkce pro odeslání rozpoznaného textu (hlasového příkazu) na server
function sendVoiceCommandToServer(text) {
    // Zobrazení indikátoru načítání, protože odesíláme data a čekáme na odpověď
    loadingIndicator.style.display = 'inline-block'; 
    voiceResult.textContent = `Zpracovávám: "${text}"`; // Indikace zpracování

    fetch('/voice-command', { // Cílová URL na serveru
        method: 'POST', // Metoda HTTP požadavku
        headers: {
            'Content-Type': 'application/json',
            'X-Requested-With': 'XMLHttpRequest'
        },
        body: JSON.stringify({ command: text, dry_run: true })
    })
    .then(response => response.json())
    .then(data => {
        if (data.success) {
            if (data.dry_run) {
                displayVoicePreview(data);
            } else {
                // Pokud server odpověděl úspěšně, zobrazíme výsledek a provedeme akci
                displaySuccessResult(data); // Zobrazí formátovaný úspěšný výsledek
                handleVoiceAction(data);    // Provede akci na základě rozpoznaných entit
            }
        } else {
            // Pokud server odpověděl s chybou, zobrazíme ji
            displayErrorResult(data);
        }
    })
    .catch(error => {
        // Zpracování chyb sítě nebo jiných problémů s fetch požadavkem
        console.error('Chyba při odesílání hlasového příkazu:', error);
        voiceResult.textContent = 'Nepodařilo se odeslat hlasový příkaz na server.';
    })
    .finally(() => {
        // Skryjeme indikátor načítání po dokončení (ať už úspěšně nebo neúspěšně)
        loadingIndicator.style.display = 'none';
    });
}

// Zobrazení úspěšného výsledku zpracování serverem
function displaySuccessResult(data) {
    // Sestavení HTML pro zobrazení výsledků a entit
    voiceResult.innerHTML = `
        <div class="voice-result-success">
            <p>Úspěšně zpracováno</p>
            <ul>
                ${Object.entries(data.entities).map(([key, value]) => 
                    `<li><strong>${escapeHtml(key)}:</strong> ${value === null || value === undefined ? '<em>N/A</em>' : escapeHtml(value)}</li>`).join('')}
            </ul>
            ${data.operation_result ? `<p>Výsledek operace: ${escapeHtml(data.operation_result.message || 'Neznámá odpověď')}</p>` : ''}
            ${data.stats ? `<p>Statistiky: ${escapeHtml(JSON.stringify(data.stats, null, 2))}</p>` : ''}
        </div>
    `;
}

// Náhled rozpoznaného příkazu s potvrzením před zápisem
function displayVoicePreview(data) {
    const entities = data.entities || {};
    const isFreeDay = !!entities.is_free_day;
    const summary = isFreeDay
        ? `Volný den ${entities.date || '?'} – 0 hodin`
        : `${entities.date || '?'} ${entities.start_time || '?'}–${entities.end_time || '?'}${
            entities.lunch_duration != null ? `, přestávka ${entities.lunch_duration} h` : ''}`;

    voiceResult.innerHTML = `
        <div class="voice-result-success">
            <p>Rozpoznáno: <strong>${escapeHtml(summary)}</strong></p>
            ${data.transcript || data.original_text ? `<p class="small text-muted">Přepis: „${escapeHtml(data.transcript || data.original_text)}“</p>` : ''}
            <p class="small text-muted">Zápis se provede až po potvrzení.</p>
            <button type="button" id="voice-confirm" class="btn-modern btn-success btn-sm">Potvrdit a zapsat</button>
            <button type="button" id="voice-cancel" class="btn-modern btn-outline-secondary btn-sm">Zrušit</button>
        </div>
    `;

    const confirmButton = document.getElementById('voice-confirm');
    const cancelButton = document.getElementById('voice-cancel');
    if (cancelButton) {
        cancelButton.addEventListener('click', () => {
            voiceResult.textContent = 'Příkaz zrušen – nic nebylo zapsáno.';
        });
    }
    if (confirmButton) {
        confirmButton.addEventListener('click', () => {
            confirmButton.disabled = true;
            confirmVoiceEntry(entities);
        });
    }
}

// Odešle potvrzený hlasový příkaz jako rychlý zápis
function confirmVoiceEntry(entities) {
    loadingIndicator.style.display = 'inline-block';
    voiceResult.textContent = 'Ukládám záznam...';

    fetch('/api/quick_time_entry', {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'X-Requested-With': 'XMLHttpRequest'
        },
        body: JSON.stringify({
            date: entities.date,
            start_time: entities.is_free_day ? null : entities.start_time,
            end_time: entities.is_free_day ? null : entities.end_time,
            lunch_duration: entities.lunch_duration != null ? String(entities.lunch_duration) : '1.0',
            is_free_day: !!entities.is_free_day,
            confirm_overwrite: true
        })
    })
    .then(response => response.json())
    .then(data => {
        if (data.success) {
            displaySuccessResult({ success: true, entities, operation_result: data });
            prefillQuickEntryForm(entities);
        } else {
            displayErrorResult(data);
        }
    })
    .catch(() => {
        voiceResult.textContent = 'Zápis se nepodařilo uložit.';
    })
    .finally(() => {
        loadingIndicator.style.display = 'none';
    });
}

// Zobrazení chybového výsledku zpracování serverem
function displayErrorResult(data) {
    // Sestavení HTML pro zobrazení chyby
    voiceResult.innerHTML = `
        <div class="voice-result-error">
            <p>Chyba: ${escapeHtml(data.error || 'Neznámá chyba serveru')}</p>
            ${data.errors ? `
                <ul>
                    ${data.errors.map(error => `<li>${escapeHtml(error)}</li>`).join('')}
                </ul>
            ` : ''}
            ${data.original_text ? `<p>Původní text: "${escapeHtml(data.original_text)}"</p>` : ''}
        </div>
    `;
}

// Zpracování akce podle typu příkazu z rozpoznaného textu
function handleVoiceAction(data) {
    switch (data.entities.action) {
        case 'record_time': // Akce pro záznam pracovní doby nebo volného dne
            prefillQuickEntryForm(data.entities);
            break;
            
        case 'get_stats': // Akce pro zobrazení statistik
            redirectToStatistics(data.entities);
            break;
            
        default: // Neznámá akce
            voiceResult.textContent = 'Neznámá akce byla rozpoznána.';
    }
}

function prefillQuickEntryForm(entities) {
    const form = document.getElementById('quick-entry-form');
    if (!form) {
        return;
    }

    if (entities.date) {
        const dateInput = document.getElementById('quick-date');
        if (dateInput) {
            dateInput.value = entities.date;
        }
    }

    const freeDayCheckbox = document.getElementById('quick-free-day');
    if (freeDayCheckbox) {
        freeDayCheckbox.checked = entities.is_free_day || false;
        const timeFields = document.getElementById('time-fields');
        if (timeFields) {
            timeFields.classList.toggle('hidden', freeDayCheckbox.checked);
        }
    }
    
    if (!entities.is_free_day) {
        if (entities.start_time) {
            const startTimeInput = document.getElementById('quick-start');
            if (startTimeInput) {
                startTimeInput.value = entities.start_time;
            }
        }
        
        if (entities.end_time) {
            const endTimeInput = document.getElementById('quick-end');
            if (endTimeInput) {
                endTimeInput.value = entities.end_time;
            }
        }

        const lunchInput = document.getElementById('quick-lunch');
        if (lunchInput) {
            lunchInput.value = entities.lunch_duration || "1.0";
        }
    }

    form.scrollIntoView({ behavior: 'smooth', block: 'center' });
}

// Přesměrování na stránku statistik s případnými parametry
function redirectToStatistics(entities) {
    let url = '/monthly_report'; // Cílová URL pro statistiky (měsíční report)
    
    const params = new URLSearchParams(); // Použití URLSearchParams pro snadné přidávání parametrů
    
    // Přidání parametrů, pokud byly rozpoznány
    if (entities.employee) {
        params.append('employees', entities.employee); // Název parametru je 'employees' pro monthly_report
    }
    if (entities.time_period) {
        // Mapování rozpoznaného období na hodnoty očekávané backendem, pokud je to nutné
        // Prozatím předpokládáme, že backend akceptuje 'week', 'month', 'year' přímo,
        // nebo že se to zpracuje na backendu. Zde jen předáváme.
        // params.append('period_type', entities.time_period); // Příklad, pokud by backend očekával jiný název
        
        // Měsíční report aktuálně filtruje podle měsíce a roku, nikoli obecného 'time_period'
        // Pokud je 'time_period' např. 'month', můžeme zkusit nastavit aktuální měsíc/rok
        // Nebo to ponechat na backendu, aby zobrazil výchozí pohled pro daný typ statistiky.
        // Pro jednoduchost zde pouze logujeme a nepřidáváme jako parametr,
        // protože /monthly_report očekává konkrétní měsíc/rok.
        console.log("Rozpoznáno časové období pro statistiky:", entities.time_period, "ale /monthly_report vyžaduje měsíc/rok.");
    }
    
    // Datum pro statistiky - /monthly_report typicky vyžaduje měsíc a rok, ne konkrétní datum.
    // Pokud by bylo potřeba předat datum pro jiný typ statistik, zde by se to přidalo.
    if (entities.date) {
         console.log("Rozpoznáno datum pro statistiky:", entities.date, "ale /monthly_report vyžaduje měsíc/rok.");
        // params.append('specific_date', entities.date);
    }

    const queryString = params.toString();
    if (queryString) {
        url += `?${queryString}`;
    }
    
    console.log("Přesměrování na URL pro statistiky:", url);
    window.location.href = url; // Přesměrování prohlížeče
}

// Event listener pro klávesové zkratky
document.addEventListener('keydown', (event) => {
    // Ctrl + Shift + H pro spuštění hlasového vstupu (Ctrl+Shift+V koliduje s "vložit jako čistý text")
    if (event.ctrlKey && event.shiftKey && event.key === 'H') {
        event.preventDefault(); // Zabráníme výchozí akci prohlížeče pro tuto kombinaci
        if (!isListening) {
            voiceButton.click();
        }
    }
});
