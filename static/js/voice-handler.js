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

// Inicializace Web Speech API
try {
    // Pro Chrome a podobné prohlížeče
    window.SpeechRecognition = window.SpeechRecognition || webkitSpeechRecognition;
    recognition = new window.SpeechRecognition();
    
    // Nastavení parametrů
    recognition.continuous = false; // Rozpoznávání se zastaví po první promluvě.
    recognition.interimResults = false; // Chceme pouze finální výsledky.
    recognition.lang = 'cs-CZ'; // Nastavení jazyka na češtinu.
    recognition.maxAlternatives = 1; // Počet alternativních transkriptů (chceme jen nejlepší).
    
    // Event handler: Spustí se, když Web Speech API začne naslouchat.
    recognition.onstart = () => {
        isListening = true;
        voiceButton.classList.add('active'); // Vizuální zpětná vazba tlačítka
        voiceResult.textContent = 'Naslouchám...'; // Informace pro uživatele
        loadingIndicator.style.display = 'inline-block'; // Zobrazení indikátoru načítání
    };
    
    // Event handler: Spustí se, když Web Speech API přestane naslouchat.
    recognition.onend = () => {
        isListening = false;
        voiceButton.classList.remove('active');
        loadingIndicator.style.display = 'none';
    };
    
    // Event handler: Spustí se, když jsou k dispozici výsledky rozpoznávání.
    recognition.onresult = (event) => {
        const transcript = event.results[0][0].transcript.trim(); // Získání rozpoznaného textu
        voiceResult.textContent = `Rozpoznáno: ${transcript}`; // Zobrazení textu uživateli
        
        // Odeslání rozpoznaného textu na server k dalšímu zpracování
        sendVoiceCommandToServer(transcript);
    };
    
    // Event handler: Spustí se při chybě v procesu rozpoznávání.
    recognition.onerror = (event) => {
        console.error('Chyba při hlasovém rozpoznávání:', event.error); // Logování chyby do konzole
        voiceResult.textContent = `Chyba: ${event.error}`; // Zobrazení chyby uživateli
        isListening = false;
        voiceButton.classList.remove('active');
        loadingIndicator.style.display = 'none';
    };
    
} catch (error) {
    console.error('Web Speech API není podporováno v tomto prohlížeči:', error);
    voiceButton.disabled = true;
    voiceResult.textContent = 'Hlasové rozpoznávání není podporováno v tomto prohlížeči.';
}

// Funkce pro spuštění/nastavení hlasového vstupu
voiceButton.addEventListener('click', () => {
    if (!isListening) {
        recognition.start();
    } else {
        recognition.stop();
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
    .then(response => {
        if (!response.ok) {
            throw new Error('Síťová chyba');
        }
        return response.json();
    })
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
        if (!isListening && recognition) { // Zkontrolujeme, zda recognition existuje
            recognition.start();
        }
    }
});
