/* Home.js
   Header/footer upload, list, select and insert functionality added.
   Retains existing template/token behavior and adds server-backed header/footer management.
*/
let messageBanner;
let tokenRegistry = {}; // { category: [ {key, label, type} ] }
let currentUser = null;

Office.onReady(() => {
    $(() => {
        let element = document.querySelector('.MessageBanner');
        messageBanner = new components.MessageBanner(element);
        messageBanner.hideBanner();

        if (!Office.context.requirements.isSetSupported('WordApi', '1.1')) {
            $("#template-description").text("This sample displays the selected text.");
            $('#signin-button').hide();
            $('#button-text').text("Display!");
            $('#button-desc').text("Display the selected text");
            $('#highlight-button').on('click', displaySelectedText);
            return;
        }

        $("#template-description").text("Use Elixir LG pane to author templates: sign in, insert tokens as content controls, and upload templates, headers and footers.");
        bindUi();
        showSignedOutState();
    });
});

function bindUi() {
    $('#signin-button').on('click', signIn);
    $('#signout-button').on('click', signOut);
    $('#insert-token-button').on('click', insertSelectedToken);
    $('#upload-button').on('click', uploadTemplate); // create
    $('#preview-button').on('click', previewTemplate);
    $('#insert-repeat-button').on('click', insertRepeatingSection);
    $('#category-select').on('change', onCategoryChanged);

    $('#insert-header-button').on('click', insertHeader); // text fallback
    $('#insert-footer-button').on('click', insertFooter); // text fallback
    $('#update-button').on('click', updateTemplate);

    // header/footer upload & insert
    $('#upload-header-button').on('click', onUploadHeaderClicked);
    $('#upload-footer-button').on('click', onUploadFooterClicked);
    $('#insert-header-image-button').on('click', insertSelectedHeaderImage);
    $('#insert-footer-image-button').on('click', insertSelectedFooterImage);

    // template selector created dynamically if missing; bind click via delegated handler
    $(document).on('click', '#insert-template-button', insertSelectedTemplate);
    $(document).on('change', '#template-select', onTemplateChanged);

    $('#username, #password').on('keypress', function (e) {
        if (e.key === 'Enter' || e.which === 13) {
            signIn();
        }
    });
}

async function signIn() {
    try {
        const username = $('#username').val() ? $('#username').val().toString().trim() : "";
        const password = $('#password').val() ? $('#password').val().toString() : "";

        if (!username) {
            showNotification("Missing username", "Please enter username before signing in.");
            return;
        }
        if (!password) {
            showNotification("Missing password", "Please enter password before signing in.");
            return;
        }
        // Validate credentials against required values
        if (username !== "ElixirHr" || password !== "1234") {
            showNotification("Authentication failed", "Invalid username or password.");
            return;
        }

        showNotification("Signing in", "Authenticating...");
        await new Promise(r => setTimeout(r, 700));

        currentUser = { name: username, tenant: "example-tenant", licensed: true };
        $('#auth-status').text("Signed in as " + currentUser.name);
        $('#signin-button').hide();
        $('#signout-button').show();
        $('#credentials').hide();

        if (!currentUser.licensed) {
            $('#license-status').text("License: Not provisioned");
            showNotification("License required", "LG license not found for this user.");
            $('#authoring-area').hide();
        } else {
            $('#license-status').text("License: LG active");
            $('#authoring-area').show();
            await loadTokenRegistry();
            await loadTemplatesDropdown();
            await loadHeaderFooterLists();
        }
    } catch (error) {
        errorHandler(error);
    }
}

function signOut() {
    currentUser = null;
    showSignedOutState();
    showNotification("Signed out", "You have been signed out.");
}

function showSignedOutState() {
    $('#signin-button').show();
    $('#signout-button').hide();
    $('#license-status').text("");
    $('#authoring-area').hide();
    $("#category-select").empty();
    $("#token-select").empty();
    $('#auth-status').text("Not signed in");
    $('#credentials').show();
    $('#username').val("");
    $('#password').val("");

    // remove template selector if present
    $('#template-picker-container').remove();
}

// Token registry unchanged
async function loadTokenRegistry() {
    try {
        showNotification("Loading attributes", "Fetching available attributes...");
        await new Promise(r => setTimeout(r, 400));
        tokenRegistry = {
            "Employee": [
                { key: "{firstName}", label: "First Name", type: "scalar" },
                { key: "{lastName}", label: "Last Name", type: "scalar" },
                { key: "{employeeId}", label: "Employee ID", type: "scalar" }
            ],
            "Payroll": [
                { key: "{salary}", label: "Salary", type: "scalar" },
                { key: "{components}", label: "Pay Components", type: "repeating" }
            ],
            "Company": [
                { key: "{companyname}", label: "Company Name", type: "scalar" }
            ]
        };
        populateCategoryDropdown();
        showNotification("Attributes loaded", "Select a category and attribute to insert.");
    } catch (error) {
        errorHandler(error);
    }
}

function populateCategoryDropdown() {
    const cat = $("#category-select");
    cat.empty();
    Object.keys(tokenRegistry).forEach((c) => {
        const opt = $("<option>").attr("value", c).text(c);
        cat.append(opt);
    });
    onCategoryChanged();
}

function onCategoryChanged() {
    const category = $('#category-select').val();
    const tokens = tokenRegistry[category] || [];
    const sel = $('#token-select');
    sel.empty();
    tokens.forEach(t => {
        sel.append($("<option>").attr("value", t.key).attr("data-type", t.type).text(t.label + " (" + t.key + ")"));
    });
    if (tokens.length) {
        $('#token-label').val(tokens[0].label);
    } else {
        $('#token-label').val("");
    }
}

// Insert token functions unchanged
async function insertSelectedToken() {
    const selectedKey = $('#token-select').val();
    const friendly = $('#token-label').val() || selectedKey;
    if (!selectedKey) {
        showNotification("No token selected", "Choose an attribute to insert.");
        return;
    }

    try {
        await Word.run(async (context) => {
            const range = context.document.getSelection();
            range.load('text');
            await context.sync();

            let cc = range.insertContentControl();
            cc.title = friendly;
            cc.tag = selectedKey;

            const selectionText = (range.text || "").toString();
            if (!selectionText || selectionText.trim() === "") {
                cc.insertText("{{" + selectedKey + "}}", Word.InsertLocation.replace);
            }

            cc.appearance = "Tags";
            await context.sync();
            showNotification("Token inserted", friendly + " (" + selectedKey + ")");
        });
    } catch (error) {
        errorHandler(error);
    }
}

async function insertRepeatingSection() {
    const selectedKey = $('#token-select').val();
    const friendly = $('#token-label').val() || selectedKey;
    if (!selectedKey) {
        showNotification("No token selected", "Choose a repeating attribute to insert.");
        return;
    }
    try {
        await Word.run(async (context) => {
            const range = context.document.getSelection();
            await context.sync();
            let cc = range.insertContentControl();
            cc.title = friendly + " (Repeating)";
            cc.tag = "repeat:" + selectedKey;
            cc.appearance = "BoundingBox";
            cc.insertText(selectedKey, Word.InsertLocation.replace);
            await context.sync();
            showNotification("Repeating section inserted", selectedKey);
        });
    } catch (error) {
        errorHandler(error);
    }
}

// Text-based header/footer fallback (keeps original behavior)
async function insertHeader() {
    const text = $('#header-text').val() || '';
    if (!text) {
        showNotification("Header required", "Enter header text to insert.");
        return;
    }

    try {
        await Word.run(async (context) => {
            const body = context.document.body;
            body.insertParagraph(text, Word.InsertLocation.start);
            await context.sync();
            showNotification("Header inserted", "Inserted header text at top of document (fallback).");
        });
    } catch (err) {
        errorHandler(err);
    }
}

async function insertFooter() {
    const text = $('#footer-text').val() || '';
    if (!text) {
        showNotification("Footer required", "Enter footer text to insert.");
        return;
    }

    try {
        await Word.run(async (context) => {
            context.document.body.insertParagraph(text, Word.InsertLocation.end);
            await context.sync();
            showNotification("Footer inserted", "Inserted footer text at end of document (fallback).");
        });
    } catch (err) {
        errorHandler(err);
    }
}

// -------------------------------
// Header/Footer upload & selection
// -------------------------------

// Upload file (FormData) to server endpoint. Returns server json or throws.
async function uploadFile(endpoint, inputId) {
    const input = document.getElementById(inputId);
    if (!input || !input.files || input.files.length === 0) {
        throw new Error("No file selected");
    }
    const file = input.files[0];
    const form = new FormData();
    form.append('file', file, file.name);

    const resp = await fetch(endpoint, {
        method: 'POST',
        body: form,
        credentials: 'same-origin'
    });
    if (!resp.ok) {
        const txt = await resp.text();
        throw new Error(`Upload failed ${resp.status}: ${txt}`);
    }
    return await resp.json();
}

async function onUploadHeaderClicked() {
    if (!currentUser) {
        showNotification("Not signed in", "Sign in before uploading header.");
        return;
    }
    $('#header-upload-status').text('Uploading...');
    try {
        const json = await uploadFile('/api/templates/header/upload', 'header-file');
        $('#header-upload-status').text('Uploaded');
        await loadHeaderFooterLists();
        showNotification("Header uploaded", json.fileName || 'uploaded');
    } catch (err) {
        $('#header-upload-status').text('Failed');
        errorHandler(err);
    }
}

async function onUploadFooterClicked() {
    if (!currentUser) {
        showNotification("Not signed in", "Sign in before uploading footer.");
        return;
    }
    $('#footer-upload-status').text('Uploading...');
    try {
        const json = await uploadFile('/api/templates/footer/upload', 'footer-file');
        $('#footer-upload-status').text('Uploaded');
        await loadHeaderFooterLists();
        showNotification("Footer uploaded", json.fileName || 'uploaded');
    } catch (err) {
        $('#footer-upload-status').text('Failed');
        errorHandler(err);
    }
}

// Load header/footer lists from server and populate dropdowns
async function loadHeaderFooterLists() {
    try {
        const [headersResp, footersResp] = await Promise.all([
            fetch('/api/templates/header/list', { credentials: 'same-origin' }),
            fetch('/api/templates/footer/list', { credentials: 'same-origin' })
        ]);

        const headers = headersResp.ok ? await headersResp.json() : [];
        const footers = footersResp.ok ? await footersResp.json() : [];

        const hsel = $('#header-select');
        hsel.empty();
        hsel.append($('<option>').attr('value', '').text('-- choose header --'));
        headers.forEach(h => hsel.append($('<option>').attr('value', h.FileName).text(h.FileName)));

        const fsel = $('#footer-select');
        fsel.empty();
        fsel.append($('<option>').attr('value', '').text('-- choose footer --'));
        footers.forEach(f => fsel.append($('<option>').attr('value', f.FileName).text(f.FileName)));
    } catch (ex) {
        console.warn('Failed to load header/footer lists', ex);
    }
}

// Fetch image bytes from server and return base64 string
async function fetchImageBase64(endpoint, name) {
    const url = `${endpoint}?name=${encodeURIComponent(name)}`;
    const resp = await fetch(url, { credentials: 'same-origin' });
    if (!resp.ok) throw new Error('Failed to download image: ' + resp.status);
    const arrayBuffer = await resp.arrayBuffer();
    return arrayBufferToBase64(arrayBuffer);
}

async function insertSelectedHeaderImage() {
    const selected = $('#header-select').val();
    if (!selected) {
        showNotification("No header selected", "Choose a saved header image from the dropdown.");
        return;
    }
    try {
        showNotification("Inserting header", "Downloading header image...");
        const base64 = await fetchImageBase64('/api/templates/header/download', selected);
        await insertImageIntoHeader(base64);
        showNotification("Header inserted", selected);
    } catch (err) {
        errorHandler(err);
    }
}

async function insertSelectedFooterImage() {
    const selected = $('#footer-select').val();
    if (!selected) {
        showNotification("No footer selected", "Choose a saved footer image from the dropdown.");
        return;
    }
    try {
        showNotification("Inserting footer", "Downloading footer image...");
        const base64 = await fetchImageBase64('/api/templates/footer/download', selected);
        await insertImageIntoFooter(base64);
        showNotification("Footer inserted", selected);
    } catch (err) {
        errorHandler(err);
    }
}

// Try to insert into real header/footer (WordApi 1.3+). Otherwise fallback to inline at top/end.
async function insertImageIntoHeader(base64) {
    if (!base64) throw new Error("Missing image bytes");
    // WordApi 1.3 exposes sections
    if (Office.context.requirements.isSetSupported('WordApi', '1.3')) {
        try {
            await Word.run(async (context) => {
                const sections = context.document.sections;
                sections.load('items');
                await context.sync();

                if (sections.items.length > 0) {
                    const first = sections.items[0];
                    // try both string and enum overloads
                    let header = null;
                    try { header = first.getHeader("Primary"); } catch { }
                    try { if (!header) header = first.getHeader(Word.HeaderFooterType.primary); } catch { }

                    if (header) {
                        const r = header.getRange();
                        r.clear();
                        r.insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
                        await context.sync();
                        return;
                    }
                }

                // fallback to top-of-document inline picture
                const body = context.document.body;
                const p = body.insertParagraph("", Word.InsertLocation.start);
                p.insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
                await context.sync();
            });
            return;
        } catch (ex) {
            console.warn('Header insertion via sections API failed', ex);
        }
    }

    // fallback
    await Word.run(async (context) => {
        const body = context.document.body;
        const p = body.insertParagraph("", Word.InsertLocation.start);
        if (typeof p.insertInlinePictureFromBase64 === 'function') {
            p.insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
        } else {
            p.insertText("[Header image could not be inserted]", Word.InsertLocation.replace);
        }
        await context.sync();
    });
}

async function insertImageIntoFooter(base64) {
    if (!base64) throw new Error("Missing image bytes");
    if (Office.context.requirements.isSetSupported('WordApi', '1.3')) {
        try {
            await Word.run(async (context) => {
                const sections = context.document.sections;
                sections.load('items');
                await context.sync();

                if (sections.items.length > 0) {
                    const first = sections.items[0];
                    let footer = null;
                    try { footer = first.getFooter("Primary"); } catch { }
                    try { if (!footer) footer = first.getFooter(Word.HeaderFooterType.primary); } catch { }

                    if (footer) {
                        const r = footer.getRange();
                        r.clear();
                        r.insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
                        await context.sync();
                        return;
                    }
                }

                const body = context.document.body;
                const p = body.insertParagraph("", Word.InsertLocation.end);
                p.insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
                await context.sync();
            });
            return;
        } catch (ex) {
            console.warn('Footer insertion via sections API failed', ex);
        }
    }

    // fallback
    await Word.run(async (context) => {
        const body = context.document.body;
        const p = body.insertParagraph("", Word.InsertLocation.end);
        if (typeof p.insertInlinePictureFromBase64 === 'function') {
            p.insertInlinePictureFromBase64(base64, Word.InsertLocation.replace);
        } else {
            p.insertText("[Footer image could not be inserted]", Word.InsertLocation.replace);
        }
        await context.sync();
    });
}

// Heuristic: determine if a string looks like valid base64
function isLikelyBase64(input) {
    if (!input || typeof input !== 'string') return false;
    // Remove data: prefix and whitespace/newlines
    const cleaned = input.replace(/^data:.*;base64,/, '').replace(/\s+/g, '');
    const b64Pattern = /^[A-Za-z0-9+/=]+$/;
    if (!b64Pattern.test(cleaned)) return false;
    if (cleaned.length % 4 !== 0) return false;
    const paddingMatches = cleaned.match(/=+$/);
    if (paddingMatches && paddingMatches[0].length > 2) return false;
    return true;
}

// --- template upload / update (unchanged) ---
async function uploadTemplate() {
    // Create / save template (new template)
    if (!currentUser) {
        showNotification("Not signed in", "Sign in before uploading templates.");
        return;
    }

    showNotification("Uploading", "Collecting template information...");

    try {
        const tokens = await collectContentControlTokens();
        const base64 = await getDocumentBase64();

        const payload = {
            fileBase64: base64,
            fileName: "template.docx",
            tokens: tokens,
            metadata: {
                uploadedBy: currentUser.name,
                tenant: currentUser.tenant,
                // Include any selected header/footer so server persists them with the template metadata
                HeaderFileName: ($('#header-select').val() || null),
                FooterFileName: ($('#footer-select').val() || null)
            }
        };

        showNotification("Uploading", "Sending template to server for validation and save...");

        const endpoint = 'templates/upload';
        let resp = null;

        // Use multipart/form-data upload always — it's robust for Office slice payloads.
        showNotification("Uploading", "Using multipart upload (safer)...");
        const fileBlob = base64ToBlob(base64, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        resp = await postMultipartToApi(endpoint, payload, fileBlob);

        if (!resp) {
            throw new Error("No response from server after retries.");
        }

        if (!resp.ok) {
            const txt = await resp.text();
            throw new Error("Server error: " + resp.status + " " + txt);
        }

        const result = await resp.json();

        if (result && result.success) {
            showNotification("Upload complete", `Template saved as ${result.templateId} v${result.version}. Workflow: ${result.workflow}`);
            // reload template list so newly uploaded template appears
            await loadTemplatesDropdown();
        } else {
            const msg = result && result.message ? result.message : 'Unknown server response';
            showNotification("Validation failed", msg);
        }
    } catch (error) {
        errorHandler(error);
    }
}

async function updateTemplate() {
    if (!currentUser) {
        showNotification("Not signed in", "Sign in before updating templates.");
        return;
    }

    const templateId = $('#template-select').val();
    if (!templateId) {
        showNotification("No template selected", "Select a template to update.");
        return;
    }

    showNotification("Updating template", "Collecting current document and tokens...");

    try {
        const tokens = await collectContentControlTokens();
        const base64 = await getDocumentBase64();

        const payload = {
            fileBase64: base64,
            fileName: "template.docx",
            tokens: tokens,
            metadata: {
                uploadedBy: currentUser.name,
                tenant: currentUser.tenant,
                // Include any selected header/footer so server persists them with the template metadata
                HeaderFileName: ($('#header-select').val() || null),
                FooterFileName: ($('#footer-select').val() || null)
            }
        };

        const endpoint = `templates/${encodeURIComponent(templateId)}/update`;
        const fileBlob = base64ToBlob(base64, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');

        const resp = await postMultipartToApi(endpoint, payload, fileBlob);

        if (!resp) {
            throw new Error("No response from server after retries.");
        }
        if (!resp.ok) {
            const txt = await resp.text();
            throw new Error("Server error: " + resp.status + " " + txt);
        }
        const result = await resp.json();
        if (result && result.success) {
            showNotification("Update complete", `Template ${result.templateId} updated to v${result.version}. Workflow: ${result.workflow}`);
            await loadTemplatesDropdown();
        } else {
            const msg = result && result.message ? result.message : 'Unknown server response';
            showNotification("Update failed", msg);
        }
    } catch (err) {
        errorHandler(err);
    }
}

// Post multipart/form-data (file + metadata + tokens) with retry
async function postMultipartToApi(relativeEndpoint, payload, fileBlob) {
    const candidates = buildCandidates(relativeEndpoint);
    const tried = new Set();
    for (const url of candidates) {
        const candidate = url.replace(/([^:]\/)\/+/g, "$1");
        if (tried.has(candidate)) continue;
        tried.add(candidate);

        try {
            console.log('Trying upload URL (multipart):', candidate);
            showNotification("Uploading", "Trying " + candidate);
            const form = new FormData();
            form.append('file', fileBlob, payload.fileName || 'template.docx');
            if (payload.fileBase64) {
                form.append('fileBase64', payload.fileBase64);
            }
            form.append('metadata', JSON.stringify(payload.metadata || {}));
            form.append('tokens', JSON.stringify(payload.tokens || []));

            const resp = await fetch(candidate, {
                method: 'POST',
                body: form,
                credentials: 'same-origin'
            });

            if (resp.status === 0) continue;
            if (resp.status === 404) {
                console.warn('404 from', candidate);
                continue;
            }
            return resp;
        } catch (ex) {
            console.warn('Multipart request failed for', candidate, ex);
            continue;
        }
    }
    return null;
}

function buildCandidates(relativeEndpoint) {
    const origin = window.location.origin;
    const pathname = window.location.pathname || '/';
    let appRoot = pathname;
    if (pathname.indexOf('.') !== -1) {
        appRoot = pathname.substring(0, pathname.lastIndexOf('/'));
    }
    return [
        origin + appRoot + '/api/' + relativeEndpoint,
        origin + '/api/' + relativeEndpoint,
        window.location.origin + window.location.pathname.replace(/\/$/, '') + '/api/' + relativeEndpoint,
        '/api/' + relativeEndpoint,
        'api/' + relativeEndpoint
    ];
}

function base64ToBlob(base64, contentType = '', sliceSize = 512) {
    if (!base64) return new Blob([]);

    const cleaned = base64.replace(/^data:.*;base64,/, '').replace(/\s+/g, '');
    const b64Pattern = /^[A-Za-z0-9+/=]+$/;
    if (!b64Pattern.test(cleaned)) {
        const byteArrays = [];
        for (let offset = 0; offset < cleaned.length; offset += sliceSize) {
            const slice = cleaned.slice(offset, offset + sliceSize);
            const byteNumbers = new Array(slice.length);
            for (let i = 0; i < slice.length; i++) {
                byteNumbers[i] = slice.charCodeAt(i) & 0xff;
            }
            const byteArray = new Uint8Array(byteNumbers);
            byteArrays.push(byteArray);
        }
        return new Blob(byteArrays, { type: contentType });
    }

    const chunkSize = 4 * 1024 * 1024;
    const byteArrays = [];
    for (let offset = 0; offset < cleaned.length; offset += chunkSize) {
        const chunk = cleaned.slice(offset, offset + chunkSize);
        const binaryString = atob(chunk);
        const byteNumbers = new Array(binaryString.length);
        for (let i = 0; i < binaryString.length; i++) {
            byteNumbers[i] = binaryString.charCodeAt(i) & 0xff;
        }
        const byteArray = new Uint8Array(byteNumbers);
        byteArrays.push(byteArray);
    }

    return new Blob(byteArrays, { type: contentType });
}

async function collectContentControlTokens() {
    try {
        return await Word.run(async (context) => {
            const contentControls = context.document.contentControls;
            contentControls.load('items');
            await context.sync();

            const tokens = [];
            for (let i = 0; i < contentControls.items.length; i++) {
                const cc = contentControls.items[i];
                cc.load(['tag', 'title']);
            }
            await context.sync();

            for (let i = 0; i < contentControls.items.length; i++) {
                const cc = contentControls.items[i];
                const tag = cc.tag || '';
                const title = cc.title || '';
                const type = tag && tag.startsWith('repeat:') ? 'repeating' : 'scalar';
                tokens.push({ tag: tag, title: title, type: type });
            }
            return tokens;
        });
    } catch (err) {
        errorHandler(err);
        return [];
    }
}

function getDocumentBase64() {
    return new Promise((resolve, reject) => {
        Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 65536 }, function (result) {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
                reject(result.error);
                return;
            }

            const file = result.value;
            const sliceCount = file.sliceCount;
            let slicesReceived = 0;
            const docdata = [];

            const getSlice = function (i) {
                file.getSliceAsync(i, function (sliceResult) {
                    if (sliceResult.status === Office.AsyncResultStatus.Succeeded) {
                        docdata.push(sliceResult.value.data);
                        slicesReceived++;
                        if (slicesReceived === sliceCount) {
                            file.closeAsync();
                            const base64 = docdata.join('');
                            resolve(base64);
                        } else {
                            getSlice(slicesReceived);
                        }
                    } else {
                        file.closeAsync();
                        reject(sliceResult.error);
                    }
                });
            };
            getSlice(0);
        });
    });
}

async function previewTemplate() {
    if (!currentUser) {
        showNotification("Not signed in", "Sign in before previewing templates.");
        return;
    }
    showNotification("Preview", "Preview request submitted (placeholder). Implement server-side rendering endpoint to return PDF preview.");
}

function displaySelectedText() {
    Office.context.document.getSelectedDataAsync(Office.CoercionType.Text,
        function (result) {
            if (result.status === Office.AsyncResultStatus.Succeeded) {
                showNotification('The selected text is:', '"' + result.value + '"');
            } else {
                showNotification('Error:', result.error.message);
            }
        });
}

function errorHandler(error) {
    showNotification("Error:", (error && error.message) ? error.message : JSON.stringify(error));
    console.error("Error: ", error);
    if (error instanceof OfficeExtension.Error) {
        console.error("Debug info: " + JSON.stringify(error.debugInfo));
    }
}

function showNotification(header, content) {
    $("#notification-header").text(header);
    $("#notification-body").text(content);
    messageBanner.showBanner();
    messageBanner.toggleExpansion();
}

// Templates dropdown + actions (unchanged)
async function loadTemplatesDropdown() {
    try {
        if ($('#template-picker-container').length === 0) {
            const container = $('<div id="template-picker-container" style="margin-top:10px;"></div>');
            container.append('<label for="template-select" style="display:block;margin-bottom:4px;">Choose template</label>');
            container.append('<select id="template-select" style="width:60%;margin-right:8px;"></select>');
            container.append('<button id="insert-template-button" class="ms-Button">Open template</button>');
            $('#authoring-area').append(container);
        }

        $('#template-select').empty();
        showNotification("Loading templates", "Fetching available templates...");
        const resp = await fetch('/api/templates/list', { credentials: 'same-origin' });
        if (!resp.ok) {
            showNotification("Error loading templates", `Status ${resp.status}`);
            return;
        }
        const list = await resp.json();
        if (!Array.isArray(list) || list.length === 0) {
            $('#template-select').append($('<option>').attr('value', '').text('-- no templates --'));
            showNotification("No templates", "No templates found on the server.");
            return;
        }
        list.forEach(t => {
            const label = (t.FileName || t.TemplateId) + (t.Version ? ' v' + t.Version : '');
            $('#template-select').append($('<option>').attr('value', t.TemplateId).text(label));
        });
        showNotification("Templates loaded", "Select a template and click Open template.");
    } catch (err) {
        errorHandler(err);
    }
}

function onTemplateChanged() { }

// Helper: fetch the stored .docx binary (raw) and return base64 string or null
async function fetchTemplateBinaryBase64(templateId) {
    try {
        const resp = await fetch(`/api/templates/${encodeURIComponent(templateId)}/download?raw=true`, { credentials: 'same-origin' });
        if (!resp.ok) return null;
        const contentType = resp.headers && resp.headers.get ? (resp.headers.get('content-type') || '') : '';
        if (contentType.toLowerCase().indexOf('application/json') !== -1) return null;
        const arrayBuffer = await resp.arrayBuffer();
        return arrayBufferToBase64(arrayBuffer);
    } catch (ex) {
        console.warn('Failed to fetch template binary:', ex);
        return null;
    }
}

async function insertSelectedTemplate() {
    const templateId = $('#template-select').val();
    if (!templateId) {
        showNotification("No template selected", "Choose a template first.");
        return;
    }

    try {
        showNotification("Opening template", "Requesting template metadata...");

        // Fetch metadata first (reads App_Data/Templates/{id}.json)
        let respMeta = await fetch(`/api/templates/${encodeURIComponent(templateId)}`, { credentials: 'same-origin' });

        if (!respMeta.ok) {
            showNotification("Error", `Unable to get template metadata: ${respMeta.status}`);
            return;
        }

        const meta = await respMeta.json();
        const displayName = meta.FileName || meta.TemplateId || templateId;
        const description = meta.Description || meta.Note || '';

        // Try to fetch raw .docx bytes and open in a new document when possible.
        const base64Doc = await fetchTemplateBinaryBase64(templateId);
        console.log(base64Doc);
        if (base64Doc) {
            try {
                await Word.run(async (context) => {
                    // createDocument may not be available on older WordApi versions;
                    // check and fallback to placeholder insertion if not supported.
                    if (context.application && typeof context.application.createDocument === 'function') {
                        const newDoc = context.application.createDocument(base64Doc);
                        newDoc.open();
                        await context.sync();
                        showNotification("Template opened", `Opened ${displayName} in a new document.`);
                        // leave Word.run — new document is active now
                        return;
                    }

                    // Fallback: create a placeholder in the current document if createDocument not supported
                    const range = context.document.getSelection();
                    const cc = range.insertContentControl();
                    cc.title = displayName;
                    cc.tag = 'template:' + templateId;
                    cc.appearance = "BoundingBox";
                    const placeholderText = `Template placeholder: ${displayName}\n${description ? description + '\n' : ''}Original .docx content suppressed. Use token placeholders below to compose content.`;
                    cc.insertText(placeholderText, Word.InsertLocation.replace);
                    await context.sync();

                    // If metadata includes tokens, append a plain-text token list
                    if (Array.isArray(meta.tokens) && meta.tokens.length > 0) {
                        const tokenStrings = meta.tokens.map(t => {
                            if (typeof t === 'string') return `{{${t}}}`;
                            if (t.key) return `{{${t.key.replace(/^\{|\}$/g, '')}}}`;
                            if (t.tag) return `{{${t.tag.replace(/^repeat:/, '')}}}`;
                            if (t.name) return `{{${t.name}}}`;
                            return JSON.stringify(t);
                        });
                        context.document.body.insertParagraph('Tokens (placeholders): ' + tokenStrings.join(' '), Word.InsertLocation.end);
                        await context.sync();
                    }

                    showNotification("Opened as placeholder", `Template ${displayName} inserted as placeholder (client cannot open binary).`);
                });

                // After document is opened (new doc or placeholder inserted), apply header/footer images if metadata specifies them.
                if (meta && (meta.HeaderFileName || meta.FooterFileName)) {
                    // Download and insert header/footer images (best-effort). These Word.run calls operate
                    // against the active document (new document after createDocument.open()).
                    if (meta.HeaderFileName) {
                        try {
                            const headerBase64 = await fetchImageBase64('/api/templates/header/download', meta.HeaderFileName);
                            await insertImageIntoHeader(headerBase64);
                        } catch (hfErr) {
                            console.warn('Failed to apply header image after opening template', hfErr);
                        }
                    }
                    if (meta.FooterFileName) {
                        try {
                            const footerBase64 = await fetchImageBase64('/api/templates/footer/download', meta.FooterFileName);
                            await insertImageIntoFooter(footerBase64);
                        } catch (ffErr) {
                            console.warn('Failed to apply footer image after opening template', ffErr);
                        }
                    }
                }

                return;
            } catch (errOpen) {
                console.warn('Failed to open template binary in Word API, falling back to placeholder', errOpen);
                // fall through to placeholder insertion below
            }
        }

        // If no binary available or opening failed, insert a lightweight placeholder + token list.
        await Word.run(async (context) => {
            const range = context.document.getSelection();
            // Create placeholder content control
            const cc = range.insertContentControl();
            cc.title = displayName;
            cc.tag = 'template:' + templateId;
            cc.appearance = "BoundingBox";

            // Insert a clear message (do NOT insert the original .docx bytes)
            const placeholderText = `Template placeholder: ${displayName}\n${description ? description + '\n' : ''}Original .docx content suppressed. Use token placeholders below to compose content.`;
            cc.insertText(placeholderText, Word.InsertLocation.replace);

            await context.sync();

            // If metadata includes tokens, append a plain-text token list (avoid inserting content controls from file)
            if (Array.isArray(meta.tokens) && meta.tokens.length > 0) {
                const tokenStrings = meta.tokens.map(t => {
                    // tokens may be objects or strings
                    if (typeof t === 'string') return `{{${t}}}`;
                    if (t.key) return `{{${t.key.replace(/^\{|\}$/g, '')}}}`;
                    if (t.tag) return `{{${t.tag.replace(/^repeat:/, '')}}}`;
                    if (t.name) return `{{${t.name}}}`;
                    return JSON.stringify(t);
                });
                // Append tokens as a new paragraph at the end of the document to avoid overwriting selection context
                context.document.body.insertParagraph('Tokens (placeholders): ' + tokenStrings.join(' '), Word.InsertLocation.end);
                await context.sync();
            }

            showNotification("Template placeholder inserted", `Inserted placeholder for ${displayName}.`);
        });

        // After inserting placeholder, apply header/footer images if present in metadata
        if (meta && (meta.HeaderFileName || meta.FooterFileName)) {
            if (meta.HeaderFileName) {
                try {
                    const headerBase64 = await fetchImageBase64('/api/templates/header/download', meta.HeaderFileName);
                    await insertImageIntoHeader(headerBase64);
                } catch (hfErr) {
                    console.warn('Failed to apply header image after placeholder insert', hfErr);
                }
            }
            if (meta.FooterFileName) {
                try {
                    const footerBase64 = await fetchImageBase64('/api/templates/footer/download', meta.FooterFileName);
                    await insertImageIntoFooter(footerBase64);
                } catch (ffErr) {
                    console.warn('Failed to apply footer image after placeholder insert', ffErr);
                }
            }
        }

    } catch (err) {
        // If any unexpected error occurs, fall back to inserting a placeholder
        try {
            await Word.run(async (context) => {
                const range = context.document.getSelection();
                const cc = range.insertContentControl();
                cc.title = 'Template: ' + templateId;
                cc.tag = 'template:' + templateId;
                cc.appearance = "BoundingBox";
                cc.insertText(`Template content suppressed due to error. Template ID: ${templateId}`, Word.InsertLocation.replace);
                await context.sync();
            });
        } catch (innerErr) {
            // ignore secondary errors
        }
        errorHandler(err);
    }
}

function arrayBufferToBase64(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const chunkSize = 0x8000;
    let binary = '';
    for (let i = 0; i < bytes.length; i += chunkSize) {
        const chunk = bytes.subarray(i, i + chunkSize);
        binary += String.fromCharCode.apply(null, Array.prototype.slice.call(chunk));
    }
    return btoa(binary);
}