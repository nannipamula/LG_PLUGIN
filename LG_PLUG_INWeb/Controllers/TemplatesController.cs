using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;

namespace LG_PLUG_INWeb.Controllers
{
    [RoutePrefix("api/templates")]
    public class TemplatesController : ApiController
    {
        // POST api/templates/upload
        // Accepts multipart/form-data (file + metadata + tokens) OR JSON body with FileBase64
        [HttpPost]
        [Route("upload")]
        public async Task<IHttpActionResult> Upload()
        {
            UploadTemplateRequest request = null;
            byte[] fileBytes = null;
            string uploadedFileName = null;

            try
            {
                if (Request.Content.IsMimeMultipartContent())
                {
                    var provider = await Request.Content.ReadAsMultipartAsync(new MultipartMemoryStreamProvider());

                    // Prefer explicit base64 text part when provided
                    var file64Part = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "fileBase64", StringComparison.OrdinalIgnoreCase));

                    if (file64Part != null)
                    {
                        var file64Text = await file64Part.ReadAsStringAsync();
                        string decodeError;
                        if (!TryDecodeDocument(file64Text, out fileBytes, out decodeError))
                            return BadRequest("Invalid multipart: fileBase64 invalid: " + decodeError);

                        // try to get friendly filename from any content-disposition that includes filename
                        var filePartForName = provider.Contents.FirstOrDefault(c =>
                            c.Headers.ContentDisposition != null &&
                            !string.IsNullOrWhiteSpace(c.Headers.ContentDisposition.FileName));
                        if (filePartForName != null)
                        {
                            uploadedFileName = filePartForName.Headers.ContentDisposition.FileName?.Trim('"');
                            if (!string.IsNullOrWhiteSpace(uploadedFileName))
                                uploadedFileName = Path.GetFileName(uploadedFileName);
                        }
                    }
                    else
                    {
                        // binary file part named "file"
                        var filePart = provider.Contents.FirstOrDefault(c =>
                            c.Headers.ContentDisposition != null &&
                            string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "file", StringComparison.OrdinalIgnoreCase));

                        if (filePart != null)
                        {
                            fileBytes = await filePart.ReadAsByteArrayAsync();
                            uploadedFileName = filePart.Headers.ContentDisposition.FileName?.Trim('"');
                            if (!string.IsNullOrWhiteSpace(uploadedFileName))
                                uploadedFileName = Path.GetFileName(uploadedFileName);
                        }
                    }

                    if (fileBytes == null)
                        return BadRequest("Invalid multipart: missing 'file' or 'fileBase64' part");

                    // metadata part (name = "metadata")
                    MetadataDto metadata = null;
                    var metaPart = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "metadata", StringComparison.OrdinalIgnoreCase));
                    if (metaPart != null)
                    {
                        var metaText = await metaPart.ReadAsStringAsync();
                        try { metadata = JsonConvert.DeserializeObject<MetadataDto>(metaText); } catch { metadata = null; }
                    }

                    // tokens part (name = "tokens")
                    List<TokenDto> tokens = null;
                    var tokensPart = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "tokens", StringComparison.OrdinalIgnoreCase));
                    if (tokensPart != null)
                    {
                        var tokensText = await tokensPart.ReadAsStringAsync();
                        try { tokens = JsonConvert.DeserializeObject<List<TokenDto>>(tokensText); } catch { tokens = null; }
                    }

                    request = new UploadTemplateRequest
                    {
                        FileBase64 = fileBytes != null ? Convert.ToBase64String(fileBytes) : null,
                        FileName = uploadedFileName,
                        Tokens = tokens,
                        Metadata = metadata
                    };
                }
                else
                {
                    // Expect JSON body with FileBase64 property
                    request = await Request.Content.ReadAsAsync<UploadTemplateRequest>();
                    if (request == null)
                        return BadRequest("Invalid request payload");

                    string decodeError;
                    if (!TryDecodeDocument(request.FileBase64, out fileBytes, out decodeError))
                        return BadRequest("Invalid document payload: " + decodeError);

                    uploadedFileName = request.FileName;
                    if (!string.IsNullOrWhiteSpace(uploadedFileName))
                        uploadedFileName = Path.GetFileName(uploadedFileName);
                }
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }

            if (request == null || string.IsNullOrWhiteSpace(request.FileBase64))
                return BadRequest("Invalid request: missing file");

            // Ensure we have bytes
            if (fileBytes == null)
            {
                string decodeError;
                if (!TryDecodeDocument(request.FileBase64, out fileBytes, out decodeError))
                    return BadRequest("Invalid document payload: " + decodeError);
            }

            // At this point we accept whatever bytes were uploaded and save them as-is.
            // No OpenXML validation performed here (ValidateContentControlTags removed per request).

            var templatesPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "Templates");
            if (!Directory.Exists(templatesPath)) Directory.CreateDirectory(templatesPath);

            var templateId = Guid.NewGuid().ToString("N");
            var version = "1.0";
            var fileNameFinal = $"{templateId}_v{version}.docx";
            var filePath = Path.Combine(templatesPath, fileNameFinal);

            try
            {
                File.WriteAllBytes(filePath, fileBytes);

                var metadataOut = new
                {
                    TemplateId = templateId,
                    Version = version,
                    FileName = !string.IsNullOrWhiteSpace(request.FileName) ? request.FileName : (!string.IsNullOrWhiteSpace(uploadedFileName) ? uploadedFileName : fileNameFinal),
                    UploadedBy = request.Metadata != null ? request.Metadata.UploadedBy : "unknown",
                    Tenant = request.Metadata != null ? request.Metadata.Tenant : null,
                    UploadedOn = DateTime.UtcNow,
                    WorkflowState = "Draft"
                };
                File.WriteAllText(Path.Combine(templatesPath, templateId + ".json"), JsonConvert.SerializeObject(metadataOut, Formatting.Indented));

                // Return camelCase payload so the front-end (Home.js) sees result.success, result.templateId, etc.
                return Ok(new
                {
                    success = true,
                    templateId = templateId,
                    version = version,
                    workflow = "Draft"
                });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // NEW: POST api/templates/{id}/update
        // Update an existing template by id. Accepts multipart or JSON body with FileBase64.
        [HttpPost]
        [Route("{id}/update")]
        public async Task<IHttpActionResult> Update(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
                return BadRequest("Missing template id");

            UploadTemplateRequest request = null;
            byte[] fileBytes = null;
            string uploadedFileName = null;

            try
            {
                if (Request.Content.IsMimeMultipartContent())
                {
                    var provider = await Request.Content.ReadAsMultipartAsync(new MultipartMemoryStreamProvider());

                    var file64Part = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "fileBase64", StringComparison.OrdinalIgnoreCase));

                    if (file64Part != null)
                    {
                        var file64Text = await file64Part.ReadAsStringAsync();
                        string decodeError;
                        if (!TryDecodeDocument(file64Text, out fileBytes, out decodeError))
                            return BadRequest("Invalid multipart: fileBase64 invalid: " + decodeError);

                        var filePartForName = provider.Contents.FirstOrDefault(c =>
                            c.Headers.ContentDisposition != null &&
                            !string.IsNullOrWhiteSpace(c.Headers.ContentDisposition.FileName));
                        if (filePartForName != null)
                        {
                            uploadedFileName = filePartForName.Headers.ContentDisposition.FileName?.Trim('"');
                            if (!string.IsNullOrWhiteSpace(uploadedFileName))
                                uploadedFileName = Path.GetFileName(uploadedFileName);
                        }
                    }
                    else
                    {
                        var filePart = provider.Contents.FirstOrDefault(c =>
                            c.Headers.ContentDisposition != null &&
                            string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "file", StringComparison.OrdinalIgnoreCase));

                        if (filePart != null)
                        {
                            fileBytes = await filePart.ReadAsByteArrayAsync();
                            uploadedFileName = filePart.Headers.ContentDisposition.FileName?.Trim('"');
                            if (!string.IsNullOrWhiteSpace(uploadedFileName))
                                uploadedFileName = Path.GetFileName(uploadedFileName);
                        }
                    }

                    if (fileBytes == null)
                        return BadRequest("Invalid multipart: missing 'file' or 'fileBase64' part");

                    // metadata part (name = "metadata")
                    MetadataDto metadata = null;
                    var metaPart = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "metadata", StringComparison.OrdinalIgnoreCase));
                    if (metaPart != null)
                    {
                        var metaText = await metaPart.ReadAsStringAsync();
                        try { metadata = JsonConvert.DeserializeObject<MetadataDto>(metaText); } catch { metadata = null; }
                    }

                    List<TokenDto> tokens = null;
                    var tokensPart = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "tokens", StringComparison.OrdinalIgnoreCase));
                    if (tokensPart != null)
                    {
                        var tokensText = await tokensPart.ReadAsStringAsync();
                        try { tokens = JsonConvert.DeserializeObject<List<TokenDto>>(tokensText); } catch { tokens = null; }
                    }

                    request = new UploadTemplateRequest
                    {
                        FileBase64 = fileBytes != null ? Convert.ToBase64String(fileBytes) : null,
                        FileName = uploadedFileName,
                        Tokens = tokens,
                        Metadata = metadata
                    };
                }
                else
                {
                    request = await Request.Content.ReadAsAsync<UploadTemplateRequest>();
                    if (request == null)
                        return BadRequest("Invalid request payload");

                    string decodeError;
                    if (!TryDecodeDocument(request.FileBase64, out fileBytes, out decodeError))
                        return BadRequest("Invalid document payload: " + decodeError);

                    uploadedFileName = request.FileName;
                    if (!string.IsNullOrWhiteSpace(uploadedFileName))
                        uploadedFileName = Path.GetFileName(uploadedFileName);
                }
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }

            if (request == null || string.IsNullOrWhiteSpace(request.FileBase64))
                return BadRequest("Invalid request: missing file");

            // ensure bytes
            if (fileBytes == null)
            {
                string decodeError;
                if (!TryDecodeDocument(request.FileBase64, out fileBytes, out decodeError))
                    return BadRequest("Invalid document payload: " + decodeError);
            }

            var templatesPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "Templates");
            if (!Directory.Exists(templatesPath))
                return NotFound();

            var metaPath = Path.Combine(templatesPath, id + ".json");
            string existingVersion = null;
            string friendlyName = null;
            if (File.Exists(metaPath))
            {
                try
                {
                    var meta = JObject.Parse(File.ReadAllText(metaPath));
                    existingVersion = meta.Value<string>("Version");
                    friendlyName = meta.Value<string>("FileName") ?? Path.GetFileName(id);
                }
                catch
                {
                    existingVersion = null;
                }
            }

            // Determine new version: increment minor version if possible
            string newVersion = "1.0";
            try
            {
                if (!string.IsNullOrWhiteSpace(existingVersion))
                {
                    var parts = existingVersion.Split('.');
                    int major = 1, minor = 0;
                    if (parts.Length >= 1) int.TryParse(parts[0], out major);
                    if (parts.Length >= 2) int.TryParse(parts[1], out minor);
                    minor++;
                    newVersion = $"{major}.{minor}";
                }
            }
            catch
            {
                newVersion = DateTime.UtcNow.ToString("yyyyMMddHHmmss");
            }

            var fileNameFinal = $"{id}_v{newVersion}.docx";
            var filePath = Path.Combine(templatesPath, fileNameFinal);

            try
            {
                File.WriteAllBytes(filePath, fileBytes);

                var metadataOut = new
                {
                    TemplateId = id,
                    Version = newVersion,
                    FileName = !string.IsNullOrWhiteSpace(request.FileName) ? request.FileName : (!string.IsNullOrWhiteSpace(uploadedFileName) ? uploadedFileName : (friendlyName ?? fileNameFinal)),
                    UploadedBy = request.Metadata != null ? request.Metadata.UploadedBy : "unknown",
                    Tenant = request.Metadata != null ? request.Metadata.Tenant : null,
                    UploadedOn = DateTime.UtcNow,
                    WorkflowState = "Draft"
                };
                File.WriteAllText(Path.Combine(templatesPath, id + ".json"), JsonConvert.SerializeObject(metadataOut, Formatting.Indented));

                return Ok(new
                {
                    success = true,
                    templateId = id,
                    version = newVersion,
                    workflow = "Draft"
                });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // Helper: try decode either true base64 or raw binary string (char->byte)
        private bool TryDecodeDocument(string input, out byte[] bytes, out string errorMessage)
        {
            bytes = null;
            errorMessage = null;
            if (string.IsNullOrEmpty(input))
            {
                errorMessage = "empty payload";
                return false;
            }

            var cleaned = input.Trim();
            var comma = cleaned.IndexOf(',');
            if (comma >= 0 && cleaned.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            {
                cleaned = cleaned.Substring(comma + 1);
            }

            try
            {
                bytes = Convert.FromBase64String(cleaned);
                return true;
            }
            catch (FormatException)
            {
                try
                {
                    var b = new byte[cleaned.Length];
                    for (int i = 0; i < cleaned.Length; i++)
                    {
                        b[i] = (byte)(cleaned[i] & 0xFF);
                    }
                    bytes = b;
                    return true;
                }
                catch (Exception ex)
                {
                    errorMessage = "Failed to decode payload as base64 or binary string: " + ex.Message;
                    return false;
                }
            }
            catch (Exception ex)
            {
                errorMessage = "Failed to decode payload: " + ex.Message;
                return false;
            }
        }

        // GET api/templates/list
        [HttpGet]
        [Route("list")]
        public IHttpActionResult List()
        {
            var templatesPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "Templates");
            if (!Directory.Exists(templatesPath))
            {
                return Ok(new List<TemplateInfo>());
            }

            var jsonFiles = Directory.GetFiles(templatesPath, "*.json");
            var list = new List<TemplateInfo>();
            foreach (var jf in jsonFiles)
            {
                try
                {
                    var content = File.ReadAllText(jf);
                    var jo = JObject.Parse(content);
                    var id = jo.Value<string>("TemplateId") ?? Path.GetFileNameWithoutExtension(jf);
                    var info = new TemplateInfo
                    {
                        TemplateId = id,
                        FileName = jo.Value<string>("FileName"),
                        Version = jo.Value<string>("Version"),
                        UploadedBy = jo.Value<string>("UploadedBy"),
                        Tenant = jo.Value<string>("Tenant"),
                        UploadedOn = jo.Value<DateTime?>("UploadedOn"),
                        WorkflowState = jo.Value<string>("WorkflowState")
                    };
                    list.Add(info);
                }
                catch
                {
                    // ignore malformed metadata
                    continue;
                }
            }

            // Return newest first by UploadedOn
            list = list.OrderByDescending(t => t.UploadedOn ?? DateTime.MinValue).ToList();
            return Ok(list);
        }

        // NEW: GET api/templates/{id}
        // Return the metadata JSON for a specific template id (reads App_Data/Templates/{id}.json)
        [HttpGet]
        [Route("{id}")]
        public IHttpActionResult GetMetadata(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
                return BadRequest("Missing template id");

            var templatesPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "Templates");
            var metaPath = Path.Combine(templatesPath, id + ".json");

            if (!File.Exists(metaPath))
                return NotFound();

            try
            {
                var content = File.ReadAllText(metaPath);
                var jo = JObject.Parse(content);
                return Ok(jo);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // GET api/templates/{id}/download
        // Returns JSON with FileBase64 (string) by default. If client requests "?raw=true" or Accept includes
        // "application/vnd.openxmlformats-officedocument.wordprocessingml.document" the endpoint returns the
        // binary .docx as an attachment (application/octet-stream) so clients can fetch a proper blob.
        [HttpGet]
        [Route("{id}/download")]
        public IHttpActionResult Download(string id, bool raw = false)
        {
            var templatesPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "Templates");
            if (!Directory.Exists(templatesPath))
                return NotFound();

            var matches = Directory.GetFiles(templatesPath, id + "_v*.docx");
            if (matches == null || matches.Length == 0)
                return NotFound();

            var chosen = matches.OrderByDescending(f => File.GetLastWriteTimeUtc(f)).First();
            try
            {
                var bytes = File.ReadAllBytes(chosen);

                // If client explicitly wants the raw file bytes (so it can create a Blob/ArrayBuffer),
                // return a binary file response. Home.js can call fetch(...).arrayBuffer() against this URL.
                if (raw || Request.Headers.Accept.Any(h => h.MediaType != null &&
                                                            h.MediaType.IndexOf("application/vnd.openxmlformats-officedocument.wordprocessingml.document", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    var resp = new System.Net.Http.HttpResponseMessage(System.Net.HttpStatusCode.OK);
                    resp.Content = new ByteArrayContent(bytes);
                    resp.Content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue("application/vnd.openxmlformats-officedocument.wordprocessingml.document");
                    resp.Content.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("attachment")
                    {
                        FileName = Path.GetFileName(chosen)
                    };
                    return ResponseMessage(resp);
                }

                // Otherwise return a JSON payload with a base64 string (explicitly a JSON STRING).
                var base64 = Convert.ToBase64String(bytes);

                // Prefer friendly filename from metadata if available
                string friendlyName = Path.GetFileName(chosen);
                var metaPath = Path.Combine(templatesPath, id + ".json");
                if (File.Exists(metaPath))
                {
                    try
                    {
                        var meta = JObject.Parse(File.ReadAllText(metaPath));
                        var fn = meta.Value<string>("FileName");
                        if (!string.IsNullOrWhiteSpace(fn))
                            friendlyName = fn;
                    }
                    catch
                    {
                        // ignore malformed metadata
                    }
                }

                // Build explicit JObject to guarantee FileBase64 is serialized as JSON string.
                var jo = new JObject
                {
                    ["FileBase64"] = base64,
                    ["FileName"] = friendlyName
                };

                return Ok(jo);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        [HttpPost]
        [Route("header/upload")]
        public async Task<IHttpActionResult> UploadHeader()
        {
            try
            {
                byte[] fileBytes = null;
                string uploadedFileName = null;

                if (Request.Content.IsMimeMultipartContent())
                {
                    var provider = await Request.Content.ReadAsMultipartAsync(new MultipartMemoryStreamProvider());

                    // Prefer binary file part named "file"
                    var filePart = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "file", StringComparison.OrdinalIgnoreCase));

                    if (filePart != null)
                    {
                        fileBytes = await filePart.ReadAsByteArrayAsync();
                        uploadedFileName = filePart.Headers.ContentDisposition.FileName?.Trim('"');
                    }
                    else
                    {
                        // Accept fileBase64 part as fallback
                        var file64Part = provider.Contents.FirstOrDefault(c =>
                            c.Headers.ContentDisposition != null &&
                            string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "fileBase64", StringComparison.OrdinalIgnoreCase));
                        if (file64Part != null)
                        {
                            var file64Text = await file64Part.ReadAsStringAsync();
                            string decodeError;
                            if (!TryDecodeDocument(file64Text, out fileBytes, out decodeError))
                                return BadRequest("Invalid fileBase64: " + decodeError);
                        }
                    }
                }
                else
                {
                    // Not multipart: expect JSON with FileBase64 property
                    var req = await Request.Content.ReadAsAsync<dynamic>();
                    if (req == null || req.FileBase64 == null)
                        return BadRequest("Invalid request payload");
                    string decodeError;
                    if (!TryDecodeDocument((string)req.FileBase64, out fileBytes, out decodeError))
                        return BadRequest("Invalid fileBase64: " + decodeError);
                }

                if (fileBytes == null)
                    return BadRequest("Missing file");

                var hfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "HeaderFooter");
                if (!Directory.Exists(hfPath)) Directory.CreateDirectory(hfPath);

                // Use a deterministic filename for header to make retrieval simple
                var finalName = string.IsNullOrWhiteSpace(uploadedFileName) ? "header_" + Guid.NewGuid().ToString("N") : Path.GetFileName(uploadedFileName);
                var savePath = Path.Combine(hfPath, finalName);
                File.WriteAllBytes(savePath, fileBytes);

                return Ok(new { success = true, fileName = finalName, savedPath = savePath });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }
        [HttpGet]
        [Route("header/list")]
        public IHttpActionResult ListHeaders()
        {
            try
            {
                var hfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "HeaderFooter");
                if (!Directory.Exists(hfPath))
                    return Ok(new List<object>());

                var files = Directory.GetFiles(hfPath)
                    .Select(f => new
                    {
                        FileName = Path.GetFileName(f),
                        Size = new FileInfo(f).Length,
                        LastModifiedUtc = File.GetLastWriteTimeUtc(f)
                    })
                    .OrderByDescending(f => f.LastModifiedUtc)
                    .ToList();

                return Ok(files);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // GET api/templates/footer/list
        [HttpGet]
        [Route("footer/list")]
        public IHttpActionResult ListFooters()
        {
            try
            {
                var hfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "HeaderFooter");
                if (!Directory.Exists(hfPath))
                    return Ok(new List<object>());

                var files = Directory.GetFiles(hfPath)
                    .Select(f => new
                    {
                        FileName = Path.GetFileName(f),
                        Size = new FileInfo(f).Length,
                        LastModifiedUtc = File.GetLastWriteTimeUtc(f)
                    })
                    .OrderByDescending(f => f.LastModifiedUtc)
                    .ToList();

                return Ok(files);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // GET api/templates/header/download?name=filename
        [HttpGet]
        [Route("header/download")]
        public IHttpActionResult DownloadHeader(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return BadRequest("Missing name");
            try
            {
                var hfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "HeaderFooter");
                var filePath = Path.Combine(hfPath, Path.GetFileName(name));
                if (!System.IO.File.Exists(filePath)) return NotFound();

                var bytes = System.IO.File.ReadAllBytes(filePath);
                var resp = new System.Net.Http.HttpResponseMessage(System.Net.HttpStatusCode.OK);
                resp.Content = new ByteArrayContent(bytes);
                var ext = Path.GetExtension(filePath).ToLowerInvariant();
                var mime = "application/octet-stream";
                if (ext == ".png") mime = "image/png";
                else if (ext == ".jpg" || ext == ".jpeg") mime = "image/jpeg";
                resp.Content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue(mime);
                resp.Content.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("inline")
                {
                    FileName = Path.GetFileName(filePath)
                };
                return ResponseMessage(resp);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }

        // GET api/templates/footer/download?name=filename
        [HttpGet]
        [Route("footer/download")]
        public IHttpActionResult DownloadFooter(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return BadRequest("Missing name");
            try
            {
                var hfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "HeaderFooter");
                var filePath = Path.Combine(hfPath, Path.GetFileName(name));
                if (!System.IO.File.Exists(filePath)) return NotFound();

                var bytes = System.IO.File.ReadAllBytes(filePath);
                var resp = new System.Net.Http.HttpResponseMessage(System.Net.HttpStatusCode.OK);
                resp.Content = new ByteArrayContent(bytes);
                var ext = Path.GetExtension(filePath).ToLowerInvariant();
                var mime = "application/octet-stream";
                if (ext == ".png") mime = "image/png";
                else if (ext == ".jpg" || ext == ".jpeg") mime = "image/jpeg";
                resp.Content.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue(mime);
                resp.Content.Headers.ContentDisposition = new System.Net.Http.Headers.ContentDispositionHeaderValue("inline")
                {
                    FileName = Path.GetFileName(filePath)
                };
                return ResponseMessage(resp);
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }
        // POST api/templates/footer/upload
        [HttpPost]
        [Route("footer/upload")]
        public async Task<IHttpActionResult> UploadFooter()
        {
            try
            {
                byte[] fileBytes = null;
                string uploadedFileName = null;

                if (Request.Content.IsMimeMultipartContent())
                {
                    var provider = await Request.Content.ReadAsMultipartAsync(new MultipartMemoryStreamProvider());

                    var filePart = provider.Contents.FirstOrDefault(c =>
                        c.Headers.ContentDisposition != null &&
                        string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "file", StringComparison.OrdinalIgnoreCase));

                    if (filePart != null)
                    {
                        fileBytes = await filePart.ReadAsByteArrayAsync();
                        uploadedFileName = filePart.Headers.ContentDisposition.FileName?.Trim('"');
                    }
                    else
                    {
                        var file64Part = provider.Contents.FirstOrDefault(c =>
                            c.Headers.ContentDisposition != null &&
                            string.Equals((c.Headers.ContentDisposition.Name ?? "").Trim('"'), "fileBase64", StringComparison.OrdinalIgnoreCase));
                        if (file64Part != null)
                        {
                            var file64Text = await file64Part.ReadAsStringAsync();
                            string decodeError;
                            if (!TryDecodeDocument(file64Text, out fileBytes, out decodeError))
                                return BadRequest("Invalid fileBase64: " + decodeError);
                        }
                    }
                }
                else
                {
                    var req = await Request.Content.ReadAsAsync<dynamic>();
                    if (req == null || req.FileBase64 == null)
                        return BadRequest("Invalid request payload");
                    string decodeError;
                    if (!TryDecodeDocument((string)req.FileBase64, out fileBytes, out decodeError))
                        return BadRequest("Invalid fileBase64: " + decodeError);
                }

                if (fileBytes == null)
                    return BadRequest("Missing file");

                var hfPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "App_Data", "HeaderFooter");
                if (!Directory.Exists(hfPath)) Directory.CreateDirectory(hfPath);

                var finalName = string.IsNullOrWhiteSpace(uploadedFileName) ? "footer_" + Guid.NewGuid().ToString("N") : Path.GetFileName(uploadedFileName);
                var savePath = Path.Combine(hfPath, finalName);
                File.WriteAllBytes(savePath, fileBytes);

                return Ok(new { success = true, fileName = finalName, savedPath = savePath });
            }
            catch (Exception ex)
            {
                return InternalServerError(ex);
            }
        }
    }

    // Models (unchanged)...
    public class UploadTemplateRequest
    {
        public string FileBase64 { get; set; }
        public string FileName { get; set; }
        public List<TokenDto> Tokens { get; set; }
        public MetadataDto Metadata { get; set; }
    }

    public class TokenDto
    {
        public string tag { get; set; }
        public string title { get; set; }
        public string type { get; set; }
    }

    public class MetadataDto
    {
        public string UploadedBy { get; set; }
        public string Tenant { get; set; }
    }

    public class UploadTemplateResponse
    {
        public bool Success { get; set; }
        public string TemplateId { get; set; }
        public string Version { get; set; }
        public string Workflow { get; set; }
        public string Message { get; set; }
    }

    // Helper DTOs
    public class TemplateInfo
    {
        public string TemplateId { get; set; }
        public string FileName { get; set; }
        public string Version { get; set; }
        public string UploadedBy { get; set; }
        public string Tenant { get; set; }
        public DateTime? UploadedOn { get; set; }
        public string WorkflowState { get; set; }
    }

}
