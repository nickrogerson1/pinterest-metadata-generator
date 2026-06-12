use anyhow::{anyhow, Context, Result};
use base64::{engine::general_purpose::STANDARD as BASE64, Engine};
use futures::stream::{self, StreamExt};
use mime_guess::MimeGuess;
use serde::{Deserialize, Serialize};
use std::{env, path::{Path, PathBuf}};
use tokio::{fs, time::{sleep, Duration}};
use walkdir::WalkDir;
use natord::compare;
use titlecase::Titlecase;
use rand::Rng;
use rust_xlsxwriter::{Format, Workbook};

#[derive(Debug, Serialize, Deserialize)]
struct Metadata {
    title: String,
    description: String,
    alt_text: String,
}

#[derive(Debug)]
struct Record {
    file_name: String,
    title: String,
    description: String,
    alt_text: String,
    data_url: String,
}

#[derive(Debug, Deserialize)]
struct ChatCompletionResponse {
    choices: Vec<Choice>,
}

#[derive(Debug, Deserialize)]
struct Choice {
    message: Message,
}

#[derive(Debug, Deserialize)]
struct Message {
    content: String,
}

const DEFAULT_CONCURRENCY: usize = 100;
const OPENAI_URL: &str = "https://api.openai.com/v1/chat/completions";
const OPENAI_MODEL: &str = "gpt-5.2";



fn main() -> Result<()> {
    dotenvy::dotenv().ok();

    let folder = env::args().nth(1).unwrap_or_else(|| ".".to_string());
    let board_name_opt = env::args().nth(2);

    let rt = tokio::runtime::Builder::new_multi_thread()
        .enable_all()
        .build()
        .context("Failed to build Tokio runtime")?;

    rt.block_on(run(folder, board_name_opt))
}


async fn run(folder: String, board_name_opt: Option<String>) -> Result<()> {
    let env = |k: &str| std::env::var(k).ok();

    let folder_path = PathBuf::from(&folder);

    if !folder_path.exists() || !folder_path.is_dir() {
        return Err(anyhow!("Provided path is not a directory: {}", folder_path.display()));
    }

    let api_key = std::env::var("OPENAI_API_KEY")
        .context("Please set OPENAI_API_KEY environment variable")?;

    let concurrency: usize = std::env::var("OPENAI_CONCURRENCY")
        .ok()
        .and_then(|v| v.parse().ok())
        .unwrap_or(DEFAULT_CONCURRENCY);

    let image_paths = collect_image_files(&folder_path);
    if image_paths.is_empty() {
        println!("No image files found in {}", folder_path.display());
        return Ok(());
    }

    let client = reqwest::Client::builder()
        .timeout(Duration::from_secs(60))
        .build()?;

    // Optionally fetch board_id only if board_name was provided
    let mut board_id_opt: Option<String> = None;
    if let Some(ref board_name) = board_name_opt {
        println!("Looking up board ID for '{}'", board_name);

        let pinterest_token = env("PINTEREST_ACCESS_TOKEN")
            .context("Please set PINTEREST_ACCESS_TOKEN environment variable")?;

        let board_id = fetch_pinterest_board_id(&client, &pinterest_token, board_name).await?;
        println!("Using board_id: {}", board_id);
        board_id_opt = Some(board_id);
    } else {
        println!("No board_name provided; skipping Pinterest board lookup and CSV board_id column.");
    }

    println!("Found {} images. Processing with concurrency {}...", image_paths.len(), concurrency);

    // Process images concurrently with a limit
    let results: Vec<_> = stream::iter(image_paths.into_iter().map(|path| {
        let api_key = api_key.clone();
        let client = client.clone();
        async move {
            match process_one(&client, &api_key, &path).await {
                Ok(rec) => Ok(rec),
                Err(e) => {
                    eprintln!("Error processing {}: {e:#}", path.display());
                    Err(e)
                }
            }
        }
    }))
    .buffer_unordered(concurrency)
    .collect()
    .await;

    // Filter successes
    let mut records: Vec<Record> = Vec::new();
    for r in results {
        if let Ok(rec) = r {
            records.push(rec);
        }
    }

    if records.is_empty() {
        eprintln!("No successful results to write.");
        return Ok(());
    }

    // Natural sort by file name (so file-2 < file-11 correctly)
    // records.sort_by(|a, b| compare(&a.file_name, &b.file_name));
    records.sort_by(|a, b| {
        let a_stem = Path::new(&a.file_name).file_stem().and_then(|s| s.to_str()).unwrap_or(&a.file_name);
        let b_stem = Path::new(&b.file_name).file_stem().and_then(|s| s.to_str()).unwrap_or(&b.file_name);
        compare(a_stem, b_stem)
    });

    let out_path = folder_path.join("image_metadata.xlsx");
    write_xlsx(&out_path, &records, board_id_opt.as_deref())?;

    println!("Wrote {} rows to {}", records.len(), out_path.display());
    Ok(())
}


fn collect_image_files(folder: &Path) -> Vec<PathBuf> {
    let exts = ["jpg", "jpeg", "png", "webp", "gif", "bmp", "tiff", "tif", "avif"];
    let mut files = Vec::new();

    for entry in WalkDir::new(folder).into_iter().filter_map(|e| e.ok()) {
        if entry.file_type().is_file() {
            let p = entry.path();
            if let Some(ext) = p.extension().and_then(|e| e.to_str()).map(|s| s.to_lowercase()) {
                if exts.contains(&ext.as_str()) {
                    files.push(p.to_path_buf());
                }
            }
        }
    }
    files
}


async fn process_one(client: &reqwest::Client, api_key: &str, image_path: &Path) -> Result<Record> {
    let data_url = image_to_data_url(image_path).await?;
    let filename = image_path.file_name().and_then(|s| s.to_str()).unwrap_or("image").to_string();

    // Optional: pass a hint based on filename to the model
    let filename_hint = sanitize_filename_hint(&filename);

    let meta = generate_metadata(client, api_key, &data_url, Some(&filename_hint)).await?;

    Ok(Record {
        file_name: filename,
        title: meta.title,
        description: meta.description,
        alt_text: meta.alt_text,
        data_url,
    })
}


fn sanitize_filename_hint(name: &str) -> String {
    // Convert typical SEO file names into human-readable hint
    name.replace(['_', '-'], " ")
    .trim_matches(|c: char| !c.is_alphanumeric() && c != ' ')
    .to_string()
}


async fn image_to_data_url(path: &Path) -> Result<String> {
    let bytes = fs::read(path).await.with_context(|| format!("Reading file {}", path.display()))?;
    let mime = guess_mime(path).unwrap_or_else(|| "application/octet-stream".parse().unwrap());
    let b64 = BASE64.encode(&bytes);
    Ok(format!("data:{};base64,{}", mime, b64))
}


fn guess_mime(path: &Path) -> Option<mime::Mime> {
    let guess = MimeGuess::from_path(path).first();
    guess
}


const CLICK_VARIANTS: [&str; 20] = [
    "click the link to learn more.",
    "click the link to read more.",
    "tap the link to learn more.",
    "tap the link to read more.",
    "follow the link to learn more.",
    "follow the link to read more.",
    "click on the link to find out more.",
    "click on the link for more details.",
    "hit the link to discover more.",
    "open the link to get the full details.",
    "use the link to see more.",
    "select the link to read further.",
    "check the link for additional info.",
    "follow this link to learn more.",
    "follow this link to read more.",
    "click the link below to learn more.",
    "click the link to read more.",
    "tap the link for more information.",
    "open the link to explore further.",
    "use the link to continue reading."
];



async fn generate_metadata(client: &reqwest::Client, api_key: &str, data_url: &str, filename_hint: Option<&str>) -> Result<Metadata> {
    // Load keywords from an external file (optional).
    // Priority:
    // 1) KEYWORDS_FILE env var (any path, supports .json or .txt)
    // 2) keywords.json in CWD
    // 3) keywords.txt in CWD
    //
    // JSON format example:
    // {
    //   "main_keyword": "cozy living room",
    //   "supplementary_keywords": ["neutral decor", "modern sofa", "scandi style"]
    // }
    //
    // TXT format example:
    // First non-empty line = main keyword
    // Remaining lines or comma-separated values = supplementary keywords
    let mut main_keyword: Option<String> = None;
    let mut supplementary_keywords: Vec<String> = Vec::new();

    let mut candidate_paths: Vec<String> = Vec::new();
    if let Ok(p) = std::env::var("KEYWORDS_FILE") {
        candidate_paths.push(p);
    }
    candidate_paths.push("keywords.json".to_string());
    candidate_paths.push("keywords.txt".to_string());

    for p in candidate_paths {
        if let Ok(content) = fs::read_to_string(&p).await {
            let ext = std::path::Path::new(&p)
                .extension()
                .and_then(|e| e.to_str())
                .unwrap_or("")
                .to_lowercase();

            if ext == "json" {
                if let Ok(v) = serde_json::from_str::<serde_json::Value>(&content) {
                    if let Some(s) = v.get("main_keyword").and_then(|x| x.as_str()) {
                        let s = s.trim();
                        if !s.is_empty() {
                            main_keyword = Some(s.to_string());
                        }
                    }
                    if let Some(sk) = v.get("supplementary_keywords") {
                        match sk {
                            serde_json::Value::Array(arr) => {
                                for item in arr {
                                    if let Some(s) = item.as_str() {
                                        let t = s.trim();
                                        if !t.is_empty() {
                                            supplementary_keywords.push(t.to_string());
                                        }
                                    }
                                }
                            }
                            serde_json::Value::String(s) => {
                                for part in s.split(',') {
                                    let t = part.trim();
                                    if !t.is_empty() {
                                        supplementary_keywords.push(t.to_string());
                                    }
                                }
                            }
                            _ => {}
                        }
                    }
                }
            } else {
                // Treat as plain text
                let mut lines: Vec<String> = content
                    .lines()
                    .map(|l| l.trim().to_string())
                    .filter(|l| !l.is_empty())
                    .collect();

                if !lines.is_empty() {
                    main_keyword = Some(lines.remove(0));
                }

                // Remaining lines could be keywords or a single comma-separated line
                if !lines.is_empty() {
                    if lines.len() == 1 && lines[0].contains(',') {
                        for part in lines[0].split(',') {
                            let t = part.trim();
                            if !t.is_empty() {
                                supplementary_keywords.push(t.to_string());
                            }
                        }
                    } else {
                        supplementary_keywords.extend(lines);
                    }
                }
            }

            // Stop after successfully reading one file (even if partial)
            if main_keyword.is_some() || !supplementary_keywords.is_empty() {
                break;
            }
        }
    }

    // Build the prompt with explicit inclusion of the keywords
    let mut prompt = String::from(
        "Generate Pinterest metadata in English for this image.\n\nRequirements:\n- Write a compelling, specific, human-friendly title (<= 100 characters).\n"
    );

    if let Some(ref mk) = main_keyword {
        prompt.push_str(&format!("- The title must include the exact phrase: \"{}\".\n", mk));

        let idx = rand::rng().random_range(0..CLICK_VARIANTS.len()-1); // 0..20 if you know it's 20
        let variant: &str = CLICK_VARIANTS[idx];

        print!("Idx: {}\n", idx);
        
        prompt.push_str(&(format!(
            "- Write a helpful, keyword-rich description (<= 500 characters) which connects the image to the main keyword: {}.\n \
            - Do not suggest saving or bookmarking (e.g., avoid \"Pin it for later\", \"Save this idea\", etc.).\n \
            - Never use emdashes (—); use regular hyphens (-) only.\n \
            - Focus the description on the main keyword.\n \
            - Make sure you add \"and {}\" at the end of the description.\n",
            mk,
            variant
        )));

        if !supplementary_keywords.is_empty() {
            let supp_joined = supplementary_keywords.join(", ").to_lowercase();
            prompt.push_str(&format!(
                "- Incorporate one or two of these supplementary keywords naturally in the description (if relevant & appropriate - avoid keyword stuffing) \
                or use semantically similar keywords as well to avoid repetition. Supplementary keywords: {}.\n \
                If there are not enough supplementary keywords, then just focus on the main keyword: {}",
                supp_joined,
                mk
            ));
        }
    }

    prompt.push_str(
        "- Write concise, literal alt text describing what's visually in the image (<= 150 characters).\n \
        - Do not quote any text in the actual image; describe the visual elements only.\n"
    );

 
    println!("Using prompt:\n{}", prompt);

    // JSON schema response format to ensure clean parsing
    let response_format = serde_json::json!({
        "type": "json_schema",
        "json_schema": {
            "name": "pinterest_metadata",
            "strict": true,
            "schema": {
                "type": "object",
                "additionalProperties": false,
                "properties": {
                    "title": { "type": "string", "maxLength": 100 },
                    "description": { "type": "string", "maxLength": 500 },
                    "alt_text": { "type": "string", "maxLength": 150 }
                },
                "required": ["title", "description", "alt_text"]
            }
        }
    });

    let body = serde_json::json!({
        "model": OPENAI_MODEL,
        "response_format": response_format,
        "messages": [
            {
                "role": "system",
                "content": "You create concise, helpful Pinterest metadata that strictly follows the schema."
            },
            {
                "role": "user",
                "content": [
                    { "type": "text", "text": prompt },
                    { "type": "image_url", "image_url": { "url": data_url } }
                ]
            }
        ]
    });

    // Retry up to 3 times with exponential backoff
    let mut last_err: Option<anyhow::Error> = None;
    for attempt in 0..3 {
        let req = client
            .post(OPENAI_URL)
            .bearer_auth(api_key)
            .header("Content-Type", "application/json")
            .json(&body);

        match req.send().await {
            Ok(resp) => {
                if !resp.status().is_success() {
                    let status = resp.status();
                    let text = resp.text().await.unwrap_or_default();
                    last_err = Some(anyhow!("OpenAI API error: {} - {}", status, text));
                } else {
                    let resp_json: ChatCompletionResponse = resp.json().await
                        .context("Decoding OpenAI response JSON")?;
                    let content = resp_json
                        .choices
                        .get(0)
                        .ok_or_else(|| anyhow!("No choices in OpenAI response"))?
                        .message
                        .content
                        .clone();

                    let meta: Metadata = serde_json::from_str(&content)
                        .with_context(|| format!("Parsing model JSON content: {}", content))?;

                    return Ok(meta);
                }
            }
            Err(e) => {
                last_err = Some(anyhow!("HTTP error: {}", e));
            }
        }

        // Backoff
        let backoff_ms = 500u64 * 2u64.saturating_pow(attempt as u32);
        sleep(Duration::from_millis(backoff_ms)).await;
    }

    Err(last_err.unwrap_or_else(|| anyhow!("Failed to get response from OpenAI")))
}

fn write_xlsx(path: &Path, records: &[Record], board_id: Option<&str>) -> Result<()> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();

    // Freeze the header row.
    worksheet.set_freeze_panes(1, 0)?;

    // Header row
    let mut headers = vec!["file_name", "title", "description", "alt_text"];
    if board_id.is_some() {
        headers.push("board_id");
    }

    let header_fmt = Format::new()
        .set_bold()
        .set_align(rust_xlsxwriter::FormatAlign::Center);

    for (col, h) in headers.iter().enumerate() {
        worksheet.write_string_with_format(0, col as u16, *h, &header_fmt)?;
    }

    // Column widths (expand description column).
    worksheet.set_column_width(0, 20.0)?;
    worksheet.set_column_width(1, 42.0)?;
    worksheet.set_column_width(2, 80.0)?; // expanded description column
    worksheet.set_column_width(3, 42.0)?;
    if board_id.is_some() {
        worksheet.set_column_width(4, 20.0)?;
    }

    let wrap = Format::new().set_text_wrap();

    for (i, r) in records.iter().enumerate() {
        let row = (i + 1) as u32;
        let titlecased = r.title.titlecase();

        worksheet.write_string(row, 0, &r.file_name)?;
        worksheet.write_string_with_format(row, 1, &titlecased, &wrap)?;
        worksheet.write_string_with_format(row, 2, &r.description, &wrap)?;
        worksheet.write_string_with_format(row, 3, &r.alt_text, &wrap)?;
        if let Some(bid) = board_id {
            worksheet.write_string(row, 4, bid)?;
        }
    }

    workbook.save(path)?;
    Ok(())
}



async fn fetch_pinterest_board_id(client: &reqwest::Client, access_token: &str, board_name: &str) -> Result<String> {
    let mut bookmark: Option<String> = None;
    let target = board_name.trim().to_lowercase();

    // Safety guard to avoid infinite loops
    let mut page_count = 0usize;

    loop {
        page_count += 1;

        if page_count > 50 {
            return Err(anyhow!("Exceeded pagination limit while searching for board '{}'", board_name));
        }

        let base = "https://api.pinterest.com/v5/boards";
        let mut url = reqwest::Url::parse(base)
            .map_err(|e| anyhow!("Invalid Pinterest boards URL: {e}"))?;
        
        if let Some(b) = &bookmark {
            url.query_pairs_mut().append_pair("bookmark", b);
        }

        let resp = client
            .get(url)
            .bearer_auth(access_token)
            .header("Accept", "application/json")
            .send()
            .await
            .context("Request to Pinterest API failed")?;

        if !resp.status().is_success() {
            let status = resp.status();
            let text = resp.text().await.unwrap_or_default();
            return Err(anyhow!("Pinterest API error: {} - {}", status, text));
        }

        let v: serde_json::Value = resp.json().await.context("Decoding Pinterest response JSON failed")?;
        let items = v.get("items")
            .and_then(|i| i.as_array())
            .ok_or_else(|| anyhow!("Pinterest response missing 'items' array"))?;

        for item in items {
            let name = item.get("name").and_then(|n| n.as_str()).unwrap_or("").trim().to_lowercase();
            if name == target {
                let id = item.get("id")
                    .and_then(|i| i.as_str())
                    .ok_or_else(|| anyhow!("Matched board missing 'id' field"))?;
                return Ok(id.to_string());
            }
        }

        // pagination
        bookmark = v.get("bookmark").and_then(|b| b.as_str()).map(|s| s.to_string());
        if bookmark.as_deref().unwrap_or("").is_empty() {
            break;
        }
    }

    Err(anyhow!("Board named '{}' not found in Pinterest account", board_name))
}