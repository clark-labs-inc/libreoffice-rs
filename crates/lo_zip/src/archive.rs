//! ZIP archive reader supporting stored (method 0) and deflate (method 8)
//! compression. Used by importers that need to parse OOXML/ODF packages.

use std::collections::BTreeMap;

use lo_core::{LoError, Result};

#[derive(Clone, Debug)]
pub struct ZipEntryMeta {
    pub name: String,
    pub method: u16,
    pub compressed_size: u32,
    pub uncompressed_size: u32,
    pub local_header_offset: u32,
}

#[derive(Clone, Debug)]
pub struct ZipArchive {
    bytes: Vec<u8>,
    entries: BTreeMap<String, ZipEntryMeta>,
}

impl ZipArchive {
    pub fn new(bytes: &[u8]) -> Result<Self> {
        let eocd = find_eocd(bytes)
            .ok_or_else(|| LoError::Parse("zip end-of-central-directory not found".to_string()))?;
        if eocd + 22 > bytes.len() {
            return Err(LoError::Parse(
                "truncated zip end-of-central-directory".to_string(),
            ));
        }
        let total_entries = read_u16(bytes, eocd + 10)? as usize;
        let central_directory_size = read_u32(bytes, eocd + 12)? as usize;
        let central_directory_offset = read_u32(bytes, eocd + 16)? as usize;
        if central_directory_offset + central_directory_size > bytes.len() {
            return Err(LoError::Parse(
                "zip central directory is out of bounds".to_string(),
            ));
        }

        let mut entries = BTreeMap::new();
        let mut offset = central_directory_offset;
        for _ in 0..total_entries {
            if read_u32(bytes, offset)? != 0x0201_4b50 {
                return Err(LoError::Parse(format!(
                    "bad central directory signature at {offset}"
                )));
            }
            let method = read_u16(bytes, offset + 10)?;
            let compressed_size = read_u32(bytes, offset + 20)?;
            let uncompressed_size = read_u32(bytes, offset + 24)?;
            let file_name_length = read_u16(bytes, offset + 28)? as usize;
            let extra_length = read_u16(bytes, offset + 30)? as usize;
            let comment_length = read_u16(bytes, offset + 32)? as usize;
            let local_header_offset = read_u32(bytes, offset + 42)?;
            let name_start = offset + 46;
            let name_end = name_start + file_name_length;
            if name_end > bytes.len() {
                return Err(LoError::Parse(
                    "zip entry name is out of bounds".to_string(),
                ));
            }
            let name = String::from_utf8(bytes[name_start..name_end].to_vec())
                .map_err(|err| LoError::Parse(format!("zip entry name is not utf-8: {err}")))?;
            let normalized = normalize_zip_path(&name);
            entries.insert(
                normalized.clone(),
                ZipEntryMeta {
                    name: normalized,
                    method,
                    compressed_size,
                    uncompressed_size,
                    local_header_offset,
                },
            );
            offset = name_end + extra_length + comment_length;
        }

        Ok(Self {
            bytes: bytes.to_vec(),
            entries,
        })
    }

    pub fn entries(&self) -> Vec<&str> {
        self.entries.keys().map(String::as_str).collect()
    }

    pub fn contains(&self, path: &str) -> bool {
        self.entries.contains_key(&normalize_zip_path(path))
    }

    pub fn read(&self, path: &str) -> Result<Vec<u8>> {
        let key = normalize_zip_path(path);
        let entry = self
            .entries
            .get(&key)
            .ok_or_else(|| LoError::InvalidInput(format!("zip entry not found: {path}")))?;
        let local_offset = entry.local_header_offset as usize;
        if read_u32(&self.bytes, local_offset)? != 0x0403_4b50 {
            return Err(LoError::Parse(format!(
                "bad local file header for {}",
                entry.name
            )));
        }
        let flags = read_u16(&self.bytes, local_offset + 6)?;
        let method = read_u16(&self.bytes, local_offset + 8)?;
        let file_name_length = read_u16(&self.bytes, local_offset + 26)? as usize;
        let extra_length = read_u16(&self.bytes, local_offset + 28)? as usize;
        let data_start = local_offset + 30 + file_name_length + extra_length;
        let data_end = data_start + entry.compressed_size as usize;
        if data_end > self.bytes.len() {
            return Err(LoError::Parse(format!(
                "zip data out of bounds for {}",
                entry.name
            )));
        }
        let compressed = &self.bytes[data_start..data_end];
        let out = match method {
            0 => compressed.to_vec(),
            8 => lo_core::deflate::inflate_raw_deflate(compressed, entry.uncompressed_size as usize)?,
            other => {
                return Err(LoError::Unsupported(format!(
                    "zip compression method {other} for {}",
                    entry.name
                )))
            }
        };
        if flags & 0x0008 == 0 && out.len() != entry.uncompressed_size as usize {
            return Err(LoError::Parse(format!(
                "zip size mismatch for {}: expected {}, got {}",
                entry.name,
                entry.uncompressed_size,
                out.len()
            )));
        }
        Ok(out)
    }

    pub fn read_string(&self, path: &str) -> Result<String> {
        let data = self.read(path)?;
        String::from_utf8(data)
            .map_err(|err| LoError::Parse(format!("zip entry is not utf-8: {err}")))
    }
}

pub fn normalize_zip_path(path: &str) -> String {
    let normalized = path.replace('\\', "/");
    let mut parts: Vec<&str> = Vec::new();
    for part in normalized.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                parts.pop();
            }
            other => parts.push(other),
        }
    }
    parts.join("/")
}

pub fn resolve_part_target(base_part: &str, target: &str) -> String {
    if target.starts_with('/') {
        return normalize_zip_path(target.trim_start_matches('/'));
    }
    let base_dir = base_part.rsplit_once('/').map(|(dir, _)| dir).unwrap_or("");
    if base_dir.is_empty() {
        normalize_zip_path(target)
    } else {
        normalize_zip_path(&format!("{base_dir}/{target}"))
    }
}

pub fn rels_path_for(part: &str) -> String {
    let normalized = normalize_zip_path(part);
    if let Some((dir, file)) = normalized.rsplit_once('/') {
        format!("{dir}/_rels/{file}.rels")
    } else {
        format!("_rels/{normalized}.rels")
    }
}

fn find_eocd(bytes: &[u8]) -> Option<usize> {
    let start = bytes.len().saturating_sub(66_000);
    let sig = 0x0605_4b50u32.to_le_bytes();
    (start..bytes.len().saturating_sub(3))
        .rev()
        .find(|&idx| bytes[idx..].starts_with(&sig))
}

fn read_u16(bytes: &[u8], offset: usize) -> Result<u16> {
    let slice = bytes
        .get(offset..offset + 2)
        .ok_or_else(|| LoError::Parse(format!("zip read_u16 out of bounds at {offset}")))?;
    Ok(u16::from_le_bytes([slice[0], slice[1]]))
}

fn read_u32(bytes: &[u8], offset: usize) -> Result<u32> {
    let slice = bytes
        .get(offset..offset + 4)
        .ok_or_else(|| LoError::Parse(format!("zip read_u32 out of bounds at {offset}")))?;
    Ok(u32::from_le_bytes([slice[0], slice[1], slice[2], slice[3]]))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn normalize_path_collapses_segments() {
        assert_eq!(
            normalize_zip_path("word/../word/document.xml"),
            "word/document.xml"
        );
    }

    #[test]
    fn rels_path_for_root_part() {
        assert_eq!(
            rels_path_for("word/document.xml"),
            "word/_rels/document.xml.rels"
        );
        assert_eq!(
            rels_path_for("[Content_Types].xml"),
            "_rels/[Content_Types].xml.rels"
        );
    }
}
