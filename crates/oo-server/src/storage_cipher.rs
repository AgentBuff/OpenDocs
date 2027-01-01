//! Server-side storage. Pin two independent 256-bit keys for the lifetime of the process.
use aws_lc_rs::aead::{Aad, Nonce, RandomizedNonceKey, AES_256_GCM, NONCE_LEN};
use std::{io, sync::OnceLock};

fn keys() -> io::Result<Option<&'static [u8; 64]>> {
    static KEYS: OnceLock<io::Result<Option<[u8; 64]>>> = OnceLock::new();
    let result = KEYS.get_or_init(|| {
        let Some(path) = std::env::var_os("OO_STORAGE_KEY_FILE") else {
            return Ok(None);
        };
        if !cfg!(feature = "encrypted-storage") {
            return Err(io::Error::other(
                "请使用 encrypted-storage 构建打开加密存储",
            ));
        }
        let pair: [u8; 64] = std::fs::read(path)?
            .try_into()
            .map_err(|_| io::Error::other("存储密钥文件应为 64 字节随机二进制数据"))?;
        if pair[..32] == pair[32..] || pair[..32] == [0; 32] || pair[32..] == [0; 32] {
            return Err(io::Error::other("存储密钥需包含两个独立的随机密钥"));
        }
        Ok(Some(pair))
    });
    result
        .as_ref()
        .map(Option::as_ref)
        .map_err(|e| io::Error::new(e.kind(), e.to_string()))
}

pub(crate) fn enabled() -> bool {
    matches!(keys(), Ok(Some(_)))
}

pub(crate) fn database_key() -> io::Result<Option<String>> {
    // Only hex digits enter SQLCipher's raw-key PRAGMA. Never log this statement.
    Ok(keys()?.map(|pair| format!("\"x'{}'\"", hex::encode(&pair[..32]))))
}

pub(crate) struct BlobCipher(RandomizedNonceKey);
const MAGIC: &[u8] = b"OO-BLOB-1";

fn invalid() -> io::Error {
    io::Error::new(
        io::ErrorKind::InvalidData,
        "加密对象认证失败，请检查密钥及数据完整性",
    )
}

impl BlobCipher {
    pub(crate) fn configured() -> io::Result<Option<Self>> {
        keys()?.map(|pair| Self::new(&pair[32..])).transpose()
    }
    fn new(key: &[u8]) -> io::Result<Self> {
        RandomizedNonceKey::new(&AES_256_GCM, key)
            .map(Self)
            .map_err(|_| invalid())
    }
    pub(crate) fn seal(&self, key: &str, bytes: &[u8]) -> io::Result<Vec<u8>> {
        // The tag, nonce and format marker follow the ciphertext. Reserve
        // their space before copying a potentially multi-megabyte snapshot.
        let mut out =
            Vec::with_capacity(bytes.len() + AES_256_GCM.tag_len() + NONCE_LEN + MAGIC.len());
        out.extend_from_slice(bytes);
        let nonce = self
            .0
            .seal_in_place_append_tag(Aad::from(key.as_bytes()), &mut out)
            .map_err(|_| invalid())?;
        out.extend_from_slice(nonce.as_ref());
        out.extend_from_slice(MAGIC);
        Ok(out)
    }
    pub(crate) fn open(&self, key: &str, mut bytes: Vec<u8>) -> io::Result<Vec<u8>> {
        let body = bytes.strip_suffix(MAGIC).ok_or_else(invalid)?;
        let offset = body.len().checked_sub(NONCE_LEN).ok_or_else(invalid)?;
        let nonce = Nonce::try_assume_unique_for_key(&body[offset..]).map_err(|_| invalid())?;
        let plain = self
            .0
            .open_in_place(nonce, Aad::from(key.as_bytes()), &mut bytes[..offset])
            .map_err(|_| invalid())?;
        let size = plain.len();
        bytes.truncate(size);
        Ok(bytes)
    }
}
#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn blobs_authenticate_path_key_and_contents() {
        let cipher = BlobCipher::new(&[1; 32]).unwrap();
        let bytes = cipher.seal("a", b"private answer").unwrap();
        assert_ne!(bytes, cipher.seal("a", b"private answer").unwrap());
        assert_eq!(cipher.open("a", bytes.clone()).unwrap(), b"private answer");
        assert!(cipher.open("b", bytes.clone()).is_err());
        assert!(BlobCipher::new(&[2; 32])
            .unwrap()
            .open("a", bytes.clone())
            .is_err());
        assert!(cipher.open("a", b"private answer".to_vec()).is_err());
        let mut corrupt = bytes;
        corrupt[0] ^= 1;
        assert!(cipher.open("a", corrupt).is_err());
    }
}
