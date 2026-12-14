#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use calamine::{open_workbook_auto, open_workbook_from_rs, Data, Reader, Xlsx};
use rust_xlsxwriter::Workbook;
use serde::{Deserialize, Serialize};
use std::collections::HashMap;
use std::io::Cursor;

// Menanamkan isi file datasiswa.xlsx langsung ke dalam binary aplikasi Rust
const EMBEDDED_DATASISWA: &[u8] = include_bytes!("../../datasiswa.xlsx");

#[derive(Serialize, Deserialize, Debug, Clone)]
pub struct StudentData {
    pub nama_siswa: String,
    pub nisn: String,
    pub nis: String,
    pub tempat_lahir: String,
    pub tanggal_lahir: String,
    pub jenis_kelamin: String,
    pub agama: String,
    pub pendidikan_sebelumnya: String,
    pub alamat_siswa: String,
    pub nama_ayah: String,
    pub nama_ibu: String,
    pub pekerjaan_ayah: String,
    pub pekerjaan_ibu: String,
    pub ortu_jalan: String,
    pub ortu_kelurahan: String,
    pub ortu_kecamatan: String,
    pub ortu_kota: String,
    pub ortu_provinsi: String,
    pub wali_nama: String,
    pub wali_pekerjaan: String,
    pub wali_alamat: String,
    pub titimangsa: String,
    pub kepala_sekolah: String,
    pub nip_kepala_sekolah: String,
    pub nama_sekolah: String,
    pub npsn: String,
    pub nss: String,
    pub alamat_sekolah: String,
    pub kode_pos: String,
    pub telp_sekolah: String,
    pub kelurahan_sekolah: String,
    pub kecamatan_sekolah: String,
    pub kota_sekolah: String,
    pub provinsi_sekolah: String,
    pub website_sekolah: String,
    pub email_sekolah: String,
}

fn cell_to_string(cell: Option<&Data>) -> String {
    match cell {
        Some(Data::String(s)) => s.trim().to_string(),
        Some(Data::Int(i)) => i.to_string(),
        Some(Data::Float(f)) => {
            if f.fract() == 0.0 {
                format!("{:.0}", f)
            } else {
                f.to_string()
            }
        }
        Some(Data::Bool(b)) => b.to_string(),
        _ => String::new(),
    }
}

fn format_indo_date(raw: &str) -> String {
    let parts: Vec<&str> = raw.split('-').collect();
    if parts.len() == 3 && parts[0].len() == 4 {
        let month = match parts[1] {
            "01" => "Januari",
            "02" => "Februari",
            "03" => "Maret",
            "04" => "April",
            "05" => "Mei",
            "06" => "Juni",
            "07" => "Juli",
            "08" => "Agustus",
            "09" => "September",
            "10" => "Oktober",
            "11" => "November",
            "12" => "Desember",
            _ => return raw.to_string(),
        };
        return format!("{} {} {}", parts[2], month, parts[0]);
    }
    raw.to_string()
}

fn format_jk(raw: &str) -> String {
    match raw.trim().to_uppercase().as_str() {
        "L" => "Laki-Laki".to_string(),
        "P" => "Perempuan".to_string(),
        _ => raw.to_string(),
    }
}

fn parse_range_to_students(range: calamine::Range<Data>) -> Result<Vec<StudentData>, String> {
    let all_rows: Vec<&[Data]> = range.rows().collect();
    if all_rows.is_empty() {
        return Err("File Excel kosong".into());
    }

    let mut header_idx = None;
    for (i, row) in all_rows.iter().enumerate().take(15) {
        let row_strs: Vec<String> = row
            .iter()
            .map(|c| cell_to_string(Some(c)).to_lowercase())
            .collect();
        if row_strs.contains(&"nama_siswa".to_string())
            || (row_strs.contains(&"nama".to_string()) && row_strs.contains(&"nisn".to_string()))
        {
            header_idx = Some(i);
            break;
        }
    }

    let h_idx = header_idx.ok_or("Header kolom (Nama / NISN) tidak ditemukan.")?;
    let is_dapodik = all_rows[h_idx]
        .iter()
        .any(|c| cell_to_string(Some(c)).eq_ignore_ascii_case("NIPD"));

    let mut school_name = "SD NEGERI SENDANGMULYO 04".to_string();
    if is_dapodik && all_rows.len() > 1 {
        let s_candidate = cell_to_string(all_rows[1].first());
        if !s_candidate.is_empty() {
            school_name = s_candidate;
        }
    }

    let mut result = Vec::new();

    if is_dapodik {
        let top_row = all_rows[h_idx];
        let sub_row = if h_idx + 1 < all_rows.len() {
            all_rows[h_idx + 1]
        } else {
            &[]
        };

        let mut section = "siswa";
        let mut col_map: HashMap<String, usize> = HashMap::new();
        let max_cols = top_row.len().max(sub_row.len());

        for c in 0..max_cols {
            let top_val = cell_to_string(top_row.get(c)).to_lowercase();
            let sub_val = cell_to_string(sub_row.get(c)).to_lowercase();

            if top_val == "data ayah" {
                section = "ayah";
            } else if top_val == "data ibu" {
                section = "ibu";
            } else if top_val == "data wali" {
                section = "wali";
            } else if !top_val.is_empty()
                && top_val != "data ayah"
                && top_val != "data ibu"
                && top_val != "data wali"
            {
                section = "siswa";
            }

            let label = if !sub_val.is_empty() {
                sub_val
            } else {
                top_val
            };
            if !label.is_empty() {
                let key = format!("{}_{}", section, label);
                col_map.entry(key).or_insert(c);
            }
        }

        let get_d = |row: &[Data], key: &str| -> String {
            col_map
                .get(key)
                .map(|&idx| cell_to_string(row.get(idx)))
                .unwrap_or_default()
        };

        for row in all_rows.iter().skip(h_idx + 2) {
            let nama = get_d(row, "siswa_nama");
            if nama.is_empty() {
                continue;
            }

            let jalan = get_d(row, "siswa_alamat");
            let rt = get_d(row, "siswa_rt");
            let rw = get_d(row, "siswa_rw");
            let dusun = get_d(row, "siswa_dusun");
            let kel = get_d(row, "siswa_kelurahan");
            let kec_raw = get_d(row, "siswa_kecamatan");
            let kec = kec_raw
                .strip_prefix("Kec. ")
                .or_else(|| kec_raw.strip_prefix("Kec."))
                .unwrap_or(&kec_raw)
                .trim()
                .to_string();

            let mut alamat_parts = Vec::new();
            if !jalan.is_empty() {
                alamat_parts.push(jalan.clone());
            }
            if !rt.is_empty() && rt != "0" {
                alamat_parts.push(format!("RT {}", rt));
            }
            if !rw.is_empty() && rw != "0" {
                alamat_parts.push(format!("RW {}", rw));
            }
            if !dusun.is_empty() {
                alamat_parts.push(dusun);
            }
            if !kel.is_empty() {
                alamat_parts.push(kel.clone());
            }
            if !kec.is_empty() {
                alamat_parts.push(kec.clone());
            }

            let ortu_jalan = if !jalan.is_empty() && !kel.is_empty() {
                format!("{}, {}", jalan, kel)
            } else {
                jalan
            };

            let wali_nama = get_d(row, "wali_nama");
            let wali_kerja = if wali_nama.is_empty() {
                String::new()
            } else {
                get_d(row, "wali_pekerjaan")
            };

            result.push(StudentData {
                nama_siswa: nama,
                nisn: get_d(row, "siswa_nisn"),
                nis: get_d(row, "siswa_nipd"),
                tempat_lahir: get_d(row, "siswa_tempat lahir"),
                tanggal_lahir: format_indo_date(&get_d(row, "siswa_tanggal lahir")),
                jenis_kelamin: format_jk(&get_d(row, "siswa_jk")),
                agama: get_d(row, "siswa_agama"),
                pendidikan_sebelumnya: get_d(row, "siswa_sekolah asal"),
                alamat_siswa: alamat_parts.join(", "),
                nama_ayah: get_d(row, "ayah_nama"),
                nama_ibu: get_d(row, "ibu_nama"),
                pekerjaan_ayah: get_d(row, "ayah_pekerjaan"),
                pekerjaan_ibu: get_d(row, "ibu_pekerjaan"),
                ortu_jalan,
                ortu_kelurahan: kel,
                ortu_kecamatan: kec,
                ortu_kota: "Semarang".to_string(),
                ortu_provinsi: "Prov. Jawa Tengah".to_string(),
                wali_nama,
                wali_pekerjaan: wali_kerja,
                wali_alamat: String::new(),
                titimangsa: "Semarang, 14 Juli 2026".to_string(),
                kepala_sekolah: "Rosamaji, S.Pd. , M.Pd.".to_string(),
                nip_kepala_sekolah: "196706112008011011".to_string(),
                nama_sekolah: school_name.clone(),
                npsn: "20337856".to_string(),
                nss: "101036311037".to_string(),
                alamat_sekolah: "Jl Klipang Raya".to_string(),
                kode_pos: "50272".to_string(),
                telp_sekolah: "02476739708".to_string(),
                kelurahan_sekolah: "Sendangmulyo".to_string(),
                kecamatan_sekolah: "Tembalang".to_string(),
                kota_sekolah: "Semarang".to_string(),
                provinsi_sekolah: "Jawa Tengah".to_string(),
                website_sekolah: "http://www.sdnsendangmulyo4.sch.id".to_string(),
                email_sekolah: "sdnsendangmulyo04@gmail.com".to_string(),
            });
        }
    } else {
        let mut headers: HashMap<String, usize> = HashMap::new();
        for (idx, cell) in all_rows[h_idx].iter().enumerate() {
            let key = cell_to_string(Some(cell))
                .to_lowercase()
                .replace(' ', "_");
            headers.insert(key, idx);
        }

        let get_val = |row: &[Data], key: &str| -> String {
            headers
                .get(key)
                .map(|&idx| cell_to_string(row.get(idx)))
                .unwrap_or_default()
        };

        for row in all_rows.iter().skip(h_idx + 1) {
            let nama = get_val(row, "nama_siswa");
            if nama.is_empty() {
                continue;
            }
            result.push(StudentData {
                nama_siswa: nama,
                nisn: get_val(row, "nisn"),
                nis: get_val(row, "nis"),
                tempat_lahir: get_val(row, "tempat_lahir"),
                tanggal_lahir: get_val(row, "tanggal_lahir"),
                jenis_kelamin: get_val(row, "jenis_kelamin"),
                agama: get_val(row, "agama"),
                pendidikan_sebelumnya: get_val(row, "pendidikan_sebelumnya"),
                alamat_siswa: get_val(row, "alamat_siswa"),
                nama_ayah: get_val(row, "nama_ayah"),
                nama_ibu: get_val(row, "nama_ibu"),
                pekerjaan_ayah: get_val(row, "pekerjaan_ayah"),
                pekerjaan_ibu: get_val(row, "pekerjaan_ibu"),
                ortu_jalan: get_val(row, "ortu_jalan"),
                ortu_kelurahan: get_val(row, "ortu_kelurahan"),
                ortu_kecamatan: get_val(row, "ortu_kecamatan"),
                ortu_kota: get_val(row, "ortu_kota"),
                ortu_provinsi: get_val(row, "ortu_provinsi"),
                wali_nama: get_val(row, "wali_nama"),
                wali_pekerjaan: get_val(row, "wali_pekerjaan"),
                wali_alamat: get_val(row, "wali_alamat"),
                titimangsa: get_val(row, "titimangsa"),
                kepala_sekolah: get_val(row, "kepala_sekolah"),
                nip_kepala_sekolah: get_val(row, "nip_kepala_sekolah"),
                nama_sekolah: get_val(row, "nama_sekolah"),
                npsn: get_val(row, "npsn"),
                nss: get_val(row, "nss"),
                alamat_sekolah: get_val(row, "alamat_sekolah"),
                kode_pos: get_val(row, "kode_pos"),
                telp_sekolah: get_val(row, "telp_sekolah"),
                kelurahan_sekolah: get_val(row, "kelurahan_sekolah"),
                kecamatan_sekolah: get_val(row, "kecamatan_sekolah"),
                kota_sekolah: get_val(row, "kota_sekolah"),
                provinsi_sekolah: get_val(row, "provinsi_sekolah"),
                website_sekolah: get_val(row, "website_sekolah"),
                email_sekolah: get_val(row, "email_sekolah"),
            });
        }
    }

    if result.is_empty() {
        return Err("Tidak ada baris data siswa yang valid ditemukan.".into());
    }
    Ok(result)
}

#[tauri::command]
fn read_excel_students(path: String) -> Result<Vec<StudentData>, String> {
    let mut workbook =
        open_workbook_auto(&path).map_err(|e| format!("Gagal membuka Excel: {}", e))?;
    let sheet_names = workbook.sheet_names().to_owned();
    let first_sheet = sheet_names
        .first()
        .ok_or("File Excel tidak memiliki sheet")?;
    let range = workbook
        .worksheet_range(first_sheet)
        .map_err(|e| format!("Gagal membaca sheet: {}", e))?;
    parse_range_to_students(range)
}

// Membaca langsung dari data Excel yang sudah tertanam permanen di dalam aplikasi
#[tauri::command]
fn load_local_datasiswa() -> Result<Vec<StudentData>, String> {
    let cursor = Cursor::new(EMBEDDED_DATASISWA);
    let mut workbook: Xlsx<_> = open_workbook_from_rs(cursor)
        .map_err(|e| format!("Gagal membaca embedded datasiswa.xlsx: {}", e))?;
    let sheet_names = workbook.sheet_names().to_owned();
    let first_sheet = sheet_names
        .first()
        .ok_or("Embedded Excel tidak memiliki sheet")?;
    let range = workbook
        .worksheet_range(first_sheet)
        .map_err(|e| format!("Gagal membaca sheet embedded: {}", e))?;
    parse_range_to_students(range)
}

#[tauri::command]
fn export_excel_template(save_path: String, sample: StudentData) -> Result<String, String> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();

    let fields = [
        ("nama_siswa", &sample.nama_siswa),
        ("nisn", &sample.nisn),
        ("nis", &sample.nis),
        ("tempat_lahir", &sample.tempat_lahir),
        ("tanggal_lahir", &sample.tanggal_lahir),
        ("jenis_kelamin", &sample.jenis_kelamin),
        ("agama", &sample.agama),
        ("pendidikan_sebelumnya", &sample.pendidikan_sebelumnya),
        ("alamat_siswa", &sample.alamat_siswa),
        ("nama_ayah", &sample.nama_ayah),
        ("nama_ibu", &sample.nama_ibu),
        ("pekerjaan_ayah", &sample.pekerjaan_ayah),
        ("pekerjaan_ibu", &sample.pekerjaan_ibu),
        ("ortu_jalan", &sample.ortu_jalan),
        ("ortu_kelurahan", &sample.ortu_kelurahan),
        ("ortu_kecamatan", &sample.ortu_kecamatan),
        ("ortu_kota", &sample.ortu_kota),
        ("ortu_provinsi", &sample.ortu_provinsi),
        ("wali_nama", &sample.wali_nama),
        ("wali_pekerjaan", &sample.wali_pekerjaan),
        ("wali_alamat", &sample.wali_alamat),
        ("titimangsa", &sample.titimangsa),
        ("kepala_sekolah", &sample.kepala_sekolah),
        ("nip_kepala_sekolah", &sample.nip_kepala_sekolah),
        ("nama_sekolah", &sample.nama_sekolah),
        ("npsn", &sample.npsn),
        ("nss", &sample.nss),
        ("alamat_sekolah", &sample.alamat_sekolah),
        ("kode_pos", &sample.kode_pos),
        ("telp_sekolah", &sample.telp_sekolah),
        ("kelurahan_sekolah", &sample.kelurahan_sekolah),
        ("kecamatan_sekolah", &sample.kecamatan_sekolah),
        ("kota_sekolah", &sample.kota_sekolah),
        ("provinsi_sekolah", &sample.provinsi_sekolah),
        ("website_sekolah", &sample.website_sekolah),
        ("email_sekolah", &sample.email_sekolah),
    ];

    for (col, (header, val)) in fields.iter().enumerate() {
        worksheet
            .write_string(0, col as u16, *header)
            .map_err(|e| e.to_string())?;
        worksheet
            .write_string(1, col as u16, *val)
            .map_err(|e| e.to_string())?;
    }

    workbook
        .save(&save_path)
        .map_err(|e| format!("Gagal menyimpan template: {}", e))?;
    Ok("Template berhasil disimpan!".into())
}

#[tauri::command]
fn verify_login(username: String, password: String) -> bool {
    username.trim() == "senpatasik" && password == "Lovesenpat88@"
}

fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![
            read_excel_students,
            load_local_datasiswa,
            export_excel_template,
            verify_login
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
