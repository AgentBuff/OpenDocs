//! Same-process before/after benchmark of logical print projection; no editor/network claim.
//! cargo bench -p oo-document --bench print_projection
//! OO_PRINT_BENCH_SAMPLES controls measured pairs per fixture (default 15).
//! OO_PRINT_BENCH_SINGLE_SECTION=1 restricts a noise check to the single-section controls.
#[path = "support/legacy_print_projection.rs"]
mod legacy;

use std::hint::black_box;
use std::time::Instant;

use oo_document::print_projection::{document_print_projection, DocumentPrintProjection};
use oo_schema::{
    BlockData, BlockPresentation, DocumentBlock, DocumentBlockKind, DocumentModel, DocumentSection,
    RichText,
};

type Projection = fn(&DocumentModel, u64) -> DocumentPrintProjection;

fn model(blocks: usize, sections: usize, tail_boundaries: bool) -> DocumentModel {
    let mut model = DocumentModel::default();
    for index in 0..blocks {
        let id = format!("block-{index:08}");
        model.root.push(id.clone());
        model.blocks.push(DocumentBlock {
            id,
            kind: DocumentBlockKind::Paragraph,
            presentation: BlockPresentation::default(),
            content: Some(RichText {
                text: "Canonical editable paragraph 中文.".into(),
                runs: Vec::new(),
            }),
            children: Vec::new(),
            data: BlockData::None,
        });
    }
    model.page_semantics.sections = (0..sections)
        .map(|index| {
            let start = if tail_boundaries && index > 0 {
                blocks - sections + index
            } else {
                index * blocks / sections
            };
            DocumentSection {
                break_type: None,
                columns: None,
                id: format!("section-{index}"),
                start_block_id: model.root[start].clone(),
                page_setup: None,
                header: None,
                footer: None,
                page_numbering: None,
            }
        })
        .collect();
    model.validate().expect("valid benchmark model");
    model
}

fn elapsed_us(project: Projection, model: &DocumentModel, serialize: bool) -> f64 {
    let started = Instant::now();
    let projection = project(black_box(model), black_box(41));
    black_box(&projection);
    if serialize {
        let bytes = serde_json::to_vec(&projection).expect("projection JSON");
        black_box(&bytes);
        drop(bytes);
    }
    drop(projection);
    started.elapsed().as_secs_f64() * 1_000_000.0
}

fn percentile(samples: &[f64], quantile: f64) -> f64 {
    let mut ordered = samples.to_vec();
    ordered.sort_by(f64::total_cmp);
    ordered[((ordered.len() - 1) as f64 * quantile).round() as usize]
}

fn measure(model: &DocumentModel, samples: usize, serialize: bool) -> serde_json::Value {
    let baseline = legacy::legacy_document_print_projection as Projection;
    let optimized = document_print_projection as Projection;
    for _ in 0..3 {
        black_box(elapsed_us(baseline, model, serialize));
        black_box(elapsed_us(optimized, model, serialize));
    }
    let mut before = Vec::with_capacity(samples);
    let mut after = Vec::with_capacity(samples);
    // Alternation avoids systematically assigning the warmer cache to the second implementation.
    for sample in 0..samples {
        if sample % 2 == 0 {
            before.push(elapsed_us(baseline, model, serialize));
            after.push(elapsed_us(optimized, model, serialize));
        } else {
            after.push(elapsed_us(optimized, model, serialize));
            before.push(elapsed_us(baseline, model, serialize));
        }
    }
    let before_p50 = percentile(&before, 0.5);
    let after_p50 = percentile(&after, 0.5);
    serde_json::json!({
        "phase": if serialize { "projectionAndJson" } else { "projection" },
        "samples": samples, "warmupPairs": 3,
        "beforeP50Us": before_p50, "beforeP95Us": percentile(&before, 0.95),
        "afterP50Us": after_p50, "afterP95Us": percentile(&after, 0.95),
        "p50Speedup": before_p50 / after_p50,
    })
}

fn main() {
    let samples = std::env::var("OO_PRINT_BENCH_SAMPLES")
        .ok()
        .and_then(|value| value.parse::<usize>().ok())
        .unwrap_or(15);
    let single_section_only = std::env::var("OO_PRINT_BENCH_SINGLE_SECTION").as_deref() == Ok("1");
    assert!(samples >= 3, "at least three samples are required");
    println!(
        "{}",
        serde_json::json!({
            "benchmark": "documentPrintProjection", "unit": "microseconds",
            "profile": "bench (inherits workspace release)", "target": std::env::consts::ARCH,
            "os": std::env::consts::OS, "samples": samples,
        "singleSectionOnly": single_section_only,
            "baseline": "frozen pre-optimization repeated root search",
            "candidate": "production forward-only section boundaries",
        })
    );
    for (blocks, sections, tail) in [
        (1_000, 0, false),
        (1_000, 1, false),
        (1_000, 10, false),
        (1_000, 100, false),
        (1_000, 1_000, false),
        (10_000, 1, false),
        (10_000, 10, false),
        (10_000, 100, false),
        (10_000, 1_000, false),
        (10_000, 1_000, true),
        (100_000, 1, false),
        (100_000, 10, false),
        (100_000, 100, false),
        (100_000, 1_000, false),
    ] {
        if single_section_only && sections != 1 {
            continue;
        }
        let model = model(blocks, sections, tail);
        let expected = legacy::legacy_document_print_projection(&model, 41);
        let actual = document_print_projection(&model, 41);
        assert_eq!(
            actual, expected,
            "projection semantics must match before timing"
        );
        let bytes = serde_json::to_vec(&actual).unwrap().len();
        drop((actual, expected));
        let mut pure = measure(&model, samples, false);
        let mut with_json = measure(&model, samples, true);
        for row in [&mut pure, &mut with_json] {
            row["blocks"] = blocks.into();
            row["sections"] = sections.into();
            row["boundaryDistribution"] = (if tail { "tail" } else { "uniform" }).into();
            row["outputJsonBytes"] = bytes.into();
            println!("{row}");
        }
    }
}
