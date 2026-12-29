use crate::{C, GOLD, drive::download_size, label, rect};
use eframe::egui::Ui;
use std::{
    collections::VecDeque,
    time::{Duration, Instant},
};

pub struct Download {
    pub total: u64,
    pub bytes: u64,
    pub files: Option<(usize, usize)>,
    pub at: Instant,
}

#[derive(Default)]
pub struct Meter {
    samples: VecDeque<(Instant, u64)>,
    latest: Option<Download>,
}
impl Meter {
    pub fn push(&mut self, sample: Download) {
        if self
            .latest
            .as_ref()
            .is_some_and(|last| last.total != sample.total || sample.bytes < last.bytes)
        {
            self.samples.clear();
        }
        self.samples.push_back((sample.at, sample.bytes));
        while self.samples.len() > 2
            && sample.at.duration_since(self.samples[1].0) >= Duration::from_secs(5)
        {
            self.samples.pop_front();
        }
        self.latest = Some(sample);
    }

    fn stats(&self, now: Instant) -> (f64, Option<u64>) {
        let Some(&(start, first)) = self.samples.front() else {
            return (0., None);
        };
        let last = self.latest.as_ref().unwrap();
        let stalled = self
            .samples
            .iter()
            .rev()
            .take_while(|(_, b)| *b == last.bytes)
            .last()
            .unwrap()
            .0;
        let elapsed = last.at.duration_since(start).as_secs_f64();
        let rate = if elapsed < 0.25 || now.duration_since(stalled) >= Duration::from_secs(5) {
            0.
        } else {
            (last.bytes - first) as f64 / elapsed
        };
        let left = last.total.saturating_sub(last.bytes);
        let eta = if left == 0 {
            Some(0)
        } else if rate > 0. {
            Some((left as f64 / rate).ceil() as u64)
        } else {
            None
        };
        (rate, eta)
    }

    pub fn draw(&self, ui: &Ui, status: &str) {
        let Some(d) = &self.latest else {
            label(ui, 650., 350., status, 16., C::WHITE);
            return;
        };
        let fraction = (d.bytes as f64 / d.total.max(1) as f64).min(1.) as f32;
        let source = d
            .files
            .map(|(done, total)| format!("Server · {done}/{total} files"))
            .unwrap_or_else(|| "Google Drive".into());
        label(
            ui,
            650.,
            332.,
            &format!("{source}  ·  {:.1}%", fraction * 100.),
            14.,
            GOLD,
        );
        label(
            ui,
            650.,
            350.,
            &format!("{} of {}", download_size(d.bytes), download_size(d.total)),
            15.,
            C::WHITE,
        );
        ui.painter()
            .rect_filled(rect(497., 361., 306., 4.), 2., C::from_rgb(84, 61, 35));
        if fraction > 0. {
            ui.painter()
                .rect_filled(rect(497., 361., 306. * fraction, 4.), 2., GOLD);
        }
        let (rate, eta) = self.stats(Instant::now());
        let time = match eta {
            None => "Estimating…".to_owned(),
            Some(t) if t >= 3600 => format!("{}h {:02}m left", t / 3600, t / 60 % 60),
            Some(t) if t >= 60 => format!("{}m {:02}s left", t / 60, t % 60),
            Some(t) => format!("{t}s left"),
        };
        label(
            ui,
            650.,
            376.,
            &format!("{}/s  ·  {time}", download_size(rate.round() as u64)),
            14.,
            C::WHITE,
        );
    }
}

#[test]
fn download_estimates() {
    let mut meter = Meter::default();
    let start = Instant::now();
    let at = |s| start + Duration::from_secs(s);
    for files in [None, Some((1, 5))] {
        let sample = |s, bytes| Download {
            at: at(s),
            bytes,
            total: 10_000_000,
            files,
        };
        meter.push(sample(0, 0));
        assert_eq!(meter.stats(at(0)), (0., None));
        meter.push(sample(2, 4_000_000));
        assert_eq!(meter.stats(at(2)), (2_000_000., Some(3)));
        assert_eq!(meter.stats(at(7)), (0., None));
        meter.push(sample(8, 10_000_000));
        assert_eq!(meter.stats(at(8)).1, Some(0));
    }
}
