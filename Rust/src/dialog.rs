use super::{BROWN, GOLD, RED};
use eframe::egui::{self, Color32 as C, *};

pub enum Question {
    Drive(crate::drive::Package),
    Server,
    Recommend(crate::drive::Package, u64, bool),
    Trust(String, std::sync::mpsc::Sender<bool>),
}

// None means the dialog is still open. Dismissal never grants consent.
pub fn show(
    ctx: &Context,
    art: TextureId,
    title: &str,
    message: &str,
    actions: Option<(&str, Option<&str>)>,
) -> Option<bool> {
    choose(ctx, art, title, message, actions).map(|choice| matches!(choice, Choice::Primary))
}

pub enum Choice {
    Primary,
    Secondary,
    Dismiss,
}

pub fn choose(
    ctx: &Context,
    art: TextureId,
    title: &str,
    message: &str,
    actions: Option<(&str, Option<&str>)>,
) -> Option<Choice> {
    let frame = Frame::new()
        .fill(C::from_rgb(38, 33, 28))
        .inner_margin(18)
        .corner_radius(5)
        .stroke(Stroke::new(2_f32, GOLD));
    let modal = egui::Modal::new(Id::new(("launcher-dialog", title)))
        .frame(frame)
        .backdrop_color(C::from_black_alpha(170))
        .show(ctx, |ui| {
            ui.set_width(430.);
            let (header, _) = ui.allocate_exact_size(vec2(430., 46.), Sense::hover());
            let paint = ui.painter();
            paint.image(
                art,
                header,
                Rect::from_min_max(
                    pos2(468. / 876., 469. / 579.),
                    pos2(832. / 876., 486. / 579.),
                ),
                C::WHITE,
            );
            paint.rect_stroke(header, 2., Stroke::new(1_f32, GOLD), StrokeKind::Inside);
            for x in [header.left() + 15., header.right() - 15.] {
                let c = pos2(x, header.center().y);
                paint.add(Shape::convex_polygon(
                    vec![
                        c + vec2(0., -6.),
                        c + vec2(4., 0.),
                        c + vec2(0., 6.),
                        c - vec2(4., 0.),
                    ],
                    GOLD,
                    Stroke::NONE,
                ));
            }
            paint.text(
                header.center(),
                Align2::CENTER_CENTER,
                title,
                FontId::proportional(20.),
                GOLD,
            );
            ui.add_space(4.);
            ScrollArea::vertical().max_height(275.).show(ui, |ui| {
                ui.set_max_width(ui.available_width());
                ui.add(
                    Label::new(
                        RichText::new(message)
                            .color(C::from_rgb(255, 239, 207))
                            .size(16.),
                    )
                    .wrap()
                    .selectable(true),
                );
            });
            ui.add_space(4.);
            let Some((positive, negative)) = actions else {
                ui.vertical_centered(|ui| {
                    ui.add(Spinner::new().color(GOLD));
                });
                return None;
            };
            let (row, _) = ui.allocate_exact_size(vec2(430., 38.), Sense::hover());
            let mut choice = None;
            let press = |ui: &mut Ui, x: f32, caption: &str, color: C| {
                let rect = Rect::from_center_size(row.center() + vec2(x, 0.), vec2(162., 37.));
                let response = ui
                    .put(
                        rect,
                        Button::new(RichText::new(caption).color(C::WHITE).size(16.))
                            .corner_radius(2)
                            .fill(color)
                            .stroke(Stroke::new(1_f32, GOLD)),
                    )
                    .on_hover_cursor(CursorIcon::PointingHand);
                if response.hovered() {
                    ui.painter()
                        .rect_filled(rect.shrink(1.), 2., C::from_white_alpha(22));
                }
                response.clicked()
            };
            if let Some(no) = negative {
                if press(ui, -88., no, BROWN) {
                    choice = Some(Choice::Secondary)
                }
            }
            if press(ui, if negative.is_some() { 88. } else { 0. }, positive, RED) {
                choice = Some(Choice::Primary)
            }
            choice
        });
    if actions.is_some() && modal.should_close() {
        Some(Choice::Dismiss)
    } else {
        modal.inner
    }
}
