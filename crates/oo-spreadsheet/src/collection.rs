//! Collection adapter. The versioned questionnaire belongs to the result sheet's
//! first header cell. Neither a second grid nor a separate answer store is needed.
use crate::SpreadsheetCommand;
use base64::{engine::general_purpose::STANDARD, Engine};
use oo_schema::SheetModel;
use serde::{Deserialize, Serialize};
use serde_json::{json, Map, Value};
use std::collections::HashSet;

const FORM: &str = "collectionFormV1";

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Form {
    pub title: String,
    pub description: String,
    pub closing: String,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub cover: Option<Picture>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub closing_image: Option<Picture>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub closing_link: Option<Resource>,
    pub questions: Vec<Question>,
}
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Question {
    pub title: String,
    pub kind: Kind,
    pub required: bool,
    pub options: Vec<String>,
    pub min: usize,
    pub max: usize,
    pub condition: Option<Condition>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub page_start: bool,
    /// Option value to forward page boundary (zero-based question index).
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub jumps: Vec<ConditionTerm>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub image: Option<Picture>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub link: Option<Resource>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub document: Option<Resource>,
}

#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Picture {
    pub src: String,
    pub alt: String,
}
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Resource {
    pub href: String,
    pub label: String,
}
impl Resource {
    fn valid(&self, internal: bool) -> bool {
        if !valid_text(&self.label, 120) {
            return false;
        }
        if !internal {
            return oo_schema::web_link(&self.href).is_some();
        }
        let Some(query) = self.href.strip_prefix("?doc=") else {
            return false;
        };
        let id = query.strip_suffix("&shared=1").unwrap_or(query);
        (1..=128).contains(&id.len())
            && id
                .bytes()
                .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'-' | b'_'))
    }
}
impl Picture {
    // Browser re-encodes raster input. No external tracking images, SVG or arbitrary data URLs.
    fn bytes(&self) -> Option<usize> {
        let data = self.src.strip_prefix("data:image/jpeg;base64,")?;
        if data.len() > 512 * 1024 || self.alt.chars().count() > 200 || self.alt.contains('\0') {
            return None;
        }
        let bytes = STANDARD.decode(data).ok()?;
        if !bytes.starts_with(&[255, 216, 255]) || !bytes.ends_with(&[255, 217]) {
            return None;
        }
        let size = imagesize::blob_size(&bytes).ok()?;
        ((1..=1600).contains(&size.width) && (1..=1600).contains(&size.height))
            .then_some(bytes.len())
    }
}
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Condition {
    pub index: usize,
    pub value: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub additional: Vec<ConditionTerm>,
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub match_any: bool,
}
#[derive(Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct ConditionTerm {
    pub index: usize,
    pub value: String,
}
impl Condition {
    fn terms(&self) -> impl Iterator<Item = (usize, &String)> {
        std::iter::once((self.index, &self.value))
            .chain(self.additional.iter().map(|c| (c.index, &c.value)))
    }
    fn matches(&self, answers: &[Vec<String>]) -> bool {
        let mut matched = self
            .terms()
            .map(|(index, value)| answers[index].contains(value));
        if self.match_any {
            matched.any(|ok| ok)
        } else {
            matched.all(|ok| ok)
        }
    }
}
#[derive(Copy, Clone, Debug, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub enum Kind {
    Text,
    LongText,
    Number,
    Single,
    Multiple,
    Date,
    Email,
    Phone,
    Dropdown,
    Rating,
}

fn valid_phone(value: &str) -> bool {
    let number = value.strip_prefix('+').unwrap_or(value);
    value.len() <= 32
        && number
            .bytes()
            .all(|b| b.is_ascii_digit() || b" -()".contains(&b))
        && (7..=15).contains(&number.bytes().filter(u8::is_ascii_digit).count())
}

fn valid_email(value: &str) -> bool {
    let Some((local, domain)) = value.split_once('@') else {
        return false;
    };
    value.len() <= 254
        && (1..=64).contains(&local.len())
        && !local.starts_with('.')
        && !local.ends_with('.')
        && !local.contains("..")
        && local
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b".!#$%&'*+/=?^_{}|~-".contains(&b))
        && domain.contains('.')
        && domain.split('.').all(|label| {
            (1..=63).contains(&label.len())
                && !label.starts_with('-')
                && !label.ends_with('-')
                && label
                    .bytes()
                    .all(|b| b.is_ascii_alphanumeric() || b == b'-')
        })
}

fn cell(
    sheet: &str,
    row: u32,
    column: u32,
    value: Value,
    attrs: Map<String, Value>,
) -> SpreadsheetCommand {
    SpreadsheetCommand::SetCell {
        sheet_id: sheet.into(),
        row,
        column,
        value: Some(value),
        formula: None,
        attrs,
    }
}

/// Keep result sheets out of automatic browser copies even if the attached
/// form has since moved, or its configuration can no longer be decoded.
pub fn contains_form(sheet: &SheetModel) -> bool {
    sheet
        .cells
        .iter()
        .any(|cell| cell.row == 0 && cell.column == 0 && cell.attrs.contains_key(FORM))
}

pub fn read(sheet: &SheetModel) -> Result<Form, String> {
    let raw = sheet
        .cells
        .iter()
        .find(|c| c.row == 0 && c.column == 0)
        .and_then(|c| c.attrs.get(FORM))
        .ok_or("找不到收集表表头")?;
    let form: Form = serde_json::from_value(raw.clone()).map_err(|_| "收集表格式损坏")?;
    form.validate()?;
    Ok(form)
}

fn valid_text(s: &str, limit: usize) -> bool {
    !s.trim().is_empty() && s.chars().count() <= limit && !s.contains('\0')
}
fn date(value: &str) -> bool {
    if value.len() != 10
        || !value.bytes().enumerate().all(|(i, b)| {
            if i == 4 || i == 7 {
                b == b'-'
            } else {
                b.is_ascii_digit()
            }
        })
    {
        return false;
    }
    let y = value[..4].parse::<u32>().unwrap_or_default();
    let d = value[8..].parse::<u32>().unwrap_or_default();
    let leap = y % 4 == 0 && (y % 100 != 0 || y % 400 == 0);
    let max = match &value[5..7] {
        "01" | "03" | "05" | "07" | "08" | "10" | "12" => 31,
        "04" | "06" | "09" | "11" => 30,
        "02" if leap => 29,
        "02" => 28,
        _ => 0,
    };
    y > 0 && d > 0 && d <= max
}

impl Form {
    pub fn validate(&self) -> Result<(), String> {
        if !valid_text(&self.title, 120)
            || self.description.chars().count() > 2000
            || self.closing.chars().count() > 500
            || !(1..=60).contains(&self.questions.len())
        {
            return Err("请填写标题，并设置 1 至 60 道题目".into());
        }
        let mut total = 0;
        let images = self
            .cover
            .iter()
            .chain(&self.closing_image)
            .chain(self.questions.iter().filter_map(|q| q.image.as_ref()));
        for image in images {
            total += image.bytes().ok_or("收集表图片无效或过大")?;
            if total > 1024 * 1024 {
                return Err("收集表图片总量不能超过 1 MiB".into());
            }
        }
        if self
            .closing_link
            .as_ref()
            .is_some_and(|link| !link.valid(false))
        {
            return Err("请检查结束页跳转链接及显示文字".into());
        }
        for (i, q) in self.questions.iter().enumerate() {
            if q.link.as_ref().is_some_and(|link| !link.valid(false))
                || q.document.as_ref().is_some_and(|doc| !doc.valid(true))
            {
                return Err(format!("第 {} 题的链接或在线文档无效", i + 1));
            }
            let choices = matches!(
                q.kind,
                Kind::Single | Kind::Multiple | Kind::Dropdown | Kind::Rating
            );
            let mut mapped = HashSet::new();
            if (i == 0 && q.page_start)
                || q.jumps.len() > q.options.len()
                || q.jumps.iter().any(|jump| {
                    !q.options.contains(&jump.value)
                        || !mapped.insert(&jump.value)
                        || jump.index <= i
                        || !self
                            .questions
                            .get(jump.index)
                            .is_some_and(|target| target.page_start)
                })
            {
                return Err(format!("第 {} 题只能按选项跳转到后续分页", i + 1));
            }
            if !valid_text(&q.title, 200)
                || (choices
                    && (!(2..=50).contains(&q.options.len())
                        || q.options
                            .iter()
                            .any(|s| !valid_text(s, 120) || s.trim() != s)
                        || q.options.iter().collect::<HashSet<_>>().len() != q.options.len()))
                || (!choices && !q.options.is_empty())
                || (q.kind == Kind::Rating && q.options != ["1", "2", "3", "4", "5"])
                || (q.kind == Kind::Multiple
                    && (q.max == 0 || q.max > q.options.len() || q.min > q.max))
                || q.condition.as_ref().is_some_and(|c| {
                    c.additional.len() >= 16
                        || c.terms().any(|(pos, value)| {
                            pos >= i || !self.questions[pos].options.contains(value)
                        })
                })
            {
                return Err(format!("第 {} 题的标题、选项、数量或显示条件无效", i + 1));
            }
        }
        Ok(())
    }
    pub fn headers(&self, sheet: &str, version: i64) -> Result<Vec<SpreadsheetCommand>, String> {
        self.validate()?;
        let mut attrs = Map::new();
        attrs.insert(FORM.into(), json!(self));
        attrs.insert("collectionVersion".into(), json!(version));
        let mut out = vec![
            cell(sheet, 0, 0, json!("提交时间"), attrs),
            cell(sheet, 0, 1, json!("填写账号"), Map::new()),
        ];
        for (i, q) in self.questions.iter().enumerate() {
            out.push(cell(sheet, 0, 2 + i as u32, json!(q.title), Map::new()));
        }
        Ok(out)
    }
    pub fn answer(
        &self,
        sheet: &str,
        row: u32,
        who: &str,
        time: &str,
        answers: &[Vec<String>],
    ) -> Result<Vec<SpreadsheetCommand>, String> {
        self.validate()?;
        if answers.len() != self.questions.len() || row == 0 || row >= 1_048_576 {
            return Err("题目数量不匹配或结果工作表已满".into());
        }
        let mut out = vec![
            cell(sheet, row, 0, json!(time), Map::new()),
            cell(sheet, row, 1, json!(who), Map::new()),
        ];
        let mut resume_at = 0;
        for (i, (q, a)) in self.questions.iter().zip(answers).enumerate() {
            let visible = i >= resume_at && q.condition.as_ref().is_none_or(|c| c.matches(answers));
            if a.is_empty() && (!visible || !q.required) {
                continue;
            }
            let invalid = || format!("请检查第 {} 题的答案", i + 1);
            if !visible
                || a.is_empty()
                || (q.kind != Kind::Multiple && a.len() != 1)
                || a.iter()
                    .any(|s| !valid_text(s, if q.kind == Kind::LongText { 4000 } else { 500 }))
            {
                return Err(invalid());
            }
            // Multi-select precedence follows configured option order, never
            // the submission order. Skipped answers are rejected above.
            if let Some(jump) = q
                .options
                .iter()
                .filter(|option| a.contains(option))
                .find_map(|option| q.jumps.iter().find(|rule| &rule.value == option))
            {
                resume_at = jump.index;
            }
            let mut attrs = Map::new();
            let value = match q.kind {
                Kind::Single | Kind::Multiple | Kind::Dropdown | Kind::Rating => {
                    if (q.kind == Kind::Multiple && !(q.min..=q.max).contains(&a.len()))
                        || a.iter().any(|s| !q.options.contains(s))
                        || a.iter().collect::<HashSet<_>>().len() != a.len()
                    {
                        return Err(invalid());
                    }
                    attrs.insert("collectionChoices".into(), json!(a));
                    if q.kind == Kind::Rating {
                        json!(a[0].parse::<u8>().map_err(|_| invalid())?)
                    } else {
                        json!(a.join("、"))
                    }
                }
                Kind::Number => json!(a[0]
                    .parse::<f64>()
                    .ok()
                    .filter(|v| v.is_finite())
                    .ok_or_else(invalid)?),
                Kind::Phone if !valid_phone(&a[0]) => return Err(invalid()),
                Kind::Email if !valid_email(&a[0]) => return Err(invalid()),
                Kind::Date if !date(&a[0]) => return Err(invalid()),
                _ => json!(a[0]),
            };
            out.push(cell(sheet, row, i as u32 + 2, value, attrs));
        }
        Ok(out)
    }
    /// Project a single receipt row only after checking its original writer.
    /// Choice labels may themselves contain the display separator.
    pub fn answers_for(
        &self,
        sheet: &SheetModel,
        row: u32,
        who: &str,
    ) -> Result<Vec<Vec<String>>, String> {
        let mut out = vec![Vec::new(); self.questions.len()];
        let mut owned = false;
        for cell in sheet.cells.iter().filter(|c| c.row == row && row > 0) {
            if cell.column == 1 {
                owned = cell.value.as_ref().and_then(Value::as_str) == Some(who);
            }
            let Some(column) = cell.column.checked_sub(2) else {
                continue;
            };
            let Some(answer) = out.get_mut(column as usize) else {
                continue;
            };
            if let Some(choices) = cell.attrs.get("collectionChoices") {
                *answer = serde_json::from_value(choices.clone()).map_err(|_| "选项记录损坏")?;
            } else if let Some(value) = &cell.value {
                answer.push(match value {
                    Value::String(text) => text.clone(),
                    Value::Number(n) => n.to_string(),
                    _ => return Err("答卷内容无效".into()),
                });
            }
        }
        if !owned {
            return Err("答卷与填写账号不匹配".into());
        }
        Ok(out)
    }

    pub fn revise_answer(
        &self,
        sheet: &SheetModel,
        row: u32,
        who: &str,
        time: &str,
        answers: &[Vec<String>],
    ) -> Result<Vec<SpreadsheetCommand>, String> {
        let prior = self.answers_for(sheet, row, who)?;
        let mut commands = self.answer(&sheet.id, row, who, time, answers)?;
        // The existing answer builder omits empty or newly hidden cells. An edit
        // must actively remove their old values and choice metadata.
        for (index, (old, new)) in prior.iter().zip(answers).enumerate() {
            if !old.is_empty() && new.is_empty() {
                commands.push(SpreadsheetCommand::ClearCell {
                    sheet_id: sheet.id.clone(),
                    row,
                    column: index as u32 + 2,
                });
            }
        }
        Ok(commands)
    }
    pub fn statistics(&self, sheet: &SheetModel) -> Vec<Value> {
        let mut answered = vec![0; self.questions.len()];
        let mut counts: Vec<_> = self
            .questions
            .iter()
            .map(|q| vec![0; q.options.len()])
            .collect();
        for c in sheet
            .cells
            .iter()
            .filter(|c| c.row > 0 && c.column >= 2 && c.value.is_some())
        {
            let i = (c.column - 2) as usize;
            let Some(q) = self.questions.get(i) else {
                continue;
            };
            answered[i] += 1;
            if let Some(list) = c.attrs.get("collectionChoices").and_then(Value::as_array) {
                for (n, o) in q.options.iter().enumerate() {
                    if list.iter().any(|v| v.as_str() == Some(o)) {
                        counts[i][n] += 1;
                    }
                }
            }
        }
        answered
            .into_iter()
            .zip(counts)
            .map(|(answered, counts)| json!({"answered":answered,"counts":counts}))
            .collect()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{SpreadsheetCommandBatch, SpreadsheetEngine};
    #[test]
    fn typed_contact_and_rating_answers_are_checked_without_browser_constraints() {
        let mut form:Form=serde_json::from_value(json!({"title":"调研","description":"","closing":"","questions":[
            {"title":"电话","kind":"phone","required":true,"min":1,"max":1,"options":[]},
            {"title":"邮箱","kind":"email","required":true,"min":1,"max":1,"options":[]},
            {"title":"场次","kind":"dropdown","required":true,"min":1,"max":1,"options":["上午","下午"]},
            {"title":"评分","kind":"rating","required":true,"min":1,"max":1,"options":["1","2","3","4","5"]}
        ]})).unwrap();
        let good: Vec<Vec<String>> = serde_json::from_value(json!([
            ["+86 138-0000-0000"],
            ["abc+test@example.org"],
            ["上午"],
            ["4"]
        ]))
        .unwrap();
        let commands = form.answer("s", 1, "lin", "t", &good).unwrap();
        assert!(matches!(&commands[5], SpreadsheetCommand::SetCell{value:Some(v),..} if *v == 4));
        for (i, invalid) in [
            (0, "123"),
            (0, "00123abc4567"),
            (1, "a..b@foo.test"),
            (1, "a@b@c.com"),
            (2, "晚上"),
            (3, "6"),
        ] {
            let mut copy = good.clone();
            copy[i][0] = invalid.into();
            assert!(form.answer("s", 1, "lin", "t", &copy).is_err());
        }
        form.questions[3].options[4] = "6".into();
        assert!(form.validate().is_err());
    }
    #[test]
    fn page_jumps_reject_hidden_answers_and_invalid_targets() {
        let mut form:Form=serde_json::from_value(json!({"title":"报名","description":"","closing":"","questions":[
            {"title":"参加","kind":"multiple","required":true,"min":1,"max":2,"options":["线上","现场"],
                "jumps":[{"value":"现场","index":1},{"value":"线上","index":2}]},
            {"title":"位置","kind":"text","required":true,"min":1,"max":1,"options":[],"pageStart":true},
            {"title":"确认","kind":"text","required":true,"min":1,"max":1,"options":[],"pageStart":true}
        ]})).unwrap();
        let submit = |a: &[&str], b: bool, c: bool| {
            form.answer(
                "s",
                1,
                "owner",
                "t",
                &[
                    a.iter().map(|v| v.to_string()).collect(),
                    if b { vec!["杭州".into()] } else { vec![] },
                    if c { vec!["好".into()] } else { vec![] },
                ],
            )
            .is_ok()
        };
        assert!(submit(&["现场", "线上"], false, true));
        assert!(!submit(&["线上"], true, true));
        assert!(!submit(&["线上"], false, false));
        assert!(!submit(&["现场"], false, true));
        assert!(submit(&["现场"], true, true));
        for index in [0, 3] {
            form.questions[0].jumps[0].index = index;
            assert!(form.validate().is_err());
        }
        form.questions[0].jumps[0].index = 1;
        form.questions[1].page_start = false;
        assert!(form.validate().is_err());
    }

    #[test]
    fn compound_conditions_validate_every_branch_and_refuse_stale_hidden_answers() {
        let mut form:Form=serde_json::from_value(json!({"title":"报名","description":"","closing":"","questions":[
            {"title":"报名","kind":"single","required":true,"min":1,"max":1,"options":["是","否"]},
            {"title":"线上","kind":"single","required":true,"min":1,"max":1,"options":["是","否"]},
            {"title":"城市","kind":"text","required":true,"min":1,"max":1,"options":[],"condition":{"index":0,"value":"是","additional":[{"index":1,"value":"否"}]}}
        ]})).unwrap();
        let submit = |f: &Form, a: &str, b: &str, c: bool| {
            f.answer(
                "s",
                1,
                "user",
                "t",
                &[
                    vec![a.into()],
                    vec![b.into()],
                    if c { vec!["上海".into()] } else { vec![] },
                ],
            )
            .is_ok()
        };
        assert!(submit(&form, "是", "否", true));
        assert!(!submit(&form, "是", "否", false));
        assert!(submit(&form, "是", "是", false));
        assert!(!submit(&form, "是", "是", true));
        form.questions[2].condition.as_mut().unwrap().match_any = true;
        assert!(!submit(&form, "是", "是", false));
        assert!(submit(&form, "否", "是", false));
        assert!(submit(&form, "否", "否", true));
        form.questions[2].condition.as_mut().unwrap().additional[0].index = 2;
        assert!(form.validate().is_err());
    }

    #[test]
    fn conditional_choices_are_validated_before_any_row_is_written() {
        let mut f:Form=serde_json::from_value(json!({"title":"报名","description":"","closing":"","questions":[
            {"title":"报名","kind":"single","required":true,"min":1,"max":1,"options":["是","否"]},
            {"title":"场次","kind":"multiple","required":true,"min":2,"max":2,"options":["甲","乙","丙"],"condition":{"index":0,"value":"是"}}
        ]})).unwrap();
        let submit = |a: &str, b: Vec<&str>| {
            f.answer(
                "s",
                1,
                "bob",
                "t",
                &[vec![a.into()], b.into_iter().map(String::from).collect()],
            )
        };
        assert!(submit("否", vec![]).is_ok());
        assert!(submit("否", vec!["甲", "乙"]).is_err());
        assert!(submit("是", vec!["甲", "甲"]).is_err());
        assert!(submit("是", vec!["甲"]).is_err());
        assert!(submit("是", vec!["甲", "乙", "丙"]).is_err());
        let mut engine = SpreadsheetEngine::new(Default::default(), 1).unwrap();
        let mut commands = vec![SpreadsheetCommand::CreateSheet {
            id: "s".into(),
            name: "结果".into(),
        }];
        commands.extend(f.headers("s", 1).unwrap());
        commands.extend(submit("是", vec!["乙", "丙"]).unwrap());
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 1,
                commands,
            })
            .unwrap();
        let sheet = &engine.model().sheets[0];
        assert_eq!(read(sheet).unwrap(), f);
        assert_eq!(
            f.statistics(sheet)[1],
            json!({"answered":1,"counts":[0,1,1]})
        );
        assert!(f.answers_for(sheet, 1, "eve").is_err());
        assert_eq!(f.answers_for(sheet, 1, "bob").unwrap()[1], ["乙", "丙"]);
        let commands = f
            .revise_answer(sheet, 1, "bob", "later", &[vec!["否".into()], vec![]])
            .unwrap();
        engine
            .execute(SpreadsheetCommandBatch {
                base_revision: 2,
                commands,
            })
            .unwrap();
        let sheet = &engine.model().sheets[0];
        assert_eq!(
            f.answers_for(sheet, 1, "bob").unwrap(),
            [vec!["否"], vec![]]
        );
        assert_eq!(
            f.statistics(sheet)[1],
            json!({"answered":0,"counts":[0,0,0]})
        );
        f.questions[1].condition.as_mut().unwrap().index = 1;
        assert!(f.validate().is_err());
        assert!(date("2024-02-29") && !date("2025-02-29") && !date("0000-00-00"));
    }
}
