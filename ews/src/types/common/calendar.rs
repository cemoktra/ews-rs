/* This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at http://mozilla.org/MPL/2.0/. */

use std::fmt;

use serde::de::{self, IgnoredAny, MapAccess, Visitor};
use serde::{Deserialize, Deserializer};
use xml_struct::XmlSerialize;

/// The free/busy status of a calendar item, or of an event in a free/busy
/// view.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/legacyfreebusystatus>
#[derive(Clone, Copy, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[xml_struct(text)]
pub enum LegacyFreeBusyType {
    Free,
    Tentative,
    Busy,
    /// Out of office.
    #[allow(clippy::upper_case_acronyms)]
    OOF,
    WorkingElsewhere,
    NoData,
}

/// A response to a meeting request, or the role of the mailbox in a meeting.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/responsetype>
#[derive(Clone, Copy, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[xml_struct(text)]
pub enum ResponseType {
    Unknown,
    Organizer,
    Tentative,
    Accept,
    Decline,
    NoResponseReceived,
}

/// The place of a calendar item in a recurring series, if any.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/calendaritemtype>
#[derive(Clone, Copy, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[xml_struct(text)]
pub enum CalendarItemType {
    /// A calendar item that does not recur.
    Single,

    /// An occurrence of a recurring series, as a calendar view expands it.
    Occurrence,

    /// An occurrence of a recurring series that was changed on its own.
    Exception,

    /// The calendar item that defines a recurring series.
    RecurringMaster,
}

/// A day of the week, or a set of days a relative recurrence pattern may
/// refer to.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/daysofweek>
#[derive(Clone, Copy, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[xml_struct(text)]
pub enum DayOfWeek {
    Sunday,
    Monday,
    Tuesday,
    Wednesday,
    Thursday,
    Friday,
    Saturday,
    Day,
    Weekday,
    WeekendDay,
}

/// A list of days of the week, written as their names separated by spaces,
/// e.g. `Monday Wednesday Friday`.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/daysofweek>
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct DaysOfWeek(pub Vec<DayOfWeek>);

/// The week of the month a relative recurrence pattern refers to.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/dayofweekindex>
#[derive(Clone, Copy, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[xml_struct(text)]
pub enum DayOfWeekIndex {
    First,
    Second,
    Third,
    Fourth,
    Last,
}

/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/month>
#[derive(Clone, Copy, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[xml_struct(text)]
pub enum Month {
    January,
    February,
    March,
    April,
    May,
    June,
    July,
    August,
    September,
    October,
    November,
    December,
}

/// How a calendar item recurs: the pattern of its occurrences and the range
/// they fall into.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/recurrence-recurrencetype>
#[derive(Clone, Debug, XmlSerialize, PartialEq, Eq)]
pub struct Recurrence {
    #[xml_struct(flatten)]
    pub pattern: RecurrencePattern,

    #[xml_struct(flatten)]
    pub range: RecurrenceRange,
}

/// The pattern of the occurrences of a recurring calendar item. The
/// regeneration patterns of tasks are not modeled.
#[derive(Clone, Debug, XmlSerialize, PartialEq, Eq)]
#[xml_struct(variant_ns_prefix = "t")]
pub enum RecurrencePattern {
    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/relativeyearlyrecurrence>
    RelativeYearlyRecurrence(RelativeYearlyRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/absoluteyearlyrecurrence>
    AbsoluteYearlyRecurrence(AbsoluteYearlyRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/relativemonthlyrecurrence>
    RelativeMonthlyRecurrence(RelativeMonthlyRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/absolutemonthlyrecurrence>
    AbsoluteMonthlyRecurrence(AbsoluteMonthlyRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/weeklyrecurrence>
    WeeklyRecurrence(WeeklyRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/dailyrecurrence>
    DailyRecurrence(DailyRecurrence),
}

/// Every year, on e.g. the second Tuesday of May.
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct RelativeYearlyRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub days_of_week: DaysOfWeek,

    #[xml_struct(ns_prefix = "t")]
    pub day_of_week_index: DayOfWeekIndex,

    #[xml_struct(ns_prefix = "t")]
    pub month: Month,
}

/// Every year, on e.g. the 14th of May.
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct AbsoluteYearlyRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub day_of_month: usize,

    #[xml_struct(ns_prefix = "t")]
    pub month: Month,
}

/// Every `interval` months, on e.g. their last Friday.
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct RelativeMonthlyRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub interval: usize,

    #[xml_struct(ns_prefix = "t")]
    pub days_of_week: DaysOfWeek,

    #[xml_struct(ns_prefix = "t")]
    pub day_of_week_index: DayOfWeekIndex,
}

/// Every `interval` months, on e.g. their 15th.
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct AbsoluteMonthlyRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub interval: usize,

    #[xml_struct(ns_prefix = "t")]
    pub day_of_month: usize,
}

/// Every `interval` weeks, on the given days.
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct WeeklyRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub interval: usize,

    #[xml_struct(ns_prefix = "t")]
    pub days_of_week: DaysOfWeek,

    /// The day a week starts on, which decides which weeks an interval of
    /// more than one skips.
    #[xml_struct(ns_prefix = "t")]
    pub first_day_of_week: Option<DayOfWeek>,
}

/// Every `interval` days.
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct DailyRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub interval: usize,
}

/// The range the occurrences of a recurring calendar item fall into.
///
/// Dates are `xs:date` values, which may carry a time zone offset (e.g.
/// `2026-01-05+01:00`), so they are kept as strings.
#[derive(Clone, Debug, XmlSerialize, PartialEq, Eq)]
#[xml_struct(variant_ns_prefix = "t")]
pub enum RecurrenceRange {
    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/noendrecurrence>
    NoEndRecurrence(NoEndRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/enddaterecurrence>
    EndDateRecurrence(EndDateRecurrence),

    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/numberedrecurrence>
    NumberedRecurrence(NumberedRecurrence),
}

#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct NoEndRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub start_date: String,
}

#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct EndDateRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub start_date: String,

    #[xml_struct(ns_prefix = "t")]
    pub end_date: String,
}

#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct NumberedRecurrence {
    #[xml_struct(ns_prefix = "t")]
    pub start_date: String,

    #[xml_struct(ns_prefix = "t")]
    pub number_of_occurrences: usize,
}

impl<'de> Deserialize<'de> for DaysOfWeek {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: Deserializer<'de>,
    {
        let list = String::deserialize(deserializer)?;
        list.split_whitespace()
            .map(|day| DayOfWeek::deserialize(de::value::StrDeserializer::<D::Error>::new(day)))
            .collect::<Result<_, _>>()
            .map(DaysOfWeek)
    }
}

impl XmlSerialize for DaysOfWeek {
    fn serialize_child_nodes<W>(
        &self,
        writer: &mut quick_xml::Writer<W>,
    ) -> Result<(), xml_struct::Error>
    where
        W: std::io::Write,
    {
        for (i, day) in self.0.iter().enumerate() {
            if i > 0 {
                " ".serialize_child_nodes(writer)?;
            }
            day.serialize_child_nodes(writer)?;
        }

        Ok(())
    }
}

// Written by hand because a recurrence holds two choices, a pattern and a
// range, side by side: serde can read only one `$value` field per struct.
impl<'de> Deserialize<'de> for Recurrence {
    fn deserialize<D>(deserializer: D) -> Result<Self, D::Error>
    where
        D: Deserializer<'de>,
    {
        struct RecurrenceVisitor;

        impl<'de> Visitor<'de> for RecurrenceVisitor {
            type Value = Recurrence;

            fn expecting(&self, f: &mut fmt::Formatter) -> fmt::Result {
                f.write_str("a recurrence pattern and a recurrence range")
            }

            fn visit_map<A>(self, mut map: A) -> Result<Self::Value, A::Error>
            where
                A: MapAccess<'de>,
            {
                use RecurrencePattern as P;
                use RecurrenceRange as R;

                let mut pattern = None;
                let mut range = None;
                while let Some(key) = map.next_key::<String>()? {
                    match key.as_str() {
                        "RelativeYearlyRecurrence" => {
                            pattern = Some(P::RelativeYearlyRecurrence(map.next_value()?))
                        }
                        "AbsoluteYearlyRecurrence" => {
                            pattern = Some(P::AbsoluteYearlyRecurrence(map.next_value()?))
                        }
                        "RelativeMonthlyRecurrence" => {
                            pattern = Some(P::RelativeMonthlyRecurrence(map.next_value()?))
                        }
                        "AbsoluteMonthlyRecurrence" => {
                            pattern = Some(P::AbsoluteMonthlyRecurrence(map.next_value()?))
                        }
                        "WeeklyRecurrence" => {
                            pattern = Some(P::WeeklyRecurrence(map.next_value()?))
                        }
                        "DailyRecurrence" => pattern = Some(P::DailyRecurrence(map.next_value()?)),
                        "NoEndRecurrence" => range = Some(R::NoEndRecurrence(map.next_value()?)),
                        "EndDateRecurrence" => {
                            range = Some(R::EndDateRecurrence(map.next_value()?))
                        }
                        "NumberedRecurrence" => {
                            range = Some(R::NumberedRecurrence(map.next_value()?))
                        }
                        _ => {
                            map.next_value::<IgnoredAny>()?;
                        }
                    }
                }

                Ok(Recurrence {
                    pattern: pattern
                        .ok_or_else(|| de::Error::missing_field("recurrence pattern"))?,
                    range: range.ok_or_else(|| de::Error::missing_field("recurrence range"))?,
                })
            }
        }

        deserializer.deserialize_map(RecurrenceVisitor)
    }
}

#[cfg(test)]
mod tests {
    use crate::test_utils::{assert_deserialized_content, assert_serialized_content, minify_xml};

    use super::*;

    #[test]
    fn test_weekly_recurrence_with_end_date() {
        let xml = minify_xml(
            r#"
            <Recurrence>
              <t:WeeklyRecurrence>
                <t:Interval>2</t:Interval>
                <t:DaysOfWeek>Monday Thursday</t:DaysOfWeek>
                <t:FirstDayOfWeek>Monday</t:FirstDayOfWeek>
              </t:WeeklyRecurrence>
              <t:EndDateRecurrence>
                <t:StartDate>2026-01-05+01:00</t:StartDate>
                <t:EndDate>2026-06-29+02:00</t:EndDate>
              </t:EndDateRecurrence>
            </Recurrence>"#,
        );

        let data = Recurrence {
            pattern: RecurrencePattern::WeeklyRecurrence(WeeklyRecurrence {
                interval: 2,
                days_of_week: DaysOfWeek(vec![DayOfWeek::Monday, DayOfWeek::Thursday]),
                first_day_of_week: Some(DayOfWeek::Monday),
            }),
            range: RecurrenceRange::EndDateRecurrence(EndDateRecurrence {
                start_date: "2026-01-05+01:00".into(),
                end_date: "2026-06-29+02:00".into(),
            }),
        };

        assert_serialized_content(&data, "Recurrence", &xml);
        assert_deserialized_content(&xml, data);
    }

    #[test]
    fn test_relative_monthly_recurrence_with_count() {
        let xml = minify_xml(
            r#"
            <Recurrence>
              <t:RelativeMonthlyRecurrence>
                <t:Interval>1</t:Interval>
                <t:DaysOfWeek>Weekday</t:DaysOfWeek>
                <t:DayOfWeekIndex>Last</t:DayOfWeekIndex>
              </t:RelativeMonthlyRecurrence>
              <t:NumberedRecurrence>
                <t:StartDate>2026-01-30Z</t:StartDate>
                <t:NumberOfOccurrences>12</t:NumberOfOccurrences>
              </t:NumberedRecurrence>
            </Recurrence>"#,
        );

        let data = Recurrence {
            pattern: RecurrencePattern::RelativeMonthlyRecurrence(RelativeMonthlyRecurrence {
                interval: 1,
                days_of_week: DaysOfWeek(vec![DayOfWeek::Weekday]),
                day_of_week_index: DayOfWeekIndex::Last,
            }),
            range: RecurrenceRange::NumberedRecurrence(NumberedRecurrence {
                start_date: "2026-01-30Z".into(),
                number_of_occurrences: 12,
            }),
        };

        assert_serialized_content(&data, "Recurrence", &xml);
        assert_deserialized_content(&xml, data);
    }

    #[test]
    fn test_absolute_yearly_recurrence_without_end() {
        let xml = minify_xml(
            r#"
            <Recurrence>
              <t:AbsoluteYearlyRecurrence>
                <t:DayOfMonth>14</t:DayOfMonth>
                <t:Month>May</t:Month>
              </t:AbsoluteYearlyRecurrence>
              <t:NoEndRecurrence>
                <t:StartDate>2026-05-14</t:StartDate>
              </t:NoEndRecurrence>
            </Recurrence>"#,
        );

        let data = Recurrence {
            pattern: RecurrencePattern::AbsoluteYearlyRecurrence(AbsoluteYearlyRecurrence {
                day_of_month: 14,
                month: Month::May,
            }),
            range: RecurrenceRange::NoEndRecurrence(NoEndRecurrence {
                start_date: "2026-05-14".into(),
            }),
        };

        assert_serialized_content(&data, "Recurrence", &xml);
        assert_deserialized_content(&xml, data);
    }
}
