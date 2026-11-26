/* This Source Code Form is subject to the terms of the Mozilla Public
 * License, v. 2.0. If a copy of the MPL was not distributed with this
 * file, You can obtain one at http://mozilla.org/MPL/2.0/. */

//! `GetUserAvailability`: the free/busy times of a list of mailboxes.
//!
//! Unlike the other operations, its request and response elements are named
//! `GetUserAvailabilityRequest` and `GetUserAvailabilityResponse`, and its
//! response carries one `FreeBusyResponse` per mailbox instead of a list of
//! response messages, so the operation traits are implemented here by hand
//! rather than by `operation_response`.
//!
//! Only free/busy information is modeled; suggestions of meeting times are
//! not.

use serde::{Deserialize, Deserializer};
use xml_struct::XmlSerialize;

use crate::{
    types::sealed::EnvelopeBodyContents, DateTime, DayOfWeek, DaysOfWeek, LegacyFreeBusyType,
    Operation, OperationResponse, ResponseClass, MESSAGES_NS_URI,
};

/// A request for the free/busy times of one or more mailboxes.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/getuseravailability-operation>
#[derive(Clone, Debug, XmlSerialize)]
#[xml_struct(default_ns = MESSAGES_NS_URI)]
pub struct GetUserAvailability {
    /// The time zone the times of the request and of the response are in.
    ///
    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/timezone-availability>
    #[xml_struct(ns_prefix = "t")]
    pub time_zone: SerializableTimeZone,

    /// The mailboxes to report on. The response holds one entry per mailbox,
    /// in the same order.
    ///
    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/mailboxdataarray>
    pub mailbox_data_array: MailboxDataArray,

    /// The time window and the detail of the free/busy information.
    ///
    /// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/freebusyviewoptions>
    #[xml_struct(ns_prefix = "t")]
    pub free_busy_view_options: FreeBusyViewOptions,
}

/// A time zone as a fixed offset from UTC with rules for the change to and
/// from daylight saving time.
///
/// Biases are minutes to add to local time to get UTC, so UTC+01:00 has a
/// bias of `-60`.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/timezone-availability>
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct SerializableTimeZone {
    #[xml_struct(ns_prefix = "t")]
    pub bias: i32,

    #[xml_struct(ns_prefix = "t")]
    pub standard_time: SerializableTimeZoneTime,

    #[xml_struct(ns_prefix = "t")]
    pub daylight_time: SerializableTimeZoneTime,
}

/// The change to standard or to daylight saving time: on the `day_order`th
/// `day_of_week` of `month` (5 for the last), at `time` local time.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/standardtime>
#[derive(Clone, Debug, Deserialize, XmlSerialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct SerializableTimeZoneTime {
    /// Minutes added to the time zone's bias during this period.
    #[xml_struct(ns_prefix = "t")]
    pub bias: i32,

    /// The time of the change, as `hh:mm:ss`.
    #[xml_struct(ns_prefix = "t")]
    pub time: String,

    #[xml_struct(ns_prefix = "t")]
    pub day_order: u8,

    /// The month of the change, from 1 for January.
    #[xml_struct(ns_prefix = "t")]
    pub month: u8,

    #[xml_struct(ns_prefix = "t")]
    pub day_of_week: DayOfWeek,

    /// The year the rule applies to, if it applies to one year only.
    #[xml_struct(ns_prefix = "t")]
    pub year: Option<String>,
}

/// The mailboxes of a [`GetUserAvailability`] request, each written as a
/// `t:MailboxData` element.
#[derive(Clone, Debug, Default)]
pub struct MailboxDataArray(pub Vec<MailboxData>);

/// A mailbox to report the free/busy times of.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/mailboxdata>
#[derive(Clone, Debug, XmlSerialize)]
pub struct MailboxData {
    #[xml_struct(ns_prefix = "t")]
    pub email: EmailAddress,

    #[xml_struct(ns_prefix = "t")]
    pub attendee_type: AttendeeType,

    /// Whether to leave out the times at which the mailbox is busy.
    #[xml_struct(ns_prefix = "t")]
    pub exclude_conflicts: Option<bool>,
}

/// A mailbox by its address.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/email-emailaddresstype>
#[derive(Clone, Debug, XmlSerialize)]
pub struct EmailAddress {
    #[xml_struct(ns_prefix = "t")]
    pub name: Option<String>,

    #[xml_struct(ns_prefix = "t")]
    pub address: String,

    #[xml_struct(ns_prefix = "t")]
    pub routing_type: Option<String>,
}

/// The role of a mailbox in the meeting the request is for.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/attendeetype>
#[derive(Clone, Copy, Debug, XmlSerialize)]
#[xml_struct(text)]
pub enum AttendeeType {
    Organizer,
    Required,
    Optional,
    Room,
    Resource,
}

/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/freebusyviewoptions>
#[derive(Clone, Debug, XmlSerialize)]
pub struct FreeBusyViewOptions {
    #[xml_struct(ns_prefix = "t")]
    pub time_window: TimeWindow,

    /// The length of the intervals of a merged view, 5 to 1440 minutes.
    #[xml_struct(ns_prefix = "t")]
    pub merged_free_busy_interval_in_minutes: Option<u32>,

    #[xml_struct(ns_prefix = "t")]
    pub requested_view: Option<FreeBusyViewType>,
}

/// The time window a free/busy view covers, at most 42 days long. Its times
/// are read in the request's time zone.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/timewindow>
#[derive(Clone, Debug, XmlSerialize)]
pub struct TimeWindow {
    #[xml_struct(ns_prefix = "t")]
    pub start_time: DateTime,

    #[xml_struct(ns_prefix = "t")]
    pub end_time: DateTime,
}

/// The detail of a free/busy view.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/requestedview>
#[derive(Clone, Copy, Debug, XmlSerialize)]
#[xml_struct(text)]
pub enum FreeBusyViewType {
    None,
    /// Only the merged string of free/busy statuses.
    MergedOnly,
    /// The events, with their status but without details.
    FreeBusy,
    FreeBusyMerged,
    /// The events with their details, as far as the caller may see them.
    Detailed,
    DetailedMerged,
}

/// A response to a [`GetUserAvailability`] operation.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/getuseravailabilityresponse>
#[derive(Clone, Debug, Deserialize, PartialEq, Eq)]
#[serde(from = "FreeBusyResponses")]
pub struct GetUserAvailabilityResponse {
    /// The free/busy view of each requested mailbox, in the order of the
    /// request, or the error that prevented it.
    pub response_messages: Vec<ResponseClass<FreeBusyView>>,
}

/// The free/busy times of one mailbox.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/freebusyview>
#[derive(Clone, Debug, Default, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct FreeBusyView {
    /// The detail Exchange returned, which may be less than requested, as a
    /// list of names separated by spaces, e.g. `FreeBusy Merged`.
    pub free_busy_view_type: Option<String>,

    /// One digit per interval of the requested length: 0 free, 1 tentative,
    /// 2 busy, 3 out of office, 4 no data.
    pub merged_free_busy: Option<String>,

    pub calendar_event_array: Option<CalendarEventArray>,

    pub working_hours: Option<WorkingHours>,
}

/// The events of a [`FreeBusyView`].
#[derive(Clone, Debug, Default, Deserialize, PartialEq, Eq)]
pub struct CalendarEventArray(
    #[serde(deserialize_with = "deserialize_calendar_events")] pub Vec<CalendarEvent>,
);

/// An event in a free/busy view. Its times are in the request's time zone and
/// carry no offset.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/calendarevent>
#[derive(Clone, Debug, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct CalendarEvent {
    pub start_time: DateTime,

    pub end_time: DateTime,

    pub busy_type: LegacyFreeBusyType,

    /// Present for a detailed view the caller may see the details of.
    pub calendar_event_details: Option<CalendarEventDetails>,
}

/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/calendareventdetails>
#[derive(Clone, Debug, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct CalendarEventDetails {
    #[serde(rename = "ID")]
    pub id: Option<String>,

    pub subject: Option<String>,

    pub location: Option<String>,

    pub is_meeting: bool,

    pub is_recurring: bool,

    pub is_exception: bool,

    pub is_reminder_set: bool,

    pub is_private: bool,
}

/// The working hours of a mailbox, in their own time zone.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/workinghours>
#[derive(Clone, Debug, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct WorkingHours {
    pub time_zone: SerializableTimeZone,

    pub working_period_array: WorkingPeriodArray,
}

/// The periods of [`WorkingHours`].
#[derive(Clone, Debug, Default, Deserialize, PartialEq, Eq)]
pub struct WorkingPeriodArray(
    #[serde(deserialize_with = "deserialize_working_periods")] pub Vec<WorkingPeriod>,
);

/// The working time on some days of the week.
///
/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/workingperiod>
#[derive(Clone, Debug, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "PascalCase")]
pub struct WorkingPeriod {
    pub day_of_week: DaysOfWeek,

    /// Minutes after midnight.
    pub start_time_in_minutes: u32,

    /// Minutes after midnight.
    pub end_time_in_minutes: u32,
}

/// The response as written, before each mailbox's response message and view
/// are joined into one [`ResponseClass`].
#[derive(Deserialize)]
#[serde(rename_all = "PascalCase")]
struct FreeBusyResponses {
    free_busy_response_array: Option<FreeBusyResponseArray>,
}

#[derive(Deserialize)]
#[serde(rename_all = "PascalCase")]
struct FreeBusyResponseArray {
    #[serde(default)]
    free_busy_response: Vec<FreeBusyResponse>,
}

/// See <https://learn.microsoft.com/en-us/exchange/client-developer/web-service-reference/freebusyresponse>
#[derive(Deserialize)]
#[serde(rename_all = "PascalCase")]
struct FreeBusyResponse {
    response_message: ResponseClass<Acknowledgement>,
    free_busy_view: Option<FreeBusyView>,
}

/// The success of a response message whose result is reported beside it.
#[derive(Deserialize)]
struct Acknowledgement {}

impl SerializableTimeZone {
    /// Coordinated Universal Time, which has no daylight saving time.
    pub fn utc() -> Self {
        let no_change = SerializableTimeZoneTime {
            bias: 0,
            time: "00:00:00".to_string(),
            day_order: 1,
            month: 1,
            day_of_week: DayOfWeek::Sunday,
            year: None,
        };
        SerializableTimeZone {
            bias: 0,
            standard_time: no_change.clone(),
            daylight_time: no_change,
        }
    }
}

impl XmlSerialize for MailboxDataArray {
    fn serialize_child_nodes<W>(
        &self,
        writer: &mut quick_xml::Writer<W>,
    ) -> Result<(), xml_struct::Error>
    where
        W: std::io::Write,
    {
        for mailbox in &self.0 {
            mailbox.serialize_as_element(writer, "t:MailboxData")?;
        }

        Ok(())
    }
}

impl From<FreeBusyResponses> for GetUserAvailabilityResponse {
    fn from(responses: FreeBusyResponses) -> Self {
        let response_messages = responses
            .free_busy_response_array
            .map(|array| array.free_busy_response)
            .unwrap_or_default()
            .into_iter()
            .map(|response| {
                let view = response.free_busy_view.unwrap_or_default();
                match response.response_message {
                    ResponseClass::Success(_) => ResponseClass::Success(view),
                    ResponseClass::Warning(_) => ResponseClass::Warning(view),
                    ResponseClass::Error(error) => ResponseClass::Error(error),
                }
            })
            .collect();

        GetUserAvailabilityResponse { response_messages }
    }
}

fn deserialize_calendar_events<'de, D>(deserializer: D) -> Result<Vec<CalendarEvent>, D::Error>
where
    D: Deserializer<'de>,
{
    #[derive(Deserialize)]
    #[serde(rename_all = "PascalCase")]
    struct CalendarEventSequence {
        #[serde(default)]
        calendar_event: Vec<CalendarEvent>,
    }

    Ok(CalendarEventSequence::deserialize(deserializer)?.calendar_event)
}

fn deserialize_working_periods<'de, D>(deserializer: D) -> Result<Vec<WorkingPeriod>, D::Error>
where
    D: Deserializer<'de>,
{
    #[derive(Deserialize)]
    #[serde(rename_all = "PascalCase")]
    struct WorkingPeriodSequence {
        #[serde(default)]
        working_period: Vec<WorkingPeriod>,
    }

    Ok(WorkingPeriodSequence::deserialize(deserializer)?.working_period)
}

impl Operation for GetUserAvailability {
    type Response = GetUserAvailabilityResponse;

    const NAME: &'static str = "GetUserAvailability";
}

impl EnvelopeBodyContents for GetUserAvailability {
    const NAME: &'static str = "GetUserAvailabilityRequest";
}

impl OperationResponse for GetUserAvailabilityResponse {
    type Message = FreeBusyView;

    fn response_messages(&self) -> &[ResponseClass<Self::Message>] {
        &self.response_messages
    }

    fn into_response_messages(self) -> Vec<ResponseClass<Self::Message>> {
        self.response_messages
    }
}

impl EnvelopeBodyContents for GetUserAvailabilityResponse {
    const NAME: &'static str = "GetUserAvailabilityResponse";
}

#[cfg(test)]
mod tests {
    use time::{format_description::well_known::Iso8601, OffsetDateTime, PrimitiveDateTime};

    use crate::{
        response::{ResponseCode, ResponseError},
        soap::Envelope,
        test_utils::minify_xml,
    };

    use super::*;

    fn utc(time: &str) -> DateTime {
        DateTime(OffsetDateTime::parse(time, &Iso8601::DEFAULT).unwrap())
    }

    /// A time without an offset, as free/busy views write them.
    fn local(time: &str) -> DateTime {
        DateTime(
            PrimitiveDateTime::parse(time, &Iso8601::DEFAULT)
                .unwrap()
                .assume_utc(),
        )
    }

    #[test]
    fn test_serialize_get_user_availability() {
        let request = GetUserAvailability {
            time_zone: SerializableTimeZone::utc(),
            mailbox_data_array: MailboxDataArray(vec![
                MailboxData {
                    email: EmailAddress {
                        name: None,
                        address: "alice@test.com".into(),
                        routing_type: None,
                    },
                    attendee_type: AttendeeType::Required,
                    exclude_conflicts: None,
                },
                MailboxData {
                    email: EmailAddress {
                        name: Some("Room 1".into()),
                        address: "room1@test.com".into(),
                        routing_type: Some("SMTP".into()),
                    },
                    attendee_type: AttendeeType::Room,
                    exclude_conflicts: Some(false),
                },
            ]),
            free_busy_view_options: FreeBusyViewOptions {
                time_window: TimeWindow {
                    start_time: utc("2026-12-01T00:00:00Z"),
                    end_time: utc("2026-12-02T00:00:00Z"),
                },
                merged_free_busy_interval_in_minutes: Some(30),
                requested_view: Some(FreeBusyViewType::Detailed),
            },
        };
        let envelope = Envelope {
            headers: vec![],
            body: request,
        };

        let document = String::from_utf8(envelope.as_xml_document().unwrap()).unwrap();

        let no_change = r#"
            <t:Bias>0</t:Bias>
            <t:Time>00:00:00</t:Time>
            <t:DayOrder>1</t:DayOrder>
            <t:Month>1</t:Month>
            <t:DayOfWeek>Sunday</t:DayOfWeek>"#;
        let expected = minify_xml(&format!(
            r#"<?xml version="1.0" encoding="utf-8"?>
            <soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/" xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
            <soap:Header></soap:Header>
            <soap:Body>
            <GetUserAvailabilityRequest xmlns="http://schemas.microsoft.com/exchange/services/2006/messages">
              <t:TimeZone>
                <t:Bias>0</t:Bias>
                <t:StandardTime>{no_change}
                </t:StandardTime>
                <t:DaylightTime>{no_change}
                </t:DaylightTime>
              </t:TimeZone>
              <MailboxDataArray>
                <t:MailboxData>
                  <t:Email>
                    <t:Address>alice@test.com</t:Address>
                  </t:Email>
                  <t:AttendeeType>Required</t:AttendeeType>
                </t:MailboxData>
                <t:MailboxData>
                  <t:Email>
                    <t:Name>Room 1</t:Name>
                    <t:Address>room1@test.com</t:Address>
                    <t:RoutingType>SMTP</t:RoutingType>
                  </t:Email>
                  <t:AttendeeType>Room</t:AttendeeType>
                  <t:ExcludeConflicts>false</t:ExcludeConflicts>
                </t:MailboxData>
              </MailboxDataArray>
              <t:FreeBusyViewOptions>
                <t:TimeWindow>
                  <t:StartTime>2026-12-01T00:00:00.000000000Z</t:StartTime>
                  <t:EndTime>2026-12-02T00:00:00.000000000Z</t:EndTime>
                </t:TimeWindow>
                <t:MergedFreeBusyIntervalInMinutes>30</t:MergedFreeBusyIntervalInMinutes>
                <t:RequestedView>Detailed</t:RequestedView>
              </t:FreeBusyViewOptions>
            </GetUserAvailabilityRequest>
            </soap:Body>
            </soap:Envelope>"#
        ));

        assert_eq!(document, expected);
    }

    #[test]
    fn test_deserialize_get_user_availability_response() {
        let document = r#"<?xml version="1.0" encoding="utf-8"?>
            <s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/">
              <s:Header>
                <h:ServerVersionInfo MajorVersion="15" MinorVersion="2" MajorBuildNumber="1544" MinorBuildNumber="4" Version="V2017_07_11" xmlns:h="http://schemas.microsoft.com/exchange/services/2006/types"/>
              </s:Header>
              <s:Body>
                <GetUserAvailabilityResponse xmlns="http://schemas.microsoft.com/exchange/services/2006/messages">
                  <FreeBusyResponseArray>
                    <FreeBusyResponse>
                      <ResponseMessage ResponseClass="Success">
                        <ResponseCode>NoError</ResponseCode>
                      </ResponseMessage>
                      <FreeBusyView>
                        <FreeBusyViewType xmlns="http://schemas.microsoft.com/exchange/services/2006/types">Detailed Merged</FreeBusyViewType>
                        <MergedFreeBusy>0220</MergedFreeBusy>
                        <CalendarEventArray xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
                          <CalendarEvent>
                            <StartTime>2026-12-01T09:30:00</StartTime>
                            <EndTime>2026-12-01T10:30:00</EndTime>
                            <BusyType>Busy</BusyType>
                            <CalendarEventDetails>
                              <ID>00000000AAAA</ID>
                              <Subject>Ward round</Subject>
                              <Location>Station 4</Location>
                              <IsMeeting>true</IsMeeting>
                              <IsRecurring>true</IsRecurring>
                              <IsException>false</IsException>
                              <IsReminderSet>true</IsReminderSet>
                              <IsPrivate>false</IsPrivate>
                            </CalendarEventDetails>
                          </CalendarEvent>
                          <CalendarEvent>
                            <StartTime>2026-12-01T13:00:00</StartTime>
                            <EndTime>2026-12-01T14:00:00</EndTime>
                            <BusyType>OOF</BusyType>
                          </CalendarEvent>
                        </CalendarEventArray>
                        <WorkingHours xmlns="http://schemas.microsoft.com/exchange/services/2006/types">
                          <TimeZone>
                            <Bias>-60</Bias>
                            <StandardTime>
                              <Bias>0</Bias>
                              <Time>03:00:00</Time>
                              <DayOrder>5</DayOrder>
                              <Month>10</Month>
                              <DayOfWeek>Sunday</DayOfWeek>
                            </StandardTime>
                            <DaylightTime>
                              <Bias>-60</Bias>
                              <Time>02:00:00</Time>
                              <DayOrder>5</DayOrder>
                              <Month>3</Month>
                              <DayOfWeek>Sunday</DayOfWeek>
                            </DaylightTime>
                          </TimeZone>
                          <WorkingPeriodArray>
                            <WorkingPeriod>
                              <DayOfWeek>Monday Tuesday Wednesday Thursday Friday</DayOfWeek>
                              <StartTimeInMinutes>480</StartTimeInMinutes>
                              <EndTimeInMinutes>1020</EndTimeInMinutes>
                            </WorkingPeriod>
                          </WorkingPeriodArray>
                        </WorkingHours>
                      </FreeBusyView>
                    </FreeBusyResponse>
                    <FreeBusyResponse>
                      <ResponseMessage ResponseClass="Error">
                        <MessageText>Unable to resolve e-mail address nobody@test.com to an Active Directory object.</MessageText>
                        <ResponseCode>ErrorMailRecipientNotFound</ResponseCode>
                        <DescriptiveLinkKey>0</DescriptiveLinkKey>
                      </ResponseMessage>
                      <FreeBusyView>
                        <FreeBusyViewType xmlns="http://schemas.microsoft.com/exchange/services/2006/types">None</FreeBusyViewType>
                      </FreeBusyView>
                    </FreeBusyResponse>
                  </FreeBusyResponseArray>
                </GetUserAvailabilityResponse>
              </s:Body>
            </s:Envelope>"#;

        let envelope: Envelope<GetUserAvailabilityResponse> =
            Envelope::from_xml_document(document.as_bytes()).unwrap();

        let change = |time: &str, month| SerializableTimeZoneTime {
            bias: if month == 3 { -60 } else { 0 },
            time: time.into(),
            day_order: 5,
            month,
            day_of_week: DayOfWeek::Sunday,
            year: None,
        };
        let expected = GetUserAvailabilityResponse {
            response_messages: vec![
                ResponseClass::Success(FreeBusyView {
                    free_busy_view_type: Some("Detailed Merged".into()),
                    merged_free_busy: Some("0220".into()),
                    calendar_event_array: Some(CalendarEventArray(vec![
                        CalendarEvent {
                            start_time: local("2026-12-01T09:30:00"),
                            end_time: local("2026-12-01T10:30:00"),
                            busy_type: LegacyFreeBusyType::Busy,
                            calendar_event_details: Some(CalendarEventDetails {
                                id: Some("00000000AAAA".into()),
                                subject: Some("Ward round".into()),
                                location: Some("Station 4".into()),
                                is_meeting: true,
                                is_recurring: true,
                                is_exception: false,
                                is_reminder_set: true,
                                is_private: false,
                            }),
                        },
                        CalendarEvent {
                            start_time: local("2026-12-01T13:00:00"),
                            end_time: local("2026-12-01T14:00:00"),
                            busy_type: LegacyFreeBusyType::OOF,
                            calendar_event_details: None,
                        },
                    ])),
                    working_hours: Some(WorkingHours {
                        time_zone: SerializableTimeZone {
                            bias: -60,
                            standard_time: change("03:00:00", 10),
                            daylight_time: change("02:00:00", 3),
                        },
                        working_period_array: WorkingPeriodArray(vec![WorkingPeriod {
                            day_of_week: DaysOfWeek(vec![
                                DayOfWeek::Monday,
                                DayOfWeek::Tuesday,
                                DayOfWeek::Wednesday,
                                DayOfWeek::Thursday,
                                DayOfWeek::Friday,
                            ]),
                            start_time_in_minutes: 480,
                            end_time_in_minutes: 1020,
                        }]),
                    }),
                }),
                ResponseClass::Error(ResponseError {
                    message_text: "Unable to resolve e-mail address nobody@test.com to an Active Directory object.".into(),
                    response_code: ResponseCode::ErrorMailRecipientNotFound,
                    message_xml: None,
                }),
            ],
        };

        assert_eq!(envelope.body, expected);
    }
}
