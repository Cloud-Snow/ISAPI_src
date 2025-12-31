namespace Microsoft.SharePoint.Meetings;

/// <summary>Defines the template types for the lists in a Meeting Workspace site.</summary>
public enum MeetingListTemplateType
{
	/// <summary>Specifies the template for the list that displays the meeting start date.</summary>
	MeetingStart = 200,
	/// <summary>Specifies the template for the list that displays the meeting events.</summary>
	MeetingEvents = 200,
	/// <summary>Specifies the template for the list that displays the agenda of the meeting.</summary>
	MeetingAgenda = 201,
	/// <summary>Specifies the template for the list that displays the attendees of the meeting.</summary>
	MeetingAttendees = 202,
	/// <summary>Specifies the template for the list that displays the meeting workspace pages.</summary>
	MeetingWorkspacePages = 212,
	/// <summary>Specifies the template for the list that displays the meeting decisions.</summary>
	MeetingDecisions = 204,
	/// <summary>Specifies the template for the list that displays the meeting objectives.</summary>
	MeetingObjectives = 207,
	/// <summary>Specifies the template for the list that displays the  meeting text box.</summary>
	MeetingTextbox = 210,
	/// <summary>Specifies the template for the list that displays the things to bring for the meeting.</summary>
	MeetingThingsToBring = 211,
	/// <summary>Specifies the template for the list that displays the meeting end date.</summary>
	MeetingEnd = 212,
	/// <summary>Specifies the template for the list that displays the meeting results.</summary>
	MeetingMax = 299
}
