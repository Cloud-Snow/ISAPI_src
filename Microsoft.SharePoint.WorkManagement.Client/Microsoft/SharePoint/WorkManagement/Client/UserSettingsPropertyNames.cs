using System.ComponentModel;

namespace Microsoft.SharePoint.WorkManagement.Client;

[EditorBrowsable(EditorBrowsableState.Never)]
public static class UserSettingsPropertyNames
{
	public const string DaysAfterCurrentDateTimelineEnds = "DaysAfterCurrentDateTimelineEnds";

	public const string DaysATaskIsConsideredNewTask = "DaysATaskIsConsideredNewTask";

	public const string DaysBeforeCurrentDateTimelineStarts = "DaysBeforeCurrentDateTimelineStarts";

	public const string ImportantLocationIds = "ImportantLocationIds";

	public const string ImportantTasksLimit = "ImportantTasksLimit";

	public const string InactiveMonthsBeforeLocationExpiration = "InactiveMonthsBeforeLocationExpiration";

	public const string LateTasksLimit = "LateTasksLimit";

	public const string OldTasksLimit = "OldTasksLimit";

	public const string UpcomingTasksLimit = "UpcomingTasksLimit";
}
