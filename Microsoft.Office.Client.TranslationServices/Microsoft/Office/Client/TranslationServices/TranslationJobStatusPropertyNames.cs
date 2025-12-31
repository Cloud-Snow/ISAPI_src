using System.ComponentModel;

namespace Microsoft.Office.Client.TranslationServices;

[EditorBrowsable(EditorBrowsableState.Never)]
public static class TranslationJobStatusPropertyNames
{
	public const string Canceled = "Canceled";

	public const string Count = "Count";

	public const string Failed = "Failed";

	public const string InProgress = "InProgress";

	public const string Name = "Name";

	public const string NotStarted = "NotStarted";

	public const string Succeeded = "Succeeded";
}
