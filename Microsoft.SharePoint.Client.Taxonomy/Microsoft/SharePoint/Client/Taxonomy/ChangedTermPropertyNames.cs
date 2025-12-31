using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[EditorBrowsable(EditorBrowsableState.Never)]
public static class ChangedTermPropertyNames
{
	public const string ChangedCustomProperties = "ChangedCustomProperties";

	public const string ChangedLocalCustomProperties = "ChangedLocalCustomProperties";

	public const string GroupId = "GroupId";

	public const string LcidsForChangedDescriptions = "LcidsForChangedDescriptions";

	public const string LcidsForChangedLabels = "LcidsForChangedLabels";

	public const string TermSetId = "TermSetId";
}
