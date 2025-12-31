using System.Collections.Generic;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

internal static class SearchPropertyNames
{
	public const string Path = "Path";

	public const string DocId = "DocId";

	public const string ClassificationConfidence = "SensitiveMatchConfidence";

	public const string ClassificationCount = "SensitiveMatchCount";

	public const string ClassificationType = "ClassificationType";

	public const string ViewableByExternalUsers = "ViewableByExternalUsers";

	public const string SiteId = "SiteID";

	public const string SiteGroup = "SiteGroup";

	public const string UniqueId = "UniqueId";

	public const string ContentClass = "ContentClass";

	public static HashSet<string> DefaultProperties = new HashSet<string> { "Path", "DocId", "SiteID", "SiteGroup", "ViewableByExternalUsers", "UniqueId", "ContentClass" };
}
