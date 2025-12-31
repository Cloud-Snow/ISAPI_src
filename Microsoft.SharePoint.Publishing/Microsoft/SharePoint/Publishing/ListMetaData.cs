using System;

namespace Microsoft.SharePoint.Publishing;

internal class ListMetaData
{
	private bool anonymousAccessEnabled;

	private DraftVisibilityType draftVisibility;

	public bool AnonymousAccessEnabled
	{
		get
		{
			return anonymousAccessEnabled;
		}
		set
		{
			anonymousAccessEnabled = value;
		}
	}

	public DraftVisibilityType DraftVisibility
	{
		get
		{
			return draftVisibility;
		}
		set
		{
			draftVisibility = value;
		}
	}

	public Guid RoleAssignmentId { internal get; set; }
}
