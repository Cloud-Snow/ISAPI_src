using System;

namespace Microsoft.SharePoint.Publishing.WebControls;

internal class CachedConsoleXml
{
	private string minorVersionXml;

	private string majorVersionXml;

	private int checkoutUserId;

	private DraftVisibilityType draftVisibilityType;

	private Guid scopeId;

	internal string MinorVersionXml => minorVersionXml;

	internal string MajorVersionXml => majorVersionXml;

	internal int CheckoutUserId => checkoutUserId;

	internal Guid ScopeId => scopeId;

	internal DraftVisibilityType DraftVersionVisibility => draftVisibilityType;

	private CachedConsoleXml()
	{
	}

	internal CachedConsoleXml(string minorVersionXml, string majorVersionXml, int checkoutUserId, DraftVisibilityType draftVisibilityType, Guid scopeId)
	{
		this.minorVersionXml = minorVersionXml;
		this.majorVersionXml = majorVersionXml;
		this.checkoutUserId = checkoutUserId;
		this.draftVisibilityType = draftVisibilityType;
		this.scopeId = scopeId;
	}
}
