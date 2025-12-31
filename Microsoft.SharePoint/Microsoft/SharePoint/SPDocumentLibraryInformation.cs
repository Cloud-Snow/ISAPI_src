using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "FB3DDD20-725D-4C42-8C72-34C5EFC2A0B4", Name = "DocumentLibraryInformation", ValueObject = true)]
internal sealed class SPDocumentLibraryInformation
{
	private string m_title;

	private string m_serverRelativeUrl;

	private string m_internalName;

	private DateTime m_modified;

	private string m_modifiedFriendlyDisplay;

	[ClientCallableProperty]
	public string Title => m_title;

	[ClientCallableProperty]
	public string ServerRelativeUrl => m_serverRelativeUrl;

	public string InternalName => m_internalName;

	[ClientCallableProperty]
	public DateTime Modified => m_modified;

	[ClientCallableProperty]
	public string ModifiedFriendlyDisplay => m_modifiedFriendlyDisplay;

	internal SPDocumentLibraryInformation(string title, string serverRelativeUrl, string internalName, DateTime modified, string modifiedFriendlyDisplay)
	{
		m_title = title;
		m_serverRelativeUrl = serverRelativeUrl;
		m_internalName = internalName;
		m_modified = modified;
		m_modifiedFriendlyDisplay = modifiedFriendlyDisplay;
	}
}
