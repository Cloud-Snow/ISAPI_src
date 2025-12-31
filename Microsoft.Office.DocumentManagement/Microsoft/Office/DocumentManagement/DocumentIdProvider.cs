using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.DocumentManagement;

/// <summary>Represents a custom provider of <see cref="T:Microsoft.Office.DocumentManagement.DocumentId" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class DocumentIdProvider
{
	public abstract bool DoCustomSearchBeforeDefaultSearch { get; }

	/// <summary>Creates a new instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocumentId" /> object.</summary>
	/// <param name="listItem"></param>
	public abstract string GenerateDocumentId(SPListItem listItem);

	/// <param name="site"></param>
	public abstract string GetSampleDocumentIdText(SPSite site);

	/// <param name="site"></param>
	/// <param name="documentId"></param>
	public abstract string[] GetDocumentUrlsById(SPSite site, string documentId);

	/// <summary>Creates an instance of a <see cref="T:Microsoft.Office.DocumentManagement.DocumentIdProvider" /> object.</summary>
	protected DocumentIdProvider()
	{
	}
}
