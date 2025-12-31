using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(Name = "FolderEntityData", ServerTypeId = "{0ffbd1db-e28a-42aa-a6ba-ccf4f2626a6b}", ClientLibraryTargets = (ClientLibraryTargets.JavaScript | ClientLibraryTargets.IntrinsicRESTful), ValueObject = true)]
internal class SPFolderEntityData
{
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string ServerRelativeUrl { get; set; }

	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public bool Overwrite { get; set; }
}
