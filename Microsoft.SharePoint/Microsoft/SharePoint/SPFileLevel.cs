using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the level of publication for a document.</summary>
[ClientCallableType(Name = "FileLevel", ServerTypeId = "0d15651c-56c0-4c6a-8c86-555d0187e6f9")]
[SubsetCallableType]
public enum SPFileLevel : byte
{
	/// <summary>The document is published. Value=1.</summary>
	Published = 1,
	/// <summary>The document is a draft. Value=2.</summary>
	Draft = 2,
	/// <summary>The document is checked out. Value=255.</summary>
	Checkout = byte.MaxValue
}
