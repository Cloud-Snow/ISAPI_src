using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the internal access control provider interface.</summary>
public interface IAccessControlledMetadataObject : IMetadataObject, IMetadataStruct
{
	/// <summary>Retrieves the access control list (ACL) for this object.</summary>
	/// <returns>The ACL object.</returns>
	IAccessControlList GetAccessControlList();
}
