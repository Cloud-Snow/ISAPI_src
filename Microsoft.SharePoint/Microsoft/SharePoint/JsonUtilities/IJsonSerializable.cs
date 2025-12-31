using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JsonUtilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IJsonSerializable
{
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	string ToJson(Serializer s);
}
