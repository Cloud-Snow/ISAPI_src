using System.Diagnostics;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[DebuggerDisplay("FieldKey = {FieldKey}, DataValue = {DataValue}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class GroupBy
{
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string FieldKey { get; set; }

	/// <returns>Returns <see cref="T:System.Object" />.</returns>
	public object DataValue { get; set; }

	/// <param name="fieldKey"></param>
	/// <param name="dataValue"></param>
	public GroupBy(string fieldKey, object dataValue)
	{
		FieldKey = fieldKey;
		DataValue = dataValue;
	}
}
