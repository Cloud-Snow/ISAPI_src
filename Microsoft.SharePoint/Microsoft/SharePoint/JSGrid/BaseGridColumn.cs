using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseGridColumn : IJsonSerializable
{
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ColumnKey { get; set; }

	/// <returns>Returns <see cref="T:System.Collections.Generic.IEnumerable`1" />.</returns>
	public abstract IEnumerable<string> FieldKeys { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string Name { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ImgSrc { get; set; }

	public string ImgRawSrc { get; set; }

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int Width { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	public string ToJson(Serializer s)
	{
		return JsonUtility.SerializeToJsonFromProperties(s, this);
	}

	protected BaseGridColumn()
	{
	}
}
