using System.Security.Permissions;
using Microsoft.SharePoint.JsonUtilities;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.JSGrid;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CellStyle : IJsonSerializable
{
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string Font { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string FontSize { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string FontWeight { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string FontStyle { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string TextColor { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string BackgroundColor { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string TextAlign { get; set; }

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	/// <param name="s"></param>
	public string ToJson(Serializer s)
	{
		return JsonUtility.SerializeToJsonFromProperties(s, this);
	}

	public CellStyle()
	{
	}
}
