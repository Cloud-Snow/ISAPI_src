using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a ranking parameter used for rank computation in Enterprise Search in Microsoft Office SharePoint Server 2007.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RankingParameter
{
	private string _name;

	private float _value;

	private RankParamCollection parent;

	/// <summary>Gets the name of the ranking parameter.</summary>
	/// <returns>A string that contains the name. </returns>
	public string Name => _name;

	/// <summary>Gets or sets the ranking parameter value.</summary>
	/// <returns>A floating-point number that specifies the parameter value.</returns>
	public float Value
	{
		get
		{
			return _value;
		}
		set
		{
			_value = value;
			parent.parent.UpdateRankingParameter(_name, _value);
		}
	}

	internal RankingParameter(RankParamCollection parent, string name, float value)
	{
		this.parent = parent;
		_name = name.ToLowerInvariant();
		_value = value;
	}
}
