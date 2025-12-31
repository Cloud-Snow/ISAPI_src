using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Represents a Web control for refining search results.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.  Please use Microsoft.Office.Server.Search.WebControls.PeopleRefinementWebPart instead.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RefineSearchResults : Control, INamingContainer
{
	private QueryId _QueryId;

	private string _SearchProperty = string.Empty;

	private string _Title = string.Empty;

	private uint _ValuesCount = 5u;

	private string _MoreOptionsText = string.Empty;

	private string _HideOptionsText = string.Empty;

	/// <summary>Gets or sets the query associated with the search results in the control.</summary>
	/// <returns>A value indicating the search page query that is associated with the results.</returns>
	public QueryId QueryID
	{
		get
		{
			return _QueryId;
		}
		set
		{
			_QueryId = value;
		}
	}

	/// <summary>Gets or sets the Search property associated with the control.</summary>
	/// <returns>A string containing the text of the Search property.</returns>
	public string SearchProperty
	{
		get
		{
			return _SearchProperty;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				_SearchProperty = value.ToLower();
			}
		}
	}

	/// <summary>Gets or sets the title that is displayed for the control.</summary>
	/// <returns>A string containing the text of the title.</returns>
	public string Title
	{
		get
		{
			return _Title;
		}
		set
		{
			_Title = value;
		}
	}

	/// <summary>Gets or sets the number of result values that are displayed in the control.</summary>
	/// <returns>The number of result values.</returns>
	public uint ValuesCount
	{
		get
		{
			return _ValuesCount;
		}
		set
		{
			_ValuesCount = value;
		}
	}

	/// <summary>Gets or sets the text to display for the more options link on the control. </summary>
	/// <returns>A string containing the text to display.</returns>
	public string MoreOptionsText
	{
		get
		{
			return _MoreOptionsText;
		}
		set
		{
			_MoreOptionsText = value;
		}
	}

	/// <summary>Gets or sets the text to display for the hide options link on the control. </summary>
	/// <returns>A string containing the text to display.</returns>
	public string HideOptionsText
	{
		get
		{
			return _HideOptionsText;
		}
		set
		{
			_HideOptionsText = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.RefineSearchResults" /> class.</summary>
	public RefineSearchResults()
	{
		_Title = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.RefineSearchResults_Title);
		_MoreOptionsText = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.RefineSearchResults_MoreOptions);
		_HideOptionsText = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.RefineSearchResults_HideOptions);
	}
}
