using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ExistingCommunitiesWebPart : ContentBySearchWebPart
{
	private const string CBSClientType = "ContentSearchExistingCommunities";

	private const string OOBCBSClientTypePropertyName = "OOBCBSClientType";

	private bool _includeSubSites;

	public override string Title
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	public override PartChromeType ChromeType
	{
		get
		{
			return PartChromeType.None;
		}
		set
		{
		}
	}

	public bool IncludeSubSites
	{
		get
		{
			return _includeSubSites;
		}
		set
		{
			_includeSubSites = value;
		}
	}

	public ExistingCommunitiesWebPart()
	{
		base.BypassCBSFeatureCheck = true;
		_includeSubSites = true;
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	private static ulong NowInTicks()
	{
		DateTime utcNow = DateTime.UtcNow;
		checked
		{
			ulong num = (ulong)utcNow.Second * 10000000;
			num += (ulong)utcNow.Minute * 600000000;
			num += (ulong)utcNow.Hour * 36000000000L;
			num += (ulong)utcNow.DayOfYear * 864000000000L;
			num += (ulong)utcNow.Year * 316224000000000L;
			if (utcNow.Month > 2 && !DateTime.IsLeapYear(utcNow.Year))
			{
				num += 864000000000L;
			}
			return num;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		if (base.DataProvider != null)
		{
			string propertyName = string.Format(CultureInfo.InvariantCulture, "[formula:((CommunityMembersCount*0.5)+CommunityTopicsCount+(CommunityRepliesCount*0.5))/(log(abs(Created-{0})+1)+log(abs(LastModifiedTime-{0})+1)+1)]", new object[1] { NowInTicks() });
			if (_includeSubSites)
			{
				base.DataProvider.QueryTemplate = "WebTemplate:Community";
			}
			else
			{
				base.DataProvider.QueryTemplate = "WebTemplate:Community AND contentclass:STS_Site";
			}
			base.DataProvider.SourceID = "8413CD39-2156-4E00-B54D-11EFD9ABDB89";
			base.DataProvider.FallbackSort = new List<ResultSort>();
			base.DataProvider.FallbackSort.Add(new ResultSort(propertyName, SortDirection.Descending));
			base.DataProvider.Properties["OOBCBSClientType"] = "ContentSearchExistingCommunities";
		}
		base.ResultsPerPage = 30;
		base.RenderTemplateId = "~sitecollection/_catalogs/masterpage/Display Templates/Search/Control_SearchResults.js";
		base.ItemTemplateId = "~sitecollection/_catalogs/masterpage/Display Templates/System/Item_CommunityPortal.js";
		base.ShowAdvancedLink = false;
		base.ShowPreferencesLink = false;
		base.ShowAlertMe = false;
		base.ShouldHideControlWhenEmpty = false;
		base.EmptyMessage = StringResourceManager.GetString(LocStringId.CommunityPortalNoCommunities);
		base.OnLoad(e);
	}

	private static void RenderTitle(HtmlTextWriter writer)
	{
		string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,CommunityPortal_WebPart_Title", null, checked((uint)CultureInfo.CurrentUICulture.LCID));
		writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-webpart-chrome-title");
		writer.RenderBeginTag(HtmlTextWriterTag.Div);
		writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-webpart-titleText-withMenu ms-webpart-titleText");
		writer.AddAttribute(HtmlTextWriterAttribute.Title, localizedString);
		writer.RenderBeginTag(HtmlTextWriterTag.H2);
		writer.Write(localizedString);
		writer.RenderEndTag();
		writer.RenderEndTag();
	}

	protected override void Render(HtmlTextWriter writer)
	{
		RenderTitle(writer);
		base.Render(writer);
	}
}
