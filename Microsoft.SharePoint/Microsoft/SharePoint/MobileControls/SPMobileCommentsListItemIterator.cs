using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a list of comments on a mobile blog site that are returned by a query. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileCommentsListItemIterator : SPMobileListItemIterator
{
	/// <summary>Gets the name of the default template for the list of comments. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the list's default template.</returns>
	public override string DefaultTemplateName => "MobileCommentsListItemIterator";

	internal override SPQuery ListItemQuery
	{
		get
		{
			SPQuery sPQuery = new SPQuery();
			sPQuery.Query = QueryString;
			sPQuery.RowLimit = (uint)base.RowLimit;
			sPQuery.ViewFields = "<FieldRef Name=\"PostTitle\"/><FieldRef Name=\"Body\"/><FieldRef Name=\"Author\"/><FieldRef Name=\"Modified\"/><FieldRef Name=\"Title\"/>";
			return sPQuery;
		}
	}

	internal string TargetPostTitle
	{
		get
		{
			SPList postsList = MoblogUtility.GetPostsList(MobileContext);
			int postId = MoblogUtility.GetPostId();
			if (postsList != null && postId != -1)
			{
				try
				{
					SPListItem itemByIdSelectedFields = postsList.GetItemByIdSelectedFields(postId, "Title");
					return itemByIdSelectedFields.Title;
				}
				catch (ArgumentException)
				{
				}
			}
			return string.Empty;
		}
	}

	/// <summary>Gets the query that determines which list items are rendered.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the Collaborative Application Markup Language (CAML) query. The default is to query for all comments about the post. </returns>
	public override string QueryString => "<OrderBy><FieldRef Name='Modified' Ascending='FALSE' /></OrderBy><Where><Eq><FieldRef Name='PostTitle' /><Value Type='Text'>" + SPHttpUtility.HtmlEncode(TargetPostTitle) + "</Value></Eq></Where>";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCommentsListItemIterator" /> class. </summary>
	public SPMobileCommentsListItemIterator()
	{
	}
}
