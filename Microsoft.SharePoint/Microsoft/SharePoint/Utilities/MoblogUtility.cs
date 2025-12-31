using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Specifies enumerations for a mobile Web log site.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public static class MoblogUtility
{
	/// <summary>The post item IDURL key of the mobile Web log.</summary>
	public const string PostItemIdUrlKey = "PID";

	/// <summary>The view typeURL key of the mobile Web log.</summary>
	public const string ViewTypeUrlKey = "ViewType";

	/// <summary>The CategoryURL key of the mobile Web log.</summary>
	public const string CategoryUrlKey = "Category";

	/// <summary>The PostTitlefield name of the mobile Web log.</summary>
	public const string PostTitleStringName = "PostTitle";

	/// <summary>The NumCommentsfield name of the mobile Web log.</summary>
	public const string NumCommentsStringName = "NumComments";

	/// <summary>The PublishedDatefield name of the mobile Web log.</summary>
	public const string PublishedDateStringName = "PublishedDate";

	/// <summary>The Body field name of the mobile Web log.</summary>
	public const string BodyStringName = "Body";

	internal const string PostCategoryStringName = "PostCategory";

	internal const string AuthorStringName = "Author";

	internal const string ModifiedStringName = "Modified";

	internal const string FileLevel = "_Level";

	/// <summary>The name of the file that contains the home page of the mobile Web log.</summary>
	public const string HomePageFileName = "bloghome.aspx";

	/// <summary>The name of the file that contains the view comments page of the mobile Web log.</summary>
	public const string ViewCommentsFileName = "viewcomment.aspx";

	/// <summary>The name of the file that contains the new posts page of the mobile Web log.</summary>
	public const string NewPostsFileName = "newpost.aspx";

	/// <summary>The name of the file that contains the new comments page of the mobile Web log.</summary>
	public const string NewCommentsFileName = "newcomment.aspx";

	/// <summary>The name of the file that contains the display post item page of the mobile Web log.</summary>
	public const string DispPostsFileName = "disppost.aspx";

	internal const int AllCategoriesItemValue = -1;

	internal static int GetPostId()
	{
		string urlKey = "PID";
		return SPMobileUtility.GetUrlKeyValueAsInt(HttpContext.Current, urlKey);
	}

	internal static int GetViewType()
	{
		string urlKey = "ViewType";
		return SPMobileUtility.GetUrlKeyValueAsInt(HttpContext.Current, urlKey);
	}

	internal static string GetCategory()
	{
		string urlKey = "Category";
		string urlKeyValue = SPMobileUtility.GetUrlKeyValue(HttpContext.Current, urlKey);
		return HttpUtility.UrlDecode(urlKeyValue);
	}

	internal static string AppendPostId(string url)
	{
		if (!string.IsNullOrEmpty(url))
		{
			int postId = GetPostId();
			if (postId != -1)
			{
				string urlAppendSymbol = SPMobileUtility.GetUrlAppendSymbol(url);
				object obj = url;
				url = string.Concat(obj, urlAppendSymbol, "PID=", postId);
			}
		}
		return url;
	}

	internal static string AppendViewType(string url, bool flipViewType)
	{
		if (!string.IsNullOrEmpty(url))
		{
			int num = GetViewType();
			if (num == -1)
			{
				num = 1;
			}
			string urlAppendSymbol = SPMobileUtility.GetUrlAppendSymbol(url);
			url = url + urlAppendSymbol + "ViewType=";
			url = ((!flipViewType) ? (url + num) : ((num != 2) ? (url + 2) : (url + 1)));
		}
		return url;
	}

	internal static string AppendCategory(string url)
	{
		string category = GetCategory();
		if (!string.IsNullOrEmpty(url) && !string.IsNullOrEmpty(category))
		{
			string text = SPMobileUtility.UrlKeyValueEncode(category);
			string urlAppendSymbol = SPMobileUtility.GetUrlAppendSymbol(url);
			url = url + urlAppendSymbol + "Category=" + text;
		}
		return url;
	}

	internal static string AppendCategoryQueryString(string url, string category)
	{
		string key = "Category";
		return SPMobileUtility.AppendQueryString(url, key, category);
	}

	internal static SPList GetPostsList(SPMobileContext context)
	{
		return SPMobileUtility.GetListFromCache(context, SPListTemplateType.Posts);
	}

	internal static SPList GetCommentsList(SPMobileContext context)
	{
		return SPMobileUtility.GetListFromCache(context, SPListTemplateType.Comments);
	}

	internal static SPList GetCategoriesList(SPMobileContext context)
	{
		return SPMobileUtility.GetListFromCache(context, SPListTemplateType.Categories);
	}
}
