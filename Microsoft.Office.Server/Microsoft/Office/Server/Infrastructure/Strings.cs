using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Infrastructure;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Strings
{
	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class LengthRestrictions
	{
		/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
		public class Categories
		{
			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Title = 100;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Description = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int OverrideUrl = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int SmallIconUrl = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int LargeIconUrl = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int ContactName = 120;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int ContactEmail = 150;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int ContactImageUrl = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Synonym = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public Categories()
			{
			}
		}

		/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
		public class Listings
		{
			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Title = 100;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int GroupTitle = 100;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Description = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Url = 2048;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int PersonEmail = 150;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int PersonPreferredName = 150;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int SmallIconUrl = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int LargeIconUrl = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public Listings()
			{
			}
		}

		/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
		public class InputField
		{
			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Date = 30;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Integer = 11;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int GenericSmall = 100;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int GenericMedium = 500;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int GenericLarge = 1000;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int GenericHuge = 2048;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public InputField()
			{
			}
		}

		/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
		public class PortalProperties
		{
			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Title = 80;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int Description = 200;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int TeamServicesURL = 260;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int PersonalSitesAdminVServer = 128;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const int PersonalSitesURL = 220;

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public PortalProperties()
			{
			}
		}

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public LengthRestrictions()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class ImageFileNames
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Empty = "empty.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Blank = "blank.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Transparent = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string LargeError = "crit_32.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SmallError = "crit_16.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Warning = "errlg.GIF";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ReturnToSiteLeftArrow = "leftarro.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ControlPanelItemBullet = "rect.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListBullet = "lstbulet.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuNew = "newitem.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuEdit = "edititem.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuDelete = "delitem.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuMakeBestBet = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuRemoveBestBet = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuApprove = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuReject = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuMakePending = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuArchive = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuPreview = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuMove = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingMenuPin = "trans.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string DefaultSiteLogoUrl = "sitelogo.gif";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public ImageFileNames()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class SiteFileNames
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string TextListingViewerPage = "txtlstvw.aspx";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string EditListingPage = "speditlisting.aspx";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string EditCategoryPage = "speditcategory.aspx";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string MoveListingPage = "spmovelisting.aspx";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ProxyPage = "proxy.aspx";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string DefaultTeamSitesCreationUrl = "scsignup.aspx";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public SiteFileNames()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class QueryStringParameters
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string AccountName = "AccountName";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Source = "Source";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string CategoryID = "CatID";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingID = "LstID";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string AnchorCategoryID = "AnchorID";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Mode = "Mode";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ExpandLevel = "ExpandLevel";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ConsoleView = "ConsoleView";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string PageView = "PageView";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SelectedCategories = "SelectedCategories";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string MultiSelect = "MultiSelect";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string View = "View";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ReturnToCategory = "RetToCat";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Url = "Url";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string PreSetBestBet = "PreSetBestBet";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string UniqueID = "UniqueID";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Data = "Data";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string PortalName = "PortalName";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string PortalUrl = "PortalUrl";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Public = "Public";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SiteTitle = "Title";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SiteDescription = "Description";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ReturnUrl = "ReturnUrl";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SiteUrl = "SiteUrl";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingTitle = "ListingTitle";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingUrl = "ListingUrl";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListingDescription = "ListingDescription";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListTitle = "ListTitle";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListViewUrl = "ListViewUrl";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListDescription = "ListDescription";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListParseUrl = "pu";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string BaseType = "BaseType";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string IconUrl = "IconUrl";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ServerTemplate = "ServerTemplate";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ErrorText = "ErrorText";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string LastModified = "LastMod";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SearchString = "SearchString";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ProxyCmd = "ProxyCmd";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Operation = "op";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string Page = "Page";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListItemID = "ID";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string CreateBlog = "Blog";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string MySiteView = "MySiteView";

		public const string ApplicationId = "ApplicationID";

		public const string ProfileType = "ProfileType";

		public const string ProfileSubtype = "ProfileSubtypeType";

		public const string ProfileSettingQuery = "Section";

		public const string LinksType = "LinksType";

		public const string CreateQuickLinkOnPageLoad = "CreateQuickLinkOnPageLoad";

		public const string NewsFeedPreferences = "NewsFeedPreferences";

		public const string Keywords = "Keywords";

		public const string Interests = "Interests";

		public const string ServerId = "ServerId";

		public const string ProfileSynchronizationServiceInstanceId = "ProfileSynchronizationServiceInstanceId";

		public const string FollowedContent = "FollowedContent";

		public const string FollowedContent_ItemLink = "ItemLink";

		public const string FollowedContent_LibraryLink = "LibraryLink";

		public const string FollowedContent_SiteId = "SiteId";

		public const string FollowedContent_WebId = "WebId";

		public const string FollowedContent_ListId = "ListId";

		public const string FollowedContent_ItemId = "ItemId";

		public const string MySiteRedirect = "MySiteRedirect";

		public const string HybridProfile_Sid = "Sid";

		public const string HybridProfile_UserPrincipalName = "UPN";

		public const string HybridProfile_Email = "Email";

		public const string HybridProfile_SipAddress = "SipAddress";

		public const string HybridProfile_SourceVersion = "SourceVersion";

		public const string NoRedirect = "NoRedirect";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public QueryStringParameters()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class QueryStringValues
	{
		/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
		public class Mode
		{
			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const string Edit = "Edit";

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public const string View = "View";

			/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
			public Mode()
			{
			}
		}

		public class ProfileType
		{
			public const string User = "User";

			[Obsolete("This field is no longer supported.")]
			public const string Organization = "Organization";

			public ProfileType()
			{
			}
		}

		public class NoRedirect
		{
			public const string Yes = "Yes";
		}

		public class HybridProfileSourceVersion
		{
			public const string SP15 = "SP15";

			public const string SP16 = "SP16";
		}

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public QueryStringValues()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class HttpContextItems
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string HiddenDataAccessObject = "HiddenDataAccessObject";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string IsRenderingDesignTime = "IsRenderingDesignTime";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public HttpContextItems()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class InputFormCssClassNames
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string NarrowTextField = "ms-input";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string WideTextField = "ms-long";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string DropDownList = "ms-long";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ListBox = "ms-long";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string InputFormButtonAtBottom = "";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public InputFormCssClassNames()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class JScript
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string HrefPlaceHolder = "#";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public JScript()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class JScriptOnClickHandlers
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string HelpLinkOnClick = "window.open('{0}','STSHELP','scrollbars=yes,resizable=yes,fullscreen=no,channelmode=no,status=no,toolbar=no,menubar=no,location=no,directories=no,width=200,height=571')";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public JScriptOnClickHandlers()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class IndexScopes
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string DefaultIndex = "$$$default$$$";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public IndexScopes()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class DefaultIconSize
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SmallIcon = "16px";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string LargeIcon = "32px";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public DefaultIconSize()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class CookieKeys
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string LastVisitedSitePage = "SPSLastVisitedSitePage";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string LastVisitedCatID = "SPSLastVisitedCatID";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public CookieKeys()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class ProxyCommand
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string RenderOneCategory = "OneCat";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string RenderOneCategoryAsXml = "OneCatAsXml";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string RenderActionMenu = "ActionMenu";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public ProxyCommand()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class RegexStringValidation
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string InvalidUserNameChars = "/\\\\:\\[\\]|<>+=;,?*\"@";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string InvalidDomainNameChars = "/\\\\:\\[\\]|<>+=;,?*\"@()~!#$%\\^&";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string InvalidNTUserNameChars = "/\\\\:\\[\\]|<>+=;,?*\"@\\s";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string InvalidPortalDisplayNameChars = "<>";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string InvalidPortalNameChars = "\\\\/:*?\"<>|";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string ValidServerNameChars = "-a-zA-Z0-9_";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string EmailPattern = "\r\n\t\t\t\t\t#start of string\r\n\t\t\t\t\t^\r\n\t\t\t\t\t#email must be in <username>@<server>.<domain> or <username>@<server> form\r\n\t\t\t\t\t(\r\n\t\t\t\t\t\t#<username>@<server>.<domain> form\r\n\t\t\t\t\t\t((?<username>[^@]+)@(?<server>[^.@]+)\\.(?<domain>[^@]+))\r\n\t\t\t\t\t\t#or\r\n\t\t\t\t\t\t|\r\n\t\t\t\t\t\t#<username>@<server> form\r\n\t\t\t\t\t\t((?<username>[^@]+)@(?<server>[^.@]+))\r\n\t\t\t\t\t)\r\n\t\t\t\t\t#end of string\r\n\t\t\t\t\t$";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string NtDomainNameUserNamePattern = "\r\n\t\t\t\t\t#start of string\r\n\t\t\t\t\t^\r\n\t\t\t\t\t#must be in <domain>\\<username> form\r\n\t\t\t\t\t(?<domain>[^\\\\]+)\\\\(?<username>[^\\\\]+)\r\n\t\t\t\t\t#end of string\r\n\t\t\t\t\t$";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SQLServerNamePattern = "\r\n\t\t\t\t\t#start of string\r\n\t\t\t\t\t^\r\n\t\t\t\t\t#must be in <server>\\<sqlinstance> or <server> form\r\n\t\t\t\t\t(\r\n\t\t\t\t\t\t#<server>\\<sqlinstance> form\r\n\t\t\t\t\t\t((?<server>[^\\\\]+)\\\\(?<sqlinstance>[^\\\\]+))\r\n\t\t\t\t\t\t#or \r\n\t\t\t\t\t\t|\r\n\t\t\t\t\t\t# <server> form\r\n\t\t\t\t\t\t(?<server>[^\\\\]+)\r\n\t\t\t\t\t)\r\n\t\t\t\t\t#end of string\r\n\t\t\t\t\t$";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string UrlMappingNamePattern = "\r\n\t\t\t\t\t(\r\n\t\t\t\t\t\t#non-space characters followed by spaces\r\n\t\t\t\t\t\t(?<server>\\S+)\\s+\r\n\t\t\t\t\t\t#or\r\n\t\t\t\t\t\t|\r\n\t\t\t\t\t\t#non-sapce characters followed by end of string\r\n\t\t\t\t\t\t(?<server>\\S+)$\r\n\t\t\t\t\t)";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public RegexStringValidation()
		{
		}
	}

	/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
	public class PortalTemplates
	{
		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPS = "SPS";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSPERS = "SPSPERS";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSMSITE = "SPSMSITE";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSTOC = "SPSTOC";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSTOPIC = "SPSTOPIC";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSNEWS = "SPSNEWS";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSNHOME = "SPSNHOME";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSSITES = "SPSSITES";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSBWEB = "SPSBWEB";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSCOMMU = "SPSCOMMU";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSInheritParent = "SPSInheritParent";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public const string SPSMSITEHOST = "SPSMSITEHOST";

		/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
		public PortalTemplates()
		{
		}
	}

	private Strings()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="strOrg"></param>
	/// <param name="nLength"></param>
	public static string Truncate(string strOrg, int nLength)
	{
		if (strOrg == null)
		{
			return strOrg;
		}
		if (strOrg.Length > nLength)
		{
			strOrg = strOrg.Substring(0, nLength);
		}
		return strOrg;
	}
}
