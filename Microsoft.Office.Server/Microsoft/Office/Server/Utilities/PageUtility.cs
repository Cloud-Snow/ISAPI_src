using System;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Utilities;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class PageUtility
{
	private const string propNamePagesListName = "__PagesListName";

	private const string PropNamePagesListId = "__PagesListId";

	public static SPControlMode FormContextMode
	{
		get
		{
			SPContext context = SPContext.GetContext(HttpContext.Current);
			if (context != null && context.FormContext != null)
			{
				return context.FormContext.FormMode;
			}
			return SPControlMode.Invalid;
		}
		set
		{
			SPContext context = SPContext.GetContext(HttpContext.Current);
			SPControlMode formMode = context.FormContext.FormMode;
			if (value != SPControlMode.Invalid)
			{
				ULS.SendTraceTag(929462835u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Setting [{0}] as the FormContext.FormMode for the current page", value.ToString());
				context.FormContext.FormMode = value;
			}
			else if (formMode != value)
			{
				ULS.SendTraceTag(929462836u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "WARNING: Cannot change FormContext.FormMode to [{0}] because it is already set to [{1}]", value.ToString(), formMode.ToString());
			}
		}
	}

	public static string PropNamePagesListName => "__PagesListName";

	public static string DefaultPagesListName => SPUtility.GetLocalizedString("$Resources:osrvcore,List_Pages_UrlName;", null, checked((uint)Thread.CurrentThread.CurrentUICulture.LCID));

	private PageUtility()
	{
	}

	public static bool IsPageCurrentlyInSomeEditMode(Page page)
	{
		if (GetContextualControlMode(page) != SPControlMode.Edit)
		{
			return FormContextMode == SPControlMode.Edit;
		}
		return true;
	}

	public static SPControlMode GetContextualControlMode(Page currentPage)
	{
		SPControlMode result = SPControlMode.Display;
		if (currentPage == null)
		{
			ULS.SendTraceTag(929462832u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ConsoleUtilies.GetContextualControlMode had no currentPage so the current SPWebPartManager mode cannot be retrieved.");
		}
		else if (WebPartManager.GetCurrentWebPartManager(currentPage) is SPWebPartManager sPWebPartManager)
		{
			try
			{
				WebPartDisplayMode displayMode = sPWebPartManager.GetDisplayMode();
				if (displayMode != null && displayMode.AllowPageDesign)
				{
					result = SPControlMode.Edit;
				}
			}
			catch (SPException ex)
			{
				result = SPControlMode.Display;
				ULS.SendExceptionTag(929462833u, ULSCat.msoulscat_CMS_Publishing, ex, "Exception getting DisplayMode from SPWebPartManager");
			}
			catch (NullReferenceException ex2)
			{
				result = SPControlMode.Display;
				ULS.SendExceptionTag(929462834u, ULSCat.msoulscat_CMS_Publishing, ex2, "Exception getting DisplayMode from SPWebPartManager");
			}
		}
		return result;
	}

	public static string GetPagesListName(SPWeb web)
	{
		CommonUtility.ConfirmNotNull(web, "web");
		if (!web.Properties.ContainsKey("__PagesListName"))
		{
			if (web.AllProperties.ContainsKey("__PagesListId"))
			{
				string text = web.AllProperties["__PagesListId"] as string;
				if (!string.IsNullOrEmpty(text))
				{
					SPList sPList = null;
					try
					{
						sPList = web.Lists[new Guid(text)];
					}
					catch (SPException ex)
					{
						ULS.SendTraceTag(3699270u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "Pages list:'{0}', does not exist in web:'{1}'. Exception:'{2}'", text, web.ID, ex);
					}
					if (sPList != null && sPList.RootFolder != null)
					{
						string name = sPList.RootFolder.Name;
						web.Properties["__PagesListName"] = name;
						return name;
					}
				}
			}
			return SPUtility.GetLocalizedString("$Resources:osrvcore,List_Pages_UrlName;", null, web.Language);
		}
		return web.Properties["__PagesListName"].ToString();
	}

	public static void SetPagesListName(SPWeb web, string name)
	{
		CommonUtility.ConfirmNotNull(web, "web");
		CommonUtility.ConfirmNotNull(name, "name");
		web.Properties["__PagesListName"] = name;
	}
}
