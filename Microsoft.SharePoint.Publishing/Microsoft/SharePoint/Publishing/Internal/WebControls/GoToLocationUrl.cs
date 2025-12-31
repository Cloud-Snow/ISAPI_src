using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class GoToLocationUrl : WebControl, INamingContainer, IPostBackEventHandler, ICompositeInputControl
{
	public delegate void GoToEventHandler(object sender, SMGoToEventArgs e);

	private ObjectSerializer currentObject;

	private static readonly object EventGoTo = new object();

	private string originalLocationUrl;

	protected InputFormTextBox assetLocationUrlTextBox;

	protected HyperLink linkForGoButton;

	internal ObjectSerializer CurrentObject
	{
		get
		{
			if (currentObject == null && !string.IsNullOrEmpty(LocationUrl))
			{
				currentObject = GetObjectFromUrl(LocationUrl);
			}
			return currentObject;
		}
	}

	public string LocationUrl
	{
		get
		{
			EnsureChildControls();
			return assetLocationUrlTextBox.Text;
		}
		set
		{
			EnsureChildControls();
			currentObject = null;
			assetLocationUrlTextBox.Text = value;
		}
	}

	internal string OriginalRequestLocationUrl
	{
		get
		{
			if (string.IsNullOrEmpty(originalLocationUrl))
			{
				originalLocationUrl = LocationUrl;
			}
			return originalLocationUrl;
		}
	}

	public string CssTextBox
	{
		get
		{
			EnsureChildControls();
			return assetLocationUrlTextBox.CssClass;
		}
		set
		{
			EnsureChildControls();
			assetLocationUrlTextBox.CssClass = value;
		}
	}

	public Control PrimaryInputControl
	{
		get
		{
			EnsureChildControls();
			return assetLocationUrlTextBox;
		}
	}

	internal static string[] ValidInitialStringsForUrls => new string[14]
	{
		"http://", "https://", "file://", "file:\\\\", "ftp://", "mailto:", "msn:", "news:", "nntp:", "pnm://",
		"mms://", "outlook:", "#", "/"
	};

	public event GoToEventHandler GoTo
	{
		add
		{
			base.Events.AddHandler(EventGoTo, value);
		}
		remove
		{
			base.Events.RemoveHandler(EventGoTo, value);
		}
	}

	internal void SetCurrentObject(ObjectSerializer newCurrentObject)
	{
		if (newCurrentObject != null)
		{
			string navLink = SmtUrlGenerator.GetNavLink(newCurrentObject);
			originalLocationUrl = LocationUrl;
			LocationUrl = navLink;
			ULS.SendTraceTag(913274742u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GoToLocationUrl.SetCurrentObject: Setting current object for LocationUrl to: {0} [{1}]", newCurrentObject.Id, navLink);
			currentObject = newCurrentObject;
		}
	}

	private void raiseGoTo(SMGoToEventArgs e)
	{
		((GoToEventHandler)base.Events[EventGoTo])?.Invoke(this, e);
	}

	protected override void CreateChildControls()
	{
		assetLocationUrlTextBox = new InputFormTextBox();
		assetLocationUrlTextBox.ID = "LocationUrl";
		assetLocationUrlTextBox.CssClass = "ms-input";
		assetLocationUrlTextBox.Attributes["dir"] = "ltr";
		assetLocationUrlTextBox.Columns = 65;
		assetLocationUrlTextBox.ToolTip = string.Empty;
		assetLocationUrlTextBox.AccessKey = Resources.GetString("AssetPickerGotoLocationTextBoxAccessKey");
		Controls.Add(assetLocationUrlTextBox);
		linkForGoButton = new HyperLink();
		Image image = new Image();
		image.AlternateText = Resources.GetString("AssetPikcerGotoLocationButtonTooltip");
		if (string.Compare(SPResource.GetString("DirectionDirValue"), "rtl", StringComparison.OrdinalIgnoreCase) == 0)
		{
			image.ImageUrl = ((SPUtility.ContextCompatibilityLevel < 15) ? "/_layouts/images/icongo01RTL.gif" : SPUrlUtility.CombineUrl(CommonUtilities.EnsureUrlStartsWithSlash(SPUtility.ContextLayoutsFolder), "images/apgotoRTL.png"));
		}
		else
		{
			image.ImageUrl = ((SPUtility.ContextCompatibilityLevel < 15) ? "/_layouts/images/icongo01.gif" : SPUrlUtility.CombineUrl(CommonUtilities.EnsureUrlStartsWithSlash(SPUtility.ContextLayoutsFolder), "images/apgoto.png"));
		}
		image.ImageAlign = ImageAlign.AbsMiddle;
		image.Style.Add(HtmlTextWriterStyle.MarginLeft, "5px");
		Controls.Add(linkForGoButton);
		linkForGoButton.Controls.Add(image);
		base.CreateChildControls();
	}

	private string PostBackEventForGoToAction()
	{
		string format = "APD_GoToUrlHook('{0}'); ";
		return string.Format(CultureInfo.InvariantCulture, format, new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(Page.ClientScript.GetPostBackEventReference(this, "GoToUrl")) });
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		CssRegistration.Register("Themable/portal.css");
		EnsureChildControls();
		assetLocationUrlTextBox.Attributes["onkeydown"] = "if(event.keyCode == 13) { " + PostBackEventForGoToAction() + "; }";
		linkForGoButton.NavigateUrl = string.Format(CultureInfo.InvariantCulture, "javascript:{0}", new object[1] { PostBackEventForGoToAction() });
	}

	public void RaisePostBackEvent(string eventArgument)
	{
		ULS.SendTraceTag(895759154u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GoToLocationUrl.RaisePostBackEvent start with event arg: '{0}'", eventArgument);
		SetCurrentObject(GetObjectFromUrl(assetLocationUrlTextBox.Text));
		if (currentObject != null)
		{
			SMGoToEventArgs e = new SMGoToEventArgs(CurrentObject.Id);
			e.TargetUrl = assetLocationUrlTextBox.Text;
			raiseGoTo(e);
			ULS.SendTraceTag(913274743u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GoToLocationUrl.RaisePostBackEvent GoTo '{0}' for object '{1}'", e.TargetUrl, CurrentObject.Id);
		}
		else
		{
			ULS.SendTraceTag(913274744u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GoToLocationUrl.RaisePostBackEvent could not go to an object for the URL in the AssetPicker: {0}", assetLocationUrlTextBox.Text);
			SMGoToEventArgs e2 = new SMGoToEventArgs(string.Empty);
			e2.TargetUrl = assetLocationUrlTextBox.Text;
			raiseGoTo(e2);
		}
		ULS.SendTraceTag(895759155u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GoToLocationUrl.RaisePostBackEvent finished");
	}

	internal static bool IsInternalUrlFragment(string urlToTest)
	{
		if (!string.IsNullOrEmpty(urlToTest))
		{
			return urlToTest.StartsWith("#", StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	internal static bool IsUrlProtocolOnly(string urlToTest)
	{
		if (string.IsNullOrEmpty(urlToTest) || string.IsNullOrEmpty(urlToTest.Trim()))
		{
			return false;
		}
		string[] validInitialStringsForUrls = ValidInitialStringsForUrls;
		foreach (string strB in validInitialStringsForUrls)
		{
			if (string.Compare(urlToTest.Trim(), strB, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	internal static ObjectSerializer GetObjectFromUrl(string inputUrl)
	{
		string text = inputUrl;
		if (!string.IsNullOrEmpty(inputUrl))
		{
			text = inputUrl.Trim();
		}
		if (!CommonUtilities.IsLinkUrlValid(text) || IsInternalUrlFragment(text))
		{
			return null;
		}
		SPSite sPSite = null;
		SPWeb sPWeb = null;
		SPList sPList = null;
		SPFolder sPFolder = null;
		ObjectSerializer result = null;
		bool flag = false;
		string text2 = string.Empty;
		Uri uri = null;
		try
		{
			try
			{
				Uri currentUri = CommonUtilities.CurrentUri;
				uri = new Uri(currentUri, text);
				text2 = uri.AbsoluteUri;
			}
			catch (UriFormatException ex)
			{
				ULS.SendTraceTag(913274745u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Could not get a full URI from the input Asset URL: [{0}]\n{1}", text, ex.ToString());
			}
			if (null == uri || string.IsNullOrEmpty(text2))
			{
				ULS.SendTraceTag(913274746u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Could not get a full URI from the input Asset URL: {0}", text);
				return null;
			}
			try
			{
				Guid guid;
				try
				{
					using SPSite sPSite2 = new SPSite(text2);
					guid = sPSite2.ID;
				}
				catch (FileNotFoundException)
				{
					guid = Guid.Empty;
				}
				sPSite = SPContext.Current.Site;
				if (sPSite != null && sPSite.ID == guid)
				{
					SPSecurity.CatchAccessDeniedException = false;
					sPWeb = sPSite.OpenWeb();
				}
				else
				{
					sPSite = null;
					sPWeb = null;
				}
			}
			catch (FileNotFoundException ex3)
			{
				ULS.SendTraceTag(913274929u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "URL may be external to SharePoint.  Could not get an SPSite from the input Asset URL: [{0}]\n{1}", text2, ex3.ToString());
			}
			catch (SPException ex4)
			{
				ULS.SendTraceTag(913274930u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Could not get an SPWeb from the input Asset URL: [{0}]\n{1}", text2, ex4.ToString());
			}
			if (sPWeb == null || sPSite == null)
			{
				return null;
			}
			try
			{
				sPList = sPWeb.GetList(text2);
			}
			catch (FileNotFoundException ex5)
			{
				ULS.SendTraceTag(913274931u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Input Asset URL does not represent a list: [{0}]\n{1}", text2, ex5.ToString());
			}
			try
			{
				object fileOrFolderObject = sPWeb.GetFileOrFolderObject(text2);
				SPFolder sPFolder2 = fileOrFolderObject as SPFolder;
				if (fileOrFolderObject is SPFile sPFile)
				{
					sPFolder2 = sPFile.ParentFolder;
				}
				if (sPFolder2 != null && sPList != null && sPFolder2.Exists && sPList.BaseTemplate != SPListTemplateType.DiscussionBoard && string.Compare(sPFolder2.Name, "Forms", StringComparison.OrdinalIgnoreCase) != 0)
				{
					sPList.Lists.IncludeRootFolder = true;
					SPFolder rootFolder = sPList.RootFolder;
					if (rootFolder != null && rootFolder.Exists && rootFolder.UniqueId != sPFolder2.UniqueId)
					{
						sPFolder = sPFolder2;
					}
				}
			}
			catch (FileNotFoundException ex6)
			{
				ULS.SendTraceTag(913274932u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Input Asset URL does not represent a doc lib, folder or doc lib item: [{0}]\n{1}", text2, ex6.ToString());
			}
			if (sPWeb != null && sPWeb.Exists)
			{
				ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(sPWeb);
				ULS.SendTraceTag(947415912u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Storing owning web[{0}] for the input asset URL: [{1}]", objectSerializer.ToString(), text);
			}
		}
		catch (UnauthorizedAccessException ex7)
		{
			ULS.SendTraceTag(913274933u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Access denied exception resolving input Asset URL: [{0}] FoundWeb=[{1}]\n{2}", text, flag, ex7.ToString());
		}
		catch (Exception ex8)
		{
			ULS.SendTraceTag(913274934u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Unexpected error resolving input Asset URL: [{0}]\n{1}", text, ex8.ToString());
			if (ex8 == null)
			{
				throw;
			}
		}
		try
		{
			SPSecurity.CatchAccessDeniedException = false;
			if (sPFolder != null && sPFolder.Exists)
			{
				result = ObjectSerializer.GetObjectSerializer(sPFolder);
				ULS.SendTraceTag(913274936u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Retrieved SPFolder [{0}] for URL: [{1}]", sPFolder.UniqueId, text);
			}
			else if (sPList != null)
			{
				result = ObjectSerializer.GetObjectSerializer(sPList);
				ULS.SendTraceTag(913274937u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Retrieved SPList [{0}] for URL: [{1}]", sPList.Title, text);
			}
			else if (sPWeb != null)
			{
				result = ObjectSerializer.GetObjectSerializer(sPWeb);
				ULS.SendTraceTag(913274977u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Retrieved SPWeb [{0}]{1} for URL: [{2}]", sPWeb.Title, sPWeb.ID, text);
			}
		}
		catch (UnauthorizedAccessException ex9)
		{
			ULS.SendTraceTag(913274978u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Access denied exception resolving input Asset URL: [{0}]\n{1}", text, ex9.ToString());
		}
		catch (PathTooLongException ex10)
		{
			ULS.SendTraceTag(946304890u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "The path was too long for the input Asset URL: [{0}]\n{1}", text, ex10.ToString());
		}
		catch (NullReferenceException ex11)
		{
			ULS.SendTraceTag(946305072u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "The no valid object was retrieved for the input Asset URL: [{0}]\n{1}", text, ex11.ToString());
		}
		catch (ArgumentException ex12)
		{
			ULS.SendTraceTag(946305073u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "The object retrieved for the input Asset URL is an invalid argument: [{0}]\n{1}", text, ex12.ToString());
		}
		catch (SPException ex13)
		{
			ULS.SendTraceTag(946305074u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "There was an unexpected SPException returning the object for the input asset URL: [{0}]\n{1}", text, ex13.ToString());
		}
		return result;
	}
}
