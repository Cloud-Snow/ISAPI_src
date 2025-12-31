using System;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

public class LargeListContextInformation : Panel
{
	private Literal messageText = new Literal();

	private bool showOperationWarning = true;

	private bool useInformationBar;

	private int percentageOfMaxItemsForSizeWarning;

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool ShowOperationWarning
	{
		get
		{
			return showOperationWarning;
		}
		set
		{
			showOperationWarning = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public bool UseInformationBar
	{
		get
		{
			return useInformationBar;
		}
		set
		{
			useInformationBar = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Int32" />
	/// .</returns>
	public int PercentageOfMaxItemsForSizeWarning
	{
		get
		{
			return percentageOfMaxItemsForSizeWarning;
		}
		set
		{
			percentageOfMaxItemsForSizeWarning = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.SPList" />
	/// .</returns>
	public static SPList ContextList => MetadataNavigationContext.Current.List ?? SPContext.Current.List;

	/// <returns>Returns 
	/// <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" />
	/// .</returns>
	public static SPWebApplication ContextWebApplication => SPContext.Current.Site.WebApplication;

	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public static bool CanPerformLargeListOperation
	{
		get
		{
			if (ContextList.IsThrottled)
			{
				return ContextWebApplication.CurrentUserIgnoreThrottle();
			}
			return true;
		}
	}

	internal bool IsListAboveWarnPercentage
	{
		get
		{
			if (PercentageOfMaxItemsForSizeWarning == 0)
			{
				return false;
			}
			int num = (int)(ContextWebApplication.MaxItemsPerThrottledOperation * PercentageOfMaxItemsForSizeWarning / 100);
			return ContextList.ItemCount > num;
		}
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		messageText.Text = SPHttpUtility.NoEncode(GenerateMessageText());
		CssClass = "ms-status-msg ms-status-yellow";
		if (UseInformationBar)
		{
			GenericInformationBar genericInformationBar = new GenericInformationBar();
			Controls.Add(genericInformationBar);
			genericInformationBar.Controls.Add(messageText);
		}
		else
		{
			Controls.Add(messageText);
		}
		base.OnPreRender(e);
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string GenerateMessageText()
	{
		string text = string.Empty;
		Visible = false;
		if (ShowOperationWarning)
		{
			if (!CanPerformLargeListOperation)
			{
				text = SPHttpUtility.HtmlEncode(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.LargeListContextOperationInfoPanel_CannotPerformOperation, CultureInfo.CurrentUICulture));
				Visible = true;
			}
			else if (CanPerformLargeListOperation && ContextList.IsThrottled)
			{
				text = SPHttpUtility.HtmlEncode(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.LargeListContextOperationInfoPanel_LargeListOperationWarning, CultureInfo.CurrentUICulture));
				Visible = true;
			}
		}
		if (IsListAboveWarnPercentage)
		{
			text += SPHttpUtility.HtmlEncode(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.LargeListContextOperationInfoPanel_listedit_largelist, CultureInfo.CurrentUICulture));
			Visible = true;
		}
		return text;
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.LargeListContextInformation" /> object.</summary>
	public LargeListContextInformation()
	{
	}
}
