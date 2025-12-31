using System;
using System.Security;
using System.Security.Permissions;
using System.Security.Policy;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Defines custom tool parts that display a customized user interface for defining the properties of a Web Part inside of the tool pane.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public abstract class ToolPart : EditorPartAdapter
{
	private bool _allowMinimize = true;

	private bool _useDefaultStyles = true;

	private string _title;

	private string _errorText = string.Empty;

	internal new WebPartManager WebPartManager
	{
		get
		{
			WebPartManager result = null;
			if (Page != null)
			{
				result = WebPartManager.GetCurrentWebPartManager(Page);
			}
			return result;
		}
	}

	internal SPWeb Web
	{
		get
		{
			if (WebPartManager is SPWebPartManager)
			{
				return ((SPWebPartManager)WebPartManager).Web;
			}
			return null;
		}
	}

	internal BrowserType BrowserType => SmartControl.GetBrowserType(WebPartManager);

	public override bool Display => true;

	/// <summary>Gets or sets a value indicating whether the tool part can be minimized by the user. </summary>
	/// <returns>true if the tool part can be minimized by the user; otherwise, false.</returns>
	public bool AllowMinimize
	{
		get
		{
			return _allowMinimize;
		}
		set
		{
			_allowMinimize = value;
			if (!_allowMinimize && ChromeState == PartChromeState.Minimized)
			{
				ChromeState = PartChromeState.Normal;
			}
		}
	}

	/// <summary>Gets or sets a value indicating whether the tool part uses the default themes and styles for its body. </summary>
	/// <returns>true if the tool part uses the default themes and styles for its body; otherwise, false.</returns>
	public bool UseDefaultStyles
	{
		get
		{
			return _useDefaultStyles;
		}
		set
		{
			_useDefaultStyles = value;
		}
	}

	/// <summary>Gets or sets the title of the tool part. </summary>
	/// <returns>The title of the tool part.</returns>
	public sealed override string Title
	{
		get
		{
			return Utility.GetMemberString(_title);
		}
		set
		{
			Utility.SetMemberString(ref _title, value);
		}
	}

	/// <summary>Gets or sets the frame state of the tool part. </summary>
	/// <returns>One of the <see cref="T:Microsoft.SharePoint.WebPartPages.FrameState" /> values.</returns>
	[Obsolete("Use ChromeState instead.")]
	public FrameState FrameState
	{
		get
		{
			return WebPart.ConvertToWSSFrameState(ChromeState);
		}
		set
		{
			ChromeState = WebPart.ConvertToAspPartChromeState(value);
			if (ChromeState == PartChromeState.Minimized && !_allowMinimize)
			{
				ChromeState = PartChromeState.Normal;
			}
		}
	}

	/// <summary>Gets or sets the type of frame that surrounds the tool part. </summary>
	/// <returns>One of the <see cref="T:Microsoft.SharePoint.WebPartPages.FrameType" /> values.</returns>
	[Obsolete("Use ChromeType instead.")]
	public FrameType FrameType
	{
		get
		{
			return WebPart.ConvertToWSSFrameType(ChromeType);
		}
		set
		{
			ChromeType = WebPart.ConvertToAspPartChromeType(value);
		}
	}

	/// <summary>Gets a unique identifier for the tool part. </summary>
	/// <returns>The tool part's unique identifier.</returns>
	public string Qualifier => ClientID;

	public string ErrorText
	{
		get
		{
			return _errorText;
		}
		set
		{
			_errorText = value;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPane" /> that contains the tool part.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPane" /> that contains the tool part.</returns>
	protected internal ToolPane ParentToolPane => Parent as ToolPane;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPart" /> class.</summary>
	protected ToolPart()
	{
		ULS.SendTraceTag(946156850u, ULSCat.msoulscat_WSS_WebParts, ULSTraceLevel.Verbose, "Usage: ToolPart instantiated: {0}", GetType().ToString());
	}

	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (!SmartControl.GetIE50UpRender(WebPartManager))
		{
			AllowMinimize = false;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected sealed override bool ApplyChangesInternal()
	{
		bool result = true;
		try
		{
			ApplyChanges();
		}
		catch (Exception ex)
		{
			if (ex is SecurityException || ex is PolicyException)
			{
				throw;
			}
			ErrorText = ToolPane.GetErrorText(ex, WebPartManager.DisplayMode);
			result = false;
		}
		return result;
	}

	/// <summary>Called when the user clicks the OK or the Apply button in the tool pane. </summary>
	public new virtual void ApplyChanges()
	{
	}

	/// <summary>Called when the user clicks the Cancel button in the tool pane. </summary>
	public virtual void CancelChanges()
	{
	}

	/// <summary>When overridden in a derived class, this method is called after all other tool parts have called their ApplyChanges methods.</summary>
	public override void SyncChanges()
	{
	}

	/// <param name="writer"></param>
	protected sealed override void Render(HtmlTextWriter writer)
	{
		RenderToolPart(writer);
	}

	/// <summary>Sends the tool part content to the specified HtmlTextWriter object, which writes the content to be rendered on the client.</summary>
	/// <param name="output">The HtmlTextWriter object that receives the tool part content.</param>
	protected virtual void RenderToolPart(HtmlTextWriter output)
	{
		RenderChildren(output);
	}
}
