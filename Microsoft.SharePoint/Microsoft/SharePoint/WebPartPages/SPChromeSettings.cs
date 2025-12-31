using System.Web.UI.WebControls.WebParts;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Provides Windows SharePoint Services 2.0 capabilities for Microsoft ASP.NET 2.0 Web Parts.</summary>
public sealed class SPChromeSettings
{
	private System.Web.UI.WebControls.WebParts.WebPart _part;

	private SPChrome _spChrome;

	private Menu _menu;

	internal bool _menuAccessed;

	private bool _useDefaultStyles;

	internal bool _useDefaultStylesSet;

	private bool _overflowAuto;

	internal bool _overflowAutoSet;

	/// <summary>Allows an ASP.NET 2.0 Web Part to remove, edit, or add to the Web Part Menu for the user of this object.</summary>
	public Menu Menu
	{
		get
		{
			_menuAccessed = true;
			if (_menu == null)
			{
				_menu = _spChrome._spChromeHelper.GetMenuToRender(_part, dontUseDefaultMenu: true);
			}
			return _menu;
		}
	}

	/// <summary>Allows an ASP.NET 2.0 Web Part to set a value to choose whether to use default styles (CSS) while rendering the Web Part body.</summary>
	public bool UseDefaultStyles
	{
		get
		{
			return _useDefaultStyles;
		}
		set
		{
			_useDefaultStyles = value;
			_useDefaultStylesSet = true;
		}
	}

	/// <summary>Allows an ASP.NET 2.0 Web Part to set a value to override the default setting for the cascading style sheet (CSS) overflow attribute when rendering the Web Part body.</summary>
	public bool OverflowAuto
	{
		get
		{
			return _overflowAuto;
		}
		set
		{
			_overflowAuto = value;
			_overflowAutoSet = true;
		}
	}

	/// <param name="part"></param>
	/// <param name="spChrome"></param>
	public SPChromeSettings(System.Web.UI.WebControls.WebParts.WebPart part, SPChrome spChrome)
	{
		_part = part;
		_spChrome = spChrome;
	}
}
