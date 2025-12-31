using System;
using System.Globalization;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Used to automatically display additional activities in the Visual Studio design toolbox.</summary>
[AttributeUsage(AttributeTargets.Class)]
public class ActivityToolboxDisplayAttribute : Attribute
{
	private string _toolboxTabNameKey;

	private bool _displayByDefault;

	/// <summary>Property is read-only. Used to retrieve the toolbox tab name where the activity is being placed.</summary>
	/// <returns>The toolbox tab name where the activity appears.</returns>
	public virtual string ToolboxTabNameKey => _toolboxTabNameKey;

	/// <summary>true if workflow activity is visible; otherwise the value is false.</summary>
	public virtual bool DisplayByDefault => _displayByDefault;

	/// <summary>Property is read-only. Used to retrieve the internationalized name of the tab within Visual Studio.</summary>
	/// <returns>The internationalized name of the target tab in Visual Studio where the activity appears.</returns>
	public virtual string IntlToolboxTabName => SR.GetString(CultureInfo.CurrentUICulture, _toolboxTabNameKey);

	/// <summary>Initializes a new instance of the ActivityToolboxDisplayAttribute class.</summary>
	/// <param name="toolboxTabNameKey">A string that is used to designate the tab name in Visual Studio toolbox where the activity appears.</param>
	/// <param name="display">A Boolean value that designates whether the activity should be displayed.</param>
	public ActivityToolboxDisplayAttribute(string toolboxTabNameKey, bool display)
	{
		_toolboxTabNameKey = toolboxTabNameKey;
		_displayByDefault = display;
	}
}
