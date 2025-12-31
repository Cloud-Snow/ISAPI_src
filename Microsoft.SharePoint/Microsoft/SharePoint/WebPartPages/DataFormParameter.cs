using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Receives data (XML/XPathNavigable objects) from a ASP2.0.Net DataSourceControl.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DataFormParameter : ControlParameter
{
	private string _paramKey;

	internal DataFormWebPart webpart;

	/// <summary>Gets the string to be used in extracting the correct value for the control parameter.</summary>
	public string ParameterKey
	{
		get
		{
			return _paramKey;
		}
		set
		{
			_paramKey = value;
		}
	}

	/// <summary>Gets the hash table name/value pair to be extracted by this parameter class. Used by inheritors of the DataFormParameter. In base class it returns null.</summary>
	protected virtual ParameterNameValueHashtable ParameterValues => null;

	/// <param name="context"></param>
	/// <param name="control"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override object Evaluate(HttpContext context, Control control)
	{
		ParameterNameValueHashtable parameterNameValueHashtable = ParameterValues;
		if (parameterNameValueHashtable == null)
		{
			object obj = null;
			if (webpart != null)
			{
				obj = ((!(base.PropertyName == "ParameterValues")) ? DataBinder.Eval(webpart, base.PropertyName) : webpart.ParameterValues);
			}
			else if (string.IsNullOrEmpty(base.ControlID) && control != null && control.NamingContainer != null)
			{
				Control namingContainer = control.NamingContainer;
				while (namingContainer != null && !(namingContainer is DataFormWebPart))
				{
					namingContainer = namingContainer.NamingContainer;
				}
				if (namingContainer is DataFormWebPart dataFormWebPart)
				{
					dataFormWebPart.ResolveParameterBindingsToParameterValues();
				}
				obj = DataBinder.Eval(control.NamingContainer, base.PropertyName);
			}
			else if (!string.IsNullOrEmpty(base.ControlID))
			{
				obj = base.Evaluate(context, control);
			}
			parameterNameValueHashtable = obj as ParameterNameValueHashtable;
			if (parameterNameValueHashtable == null)
			{
				return obj;
			}
		}
		if (_paramKey == null || _paramKey.Length == 0)
		{
			throw new SystemException("ParameterKey is not set");
		}
		if (parameterNameValueHashtable.Collection[_paramKey] != null)
		{
			return parameterNameValueHashtable.Collection[_paramKey];
		}
		return string.Empty;
	}

	public DataFormParameter()
	{
	}
}
