using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Taxonomy.WebServices;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TSMTReturnObject
{
	private string error = string.Empty;

	private object content;

	private object otherData;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string Error
	{
		get
		{
			return error;
		}
		set
		{
			error = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Object" />
	/// .</returns>
	public object Content
	{
		get
		{
			return content;
		}
		set
		{
			content = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Object" />
	/// .</returns>
	public object OtherData
	{
		get
		{
			return otherData;
		}
		set
		{
			otherData = value;
		}
	}

	public object PinData { get; set; }

	public object NewKeywordId { get; set; }

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.SharePoint.Taxonomy.WebServices.TSMTReturnObject" /> object.</summary>
	public TSMTReturnObject()
	{
	}
}
