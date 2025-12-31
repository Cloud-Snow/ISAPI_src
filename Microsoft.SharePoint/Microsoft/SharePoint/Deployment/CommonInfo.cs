using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>This class is for internal use only.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CommonInfo
{
	private const string PreSubElement = "_presubelement_";

	private const string PostSubElement = "_postsubelement_";

	private const string ObjectType = "_objecttype_";

	private CommonInfo()
	{
	}

	/// <summary>Internal use only.</summary>
	/// <param name="info"></param>
	/// <param name="isPreSubElement"></param>
	/// <param name="isPostSubElement"></param>
	public static void GetFlags(SerializationInfo info, ref bool isPreSubElement, ref bool isPostSubElement)
	{
		SerializationInfoEnumerator enumerator = info.GetEnumerator();
		while (enumerator.MoveNext())
		{
			SerializationEntry current = enumerator.Current;
			if (current.Name == "_presubelement_")
			{
				isPreSubElement = true;
			}
			else if (current.Name == "_postsubelement_")
			{
				isPostSubElement = true;
			}
		}
		if (isPostSubElement)
		{
			isPreSubElement = false;
		}
	}

	/// <summary>Internal use only.</summary>
	/// <param name="info"></param>
	public static void SetPreSubElement(SerializationInfo info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.AddValue("_presubelement_", value: true);
	}

	/// <summary>Internal use only.</summary>
	/// <param name="info"></param>
	public static void SetPostSubElement(SerializationInfo info)
	{
		if (info == null)
		{
			throw new ArgumentNullException("info");
		}
		info.AddValue("_postsubelement_", value: true);
	}
}
