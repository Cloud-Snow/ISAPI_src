using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.ConversionServices.Service;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents a proxy that can be used to communicate with a <see cref="T:Microsoft.Office.Word.Server.Service.WordServiceApplication" />.</summary>
[Guid("2E034FC9-F46C-4A15-8AC2-782A89845025")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[WordServiceApplicationProxyBackup]
public sealed class WordServiceApplicationProxy : ConversionServiceApplicationProxy
{
	/// <summary>Gets or sets the maximum size of a single group of items (transferred in a single WCF call).</summary>
	/// <value>An integer that represents the maximum size of a single WCF message, in bytes.</value>
	public new int MaximumGroupSize
	{
		get
		{
			return base.MaximumGroupSize;
		}
		set
		{
			base.MaximumGroupSize = value;
		}
	}

	public new int MaximumItemCount
	{
		get
		{
			return base.MaximumItemCount;
		}
		set
		{
			base.MaximumItemCount = value;
		}
	}

	/// <summary>Gets a value specifying the object's type name.</summary>
	/// <value>A string specifying the type name for the object, used in Central Administration to show the object's type.</value>
	public override string TypeName => ResourceHelper.GetString(LocStringId.ServiceAppProxyTypeName);

	protected override ConversionServiceApplication ServiceApp
	{
		get
		{
			WordService wordService = WordService.FindService(SPFarm.Local, throwIfNotFound: true);
			return wordService.FindApplication(base.Name, throwIfNotFound: true);
		}
	}

	/// <summary>For internal use only.</summary>		
	public WordServiceApplicationProxy()
	{
	}

	internal WordServiceApplicationProxy(string name, WordServiceProxy serviceProxy, Uri serviceApplicationAddress)
		: base(name, serviceProxy, serviceApplicationAddress)
	{
	}
}
