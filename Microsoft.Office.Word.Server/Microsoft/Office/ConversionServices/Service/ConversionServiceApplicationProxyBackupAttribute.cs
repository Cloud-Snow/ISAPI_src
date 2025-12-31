using System;
using Microsoft.Office.Word.Server;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;

namespace Microsoft.Office.ConversionServices.Service;

[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
public abstract class ConversionServiceApplicationProxyBackupAttribute : IisWebServiceApplicationProxyBackupBehaviorAttribute
{
	internal ConversionServiceApplicationProxyBackupAttribute()
	{
	}

	public override bool OnPostRestore(object sender, SPRestoreInformation args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		ConversionServiceApplicationProxy conversionServiceApplicationProxy = base.ServiceApplicationProxy as ConversionServiceApplicationProxy;
		if (conversionServiceApplicationProxy == null)
		{
			throw new InvalidOperationException(ResourceHelper.GetString(LocStringId.ServiceAppProxyNotFound));
		}
		conversionServiceApplicationProxy.ResetLoadBalancer();
		return base.OnPostRestore(sender, args);
	}
}
