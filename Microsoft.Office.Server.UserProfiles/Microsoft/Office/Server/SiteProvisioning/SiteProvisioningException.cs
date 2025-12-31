using System;
using System.Runtime.Serialization;
using System.Text;

namespace Microsoft.Office.Server.SiteProvisioning;

[Serializable]
internal class SiteProvisioningException : Exception
{
	internal Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType ExceptionType;

	internal bool IsRetryable { get; set; }

	internal SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType exceptionType = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.Unknown, Exception innerException = null, string message = null, bool isRetryable = true)
		: base(message, innerException)
	{
		IsRetryable = isRetryable;
		ExceptionType = exceptionType;
	}

	protected SiteProvisioningException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("SiteProvisioningException: ExceptionType: {0}", ExceptionType.ToString());
		if (base.InnerException != null)
		{
			stringBuilder.Append(" InnerException: " + base.InnerException.ToString());
		}
		stringBuilder.Append(base.ToString());
		return stringBuilder.ToString();
	}
}
