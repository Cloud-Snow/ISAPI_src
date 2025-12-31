using System;
using System.Globalization;
using System.Runtime.Serialization;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

/// <summary>Indicates that the Advanced Routing feature is not active.</summary>
[Serializable]
public class DocumentRoutingFeatureNotActiveException : SPException
{
	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.DocumentRoutingFeatureNotActiveException" /> object.</summary>
	public DocumentRoutingFeatureNotActiveException()
		: base(PolicyResourceManager.GetString(PolicyResourceManager.Ids.DocumentRouting_ErrorMessage_RoutingNotEnabled, CultureInfo.InstalledUICulture))
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.DocumentRoutingFeatureNotActiveException" /> object.</summary>
	/// <param name="message"></param>
	public DocumentRoutingFeatureNotActiveException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.DocumentRoutingFeatureNotActiveException" /> object.</summary>
	/// <param name="message"></param>
	/// <param name="innerException"></param>
	public DocumentRoutingFeatureNotActiveException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.DocumentRoutingFeatureNotActiveException" /> object based on the current <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object and the current <see cref="T:System.Runtime.Serialization.Serialization.StreamingContext" /> stream.</summary>
	/// <param name="si">The source <see cref="T:System.Runtime.Serialization.SerializationInfo" /> object.</param>
	/// <param name="context">The source <see cref="T:System.Runtime.Serialization.Serialization.StreamingContext" /> object.</param>
	protected DocumentRoutingFeatureNotActiveException(SerializationInfo si, StreamingContext context)
		: base(si, context)
	{
	}
}
