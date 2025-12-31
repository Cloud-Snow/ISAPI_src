using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.SocialData;

public class SecTrimProviderCallback
{
	internal delegate List<Uri> SecurityTrimProvider(List<Uri> LookupURIs, out bool bWasThrottled);

	private SecurityTrimProvider m_SecTrimProvider;

	internal void RegisterSecurityTrimProvider(SecurityTrimProvider securityTrimProvider)
	{
		m_SecTrimProvider = securityTrimProvider;
	}

	internal List<Uri> CallSecTrimProvider(List<Uri> LookupURIs, out bool bWasThrottled)
	{
		if (m_SecTrimProvider == null)
		{
			throw new InvalidOperationException("No SecurityTrim Provider Registered");
		}
		return m_SecTrimProvider(LookupURIs, out bWasThrottled);
	}
}
