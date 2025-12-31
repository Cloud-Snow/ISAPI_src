using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SearchSocialSecurityTrimmer : ISocialSecurityTrimmer
{
	private Microsoft.Office.Server.SocialData.SocialSecurityTrimmer m_SocialSecurityTrimmer;

	public SearchSocialSecurityTrimmer()
		: this(SPServiceContext.Current)
	{
	}

	public SearchSocialSecurityTrimmer(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		m_SocialSecurityTrimmer = new Microsoft.Office.Server.SocialData.SocialSecurityTrimmer(serviceContext);
	}

	public virtual List<Uri> Trim(List<Uri> target)
	{
		return m_SocialSecurityTrimmer.Trim(target);
	}

	public virtual void Initialize(NameValueCollection nv)
	{
		m_SocialSecurityTrimmer.Initialize(nv);
	}
}
