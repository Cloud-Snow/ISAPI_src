using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.SocialData;

internal class SocialRatingsForURLCollection : IEnumerable<SocialRating>, IEnumerable
{
	private Uri m_uri;

	private SocialRatingManager m_ratingMgr;

	private bool m_bypassSecurityTrimming;

	internal SocialRatingsForURLCollection(Uri uri, SocialRatingManager srm, bool bypassSecurityTrimming = false)
	{
		m_uri = uri;
		m_ratingMgr = srm;
		m_bypassSecurityTrimming = bypassSecurityTrimming;
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return new Microsoft.Office.Server.SocialData.SocialRatingsForURLEnumerator(m_uri, m_ratingMgr, m_bypassSecurityTrimming);
	}

	IEnumerator<SocialRating> IEnumerable<SocialRating>.GetEnumerator()
	{
		return new Microsoft.Office.Server.SocialData.SocialRatingsForURLEnumerator(m_uri, m_ratingMgr, m_bypassSecurityTrimming);
	}
}
