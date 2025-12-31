using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.SocialData;

internal class SocialRatingsForURLEnumerator : IEnumerator<SocialRating>, IDisposable, IEnumerator
{
	private Uri m_uri;

	private SocialRatingManager m_ratingMgr;

	private long lastUserRecordID;

	private List<SocialRating> m_socialRatings;

	private int m_index;

	private bool m_hasMoreData;

	private bool m_bypassSecurityTrimming;

	SocialRating IEnumerator<SocialRating>.Current
	{
		get
		{
			if (m_index == -1 || m_index >= m_socialRatings.Count)
			{
				throw new InvalidOperationException();
			}
			return m_socialRatings[m_index];
		}
	}

	object IEnumerator.Current
	{
		get
		{
			if (m_index == -1 || m_index >= m_socialRatings.Count)
			{
				throw new InvalidOperationException();
			}
			return m_socialRatings[m_index];
		}
	}

	internal SocialRatingsForURLEnumerator(Uri url, SocialRatingManager srm, bool bypassSecurityTrimming = false)
	{
		if (url == null)
		{
			throw new ArgumentNullException("url");
		}
		if (srm == null)
		{
			throw new ArgumentNullException("srm");
		}
		m_uri = url;
		m_ratingMgr = srm;
		m_socialRatings = new List<SocialRating>();
		m_bypassSecurityTrimming = bypassSecurityTrimming;
		ResetPosition();
	}

	bool IEnumerator.MoveNext()
	{
		return MoveNextInternal();
	}

	private bool MoveNextInternal()
	{
		checked
		{
			m_index++;
			if (m_socialRatings == null || m_index >= m_socialRatings.Count)
			{
				if (!m_hasMoreData)
				{
					m_index = m_socialRatings.Count;
					return false;
				}
				if (!Fill())
				{
					return MoveNextInternal();
				}
			}
			return true;
		}
	}

	void IEnumerator.Reset()
	{
		ResetPosition();
	}

	void IDisposable.Dispose()
	{
		ResetPosition();
		m_ratingMgr = null;
	}

	private void ResetPosition()
	{
		if (m_socialRatings != null)
		{
			m_socialRatings.Clear();
		}
		m_socialRatings = null;
		m_index = -1;
		m_hasMoreData = true;
	}

	private bool Fill()
	{
		if (m_socialRatings != null)
		{
			lastUserRecordID = m_socialRatings[checked(m_socialRatings.Count - 1)].Owner.RecordId;
			m_socialRatings.Clear();
		}
		else
		{
			lastUserRecordID = 0L;
		}
		m_socialRatings = m_ratingMgr.GetRatingsOnUrl(m_uri, lastUserRecordID, out m_hasMoreData, m_bypassSecurityTrimming);
		m_index = 0;
		if (m_socialRatings != null)
		{
			return m_socialRatings.Count > 0;
		}
		return false;
	}
}
