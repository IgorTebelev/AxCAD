//==============================================================================
//  File         AxCADMap.h
//  Project      AxCAD - an ActiveX control that embeds the CAD in an Excel sheet
//  Summary      AxStrMap: a small name -> text map kept inside the control
//
//  Description  Backs the SetText, GetText, HasText, TextCount, TextName and RemoveText methods.
//               It is saved with the control's stream, so the texts travel with the workbook and
//               are copied with the control when its sheet is copied. Plain arrays of BSTR, no
//               STL. Names are compared exactly (case-sensitive); an empty name is refused. The
//               order of names is the order they were first stored.
//
//  Used by      AxCAD.h / .cpp (m_map)
//  Notes        Stream format: "MAP1" magic, entry count, then for every entry the name and the
//               text, each as (character count, UTF-16 characters). A stream without the block
//               loads as an empty map, so older workbooks still open.
//
//  Author       Igor Tebelev, TIG
//  Copyright    (c) Copyright 2026(7)
//  License      Provided AS IS, without warranty and without support. See the LICENSE file in the
//               root of the repository.
//==============================================================================
#pragma once
// A small name -> text map kept inside the control and saved with the workbook.
// No CRT, no STL: plain arrays of BSTRs. Names are compared exactly (case-sensitive).
#include <windows.h>

// The map. Not thread-safe.
class AxStrMap
{
public:
    AxStrMap() : m_e(NULL), m_n(0), m_cap(0) {}
    ~AxStrMap() { Clear(); delete[] m_e; }

    int Count() const { return m_n; }

    // Name of entry nIndex (0-based), or NULL when out of range. Caller frees the BSTR.
    BSTR NameAt(int nIndex) const
    {
        if (nIndex < 0 || nIndex >= m_n)
            return NULL;
        return SysAllocString(m_e[nIndex].k);
    }

    bool Has(const wchar_t* lpcwstrName) const { return Find(lpcwstrName) >= 0; }

    // Text of a name as a new BSTR, or NULL when the name is not there. Caller frees it.
    BSTR Get(const wchar_t* lpcwstrName) const
    {
        int nAt = Find(lpcwstrName);
        return nAt < 0 ? NULL : SysAllocString(m_e[nAt].v);
    }

    // Adds the name or replaces its text. An empty or missing name is refused.
    bool Set(const wchar_t* lpcwstrName, const wchar_t* lpcwstrText)
    {
        if (!lpcwstrName || !lpcwstrName[0])
            return false;
        BSTR bstrText = SysAllocString(lpcwstrText ? lpcwstrText : L"");
        if (!bstrText)
            return false;
        int nAt = Find(lpcwstrName);
        if (nAt >= 0)
        {
            SysFreeString(m_e[nAt].v);
            m_e[nAt].v = bstrText;
            return true;
        }
        BSTR bstrName = SysAllocString(lpcwstrName);
        if (!bstrName || !Grow())
        {
            SysFreeString(bstrName);
            SysFreeString(bstrText);
            return false;
        }
        m_e[m_n].k = bstrName;
        m_e[m_n].v = bstrText;
        m_n++;
        return true;
    }

    // Removes an entry; the later entries move up so the order is kept.
    bool Remove(const wchar_t* lpcwstrName)
    {
        int nAt = Find(lpcwstrName);
        if (nAt < 0)
            return false;
        SysFreeString(m_e[nAt].k);
        SysFreeString(m_e[nAt].v);
        for (int nI = nAt + 1; nI < m_n; nI++)
            m_e[nI - 1] = m_e[nI];
        m_n--;
        return true;
    }

    void Clear()
    {
        for (int nI = 0; nI < m_n; nI++)
        {
            SysFreeString(m_e[nI].k);
            SysFreeString(m_e[nI].v);
        }
        m_n = 0;
    }

    // ---- saved with the control's stream: magic, count, then per entry name and text as
    // (char count, UTF-16 chars). A stream without the block loads as an empty map.
    static const DWORD kMagic = 0x3150414D; // "MAP1"

    // Bytes Write will produce (for GetSizeMax).
    ULONG SizeBytes() const
    {
        ULONG ulSize = 2 * sizeof(DWORD);
        for (int nI = 0; nI < m_n; nI++)
            ulSize += (ULONG)(2 * sizeof(DWORD) + (SysStringLen(m_e[nI].k) + SysStringLen(m_e[nI].v)) * sizeof(wchar_t));
        return ulSize;
    }

    // Writes the block: header (magic, count) and the entries.
    HRESULT Write(IStream* pStm) const
    {
        DWORD dwHead[2] = { kMagic, (DWORD)m_n };
        ULONG cb = 0;
        HRESULT hr = pStm->Write(dwHead, sizeof(dwHead), &cb);
        for (int nI = 0; SUCCEEDED(hr) && nI < m_n; nI++)
        {
            hr = WriteStr(pStm, m_e[nI].k);
            if (SUCCEEDED(hr))
                hr = WriteStr(pStm, m_e[nI].v);
        }
        return hr;
    }

    // Reads the block if there is one. Always S_OK: no block, or a damaged one, leaves what was read so far.
    HRESULT Read(IStream* pStm)
    {
        DWORD dwHead[2];
        ULONG cb = 0;
        Clear();
        if (FAILED(pStm->Read(dwHead, sizeof(dwHead), &cb)) || cb != sizeof(dwHead) || dwHead[0] != kMagic || dwHead[1] > 100000)
            return S_OK;
        for (DWORD dwI = 0; dwI < dwHead[1]; dwI++)
        {
            BSTR bstrName = ReadStr(pStm);
            BSTR bstrText = bstrName ? ReadStr(pStm) : NULL;
            if (!bstrName || !bstrText)
            {
                SysFreeString(bstrName);
                SysFreeString(bstrText);
                break;
            }
            Set(bstrName, bstrText);
            SysFreeString(bstrName);
            SysFreeString(bstrText);
        }
        return S_OK;
    }

private:
    // One entry: k = name, v = text.
    struct Entry
    {
        BSTR k;
        BSTR v;
    };
    Entry* m_e;
    int m_n;
    int m_cap;

    // Index of a name (ordinal, case-sensitive comparison) or -1.
    int Find(const wchar_t* lpcwstrName) const
    {
        if (!lpcwstrName)
            return -1;
        for (int nI = 0; nI < m_n; nI++)
            if (CompareStringOrdinal(m_e[nI].k, -1, lpcwstrName, -1, FALSE) == CSTR_EQUAL)
                return nI;
        return -1;
    }

    // Makes room for one more entry (capacity doubles, starting at 16).
    bool Grow()
    {
        if (m_n < m_cap)
            return true;
        int nCap = m_cap ? m_cap * 2 : 16;
        Entry* pNew = new Entry[nCap];
        if (!pNew)
            return false;
        for (int nI = 0; nI < m_n; nI++)
            pNew[nI] = m_e[nI];
        delete[] m_e;
        m_e = pNew;
        m_cap = nCap;
        return true;
    }

    // One string: character count, then the characters.
    static HRESULT WriteStr(IStream* pStm, BSTR bstr)
    {
        DWORD dwChars = bstr ? SysStringLen(bstr) : 0;
        ULONG cb = 0;
        HRESULT hr = pStm->Write(&dwChars, sizeof(dwChars), &cb);
        if (SUCCEEDED(hr) && dwChars)
            hr = pStm->Write(bstr, dwChars * sizeof(wchar_t), &cb);
        return hr;
    }

    // Reads one string. Refuses a length above 64 MB.
    static BSTR ReadStr(IStream* pStm)
    {
        DWORD dwChars = 0;
        ULONG cb = 0;
        if (FAILED(pStm->Read(&dwChars, sizeof(dwChars), &cb)) || cb != sizeof(dwChars) || dwChars > (64u << 20) / sizeof(wchar_t))
            return NULL;
        BSTR bstr = SysAllocStringLen(NULL, dwChars);
        if (!bstr)
            return NULL;
        cb = 0;
        if (dwChars && (FAILED(pStm->Read(bstr, dwChars * sizeof(wchar_t), &cb)) || cb != dwChars * sizeof(wchar_t)))
        {
            SysFreeString(bstr);
            return NULL;
        }
        return bstr;
    }
};
