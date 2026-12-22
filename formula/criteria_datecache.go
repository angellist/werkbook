package formula

import (
	"sync"
	"time"
)

// criteriaDateMaxLen is longer than any text parseDateTimeString accepts;
// longer text is parsed without being cached so the memo stays small.
const criteriaDateMaxLen = 64

// criteriaDateCacheLimit bounds the memo of date-text coercions used by
// criteria matching. The memo is cleared when it fills up.
const criteriaDateCacheLimit = 8192

type criteriaDateKey struct {
	year int
	text string
}

type criteriaDateResult struct {
	serial float64
	ok     bool
}

var criteriaDateCache = struct {
	sync.RWMutex
	m map[criteriaDateKey]criteriaDateResult
}{m: make(map[criteriaDateKey]criteriaDateResult)}

// criteriaDateSerial coerces date-like text to its date serial for criteria
// matching. *IFS functions test every range cell against the criterion, so the
// same cell text is parsed once per formula that reads the range; memoizing the
// parse keeps that from dominating recalculation. The key carries the current
// year because year-less text such as "Jan 2" resolves against it.
func criteriaDateSerial(text string) (float64, bool) {
	if !hasASCIIDigit(text) {
		// Every layout parseDateTimeString accepts contains a digit.
		return 0, false
	}
	if len(text) > criteriaDateMaxLen {
		serial, _, ok := parseDateTimeString(text)
		return serial, ok
	}
	key := criteriaDateKey{year: time.Now().Year(), text: text}
	criteriaDateCache.RLock()
	res, hit := criteriaDateCache.m[key]
	criteriaDateCache.RUnlock()
	if hit {
		return res.serial, res.ok
	}
	serial, _, ok := parseDateTimeString(text)
	criteriaDateCache.Lock()
	if len(criteriaDateCache.m) >= criteriaDateCacheLimit {
		criteriaDateCache.m = make(map[criteriaDateKey]criteriaDateResult)
	}
	criteriaDateCache.m[key] = criteriaDateResult{serial: serial, ok: ok}
	criteriaDateCache.Unlock()
	return serial, ok
}

func hasASCIIDigit(s string) bool {
	for i := 0; i < len(s); i++ {
		if s[i] >= '0' && s[i] <= '9' {
			return true
		}
	}
	return false
}
