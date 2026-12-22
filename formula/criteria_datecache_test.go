package formula

import "testing"

func TestCriteriaDateSerialMatchesParse(t *testing.T) {
	for _, text := range []string{"2024-01-01", "1/2/2006", "Jan 2, 2006", "4000 - Revenue", "carry_recipient", "", "Jan 2", "Wire for invoice 12345 from the long memo text that is past the cache length cap"} {
		wantSerial, _, wantOK := parseDateTimeString(text)
		for range 2 {
			gotSerial, gotOK := criteriaDateSerial(text)
			if gotOK != wantOK || gotSerial != wantSerial {
				t.Fatalf("criteriaDateSerial(%q) = (%v, %v), want (%v, %v)", text, gotSerial, gotOK, wantSerial, wantOK)
			}
		}
	}
}

func TestMatchesCriteriaDateTextAgainstNumericCriterion(t *testing.T) {
	serial, _, ok := parseDateTimeString("2024-01-01")
	if !ok {
		t.Fatal("parseDateTimeString(2024-01-01) failed")
	}
	for range 2 {
		if !MatchesCriteria(StringVal("2024-01-01"), NumberVal(serial)) {
			t.Fatal("date text should match its serial")
		}
		if MatchesCriteria(StringVal("2024-01-02"), NumberVal(serial)) {
			t.Fatal("other date text should not match")
		}
		if MatchesCriteria(StringVal("carry_recipient"), NumberVal(serial)) {
			t.Fatal("non-date text should not match")
		}
	}
}

func BenchmarkMatchesCriteriaTextAgainstDateSerial(b *testing.B) {
	cells := []Value{StringVal("2026-09-30"), StringVal("4000 - Revenue"), StringVal("carry_recipient"), StringVal("1/15/2026")}
	crit := NumberVal(46295)
	b.ResetTimer()
	for i := 0; i < b.N; i++ {
		MatchesCriteria(cells[i%len(cells)], crit)
	}
}
