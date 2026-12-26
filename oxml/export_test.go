package oxml

// Test-only exports of unexported helpers whose behavior is pinned against
// Python. Keeping them unexported in the API while testable here avoids
// widening the package surface for the sake of tests.

// PyFloatStrForTest exposes pyFloatStr.
func PyFloatStrForTest(f float64) string { return pyFloatStr(f) }

// RoundHalfEvenForTest exposes roundHalfEven.
func RoundHalfEvenForTest(f float64) float64 { return roundHalfEven(f) }
