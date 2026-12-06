package main

import "testing"

func TestExcelTitle(t *testing.T) {
	if b := bookFromTitle("ИД поли — копия.xlsx — Конструктор ИД"); b != "ИД поли — копия.xlsx" {
		t.Fatalf("книга из заголовка: %q", b)
	}
	cases := []struct {
		title, book string
		ok          bool
	}{
		{"ИД поли — копия.xlsx - Excel", "ИД поли — копия.xlsx", true},
		{"ИД поли — копия - Excel", "ИД поли — копия.xlsx", true},
		{"ИД поли.xlsx - Excel", "ИД поли — копия.xlsx", false},
		{"Книга1 - Excel", "", false},
	}
	for _, c := range cases {
		if got := excelTitleMatches(c.title, c.book); got != c.ok {
			t.Errorf("%q / %q: %v", c.title, c.book, got)
		}
	}
}
