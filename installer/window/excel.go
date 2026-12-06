package main

import (
	"path/filepath"
	"strings"
)

// bookFromTitle: имя книги из заголовка окна программы («Книга.xlsx — Конструктор ИД»).
func bookFromTitle(title string) string {
	return strings.TrimSpace(strings.TrimSuffix(strings.TrimSpace(title), "— Конструктор ИД"))
}

// excelTitleMatches: заголовок окна Excel («Книга.xlsx - Excel», «Книга - Excel», «Книга.xlsx  -  Режим совместимости - Excel»)
// относится к книге book (с расширением или без, как показывает Windows).
func excelTitleMatches(excelTitle, book string) bool {
	if book == "" {
		return false
	}
	t := strings.ToLower(strings.TrimSpace(excelTitle))
	b := strings.ToLower(book)
	base := strings.TrimSuffix(b, strings.ToLower(filepath.Ext(b)))
	if strings.HasPrefix(t, b) {
		return true
	}
	return base != "" && (strings.HasPrefix(t, base+" ") || strings.HasPrefix(t, base+"."))
}
