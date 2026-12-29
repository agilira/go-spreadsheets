package spreadsheets

import (
	"io"
	"os"
	"path/filepath"
	"runtime"
	"testing"

	"github.com/stretchr/testify/assert"
)

// SaveAs puts another file in the place of the one there: who has that one
// open still reads all of it, and so nothing is lost when it stops halfway.
func TestSaveAsReplacesTheFile(t *testing.T) {
	if runtime.GOOS == "windows" {
		t.Skip("an open file cannot be replaced there")
	}
	dir := t.TempDir()
	path := filepath.Join(dir, "book.xlsx")
	f := NewFile()
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "before"))
	assert.NoError(t, f.SaveAs(path))
	assert.NoError(t, os.Chmod(path, 0o600))
	before, err := os.ReadFile(path)
	assert.NoError(t, err)
	open, err := os.Open(path)
	assert.NoError(t, err)
	defer func() { assert.NoError(t, open.Close()) }()

	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "after"))
	assert.NoError(t, f.SaveAs(path))
	still, err := io.ReadAll(open)
	assert.NoError(t, err)
	assert.Equal(t, before, still)
	g, err := OpenFile(path)
	assert.NoError(t, err)
	assertCell(t, g, "Sheet1", "A1", "after")
	assert.NoError(t, g.Close())

	info, err := os.Stat(path)
	assert.NoError(t, err)
	assert.Equal(t, os.FileMode(0o600), info.Mode().Perm())
	entries, err := os.ReadDir(dir)
	assert.NoError(t, err)
	assert.Len(t, entries, 1, "no temporary file is left")

	// by a link, the file it leads to
	link := filepath.Join(dir, "link.xlsx")
	assert.NoError(t, os.Symlink(path, link))
	assert.NoError(t, f.SetCellValue("Sheet1", "A1", "by the link"))
	assert.NoError(t, f.SaveAs(link))
	info, err = os.Lstat(link)
	assert.NoError(t, err)
	assert.NotZero(t, info.Mode()&os.ModeSymlink)
	g, err = OpenFile(path)
	assert.NoError(t, err)
	assertCell(t, g, "Sheet1", "A1", "by the link")
	assert.NoError(t, g.Close())
}
