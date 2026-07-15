$word = New-Object -ComObject Word.Application
if ($word) {
    echo "Word is installed"
    $word.Quit()
} else {
    echo "Word not installed"
}
