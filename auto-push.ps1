while ($true) {
    git add .

    $changes = git status --porcelain

    if ($changes) {
        git commit -m 'auto update'
        git push
    }

    Start-Sleep -Seconds 30
}