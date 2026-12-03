# Recursively find all .jpg and .jpeg files
Get-ChildItem -Path . -Recurse -File -Include *.jpg, *.jpeg | ForEach-Object {

    $file = $_

    try {
        # Read Windows Explorer "Comments" property
        $shell = New-Object -ComObject Shell.Application
        $folder = $shell.Namespace($file.DirectoryName)
        $item = $folder.ParseName($file.Name)

        # Property index 24 is usually "Comments"
        $comments = $folder.GetDetailsOf($item, 24)

        if (-not [string]::IsNullOrWhiteSpace($comments)) {

			$newName = $comments -replace '[<>:"/\\|?*]', '_'
            # Remove characters invalid in Windows filenames
			
			# Convert problematic punctuation to spaces
			$newName = $newName -replace '[,;''`~!@#$%^&+=\(\)\[\]\{\}]', ' '

			# Convert dashes/underscores to spaces
			$newName = $newName -replace '[-_]+', ' '

			# Keep only letters, numbers, spaces, dots, and parentheses
			$newName = $newName -replace '[^\p{L}\p{N}\s\.\(\)]', ''

			# Collapse spaces again
			$newName = $newName -replace '\s+', ' '
			
			$newName = $newName.Trim()


            # Avoid excessively long filenames
            if ($newName.Length -gt 200) {
                $newName = $newName.Substring(0, 200)
            }

            $newFileName = "$newName$($file.Extension)"
            $newPath = Join-Path $file.DirectoryName $newFileName

            # Handle duplicate names
            $counter = 1
            while (Test-Path $newPath) {
                $newFileName = "$newName ($counter)$($file.Extension)"
                $newPath = Join-Path $file.DirectoryName $newFileName
                $counter++
            }

            Write-Host "Renaming '$($file.FullName)'"
            Write-Host "     -> '$newFileName'"

            Rename-Item -LiteralPath $file.FullName -NewName $newFileName
			Write-Output "[DRY RUN] Would rename '$($file.Name)' to '$newFileName'"
        }
    }
    catch {
        Write-Warning "Failed to process '$($file.FullName)': $_"
    }
}