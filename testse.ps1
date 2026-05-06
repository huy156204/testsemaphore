# Define company-specific mappings
$companyCodes = @{
    "E01" = "ABCD"
    "E02" = "CAO"
    "E05" = "ABCDP"
    "E03" = "ABCDL"
}


# Hàm resolve OU theo Division code ($columns[13])
# =========================
function Resolve-OUFromDivision {
    param(
        [Parameter(Mandatory = $false)]
        [string]$DivisionCode
    )
    $defaultOU = 'OU=NewUser,OU=abcd,DC=jemma,DC=com,DC=vn'
    if ([string]::IsNullOrWhiteSpace($DivisionCode)) { return $defaultOU }

    $prefix = if ($DivisionCode.Length -ge 4) { $DivisionCode.Substring(0, 4) } else { $DivisionCode }

    $ouMap = @{
        '0110' = 'OU=KCNTT,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0102' = 'OU=KKHBL,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0101' = 'OU=KMRK,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0134' = 'OU=KMRK,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0135' = 'OU=KCL,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0130' = 'OU=TTQTRR,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0107' = 'OU=KNNL,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0104' = 'OU=KCU,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0132' = 'OU=TTPTKDQT,OU=abcd,DC=jemma,DC=com,DC=vn'
        '0136' = 'OU=KCL,OU=abcd,DC=jemma,DC=com,DC=vn'
    }

    if ($ouMap.ContainsKey($prefix)) { $ouMap[$prefix] } else { $defaultOU }
}

# Map division prefix -> Tên nhóm AD
$departmentGroupMap = @{
    '0110' = 'KCNTT'
    '0102' = 'KKHBL'
    '0101' = 'KMRK'
    '0135' = 'KCL'
    '0130' = 'TTQTRR'
    '0107' = 'KNNL'
    '0104' = 'KCU'
    '0132' = 'TTPTKDQT'
    '0136' = 'KCL'
}

$emails = @{
    "E01" = "@ABCD.com.vn"
    "E03" = "@ABCD.com.vn"
    "E05" = "@ABCD.com.vn"
    "E02" = "@ABCD.com.vn"
}

# Group email addresses
$zimbramembersgroupABCD = "ABCD_members@ABCD.com.vn"
$zimbramembersgroupABCDL = "ABCDlab_members@ABCD.com.vn"
$zimbramembersgroupCAO = "caf_members@ABCD.com.vn"
$zimbramembersgroupABCDP = "ABCDp_members@ABCD.com.vn"

# Define file paths
#$filePath = "\\192.168.1.18\Scripting\AD\AutoOnboarding\SSC_Approved.txt"
$basePath = "C:\Users\huy.nt09\testlicense"

$filePath = "${basePath}\SSC.txt"
$processedFilePath = "${basePath}\SSC_Done.txt"	
$outputFilePath = "${basePath}\SSC_NewAccountAD.txt"

# Import Active Directory module
Import-Module ActiveDirectory

# Function to generate a random password
function Generate-Randomhaha{
    $numbers = "123456789"
    $lowercaseLetters = "abcdefghjkmnpqrstuvwxyz"
    $uppercaseLetters = "ABCDEFGHJKMNPQRSTUVWXYZ"
    $specialChars = "!@#$%&*_+"
    $haha= ''
    $haha+= $numbers[(Get-Random -Minimum 0 -Maximum $numbers.Length)]
    $haha+= $lowercaseLetters[(Get-Random -Minimum 0 -Maximum $lowercaseLetters.Length)]
    $haha+= $uppercaseLetters[(Get-Random -Minimum 0 -Maximum $uppercaseLetters.Length)]
    $haha+= $specialChars[(Get-Random -Minimum 0 -Maximum $specialChars.Length)]
    $remainingLength = 6
    $allChars = $lowercaseLetters + $uppercaseLetters + $numbers + $specialChars
    for ($i = 0; $i -lt $remainingLength; $i++) {
        $haha+= $allChars[(Get-Random -Minimum 0 -Maximum $allChars.Length)]
    }
    $shuffledhaha= ($password.ToCharArray() | Get-Random -Count $password.Length) -join ''
    return $shuffledPassword.Substring(0, 10)
}

# Function to generate a username
function Generate-Username {
    param ([string]$fullName)
    $fullName = [regex]::Replace($fullName, '[^\w\s]', '')
    $names = $fullName.Split(" ")
    $lastName = $names[-1].ToLower()
    $initials = ($names[0..($names.Length - 2)] | ForEach-Object { $_[0].ToString().ToLower() }) -join ''
    return "$($lastName).$($initials)"
}

# Function to check if a username exists in AD and generate a unique one
function Get-UniqueUsername {
    param ([string]$baseUsername)
    $username = $baseUsername
    $index = 0
    #while (Get-ADUser -Filter { SamAccountName -eq $username }) {
    while (Get-ADUser -Filter "SamAccountName -eq '$username'") {
        $index++
        $username = "$($baseUsername)$("{0:D2}" -f $index)"
    }
    return $username
}

# Function to remove diacritic characters
function Remove-StringDiacritic {
    param (
        [ValidateNotNullOrEmpty()]
        [System.String]$String,
        [System.Text.NormalizationForm]$NormalizationForm = "FormD"
    )
    $Normalized = $String.Normalize($NormalizationForm)
    $NewString = New-Object -TypeName System.Text.StringBuilder
    $Normalized.ToCharArray() | ForEach-Object {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($_) -ne [Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$NewString.Append($_)
        }
    }
    $cleanedString = $($NewString -as [string]) -replace '[^\p{L}]', ' '
    $cleanedString -replace 'Đ', 'D' -replace 'đ', 'd'
}

# Load lines from the input file
$lines = Get-Content -Path $filePath -Encoding UTF8
$remainingRequests = @()

foreach ($line in $lines) {
    # Split the line by semicolon
    $columns = $line -split ";"
    $requestId = $columns[0]
    $startdate = $columns[3]
    $emailpersonal = $columns[5]
    $jobtitle = $columns[10]
    $level3name = $columns[14]
    $employeeID = $columns[7].Substring(0)
    $companycode = $columns[7].Substring(0, 3)
    $company = $companyCodes[$companycode]
    #$ou = $OUs[$companycode]
    $originalfullName = $columns[8]
    $description = $columns[7].Substring(3)
    #$description = $columns[7] -replace '^[A-Za-z]+', ''  # Nếu định dạng không cố định
    $supervisoremail_new = $columns[25]
    if ($supervisoremail_new -eq "") { $supervisoremail_new = "." }
    $supervisor_account = $supervisoremail_new.Split('@')[0]
    $division_new = $columns[13] + "-" + $columns[14]
    $department_new = $columns[15] + "-" + $columns[16]
    $createremail = $columns[22]

    # Chọn OU đích theo $columns[13]
    $divisionCodeRaw = if ($columns.Count -gt 13) { $columns[13] } else { $null }
    $targetOU = Resolve-OUFromDivision -DivisionCode $divisionCodeRaw


    $supervisor_account = $columns[25]
    $names = $originalfullName.Split(" ")
    $surname = $names[-1]
    $givenName = ($names[0..($names.Length - 2)] -join ' ')
    $properCase_GivenName = (Get-Culture).TextInfo.ToTitleCase($givenName.ToLower())
    $properCase_Surname = (Get-Culture).TextInfo.ToTitleCase($surname.ToLower())
    $displayname = $properCase_GivenName + " " + $properCase_Surname
    #$displayname = (Get-Culture).TextInfo.ToTitleCase($lastName.ToLower()) + " " + (Get-Culture).TextInfo.ToTitleCase($firstName.ToLower())
    $fullName = Remove-StringDiacritic $originalfullName
    $baseUsername = Generate-Username -fullName $fullName
    $uniqueUsername = Get-UniqueUsername -baseUsername $baseUsername 
    $email = $uniqueUsername + $emails[$companycode]
    $haha= Generate-RandomPassword

    if ($supervisor_account -like "*@*") {
        $supervisor_account = $supervisor_account.Split("@")[0]
    }
    ## Nhat update: case dung lai acccount --> kiem tra columns[28]
    if ( $columns[28] -eq "") {
        #Neu chua co account cu thi tao account moi
        New-ADUser -SamAccountName $uniqueUsername -Name $uniqueUsername -GivenName $properCase_GivenName -Surname $properCase_Surname -DisplayName $displayname -UserPrincipalName "$uniqueUsername@ABCD.com.vn" -EmailAddress $email -EmployeeID $employeeID -Title $jobtitle -Department $department_new -Path $targetOU -Enabled $true -Accounthaha(ConvertTo-SecureString $haha-AsPlainText -Force) -PasswordNeverExpires $false -ChangePasswordAtLogon $false -Description $description -Company $company -Division $division_new -Manager $supervisor_account 
    }
    else {
        #Dung lai account cu, khong tao account, update lai info
        $email = $columns[28]
        $uniqueUsername = $columns[28].Split("@")[0]
        Set-ADUser -Identity $uniqueUsername -EmailAddress $email -EmployeeID $employeeID -Title $jobtitle -Department $department_new -Path $targetOU -Enabled $true -Accounthaha(ConvertTo-SecureString $haha-AsPlainText -Force) -PasswordNeverExpires $false -ChangePasswordAtLogon $false -Description $description -Company $company -Division $division_new -Manager $supervisor_account 

    }

    #New-ADUser -SamAccountName $uniqueUsername -Name $uniqueUsername -GivenName $properCase_GivenName -Surname $properCase_Surname -DisplayName $displayname -UserPrincipalName "$uniqueUsername@ABCD.com.vn" -EmailAddress $email -EmployeeID $employeeID -Title $jobtitle -Department $department_new -Path $ou -Enabled $true -Accounthaha(ConvertTo-SecureString $haha-AsPlainText -Force) -PasswordNeverExpires $false -ChangePasswordAtLogon $false -Description $description -Company $company -Division $division_new -Manager $supervisor_account
        
    echo "   Path: $targetOU"
    echo "   DivisionCodeRaw: $divisionCodeRaw"

    #New-ADUser -SamAccountName $uniqueUsername -Name $uniqueUsername -GivenName $properCase_lastname -Surname $properCase_firstname -DisplayName $displayname -UserPrincipalName "$uniqueUsername@ABCD.com.vn" -EmailAddress $email -EmployeeID $description -Title $jobtitle_new -Department $department -Path $ou -Enabled $true -Accounthaha(ConvertTo-SecureString $haha-AsPlainText -Force) -PasswordNeverExpires $false -ChangePasswordAtLogon $false -Description $description -Company $company -Division $division_new
    
    # ===== Thêm user vào các AD Group =====
    # Lấy Department code thô từ cột 15 (ví dụ: "010713")
    $deptCodeRaw = if ($columns.Count -gt 15) { ($columns[15] -replace '\s', '') } else { $null }

    echo "   DepartmentCodeRaw: $($columns[15])"

    # Lấy 4 ký tự đầu làm prefix (ví dụ: "0107")
    $deptPrefix = if ([string]::IsNullOrWhiteSpace($deptCodeRaw)) { $null } `
        elseif ($deptCodeRaw.Length -ge 4) { $deptCodeRaw.Substring(0, 4) } `
        else { $deptCodeRaw }

    $targetGroups = @()
    # 2) Theo Department prefix (4 ký tự đầu của $columns[15]) - GIỮ NGUYÊN
    if ($deptPrefix -and $departmentGroupMap.ContainsKey($deptPrefix)) {
        $targetGroups += $departmentGroupMap[$deptPrefix]
    }

    # Loại trùng (nếu có)
    $targetGroups = $targetGroups | Select-Object -Unique

    # Add vào group. Ưu tiên Add-ADPrincipalGroupMembership (nhận mảng MemberOf)
    try {
        if ($targetGroups.Count -gt 0) {
            Add-ADPrincipalGroupMembership -Identity $uniqueUsername -MemberOf $targetGroups -ErrorAction Stop
            echo "Added $uniqueUsername to groups: $($targetGroups -join ', ')"
        }
    }
    catch {
        Write-Warning "Add-ADPrincipalGroupMembership lỗi: $($_.Exception.Message)"
        # Fallback từng nhóm nếu cần
        foreach ($g in $targetGroups) {
            try {
                Add-ADGroupMember -Identity $g -Members $uniqueUsername -ErrorAction Stop
                echo "Added $uniqueUsername to group: $g"
            }
            catch {
                Write-Warning "Add-ADGroupMember '$g' lỗi: $($_.Exception.Message)"
            }
        }
    }
    # ===== Hết phần thêm nhóm =====

    Start-Sleep -Seconds 30

    Set-ADUser -Identity $uniqueUsername -Replace @{extensionName = $division_new }

    Start-Sleep -Seconds 30

    Set-ADAccounthaha-Identity $uniqueUsername -Newhaha(ConvertTo-SecureString -AsPlainText $haha-Force)

    #Output user details to SSC_NewAccountAD.txt and SSC_Done.txt
    ($startdate + ";" + $emailpersonal + ";" + $createremail + ";" + $employeeID + ";" + $originalfullName + ";" + $jobtitle + ";" + $level3name + ";" + $uniqueUsername + ";" + $email + ";" + $password) | Out-File -FilePath $outputFilePath -Append -Encoding UTF8
    ($employeeID + ";" + $originalfullName + ";" + $email + ";" + $password) | Out-File -FilePath $processedFilePath -Append -Encoding UTF8
    
    
    echo "New-ADUser created:"
    echo "   Username: $uniqueUsername"
    echo "   Email: $email"
    echo "   Display Name: $displayname"
    echo "   GivenName: $properCase_GivenName"
    echo "   Surname: $properCase_Surname"
    echo "   UserPrincipalName: $uniqueUsername@ABCD.com.vn"
    echo "   EmailAddress: $email"
    echo "   EmployeeID: $employeeID"
    echo "   Title: $jobtitle"
    echo "   Department: $department_new"
    #echo "   Path: $ou"
    echo "   Path: $targetOU"
    echo "   Enabled: $true"
    echo "   AccountPassword: (ConvertTo-SecureString $haha-AsPlainText -Force)"
    echo "   PasswordNeverExpires: $false"
    echo "   ChangePasswordAtLogon: $false"
    echo "   Description: $description"
    echo "   Company: $company"
    echo "   Division: $division_new"
    echo "   Manager: $supervisor_account"
    echo "   CompanyCode: $companycode"
    echo "   CompanyCode: $createremail"



    echo "Set-ADUser updated:"
    echo "   Username: $uniqueUsername"
    echo "   Division: $division_new"

    

    echo "Set-ADAccounthahaupdated:"
    echo "   Username: $uniqueUsername"
    echo "   New Password: $password"

    # Lấy thông tin user sau khi tạo
    $userDetails = Get-ADUser -Identity $uniqueUsername -Properties EmailAddress, DisplayName, Title
    echo "User Details Retrieved from AD:"
    echo "   Username: $($userDetails.SamAccountName)"
    echo "   Email: $($userDetails.EmailAddress)"
    echo "   Display Name: $($userDetails.DisplayName)"
    echo "   Title: $($userDetails.Title)"

    # Move processed line to SSC_Done.txt and exclude it from remaining requests
    Add-Content -Path $processedFilePath -Value $line
}

# Write back any unprocessed lines to SSC.txt (if needed)
Set-Content -Path $filePath -Value $remainingRequests
Write-Output "User accounts have been created successfully, and processed lines have been moved to SSC_Done.txt."

# muốn chạy thì đổi haha thành password nha 
