function Get-M365Room {
    <#
    .SYNOPSIS
        Gets Microsoft 365 room mailboxes and the room lists they belong to.

    .DESCRIPTION
        Returns room mailboxes from Exchange Online with the room lists
        (locations/buildings) each room belongs to and, by default, room details
        (capacity, building, floor, city) from Get-Place.

        Every row has the same columns. RoomList contains all room lists the room
        belongs to, joined with '; ', and is empty when the room is not in any
        room list.

        Use -RoomList to only return rooms in matching room lists, and
        -ListRoomLists to return the room lists themselves instead of rooms.

    .PARAMETER Name
        Wildcard filter matched against the room Name or DisplayName.

    .PARAMETER RoomList
        One or more wildcard patterns matched against the room list Name,
        DisplayName or PrimarySmtpAddress. Only rooms in a matching room list are
        returned. With -ListRoomLists, filters the room lists that are returned.
        Accepts pipeline input by property name (RoomList).

    .PARAMETER ListRoomLists
        Returns room lists (Name, DisplayName, PrimarySmtpAddress, RoomCount)
        instead of rooms, including room lists with no rooms.

    .PARAMETER Basic
        Skips the Get-Place lookup and omits the Capacity, Building, Floor and
        City columns. Faster on large tenants.

    .PARAMETER UserPrincipalName
        Optional UPN used if a new Exchange Online connection is required.

    .EXAMPLE
        Get-M365Room

        Lists all rooms with their room lists and room details.

    .EXAMPLE
        Get-M365Room -Name '*Conf*'

        Lists rooms whose name contains "Conf".

    .EXAMPLE
        Get-M365Room -RoomList '*Dallas*'

        Lists the rooms in every room list whose name contains "Dallas".

    .EXAMPLE
        Get-M365Room -ListRoomLists

        Lists all room lists with the number of rooms in each.

    .EXAMPLE
        Get-M365Room -Basic | Export-Csv -Path .\rooms.csv -NoTypeInformation

        Exports room names, addresses and room lists without the Get-Place lookup.

    .OUTPUTS
        System.Management.Automation.PSCustomObject

        Rooms: Name, DisplayName, PrimarySmtpAddress, RoomList, Capacity,
        Building, Floor, City (the last four are omitted with -Basic).

        Room lists (-ListRoomLists): Name, DisplayName, PrimarySmtpAddress,
        RoomCount.
    #>
    [CmdletBinding(DefaultParameterSetName = 'Rooms')]
    param(
        [Parameter(Position = 0, ValueFromPipelineByPropertyName)]
        [string[]]$RoomList,

        [Parameter(ParameterSetName = 'Rooms')]
        [string]$Name = '*',

        [Parameter(Mandatory, ParameterSetName = 'RoomLists')]
        [switch]$ListRoomLists,

        [Parameter(ParameterSetName = 'Rooms')]
        [switch]$Basic,

        [string]$UserPrincipalName
    )

    begin {
        Assert-ExchangeOnlineConnection -UserPrincipalName $UserPrincipalName

        # Collect -RoomList patterns from parameters and pipeline; resolve once in end.
        $patterns = [System.Collections.Generic.List[string]]::new()
    }

    process {
        foreach ($pattern in $RoomList) {
            if (-not [string]::IsNullOrWhiteSpace($pattern)) {
                $patterns.Add($pattern)
            }
        }
    }

    end {
        $allLists = @(Get-DistributionGroup -RecipientTypeDetails RoomList -ResultSize Unlimited)

        # Resolve -RoomList patterns to room lists (deduplicated by SMTP address).
        $selected = [ordered]@{}
        if ($patterns.Count -gt 0) {
            foreach ($pattern in $patterns) {
                $hits = @($allLists | Where-Object {
                        ($_.Name -like $pattern) -or
                        ($_.DisplayName -like $pattern) -or
                        ("$($_.PrimarySmtpAddress)" -like $pattern)
                    })

                if ($hits.Count -eq 0) {
                    Write-Warning "No room list matches '$pattern'."
                }

                foreach ($hit in $hits) {
                    $selected["$($hit.PrimarySmtpAddress)".ToLowerInvariant()] = $hit
                }
            }

            if ($selected.Count -eq 0) {
                return
            }
        }
        else {
            foreach ($list in $allLists) {
                $selected["$($list.PrimarySmtpAddress)".ToLowerInvariant()] = $list
            }
        }

        # Read room list membership. With -ListRoomLists only the selected lists are
        # needed; otherwise read every list so the RoomList column is complete.
        $listsToRead = if ($ListRoomLists) { @($selected.Values) } else { $allLists }

        $listsByRoom = @{}      # room SMTP -> list of room list display names
        $memberCount = @{}      # room list SMTP -> number of members
        $roomsInSelected = @{}  # room SMTP -> $true when in a selected room list

        foreach ($list in $listsToRead) {
            $listKey = "$($list.PrimarySmtpAddress)".ToLowerInvariant()

            try {
                $members = @(Get-DistributionGroupMember -Identity "$($list.PrimarySmtpAddress)" -ResultSize Unlimited -ErrorAction Stop)
            }
            catch {
                Write-Warning "Unable to read members of room list '$($list.DisplayName)': $_"
                continue
            }

            $memberCount[$listKey] = $members.Count

            foreach ($member in $members) {
                $roomKey = "$($member.PrimarySmtpAddress)".ToLowerInvariant()
                if (-not $roomKey) {
                    continue
                }

                if (-not $listsByRoom.ContainsKey($roomKey)) {
                    $listsByRoom[$roomKey] = [System.Collections.Generic.List[string]]::new()
                }
                $listsByRoom[$roomKey].Add([string]$list.DisplayName)

                if ($selected.Contains($listKey)) {
                    $roomsInSelected[$roomKey] = $true
                }
            }
        }

        # Room list mode: return the room lists themselves.
        if ($ListRoomLists) {
            foreach ($list in ($selected.Values | Sort-Object -Property DisplayName)) {
                $listKey = "$($list.PrimarySmtpAddress)".ToLowerInvariant()

                $roomCount = $null
                if ($memberCount.ContainsKey($listKey)) {
                    $roomCount = $memberCount[$listKey]
                }

                [pscustomobject][ordered]@{
                    Name               = $list.Name
                    DisplayName        = $list.DisplayName
                    PrimarySmtpAddress = "$($list.PrimarySmtpAddress)"
                    RoomCount          = $roomCount
                }
            }
            return
        }

        # Room mode: get room mailboxes and apply the filters.
        $rooms = @(Get-EXOMailbox -RecipientTypeDetails RoomMailbox -ResultSize Unlimited |
                Where-Object { ($_.Name -like $Name) -or ($_.DisplayName -like $Name) })

        if ($patterns.Count -gt 0) {
            $rooms = @($rooms | Where-Object {
                    $roomsInSelected.ContainsKey("$($_.PrimarySmtpAddress)".ToLowerInvariant())
                })
        }

        if ($rooms.Count -eq 0) {
            return
        }

        # Room details: one Get-Place call, indexed by every identifier it exposes.
        $placeLookup = @{}
        if (-not $Basic) {
            try {
                $places = @(Get-Place -Type Room -ResultSize Unlimited -ErrorAction Stop)

                foreach ($place in $places) {
                    foreach ($propertyName in @('Identity', 'PrimarySmtpAddress', 'EmailAddress', 'ExternalDirectoryObjectId', 'DisplayName')) {
                        $property = $place.PSObject.Properties[$propertyName]
                        if ($property -and $property.Value) {
                            $key = "$($property.Value)".ToLowerInvariant()
                            if (-not $placeLookup.ContainsKey($key)) {
                                $placeLookup[$key] = $place
                            }
                        }
                    }
                }
            }
            catch {
                Write-Warning "Unable to read room details with Get-Place; Capacity, Building, Floor and City will be empty. $_"
            }
        }

        foreach ($room in ($rooms | Sort-Object -Property DisplayName)) {
            $roomKey = "$($room.PrimarySmtpAddress)".ToLowerInvariant()

            $roomListText = ''
            if ($listsByRoom.ContainsKey($roomKey)) {
                $roomListText = (@($listsByRoom[$roomKey]) | Sort-Object -Unique) -join '; '
            }

            $result = [ordered]@{
                Name               = $room.Name
                DisplayName        = $room.DisplayName
                PrimarySmtpAddress = "$($room.PrimarySmtpAddress)"
                RoomList           = $roomListText
            }

            if (-not $Basic) {
                # Match the place to the mailbox, most specific identifier first.
                $place = $null
                $candidateKeys = @(
                    "$($room.PrimarySmtpAddress)",
                    "$($room.ExternalDirectoryObjectId)",
                    "$($room.Alias)",
                    "$($room.Name)",
                    "$($room.Identity)",
                    "$($room.DisplayName)"
                )
                foreach ($key in $candidateKeys) {
                    if ($key -and $placeLookup.ContainsKey($key.ToLowerInvariant())) {
                        $place = $placeLookup[$key.ToLowerInvariant()]
                        break
                    }
                }

                if ($place) {
                    $result.Capacity = $place.Capacity
                    $result.Building = $place.Building
                    $result.Floor    = if ($place.FloorLabel) { $place.FloorLabel } else { $place.Floor }
                    $result.City     = $place.City
                }
                else {
                    $result.Capacity = $null
                    $result.Building = $null
                    $result.Floor    = $null
                    $result.City     = $null
                }
            }

            [pscustomobject]$result
        }
    }
}
