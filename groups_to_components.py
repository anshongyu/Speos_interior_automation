# SpaceClaim Script: Move all groups' bodies/faces to components named after the group
# Compatible with SpaceClaim 26R1

def groups_to_components():
    root = GetRootPart()
    groups = root.Groups

    if len(groups) == 0:
        MessageBox.Show("No groups found in the model.")
        return

    for group in groups:
        group_name = group.Name

        # Select all entities in this group
        selection = Selection.CreateByGroups(SelectionType.Primary, group_name)

        if len(selection.Items) == 0:
            continue

        # Record component count before operation
        count_before = len(root.Components)

        # Move bodies/faces to a new component (None = create new)
        ComponentHelper.MoveBodiesToComponent(selection, None)

        # Find newly created component (appended at the end)
        count_after = len(root.Components)
        if count_after <= count_before:
            continue  # nothing was created, skip

        new_comp = root.Components[count_after - 1]

        # Rename the new component to match the group name
        comp_selection = PartSelection.Create(new_comp.Content)
        RenameObject.Execute(comp_selection, group_name)

groups_to_components()
