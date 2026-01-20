function ui_autopilot_waypoint(name,add_to_beginning= false,destination_id, clear_other_waypoints = false, show_column_headings= true, version = "v1")
{
    return GESI.invoke('ui_autopilot_waypoint', {name, add_to_beginning, clear_other_waypoints, destination_id ,show_column_headings, version });
}