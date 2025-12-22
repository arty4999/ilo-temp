# Server room temperature monitor through ILO
So.. basically, i got lazy to look at the thermometer at the room, so this was born.

ain't no way that this is as accurate as a dedicated thermometer/enviroment monitor, but technically if you have a bunch of servers scattered around in a room, it should give you somewhat reasonable avg temps of the room

## Commands
you can run this with the `-SkipCollection` flag should you just want to rebuild the HTML file. Useful if you manually made any changes

All other functions are hardcoded in the PS script so change it there (maybe should be flags instead but ehhhh)

## Usage
so all you have to do is edit the IPs and labels in the script, add the svc acc and pass to it as well, and just run it

For best results, do have at least 4 randomly selected nodes, so it's as accurate as possible, but there is no hardlimit to the amount of nodes that one could add or don't add.
