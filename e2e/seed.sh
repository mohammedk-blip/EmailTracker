#!/bin/bash
# Seeds the LOCAL backend (localhost:8787) with sample data for the UI tests.
B=http://localhost:8787; K=local-owner-key-0000000000000000
H=(-H "Authorization: Bearer $K" -H "Content-Type: application/json")
now=$(python3 -c 'import time; print(int(time.time() * 1000))'); ago(){ echo $(( now - $1 * 1000 )); }
UA_H="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0 Safari/537.36"
UA_G="Mozilla/5.0 (Windows NT 5.1; rv:11.0) Gecko Firefox/11.0 (via ggpht.com GoogleImageProxy)"
reg(){ curl -s -X POST $B/messages "${H[@]}" -d "$1"; }
open(){ curl -s -o /dev/null -A "$2" $B/o/$1.gif; }
A=$(reg "{\"id\":\"seedmsgA000000000001\",\"subject\":\"Project Falcon teaser - Buyer A\",\"recipients\":[\"a@buyer-a.com\"],\"tag\":\"Project Falcon\",\"sentAt\":$(ago 7200),\"links\":[\"https://example.com/dataroom\"]}")
LINK=$(echo "$A" | python3 -c "import sys,json; print(json.load(sys.stdin)['trackedLinks']['https://example.com/dataroom'])")
open seedmsgA000000000001 "$UA_H"; open seedmsgA000000000001 "$UA_H"; curl -s -o /dev/null -A "$UA_H" "$LINK"
reg "{\"id\":\"seedmsgB000000000001\",\"subject\":\"Project Falcon teaser - Buyer B\",\"recipients\":[\"b@buyer-b.com\"],\"tag\":\"Project Falcon\",\"sentAt\":$(ago 7000)}" >/dev/null; open seedmsgB000000000001 "$UA_G"
reg "{\"id\":\"seedmsgC000000000001\",\"subject\":\"Project Falcon teaser - Buyer C\",\"recipients\":[\"c@buyer-c.com\"],\"tag\":\"Project Falcon\",\"sentAt\":$(ago 6800)}" >/dev/null; open seedmsgC000000000001 "Mozilla/5.0"
reg "{\"id\":\"seedmsgD000000000001\",\"subject\":\"Falcon update to two people\",\"recipients\":[\"d@buyer-d.com\",\"e@buyer-d.com\"],\"tag\":\"Project Falcon\",\"sentAt\":$(ago 6000)}" >/dev/null; open seedmsgD000000000001 "$UA_H"
reg "{\"id\":\"seedmsgE000000000001\",\"subject\":\"Untagged intro\",\"recipients\":[\"f@other.com\"],\"sentAt\":$(ago 5000)}" >/dev/null; open seedmsgE000000000001 "curl/8.5.0"
reg "{\"id\":\"seedmsgF000000000001\",\"subject\":\"Old email nobody opened\",\"recipients\":[\"g@other.com\"],\"sentAt\":$(ago 432000)}" >/dev/null
U=$(curl -s -X POST $B/users "${H[@]}" -d '{"name":"Analyst Amy","email":"amy@example.com"}')
MK=$(echo "$U" | python3 -c "import sys,json; print(json.load(sys.stdin)['apiKey'])")
curl -s -X POST $B/messages -H "Authorization: Bearer $MK" -H "Content-Type: application/json" -d '{"id":"seedmember0000000001","subject":"Amy own email","recipients":["z@amy-client.com"]}' >/dev/null
echo "$MK" > member.key
sleep 1; curl -s "$B/messages?limit=20" "${H[@]}" | python3 -c "import sys,json; [print(m['status'].ljust(16), m.get('confidence'), m['subject']) for m in json.load(sys.stdin)['messages']]"
