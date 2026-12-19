# Prints the functions with the most own time in a V8 CPU profile.
import collections, glob, json, sys
profile = json.load(open(sorted(glob.glob(sys.argv[1] + '/*.cpuprofile'), key=lambda f: -__import__('os').path.getsize(f))[0]))
nodes = {n['id']: n['callFrame'] for n in profile['nodes']}
own = collections.Counter()
for ident, delta in zip(profile['samples'], profile['timeDeltas']):
    frame = nodes[ident]
    own[f"{frame['functionName'] or '(anonymous)'} {frame['url'].split('/dist/')[-1].split('node_modules/')[-1]}:{frame['lineNumber']}"] += delta
for name, micros in own.most_common(25):
    print(f'{micros / 1000:8.0f} ms  {name}')
