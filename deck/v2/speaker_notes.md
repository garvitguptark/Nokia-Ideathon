# 01_cover

We are Team Backscatter from SRM, and our idea is TunnelLifeline. Almost every tunnel already has a communication fibre running through it. We turn that fibre into a sensor using Distributed Acoustic Sensing and a small edge AI, so the same cable can warn before a collapse, find the collapse within seconds, and let trapped workers talk to rescuers.

---

# 02_rescuers_blind

In November 2023, forty-one workers were trapped in the Silkyara tunnel in Uttarakhand, and it took seventeen days to bring them all out. In February 2025, eight workers were trapped in the SLBC tunnel in Telangana. Both times rescuers faced the same three gaps: there was no warning before the roof gave way, nobody knew exactly where it fell or who was behind it, and there was no way to talk to the people inside, because radios die in rock. At Silkyara, all contact depended on a single four-inch pipe.

---

# 03_two_questions

Every rescue begins with two questions: where is the collapse, and is anyone alive behind it? Today those answers take hours, sometimes days. TunnelLifeline answers both within seconds, from one box outside the tunnel, using fibre that is already installed.

---

# 04_three_jobs

One fibre does three jobs across the life of a tunnel. Before a collapse it warns: it hears micro-cracking in the rock, and a rising crack rate triggers evacuation. During a collapse it locates: it pinpoints the fall to about ten metres within seconds. After a collapse it listens: trapped workers knock a simple code on a pipe or the rock, and the AI reads it, for example four alive, need water. That third job is the new one. None of this needs powered devices inside the tunnel, only the fibre already laid for communications.

---

# 05_how_it_works

The physics is Distributed Acoustic Sensing. A box at the portal sends laser pulses down the fibre, and every metre of glass reflects a tiny amount of light back, called Rayleigh backscatter. When a crack, a collapse or a knock shakes the fibre, that echo changes at an exact distance along the cable. An edge AI at the portal names the event, tells us where it is, and alerts the site office and the rescue team. In effect, every metre of the cable becomes a microphone.

---

# 06_built_to_survive

The obvious question is whether the collapse destroys the system. It is designed not to. The interrogator and the AI stay outside at the portal, never under the rubble. The fibre is clamped to the utility pipe, and at Silkyara it was a pipe that survived, while knocks on steel carry a long way. Even if the fibre is cut, the exact break point marks the collapse face. And the intact section up to the debris keeps listening, because knocks travel through rock and pipe to reach it.

---

# 07_knock_code

Survivors talk by knocking, with no device and no battery. The code is deliberately simple: a number of knocks means that many people alive, three groups of three means someone is injured and needs medical help, two groups of two means they need air or water, and five fast knocks means we hear you. The AI separates human knocks from drilling, blasting and rockfall, groups knocks by rhythm so the count is reliable, and only confirms a message when it repeats, so families are not given false hope. Rescuers reply by hammering back on the pipe. The code card goes up at every work face and into safety induction, like a fire drill.

---

# 08_the_ai

The AI is small and practical. The raw fibre signal, which is vibration against distance, is turned into a spectrogram of time against frequency, and a lightweight CNN on the edge box classifies it into an event, a location and a confidence. It learns six classes: rock crack, machinery, blasting, vehicle, footsteps and human knock. Its outputs map to the three jobs: warn when the crack rate rises, locate when there is a sudden burst or a signal break, for example collapse at four hundred and twelve metres from the portal, and decode a knock sequence such as three alive, need medical help. It runs offline at the portal, so it keeps working if the network is down.

---

# 09_why_new

The pieces exist, but nobody combines them. Geophones partly warn and locate, radios partly reach survivors, and CCTV only partly locates; none of them survive the collapse, and all need many powered devices inside the tunnel. Fibre sensing is already used for micro-seismics in mines, knock-based miner location exists in research, and Indian Railways' Gajraj uses rail fibre to detect elephants. What is new is one passive fibre that warns, locates and listens, a knock code anyone can use, and a pipe-coupled design built to survive.

---

# 10_prototype

We can prove this with a lab rig costing an estimated twenty to twenty-five thousand rupees. It uses a fibre-coupled 1550 nanometre laser, a one-kilometre fibre spool with couplers in a dual Mach-Zehnder layout for location, a photodetector with a fast ADC, and a Raspberry Pi 5 running the AI, all tested on a steel pipe and rock blocks. In week one we build the rig and capture first knocks. In week two we record a dataset of knocks, drilling, hammering and footsteps. In week three we train the CNN and knock decoder and tune out false alarms. In week four we demo it: knock a code, and the dashboard shows three alive, medical, two hundred and thirty metres. At full scale the lab rig is replaced by a commercial phi-OTDR interrogator.

---

# 11_impact_team

Every tunnel already needs a fibre, so let's make it a lifeline. This works in road, rail and metro tunnels, hydro and irrigation tunnels, mines and utility tunnels. One interrogator covers around forty kilometres of fibre, and a single cable gives warning, location and rescue communication. The same box stays on as permanent tunnel health monitoring, and on telecom routes it becomes FiberGuard, catching digging before a fibre cut for Nokia's operator customers. We are Team Backscatter from the ECE department at SRM Kattankulathur: Garvit Gupta, team lead for system and AI, Venkat Karthik on optics and hardware, and Naman Gautam on signal processing and the dashboard.

---

# 12_thank_you

Thank you for your time. Every tunnel already needs a fibre, so let us make it a lifeline. We would be glad to take your questions.
