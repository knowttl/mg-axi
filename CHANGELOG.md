# Changelog

## [0.2.1](https://github.com/knowttl/mg-axi/compare/v0.2.0...v0.2.1) (2026-12-24)


### Bug Fixes

* keep the 0.1 rules in hosted runs ([#171](https://github.com/knowttl/mg-axi/issues/171)) ([3c5e9db](https://github.com/knowttl/mg-axi/commit/3c5e9db77c0d49ee454d54017abd43494dba42f1))

## [0.2.0](https://github.com/knowttl/mg-axi/compare/v0.1.22...v0.2.0) (2026-12-24)


### ⚠ BREAKING CHANGES

* A profile without settings can now write, use every pack and area, beta and $batch, named writes no longer need writes.allowWrites and an operations list, and requests whose answer is a secret fail with SECRETS_HIDDEN unless showSecrets: true is set. To keep the old behaviour, "writes": {"allowWrites": false} or MG_AXI_READ_ONLY=1 refuses every named write, raw write and mail download, a writes.operations list allows only the listed named writes, enabledPacks and sensitiveAreas lists allow only the listed packs and areas, preview: false refuses beta reads and raw beta writes, and rawBatch: false refuses raw $batch. Artium must set MG_AXI_HOSTED=1 on every run it hosts before upgrading, because a run without it is no longer treated as hosted.

### Features

* let Graph decide reads and writes, and add one switch for returned secrets ([#170](https://github.com/knowttl/mg-axi/issues/170)) ([4df25a7](https://github.com/knowttl/mg-axi/commit/4df25a7dbe22f6456d1580360057c2452af5c592))


### Bug Fixes

* check the generated plugin and each target before writing hooks ([#169](https://github.com/knowttl/mg-axi/issues/169)) ([a334d2d](https://github.com/knowttl/mg-axi/commit/a334d2d9931a8eccf016daf35fb02e191a98d31b))
* leave Codex config.toml untouched when installing hooks ([#167](https://github.com/knowttl/mg-axi/issues/167)) ([a9e5d54](https://github.com/knowttl/mg-axi/commit/a9e5d5439250c854713b926d88775ccb8547b863))
* let Graph decide mailbox, group, rule, lockout and hunting access ([#168](https://github.com/knowttl/mg-axi/issues/168)) ([b3548ef](https://github.com/knowttl/mg-axi/commit/b3548efea2c8babf61e4e070d0627bb45c300f7e))
* retired-gate guard flags the gate name after a dot ([#158](https://github.com/knowttl/mg-axi/issues/158)) ([001864a](https://github.com/knowttl/mg-axi/commit/001864a4333b590b229d4ad0484f798e5a5bad15))
* rewrite only command positions in invocation hints ([#164](https://github.com/knowttl/mg-axi/issues/164)) ([8e8f6db](https://github.com/knowttl/mg-axi/commit/8e8f6dbe9852ee00d00ea0e826ae6a4919c28f25))
* set up Python packages on Python 3.12 and 3.14 ([#161](https://github.com/knowttl/mg-axi/issues/161)) ([3a0fa8f](https://github.com/knowttl/mg-axi/commit/3a0fa8f721e223aead1308a4dc9a8e0634c1a430))

## [0.1.22](https://github.com/knowttl/mg-axi/compare/v0.1.21...v0.1.22) (2026-11-30)


### Features

* enable raw Microsoft Graph writes by default ([#149](https://github.com/knowttl/mg-axi/issues/149)) ([3ce521c](https://github.com/knowttl/mg-axi/commit/3ce521c2f29217387e903b64d6b2fae396824ae7))

## [0.1.21](https://github.com/knowttl/mg-axi/compare/v0.1.20...v0.1.21) (2026-11-10)


### Features

* make file and batch access configurable ([#147](https://github.com/knowttl/mg-axi/issues/147)) ([2dffaa0](https://github.com/knowttl/mg-axi/commit/2dffaa0d6a6d006adf4d892d4dc2a3e506725226))

## [0.1.20](https://github.com/knowttl/mg-axi/compare/v0.1.19...v0.1.20) (2026-11-09)


### Features

* expand raw Graph API access ([#144](https://github.com/knowttl/mg-axi/issues/144)) ([9398b5b](https://github.com/knowttl/mg-axi/commit/9398b5be4448272f02cddc10adceb38cb5b28af1))

## [0.1.19](https://github.com/knowttl/mg-axi/compare/v0.1.18...v0.1.19) (2026-10-31)


### Features

* add bounded live Graph home summaries ([#135](https://github.com/knowttl/mg-axi/issues/135)) ([28aa189](https://github.com/knowttl/mg-axi/commit/28aa1890f773bfa1c8f63cb9ad73c34e009e4265))
* add bounded risk detection to sign-in correlation ([#136](https://github.com/knowttl/mg-axi/issues/136)) ([6fd6a9c](https://github.com/knowttl/mg-axi/commit/6fd6a9c334b688cc7644e9b32a3150ee549f3f0a))


### Bug Fixes

* preserve safe diagnostics for malformed Graph responses ([#133](https://github.com/knowttl/mg-axi/issues/133)) ([f0fe02f](https://github.com/knowttl/mg-axi/commit/f0fe02f64873e5c53c0f4032a094b753255bf22e))
* surface unreadable mutation response warnings ([#131](https://github.com/knowttl/mg-axi/issues/131)) ([17710da](https://github.com/knowttl/mg-axi/commit/17710dac20179d71300830507c3cbb3f2b092e51))
* switch no-mistakes reviewer to Codex ([#129](https://github.com/knowttl/mg-axi/issues/129)) ([7b93289](https://github.com/knowttl/mg-axi/commit/7b9328994464860dbbcc7312abf43683aa597a70))

## [0.1.18](https://github.com/knowttl/mg-axi/compare/v0.1.17...v0.1.18) (2026-10-28)


### Bug Fixes

* add compact generated investigation guide ([#127](https://github.com/knowttl/mg-axi/issues/127)) ([9c8d0ce](https://github.com/knowttl/mg-axi/commit/9c8d0ce1b06d3a7b1cf9ca66c19013561efc4ea9))

## [0.1.17](https://github.com/knowttl/mg-axi/compare/v0.1.16...v0.1.17) (2026-10-28)


### Features

* **entra:** add device registered owners and users reads ([#122](https://github.com/knowttl/mg-axi/issues/122)) ([7db929c](https://github.com/knowttl/mg-axi/commit/7db929ccdea1cd726f3238331c2bb120a19ca497))

## [0.1.16](https://github.com/knowttl/mg-axi/compare/v0.1.15...v0.1.16) (2026-10-27)


### Features

* **mail:** add guarded attachment save and message export downloads ([#119](https://github.com/knowttl/mg-axi/issues/119)) ([df17597](https://github.com/knowttl/mg-axi/commit/df17597917a39b3eb8b04f4cc38381e693516ea2))

## [0.1.15](https://github.com/knowttl/mg-axi/compare/v0.1.14...v0.1.15) (2026-10-27)


### Features

* **mail:** add gated folder and master-category writes ([#117](https://github.com/knowttl/mg-axi/issues/117)) ([7f9c187](https://github.com/knowttl/mg-axi/commit/7f9c187136c029a160d16838fe18d538471656ea))
* **mail:** add gated inbox rule create, update, and delete ([#118](https://github.com/knowttl/mg-axi/issues/118)) ([9687fe1](https://github.com/knowttl/mg-axi/commit/9687fe1cf38c8b10a674028a8c4e6a152506c727))
* **mail:** add gated message move, copy, and trash ([#116](https://github.com/knowttl/mg-axi/issues/116)) ([d60d424](https://github.com/knowttl/mg-axi/commit/d60d4243c55a4b16e7123c71288b77018f7d6925))
* **mail:** add gated message tag, flag, and mark writes ([#114](https://github.com/knowttl/mg-axi/issues/114)) ([7e08f87](https://github.com/knowttl/mg-axi/commit/7e08f87d22c6c1759c9641b25572ae3d471b94d6))

## [0.1.14](https://github.com/knowttl/mg-axi/compare/v0.1.13...v0.1.14) (2026-10-27)


### Features

* add bounded mail message list, search and conversation reads ([#111](https://github.com/knowttl/mg-axi/issues/111)) ([278a0ba](https://github.com/knowttl/mg-axi/commit/278a0ba5bdee4a8f1044949814a14f648860d39e))
* add mail attachment, settings, rule and category reads ([#113](https://github.com/knowttl/mg-axi/issues/113)) ([cc827f0](https://github.com/knowttl/mg-axi/commit/cc827f0293fc74941c1b1271b960a993d934637e))
* add mail message show with safe body output ([#112](https://github.com/knowttl/mg-axi/issues/112)) ([6886c38](https://github.com/knowttl/mg-axi/commit/6886c38bf72ab00358e489b5bd6be99d206c66fa))
* add opt-in mail pack and folder reads ([#109](https://github.com/knowttl/mg-axi/issues/109)) ([356dee1](https://github.com/knowttl/mg-axi/commit/356dee137a472a68c1628178d3e0839c34d17809))

## [0.1.13](https://github.com/knowttl/mg-axi/compare/v0.1.12...v0.1.13) (2026-10-27)


### Features

* validate hunting KQL syntax before read-only policy checks ([#107](https://github.com/knowttl/mg-axi/issues/107)) ([820e70a](https://github.com/knowttl/mg-axi/commit/820e70ab1c87883556c16ff31eb7d05b94761947))

## [0.1.12](https://github.com/knowttl/mg-axi/compare/v0.1.11...v0.1.12) (2026-10-26)


### Features

* add bounded read-only Defender XDR hunting queries ([#105](https://github.com/knowttl/mg-axi/issues/105)) ([e8e122a](https://github.com/knowttl/mg-axi/commit/e8e122a9fdb5c558af38bbf79f489e5d1905f14b))

## [0.1.11](https://github.com/knowttl/mg-axi/compare/v0.1.10...v0.1.11) (2026-10-19)


### Bug Fixes

* align invocation hints, home domains, and skill links with local state ([#103](https://github.com/knowttl/mg-axi/issues/103)) ([bff7ecc](https://github.com/knowttl/mg-axi/commit/bff7eccca0a09eb263a5982ddaf41da76d096770))
* hierarchical bounded CLI help with nearest-group error guidance ([#102](https://github.com/knowttl/mg-axi/issues/102)) ([06aa99f](https://github.com/knowttl/mg-axi/commit/06aa99f025a90652634096d31353fbe63bc6aa8b))


### Performance Improvements

* cache a compact runtime operation index ([#100](https://github.com/knowttl/mg-axi/issues/100)) ([dae971d](https://github.com/knowttl/mg-axi/commit/dae971d8a982564a89f08883430121fe51f8a6a9))

## [0.1.10](https://github.com/knowttl/mg-axi/compare/v0.1.9...v0.1.10) (2026-10-18)


### Bug Fixes

* isolate validation and document project foundation ([#97](https://github.com/knowttl/mg-axi/issues/97)) ([a67f8cf](https://github.com/knowttl/mg-axi/commit/a67f8cf573219999bf66be4c76aa1e502bf9091b))

## [0.1.9](https://github.com/knowttl/mg-axi/compare/v0.1.8...v0.1.9) (2026-10-16)


### Features

* show skill install hint in no-args home view when missing ([#95](https://github.com/knowttl/mg-axi/issues/95)) ([751e0b5](https://github.com/knowttl/mg-axi/commit/751e0b5064e2b715a11b03880970bd908c5294a8))

## [0.1.8](https://github.com/knowttl/mg-axi/compare/v0.1.7...v0.1.8) (2026-10-13)


### Bug Fixes

* omit transient retry hints for Graph client errors ([#93](https://github.com/knowttl/mg-axi/issues/93)) ([e3d8515](https://github.com/knowttl/mg-axi/commit/e3d851552f670bce91faf06bfc7642a2a0a46adf))

## [0.1.7](https://github.com/knowttl/mg-axi/compare/v0.1.6...v0.1.7) (2026-10-13)


### Bug Fixes

* correct Graph v1.0 read requests and error messages ([#91](https://github.com/knowttl/mg-axi/issues/91)) ([2bd936f](https://github.com/knowttl/mg-axi/commit/2bd936fab746dc7e423ff1e2ff7c4cd16ab417bf))

## [0.1.6](https://github.com/knowttl/mg-axi/compare/v0.1.5...v0.1.6) (2026-10-13)


### Bug Fixes

* make hook installer tests independent of runner checkout ([#88](https://github.com/knowttl/mg-axi/issues/88)) ([3c2ebb8](https://github.com/knowttl/mg-axi/commit/3c2ebb8a20737a115c36f3e492cb52375b558492))


### Miscellaneous Chores

* release 0.1.6 ([0a4a657](https://github.com/knowttl/mg-axi/commit/0a4a657f2e5dc17a020c2e8113d3068bbfad0a08))

## [0.1.5](https://github.com/knowttl/mg-axi/compare/v0.1.4...v0.1.5) (2026-10-12)


### Features

* adopt AXI credential profiles and protected state ([#87](https://github.com/knowttl/mg-axi/issues/87)) ([cceb21d](https://github.com/knowttl/mg-axi/commit/cceb21d8cd38db558450c60d505cba8481d6ecc6))


### Bug Fixes

* isolate validation homes and reject ephemeral hook targets ([#85](https://github.com/knowttl/mg-axi/issues/85)) ([f97c764](https://github.com/knowttl/mg-axi/commit/f97c764f4c6d0ab56af0fdf742c190a331ae3f35))

## [0.1.4](https://github.com/knowttl/mg-axi/compare/v0.1.3...v0.1.4) (2026-10-07)


### Features

* **auth:** add headless application credential sources ([#82](https://github.com/knowttl/mg-axi/issues/82)) ([3dca8a6](https://github.com/knowttl/mg-axi/commit/3dca8a6a739870c3897bcfae97396b0afa1fd2d8))

## [0.1.3](https://github.com/knowttl/mg-axi/compare/v0.1.2...v0.1.3) (2026-10-07)


### Features

* add read-only app/SP federated-credential and assignment reads ([#77](https://github.com/knowttl/mg-axi/issues/77)) ([0063a7a](https://github.com/knowttl/mg-axi/commit/0063a7ac444889f6571ed1fd98d447aed50e527d))
* add read-only Conditional Access auth-context and deleted reads ([#74](https://github.com/knowttl/mg-axi/issues/74)) ([be0d82e](https://github.com/knowttl/mg-axi/commit/be0d82e54681f426c93984cd819c6c0ee355a983))
* add read-only Conditional Access auth-strength, method-mode and template reads ([#69](https://github.com/knowttl/mg-axi/issues/69)) ([d4f14e0](https://github.com/knowttl/mg-axi/commit/d4f14e0795d765f0480831ac906c44793fc35c3f))
* add read-only directory-role template, member and scoped-membership reads ([#75](https://github.com/knowttl/mg-axi/issues/75)) ([14f9ea9](https://github.com/knowttl/mg-axi/commit/14f9ea973f02c98019bbc19f4d7324ec2a0fd594))
* add read-only Entra provisioning-log list/show reads ([#76](https://github.com/knowttl/mg-axi/issues/76)) ([696ab41](https://github.com/knowttl/mg-axi/commit/696ab41c1e1bf93c513c9dc04833432c94ce0ecf))
* report uniform N of M totals on governance list output ([#73](https://github.com/knowttl/mg-axi/issues/73)) ([273718a](https://github.com/knowttl/mg-axi/commit/273718a0e1117715f79d884d7a5558ca353665ab))

## [0.1.2](https://github.com/knowttl/mg-axi/compare/v0.1.1...v0.1.2) (2026-10-06)


### Features

* add local-only session-start hook with setup installer ([#63](https://github.com/knowttl/mg-axi/issues/63)) ([6819bc9](https://github.com/knowttl/mg-axi/commit/6819bc926bf014345afb4dcf9dbb36ffb23776b9))
* add read-only Entra delegated-admin count reads ([#66](https://github.com/knowttl/mg-axi/issues/66)) ([99f1efb](https://github.com/knowttl/mg-axi/commit/99f1efb0121a7753f0ae5863d6edaeda3a8d75bf))
* add read-only Entra group PIM schedule reads ([#67](https://github.com/knowttl/mg-axi/issues/67)) ([4e55ba3](https://github.com/knowttl/mg-axi/commit/4e55ba30b744cfaffc384c0b66878c73133cc12e))
* add read-only Entra lifecycle run-nested processing-result reads (#EXT-02i) ([#61](https://github.com/knowttl/mg-axi/issues/61)) ([f70e8a4](https://github.com/knowttl/mg-axi/commit/f70e8a496a936b9b4af2ac4682a5793acb4fccb9))
* add read-only Entra risk-prevention fraud, WAF provider and verification reads ([#59](https://github.com/knowttl/mg-axi/issues/59)) ([3b271b1](https://github.com/knowttl/mg-axi/commit/3b271b1ef81dce6005442f73736454ccc8aa1260))
* add read-only workload risk reads for risky service principals and SP detections ([#65](https://github.com/knowttl/mg-axi/issues/65)) ([85cf5dc](https://github.com/knowttl/mg-axi/commit/85cf5dcdc7515579e5b17c5fe67e98b5dc48624d))
* report uniform N of M totals on core-directory list output ([#68](https://github.com/knowttl/mg-axi/issues/68)) ([2bb7802](https://github.com/knowttl/mg-axi/commit/2bb78027d36579d506f882a66f2d72f14c7fa580))
* report uniform N of M totals on governance list output ([#71](https://github.com/knowttl/mg-axi/issues/71)) ([f3f683e](https://github.com/knowttl/mg-axi/commit/f3f683e99ce2a330ec190b3c8d64f15e5add0c94))
* report uniform N of M totals on group list output ([#64](https://github.com/knowttl/mg-axi/issues/64)) ([483bb4a](https://github.com/knowttl/mg-axi/commit/483bb4a4e2c824062d26d19e3c8fafd8f9bef321))


### Bug Fixes

* align api get truncation with the 500-char rule used elsewhere ([#62](https://github.com/knowttl/mg-axi/issues/62)) ([36a799d](https://github.com/knowttl/mg-axi/commit/36a799d947b6a26fd04a5c91e5b309c92cb888c7))
* cap node test runner at 4 concurrent files ([#70](https://github.com/knowttl/mg-axi/issues/70)) ([306355a](https://github.com/knowttl/mg-axi/commit/306355a4f7fa0543bded0255efc8182518ae15ea))

## [0.1.1](https://github.com/knowttl/mg-axi/compare/v0.1.0...v0.1.1) (2026-10-06)


### Features

* add access-review decision, reviewer, and stage reads ([#32](https://github.com/knowttl/mg-axi/issues/32)) ([0a11b34](https://github.com/knowttl/mg-axi/commit/0a11b34a9d0bf20edeb2e1c28a5f670304c00c73))
* add certificate and workload-federated application authentication ([#5](https://github.com/knowttl/mg-axi/issues/5)) ([8e2dc81](https://github.com/knowttl/mg-axi/commit/8e2dc818d6bc8565cac7523981feb3336a9ec81a))
* add certificate authentication configuration reads ([#35](https://github.com/knowttl/mg-axi/issues/35)) ([4777e0e](https://github.com/knowttl/mg-axi/commit/4777e0e8d9d18a5713610f5fabe9550948fb23e8))
* add Conditional Access policy and named-location reads ([#13](https://github.com/knowttl/mg-axi/issues/13)) ([257134a](https://github.com/knowttl/mg-axi/commit/257134a6269cad6ab60dc7ef4bfb7d877523536c))
* add delegated authentication and profiles ([#4](https://github.com/knowttl/mg-axi/issues/4)) ([b5b6e33](https://github.com/knowttl/mg-axi/commit/b5b6e3336d009d984db09b445c0fdf4fe6eb61f6))
* add directory device and administrative unit reads ([#15](https://github.com/knowttl/mg-axi/issues/15)) ([62e50b9](https://github.com/knowttl/mg-axi/commit/62e50b910c675992c33358fc3cb55be6c4d29c42))
* add Entra application and service-principal reads ([#12](https://github.com/knowttl/mg-axi/issues/12)) ([a0acb36](https://github.com/knowttl/mg-axi/commit/a0acb360680a2e292774e3acdd67850f37b6efc8))
* add Entra authentication-method and registration reads ([#18](https://github.com/knowttl/mg-axi/issues/18)) ([32e8232](https://github.com/knowttl/mg-axi/commit/32e82326ec7b8d46b81172aac6e6d5618b88c394))
* add Entra directory role and PIM reads ([#16](https://github.com/knowttl/mg-axi/issues/16)) ([b19ecaf](https://github.com/knowttl/mg-axi/commit/b19ecaf0c748f350380d097c430874430af35b7e))
* add Entra domain and DNS record reads ([#26](https://github.com/knowttl/mg-axi/issues/26)) ([c718d70](https://github.com/knowttl/mg-axi/commit/c718d70e8199dde6aea072e3f0cced7e83389a45))
* add Entra group and membership reads ([#10](https://github.com/knowttl/mg-axi/issues/10)) ([78bcd84](https://github.com/knowttl/mg-axi/commit/78bcd846eac8ea0a775e3b38c396b0890b0fe40b))
* add Entra group lifecycle policy and setting template reads ([#34](https://github.com/knowttl/mg-axi/issues/34)) ([3092035](https://github.com/knowttl/mg-axi/commit/3092035e6b37c33979903cc384c07209b109bc92))
* add Entra organization and branding reads ([#27](https://github.com/knowttl/mg-axi/issues/27)) ([0af10a0](https://github.com/knowttl/mg-axi/commit/0af10a0a3a1998207ee0ae2a1c8bdb80189e893e))
* add Entra risky-user and risk-detection reads ([#14](https://github.com/knowttl/mg-axi/issues/14)) ([e94f2f8](https://github.com/knowttl/mg-axi/commit/e94f2f8dec673301d538e6c44064baba70f674c8))
* add Entra sign-in and directory audit log reads ([#11](https://github.com/knowttl/mg-axi/issues/11)) ([6bc0c3f](https://github.com/knowttl/mg-axi/commit/6bc0c3fff4b04671b41fb3e0bcca0fca415cbcd7))
* add Entra user list and show commands ([#8](https://github.com/knowttl/mg-axi/issues/8)) ([c51cab9](https://github.com/knowttl/mg-axi/commit/c51cab96ec66f9a46de4e4d7f080288be7aeda6c))
* add fixture-only mutation coordinator and execution gates ([#20](https://github.com/knowttl/mg-axi/issues/20)) ([01d3b45](https://github.com/knowttl/mg-axi/commit/01d3b4594a4e3615f2a43b67513d627e0f4d130d))
* add gated Conditional Access policy updates ([#25](https://github.com/knowttl/mg-axi/issues/25)) ([8961172](https://github.com/knowttl/mg-axi/commit/8961172a24d4e14e85467c9aa8caf0a48c88ac18))
* add gated Entra account enable and disable ([#22](https://github.com/knowttl/mg-axi/issues/22)) ([b0291ec](https://github.com/knowttl/mg-axi/commit/b0291ecee207e01e17a690126eaaf96f73790b34))
* add gated Entra user group membership writes ([#21](https://github.com/knowttl/mg-axi/issues/21)) ([d46c6bf](https://github.com/knowttl/mg-axi/commit/d46c6bf2105b5974caa9952052b7d1430187aea5))
* add gated Entra user session revocation ([#23](https://github.com/knowttl/mg-axi/issues/23)) ([dd7c046](https://github.com/knowttl/mg-axi/commit/dd7c04661675a2f1b34a0c2af61af76c3a5f158b))
* add gated single-user risk dismissal ([#24](https://github.com/knowttl/mg-axi/issues/24)) ([74dbc88](https://github.com/knowttl/mg-axi/commit/74dbc88e328cea1aac8a1a044b28a80781af89c4))
* add pinned Entra operation inventory and offline tooling ([#2](https://github.com/knowttl/mg-axi/issues/2)) ([bd93770](https://github.com/knowttl/mg-axi/commit/bd93770a81f544f7a5547a0e3c00b93dc8939365))
* add policy-enforced Graph read session ([#6](https://github.com/knowttl/mg-axi/issues/6)) ([50bcb99](https://github.com/knowttl/mg-axi/commit/50bcb9944ec036fbfc1f6143563a9be702a86c18))
* add read-only attribute-set and custom-security-attribute reads ([#36](https://github.com/knowttl/mg-axi/issues/36)) ([feee1ba](https://github.com/knowttl/mg-axi/commit/feee1bac5dfeeb34598289c77b1eee0b09d37922))
* add read-only Entra access review commands ([#28](https://github.com/knowttl/mg-axi/issues/28)) ([029a69a](https://github.com/knowttl/mg-axi/commit/029a69a49483c6a2e0fe393aef3e12d16b9dfa6c))
* add read-only Entra commercial subscription commands ([#37](https://github.com/knowttl/mg-axi/issues/37)) ([4da700f](https://github.com/knowttl/mg-axi/commit/4da700f3dfaf7113bb3a89571fefba77ae2013ef))
* add read-only Entra contact manager and direct-report navigation reads ([#46](https://github.com/knowttl/mg-axi/issues/46)) ([f963008](https://github.com/knowttl/mg-axi/commit/f96300880d9dfeeb9861694c12f050c816b3567f))
* add read-only Entra contact memberOf/transitiveMemberOf membership reads ([#47](https://github.com/knowttl/mg-axi/issues/47)) ([e18896c](https://github.com/knowttl/mg-axi/commit/e18896cd6a33f7413def85c06caf3f6631ac571d))
* add read-only Entra data-policy-operation commands ([#41](https://github.com/knowttl/mg-axi/issues/41)) ([06155b7](https://github.com/knowttl/mg-axi/commit/06155b76b73681b253863829964edada37bd5ce8))
* add read-only Entra delegated-admin access-assignment, operation, request and service-management-detail reads ([#50](https://github.com/knowttl/mg-axi/issues/50)) ([d9bc546](https://github.com/knowttl/mg-axi/commit/d9bc546737ad5eb6dfb4d716bf573f32c6aaecc9))
* add read-only Entra delegated-admin customer and relationship reads ([#48](https://github.com/knowttl/mg-axi/issues/48)) ([2d6ffb1](https://github.com/knowttl/mg-axi/commit/2d6ffb16cb0b86d9750f9e97d0563072a0b86612))
* add read-only Entra deleted directory-item commands (#EXT-01l) ([#45](https://github.com/knowttl/mg-axi/issues/45)) ([76bc025](https://github.com/knowttl/mg-axi/commit/76bc025d8a315d3a62ecd51936e3a415b12d71ca))
* add read-only Entra directory federation-configuration commands ([#43](https://github.com/knowttl/mg-axi/issues/43)) ([9baafca](https://github.com/knowttl/mg-axi/commit/9baafca8957949db8a3a84ab1ff697bfd2b54e64))
* add read-only Entra directory-object list/show/count commands ([#42](https://github.com/knowttl/mg-axi/issues/42)) ([c6655d2](https://github.com/knowttl/mg-axi/commit/c6655d27cdc15aee8c6edce1756280e996d7171a))
* add read-only Entra entitlement assignment and assignment-request reads ([#53](https://github.com/knowttl/mg-axi/issues/53)) ([72e4057](https://github.com/knowttl/mg-axi/commit/72e40576de4b25d4e8f175d767e8979d83ae2a10))
* add read-only Entra entitlement catalog, access-package, assignment-policy and resource-role-scope reads ([#52](https://github.com/knowttl/mg-axi/issues/52)) ([7811c48](https://github.com/knowttl/mg-axi/commit/7811c48fcd190dc82be4b5168eca28c9ce489c17))
* add read-only Entra lifecycle run and processing-result reads ([#55](https://github.com/knowttl/mg-axi/issues/55)) ([50f22dc](https://github.com/knowttl/mg-axi/commit/50f22dc12e9840f41336e8caea75b954c9e15e1c))
* add read-only Entra lifecycle task-report reads (#EXT-02h) ([#56](https://github.com/knowttl/mg-axi/issues/56)) ([5f1b482](https://github.com/knowttl/mg-axi/commit/5f1b4823dc22b8fb953b2d45ddba6d9e6dc47741))
* add read-only Entra lifecycle workflow, template, task-definition and settings reads (#EXT-02f) ([#54](https://github.com/knowttl/mg-axi/issues/54)) ([ba31377](https://github.com/knowttl/mg-axi/commit/ba31377b447bef744ede47ebad92f646f7b78e80))
* add read-only Entra multi-tenant-organization show/list/count reads ([#49](https://github.com/knowttl/mg-axi/issues/49)) ([b6b4530](https://github.com/knowttl/mg-axi/commit/b6b4530b2788862096f1fb11e74a200068cbc79d))
* add read-only Entra on-premises-synchronization commands ([#39](https://github.com/knowttl/mg-axi/issues/39)) ([a260d85](https://github.com/knowttl/mg-axi/commit/a260d8587030942050eb9fb7a406619781dcc18a))
* add read-only Entra organizational-contact list/show/count commands ([#44](https://github.com/knowttl/mg-axi/issues/44)) ([1258657](https://github.com/knowttl/mg-axi/commit/1258657caa76e292402eabb1ac4c758e8da78ac1))
* add read-only Entra terms-of-use agreement and acceptance commands ([#40](https://github.com/knowttl/mg-axi/issues/40)) ([b8eb224](https://github.com/knowttl/mg-axi/commit/b8eb224e98ea9636445537d9a8094b525bd8b2c2))
* add read-only partner contract commands ([#30](https://github.com/knowttl/mg-axi/issues/30)) ([44152e6](https://github.com/knowttl/mg-axi/commit/44152e66453fc2f1cea52a12ec33c0646f8192fa))
* add resumable Graph collections and bounded read retries ([#7](https://github.com/knowttl/mg-axi/issues/7)) ([92bcb36](https://github.com/knowttl/mg-axi/commit/92bcb36b965d2d47ba5a49337f532ae35059cdcf))
* add reviewed read-only Graph API command ([#9](https://github.com/knowttl/mg-axi/issues/9)) ([bebcaa7](https://github.com/knowttl/mg-axi/commit/bebcaa75b79a63c6e20e6c277b1c594313f7d6f5))
* add service-principal consent grant reads ([#17](https://github.com/knowttl/mg-axi/issues/17)) ([a0c8588](https://github.com/knowttl/mg-axi/commit/a0c8588f8d089ce7c3b5f007f6a63c0f1d60b86b))
* add setup, doctor and packaged Entra read documentation ([#19](https://github.com/knowttl/mg-axi/issues/19)) ([185dde9](https://github.com/knowttl/mg-axi/commit/185dde96c4f9b8a4bafe9062efea12a457b82f2c))
* add tenant-information and commerce-key subscription reads via validated function binding ([#51](https://github.com/knowttl/mg-axi/issues/51)) ([b581e6f](https://github.com/knowttl/mg-axi/commit/b581e6fdd384f252fbc57b7a477ac072e3c2e3c1))
* add the initial TypeScript AXI CLI shell ([#3](https://github.com/knowttl/mg-axi/issues/3)) ([cb60929](https://github.com/knowttl/mg-axi/commit/cb609297c65518a6964843e865fc97d2200abd28))
* add workforce identity-provider reads ([#29](https://github.com/knowttl/mg-axi/issues/29)) ([26dd7e0](https://github.com/knowttl/mg-axi/commit/26dd7e034aee2435ee3a3882bdd914b311c1c4d5))
* publish @knowttl/mg-axi to npm with release-please and npx-based install ([#57](https://github.com/knowttl/mg-axi/issues/57)) ([51004cc](https://github.com/knowttl/mg-axi/commit/51004cc9de4150c9929fa07c0e8ffb82bb057a39))


### Bug Fixes

* add mg-axi entra contact list/show/count on the shared session with OrgContact.Read.All default (added to the shared READ_SCOPES allowlist; it is a read scope so nothing is deferred), minimal personal-data defaults (id, displayName, mail, companyName) with flat-scalar-only projection and no $expand, --filter with the documented $count=true plus ConsistencyLevel eventual contract, ConsistencyLevel eventual on the $count scalar, v1.0-only gating with beta refused before credentials, and two reviewed raw routes with the same field set. Defer the v1.0 delta() sync, the per-contact navigation reads, the POST lookup/validation actions and the beta operations via a tools/inventory.py rule plus regeneration. ([1258657](https://github.com/knowttl/mg-axi/commit/1258657caa76e292402eabb1ac4c758e8da78ac1))
* add mg-axi entra directory-object list/show/count on the shared session with Directory.Read.All default (already in the shared READ_SCOPES allowlist; it is a read scope so nothing is deferred), base-properties-only projection with the [@odata](https://github.com/odata).type discriminator riding along automatically, $select-only lists with no --filter, v1.0-only gating with beta refused before credentials, and two reviewed raw routes that likewise keep the discriminator. Defer the v1.0 delta() sync, the POST lookup/validation actions and the beta operations via a tools/inventory.py rule plus regeneration. ([c6655d2](https://github.com/knowttl/mg-axi/commit/c6655d27cdc15aee8c6edce1756280e996d7171a))
* **inventory:** mark undocumented v1.0 invitation reads unavailable ([#31](https://github.com/knowttl/mg-axi/issues/31)) ([a32f663](https://github.com/knowttl/mg-axi/commit/a32f6630c0992a553e5b49b943da9bf58dcae7d7))
* keep mg-axi agent guidance aligned with the command catalogue ([#33](https://github.com/knowttl/mg-axi/issues/33)) ([0d578c9](https://github.com/knowttl/mg-axi/commit/0d578c99be2128ef8b499ce743f4adb2a7070a10))
