package com.vts.rcs.bulk.capablity.tester;

import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.web.bind.annotation.CrossOrigin;
import org.springframework.web.bind.annotation.GetMapping;
import org.springframework.web.bind.annotation.PathVariable;
import org.springframework.web.bind.annotation.RestController;

import com.vts.rcs.domain.service.VtCampaignInfoService;

@RestController
@CrossOrigin
public class RedisDataSyncController {

	@Autowired
	private VtCampaignInfoService vtCampaignInfoService;

	@GetMapping("/syncDataDbFromRedis/{days}")
	public String syncDataDbFromRedis(@PathVariable("days") int days) {
		try {
			vtCampaignInfoService.syncCampaignsFromRedisToDb(days);
			return "Sync successful for past " + days + " day(s).";
		} catch (Exception e) {
			return "Failed to sync for past " + days + " day(s): " + e.getMessage();
		}
	}

	@GetMapping("/syncDataAllDbFromRedis")
	public String syncDataAllDbFromRedis() {
		vtCampaignInfoService.syncAllCampaignsFromRedisToDb();
		return "success";

	}

}